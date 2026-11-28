[CmdletBinding()]
param(
    [string]$WorkbookPath
)

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not ('ComDialogWatchdog' -as [type])) {
    Add-Type @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public static class ComDialogWatchdog
{
    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    [DllImport("user32.dll")]
    private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

    private const uint BM_CLICK = 0x00F5;
    private const uint WM_CLOSE = 0x0010;

    private static volatile bool _running = false;
    private static Thread _thread = null;
    private static HashSet<int> _targetPids = new HashSet<int>();
    private static readonly object _lock = new object();
    public static ConcurrentQueue<string> CapturedDialogs = new ConcurrentQueue<string>();

    public static void SetTargetPids(int[] pids)
    {
        lock (_lock)
        {
            _targetPids = new HashSet<int>(pids);
        }
    }

    public static void Start(int[] pids)
    {
        SetTargetPids(pids);
        string dummy;
        while (CapturedDialogs.TryDequeue(out dummy)) {}
        _running = true;
        _thread = new Thread(Loop);
        _thread.IsBackground = true;
        _thread.Start();
    }

    public static void Stop()
    {
        _running = false;
        if (_thread != null)
        {
            _thread.Join(2000);
            _thread = null;
        }
    }

    private static string ReadText(IntPtr hWnd)
    {
        var sb = new StringBuilder(1024);
        GetWindowText(hWnd, sb, sb.Capacity);
        return sb.ToString();
    }

    private static string ReadClass(IntPtr hWnd)
    {
        var sb = new StringBuilder(256);
        GetClassName(hWnd, sb, sb.Capacity);
        return sb.ToString();
    }

    private static void Loop()
    {
        var handled = new HashSet<IntPtr>();
        while (_running)
        {
            try
            {
                EnumWindows((hWnd, lParam) =>
                {
                    if (!IsWindowVisible(hWnd) || handled.Contains(hWnd)) return true;
                    uint pid = 0;
                    GetWindowThreadProcessId(hWnd, out pid);
                    bool match;
                    lock (_lock) { match = _targetPids.Contains((int)pid); }
                    if (!match) return true;
                    if (ReadClass(hWnd) != "#32770") return true;

                    string title = ReadText(hWnd);
                    var texts = new List<string>();
                    IntPtr okButton = IntPtr.Zero;
                    IntPtr firstButton = IntPtr.Zero;

                    EnumChildWindows(hWnd, (child, cp) =>
                    {
                        string cls = ReadClass(child);
                        string txt = ReadText(child);
                        if (cls == "Static" && !string.IsNullOrWhiteSpace(txt))
                        {
                            texts.Add(txt.Trim());
                        }
                        else if (cls == "Button")
                        {
                            if (firstButton == IntPtr.Zero) firstButton = child;
                            string norm = txt.Replace("&", "").Trim().ToUpperInvariant();
                            if (norm == "OK" || norm == "ОК" || norm == "ДА" || norm == "YES")
                            {
                                okButton = child;
                            }
                        }
                        return true;
                    }, IntPtr.Zero);

                    string body = string.Join(" | ", texts);
                    CapturedDialogs.Enqueue("[" + title + "] " + body);
                    handled.Add(hWnd);

                    IntPtr btn = okButton != IntPtr.Zero ? okButton : firstButton;
                    if (btn != IntPtr.Zero)
                    {
                        SendMessage(btn, BM_CLICK, IntPtr.Zero, IntPtr.Zero);
                    }
                    else
                    {
                        PostMessage(hWnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                    }
                    return true;
                }, IntPtr.Zero);
            }
            catch {}
            Thread.Sleep(100);
        }
    }

    public static int GetExcelPid(IntPtr hwnd)
    {
        uint pid = 0;
        GetWindowThreadProcessId(hwnd, out pid);
        return (int)pid;
    }
}
'@
}

function Release-ComObject([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

function Read-DocxXmlText([string]$DocxPath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($DocxPath)
    try {
        $entry = $zip.GetEntry('word/document.xml')
        if ($null -eq $entry) { throw "Missing word/document.xml in $DocxPath" }
        $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        try {
            $xml = $reader.ReadToEnd()
            $xml = [regex]::Replace($xml, '</w:p>', ' ')
            return ([regex]::Replace($xml, '<[^>]+>', '') -replace '\s+', ' ').Trim()
        } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }
}

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close all Office processes before running COM compile & legacy export verification.'
}

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDir = Join-Path $projectRoot "Trash\com-deep-verify-$stamp"
New-Item -ItemType Directory -Path $testDir -Force | Out-Null

$testWorkbook = Join-Path $testDir 'CreateOrder.com-verify.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force
foreach ($tpl in @('Шаблон_Рапорт.docx', 'Шаблон_РапортРиск.docx', 'Шаблон_Справка.docx')) {
    $srcTpl = Join-Path $projectRoot $tpl
    if (-not (Test-Path -LiteralPath $srcTpl)) { throw "Missing template: $srcTpl" }
    Copy-Item -LiteralPath $srcTpl -Destination (Join-Path $testDir $tpl) -Force
}

$excel = $null
$workbook = $null
$excelPid = 0
$spawnedWordPids = New-Object 'System.Collections.Generic.List[int]'

try {
    $excel = New-Object -ComObject Excel.Application
    $excelPid = [ComDialogWatchdog]::GetExcelPid([IntPtr]$excel.Hwnd)
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    [ComDialogWatchdog]::Start(@($excelPid))

    $workbook = $excel.Workbooks.Open($testWorkbook, 0, $false)

    # 1. Full VBE Compile check (Debug -> Compile VBAProject, ID 578)
    $compileControl = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compileControl) { throw 'Could not locate VBE Compile command (ID 578).' }
    if ($compileControl.Enabled) {
        $compileControl.Execute()
        Start-Sleep -Milliseconds 300
    }
    $compileDialogs = New-Object 'System.Collections.Generic.List[string]'
    $dlg = $null
    while ([ComDialogWatchdog]::CapturedDialogs.TryDequeue([ref]$dlg)) {
        $compileDialogs.Add($dlg)
    }
    if ($compileDialogs.Count -gt 0) {
        throw ("VBE full-project compilation raised popup(s): " + ($compileDialogs -join ' ; '))
    }
    if ($compileControl.Enabled) {
        throw 'VBE Compile VBAProject button remained enabled after Execute() — compilation did not complete cleanly.'
    }
    Write-Output 'VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0'

    # 2. Seed synthetic employee on Штат (using mdlHelper's detected text columns) and valid row on ДСО
    $prevEvents = $excel.EnableEvents
    $excel.EnableEvents = $false
    [void]$excel.Run("'$($workbook.Name)'!mdlHelper.InitStaffColumnIndexes")
    $wsStaff = $workbook.Worksheets.Item('Штат')
    $staffLastRow = $wsStaff.Cells.Item($wsStaff.Rows.Count, 2).End(-4162).Row
    $seedStaffRow = $staffLastRow + 1
    $wsStaff.Cells.Item($seedStaffRow, 2).Value2 = 'ПН-777'
    $wsStaff.Cells.Item($seedStaffRow, 3).Value2 = 'рядовой'
    $wsStaff.Cells.Item($seedStaffRow, 4).Value2 = 'Иванов Иван Иванович'
    $wsStaff.Cells.Item($seedStaffRow, 30).Value2 = 'командир взвода'
    $wsStaff.Cells.Item($seedStaffRow, 37).Value2 = 'Войсковая часть 12345'

    $wsDso = $workbook.Worksheets.Item('ДСО')
    $dsoLastRow = $wsDso.Cells.Item($wsDso.Rows.Count, 3).End(-4162).Row
    if ($dsoLastRow -ge 2) {
        $wsDso.Range("A2:BH$dsoLastRow").ClearContents() | Out-Null
        $wsDso.Range("A2:BH$dsoLastRow").Interior.ColorIndex = -4142
        $wsDso.Range("A2:BH$dsoLastRow").ClearComments() | Out-Null
    }
    $wsDso.Cells.Item(2, 1).Value2 = 1
    $wsDso.Cells.Item(2, 2).Value2 = 'Иванов Иван Иванович'
    $wsDso.Cells.Item(2, 3).Value2 = 'ПН-777'
    $wsDso.Cells.Item(2, 4).Value2 = 'Приказ № 123'
    $wsDso.Cells.Item(2, 5).Value = [datetime]'2026-10-01'
    $wsDso.Cells.Item(2, 6).Value = [datetime]'2026-10-05'
    $excel.EnableEvents = $prevEvents

    # Helper to refresh target PIDs with any newly spawned Word PIDs
    function Update-WatchdogPids {
        $pids = [System.Collections.Generic.List[int]]::new()
        $pids.Add($excelPid)
        foreach ($wp in (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
            $pids.Add($wp.Id)
            if (-not $spawnedWordPids.Contains($wp.Id)) { $spawnedWordPids.Add($wp.Id) }
        }
        [ComDialogWatchdog]::SetTargetPids($pids.ToArray())
    }

    $exports = @(
        @{ Name = 'MainExport'; Macro = "'$($workbook.Name)'!mdlMainExport.ExportToWordFromStaffByLichniyNomer"; Arg = $null; Pattern = 'Основной приказ.docx'; MustContain = @('Рядовому', 'Иванову Ивану Ивановичу', 'войсковой части 12345') },
        @{ Name = 'RaportExport'; Macro = "'$($workbook.Name)'!mdlRaportExport.ExportToWordRaportFromTemplateByLichniyNomer"; Arg = 'DSO'; Pattern = 'Рапорт_Отгулы_ПН-777_*.docx'; MustContain = @('Рядовому', 'И.И. Иванову', 'войсковой части 12345') },
        @{ Name = 'RiskExport'; Macro = "'$($workbook.Name)'!mdlRiskExport.ExportRiskAllowanceOrder"; Arg = $null; Pattern = 'ПриказЗаРиск_*.docx'; MustContain = @('Рядовому', 'Иванову Ивану Ивановичу', 'войсковой части 12345', 'Приказ № 123') },
        @{ Name = 'SpravkaExport'; Macro = "'$($workbook.Name)'!mdlSpravkaExport.ExportToWordSpravkaFromTemplate"; Arg = $null; Pattern = 'СправкаДСО_ПН-777_*.docx'; MustContain = @('рядовой', 'Иванов Иван Иванович', 'войсковой части 12345') }
    )

    foreach ($exp in $exports) {
        while ([ComDialogWatchdog]::CapturedDialogs.TryDequeue([ref]$dlg)) {}
        Update-WatchdogPids
        if ($null -ne $exp.Arg) {
            [void]$excel.Run($exp.Macro, $exp.Arg)
        } else {
            [void]$excel.Run($exp.Macro)
        }
        Start-Sleep -Milliseconds 300
        Update-WatchdogPids

        $popups = New-Object 'System.Collections.Generic.List[string]'
        while ([ComDialogWatchdog]::CapturedDialogs.TryDequeue([ref]$dlg)) { $popups.Add($dlg) }
        $popupSummary = ($popups -join ' ; ')
        if ($popupSummary -match 'Ошибка|Критическая|невозможен|заблокирован') {
            throw "$($exp.Name) showed error popup: $popupSummary"
        }

        # MainExport and RiskExport intentionally leave Word open for user preview; close test-owned Word before reading the DOCX lock.
        foreach ($wp in (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
            if ($spawnedWordPids.Contains($wp.Id) -or $exp.Name -in @('MainExport', 'RiskExport')) {
                try { $wp.CloseMainWindow() | Out-Null } catch {}
            }
        }
        for ($w = 0; $w -lt 20 -and (Get-Process WINWORD -ErrorAction SilentlyContinue); $w++) { Start-Sleep -Milliseconds 200 }
        foreach ($wp in (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
            try { Stop-Process -Id $wp.Id -Force } catch {}
        }

        $files = @(Get-ChildItem -Path $testDir -Filter $exp.Pattern -ErrorAction SilentlyContinue)
        if ($files.Count -eq 0) {
            throw "$($exp.Name) did not produce expected file matching $($exp.Pattern). Popups: $popupSummary"
        }
        $docText = Read-DocxXmlText $files[0].FullName
        if ($docText.Contains('???')) {
            throw "$($exp.Name) output contains literal '???': $($files[0].Name)"
        }
        foreach ($needle in $exp.MustContain) {
            if (-not $docText.Contains($needle)) {
                throw "$($exp.Name) output ($($files[0].Name)) missing expected text '$needle'. Actual snippet: $($docText.Substring(0, [Math]::Min(350, $docText.Length)))"
            }
        }
        Write-Output ("EXPORT_SMOKE_OK|{0}|file={1}|popups={2}" -f $exp.Name, $files[0].Name, $popupSummary)
    }

    if (-not $excel.ScreenUpdating) { throw 'Excel ScreenUpdating remained False after exports.' }
    if (-not $excel.EnableEvents) { throw 'Excel EnableEvents remained False after exports.' }

    $workbook.Close($false)
    Release-ComObject $workbook; $workbook = $null
    $excel.Quit()
    Release-ComObject $excel; $excel = $null
}
finally {
    [ComDialogWatchdog]::Stop()
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    foreach ($wp in (Get-Process WINWORD -ErrorAction SilentlyContinue)) {
        try { Stop-Process -Id $wp.Id -Force } catch {}
    }
    if ($excelPid -gt 0) {
        for ($i = 0; $i -lt 10 -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Milliseconds 250 }
        $rem = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($rem) { Stop-Process -Id $excelPid -Force }
    }
}

for ($attempt = 1; $attempt -le 40 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 250 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office processes remained after deep COM verification.' }
Write-Output "COM_DEEP_VERIFY_ALL_OK|dir=$testDir"
