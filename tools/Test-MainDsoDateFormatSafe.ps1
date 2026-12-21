[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$WorkbookPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if (-not ('MainDsoDateFormatWatchdog' -as [type])) {
    Add-Type @'
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

public static class MainDsoDateFormatWatchdog
{
    private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);
    [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr lParam);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hWnd, StringBuilder text, int capacity);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetWindowText(IntPtr hWnd, StringBuilder text, int capacity);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam);

    private const uint BM_CLICK = 0x00F5;
    private const uint WM_CLOSE = 0x0010;
    private static volatile bool running;
    private static Thread worker;
    private static HashSet<int> targetPids = new HashSet<int>();
    private static readonly object sync = new object();
    private static string desiredChoice = "YES";
    public static readonly ConcurrentQueue<string> CapturedDialogs = new ConcurrentQueue<string>();

    public static void SetTargetPids(int[] pids) { lock (sync) { targetPids = new HashSet<int>(pids); } }
    public static void SetDesiredChoice(string choice) { desiredChoice = choice ?? "YES"; }

    public static void Start(int[] pids)
    {
        SetTargetPids(pids);
        string ignored;
        while (CapturedDialogs.TryDequeue(out ignored)) {}
        running = true;
        worker = new Thread(Loop) { IsBackground = true };
        worker.Start();
    }

    public static void Stop()
    {
        running = false;
        if (worker != null) { worker.Join(2000); worker = null; }
    }

    private static string TextOf(IntPtr hWnd)
    {
        var text = new StringBuilder(1024);
        GetWindowText(hWnd, text, text.Capacity);
        return text.ToString();
    }

    private static string ClassOf(IntPtr hWnd)
    {
        var text = new StringBuilder(256);
        GetClassName(hWnd, text, text.Capacity);
        return text.ToString();
    }

    private static bool IsWantedButton(string normalized, string choice)
    {
        if (choice == "YES") return normalized == "ДА" || normalized == "YES";
        if (choice == "NO") return normalized == "НЕТ" || normalized == "NO";
        if (choice == "CANCEL") return normalized == "ОТМЕНА" || normalized == "CANCEL";
        return normalized == "ОК" || normalized == "OK";
    }

    private static void Loop()
    {
        var handled = new HashSet<IntPtr>();
        while (running)
        {
            try
            {
                EnumWindows((hWnd, lParam) =>
                {
                    if (!IsWindowVisible(hWnd) || handled.Contains(hWnd) || ClassOf(hWnd) != "#32770") return true;
                    uint pid = 0;
                    GetWindowThreadProcessId(hWnd, out pid);
                    bool target;
                    lock (sync) { target = targetPids.Contains((int)pid); }
                    if (!target) return true;

                    var staticTexts = new List<string>();
                    var buttons = new List<Tuple<IntPtr, string>>();
                    EnumChildWindows(hWnd, (child, childParam) =>
                    {
                        var cls = ClassOf(child);
                        var text = TextOf(child);
                        if (cls == "Static" && !String.IsNullOrWhiteSpace(text)) staticTexts.Add(text.Trim());
                        if (cls == "Button") buttons.Add(Tuple.Create(child, text.Replace("&", "").Trim().ToUpperInvariant()));
                        return true;
                    }, IntPtr.Zero);

                    string title = TextOf(hWnd);
                    string body = String.Join(" | ", staticTexts);
                    string fullText = (title + " | " + body).ToUpperInvariant();
                    bool formatDialog = fullText.Contains("ФОРМАТ ДАТ") || fullText.Contains("DATE FORMAT");
                    string choice = formatDialog ? desiredChoice : "OK";
                    IntPtr selected = IntPtr.Zero;
                    IntPtr first = IntPtr.Zero;
                    foreach (var button in buttons)
                    {
                        if (first == IntPtr.Zero) first = button.Item1;
                        if (selected == IntPtr.Zero && IsWantedButton(button.Item2, choice)) selected = button.Item1;
                    }

                    CapturedDialogs.Enqueue("[" + title + "] " + body);
                    handled.Add(hWnd);
                    if (selected != IntPtr.Zero) SendMessage(selected, BM_CLICK, IntPtr.Zero, IntPtr.Zero);
                    else if (first != IntPtr.Zero) SendMessage(first, BM_CLICK, IntPtr.Zero, IntPtr.Zero);
                    else PostMessage(hWnd, WM_CLOSE, IntPtr.Zero, IntPtr.Zero);
                    return true;
                }, IntPtr.Zero);
            }
            catch {}
            Thread.Sleep(80);
        }
    }
}
'@
}

if (-not ('MainDsoDateFormatNativeMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;

public static class MainDsoDateFormatNativeMethods
{
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    public static int GetExcelPid(IntPtr hWnd)
    {
        uint processId = 0;
        GetWindowThreadProcessId(hWnd, out processId);
        return (int)processId;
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
    $zip = [IO.Compression.ZipFile]::OpenRead($DocxPath)
    try {
        $entry = $zip.GetEntry('word/document.xml')
        if ($null -eq $entry) { throw "Missing word/document.xml in $DocxPath" }
        $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
        try {
            $xml = $reader.ReadToEnd()
            $xml = [regex]::Replace($xml, '</w:p>', ' ')
            return ([regex]::Replace($xml, '<[^>]+>', '') -replace '\s+', ' ').Trim()
        } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }
}

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Get-DialogSummary {
    $items = New-Object 'System.Collections.Generic.List[string]'
    $dialog = $null
    while ([MainDsoDateFormatWatchdog]::CapturedDialogs.TryDequeue([ref]$dialog)) { $items.Add($dialog) }
    return ($items -join ' ; ')
}

function Close-TestWordProcesses {
    foreach ($word in @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
        try { $word.CloseMainWindow() | Out-Null } catch {}
    }
    for ($attempt = 1; $attempt -le 20 -and @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue).Count -gt 0; $attempt++) {
        Start-Sleep -Milliseconds 200
    }
    foreach ($word in @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
        try { Stop-Process -Id $word.Id -Force } catch {}
    }
}

function Update-TestOutputs([string]$TestDir) {
    $mainPath = Join-Path $TestDir 'Основной приказ.docx'
    $files = @(Get-ChildItem -LiteralPath $TestDir -Filter '*.docx' -File | Where-Object { $_.Name -notin @('Шаблон_Рапорт.docx', 'Шаблон_РапортРиск.docx', 'Шаблон_Справка.docx') })
    return @{ MainPath = $mainPath; Files = $files }
}

if (@(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
    throw 'Excel or Word is running. Close Office processes before the hidden DSO date-format test.'
}

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDir = Join-Path $projectRoot "Trash\main-dso-date-format-$stamp"
New-Item -ItemType Directory -Path $testDir -Force | Out-Null
$testWorkbook = Join-Path $testDir 'CreateOrder.main-dso-date-format-test.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force
foreach ($template in @('Шаблон_Рапорт.docx', 'Шаблон_РапортРиск.docx', 'Шаблон_Справка.docx')) {
    Copy-Item -LiteralPath (Join-Path $projectRoot $template) -Destination (Join-Path $testDir $template) -Force
}

$excel = $null
$workbook = $null
$excelPid = 0
$mainMacro = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $excelPid = [MainDsoDateFormatNativeMethods]::GetExcelPid([IntPtr]$excel.Hwnd)
    [MainDsoDateFormatWatchdog]::Start(@($excelPid))
    $workbook = $excel.Workbooks.Open($testWorkbook, 0, $false)
    $mainMacro = "'$($workbook.Name)'!mdlMainExport.ExportToWordFromStaffByLichniyNomer"

    $compileControl = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compileControl) { throw 'VBE Compile command was not found.' }
    if ($compileControl.Enabled) {
        $compileControl.Execute()
        Start-Sleep -Milliseconds 350
    }
    $compileSummary = Get-DialogSummary
    Assert-True (-not ($compileSummary -match 'Compile error|Ошибка компиляции|Compile')) "VBE compilation produced an error: $compileSummary"
    Write-Output "VBE_COMPILE_COMMAND_OK|buttonStateAfter=$($compileControl.Enabled)|date-format-candidate=True|hiddenVbeState=unreliable"

    $previousEvents = $excel.EnableEvents
    $excel.EnableEvents = $false
    [void]$excel.Run("'$($workbook.Name)'!mdlHelper.InitStaffColumnIndexes")
    $wsStaff = $workbook.Worksheets.Item('Штат')
    $staffLastRow = $wsStaff.Cells.Item($wsStaff.Rows.Count, 2).End(-4162).Row
    $staffRow = $staffLastRow + 1
    $wsStaff.Cells.Item($staffRow, 2).Value2 = 'ПН-777'
    $wsStaff.Cells.Item($staffRow, 3).Value2 = 'рядовой'
    $wsStaff.Cells.Item($staffRow, 4).Value2 = 'Иванов Иван Иванович'
    $wsStaff.Cells.Item($staffRow, 30).Value2 = 'командир взвода'
    $wsStaff.Cells.Item($staffRow, 37).Value2 = 'Войсковая часть 12345'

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
    $excel.EnableEvents = $previousEvents

    $mainDoc = Join-Path $testDir 'Основной приказ.docx'
    [IO.File]::WriteAllText($mainDoc, 'SENTINEL', [Text.Encoding]::ASCII)
    $sentinelHash = (Get-FileHash -LiteralPath $mainDoc -Algorithm SHA256).Hash
    [MainDsoDateFormatWatchdog]::SetDesiredChoice('CANCEL')
    [void]$excel.Run($mainMacro)
    Start-Sleep -Milliseconds 250
    $cancelSummary = Get-DialogSummary
    Assert-True ((Get-FileHash -LiteralPath $mainDoc -Algorithm SHA256).Hash -eq $sentinelHash) 'Cancel changed the existing main-order file.'
    Assert-True ($cancelSummary -match 'Формат дат|DATE FORMAT') "Cancel did not reach the format dialog: $cancelSummary"
    Write-Output 'MAIN_EXPORT_CANCEL_OK|existingFileUnchanged=True'
    Remove-Item -LiteralPath $mainDoc -Force

    [MainDsoDateFormatWatchdog]::SetDesiredChoice('YES')
    [void]$excel.Run($mainMacro)
    Start-Sleep -Milliseconds 300
    $wordsSummary = Get-DialogSummary
    Close-TestWordProcesses
    Assert-True (Test-Path -LiteralPath $mainDoc -PathType Leaf) "Words export did not create $mainDoc. Dialogs: $wordsSummary"
    $wordsText = Read-DocxXmlText $mainDoc
    Assert-True ($wordsText.Contains('с 1 октября 2026 по 5 октября 2026')) "Words export has unexpected dates: $wordsText"
    Assert-True (-not $wordsText.Contains('01.10.2026')) 'Words export still contains the numeric start date.'
    Write-Output 'MAIN_EXPORT_WORD_MONTHS_OK|period=с 1 октября 2026 по 5 октября 2026'
    Remove-Item -LiteralPath $mainDoc -Force

    [MainDsoDateFormatWatchdog]::SetDesiredChoice('NO')
    [void]$excel.Run($mainMacro)
    Start-Sleep -Milliseconds 300
    $numericSummary = Get-DialogSummary
    Close-TestWordProcesses
    Assert-True (Test-Path -LiteralPath $mainDoc -PathType Leaf) "Numeric export did not create $mainDoc. Dialogs: $numericSummary"
    $numericText = Read-DocxXmlText $mainDoc
    Assert-True ($numericText.Contains('с 01.10.2026 по 05.10.2026')) "Numeric export has unexpected dates: $numericText"
    Assert-True (-not $numericText.Contains('1 октября 2026')) 'Numeric export contains the words-month date.'
    Write-Output 'MAIN_EXPORT_NUMERIC_OK|period=с 01.10.2026 по 05.10.2026'

    $readonlyHash = (Get-FileHash -LiteralPath $mainDoc -Algorithm SHA256).Hash
    $readonlyFile = Get-Item -LiteralPath $mainDoc
    $readonlyFile.IsReadOnly = $true
    try {
        [MainDsoDateFormatWatchdog]::SetDesiredChoice('NO')
        [void]$excel.Run($mainMacro)
        Start-Sleep -Milliseconds 300
        $readonlySummary = Get-DialogSummary
        Close-TestWordProcesses
    }
    finally {
        $readonlyFile = Get-Item -LiteralPath $mainDoc -ErrorAction SilentlyContinue
        if ($null -ne $readonlyFile) { $readonlyFile.IsReadOnly = $false }
    }
    Assert-True ((Get-FileHash -LiteralPath $mainDoc -Algorithm SHA256).Hash -eq $readonlyHash) 'Read-only main-order output was changed.'
    Assert-True ($readonlySummary.Length -gt 0) 'Read-only main-order output produced no diagnostic dialog.'
    Write-Output 'MAIN_EXPORT_READONLY_OUTPUT_BLOCK_OK|existingFileUnchanged=True'

    $monthNames = @('января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря')
    [void]$wsDso.Range('E2:BH2').ClearContents()
    for ($month = 1; $month -le 12; $month++) {
        $column = 5 + (($month - 1) * 2)
        $monthDate = [datetime]::new(2026, $month, 1)
        $wsDso.Cells.Item(2, $column).Value = $monthDate
        $wsDso.Cells.Item(2, $column + 1).Value = $monthDate
    }
    $wsDso.Cells.Item(2, 29).Value = [datetime]'2028-02-29'
    $wsDso.Cells.Item(2, 30).Value = [datetime]'2028-02-29'
    $wsDso.Cells.Item(2, 31).Value = [datetime]'2026-12-31'
    $wsDso.Cells.Item(2, 32).Value = [datetime]'2027-01-02'
    [MainDsoDateFormatWatchdog]::SetDesiredChoice('YES')
    [void]$excel.Run($mainMacro)
    Start-Sleep -Milliseconds 300
    $edgeSummary = Get-DialogSummary
    Close-TestWordProcesses
    Assert-True (Test-Path -LiteralPath $mainDoc -PathType Leaf) "Edge-date words export did not create $mainDoc. Dialogs: $edgeSummary"
    $edgeText = Read-DocxXmlText $mainDoc
    for ($month = 1; $month -le 12; $month++) {
        $expectedPhrase = "с 1 $($monthNames[$month - 1]) 2026 по 1 $($monthNames[$month - 1]) 2026"
        Assert-True ($edgeText.Contains($expectedPhrase)) "Words export missed month ${month}: $expectedPhrase"
    }
    Assert-True ($edgeText.Contains('с 29 февраля 2028 по 29 февраля 2028')) 'Words export missed the leap-day period.'
    Assert-True ($edgeText.Contains('с 31 декабря 2026 по 2 января 2027')) 'Words export missed the year-boundary period.'
    Write-Output 'MAIN_EXPORT_ALL_MONTHS_EDGE_OK|months=12|leap=2028-02-29|yearBoundary=2026-12-31..2027-01-02'

    [void]$wsDso.Range('E2:BH2').ClearContents()
    $wsDso.Cells.Item(2, 5).Value = [datetime]'2026-10-01'
    $wsDso.Cells.Item(2, 6).Value = [datetime]'2026-10-05'

    $raportMacro = "'$($workbook.Name)'!mdlRaportExport.ExportToWordRaportFromTemplateByLichniyNomer"
    [void]$excel.Run($raportMacro, 'DSO')
    Start-Sleep -Milliseconds 300
    $raportSummary = Get-DialogSummary
    Close-TestWordProcesses
    $raportFile = @(Get-ChildItem -LiteralPath $testDir -Filter 'Рапорт_Отгулы_PН-777_*.docx' -File)
    if ($raportFile.Count -eq 0) { $raportFile = @(Get-ChildItem -LiteralPath $testDir -Filter 'Рапорт_Отгулы_ПН-777_*.docx' -File) }
    Assert-True ($raportFile.Count -gt 0) "DSO report was not created. Dialogs: $raportSummary"
    $raportText = Read-DocxXmlText $raportFile[0].FullName
    Assert-True ($raportText.Contains('01.10.2026')) 'DSO report date format changed unexpectedly.'
    Assert-True (-not $raportText.Contains('1 октября 2026')) 'DSO report contains the main-order words-month format.'
    Write-Output 'RAPORT_DSO_NUMERIC_REGRESSION_OK|date=01.10.2026'

    $spravkaMacro = "'$($workbook.Name)'!mdlSpravkaExport.ExportToWordSpravkaFromTemplate"
    [void]$excel.Run($spravkaMacro)
    Start-Sleep -Milliseconds 300
    $spravkaSummary = Get-DialogSummary
    Close-TestWordProcesses
    $spravkaFile = @(Get-ChildItem -LiteralPath $testDir -Filter 'СправкаДСО_ПН-777_*.docx' -File)
    Assert-True ($spravkaFile.Count -gt 0) "DSO certificate was not created. Dialogs: $spravkaSummary"
    $spravkaText = Read-DocxXmlText $spravkaFile[0].FullName
    Assert-True ($spravkaText.Contains('01.10.2026')) 'DSO certificate date format changed unexpectedly.'
    Assert-True (-not $spravkaText.Contains('1 октября 2026')) 'DSO certificate contains the main-order words-month format.'
    Write-Output 'SPRAVKA_DSO_NUMERIC_REGRESSION_OK|date=01.10.2026'

    $raportTemplatePath = Join-Path $testDir 'Шаблон_Рапорт.docx'
    $raportTemplateMissingPath = Join-Path $testDir 'Шаблон_Рапорт.docx.missing-test'
    $raportOutputsBeforeMissing = @(Get-ChildItem -LiteralPath $testDir -Filter 'Рапорт_Отгулы_ПН-777_*.docx' -File)
    $raportOutputsBeforeMissing | Remove-Item -Force
    Move-Item -LiteralPath $raportTemplatePath -Destination $raportTemplateMissingPath -Force
    try {
        [void]$excel.Run($raportMacro, 'DSO')
        Start-Sleep -Milliseconds 300
        $missingRaportSummary = Get-DialogSummary
        Close-TestWordProcesses
        $raportFilesAfterMissing = @(Get-ChildItem -LiteralPath $testDir -Filter 'Рапорт_Отгулы_ПН-777_*.docx' -File)
        Assert-True ($raportFilesAfterMissing.Count -eq 0) 'Missing DSO report template produced an output file.'
        Assert-True ($missingRaportSummary.Length -gt 0) 'Missing DSO report template produced no diagnostic dialog.'
        Write-Output 'MISSING_RAPORT_TEMPLATE_BLOCK_OK|outputCreated=False'
    }
    finally {
        if (Test-Path -LiteralPath $raportTemplateMissingPath) { Move-Item -LiteralPath $raportTemplateMissingPath -Destination $raportTemplatePath -Force }
    }

    $spravkaTemplatePath = Join-Path $testDir 'Шаблон_Справка.docx'
    $spravkaTemplateMissingPath = Join-Path $testDir 'Шаблон_Справка.docx.missing-test'
    $spravkaOutputsBeforeMissing = @(Get-ChildItem -LiteralPath $testDir -Filter 'СправкаДСО_ПН-777_*.docx' -File)
    $spravkaOutputsBeforeMissing | Remove-Item -Force
    Move-Item -LiteralPath $spravkaTemplatePath -Destination $spravkaTemplateMissingPath -Force
    try {
        [void]$excel.Run($spravkaMacro)
        Start-Sleep -Milliseconds 300
        $missingSpravkaSummary = Get-DialogSummary
        Close-TestWordProcesses
        $spravkaFilesAfterMissing = @(Get-ChildItem -LiteralPath $testDir -Filter 'СправкаДСО_ПН-777_*.docx' -File)
        Assert-True ($spravkaFilesAfterMissing.Count -eq 0) 'Missing DSO certificate template produced an output file.'
        Assert-True ($missingSpravkaSummary.Length -gt 0) 'Missing DSO certificate template produced no diagnostic dialog.'
        Write-Output 'MISSING_SPRAVKA_TEMPLATE_BLOCK_OK|outputCreated=False'
    }
    finally {
        if (Test-Path -LiteralPath $spravkaTemplateMissingPath) { Move-Item -LiteralPath $spravkaTemplateMissingPath -Destination $spravkaTemplatePath -Force }
    }

    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null
}
finally {
    [MainDsoDateFormatWatchdog]::Stop()
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    foreach ($word in @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
        try { Stop-Process -Id $word.Id -Force } catch {}
    }
    if ($excelPid -gt 0) {
        for ($attempt = 1; $attempt -le 20 -and $null -ne (Get-Process -Id $excelPid -ErrorAction SilentlyContinue); $attempt++) {
            Start-Sleep -Milliseconds 250
        }
        if ($null -ne (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) {
            try { Stop-Process -Id $excelPid -Force } catch {}
        }
    }
}

for ($attempt = 1; $attempt -le 80 -and @(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue).Count -gt 0; $attempt++) {
    Start-Sleep -Milliseconds 250
}
if (@(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
    throw 'Office processes remained after the main DSO date-format test.'
}
Write-Output "MAIN_DSO_DATE_FORMAT_TEST_OK|dir=$testDir"
