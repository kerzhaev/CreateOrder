[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$TargetComponentName = 'frmEnrollmentWizardV2'
)

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Write-LayoutFixLog {
    param(
        [Parameter(Mandatory = $true)][ValidateSet('DEBUG', 'INFO', 'WARN', 'ERROR')][string]$Level,
        [Parameter(Mandatory = $true)][string]$Message,
        [hashtable]$Context = @{}
    )
    $payload = [ordered]@{
        timestamp = (Get-Date).ToString('o')
        level = $Level
        operation = 'Fix-EnrollmentWizardV2LayoutSafe'
        message = $Message
    }
    foreach ($key in $Context.Keys) { $payload[$key] = $Context[$key] }
    $line = $payload | ConvertTo-Json -Compress -Depth 5
    if ($Level -eq 'DEBUG') { Write-Verbose $line }
    elseif ($Level -eq 'WARN') { Write-Warning $line }
    elseif ($Level -eq 'ERROR') { Write-Error $line }
    else { Write-Host $line }
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

if (-not ('EnrollmentLayoutFixNativeMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class EnrollmentLayoutFixNativeMethods {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
}

function Get-ExcelProcessId {
    param([Parameter(Mandatory = $true)][object]$ExcelApplication)
    [uint32]$processId = 0
    [void][EnrollmentLayoutFixNativeMethods]::GetWindowThreadProcessId([IntPtr]$ExcelApplication.Hwnd, [ref]$processId)
    return [int]$processId
}

function Stop-OwnedExcelProcessIfNeeded {
    param([int]$ProcessId)
    if ($ProcessId -le 0) { return }
    for ($attempt = 1; $attempt -le 10; $attempt++) {
        if (-not (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) { return }
        Start-Sleep -Milliseconds 250
    }
    $process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($process -and $process.ProcessName -eq 'EXCEL') {
        Write-LayoutFixLog WARN 'Excel did not exit after COM Quit; stopping only the process created by this script.' @{ processId = $ProcessId }
        Stop-Process -Id $ProcessId -Force
    }
}

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
if (-not $resolvedWorkbook.StartsWith($projectRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
    throw "Workbook must be inside the CreateOrder project: $resolvedWorkbook"
}
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close Office before fixing the V2 designer layout.'
}

$excel = $null
$excelProcessId = 0
$book = $null
$component = $null
$designer = $null
$mpWizard = $null
$pgDocs = $null
$fraDocsDates = $null
$pgOneTime = $null

try {
    Write-LayoutFixLog INFO 'Opening workbook to fix frmEnrollmentWizardV2 designer layout overlaps.' @{ workbook = $resolvedWorkbook }
    $excel = New-Object -ComObject Excel.Application
    $excelProcessId = Get-ExcelProcessId -ExcelApplication $excel
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($resolvedWorkbook, 0, $false)
    if ($book.ReadOnly) { throw "Workbook opened read-only: $resolvedWorkbook" }
    if ($book.VBProject.Protection -ne 0) { throw 'VBA project is protected; cannot edit designer layout.' }

    $component = $book.VBProject.VBComponents.Item($TargetComponentName)
    if ($component.Type -ne 3) { throw "Unexpected component type for $TargetComponentName`: $($component.Type)" }
    $designer = $component.Designer

    # 1. Root container fixes
    $lblSearch = $null
    $lblStatus = $null
    $lblNewPeriod = $null
    try {
        $lblSearch = $designer.Controls.Item('lblSearch')
        $lblSearch.Height = 14
        $lblStatus = $designer.Controls.Item('lblStatus')
        $lblStatus.Top = 24
        $lblStatus.Height = 34
        $lblNewPeriod = $designer.Controls.Item('Label_NewPeriod')
        $lblNewPeriod.Visible = $false
        $lblNewPeriod.Top = 2
        $lblNewPeriod.Left = 700
    } finally {
        Release-ComObject $lblNewPeriod
        Release-ComObject $lblStatus
        Release-ComObject $lblSearch
    }

    $mpWizard = $designer.Controls.Item('mpWizard')

    # 2. pgDocs/fraDocsDates overlap fix (txt...2/4 bottom=49 vs lbl...11 top=48)
    $pgDocs = $mpWizard.Pages.Item('pgDocs')
    $fraDocsDates = $pgDocs.Controls.Item('fraDocsDates')
    $lblDocs11 = $null
    $txtDocs12 = $null
    try {
        $lblDocs11 = $fraDocsDates.Controls.Item('lbl________________________11')
        $txtDocs12 = $fraDocsDates.Controls.Item('txt________________________12')
        if ([double]$lblDocs11.Top -lt 52) {
            $lblDocs11.Top = 52
            $txtDocs12.Top = 67
        }
    } finally {
        Release-ComObject $txtDocs12
        Release-ComObject $lblDocs11
    }

    # 3. pgOneTime overlap fixes
    $pgOneTime = $mpWizard.Pages.Item('pgOneTime')
    $shiftLeftNames = @(
        'lbl_______3', 'txt_______4', 'lbl______5', 'txt______6',
        'lbl_____8', 'txt_____9', 'lbl_______10', 'txt_______11',
        'lbl______12', 'txt______13', 'lbl_______15', 'txt_______16',
        'lbl______17', 'txt______18'
    )
    $firstShiftCtrl = $null
    $shouldShiftLeft = $false
    try {
        $firstShiftCtrl = $pgOneTime.Controls.Item('lbl_______3')
        $shouldShiftLeft = ([double]$firstShiftCtrl.Left -lt 172)
    } finally {
        Release-ComObject $firstShiftCtrl
    }
    if ($shouldShiftLeft) {
        foreach ($name in $shiftLeftNames) {
            $ctrl = $null
            try {
                $ctrl = $pgOneTime.Controls.Item($name)
                $ctrl.Left = ([double]$ctrl.Left) + 42
            } finally {
                Release-ComObject $ctrl
            }
        }
    }

    $chk19 = $null
    $shouldShiftDown = $false
    try {
        $chk19 = $pgOneTime.Controls.Item('chk_19')
        $shouldShiftDown = ([double]$chk19.Top -lt 150)
    } finally {
        Release-ComObject $chk19
    }
    if ($shouldShiftDown) {
        foreach ($ctrl in $pgOneTime.Controls) {
            try {
                if ([double]$ctrl.Top -ge 138) {
                    $ctrl.Top = ([double]$ctrl.Top) + 12
                }
            } finally {
                Release-ComObject $ctrl
            }
        }
    }

    $book.Save()
    Write-LayoutFixLog INFO 'Updated frmEnrollmentWizardV2 designer layout and saved workbook.' @{
        workbook = $resolvedWorkbook
        shiftedLeft = $shouldShiftLeft
        shiftedDown = $shouldShiftDown
    }
} finally {
    if ($book) { try { $book.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {} }
    Release-ComObject $pgOneTime
    Release-ComObject $fraDocsDates
    Release-ComObject $pgDocs
    Release-ComObject $mpWizard
    Release-ComObject $designer
    Release-ComObject $component
    Release-ComObject $book
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Stop-OwnedExcelProcessIfNeeded -ProcessId $excelProcessId
}

for ($attempt = 1; $attempt -le 20 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) {
    Start-Sleep -Milliseconds 250
}
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Office process remained running after fixing V2 designer layout.'
}
Write-Output "ENROLLMENT_V2_LAYOUT_FIXED|workbook=$resolvedWorkbook"
