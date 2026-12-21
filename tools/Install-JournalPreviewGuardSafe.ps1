[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourcePath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) {
    $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm'
}
if ([string]::IsNullOrWhiteSpace($SourcePath)) {
    $SourcePath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\mdlAttractionJournal.bas'
}

$WorkbookPath = [IO.Path]::GetFullPath($WorkbookPath)
$SourcePath = [IO.Path]::GetFullPath($SourcePath)
if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) {
    throw "Workbook not found: $WorkbookPath"
}
if (-not (Test-Path -LiteralPath $SourcePath -PathType Leaf)) {
    throw "VBA source not found: $SourcePath"
}

$excelProcesses = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue)
if ($excelProcesses.Count -gt 0) {
    throw "Excel is running. Close the user's Excel windows before importing the journal module. No workbook was changed."
}

$backupRoot = Join-Path (Split-Path -Parent $WorkbookPath) 'CreateOrderBackups'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$backupDirectory = Join-Path $backupRoot ('journal-preview-guard-installed-' + $stamp)
$backupPath = Join-Path $backupDirectory ([IO.Path]::GetFileNameWithoutExtension($WorkbookPath) + '.before-journal-preview-guard.xlsm')
New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
Copy-Item -LiteralPath $WorkbookPath -Destination $backupPath -Force
$beforeHash = (Get-FileHash -LiteralPath $WorkbookPath -Algorithm SHA256).Hash

function Read-VbaText([string]$Path) {
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

$excel = $null
$workbook = $null
$component = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false
    try { $excel.AutomationSecurity = 3 } catch {}

    $workbook = $excel.Workbooks.Open($WorkbookPath, 0, $false)
    $component = $workbook.VBProject.VBComponents.Item('mdlAttractionJournal')
    if ($component.Type -ne 1) {
        throw 'mdlAttractionJournal exists but is not a standard VBA module.'
    }

    $code = [regex]::Replace((Read-VbaText $SourcePath), '(?m)^Attribute .*(?:\r?\n|$)', '')
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) {
        [void]$module.DeleteLines(1, $module.CountOfLines)
    }
    [void]$module.AddFromString($code)
    $workbook.Save()
    $workbook.Close($false)
    $workbook = $null
    $afterHash = (Get-FileHash -LiteralPath $WorkbookPath -Algorithm SHA256).Hash
    Write-Output ('JOURNAL_PREVIEW_GUARD_INSTALL_OK|backup={0}|beforeSha256={1}|afterSha256={2}' -f $backupPath, $beforeHash, $afterHash)
}
catch {
    throw
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    foreach ($obj in @($component, $workbook, $excel)) {
        if ($null -ne $obj) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($obj) } catch {} }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
