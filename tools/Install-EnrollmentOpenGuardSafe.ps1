[CmdletBinding()]
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Release-ComObject([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

function Read-VbaText([string]$Path) {
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

function Import-CodeModuleText([object]$Workbook, [string]$ModuleName, [string]$ModulePath) {
    $code = Read-VbaText $ModulePath
    $code = [regex]::Replace($code, '^Attribute VB_Name\s*=\s*"[^"]+"\r?\n', '', 1)
    $module = $Workbook.VBProject.VBComponents.Item($ModuleName).CodeModule
    if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
    [void]$module.AddFromString($code)
    Release-ComObject $module
}

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$openExcel = @(Get-Process EXCEL -ErrorAction SilentlyContinue)
if ($openExcel.Count -gt 0) {
    throw "Excel is running; close the working workbook before importing the open guard."
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$backupDirectory = Join-Path $projectRoot ("CreateOrderBackups\enrollment-open-guard-installed-" + $stamp)
$backupPath = Join-Path $backupDirectory 'CreateOrder.before-enrollment-open-guard.xlsm'
New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupPath -Force
$beforeHash = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash
$backupHash = (Get-FileHash -LiteralPath $backupPath -Algorithm SHA256).Hash
if ($beforeHash -ne $backupHash) { throw 'Backup hash does not match the working workbook.' }

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try { $excel.AutomationSecurity = 3 } catch {}
    $workbook = $excel.Workbooks.Open($resolvedWorkbook, 0, $false)
    Import-CodeModuleText $workbook 'mdlEnrollmentWorkflow' (Join-Path $projectRoot 'CreateOrder.xlsm.modules\mdlEnrollmentWorkflow.bas')
    $workbook.Save()
    $workbook.Close($true)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    Release-ComObject $workbook
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

$afterHash = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash
if ($afterHash -eq $beforeHash) { throw 'Workbook hash did not change after the source-module import.' }
Write-Output "ENROLLMENT_OPEN_GUARD_INSTALL_OK|before=$beforeHash|after=$afterHash|backup=$backupPath"
