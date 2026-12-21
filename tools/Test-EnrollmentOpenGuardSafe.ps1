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
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDir = Join-Path $projectRoot "Trash\enrollment-open-guard-$stamp"
New-Item -ItemType Directory -Path $testDir -Force | Out-Null
$testWorkbook = Join-Path $testDir 'CreateOrder.open-guard.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force

$excel = $null
$workbook = $null
$module = $null
$compileControl = $null
$openMs = 0L
$guardMs = 0L
$compileBefore = $false
$compileAfter = $false

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try { $excel.AutomationSecurity = 3 } catch {}
    $workbook = $excel.Workbooks.Open($testWorkbook, 0, $false)

    Import-CodeModuleText $workbook 'mdlEnrollmentWorkflow' (Join-Path $projectRoot 'CreateOrder.xlsm.modules\mdlEnrollmentWorkflow.bas')
    $workbook.Save()
    $workbook.Close($true)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null
    $hashBefore = (Get-FileHash -LiteralPath $testWorkbook -Algorithm SHA256).Hash

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try { $excel.AutomationSecurity = 1 } catch {}
    $start = Get-Date
    $workbook = $excel.Workbooks.Open($testWorkbook, 0, $false)
    $openMs = [int64]((Get-Date) - $start).TotalMilliseconds

    $compileControl = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compileControl) { throw 'VBE compile command was not found.' }
    $compileBefore = [bool]$compileControl.Enabled
    $compileControl.Execute()
    Start-Sleep -Milliseconds 500
    $compileAfter = [bool]$compileControl.Enabled

    $start = Get-Date
    [void]$excel.Run("'$($workbook.Name)'!mdlEnrollmentWorkflow.EnsureEnrollmentInfrastructure")
    $guardMs = [int64]((Get-Date) - $start).TotalMilliseconds

    [void]$excel.Run("'$($workbook.Name)'!mdlEnrollmentWorkflow.EnsureEnrollmentInfrastructure")
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null

    $hashAfter = (Get-FileHash -LiteralPath $testWorkbook -Algorithm SHA256).Hash
    if ($hashAfter -ne $hashBefore) {
        throw "Fast-path verification changed the disposable workbook on disk: $hashBefore -> $hashAfter"
    }

    Write-Output "ENROLLMENT_OPEN_GUARD_OK|openMs=$openMs|guardMs=$guardMs|compileBefore=$compileBefore|compileAfter=$compileAfter|hashUnchanged=PASS|copy=$testWorkbook"
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    Release-ComObject $compileControl
    Release-ComObject $module
    Release-ComObject $workbook
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
