[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $projectRoot 'CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $projectRoot 'CreateOrder.xlsm.modules' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Excel or Word is running. Close Office before the integrity scan.' }

function Release-ComObject {
    param([AllowNull()][object]$Value)
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

function Read-VbaText {
    param([Parameter(Mandatory = $true)][string]$Path)
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try { $excel.AutomationSecurity = 1 } catch {}
    $workbook = $excel.Workbooks.Open($resolvedWorkbook, 0, $false)

    $moduleName = 'mdlPersonnelDataIntegrity'
    $component = $null
    try { $component = $workbook.VBProject.VBComponents.Item($moduleName) } catch {}
    if ($null -eq $component) { $component = $workbook.VBProject.VBComponents.Add(1); $component.Name = $moduleName }
    $moduleCode = Read-VbaText (Join-Path $resolvedSource ($moduleName + '.bas'))
    $moduleCode = [regex]::Replace($moduleCode, '^Attribute VB_Name\s*=\s*"[^"]+"\r?\n', '', 1)
    if ($component.CodeModule.CountOfLines -gt 0) { $component.CodeModule.DeleteLines(1, $component.CodeModule.CountOfLines) }
    $null = $component.CodeModule.AddFromString($moduleCode)

    try { $workbook.VBProject.VBComponents.Remove($workbook.VBProject.VBComponents.Item('personnel_integrity_probe')) } catch {}
    $probe = $workbook.VBProject.VBComponents.Add(1)
    $probe.Name = 'personnel_integrity_probe'
    $probeCode = @'
Option Explicit

Public Function RunIntegrityProbe() As String
    On Error GoTo Failed
    RunIntegrityProbe = mdlPersonnelDataIntegrity.BuildPersonnelDataIntegrityReport()
    Exit Function
Failed:
    RunIntegrityProbe = "Integrity scan failed: " & CStr(Err.Number) & " " & Err.Description
End Function
'@
    $null = $probe.CodeModule.AddFromString($probeCode)
    Release-ComObject $probe
    Release-ComObject $component
    $component = $null
    $report = [string]$excel.Run("'$($workbook.Name)'!personnel_integrity_probe.RunIntegrityProbe")
    if ($report -notmatch '^Integrity scan \| findings=0; errors=0; warnings=0') { throw "Real workbook integrity is not clean: $report" }
    Write-Output $report
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

for ($attempt = 1; $attempt -le 120 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained running after the integrity scan.' }
