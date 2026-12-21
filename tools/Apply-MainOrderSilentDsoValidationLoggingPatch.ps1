[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$mainPath = Join-Path $projectRoot 'CreateOrder.xlsm.modules\mdlMainExport.bas'
$encoding = [Text.Encoding]::GetEncoding(1251)
$main = [IO.File]::ReadAllText($mainPath, $encoding).Replace("`r`n", "`n")

if ($main.Contains('[FIX:MAIN_ORDER_DSO] silent validation completed')) {
    throw 'Main-order silent DSO validation logging patch is already present.'
}

$successAnchor = "    mdlDataValidation.ValidateMainSheetData True`n"
$successReplacement = "    mdlDataValidation.ValidateMainSheetData True`n    Debug.Print ""[FIX:MAIN_ORDER_DSO] silent validation completed""`n"
if (-not $main.Contains($successAnchor)) { throw 'Silent DSO validation call was not found.' }
$main = $main.Replace($successAnchor, $successReplacement)

$failureAnchor = "    savedErrorSource = Err.Source`n"
$failureReplacement = "    savedErrorSource = Err.Source`n    Debug.Print ""[FIX:MAIN_ORDER_DSO] validation failed: "" & savedErrorDescription`n"
if (-not $main.Contains($failureAnchor)) { throw 'Silent DSO validation failure anchor was not found.' }
$main = $main.Replace($failureAnchor, $failureReplacement)

[IO.File]::WriteAllText($mainPath, $main.Replace("`n", [Environment]::NewLine), $encoding)
Write-Output 'MAIN_ORDER_SILENT_DSO_VALIDATION_LOGGING_PATCH_OK'
