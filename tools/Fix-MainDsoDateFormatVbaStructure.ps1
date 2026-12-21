[CmdletBinding()]
param(
    [string]$MainExportPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\mdlMainExport.bas')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$encoding = [Text.Encoding]::GetEncoding(1251)
$newline = "`r`n"
$mainPath = [IO.Path]::GetFullPath($MainExportPath)
$main = [IO.File]::ReadAllText($mainPath, $encoding)

$main = $main.Replace('        t("main.order.date_format.cancel"),' + $newline, '        t("main.order.date_format.cancel"), _' + $newline)
$main = $main.Replace('        vbYesNoCancel + vbQuestion,' + $newline, '        vbYesNoCancel + vbQuestion, _' + $newline)

$monthPattern = '(?ms)^Private Function DsoMainOrderMonthName\(ByVal monthNumber As Long\) As String\r?\n.*?^End Function\r?\n'
$monthMatch = [regex]::Match($main, $monthPattern)
if (-not $monthMatch.Success) { throw 'DsoMainOrderMonthName function was not found.' }
$monthFunction = $monthMatch.Value.TrimEnd("`r", "`n")
$main = $main.Remove($monthMatch.Index, $monthMatch.Length)

$main = $main.TrimEnd("`r", "`n") + $newline + $newline + $monthFunction + $newline
[IO.File]::WriteAllText($mainPath, $main, $encoding)
Write-Output ('MAIN_DSO_DATE_FORMAT_VBA_STRUCTURE_FIXED|sha256={0}' -f (Get-FileHash -LiteralPath $mainPath -Algorithm SHA256).Hash)
