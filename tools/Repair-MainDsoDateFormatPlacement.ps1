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

function Replace-RegexOnce([string]$Text, [string]$Pattern, [string]$NewText, [string]$Label) {
    $matches = [regex]::Matches($Text, $Pattern)
    if ($matches.Count -ne 1) { throw "${Label}: expected one match, found $($matches.Count)." }
    $match = $matches[0]
    return $Text.Substring(0, $match.Index) + $NewText + $Text.Substring($match.Index + $match.Length)
}

$promptMatch = [regex]::Match($main, '(?ms)^    dateFormatChoice = MsgBox\(.*?^    useWordMonthDates = \(dateFormatChoice = vbYes\)\r?\n')
if (-not $promptMatch.Success) { throw 'Main export format prompt block was not found.' }
$prompt = $promptMatch.Value.Replace('dateFormatChoice = MsgBox(', 'dateFormatChoice = MsgBox( _')
$main = $main.Remove($promptMatch.Index, $promptMatch.Length)

$main = Replace-RegexOnce $main `
    '(?m)^    On Error GoTo ErrorHandler\r?\n' `
    ('    On Error GoTo ErrorHandler' + $newline + $newline + $prompt) `
    'format prompt placement'

$helperMatch = [regex]::Match($main, '(?ms)^Private Function FormatDsoMainOrderDateWithWords\(ByVal value As Variant\) As String\r?\n.*?^End Function\r?\n\r?\n')
if (-not $helperMatch.Success) { throw 'Main export date helper block was not found.' }
$helpers = $helperMatch.Value.TrimEnd("`r", "`n")
$main = $main.Remove($helperMatch.Index, $helperMatch.Length)

$endSubText = 'End Sub'
$endSubIndex = $main.LastIndexOf($endSubText, [StringComparison]::Ordinal)
if ($endSubIndex -lt 0) { throw 'Main export final End Sub was not found.' }
$insertAt = $endSubIndex + $endSubText.Length
$main = $main.Substring(0, $insertAt) + $newline + $newline + $helpers + $newline + $main.Substring($insertAt)

[IO.File]::WriteAllText($mainPath, $main, $encoding)
Write-Output ('MAIN_DSO_DATE_FORMAT_PLACEMENT_FIXED|sha256={0}' -f (Get-FileHash -LiteralPath $mainPath -Algorithm SHA256).Hash)
