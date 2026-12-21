[CmdletBinding()]
param([string]$SourceDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }
$SourceDirectory = (Resolve-Path -LiteralPath $SourceDirectory).Path
$path = Join-Path $SourceDirectory 'mdlRiskExport.bas'
$enc = [Text.Encoding]::GetEncoding(1251)
$text = [regex]::Replace([IO.File]::ReadAllText($path, $enc), "\r\n?", [string][char]10)
if ($text -match 'If mdlOperatorWorkflowV2\.IsPackageMode\(\) Then\r?\ndoc\.Close False') {
    Write-Output 'PACKAGE_RISK_WORD_VISIBILITY_ALREADY_PRESENT'
    exit 0
}
$old = @(
    '    wordApp.Visible = True',
    '    doc.Activate',
    '    savedAndShown = True'
) -join [string][char]10
$new = @(
    '    If mdlOperatorWorkflowV2.IsPackageMode() Then',
    '        doc.Close False',
    '        wordApp.Quit False',
    '    Else',
    '        wordApp.Visible = True',
    '        doc.Activate',
    '        savedAndShown = True',
    '    End If'
) -join [string][char]10
$count = ([regex]::Matches($text, [regex]::Escape($old))).Count
if ($count -ne 1) { throw "Expected one risk Word visibility block, got $count." }
$text = $text.Replace($old, $new)
$text = $text.Replace([string][char]10, [string][char]13 + [string][char]10)
[IO.File]::WriteAllText($path, $text, $enc)
Write-Output 'PACKAGE_RISK_WORD_VISIBILITY_PATCH_OK'
