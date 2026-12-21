[CmdletBinding()]
param([string]$SourceDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }
$SourceDirectory = (Resolve-Path -LiteralPath $SourceDirectory).Path
$enc = [Text.Encoding]::GetEncoding(1251)
$path = Join-Path $SourceDirectory 'mdlAttractionJournal.bas'
$text = [regex]::Replace([IO.File]::ReadAllText($path, $enc), "\r\n?", [string][char]10)
if ($text -match 'Public Sub LoadAttractionJournalLastMonth\(') {
    Write-Output 'OPERATOR_JOURNAL_LAST_MONTH_ALREADY_PRESENT'
    exit 0
}
$marker = 'Public Function IsAttractionJournalActive() As Boolean'
$insert = @(
    'Public Sub LoadAttractionJournalLastMonth()',
    '    Dim ws As Worksheet',
    '    Dim previousEvents As Boolean',
    '    Dim lastMonth As Date',
    '',
    '    On Error GoTo Failed',
    '    EnsureAttractionJournalInfrastructure',
    '    Set ws = GetJournalWorksheet(False)',
    '    If ws Is Nothing Then Err.Raise 2101, , "Journal sheet is not available."',
    '    lastMonth = DateAdd("m", -1, Date)',
    '    previousEvents = Application.EnableEvents',
    '    Application.EnableEvents = False',
    '    ws.Range("B4").Value2 = Month(lastMonth)',
    '    ws.Range("D4").Value2 = Year(lastMonth)',
    '    Application.EnableEvents = previousEvents',
    '    OpenAttractionJournal',
    '    Exit Sub',
    'Failed:',
    '    On Error Resume Next',
    '    Application.EnableEvents = previousEvents',
    '    On Error GoTo 0',
    '    MsgBox "Failed to load the previous month: " & Err.Description, vbCritical, JText("title")',
    'End Sub',
    ''
) -join [string][char]10
$index = $text.IndexOf($marker, [StringComparison]::Ordinal)
if ($index -lt 0) { throw 'Insertion marker was not found.' }
$text = $text.Insert($index, $insert)
$text = $text.Replace([string][char]10, [string][char]13 + [string][char]10)
[IO.File]::WriteAllText($path, $text, $enc)
Write-Output 'OPERATOR_JOURNAL_LAST_MONTH_PATCH_OK'
