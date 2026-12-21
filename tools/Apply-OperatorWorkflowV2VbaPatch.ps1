[CmdletBinding()]
param([string]$SourceDirectory)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) {
    $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules'
}
$SourceDirectory = (Resolve-Path -LiteralPath $SourceDirectory).Path
$Encoding1251 = [Text.Encoding]::GetEncoding(1251)

function Read-Vba([string]$Name) {
    $path = Join-Path $SourceDirectory $Name
    return [regex]::Replace([IO.File]::ReadAllText($path, $Encoding1251), "\r\n?", [string][char]10)
}

function Write-Vba([string]$Name, [string]$Text) {
    $normalized = [regex]::Replace($Text, "\r\n?", [string][char]10)
    $normalized = $normalized.Replace([string][char]10, [string][char]13 + [string][char]10)
    [IO.File]::WriteAllText((Join-Path $SourceDirectory $Name), $normalized, $Encoding1251)
}

function Replace-ExactOnce([string]$Text, [string]$Old, [string]$New, [string]$Label) {
    $count = 0
    $cursor = 0
    while ($true) {
        $index = $Text.IndexOf($Old, $cursor, [StringComparison]::Ordinal)
        if ($index -lt 0) { break }
        $count++
        $cursor = $index + $Old.Length
    }
    if ($count -ne 1) { throw "Expected exactly one match for $Label, got $count." }
    return $Text.Replace($Old, $New)
}

function Replace-LineOnce([string]$Text, [string]$Pattern, [string]$Replacement, [string]$Label) {
    $lines = $Text -split "`n", -1
    $indexes = @()
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $Pattern) { $indexes += $i }
    }
    if ($indexes.Count -ne 1) { throw "Expected one line for $Label, got $($indexes.Count)." }
    $lines[$indexes[0]] = $Replacement
    return ($lines -join "`n")
}

function Prefix-LineOnce([string]$Text, [string]$Pattern, [string]$Prefix, [string]$Label) {
    $lines = $Text -split "`n", -1
    $indexes = @()
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match $Pattern) { $indexes += $i }
    }
    if ($indexes.Count -ne 1) { throw "Expected one line for $Label, got $($indexes.Count)." }
    $lines[$indexes[0]] = $Prefix + $lines[$indexes[0]].TrimStart()
    return ($lines -join "`n")
}

function Join-VbaLines([string[]]$Lines) {
    return ($Lines -join [string][char]10)
}

$risk = Read-Vba 'mdlRiskExport.bas'
$risk = Replace-ExactOnce $risk 'savePath = ThisWorkbook.Path' 'savePath = mdlOperatorWorkflowV2.ResolveOutputFolder()' 'risk output path'
$risk = Prefix-LineOnce $risk '^\s*MsgBox .*vbInformation.*$' '    If Not mdlOperatorWorkflowV2.IsPackageMode() Then ' 'risk completion dialog'
Write-Vba 'mdlRiskExport.bas' $risk

$raport = Read-Vba 'mdlRaportExport.bas'
$raport = Replace-ExactOnce $raport 'savePath = ThisWorkbook.Path' 'savePath = mdlOperatorWorkflowV2.ResolveOutputFolder()' 'raport output path'
$raport = Prefix-LineOnce $raport '^\s*MsgBox .*vbInformation.*$' '    If Not mdlOperatorWorkflowV2.IsPackageMode() Then ' 'raport completion dialog'
Write-Vba 'mdlRaportExport.bas' $raport

$spravka = Read-Vba 'mdlSpravkaExport.bas'
$spravka = Replace-ExactOnce $spravka 'savePath = ThisWorkbook.Path' 'savePath = mdlOperatorWorkflowV2.ResolveOutputFolder()' 'spravka output path'
$spravka = Prefix-LineOnce $spravka '^\s*MsgBox .*vbInformation.*$' '    If Not mdlOperatorWorkflowV2.IsPackageMode() Then ' 'spravka completion dialog'
Write-Vba 'mdlSpravkaExport.bas' $spravka

$journal = Read-Vba 'mdlAttractionJournal.bas'
$journal = Replace-ExactOnce $journal '    Dim headers(1 To 1, 1 To 8) As Variant' '    Dim headers(1 To 1, 1 To 9) As Variant' 'journal header storage'
$journal = Replace-ExactOnce $journal '    headers(1, 8) = JText("reason")' (Join-VbaLines @(
    '    headers(1, 8) = JText("reason")',
    '    headers(1, 9) = "SourceRow"'
)) 'journal source row header'
$journal = Replace-ExactOnce $journal '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":H" & JOURNAL_PREVIEW_ROW).value = headers' '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & JOURNAL_PREVIEW_ROW).value = headers' 'journal header range'
$journal = Replace-ExactOnce $journal '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":H" & JOURNAL_PREVIEW_ROW).Font.Bold = True' '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & JOURNAL_PREVIEW_ROW).Font.Bold = True' 'journal header style'
$journal = Replace-ExactOnce $journal '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":H" & JOURNAL_PREVIEW_ROW).Interior.Color = RGB(226, 239, 218)' '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & JOURNAL_PREVIEW_ROW).Interior.Color = RGB(226, 239, 218)' 'journal header fill'
$journal = Replace-ExactOnce $journal '    Dim values(1 To 1, 1 To 8) As Variant' '    Dim values(1 To 1, 1 To 9) As Variant' 'journal row storage'
$journal = Replace-ExactOnce $journal '    ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 8)).value = values' (Join-VbaLines @(
    '    values(1, 9) = plan("row")',
    '    ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 9)).value = values'
)) 'journal source row value'
$journal = Replace-ExactOnce $journal '        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 8)).Interior.Color = RGB(255, 199, 206)' '        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 9)).Interior.Color = RGB(255, 199, 206)' 'journal error fill'
$journal = Replace-ExactOnce $journal '        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 8)).Interior.Color = RGB(226, 239, 218)' '        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 9)).Interior.Color = RGB(226, 239, 218)' 'journal changed fill'
$journal = Replace-ExactOnce $journal '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":H" & (JOURNAL_PREVIEW_ROW + 500)).ClearContents' '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & (JOURNAL_PREVIEW_ROW + 500)).ClearContents' 'journal preview clear'
$journal = Replace-ExactOnce $journal '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":H" & (JOURNAL_PREVIEW_ROW + 500)).Interior.Color = RGB(255, 255, 255)' '    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & (JOURNAL_PREVIEW_ROW + 500)).Interior.Color = RGB(255, 255, 255)' 'journal preview clear fill'
$journalPreviewOld = Join-VbaLines @(
    '        mPendingSignature = BuildTransferSignature()',
    '        mPreviewAttempted = True',
    '        mPreviewBlocked = False',
    '        mPreviewBlockedMessage = vbNullString',
    '        SetJournalStatus JText("preview_ready")',
    '        BuildAttractionJournalTransferPreviewStatus = "OK|" & CStr(plans.count)'
)
$journalPreviewNew = Join-VbaLines @(
    '        mPendingSignature = BuildTransferSignature()',
    '        If Left$(mPendingSignature, 16) = "SIGNATURE_ERROR|" Then',
    '            ClearPendingTransfer',
    '            mPreviewAttempted = True',
    '            mPreviewBlocked = True',
    '            mPreviewBlockedMessage = JText("pending_check") & ": " & Mid$(mPendingSignature, 17)',
    '            SetJournalStatus mPreviewBlockedMessage',
    '            BuildAttractionJournalTransferPreviewStatus = "INVALID|" & mPreviewBlockedMessage',
    '            mJournalDirty = False',
    '            Exit Function',
    '        End If',
    '        mPreviewAttempted = True',
    '        mPreviewBlocked = False',
    '        mPreviewBlockedMessage = vbNullString',
    '        SetJournalStatus JText("preview_ready")',
    '        BuildAttractionJournalTransferPreviewStatus = "OK|" & CStr(plans.count)'
)
$journal = Replace-ExactOnce $journal $journalPreviewOld $journalPreviewNew 'journal preview signature error'
$commitMarker = 'Public Function CommitAttractionJournalTransfer(Optional ByVal BypassPrompt As Boolean = False) As String'
$commitStart = $journal.IndexOf($commitMarker, [StringComparison]::Ordinal)
if ($commitStart -lt 0) { throw 'CommitAttractionJournalTransfer function was not found.' }
$commitResultMarker = '    Dim result As String'
$commitResult = $journal.IndexOf($commitResultMarker, $commitStart, [StringComparison]::Ordinal)
if ($commitResult -lt 0) { throw 'Commit result declaration was not found.' }
$journal = $journal.Insert($commitResult + $commitResultMarker.Length, [string][char]10 + '    Dim currentSignature As String')
$commitOld = Join-VbaLines @(
    '    If Len(mPendingSignature) > 0 Then',
    '        If BuildTransferSignature() <> mPendingSignature Then',
    '            ClearJournalPreview ws',
    '            ClearPendingTransfer',
    '            ClearPreviewState',
    '            SetJournalStatus JText("pending_check")',
    '            CommitAttractionJournalTransfer = "INVALID|" & JText("preview_required")',
    '            Exit Function',
    '        End If',
    '    End If'
)
$commitNew = Join-VbaLines @(
    '    If Len(mPendingSignature) > 0 Then',
    '        currentSignature = BuildTransferSignature()',
    '        If Left$(mPendingSignature, 16) = "SIGNATURE_ERROR|" Or Left$(currentSignature, 16) = "SIGNATURE_ERROR|" Or currentSignature <> mPendingSignature Then',
    '            ClearJournalPreview ws',
    '            ClearPendingTransfer',
    '            ClearPreviewState',
    '            SetJournalStatus JText("pending_check")',
    '            CommitAttractionJournalTransfer = "INVALID|" & JText("preview_required")',
    '            Exit Function',
    '        End If',
    '    End If'
)
$journal = Replace-ExactOnce $journal $commitOld $commitNew 'journal commit signature validation'
Write-Vba 'mdlAttractionJournal.bas' $journal

Write-Output 'OPERATOR_WORKFLOW_V2_VBA_PATCH_OK'
