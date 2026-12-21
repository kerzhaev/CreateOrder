[CmdletBinding()]
param(
    [string]$Path = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\mdlAttractionJournal.bas')
)

$resolvedPath = (Resolve-Path -LiteralPath $Path).Path
$encoding = [Text.Encoding]::GetEncoding(1251)
$source = [IO.File]::ReadAllText($resolvedPath, $encoding)

function Normalize-LineEndings([string]$Text) {
    $Text.Trim() -replace "`r?`n", "`r`n"
}

function Replace-Once([string]$Text, [string]$OldText, [string]$NewText, [string]$Label) {
    $oldNormalized = Normalize-LineEndings $OldText
    $newNormalized = Normalize-LineEndings $NewText
    $count = ([regex]::Matches($Text, [regex]::Escape($oldNormalized))).Count
    if ($count -ne 1) { throw "${Label}: expected one match, found $count." }
    $Text.Replace($oldNormalized, $newNormalized)
}

$oldEnsure = @'
Public Sub EnsureAttractionJournalInfrastructure()
    Dim ws As Worksheet
    Dim store As Worksheet
    Dim Created As Boolean

    If mInfrastructureReady Then Exit Sub
    On Error GoTo Failed
    Set ws = GetJournalWorksheet(True, Created)
    Set store = GetJournalStoreWorksheet(True)
    If JournalStoreNeedsConfiguration(store) Then ConfigureJournalStore store
    If JournalWorksheetNeedsConfiguration(ws) Then ConfigureJournalWorksheet ws, Created
    mInfrastructureReady = True
    If mLoadedYear = 0 Then
        LoadJournalMonth
    End If
    Exit Sub
Failed:
    mInfrastructureReady = False
    mLastStatus = "FAIL|" & Err.description
    If Not mHandling Then
        MsgBox mLastStatus, vbCritical, JText("title")
    End If
End Sub
'@

$newEnsure = @'
Public Sub EnsureAttractionJournalInfrastructure()
    Dim ws As Worksheet
    Dim store As Worksheet
    Dim Created As Boolean
    Dim configureJournal As Boolean
    Dim y As Long, m As Long

    If mInfrastructureReady Then Exit Sub
    On Error GoTo Failed
    Set ws = GetJournalWorksheet(True, Created)
    Set store = GetJournalStoreWorksheet(True)

    If Not JournalStoreNeedsConfiguration(store) Then
        configureJournal = JournalWorksheetNeedsConfiguration(ws)
        If Not configureJournal Then
            mInfrastructureReady = True
            If mLoadedYear = 0 Then
                If ReadJournalPeriod(ws, y, m, False) Then
                    mLoadedYear = y
                    mLoadedMonth = m
                End If
            End If
            Exit Sub
        End If
    End If

    If JournalStoreNeedsConfiguration(store) Then ConfigureJournalStore store
    If configureJournal Or JournalWorksheetNeedsConfiguration(ws) Then
        ConfigureJournalWorksheet ws, Created
        configureJournal = True
    End If
    mInfrastructureReady = True
    If mLoadedYear = 0 Then
        If configureJournal Then
            LoadJournalMonth
        ElseIf ReadJournalPeriod(ws, y, m, False) Then
            mLoadedYear = y
            mLoadedMonth = m
        End If
    End If
    Exit Sub
Failed:
    mInfrastructureReady = False
    mLastStatus = "FAIL|" & Err.description
    If Not mHandling Then
        MsgBox mLastStatus, vbCritical, JText("title")
    End If
End Sub
'@

$source = Replace-Once $source $oldEnsure $newEnsure 'EnsureAttractionJournalInfrastructure'
$source = $source.Replace('PersistVisibleJournalToKey mLoadedYear, mLoadedMonth, False', 'PersistVisibleJournalToKey mLoadedYear, mLoadedMonth')
$trueCallCount = ([regex]::Matches($source, [regex]::Escape('PersistVisibleJournalToKey y, m, True'))).Count
if ($trueCallCount -ne 3) { throw "Expected three refresh-layout calls, found $trueCallCount." }
$source = $source.Replace('PersistVisibleJournalToKey y, m, True', 'PersistVisibleJournalToKey y, m')
$source = Replace-Once $source `
    'Private Sub PersistVisibleJournalToKey(ByVal y As Long, ByVal m As Long, Optional ByVal RefreshLayout As Boolean = False)' `
    'Private Sub PersistVisibleJournalToKey(ByVal y As Long, ByVal m As Long)' `
    'PersistVisibleJournalToKey signature'
$source = Replace-Once $source `
    @'
    RemoveMissingStoreRows store, y, m, present
    If RefreshLayout Then
        UpdateMonthDayStyles ws
        SetPrintSettings ws
    End If
End Sub
'@ `
    @'
    RemoveMissingStoreRows store, y, m, present
End Sub
'@ `
    'PersistVisibleJournalToKey refresh block'
$source = Replace-Once $source `
    @'
    mLoadedYear = y
    mLoadedMonth = m
    UpdateMonthDayStyles ws
    SetPrintSettings ws
    mHandling = False
End Sub
'@ `
    @'
    mLoadedYear = y
    mLoadedMonth = m
    UpdateMonthDayStyles ws
    mHandling = False
End Sub
'@ `
    'LoadJournalMonth print settings call'

[IO.File]::WriteAllText($resolvedPath, $source, $encoding)
$hash = (Get-FileHash -LiteralPath $resolvedPath -Algorithm SHA256).Hash
Write-Output "JOURNAL_PREVIEW_GUARD_SOURCE_UPDATED|path=$resolvedPath|sha256=$hash"
