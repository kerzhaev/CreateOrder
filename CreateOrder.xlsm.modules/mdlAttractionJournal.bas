Attribute VB_Name = "mdlAttractionJournal"
Option Explicit

' Attraction journal module. Russian UI strings are assembled from Unicode code
' points so this source remains safe when it is imported into the CP1251 VBA project.

Private Const JOURNAL_SHEET_KEY As String = "journal"
Private Const JOURNAL_STORE_KEY As String = "store"
Private Const JOURNAL_HEADER_ROW As Long = 7
Private Const JOURNAL_FIRST_DATA_ROW As Long = 8
Private Const JOURNAL_LAST_DATA_ROW As Long = 300
Private Const JOURNAL_PREVIEW_ROW As Long = 305
Private Const JOURNAL_FIRST_DAY_COLUMN As Long = 5       ' E
Private Const JOURNAL_LAST_DAY_COLUMN As Long = 35       ' AI
Private Const JOURNAL_TOTAL_COLUMN As Long = 36          ' AJ
Public Const JOURNAL_ACTION_COLUMN As Long = 37          ' AK
Private Const JOURNAL_STATUS_COLUMN As Long = 38         ' AL
Private Const DSO_FIRST_PERIOD_COLUMN As Long = 5         ' E
Private Const DSO_LAST_PERIOD_COLUMN As Long = 52         ' AZ
Private Const STORE_FIRST_DAY_COLUMN As Long = 6          ' F
Private Const STORE_LAST_DAY_COLUMN As Long = 36          ' AJ
Private Const STORE_TOTAL_COLUMN As Long = 37             ' AK
Private Const STORE_ACTION_COLUMN As Long = 38            ' AL
Private Const STORE_UPDATED_COLUMN As Long = 39           ' AM
Private Const STORE_MONTH_LIST_COL As Long = 41           ' AO
Private Const STORE_YEAR_LIST_COL As Long = 42            ' AP
Private Const STORE_ACTION_LIST_COL As Long = 43          ' AQ

Private mHandling As Boolean
Private mLoadedYear As Long
Private mLoadedMonth As Long
Private mPending As Boolean
Private mPendingKey As String
Private mPendingSignature As String
Private mPreviewAttempted As Boolean
Private mPreviewBlocked As Boolean
Private mPreviewBlockedMessage As String
Private mLastStatus As String
Private mInfrastructureReady As Boolean
Private mJournalDirty As Boolean
Private mDeferredCalculationActive As Boolean
Private mDeferredCalculationMode As XlCalculation
Private mDeferredCalculateBeforeSave As Boolean

Private Sub ClearPendingTransfer()
    mPending = False
    mPendingKey = vbNullString
    mPendingSignature = vbNullString
End Sub

Private Sub ClearPreviewState()
    mPreviewAttempted = False
    mPreviewBlocked = False
    mPreviewBlockedMessage = vbNullString
End Sub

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

Public Sub MigrateAttractionJournalTotalsToMacros()
    Dim ws As Worksheet
    Dim y As Long, m As Long, lastDay As Long
    Dim r As Long
    Dim oldHandling As Boolean

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Sub

    lastDay = 31
    If ReadJournalPeriod(ws, y, m, False) Then lastDay = Day(DateSerial(y, m + 1, 0))
    oldHandling = mHandling
    mHandling = True
    For r = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        WriteJournalRowTotal ws, r, CountJournalMarkers(ws, r, lastDay)
    Next r
    mHandling = oldHandling
    Exit Sub
Failed:
    mHandling = oldHandling
    mLastStatus = "FAIL|" & Err.description
    If Not oldHandling Then MsgBox mLastStatus, vbCritical, JText("title")
End Sub

Public Sub OpenAttractionJournal()
    Dim ws As Worksheet
    Dim y As Long, m As Long

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Err.Raise 2101, , "Journal sheet is not available."
    ws.Visible = xlSheetVisible
    ws.Activate
    If Not ReadJournalPeriod(ws, y, m, True) Then Exit Sub
    mHandling = True
    ws.Range("B4").Value2 = MonthNameRu(m)
    ws.Range("D4").Value2 = y
    mHandling = False
    ' Opening the already selected period must not overwrite unsaved visible
    ' edits. Reload only when the period is not the period currently tracked.
    If mLoadedYear = 0 Then
        If GetLastVisibleJournalRow(ws) < JOURNAL_FIRST_DATA_ROW Then LoadJournalMonth
    ElseIf mLoadedYear <> y Or mLoadedMonth <> m Then
        LoadJournalMonth
    End If
    mLoadedYear = y
    mLoadedMonth = m
    mLastStatus = "OK|" & JText("ready")
    Exit Sub
Failed:
    mLastStatus = "FAIL|" & Err.description
    MsgBox mLastStatus, vbCritical, JText("title")
End Sub

Public Sub LoadAttractionJournalLastMonth()
    Dim ws As Worksheet
    Dim previousEvents As Boolean
    Dim lastMonth As Date
    Dim currentYear As Long, currentMonth As Long

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Err.Raise 2101, , "Journal sheet is not available."
    If Not ReadJournalPeriod(ws, currentYear, currentMonth, True) Then Exit Sub
    If mLoadedYear = currentYear And mLoadedMonth = currentMonth Then PersistVisibleJournalToKey currentYear, currentMonth
    lastMonth = DateAdd("m", -1, DateSerial(currentYear, currentMonth, 1))
    previousEvents = Application.EnableEvents
    Application.EnableEvents = False
    ws.Range("B4").Value2 = MonthNameRu(Month(lastMonth))
    ws.Range("D4").Value2 = Year(lastMonth)
    Application.EnableEvents = previousEvents
    OpenAttractionJournal
    ClearPendingTransfer
    ClearPreviewState
    ClearJournalPreview ws
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = previousEvents
    On Error GoTo 0
    MsgBox "Failed to load the previous month: " & Err.Description, vbCritical, JText("title")
End Sub
Public Function IsAttractionJournalActive() As Boolean
    Dim ws As Worksheet

    On Error GoTo NotActive
    If Application.ActiveWorkbook Is Nothing Then Exit Function
    If Not (Application.ActiveWorkbook Is ThisWorkbook) Then Exit Function
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Function
    IsAttractionJournalActive = (Application.ActiveSheet Is ws)
    Exit Function

NotActive:
    IsAttractionJournalActive = False
End Function

Public Sub HandleAttractionJournalActivate()
    Dim ws As Worksheet
    Dim y As Long, m As Long

    If mHandling Then Exit Sub
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Sub
    If Not ReadJournalPeriod(ws, y, m, False) Then Exit Sub

    ' Activation must remain read-only. Do not format, load, calculate or clear
    ' cells here: Excel copy-mode must survive a simple sheet switch.
    mLoadedYear = y
    mLoadedMonth = m
    mLastStatus = "OK|" & JText("ready")
End Sub

Public Sub HandleAttractionJournalChange(ByVal Target As Range)
    Dim ws As Worksheet
    Dim y As Long, m As Long
    Dim hasPeriodChange As Boolean
    Dim hasDataChange As Boolean

    If mHandling Or Target Is Nothing Then Exit Sub
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Sub

    On Error GoTo Failed
    hasPeriodChange = Not Intersect(Target, ws.Range("B4,D4")) Is Nothing
    hasDataChange = Not Intersect(Target, ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 2), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN))) Is Nothing
    If Not hasPeriodChange And Not hasDataChange Then Exit Sub
    mHandling = True
    If Not mDeferredCalculationActive Then Debug.Print "[FIX] Journal calculation deferred until explicit transfer confirmation."
    BeginDeferredJournalCalculation

    If hasPeriodChange Then
        If mLoadedYear > 0 Then PersistVisibleJournalToKey mLoadedYear, mLoadedMonth
        If Not ReadJournalPeriod(ws, y, m, True) Then
            SetJournalStatus JText("bad_period")
            GoTo CleanExit
        End If
        ws.Range("B4").Value2 = MonthNameRu(m)
        ws.Range("D4").Value2 = y
        LoadJournalMonth
        If mPreviewAttempted Then ClearJournalPreview ws
        ClearPendingTransfer
        ClearPreviewState
        mJournalDirty = False
        GoTo CleanExit
    End If

    If hasDataChange Then
        If mLoadedYear = 0 Then
            If ReadJournalPeriod(ws, y, m, False) Then
                mLoadedYear = y
                mLoadedMonth = m
            End If
        End If
        If mPreviewAttempted Then ClearJournalPreview ws
        ClearPendingTransfer
        ClearPreviewState
        mJournalDirty = True
        SetJournalStatus JText("pending_check")
    End If

CleanExit:
    mHandling = False
    Exit Sub
Failed:
    mLastStatus = "FAIL|" & Err.description
    SetJournalStatus mLastStatus
    mHandling = False
End Sub

Private Sub BeginDeferredJournalCalculation()
    If mDeferredCalculationActive Then Exit Sub
    mDeferredCalculationMode = Application.Calculation
    mDeferredCalculateBeforeSave = Application.CalculateBeforeSave
    Application.Calculation = xlCalculationManual
    Application.CalculateBeforeSave = False
    mDeferredCalculationActive = True
    Debug.Print "[FIX] Journal calculation switched to manual for deferred workflow."
End Sub

Private Sub RestoreDeferredJournalCalculation(ByVal CalculateNow As Boolean)
    Dim oldMode As XlCalculation
    Dim oldCalculateBeforeSave As Boolean

    If Not mDeferredCalculationActive Then Exit Sub
    oldMode = mDeferredCalculationMode
    oldCalculateBeforeSave = mDeferredCalculateBeforeSave
    Debug.Print "[FIX] Restoring journal calculation after transfer; CalculateNow=" & CStr(CalculateNow)
    If CalculateNow Then Application.Calculate
    Application.CalculateBeforeSave = oldCalculateBeforeSave
    Application.Calculation = oldMode
    mDeferredCalculationActive = False
    mJournalDirty = False
End Sub

Public Sub AddAttractionJournalEmployees()
    frmAttractionJournalNumberList.Show
End Sub

Public Function BuildAttractionJournalEmployeeListPreview(ByVal raw As String) As String
    Dim ws As Worksheet
    Dim tokens As Collection
    Dim seen As Object
    Dim token As Variant
    Dim pn As String
    Dim reason As String
    Dim staffInfo As Object
    Dim firstRow As Long
    Dim y As Long, m As Long
    Dim total As Long, found As Long, addable As Long
    Dim already As Long, repeated As Long, unknown As Long
    Dim ambiguous As Long, full As Long
    Dim available As Long
    Dim details As String
    Dim stateText As String

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then
        BuildAttractionJournalEmployeeListPreview = "INVALID|Journal sheet is not available."
        Exit Function
    End If
    If Not ReadJournalPeriod(ws, y, m, False) Then
        BuildAttractionJournalEmployeeListPreview = "INVALID|" & JText("bad_period")
        Exit Function
    End If

    Set tokens = ParsePersonalNumberTokensPreserveDuplicates(raw)
    total = tokens.Count
    If total = 0 Then
        BuildAttractionJournalEmployeeListPreview = "INVALID|" & JText("no_numbers")
        Exit Function
    End If

    Set seen = NewTextDictionary
    available = CountEmptyJournalRows(ws)
    For Each token In tokens
        pn = Trim$(CStr(token))
        If seen.Exists(pn) Then
            repeated = repeated + 1
            AppendEmployeeListDetail details, pn & ": " & JText("repeated_input")
            GoTo NextPreviewToken
        End If
        seen.Add pn, True

        Set staffInfo = Nothing
        reason = vbNullString
        If Not FindStaffInfo(pn, staffInfo, reason) Then
            If InStr(1, reason, JText("duplicate_person"), vbTextCompare) > 0 Then
                ambiguous = ambiguous + 1
            Else
                unknown = unknown + 1
            End If
            AppendEmployeeListDetail details, pn & ": " & reason
            GoTo NextPreviewToken
        End If
        found = found + 1

        firstRow = 0
        If FindVisibleJournalRow(ws, pn, firstRow) <> 0 Then
            already = already + 1
            AppendEmployeeListDetail details, pn & ": " & JText("already_added")
        ElseIf available > 0 Then
            addable = addable + 1
            available = available - 1
        Else
            full = full + 1
            AppendEmployeeListDetail details, pn & ": " & JText("journal_full")
        End If
NextPreviewToken:
    Next token

    If addable > 0 Then
        stateText = "READY"
    Else
        stateText = "NOOP"
    End If
    BuildAttractionJournalEmployeeListPreview = stateText & "|" & JournalKey(y, m) & "|" & _
        CStr(total) & "|" & CStr(found) & "|" & CStr(addable) & "|" & _
        CStr(already) & "|" & CStr(repeated) & "|" & CStr(unknown) & "|" & _
        CStr(ambiguous) & "|" & CStr(full) & "|" & CStr(CountEmptyJournalRows(ws)) & "|" & _
        Replace$(details, "|", "/")
    Exit Function
Failed:
    BuildAttractionJournalEmployeeListPreview = "FAIL|" & Err.Description
End Function

Public Sub AddAttractionJournalEmployeesFromList(ByVal raw As String)
    Dim tokens As Collection
    Dim token As Variant
    Dim ws As Worksheet
    Dim y As Long, m As Long
    Dim staffInfo As Object
    Dim staffReason As String
    Dim existingRow As Long
    Dim targetRow As Long
    Dim added As Long
    Dim messages As String

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If Not ReadJournalPeriod(ws, y, m, True) Then Exit Sub
    Set tokens = ParsePersonalNumberTokens(raw)
    If tokens.count = 0 Then
        MsgBox JText("no_numbers"), vbExclamation, JText("title")
        Exit Sub
    End If

    mHandling = True
    For Each token In tokens
        Set staffInfo = Nothing
        staffReason = vbNullString
        If Not FindStaffInfo(CStr(token), staffInfo, staffReason) Then
            messages = messages & CStr(token) & ": " & staffReason & vbCrLf
            GoTo NextToken
        End If
        existingRow = FindVisibleJournalRow(ws, CStr(token), targetRow)
        If existingRow > 0 Then
            messages = messages & CStr(token) & ": " & JText("already_added") & vbCrLf
            GoTo NextToken
        End If

        targetRow = FirstEmptyJournalRow(ws)
        If targetRow = 0 Then
            messages = messages & CStr(token) & ": " & JText("journal_full") & vbCrLf
            GoTo NextToken
        End If

        ws.Cells(targetRow, 1).Value2 = targetRow - JOURNAL_FIRST_DATA_ROW + 1
        ws.Cells(targetRow, 2).Value2 = CStr(staffInfo("rank"))
        ws.Cells(targetRow, 3).Value2 = CStr(staffInfo("fio"))
        ws.Cells(targetRow, 4).NumberFormat = "@"
        ws.Cells(targetRow, 4).Value2 = CStr(token)
        ws.Cells(targetRow, JOURNAL_ACTION_COLUMN).Value2 = JText("update")
        ApplyJournalRowFormatting ws, targetRow
        added = added + 1
NextToken:
    Next token
    PersistVisibleJournalToKey y, m
    If mPreviewAttempted Then ClearJournalPreview ws
    ClearPendingTransfer
    ClearPreviewState
    mJournalDirty = True
    SetJournalStatus JText("pending_check")
    mHandling = False

    If Len(messages) > 0 Then
        MsgBox JText("added_prefix") & CStr(added) & vbCrLf & messages, vbInformation, JText("title")
    Else
        MsgBox JText("added_prefix") & CStr(added), vbInformation, JText("title")
    End If
    Exit Sub
Failed:
    mHandling = False
    mLastStatus = "FAIL|" & Err.description
    MsgBox mLastStatus, vbCritical, JText("title")
End Sub

Public Sub RemoveSelectedAttractionJournalEmployees()
    Dim ws As Worksheet
    Dim selectedObject As Object
    Dim hit As Range
    Dim selectedRows As Collection
    Dim rowNumber As Long
    Dim item As Variant
    Dim y As Long, m As Long
    Dim prompt As String
    Dim names As String
    Dim previousHandling As Boolean

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Err.Raise 2101, , "Journal sheet is not available."
    If Not (Application.ActiveSheet Is ws) Then
        MsgBox t("operator.journal.remove_active_sheet", "Activate the journal sheet first."), vbExclamation, JText("title")
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox t("operator.journal.remove_none", "Select one or more journal rows first."), vbExclamation, JText("title")
        Exit Sub
    End If
    Set selectedObject = Selection
    Set selectedRows = New Collection
    For rowNumber = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        Set hit = Nothing
        On Error Resume Next
        Set hit = Intersect(selectedObject, ws.Rows(rowNumber))
        On Error GoTo Failed
        If Not hit Is Nothing Then
            If Len(CellText(ws.Cells(rowNumber, 4))) > 0 Then
                selectedRows.Add rowNumber
                If selectedRows.count <= 12 Then
                    If Len(names) > 0 Then names = names & vbCrLf
                    names = names & CStr(rowNumber) & ": " & CellText(ws.Cells(rowNumber, 3)) & " (" & CellText(ws.Cells(rowNumber, 4)) & ")"
                End If
            End If
        End If
    Next rowNumber
    If selectedRows.count = 0 Then
        MsgBox t("operator.journal.remove_none", "Select one or more journal rows first."), vbExclamation, JText("title")
        Exit Sub
    End If
    If selectedRows.count > 12 Then names = names & vbCrLf & "..."
    prompt = t("operator.journal.remove_prompt", "Remove the selected employees from the journal?") & vbCrLf & names & vbCrLf & vbCrLf & t("operator.journal.remove_journal_only", "Only the journal is changed; DSO rows are not deleted.")
    If MsgBox(prompt, vbQuestion + vbYesNo, JText("title")) <> vbYes Then Exit Sub
    If Not ReadJournalPeriod(ws, y, m, True) Then Exit Sub

    previousHandling = mHandling
    mHandling = True
    For Each item In selectedRows
        rowNumber = CLng(item)
        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN)).ClearContents
        WriteJournalRowTotal ws, rowNumber, 0
    Next item
    ReindexVisibleJournalRows ws
    PersistVisibleJournalToKey y, m
    If mPreviewAttempted Then ClearJournalPreview ws
    ClearPendingTransfer
    ClearPreviewState
    mJournalDirty = True
    SetJournalStatus JText("pending_check")
    mHandling = previousHandling
    MsgBox tf("operator.journal.remove_done", "Removed from journal: {count}", "{count}", CStr(selectedRows.count)), vbInformation, JText("title")
    Exit Sub
Failed:
    mHandling = previousHandling
    mLastStatus = "FAIL|" & Err.description
    MsgBox mLastStatus, vbCritical, JText("title")
End Sub

Private Sub ReindexVisibleJournalRows(ByVal ws As Worksheet)
    Dim rowNumber As Long
    Dim indexNumber As Long
    If ws Is Nothing Then Exit Sub
    indexNumber = 0
    For rowNumber = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        If Len(CellText(ws.Cells(rowNumber, 4))) > 0 Then
            indexNumber = indexNumber + 1
            ws.Cells(rowNumber, 1).Value2 = indexNumber
        Else
            ws.Cells(rowNumber, 1).ClearContents
            WriteJournalRowTotal ws, rowNumber, 0
        End If
    Next rowNumber
End Sub

Public Sub BuildAttractionJournalTransferPreview()
    Dim result As String

    result = BuildAttractionJournalTransferPreviewStatus()
    If Left$(result, 3) = "OK|" And result <> "OK|EMPTY" Then
        FocusAttractionJournalPreview
    End If
End Sub

Public Function BuildAttractionJournalTransferPreviewStatus() As String
    Dim ws As Worksheet
    Dim plans As Collection
    Dim Blocked As Boolean
    Dim y As Long, m As Long
    Dim plan As Object
    Dim previewRow As Long
    Dim VisibleCount As Long

    On Error GoTo Failed
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then GoTo FailedResult
    BeginDeferredJournalCalculation
    ClearJournalPreview ws
    ClearPreviewState
    If Not ReadJournalPeriod(ws, y, m, True) Then GoTo FailedResult
    mHandling = True
    NormalizeChangedJournalRows ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 2), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN))
    PersistVisibleJournalToKey y, m
    Set plans = BuildTransferPlans(ws, y, m, Blocked, VisibleCount)
    WriteJournalPreviewHeader ws
    previewRow = JOURNAL_PREVIEW_ROW + 1
    For Each plan In plans
        WriteJournalPreviewRow ws, previewRow, plan
        previewRow = previewRow + 1
    Next plan
    mHandling = False

    If VisibleCount = 0 Then
        ClearPendingTransfer
        mPreviewAttempted = True
        mPreviewBlocked = True
        mPreviewBlockedMessage = JText("nothing_to_transfer")
        SetJournalStatus JText("nothing_to_transfer")
        BuildAttractionJournalTransferPreviewStatus = "OK|EMPTY"
    ElseIf Blocked Then
        ClearPendingTransfer
        mPreviewAttempted = True
        mPreviewBlocked = True
        mPreviewBlockedMessage = JText("blocked") & ". " & JText("pending_check")
        SetJournalStatus JText("blocked")
        BuildAttractionJournalTransferPreviewStatus = "INVALID|" & CStr(plans.count)
    Else
        mPending = True
        mPendingKey = JournalKey(y, m)
        mPendingSignature = BuildTransferSignature()
        If Left$(mPendingSignature, 16) = "SIGNATURE_ERROR|" Then
            ClearPendingTransfer
            mPreviewAttempted = True
            mPreviewBlocked = True
            mPreviewBlockedMessage = JText("pending_check") & ": " & Mid$(mPendingSignature, 17)
            SetJournalStatus mPreviewBlockedMessage
            BuildAttractionJournalTransferPreviewStatus = "INVALID|" & mPreviewBlockedMessage
            mJournalDirty = False
            Exit Function
        End If
        mPreviewAttempted = True
        mPreviewBlocked = False
        mPreviewBlockedMessage = vbNullString
        SetJournalStatus JText("preview_ready")
        BuildAttractionJournalTransferPreviewStatus = "OK|" & CStr(plans.count)
    End If
    mJournalDirty = False
    Debug.Print "[FIX] Journal preview completed; calculation remains deferred until transfer confirmation."
    Exit Function

FailedResult:
    mHandling = False
    ClearPendingTransfer
    ClearPreviewState
    If Not ws Is Nothing Then ClearJournalPreview ws
    SetJournalStatus JText("bad_period")
    mJournalDirty = False
    Debug.Print "[FIX] Journal preview rejected; calculation remains deferred until transfer confirmation."
    BuildAttractionJournalTransferPreviewStatus = "INVALID|period"
    Exit Function
Failed:
    mHandling = False
    ClearPendingTransfer
    ClearPreviewState
    If Not ws Is Nothing Then ClearJournalPreview ws
    mLastStatus = "FAIL|" & Err.description
    SetJournalStatus mLastStatus
    mJournalDirty = False
    Debug.Print "[FIX] Journal preview failed; calculation remains deferred until transfer confirmation."
    BuildAttractionJournalTransferPreviewStatus = mLastStatus
End Function

Public Function GetAttractionJournalPreviewSummary() As String
    Dim ws As Worksheet
    Dim y As Long, m As Long
    Dim rowNumber As Long
    Dim totalCount As Long, addCount As Long, changeCount As Long
    Dim unchangedCount As Long, skipCount As Long, errorCount As Long
    Dim resultText As String
    Dim beforeText As String

    On Error GoTo Failed
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Function
    If Not ReadJournalPeriod(ws, y, m, False) Then Exit Function
    For rowNumber = JOURNAL_PREVIEW_ROW + 1 To JOURNAL_PREVIEW_ROW + 500
        If Len(CellText(ws.Cells(rowNumber, 1))) = 0 Then Exit For
        totalCount = totalCount + 1
        resultText = CellText(ws.Cells(rowNumber, 7))
        beforeText = CellText(ws.Cells(rowNumber, 3))
        If StrComp(resultText, JText("blocked"), vbTextCompare) = 0 Then
            errorCount = errorCount + 1
        ElseIf StrComp(resultText, JText("skipped_reason"), vbTextCompare) = 0 Then
            skipCount = skipCount + 1
        ElseIf StrComp(resultText, JText("will_change"), vbTextCompare) = 0 Then
            If Len(beforeText) = 0 Then
                addCount = addCount + 1
            Else
                changeCount = changeCount + 1
            End If
        ElseIf StrComp(resultText, JText("no_change"), vbTextCompare) = 0 Then
            unchangedCount = unchangedCount + 1
        Else
            errorCount = errorCount + 1
        End If
    Next rowNumber
    GetAttractionJournalPreviewSummary = "period=" & Format$(y, "0000") & "-" & Format$(m, "00") & _
        "|total=" & CStr(totalCount) & "|add=" & CStr(addCount) & "|change=" & CStr(changeCount) & _
        "|unchanged=" & CStr(unchangedCount) & "|skip=" & CStr(skipCount) & "|errors=" & CStr(errorCount)
    Exit Function
Failed:
    GetAttractionJournalPreviewSummary = vbNullString
End Function

Public Function IsAttractionJournalPreviewError(ByVal rawResult As String) As Boolean
    IsAttractionJournalPreviewError = (StrComp(Trim$(rawResult), JText("blocked"), vbTextCompare) = 0)
End Function

Public Sub FocusAttractionJournalPreview()
    Dim ws As Worksheet

    On Error GoTo SafeExit
    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Sub
    ws.Activate
    Application.Goto ws.Range("A" & CStr(JOURNAL_PREVIEW_ROW)), True

SafeExit:
End Sub

Public Sub ConfirmAttractionJournalTransfer()
    Dim result As String
    result = CommitAttractionJournalTransfer(False)
    If Left$(result, 2) = "OK" Then
        MsgBox result, vbInformation, JText("title")
    ElseIf Left$(result, 8) = "INVALID|" Then
        MsgBox Mid$(result, 9), vbExclamation, JText("title")
    ElseIf Left$(result, 7) <> "CANCEL|" Then
        MsgBox result, vbCritical, JText("title")
    End If
End Sub

Public Function CommitAttractionJournalTransfer(Optional ByVal BypassPrompt As Boolean = False) As String
    Dim ws As Worksheet
    Dim wsDso As Worksheet
    Dim y As Long, m As Long
    Dim plans As Collection
    Dim Blocked As Boolean
    Dim VisibleCount As Long
    Dim plan As Object
    Dim snapshots As Collection
    Dim addedRows As Collection
    Dim changedCount As Long, addedCount As Long, skippedCount As Long, unchangedCount As Long
    Dim oldCalc As XlCalculation
    Dim oldEvents As Boolean, oldScreenUpdating As Boolean, oldAlerts As Boolean
    Dim oldCalculateBeforeSave As Boolean
    Dim oldStatusBar As Variant
    Dim settingsCaptured As Boolean
    Dim deferredWasActive As Boolean
    Dim deferredCalculationMode As XlCalculation
    Dim deferredCalculateBeforeSave As Boolean
    Dim snapshotSheet As Worksheet
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim failureSource As String
    Dim result As String
    Dim currentSignature As String

    On Error GoTo Failed
    oldCalc = Application.Calculation
    oldEvents = Application.EnableEvents
    oldScreenUpdating = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldCalculateBeforeSave = Application.CalculateBeforeSave
    oldStatusBar = Application.StatusBar
    settingsCaptured = True
    deferredWasActive = mDeferredCalculationActive
    If deferredWasActive Then
        deferredCalculationMode = mDeferredCalculationMode
        deferredCalculateBeforeSave = mDeferredCalculateBeforeSave
    End If
    EnsureAttractionJournalInfrastructure
    Set ws = GetJournalWorksheet(False)
    If Not ReadJournalPeriod(ws, y, m, True) Then GoTo FailedResult
    If Not mPending Or mPendingKey <> JournalKey(y, m) Then
        If mPreviewAttempted And mPreviewBlocked Then
            Debug.Print "[FIX] Confirm rejected after blocked journal preview."
            If Len(mPreviewBlockedMessage) = 0 Then mPreviewBlockedMessage = JText("blocked") & ". " & JText("pending_check")
            CommitAttractionJournalTransfer = "INVALID|" & mPreviewBlockedMessage
        Else
            CommitAttractionJournalTransfer = "INVALID|" & JText("preview_required")
        End If
        Exit Function
    End If
    If Len(mPendingSignature) > 0 Then
        currentSignature = BuildTransferSignature()
        If Left$(mPendingSignature, 16) = "SIGNATURE_ERROR|" Or Left$(currentSignature, 16) = "SIGNATURE_ERROR|" Or currentSignature <> mPendingSignature Then
            ClearJournalPreview ws
            ClearPendingTransfer
            ClearPreviewState
            SetJournalStatus JText("pending_check")
            CommitAttractionJournalTransfer = "INVALID|" & JText("preview_required")
            Exit Function
        End If
    End If
    If Not BypassPrompt Then
        If MsgBox(JText("confirm_prompt"), vbQuestion + vbYesNo, JText("title")) <> vbYes Then
            CommitAttractionJournalTransfer = "CANCEL|" & JText("cancelled")
            Exit Function
        End If
    End If

    BeginDeferredJournalCalculation
    mHandling = True
    NormalizeChangedJournalRows ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 2), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN))
    PersistVisibleJournalToKey y, m
    Set plans = BuildTransferPlans(ws, y, m, Blocked, VisibleCount)
    If Blocked Or VisibleCount = 0 Then
        mHandling = False
        ClearPendingTransfer
        ClearPreviewState
        RestoreDeferredJournalCalculation True
        CommitAttractionJournalTransfer = "INVALID|" & JText("blocked")
        Exit Function
    End If
    Set wsDso = GetDsoWorksheet()
    If wsDso Is Nothing Then Err.Raise 2102, , "DSO sheet is not available."

    Set snapshots = New Collection
    Set addedRows = New Collection
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.CalculateBeforeSave = False
    Set snapshotSheet = CreateTransferSnapshotSheet(wsDso)

    For Each plan In plans
        If CBool(plan("skip")) Then
            skippedCount = skippedCount + 1
        ElseIf Not CBool(plan("changed")) Then
            unchangedCount = unchangedCount + 1
        Else
            ApplyTransferPlanItem wsDso, plan, snapshots, addedRows, snapshotSheet
            If CBool(plan("is_new")) Then
                addedCount = addedCount + 1
            Else
                changedCount = changedCount + 1
            End If
        End If
    Next plan

    DeleteTransferSnapshotSheet snapshotSheet
    Set snapshotSheet = Nothing
    mHandling = False
    ClearPendingTransfer
    ClearPreviewState
    RestoreDeferredJournalCalculation True
    If settingsCaptured Then
        If deferredWasActive Then
            Application.Calculation = deferredCalculationMode
            Application.CalculateBeforeSave = deferredCalculateBeforeSave
        Else
            Application.Calculation = oldCalc
            Application.CalculateBeforeSave = oldCalculateBeforeSave
        End If
        Application.DisplayAlerts = oldAlerts
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEvents
        Application.StatusBar = oldStatusBar
    End If
    result = "OK|" & JText("result") & ": " & JText("changed") & "=" & CStr(changedCount) & "; " & _
             JText("added") & "=" & CStr(addedCount) & "; " & JText("skipped") & "=" & CStr(skippedCount) & "; " & _
             JText("unchanged") & "=" & CStr(unchangedCount)
    SetJournalStatus result
    CommitAttractionJournalTransfer = result
    Exit Function

FailedResult:
    failureNumber = 2100
    failureSource = "CommitAttractionJournalTransfer"
    failureDescription = JText("bad_period")
    GoTo Failed
Failed:
    If Len(failureDescription) = 0 Then
        failureNumber = Err.Number
        failureDescription = Err.Description
        failureSource = Err.Source
    End If
    If Len(failureDescription) = 0 Then failureDescription = JText("transfer_failed")
    On Error Resume Next
    RollbackTransferSnapshots wsDso, snapshots, addedRows
    DeleteTransferSnapshotSheet snapshotSheet
    Set snapshotSheet = Nothing
    RestoreDeferredJournalCalculation False
    If settingsCaptured Then
        ' A failed transfer must preserve the state that existed when
        ' confirmation started so the operator can correct the row and retry.
        Application.Calculation = oldCalc
        Application.CalculateBeforeSave = oldCalculateBeforeSave
        Application.DisplayAlerts = oldAlerts
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEvents
        Application.StatusBar = oldStatusBar
    End If
    mHandling = False
    ClearPendingTransfer
    ClearPreviewState
    On Error GoTo 0
    mLastStatus = "FAIL|" & failureDescription
    SetJournalStatus mLastStatus
    CommitAttractionJournalTransfer = mLastStatus
End Function

Public Sub HandleAttractionJournalBeforeSave()
    On Error Resume Next
    RestoreDeferredJournalCalculation False
    On Error GoTo 0
End Sub

Public Sub HandleAttractionJournalBeforeClose()
    On Error Resume Next
    RestoreDeferredJournalCalculation False
    On Error GoTo 0
End Sub

Public Sub CancelAttractionJournalTransfer()
    Dim ws As Worksheet
    Set ws = GetJournalWorksheet(False)
    If Not ws Is Nothing Then ClearJournalPreview ws
    ClearPendingTransfer
    ClearPreviewState
    RestoreDeferredJournalCalculation False
    SetJournalStatus JText("cancelled")
End Sub

Public Function GetAttractionJournalLastStatus() As String
    GetAttractionJournalLastStatus = mLastStatus
End Function

Private Function GetJournalWorksheet(ByVal CreateIfMissing As Boolean, Optional ByRef Created As Boolean = False) As Worksheet
    Dim ws As Worksheet
    Created = False
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(JText("sheet"))
    On Error GoTo 0
    If ws Is Nothing And CreateIfMissing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        ws.Name = JText("sheet")
        Created = True
    End If
    Set GetJournalWorksheet = ws
End Function

Public Sub RefreshAttractionJournalLayout()
    Dim ws As Worksheet
    Dim store As Worksheet
    Dim Created As Boolean
    Dim y As Long, m As Long
    Dim hasPeriod As Boolean
    Dim previousHandling As Boolean
    Dim previousEvents As Boolean

    On Error GoTo Failed
    previousHandling = mHandling
    previousEvents = Application.EnableEvents
    mHandling = True
    Application.EnableEvents = False

    Set ws = GetJournalWorksheet(True, Created)
    Set store = GetJournalStoreWorksheet(True)
    hasPeriod = ReadJournalPeriod(ws, y, m, False)
    If Not hasPeriod Then
        y = Year(Date)
        m = Month(Date)
    End If

    ConfigureJournalStore store
    mLoadedYear = y
    mLoadedMonth = m
    ConfigureJournalWorksheet ws, True
    LoadJournalMonth
    ws.Rows("305:805").Hidden = True
    ApplyJournalFreezePanes ws
    mInfrastructureReady = True
    mLastStatus = "OK|" & JText("ready")
    Application.EnableEvents = previousEvents
    mHandling = previousHandling
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = previousEvents
    mHandling = previousHandling
    mLastStatus = "FAIL|" & Err.Description
    On Error GoTo 0
End Sub

Private Function JournalWorksheetNeedsConfiguration(ByVal ws As Worksheet) As Boolean
    If ws Is Nothing Then
        JournalWorksheetNeedsConfiguration = True
        Exit Function
    End If

    JournalWorksheetNeedsConfiguration = (Len(CellText(ws.Range("A1"))) = 0 Or _
                                          CellText(ws.Cells(JOURNAL_HEADER_ROW, 5)) <> "1" Or _
                                          Len(CellText(ws.Cells(JOURNAL_HEADER_ROW, 39))) > 0 Or _
                                          Len(CellText(ws.Cells(JOURNAL_HEADER_ROW, JOURNAL_STATUS_COLUMN))) = 0 Or _
                                          Not HasValidPeriodDropdown(ws))
End Function

Private Function HasValidPeriodDropdown(ByVal ws As Worksheet) As Boolean
    Dim dvType As Long
    On Error GoTo Missing
    dvType = ws.Range("B4").Validation.Type
    If dvType <> xlValidateList Then Exit Function
    dvType = ws.Range("D4").Validation.Type
    If dvType <> xlValidateList Then Exit Function
    HasValidPeriodDropdown = True
Missing:
End Function

Private Function JournalStoreNeedsConfiguration(ByVal ws As Worksheet) As Boolean
    If ws Is Nothing Then
        JournalStoreNeedsConfiguration = True
        Exit Function
    End If

    JournalStoreNeedsConfiguration = (Len(CellText(ws.Cells(1, 1))) = 0 Or _
                                      StrComp(CellText(ws.Cells(1, 6)), "Basis", vbTextCompare) = 0 Or _
                                      StrComp(CellText(ws.Cells(1, STORE_UPDATED_COLUMN)), "UpdatedAt", vbTextCompare) <> 0 Or _
                                      Len(CellText(ws.Cells(1, STORE_MONTH_LIST_COL))) = 0 Or _
                                      Len(CellText(ws.Cells(1, STORE_YEAR_LIST_COL))) = 0 Or _
                                      Len(CellText(ws.Cells(1, STORE_ACTION_LIST_COL))) = 0)
End Function

Private Function GetJournalStoreWorksheet(ByVal CreateIfMissing As Boolean) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(JText("store_sheet"))
    On Error GoTo 0
    If ws Is Nothing And CreateIfMissing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        ws.Name = JText("store_sheet")
        ws.Visible = xlSheetVeryHidden
    End If
    Set GetJournalStoreWorksheet = ws
End Function

Private Sub ConfigureJournalStore(ByVal ws As Worksheet)
    Dim i As Long
    Dim headers As Variant
    Dim baseYear As Long

    If ws Is Nothing Then Exit Sub
    ' Idempotent migration from the legacy 40-column schema (F=Basis)
    If StrComp(CellText(ws.Cells(1, 6)), "Basis", vbTextCompare) = 0 Then
        ws.Columns(6).Delete
    End If
    headers = Array("Year", "Month", "PersonalNumber", "Rank", "FIO")
    For i = 0 To UBound(headers)
        ws.Cells(1, i + 1).Value2 = headers(i)
    Next i
    For i = 1 To 31
        ws.Cells(1, STORE_FIRST_DAY_COLUMN + i - 1).Value2 = "Day" & CStr(i)
    Next i
    ws.Cells(1, STORE_TOTAL_COLUMN).Value2 = "Total"
    ws.Cells(1, STORE_ACTION_COLUMN).Value2 = "Action"
    ws.Cells(1, STORE_UPDATED_COLUMN).Value2 = "UpdatedAt"
    If StrComp(CellText(ws.Cells(1, 40)), "UpdatedAt", vbTextCompare) = 0 Then
        ws.Columns(40).ClearContents
    End If
    ws.Columns(3).NumberFormat = "@"

    ' Static helper lists for locale-independent DataValidation dropdowns
    For i = 1 To 12
        ws.Cells(i, STORE_MONTH_LIST_COL).NumberFormat = "@"
        ws.Cells(i, STORE_MONTH_LIST_COL).Value2 = MonthNameRu(i)
    Next i
    baseYear = Year(Date)
    For i = 1 To 7
        ws.Cells(i, STORE_YEAR_LIST_COL).NumberFormat = "0"
        ws.Cells(i, STORE_YEAR_LIST_COL).Value2 = baseYear - 3 + i
    Next i
    ws.Cells(1, STORE_ACTION_LIST_COL).Value2 = JText("update")
    ws.Cells(2, STORE_ACTION_LIST_COL).Value2 = JText("clear")
    ws.Cells(3, STORE_ACTION_LIST_COL).Value2 = JText("skip")
End Sub

Private Sub ConfigureJournalWorksheet(ByVal ws As Worksheet, ByVal Created As Boolean)
    Dim i As Long
    Dim c As Long
    Dim y As Long, m As Long
    Dim isLegacyLayout As Boolean
    Dim gridRange As Range
    Dim headerRange As Range
    Dim dividerRange As Range
    Dim store As Worksheet

    If ws Is Nothing Then Exit Sub
    mHandling = True
    isLegacyLayout = (CellText(ws.Cells(JOURNAL_HEADER_ROW, 5)) <> "1" Or _
                      Len(CellText(ws.Cells(JOURNAL_HEADER_ROW, 39))) > 0 Or _
                      Len(CellText(ws.Range("A1"))) = 0)
    If Not ReadJournalPeriod(ws, y, m, False) Then
        y = Year(Date)
        m = Month(Date)
    End If

    If Created Or isLegacyLayout Then
        ws.Range("A1:AM" & CStr(JOURNAL_PREVIEW_ROW - 1)).UnMerge
        ws.Range("A1:AM" & CStr(JOURNAL_PREVIEW_ROW - 1)).ClearContents
        ws.Range("A1:AM" & CStr(JOURNAL_PREVIEW_ROW - 1)).Borders.LineStyle = xlNone
        ws.Range("A1:AM" & CStr(JOURNAL_PREVIEW_ROW - 1)).Interior.ColorIndex = xlColorIndexNone
        On Error Resume Next
        ws.Columns(39).UnMerge
        ws.Columns(39).Clear
        On Error GoTo 0
    End If

    ' Base font and row styling
    ws.Range("A1:AL" & CStr(JOURNAL_LAST_DATA_ROW)).Font.Name = "Segoe UI"
    ws.Range("A1:AL" & CStr(JOURNAL_LAST_DATA_ROW)).Font.Size = 9.5
    ws.Range("A1:AL" & CStr(JOURNAL_LAST_DATA_ROW)).Font.Color = RGB(31, 41, 55)

    ' Title banner (Row 1)
    ws.Range("A1:AL1").Merge
    ws.Range("A1").Value2 = JText("title_long")
    With ws.Range("A1:AL1")
        .Interior.Color = RGB(31, 78, 120)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 13
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .WrapText = False
    End With
    ws.Rows(1).RowHeight = 28

    ' Subtitle bar (Row 2)
    ws.Range("A2:AL2").Merge
    ws.Range("A2").Value2 = JText("subtitle")
    With ws.Range("A2:AL2")
        .Interior.Color = RGB(235, 241, 248)
        .Font.Color = RGB(47, 85, 151)
        .Font.Italic = False
        .Font.Bold = False
        .Font.Size = 9.5
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .WrapText = False
    End With
    ws.Rows(2).RowHeight = 20

    ' Spacer row (Row 3)
    ws.Range("A3:AL3").Merge
    ws.Range("A3").Value2 = vbNullString
    ws.Range("A3:AL3").Interior.Color = RGB(255, 255, 255)
    ws.Rows(3).RowHeight = 6

    ' Control bar (Row 4)
    ws.Range("A4:AL4").Interior.Color = RGB(247, 249, 252)
    ws.Rows(4).RowHeight = 26
    With ws.Range("A4")
        .Value2 = JText("month") & ":"
        .Font.Bold = True
        .Font.Size = 9.5
        .Font.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("B4")
        .NumberFormat = "@"
        .Value2 = MonthNameRu(m)
        .Interior.Color = RGB(255, 249, 219)
        .Font.Bold = True
        .Font.Size = 10
        .Font.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(47, 85, 151)
    End With
    With ws.Range("C4")
        .Value2 = JText("year") & ":"
        .Font.Bold = True
        .Font.Size = 9.5
        .Font.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With
    With ws.Range("D4")
        .NumberFormat = "0"
        .Value2 = y
        .Interior.Color = RGB(255, 249, 219)
        .Font.Bold = True
        .Font.Size = 10
        .Font.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(47, 85, 151)
    End With
    ws.Range("E4:F4").Merge
    With ws.Range("E4")
        .Value2 = JText("status") & ":"
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(89, 89, 89)
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With
    ws.Range("G4:AL4").Merge
    With ws.Range("G4")
        .Value2 = JText("ready")
        .Font.Bold = False
        .Font.Size = 9.5
        .Font.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .WrapText = True
    End With

    ' Instructions legend (Row 5)
    ws.Range("A5:AL5").Merge
    ws.Range("A5").Value2 = JText("instructions")
    With ws.Range("A5:AL5")
        .Interior.Color = RGB(242, 246, 250)
        .Font.Color = RGB(80, 88, 100)
        .Font.Italic = False
        .Font.Size = 8.5
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .WrapText = True
    End With
    ws.Rows(5).RowHeight = 22

    ' Group header band (Row 6)
    ws.Range("A6:D6").Merge
    ws.Range("A6").Value2 = JText("person")
    ws.Range("A6:D6").Interior.Color = RGB(47, 85, 151)
    ws.Range("E6:AI6").Merge
    ws.Range("E6").Value2 = JText("days_of_month")
    ws.Range("E6:AI6").Interior.Color = RGB(56, 98, 168)
    ws.Range("AJ6:AL6").Merge
    ws.Range("AJ6").Value2 = JText("journal_result")
    ws.Range("AJ6:AL6").Interior.Color = RGB(47, 85, 151)
    With ws.Range("A6:AL6")
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 9.5
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(6).RowHeight = 22

    ' Column header band (Row 7)
    ws.Cells(JOURNAL_HEADER_ROW, 1).Value2 = JText("number")
    ws.Cells(JOURNAL_HEADER_ROW, 2).Value2 = JText("rank")
    ws.Cells(JOURNAL_HEADER_ROW, 3).Value2 = JText("fio")
    ws.Cells(JOURNAL_HEADER_ROW, 4).Value2 = JText("personal_number")
    For i = 1 To 31
        ws.Cells(JOURNAL_HEADER_ROW, JOURNAL_FIRST_DAY_COLUMN + i - 1).Value2 = i
    Next i
    ws.Cells(JOURNAL_HEADER_ROW, JOURNAL_TOTAL_COLUMN).Value2 = JText("total_days")
    ws.Cells(JOURNAL_HEADER_ROW, JOURNAL_ACTION_COLUMN).Value2 = JText("action")
    ws.Cells(JOURNAL_HEADER_ROW, JOURNAL_STATUS_COLUMN).Value2 = JText("validation")

    Set headerRange = ws.Range(ws.Cells(JOURNAL_HEADER_ROW, 1), ws.Cells(JOURNAL_HEADER_ROW, JOURNAL_STATUS_COLUMN))
    With headerRange
        .Interior.Color = RGB(217, 226, 243)
        .Font.Color = RGB(31, 56, 100)
        .Font.Bold = True
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Rows(JOURNAL_HEADER_ROW).RowHeight = 30

    ' Bulk data-grid styling (fast, no 293-row formatting loop)
    Set gridRange = ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 1), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN))
    gridRange.RowHeight = 21
    gridRange.VerticalAlignment = xlCenter
    gridRange.WrapText = False
    ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 1), ws.Cells(JOURNAL_LAST_DATA_ROW, 1)).HorizontalAlignment = xlCenter
    With ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 2), ws.Cells(JOURNAL_LAST_DATA_ROW, 3))
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
    With ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 4), ws.Cells(JOURNAL_LAST_DATA_ROW, 4))
        .NumberFormat = "@"
        .HorizontalAlignment = xlCenter
    End With
    With ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_FIRST_DAY_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_LAST_DAY_COLUMN))
        .NumberFormat = "@"
        .HorizontalAlignment = xlCenter
    End With
    With ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_TOTAL_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_TOTAL_COLUMN))
        .NumberFormat = "0"
        .HorizontalAlignment = xlCenter
        .Font.Bold = True
    End With
    ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_ACTION_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_ACTION_COLUMN)).HorizontalAlignment = xlCenter
    With ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_STATUS_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN))
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With

    ' Grid borders + navy section dividers
    With ws.Range(ws.Cells(6, 1), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(208, 215, 226)
    End With
    With headerRange.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(47, 85, 151)
    End With
    Set dividerRange = ws.Range(ws.Cells(6, 4), ws.Cells(JOURNAL_LAST_DATA_ROW, 4))
    With dividerRange.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(47, 85, 151)
    End With
    Set dividerRange = ws.Range(ws.Cells(6, JOURNAL_LAST_DAY_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_LAST_DAY_COLUMN))
    With dividerRange.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(47, 85, 151)
    End With

    ' Column widths
    ws.Columns(1).ColumnWidth = 7.5
    ws.Columns(2).ColumnWidth = 18
    ws.Columns(3).ColumnWidth = 32
    ws.Columns(4).ColumnWidth = 15
    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        ws.Columns(c).ColumnWidth = 3.8
    Next c
    ws.Columns(JOURNAL_TOTAL_COLUMN).ColumnWidth = 10.5
    ws.Columns(JOURNAL_ACTION_COLUMN).ColumnWidth = 16.5
    ws.Columns(JOURNAL_STATUS_COLUMN).ColumnWidth = 38

    Set store = GetJournalStoreWorksheet(True)
    ApplyJournalValidations ws, store
    UpdateMonthDayStyles ws
    RemoveJournalButtons ws
    SetPrintSettings ws
    ApplyJournalFreezePanes ws
    mHandling = False
End Sub

Private Sub EnsureWorkbookListName(ByVal nameText As String, ByVal refersToFormula As String)
    On Error Resume Next
    ThisWorkbook.Names(nameText).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nameText, RefersTo:=refersToFormula
End Sub

Private Sub ApplyJournalValidations(ByVal ws As Worksheet, ByVal store As Worksheet)
    If ws Is Nothing Or store Is Nothing Then Exit Sub

    EnsureWorkbookListName "JournalMonths", "='" & store.Name & "'!$AO$1:$AO$12"
    EnsureWorkbookListName "JournalYears", "='" & store.Name & "'!$AP$1:$AP$7"
    EnsureWorkbookListName "JournalActions", "='" & store.Name & "'!$AQ$1:$AQ$3"

    ws.Range("B4").Validation.Delete
    With ws.Range("B4").Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:="=JournalMonths"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = False
    End With

    ws.Range("D4").Validation.Delete
    With ws.Range("D4").Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Operator:=xlBetween, Formula1:="=JournalYears"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = False
    End With

    With ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_ACTION_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_ACTION_COLUMN)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:="=JournalActions"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = False
        .ShowError = True
    End With
End Sub

Private Sub ApplyJournalFreezePanes(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    If Application.ActiveWindow Is Nothing Then Exit Sub
    If Not (Application.ActiveSheet Is ws) Then Exit Sub
    Application.ActiveWindow.FreezePanes = False
    Application.ActiveWindow.SplitColumn = 4
    Application.ActiveWindow.SplitRow = JOURNAL_HEADER_ROW
    Application.ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub ApplyJournalRowFormatting(ByVal ws As Worksheet, ByVal rowNumber As Long)
    If ws Is Nothing Then Exit Sub
    ws.Rows(rowNumber).RowHeight = 21
    ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN)).VerticalAlignment = xlCenter
    ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN)).WrapText = False
    WriteJournalRowTotal ws, rowNumber, CountJournalMarkers(ws, rowNumber)
    ws.Cells(rowNumber, JOURNAL_TOTAL_COLUMN).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(rowNumber, JOURNAL_FIRST_DAY_COLUMN), ws.Cells(rowNumber, JOURNAL_LAST_DAY_COLUMN)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(rowNumber, JOURNAL_FIRST_DAY_COLUMN), ws.Cells(rowNumber, JOURNAL_LAST_DAY_COLUMN)).NumberFormat = "@"
    ws.Cells(rowNumber, JOURNAL_ACTION_COLUMN).HorizontalAlignment = xlCenter
End Sub

Private Sub WriteJournalRowTotal(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal dayCount As Long)
    If ws Is Nothing Then Exit Sub
    If dayCount < 0 Then dayCount = 0
    If dayCount = 0 And Len(CellText(ws.Cells(rowNumber, 4))) = 0 Then
        ws.Cells(rowNumber, JOURNAL_TOTAL_COLUMN).ClearContents
    Else
        ws.Cells(rowNumber, JOURNAL_TOTAL_COLUMN).Value2 = dayCount
    End If
End Sub

Private Function CountJournalMarkers(ByVal ws As Worksheet, ByVal rowNumber As Long, Optional ByVal lastDay As Long = 31) As Long
    Dim c As Long
    Dim dayNumber As Long
    Dim ok As Boolean
    Dim Reason As String
    Dim marker As String

    If ws Is Nothing Then Exit Function
    If lastDay < 0 Then lastDay = 0
    If lastDay > 31 Then lastDay = 31
    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        dayNumber = c - JOURNAL_FIRST_DAY_COLUMN + 1
        If dayNumber > lastDay Then Exit For
        marker = NormalizeJournalMarker(ws.Cells(rowNumber, c), ok, Reason)
        If ok And (marker = "+" Or marker = "1") Then CountJournalMarkers = CountJournalMarkers + 1
    Next c
End Function

Private Sub RemoveJournalButtons(ByVal ws As Worksheet)
    Dim names As Variant
    Dim i As Long

    If ws Is Nothing Then Exit Sub
    names = Array("ajAddEmployees", "ajPreview", "ajConfirm", "ajCancel")
    For i = LBound(names) To UBound(names)
        On Error Resume Next
        ws.Shapes(CStr(names(i))).Delete
        On Error GoTo 0
    Next i
End Sub

Private Sub SetPrintSettings(ByVal ws As Worksheet)
    Dim lastRow As Long
    lastRow = GetLastVisibleJournalRow(ws)
    If lastRow < JOURNAL_FIRST_DATA_ROW Then lastRow = JOURNAL_FIRST_DATA_ROW
    lastRow = lastRow + 4
    RemoveJournalPrintAreaNames ws
    With ws.PageSetup
        .Orientation = xlLandscape
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .Zoom = False
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, JOURNAL_STATUS_COLUMN)).Address
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.35)
        .BottomMargin = Application.InchesToPoints(0.35)
    End With
End Sub

Private Sub RemoveJournalPrintAreaNames(ByVal ws As Worksheet)
    Dim nm As Name
    Dim namesToDelete As Collection
    Dim item As Variant
    Dim displayName As String
    Dim refersToText As String

    If ws Is Nothing Then Exit Sub
    Set namesToDelete = New Collection
    On Error Resume Next
    For Each nm In ThisWorkbook.Names
        displayName = CStr(nm.Name)
        displayName = Mid$(displayName, InStrRev(displayName, "!") + 1)
        displayName = Replace(displayName, "_xlnm.", vbNullString)
        refersToText = CStr(nm.RefersTo)
        If StrComp(displayName, "Print_Area", vbTextCompare) = 0 _
            And InStr(1, refersToText, ws.Name, vbTextCompare) > 0 Then
            namesToDelete.Add CStr(nm.Name)
        End If
    Next nm
    On Error GoTo 0

    For Each item In namesToDelete
        On Error Resume Next
        ThisWorkbook.Names(CStr(item)).Delete
        On Error GoTo 0
    Next item
End Sub

Private Sub LoadJournalMonth()
    Dim ws As Worksheet
    Dim store As Worksheet
    Dim y As Long, m As Long
    Dim lastRow As Long, r As Long
    Dim targetRow As Long
    Dim i As Long

    Set ws = GetJournalWorksheet(False)
    Set store = GetJournalStoreWorksheet(False)
    If ws Is Nothing Or store Is Nothing Then Exit Sub
    If Not ReadJournalPeriod(ws, y, m, False) Then Exit Sub

    mHandling = True
    ClearVisibleJournalRows ws
    lastRow = LastStoreRow(store)
    For r = 2 To lastRow
        If StoreYear(store, r) = y And StoreMonth(store, r) = m Then
            targetRow = FirstEmptyJournalRow(ws)
            If targetRow = 0 Then Exit For
            ws.Cells(targetRow, 1).Value2 = targetRow - JOURNAL_FIRST_DATA_ROW + 1
            ws.Cells(targetRow, 2).Value2 = CellText(store.Cells(r, 4))
            ws.Cells(targetRow, 3).Value2 = CellText(store.Cells(r, 5))
            ws.Cells(targetRow, 4).NumberFormat = "@"
            ws.Cells(targetRow, 4).Value2 = CellText(store.Cells(r, 3))
            For i = 1 To 31
                RestoreStoredMarker ws.Cells(targetRow, JOURNAL_FIRST_DAY_COLUMN + i - 1), CellText(store.Cells(r, STORE_FIRST_DAY_COLUMN + i - 1))
            Next i
            ws.Cells(targetRow, JOURNAL_ACTION_COLUMN).Value2 = CellText(store.Cells(r, STORE_ACTION_COLUMN))
            If Len(CellText(ws.Cells(targetRow, JOURNAL_ACTION_COLUMN))) = 0 Then ws.Cells(targetRow, JOURNAL_ACTION_COLUMN).Value2 = JText("update")
            ApplyJournalRowFormatting ws, targetRow
            ValidateJournalVisibleRow ws, targetRow, y, m, False
        End If
    Next r
    mLoadedYear = y
    mLoadedMonth = m
    UpdateMonthDayStyles ws
    mHandling = False
End Sub

Private Sub ClearVisibleJournalRows(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, 1), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_STATUS_COLUMN)).ClearContents
    ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_FIRST_DAY_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_LAST_DAY_COLUMN)).Interior.Color = RGB(255, 255, 255)
    ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, JOURNAL_FIRST_DAY_COLUMN), ws.Cells(JOURNAL_LAST_DATA_ROW, JOURNAL_LAST_DAY_COLUMN)).Font.Color = RGB(31, 41, 55)
End Sub

Private Sub PersistVisibleJournalToKey(ByVal y As Long, ByVal m As Long)
    Dim ws As Worksheet, store As Worksheet
    Dim present As Object
    Dim r As Long, storeRow As Long
    Dim pn As String
    Dim i As Long

    If y < 1 Or m < 1 Or m > 12 Then Exit Sub
    Set ws = GetJournalWorksheet(False)
    Set store = GetJournalStoreWorksheet(True)
    If ws Is Nothing Or store Is Nothing Then Exit Sub
    Set present = NewTextDictionary

    For r = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        pn = CellText(ws.Cells(r, 4))
        If Len(pn) > 0 Then
            If Not present.exists(pn) Then present.Add pn, True
            storeRow = FindStoreRow(store, y, m, pn)
            If storeRow = 0 Then storeRow = LastStoreRow(store) + 1
            store.Cells(storeRow, 1).Value2 = y
            store.Cells(storeRow, 2).Value2 = m
            store.Cells(storeRow, 3).NumberFormat = "@"
            store.Cells(storeRow, 3).Value2 = pn
            store.Cells(storeRow, 4).Value2 = CellText(ws.Cells(r, 2))
            store.Cells(storeRow, 5).Value2 = CellText(ws.Cells(r, 3))
            For i = 1 To 31
                store.Cells(storeRow, STORE_FIRST_DAY_COLUMN + i - 1).NumberFormat = "@"
                store.Cells(storeRow, STORE_FIRST_DAY_COLUMN + i - 1).Value2 = StoredMarkerValue(ws.Cells(r, JOURNAL_FIRST_DAY_COLUMN + i - 1))
            Next i
            store.Cells(storeRow, STORE_TOTAL_COLUMN).Value2 = ws.Cells(r, JOURNAL_TOTAL_COLUMN).Value2
            store.Cells(storeRow, STORE_ACTION_COLUMN).Value2 = NormalizeAction(CellText(ws.Cells(r, JOURNAL_ACTION_COLUMN)))
            store.Cells(storeRow, STORE_UPDATED_COLUMN).Value2 = Now
        End If
    Next r

    RemoveMissingStoreRows store, y, m, present
End Sub

Private Sub RemoveMissingStoreRows(ByVal store As Worksheet, ByVal y As Long, ByVal m As Long, ByVal present As Object)
    Dim r As Long, pn As String
    For r = LastStoreRow(store) To 2 Step -1
        If StoreYear(store, r) = y And StoreMonth(store, r) = m Then
            pn = CellText(store.Cells(r, 3))
            If Len(pn) = 0 Or Not present.exists(pn) Then store.rows(r).Delete
        End If
    Next r
End Sub

Private Sub NormalizeChangedJournalRows(ByVal Target As Range)
    Dim ws As Worksheet
    Dim FirstRow As Long, lastRow As Long, r As Long
    Dim y As Long, m As Long

    Set ws = GetJournalWorksheet(False)
    If ws Is Nothing Then Exit Sub
    If Not ReadJournalPeriod(ws, y, m, False) Then Exit Sub
    FirstRow = Target.Row
    lastRow = Target.Row + Target.rows.count - 1
    If FirstRow < JOURNAL_FIRST_DATA_ROW Then FirstRow = JOURNAL_FIRST_DATA_ROW
    If lastRow > JOURNAL_LAST_DATA_ROW Then lastRow = JOURNAL_LAST_DATA_ROW
    For r = FirstRow To lastRow
        NormalizeJournalRowValues ws, r, y, m
    Next r
End Sub

Private Sub NormalizeJournalRowValues(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal y As Long, ByVal m As Long)
    Dim c As Long
    Dim ok As Boolean
    Dim Reason As String
    Dim normalized As String
    Dim cell As Range
    Dim lastDay As Long

    If Len(CellText(ws.Cells(rowNumber, 4))) = 0 Then
        WriteJournalRowTotal ws, rowNumber, 0
        Exit Sub
    End If
    lastDay = Day(DateSerial(y, m + 1, 0))
    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        Set cell = ws.Cells(rowNumber, c)
        If c - JOURNAL_FIRST_DAY_COLUMN + 1 <= lastDay Then
            normalized = NormalizeJournalMarker(cell, ok, Reason)
            If ok And Not cell.HasFormula And Len(normalized) > 0 Then cell.Value2 = normalized
        ElseIf Len(CellText(cell)) > 0 Or cell.HasFormula Then
            ok = False
            Reason = JText("invalid_day") & " " & CStr(c - JOURNAL_FIRST_DAY_COLUMN + 1)
        End If
        If Not ok Then
            MarkJournalCellError cell, JournalContext(ws, rowNumber, c, y, m, Reason)
        Else
            ClearJournalCellError cell
        End If
    Next c
    ValidateJournalVisibleRow ws, rowNumber, y, m, True
End Sub

Private Function ValidateJournalVisibleRow(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal y As Long, ByVal m As Long, ByVal WriteStatus As Boolean) As Boolean
    Dim daySet As Object
    Dim Reason As String
    Dim action As String
    Dim ok As Boolean
    Dim c As Long
    Dim marker As String

    ValidateJournalVisibleRow = False
    If Len(CellText(ws.Cells(rowNumber, 4))) = 0 Then
        WriteJournalRowTotal ws, rowNumber, 0
        If WriteStatus Then ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN).Value2 = vbNullString
        ValidateJournalVisibleRow = True
        Exit Function
    End If
    Set daySet = ReadJournalDaySet(ws, rowNumber, y, m, Reason)
    If Len(Reason) > 0 Then
        WriteJournalRowTotal ws, rowNumber, CountJournalMarkers(ws, rowNumber, Day(DateSerial(y, m + 1, 0)))
        If WriteStatus Then ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN).Value2 = Reason
        ValidateJournalVisibleRow = False
        Exit Function
    End If
    WriteJournalRowTotal ws, rowNumber, daySet.count
    action = NormalizeAction(CellText(ws.Cells(rowNumber, JOURNAL_ACTION_COLUMN)))
    If Len(action) = 0 Then action = JText("update")
    If action <> JText("update") And action <> JText("clear") And action <> JText("skip") Then
        Reason = JText("invalid_action") & ": " & action
        If WriteStatus Then ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN).Value2 = Reason
        Exit Function
    End If
    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        marker = CellText(ws.Cells(rowNumber, c))
        If Len(marker) > 0 And Not ws.Cells(rowNumber, c).HasFormula Then
            ClearJournalCellError ws.Cells(rowNumber, c)
        End If
    Next c
    If WriteStatus Then ws.Cells(rowNumber, JOURNAL_STATUS_COLUMN).Value2 = JText("valid") & " (" & CStr(daySet.count) & ")"
    ValidateJournalVisibleRow = True
End Function

Private Function ReadJournalDaySet(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal y As Long, ByVal m As Long, ByRef Reason As String) As Object
    Dim result As Object
    Dim c As Long, dayNumber As Long, lastDay As Long
    Dim ok As Boolean, marker As String
    Dim cell As Range

    Set result = NewTextDictionary
    Reason = vbNullString
    lastDay = Day(DateSerial(y, m + 1, 0))
    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        dayNumber = c - JOURNAL_FIRST_DAY_COLUMN + 1
        Set cell = ws.Cells(rowNumber, c)
        If dayNumber > lastDay Then
            If Len(CellText(cell)) > 0 Or cell.HasFormula Then
                Reason = JournalContext(ws, rowNumber, c, y, m, JText("invalid_day"))
                Set ReadJournalDaySet = result
                Exit Function
            End If
        Else
            marker = NormalizeJournalMarker(cell, ok, Reason)
            If Not ok Then
                Reason = JournalContext(ws, rowNumber, c, y, m, Reason)
                Set ReadJournalDaySet = result
                Exit Function
            End If
            If marker = "+" Or marker = "1" Then result(CStr(CLng(DateSerial(y, m, dayNumber)))) = True
        End If
    Next c
    Set ReadJournalDaySet = result
End Function

Private Function NormalizeJournalMarker(ByVal cell As Range, ByRef IsValid As Boolean, ByRef Reason As String) As String
    Dim value As Variant
    Dim text As String

    IsValid = True
    Reason = vbNullString
    NormalizeJournalMarker = vbNullString
    If cell Is Nothing Then IsValid = False: Reason = JText("unknown_marker"): Exit Function
    If cell.HasFormula Then IsValid = False: Reason = JText("formula_marker"): Exit Function
    value = cell.Value2
    If isError(value) Then IsValid = False: Reason = JText("error_marker"): Exit Function
    If IsEmpty(value) Then Exit Function
    If VarType(value) = vbDate Then IsValid = False: Reason = JText("date_marker"): Exit Function
    text = Trim$(Replace$(CStr(value), ChrW$(160), " "))
    If Len(text) = 0 Then Exit Function
    If text = "+" Or text = "1" Then NormalizeJournalMarker = text: Exit Function
    text = UCase$(text)
    If text = JText("marker_o") Or text = JText("marker_k") Or text = JText("marker_b") Or text = JText("marker_n") Then
        NormalizeJournalMarker = text
        Exit Function
    End If
    IsValid = False
    Reason = JText("unknown_marker") & ": " & text
End Function

Private Function JournalContext(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal columnNumber As Long, ByVal y As Long, ByVal m As Long, ByVal Reason As String) As String
    Dim pn As String
    pn = CellText(ws.Cells(rowNumber, 4))
    If Len(pn) = 0 Then pn = "<" & JText("missing") & ">"
    JournalContext = JText("period") & " " & Format$(DateSerial(y, m, 1), "mm.yyyy") & "; PN=" & pn & "; day=" & _
                     CStr(columnNumber - JOURNAL_FIRST_DAY_COLUMN + 1) & "; " & ws.Cells(rowNumber, columnNumber).Address(False, False) & ": " & Reason
End Function

Private Sub MarkJournalCellError(ByVal cell As Range, ByVal Reason As String)
    On Error Resume Next
    cell.Interior.Color = RGB(255, 199, 206)
    cell.Font.Color = RGB(156, 0, 6)
    If Not cell.Comment Is Nothing Then cell.Comment.Delete
    cell.AddComment Reason
End Sub

Private Sub ClearJournalCellError(ByVal cell As Range)
    Dim y As Long, m As Long, dayNumber As Long, lastDay As Long
    On Error Resume Next
    If cell.Interior.Color = RGB(255, 199, 206) Then
        dayNumber = cell.Column - JOURNAL_FIRST_DAY_COLUMN + 1
        If ReadJournalPeriod(cell.Worksheet, y, m, False) And dayNumber >= 1 And dayNumber <= 31 Then
            lastDay = Day(DateSerial(y, m + 1, 0))
            If dayNumber > lastDay Then
                cell.Interior.Color = RGB(230, 230, 230)
            ElseIf Weekday(DateSerial(y, m, dayNumber), vbMonday) >= 6 Then
                cell.Interior.Color = RGB(250, 243, 237)
            Else
                cell.Interior.Color = RGB(255, 255, 255)
            End If
        Else
            cell.Interior.Color = RGB(255, 255, 255)
        End If
    End If
    cell.Font.Color = RGB(31, 41, 55)
    If Not cell.Comment Is Nothing Then cell.Comment.Delete
End Sub

Private Function BuildTransferPlans(ByVal ws As Worksheet, ByVal y As Long, ByVal m As Long, ByRef Blocked As Boolean, ByRef VisibleCount As Long) As Collection
    Dim result As New Collection
    Dim seen As Object
    Dim r As Long, pn As String
    Dim plan As Object

    Set seen = NewTextDictionary
    Blocked = False
    VisibleCount = 0
    For r = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        pn = CellText(ws.Cells(r, 4))
        If Len(pn) > 0 Then
            VisibleCount = VisibleCount + 1
            If seen.exists(pn) Then
                Set plan = NewPlanBase(ws, r, pn)
                plan("error") = True
                plan("reason") = JText("duplicate_journal") & ": " & pn
            Else
                seen.Add pn, True
                Set plan = BuildTransferPlanItem(ws, r, pn, y, m)
            End If
            If CBool(plan("error")) Then Blocked = True
            result.Add plan
        ElseIf Len(CellText(ws.Cells(r, 2))) > 0 Or Len(CellText(ws.Cells(r, 3))) > 0 Or _
               JournalRowHasDayData(ws, r) Then
            Set plan = NewPlanBase(ws, r, vbNullString)
            plan("error") = True
            plan("reason") = JText("missing_personal_number")
            Blocked = True
            VisibleCount = VisibleCount + 1
            result.Add plan
        End If
    Next r
    Set BuildTransferPlans = result
End Function

Private Function JournalRowHasDayData(ByVal ws As Worksheet, ByVal rowNumber As Long) As Boolean
    Dim c As Long
    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        If Len(CellText(ws.Cells(rowNumber, c))) > 0 Or ws.Cells(rowNumber, c).HasFormula Then
            JournalRowHasDayData = True
            Exit Function
        End If
    Next c
End Function

Private Function NewPlanBase(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal pn As String) As Object
    Dim plan As Object
    Set plan = NewTextDictionary
    plan("row") = rowNumber
    plan("pn") = pn
    plan("fio") = CellText(ws.Cells(rowNumber, 3))
    plan("rank") = CellText(ws.Cells(rowNumber, 2))
    plan("action") = NormalizeAction(CellText(ws.Cells(rowNumber, JOURNAL_ACTION_COLUMN)))
    plan("skip") = False
    plan("error") = False
    plan("changed") = False
    plan("is_new") = False
    plan("dso_row") = 0
    plan("before") = vbNullString
    plan("after") = vbNullString
    plan("days") = 0
    plan("reason") = vbNullString
    plan("desired") = vbNullString
    Set NewPlanBase = plan
End Function

Private Function BuildTransferPlanItem(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal pn As String, ByVal y As Long, ByVal m As Long) As Object
    Dim plan As Object
    Dim staffInfo As Object
    Dim staffReason As String
    Dim dsoReason As String
    Dim dsoRow As Long
    Dim beforeSet As Object
    Dim desiredSet As Object
    Dim journalSet As Object
    Dim dayCountCheck As Long
    Dim action As String
    Dim beforeText As String, afterText As String
    Dim PairCount As Long, DayCount As Long

    Set plan = NewPlanBase(ws, rowNumber, pn)
    staffReason = vbNullString
    If Not FindStaffInfo(pn, staffInfo, staffReason) Then
        plan("error") = True
        plan("reason") = staffReason
        Set BuildTransferPlanItem = plan
        Exit Function
    End If
    ' Personal number is the canonical key. A manually pasted journal row may
    ' omit rank or FIO; use the authoritative Staff value for the plan, while
    ' still blocking a non-empty conflicting value.
    If Len(Trim$(CStr(plan("rank")))) = 0 Then plan("rank") = CStr(staffInfo("rank"))
    If Len(Trim$(CStr(plan("fio")))) = 0 Then plan("fio") = CStr(staffInfo("fio"))
    If NormalizeText(plan("rank")) <> NormalizeText(staffInfo("rank")) Or NormalizeText(plan("fio")) <> NormalizeText(staffInfo("fio")) Then
        plan("error") = True
        plan("reason") = JText("staff_identity_mismatch")
        Set BuildTransferPlanItem = plan
        Exit Function
    End If

    dsoReason = vbNullString
    dsoRow = FindDsoRow(pn, dsoReason)
    If Left$(dsoReason, 5) = "ERROR" Then
        plan("error") = True
        plan("reason") = Mid$(dsoReason, 7)
        Set BuildTransferPlanItem = plan
        Exit Function
    End If
    plan("dso_row") = dsoRow
    plan("is_new") = (dsoRow = 0)
    Set beforeSet = NewTextDictionary
    If dsoRow > 0 Then
        If Len(CellText(GetDsoWorksheet().Cells(dsoRow, 2))) > 0 Then
            If NormalizeText(CellText(GetDsoWorksheet().Cells(dsoRow, 2))) <> NormalizeText(staffInfo("fio")) Then
                plan("error") = True
                plan("reason") = JText("staff_identity_mismatch")
                Set BuildTransferPlanItem = plan
                Exit Function
            End If
        End If
        Set beforeSet = ReadDsoDateSet(GetDsoWorksheet(), dsoRow, dsoReason)
        If Len(dsoReason) > 0 Then
            plan("error") = True
            plan("reason") = dsoReason
            Set BuildTransferPlanItem = plan
            Exit Function
        End If
        If HasManualDateOutsideAz(GetDsoWorksheet(), dsoRow, dsoReason) Then
            plan("error") = True
            plan("reason") = dsoReason
            Set BuildTransferPlanItem = plan
            Exit Function
        End If
    End If

    action = NormalizeAction(CellText(ws.Cells(rowNumber, JOURNAL_ACTION_COLUMN)))
    If Len(action) = 0 Then action = JText("update")
    plan("action") = action
    If action = JText("skip") Then
        plan("skip") = True
        plan("before") = DateSetToMonthText(beforeSet, y, m)
        plan("after") = plan("before")
        plan("reason") = JText("skipped_reason")
        Set BuildTransferPlanItem = plan
        Exit Function
    End If
    If action <> JText("update") And action <> JText("clear") Then
        plan("error") = True
        plan("reason") = JText("invalid_action") & ": " & action
        Set BuildTransferPlanItem = plan
        Exit Function
    End If

    Set journalSet = ReadJournalDaySet(ws, rowNumber, y, m, dsoReason)
    If Len(dsoReason) > 0 Then
        plan("error") = True
        plan("reason") = dsoReason
        Set BuildTransferPlanItem = plan
        Exit Function
    End If
    DayCount = journalSet.count
    plan("days") = DayCount
    beforeText = DateSetToMonthText(beforeSet, y, m)
    plan("before") = beforeText
    Set desiredSet = CloneDateSet(beforeSet)
    RemoveMonthDates desiredSet, y, m
    If action = JText("update") And DayCount = 0 Then
        Set desiredSet = CloneDateSet(beforeSet)
        plan("reason") = JText("empty_keeps_dso")
    ElseIf action = JText("clear") Then
        plan("reason") = JText("explicit_clear")
    Else
        UnionDateSet desiredSet, journalSet
        plan("reason") = JText("replace_month")
    End If
    If dsoRow = 0 And desiredSet.count = 0 Then
        plan("error") = True
        plan("reason") = JText("new_without_days")
    End If
    afterText = DateSetToMonthText(desiredSet, y, m)
    plan("after") = afterText
    plan("desired") = DateSetToCsv(desiredSet)
    plan("changed") = Not DateSetsEqual(beforeSet, desiredSet)
    Call DateSetToPeriodText(desiredSet, PairCount, dayCountCheck)
    If PairCount > 24 Then
        plan("error") = True
        plan("reason") = JText("too_many_pairs") & ": " & CStr(PairCount)
    End If
    If plan("changed") Then
        If Len(plan("reason")) = 0 Then plan("reason") = JText("change_ready")
    ElseIf Len(plan("reason")) = 0 Then
        plan("reason") = JText("no_change")
    End If
    Set BuildTransferPlanItem = plan
End Function

Private Sub WriteJournalPreviewHeader(ByVal ws As Worksheet)
    Dim headers(1 To 1, 1 To 9) As Variant
    headers(1, 1) = JText("personal_number")
    headers(1, 2) = JText("fio")
    headers(1, 3) = JText("before_month")
    headers(1, 4) = JText("after_month")
    headers(1, 5) = JText("total_days")
    headers(1, 6) = JText("action")
    headers(1, 7) = JText("preview_result")
    headers(1, 8) = JText("reason")
    headers(1, 9) = "SourceRow"
    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & JOURNAL_PREVIEW_ROW).value = headers
    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & JOURNAL_PREVIEW_ROW).Font.Bold = True
    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & JOURNAL_PREVIEW_ROW).Interior.Color = RGB(226, 239, 218)
End Sub

Private Sub WriteJournalPreviewRow(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal plan As Object)
    Dim values(1 To 1, 1 To 9) As Variant
    values(1, 1) = plan("pn")
    values(1, 2) = plan("fio")
    values(1, 3) = plan("before")
    values(1, 4) = plan("after")
    values(1, 5) = plan("days")
    values(1, 6) = plan("action")
    If CBool(plan("error")) Then
        values(1, 7) = JText("blocked")
    ElseIf CBool(plan("skip")) Then
        values(1, 7) = JText("skipped_reason")
    ElseIf CBool(plan("changed")) Then
        values(1, 7) = JText("will_change")
    Else
        values(1, 7) = JText("no_change")
    End If
    If CBool(plan("error")) Or CBool(plan("skip")) Or Not CBool(plan("changed")) Then
        values(1, 8) = plan("reason")
    Else
        values(1, 8) = vbNullString
    End If
    values(1, 9) = plan("row")
    ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 9)).value = values
    If CBool(plan("error")) Then
        ws.Cells(CLng(plan("row")), JOURNAL_STATUS_COLUMN).Value2 = plan("reason")
    End If
    If CBool(plan("error")) Then
        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 9)).Interior.Color = RGB(255, 199, 206)
    ElseIf CBool(plan("changed")) Then
        ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, 9)).Interior.Color = RGB(226, 239, 218)
    End If
End Sub

Private Sub ClearJournalPreview(ByVal ws As Worksheet)
    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & (JOURNAL_PREVIEW_ROW + 500)).ClearContents
    ws.Range("A" & JOURNAL_PREVIEW_ROW & ":I" & (JOURNAL_PREVIEW_ROW + 500)).Interior.Color = RGB(255, 255, 255)
End Sub

Private Sub ApplyTransferPlanItem(ByVal wsDso As Worksheet, ByVal plan As Object, ByVal snapshots As Collection, ByVal addedRows As Collection, ByVal snapshotSheet As Worksheet)
    Dim targetRow As Long
    Dim lastCol As Long
    Dim snapshot As Object
    Dim desiredSet As Object

    Set desiredSet = CsvToDateSet(CStr(plan("desired")))
    lastCol = LastDsoColumn(wsDso)
    If CBool(plan("is_new")) Then
        targetRow = LastDsoRow(wsDso) + 1
        Set snapshot = NewTextDictionary
        snapshot("row") = targetRow
        snapshot("is_new") = True
        addedRows.Add targetRow
        SnapshotTransferRow wsDso, targetRow, lastCol, snapshotSheet, snapshot, snapshots.Count + 1
        snapshots.Add snapshot
        PrepareNewDsoRow wsDso, targetRow, LastDsoRow(wsDso)
        wsDso.Cells(targetRow, 2).Value2 = plan("fio")
        wsDso.Cells(targetRow, 3).NumberFormat = "@"
        wsDso.Cells(targetRow, 3).Value2 = plan("pn")
    Else
        targetRow = CLng(plan("dso_row"))
        Set snapshot = NewTextDictionary
        snapshot("row") = targetRow
        snapshot("is_new") = False
        SnapshotTransferRow wsDso, targetRow, lastCol, snapshotSheet, snapshot, snapshots.Count + 1
        snapshots.Add snapshot
    End If
    WriteDsoDateSet wsDso, targetRow, desiredSet
End Sub

Private Function CreateTransferSnapshotSheet(ByVal wsDso As Worksheet) As Worksheet
    Dim parentBook As Workbook
    Dim candidate As Worksheet
    Dim sheetName As String
    Dim suffix As Long

    If wsDso Is Nothing Then Err.Raise 2111, "CreateTransferSnapshotSheet", JText("transfer_failed")
    Set parentBook = wsDso.Parent
    Do
        suffix = suffix + 1
        sheetName = "__JRollback" & CStr(suffix)
        Set candidate = Nothing
        On Error Resume Next
        Set candidate = parentBook.Worksheets(sheetName)
        On Error GoTo 0
    Loop While Not candidate Is Nothing

    Set candidate = parentBook.Worksheets.Add(After:=parentBook.Worksheets(parentBook.Worksheets.Count))
    candidate.Name = sheetName
    candidate.Visible = xlSheetVeryHidden
    Set CreateTransferSnapshotSheet = candidate
End Function

Private Sub DeleteTransferSnapshotSheet(ByVal snapshotSheet As Worksheet)
    If snapshotSheet Is Nothing Then Exit Sub
    On Error Resume Next
    snapshotSheet.Visible = xlSheetVisible
    snapshotSheet.Delete
    On Error GoTo 0
End Sub

Private Sub SnapshotTransferRow(ByVal wsDso As Worksheet, ByVal rowNumber As Long, ByVal lastCol As Long, ByVal snapshotSheet As Worksheet, ByVal snapshot As Object, ByVal snapshotRow As Long)
    If wsDso Is Nothing Or snapshotSheet Is Nothing Then Err.Raise 2112, "SnapshotTransferRow", JText("transfer_failed")
    If snapshotRow < 1 Then snapshotRow = 1
    snapshot("last_col") = lastCol
    snapshot("snapshot_sheet") = snapshotSheet.Name
    snapshot("snapshot_row") = snapshotRow
    snapshot("row_height") = wsDso.Rows(rowNumber).RowHeight
    snapshot("hidden") = wsDso.Rows(rowNumber).Hidden
    ' Copy with Destination stays inside Excel and does not enter the user's
    ' copy mode. It preserves formulas, formats, comments and validation.
    wsDso.Range(wsDso.Cells(rowNumber, 1), wsDso.Cells(rowNumber, lastCol)).Copy _
        Destination:=snapshotSheet.Cells(snapshotRow, 1)
    snapshotSheet.Rows(snapshotRow).RowHeight = wsDso.Rows(rowNumber).RowHeight
End Sub

Private Sub PrepareNewDsoRow(ByVal ws As Worksheet, ByVal targetRow As Long, ByVal previousRow As Long)
    Dim c As Long, lastCol As Long
    If previousRow < 2 Then previousRow = 2
    lastCol = LastDsoColumn(ws)
    ws.Range(ws.Cells(previousRow, 1), ws.Cells(previousRow, lastCol)).Copy _
        Destination:=ws.Cells(targetRow, 1)
    ws.Range(ws.Cells(targetRow, 1), ws.Cells(targetRow, lastCol)).ClearContents
    On Error Resume Next
    ws.Range(ws.Cells(targetRow, 1), ws.Cells(targetRow, lastCol)).ClearComments
    On Error GoTo 0
    For c = DSO_LAST_PERIOD_COLUMN + 1 To lastCol
        If ws.Cells(previousRow, c).HasFormula Then ws.Cells(targetRow, c).FormulaR1C1 = ws.Cells(previousRow, c).FormulaR1C1
    Next c
End Sub

Private Sub WriteDsoDateSet(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal dateSet As Object)
    Dim serials() As Double
    Dim i As Long, col As Long
    Dim startSerial As Double, endSerial As Double

    ws.Range(ws.Cells(rowNumber, DSO_FIRST_PERIOD_COLUMN), ws.Cells(rowNumber, DSO_LAST_PERIOD_COLUMN)).ClearContents
    If dateSet Is Nothing Then Exit Sub
    If dateSet.count = 0 Then Exit Sub
    If Not GetSortedDateSerials(dateSet, serials) Then Exit Sub
    col = DSO_FIRST_PERIOD_COLUMN
    startSerial = serials(LBound(serials))
    endSerial = startSerial
    For i = LBound(serials) + 1 To UBound(serials) + 1
        If i <= UBound(serials) Then
            If serials(i) = endSerial + 1 Then
                endSerial = serials(i)
            Else
                If col > DSO_LAST_PERIOD_COLUMN Then Err.Raise 2110, , JText("too_many_pairs")
                ws.Cells(rowNumber, col).value = CDate(startSerial)
                ws.Cells(rowNumber, col + 1).value = CDate(endSerial)
                ws.Range(ws.Cells(rowNumber, col), ws.Cells(rowNumber, col + 1)).NumberFormat = "dd.mm.yyyy"
                col = col + 2
                startSerial = serials(i)
                endSerial = startSerial
            End If
        Else
            If col > DSO_LAST_PERIOD_COLUMN Then Err.Raise 2110, , JText("too_many_pairs")
            ws.Cells(rowNumber, col).value = CDate(startSerial)
            ws.Cells(rowNumber, col + 1).value = CDate(endSerial)
            ws.Range(ws.Cells(rowNumber, col), ws.Cells(rowNumber, col + 1)).NumberFormat = "dd.mm.yyyy"
        End If
    Next i
End Sub

Private Sub RollbackTransferSnapshots(ByVal ws As Worksheet, ByVal snapshots As Collection, ByVal addedRows As Collection)
    Dim i As Long
    Dim snap As Object
    Dim rowNumber As Long
    Dim snapshotSheet As Worksheet
    Dim snapshotRow As Long
    Dim lastCol As Long
    If ws Is Nothing Then Exit Sub
    If Not snapshots Is Nothing Then
        For i = snapshots.count To 1 Step -1
            Set snap = snapshots(i)
            rowNumber = CLng(snap("row"))
            lastCol = CLng(snap("last_col"))
            Set snapshotSheet = ws.Parent.Worksheets(CStr(snap("snapshot_sheet")))
            snapshotRow = CLng(snap("snapshot_row"))
            snapshotSheet.Range(snapshotSheet.Cells(snapshotRow, 1), snapshotSheet.Cells(snapshotRow, lastCol)).Copy _
                Destination:=ws.Cells(rowNumber, 1)
            ws.Rows(rowNumber).RowHeight = CDbl(snap("row_height"))
            ws.Rows(rowNumber).Hidden = CBool(snap("hidden"))
        Next i
    End If
End Sub

Private Function FindStaffInfo(ByVal personalNumber As String, ByRef Info As Object, ByRef Reason As String) As Boolean
    Dim ws As Worksheet
    Dim staffRow As Long, r As Long, lastRow As Long, matches As Long
    Dim cPersonal As Long, cRank As Long, cFio As Long, cPosition As Long, cUnit As Long
    Dim valueText As String

    Set Info = NewTextDictionary
    Reason = vbNullString
    Set ws = GetStaffWorksheet()
    If ws Is Nothing Then Reason = JText("staff_sheet_missing"): Exit Function
    If Not FindColumnNumbers(ws, cPersonal, cRank, cFio, cPosition, cUnit) Then
        Reason = JText("staff_columns_missing")
        Exit Function
    End If
    lastRow = LastUsedRow(ws)
    For r = 2 To lastRow
        valueText = ExactCellText(ws.Cells(r, cPersonal))
        If StrComp(valueText, personalNumber, vbBinaryCompare) = 0 Then
            matches = matches + 1
            staffRow = r
        End If
    Next r
    If matches = 0 Then Reason = JText("unknown_person") & ": " & personalNumber: Exit Function
    If matches > 1 Then Reason = JText("duplicate_person") & ": " & personalNumber: Exit Function
    Info("row") = staffRow
    Info("rank") = CellText(ws.Cells(staffRow, cRank))
    Info("fio") = CellText(ws.Cells(staffRow, cFio))
    If Len(Trim$(CStr(Info("rank")))) = 0 Or Len(Trim$(CStr(Info("fio")))) = 0 Then
        Reason = JText("staff_identity_missing")
        Exit Function
    End If
    FindStaffInfo = True
End Function

Private Function FindDsoRow(ByVal personalNumber As String, ByRef Reason As String) As Long
    Dim ws As Worksheet
    Dim r As Long, lastRow As Long, matches As Long
    Dim candidate As Long

    Reason = vbNullString
    Set ws = GetDsoWorksheet()
    If ws Is Nothing Then Reason = "ERROR|" & JText("dso_sheet_missing"): Exit Function
    lastRow = LastDsoRow(ws)
    For r = 2 To lastRow
        If StrComp(ExactCellText(ws.Cells(r, 3)), personalNumber, vbBinaryCompare) = 0 Then
            matches = matches + 1
            candidate = r
        End If
    Next r
    If matches > 1 Then Reason = "ERROR|" & JText("duplicate_dso") & ": " & personalNumber: Exit Function
    FindDsoRow = candidate
End Function

Private Function ReadDsoDateSet(ByVal ws As Worksheet, ByVal rowNumber As Long, ByRef Reason As String) As Object
    Dim result As Object
    Dim c As Long
    Dim startDate As Date, endDate As Date
    Dim startBlank As Boolean, endBlank As Boolean
    Dim d As Date
    Dim ok As Boolean

    Set result = NewTextDictionary
    Reason = vbNullString
    For c = DSO_FIRST_PERIOD_COLUMN To DSO_LAST_PERIOD_COLUMN Step 2
        startBlank = CellIsBlankForPeriod(ws.Cells(rowNumber, c))
        endBlank = CellIsBlankForPeriod(ws.Cells(rowNumber, c + 1))
        If startBlank And endBlank Then GoTo NextPair
        If startBlank Xor endBlank Then
            Reason = JText("partial_pair") & ": " & ws.Cells(rowNumber, c).Address(False, False)
            Set ReadDsoDateSet = result
            Exit Function
        End If
        If Not TryReadDsoDate(ws.Cells(rowNumber, c), startDate) Or Not TryReadDsoDate(ws.Cells(rowNumber, c + 1), endDate) Then
            Reason = JText("invalid_dso_date") & ": " & ws.Cells(rowNumber, c).Address(False, False)
            Set ReadDsoDateSet = result
            Exit Function
        End If
        If endDate < startDate Then
            Reason = JText("reversed_pair") & ": " & ws.Cells(rowNumber, c).Address(False, False)
            Set ReadDsoDateSet = result
            Exit Function
        End If
        For d = startDate To endDate
            If result.exists(CStr(CLng(d))) Then
                Reason = JText("duplicate_dso_date") & ": " & Format$(d, "dd.mm.yyyy")
                Set ReadDsoDateSet = result
                Exit Function
            End If
            result.Add CStr(CLng(d)), True
        Next d
NextPair:
    Next c
    Set ReadDsoDateSet = result
End Function

Private Function HasManualDateOutsideAz(ByVal ws As Worksheet, ByVal rowNumber As Long, ByRef Reason As String) As Boolean
    Dim lastCol As Long, c As Long
    Dim cell As Range
    If ws Is Nothing Then Exit Function
    lastCol = LastDsoColumn(ws)
    For c = DSO_LAST_PERIOD_COLUMN + 1 To lastCol
        Set cell = ws.Cells(rowNumber, c)
        If Not cell.HasFormula And Len(CellText(cell)) > 0 Then
            If VarType(cell.Value2) = vbDate Or (IsNumeric(cell.Value2) And IsDate(cell.Value2)) Then
                Reason = JText("manual_date_outside_az") & ": " & cell.Address(False, False)
                HasManualDateOutsideAz = True
                Exit Function
            End If
        End If
    Next c
End Function

Private Function TryReadDsoDate(ByVal cell As Range, ByRef result As Date) As Boolean
    Dim value As Variant
    Dim text As String
    Dim parts As Variant
    Dim dayPart As Long, monthPart As Long, yearPart As Long
    On Error GoTo Failed
    If cell Is Nothing Or cell.HasFormula Then Exit Function
    value = cell.Value2
    If isError(value) Or IsEmpty(value) Then Exit Function
    If IsNumeric(value) Then
        result = DateSerial(1899, 12, 30) + CDbl(value)
        TryReadDsoDate = True
        Exit Function
    End If
    text = Trim$(CStr(value))
    text = Replace$(Replace$(text, "/", "."), "-", ".")
    parts = Split(text, ".")
    If UBound(parts) - LBound(parts) = 2 Then
        dayPart = CLng(parts(0))
        monthPart = CLng(parts(1))
        yearPart = CLng(parts(2))
        If yearPart < 100 Then yearPart = 2000 + yearPart
        If yearPart >= 1900 And yearPart <= 2200 And monthPart >= 1 And monthPart <= 12 And dayPart >= 1 And dayPart <= 31 Then
            result = DateSerial(yearPart, monthPart, dayPart)
            If Day(result) = dayPart And Month(result) = monthPart And Year(result) = yearPart Then TryReadDsoDate = True
        End If
    End If
    Exit Function
Failed:
    TryReadDsoDate = False
End Function

Private Function CellIsBlankForPeriod(ByVal cell As Range) As Boolean
    If cell Is Nothing Then CellIsBlankForPeriod = True: Exit Function
    If cell.HasFormula Then CellIsBlankForPeriod = False: Exit Function
    CellIsBlankForPeriod = (Len(Trim$(CellText(cell))) = 0)
End Function

Private Function DateSetToMonthText(ByVal dateSet As Object, ByVal y As Long, ByVal m As Long) As String
    Dim filtered As Object
    Dim PairCount As Long, DayCount As Long
    Set filtered = FilterMonthDateSet(dateSet, y, m)
    DateSetToMonthText = DateSetToPeriodText(filtered, PairCount, DayCount)
End Function

Private Function DateSetToPeriodText(ByVal dateSet As Object, ByRef PairCount As Long, ByRef DayCount As Long) As String
    Dim serials() As Double
    Dim i As Long
    Dim startSerial As Double, endSerial As Double
    Dim result As String

    PairCount = 0
    DayCount = 0
    DateSetToPeriodText = vbNullString
    If dateSet Is Nothing Then Exit Function
    If dateSet.count = 0 Then Exit Function
    If Not GetSortedDateSerials(dateSet, serials) Then Exit Function
    DayCount = dateSet.count
    startSerial = serials(LBound(serials))
    endSerial = startSerial
    For i = LBound(serials) + 1 To UBound(serials) + 1
        If i <= UBound(serials) Then
            If serials(i) = endSerial + 1 Then
                endSerial = serials(i)
            Else
                PairCount = PairCount + 1
                If Len(result) > 0 Then result = result & "; "
                If startSerial = endSerial Then
                    result = result & Format$(CDate(startSerial), "dd.mm.yyyy")
                Else
                    result = result & Format$(CDate(startSerial), "dd.mm.yyyy") & "-" & Format$(CDate(endSerial), "dd.mm.yyyy")
                End If
                startSerial = serials(i)
                endSerial = startSerial
            End If
        Else
            PairCount = PairCount + 1
            If Len(result) > 0 Then result = result & "; "
            If startSerial = endSerial Then
                result = result & Format$(CDate(startSerial), "dd.mm.yyyy")
            Else
                result = result & Format$(CDate(startSerial), "dd.mm.yyyy") & "-" & Format$(CDate(endSerial), "dd.mm.yyyy")
            End If
        End If
    Next i
    DateSetToPeriodText = result
End Function

Private Function FilterMonthDateSet(ByVal dateSet As Object, ByVal y As Long, ByVal m As Long) As Object
    Dim result As Object, key As Variant, d As Date
    Set result = NewTextDictionary
    If Not dateSet Is Nothing Then
        For Each key In dateSet.keys
            d = CDate(CLng(key))
            If Year(d) = y And Month(d) = m Then result(CStr(key)) = True
        Next key
    End If
    Set FilterMonthDateSet = result
End Function

Private Sub RemoveMonthDates(ByVal dateSet As Object, ByVal y As Long, ByVal m As Long)
    Dim keys As Variant, i As Long, d As Date
    If dateSet Is Nothing Then Exit Sub
    If dateSet.count = 0 Then Exit Sub
    keys = dateSet.keys
    For i = LBound(keys) To UBound(keys)
        d = CDate(CLng(keys(i)))
        If Year(d) = y And Month(d) = m Then dateSet.Remove CStr(keys(i))
    Next i
End Sub

Private Sub UnionDateSet(ByVal Target As Object, ByVal source As Object)
    Dim key As Variant
    If Target Is Nothing Or source Is Nothing Then Exit Sub
    For Each key In source.keys
        If Not Target.exists(CStr(key)) Then Target.Add CStr(key), True
    Next key
End Sub

Private Function CloneDateSet(ByVal source As Object) As Object
    Dim result As Object, key As Variant
    Set result = NewTextDictionary
    If Not source Is Nothing Then
        For Each key In source.keys
            result.Add CStr(key), True
        Next key
    End If
    Set CloneDateSet = result
End Function

Private Function DateSetsEqual(ByVal leftSet As Object, ByVal rightSet As Object) As Boolean
    Dim key As Variant
    If leftSet Is Nothing Or rightSet Is Nothing Then Exit Function
    If leftSet.count <> rightSet.count Then Exit Function
    For Each key In leftSet.keys
        If Not rightSet.exists(CStr(key)) Then Exit Function
    Next key
    DateSetsEqual = True
End Function

Private Function DateSetToCsv(ByVal dateSet As Object) As String
    Dim key As Variant, result As String
    If dateSet Is Nothing Then Exit Function
    For Each key In dateSet.keys
        If Len(result) > 0 Then result = result & ";"
        result = result & CStr(key)
    Next key
    DateSetToCsv = result
End Function

Private Function CsvToDateSet(ByVal csv As String) As Object
    Dim result As Object, parts As Variant, i As Long, token As String
    Set result = NewTextDictionary
    If Len(Trim$(csv)) = 0 Then Set CsvToDateSet = result: Exit Function
    parts = Split(csv, ";")
    For i = LBound(parts) To UBound(parts)
        token = Trim$(CStr(parts(i)))
        If Len(token) > 0 And IsNumeric(token) Then result(token) = True
    Next i
    Set CsvToDateSet = result
End Function

Private Function GetSortedDateSerials(ByVal dateSet As Object, ByRef serials() As Double) As Boolean
    Dim keys As Variant, i As Long, J As Long, temp As Double
    If dateSet Is Nothing Then Exit Function
    If dateSet.count = 0 Then Exit Function
    keys = dateSet.keys
    ReDim serials(LBound(keys) To UBound(keys))
    For i = LBound(keys) To UBound(keys)
        serials(i) = CDbl(keys(i))
    Next i
    For i = LBound(serials) To UBound(serials) - 1
        For J = i + 1 To UBound(serials)
            If serials(J) < serials(i) Then
                temp = serials(i)
                serials(i) = serials(J)
                serials(J) = temp
            End If
        Next J
    Next i
    GetSortedDateSerials = True
End Function

Private Function MonthNameRu(ByVal monthNumber As Long) As String
    Select Case monthNumber
        Case 1: MonthNameRu = J(1071, 1085, 1074, 1072, 1088, 1100)
        Case 2: MonthNameRu = J(1060, 1077, 1074, 1088, 1072, 1083, 1100)
        Case 3: MonthNameRu = J(1052, 1072, 1088, 1090)
        Case 4: MonthNameRu = J(1040, 1087, 1088, 1077, 1083, 1100)
        Case 5: MonthNameRu = J(1052, 1072, 1081)
        Case 6: MonthNameRu = J(1048, 1102, 1085, 1100)
        Case 7: MonthNameRu = J(1048, 1102, 1083, 1100)
        Case 8: MonthNameRu = J(1040, 1074, 1075, 1091, 1089, 1090)
        Case 9: MonthNameRu = J(1057, 1077, 1085, 1090, 1103, 1073, 1088, 1100)
        Case 10: MonthNameRu = J(1054, 1082, 1090, 1103, 1073, 1088, 1100)
        Case 11: MonthNameRu = J(1053, 1086, 1103, 1073, 1088, 1100)
        Case 12: MonthNameRu = J(1044, 1077, 1082, 1072, 1073, 1088, 1100)
        Case Else: MonthNameRu = vbNullString
    End Select
End Function

Private Function ParseJournalMonth(ByVal rawValue As Variant) As Long
    Dim text As String
    Dim prefix3 As String
    Dim num As Double

    On Error GoTo Failed
    If IsEmpty(rawValue) Or isError(rawValue) Then Exit Function
    text = LCase$(Trim$(Replace$(CStr(rawValue), ChrW$(160), " ")))
    If Len(text) = 0 Then Exit Function
    If IsNumeric(text) Then
        num = CDbl(text)
        If num = Int(num) And num >= 1 And num <= 12 Then
            ParseJournalMonth = CLng(num)
        End If
        Exit Function
    End If
    If Len(text) >= 3 Then prefix3 = Left$(text, 3) Else prefix3 = text
    If prefix3 = J(1103, 1085, 1074) Then
        ParseJournalMonth = 1
    ElseIf prefix3 = J(1092, 1077, 1074) Then
        ParseJournalMonth = 2
    ElseIf prefix3 = J(1084, 1072, 1088) Then
        ParseJournalMonth = 3
    ElseIf prefix3 = J(1072, 1087, 1088) Then
        ParseJournalMonth = 4
    ElseIf prefix3 = J(1084, 1072, 1081) Or prefix3 = J(1084, 1072, 1103) Then
        ParseJournalMonth = 5
    ElseIf prefix3 = J(1080, 1102, 1085) Then
        ParseJournalMonth = 6
    ElseIf prefix3 = J(1080, 1102, 1083) Then
        ParseJournalMonth = 7
    ElseIf prefix3 = J(1072, 1074, 1075) Then
        ParseJournalMonth = 8
    ElseIf prefix3 = J(1089, 1077, 1085) Then
        ParseJournalMonth = 9
    ElseIf prefix3 = J(1086, 1082, 1090) Then
        ParseJournalMonth = 10
    ElseIf prefix3 = J(1085, 1086, 1103) Then
        ParseJournalMonth = 11
    ElseIf prefix3 = J(1076, 1077, 1082) Then
        ParseJournalMonth = 12
    End If
    Exit Function
Failed:
    ParseJournalMonth = 0
End Function

Private Function ReadJournalPeriod(ByVal ws As Worksheet, ByRef y As Long, ByRef m As Long, ByVal ShowMessage As Boolean) As Boolean
    Dim monthValue As Variant, yearValue As Variant
    Dim yearText As String
    Dim yearNum As Double

    On Error GoTo Failed
    monthValue = ws.Range("B4").Value2
    m = ParseJournalMonth(monthValue)
    If m < 1 Or m > 12 Then GoTo Failed

    yearValue = ws.Range("D4").Value2
    If IsEmpty(yearValue) Or isError(yearValue) Then
        If isError(yearValue) Then GoTo Failed
        y = Year(Date)
    Else
        yearText = Trim$(Replace$(CStr(yearValue), ChrW$(160), " "))
        If Len(yearText) = 0 Then
            y = Year(Date)
        ElseIf IsNumeric(yearText) Then
            yearNum = CDbl(yearText)
            If yearNum <> Int(yearNum) Then GoTo Failed
            y = CLng(yearNum)
            If y < 1900 Or y > 2200 Then GoTo Failed
        Else
            GoTo Failed
        End If
    End If
    ReadJournalPeriod = True
    Exit Function
Failed:
    If ShowMessage Then MsgBox JText("bad_period"), vbExclamation, JText("title")
End Function

Private Function JournalKey(ByVal y As Long, ByVal m As Long) As String
    If y <= 0 Or m <= 0 Then Exit Function
    JournalKey = CStr(y) & "-" & Format$(m, "00")
End Function

Private Function BuildTransferSignature() As String
    Dim wsDso As Worksheet
    Dim wsJournal As Worksheet
    Dim wsStaff As Worksheet
    Dim staffLastRow As Long
    Dim result As String

    On Error GoTo Failed
    Set wsDso = GetDsoWorksheet()
    Set wsJournal = GetJournalWorksheet(False)
    Set wsStaff = GetStaffWorksheet()
    If wsDso Is Nothing Or wsJournal Is Nothing Or wsStaff Is Nothing Then GoTo Failed

    result = "DSO|" & BuildSignatureRange(wsDso, 2, LastDsoRow(wsDso), 2, DSO_LAST_PERIOD_COLUMN)
    result = result & "|JOURNAL|" & BuildSignatureRange(wsJournal, JOURNAL_FIRST_DATA_ROW, JOURNAL_LAST_DATA_ROW, 2, JOURNAL_STATUS_COLUMN)
    staffLastRow = wsStaff.Cells(wsStaff.Rows.Count, 2).End(xlUp).Row
    If staffLastRow < 2 Then staffLastRow = 1
    result = result & "|STAFF|" & BuildSignatureRange(wsStaff, 2, staffLastRow, 2, 4)
    result = result & "|" & BuildSignatureRange(wsStaff, 2, staffLastRow, 30, 30)
    result = result & "|" & BuildSignatureRange(wsStaff, 2, staffLastRow, 37, 37)
    BuildTransferSignature = result
    Exit Function
Failed:
    BuildTransferSignature = "SIGNATURE_ERROR|" & Err.Description
End Function

Private Function BuildSignatureRange(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal firstCol As Long, ByVal lastCol As Long) As String
    Dim r As Long, c As Long
    Dim value As Variant
    Dim token As String
    Dim result As String

    If ws Is Nothing Or lastRow < firstRow Then Exit Function
    For r = firstRow To lastRow
        For c = firstCol To lastCol
            value = ws.Cells(r, c).Formula
            If IsError(value) Or IsEmpty(value) Then
                token = vbNullString
            Else
                token = CStr(value)
            End If
            result = result & "|" & CStr(Len(token)) & ":" & token
        Next c
    Next r
    BuildSignatureRange = result
End Function

Private Function FindVisibleJournalRow(ByVal ws As Worksheet, ByVal pn As String, ByRef FirstRow As Long) As Long
    Dim r As Long, found As Long
    FirstRow = 0
    For r = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        If StrComp(CellText(ws.Cells(r, 4)), pn, vbBinaryCompare) = 0 Then
            If FirstRow = 0 Then FirstRow = r
            found = found + 1
        End If
    Next r
    If found = 1 Then FindVisibleJournalRow = FirstRow
    If found > 1 Then FindVisibleJournalRow = -found
End Function

Private Function FirstEmptyJournalRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    For r = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        If Len(CellText(ws.Cells(r, 4))) = 0 Then FirstEmptyJournalRow = r: Exit Function
    Next r
End Function

Private Function GetLastVisibleJournalRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    For r = JOURNAL_LAST_DATA_ROW To JOURNAL_FIRST_DATA_ROW Step -1
        If Len(CellText(ws.Cells(r, 4))) > 0 Then GetLastVisibleJournalRow = r: Exit Function
    Next r
    GetLastVisibleJournalRow = JOURNAL_FIRST_DATA_ROW - 1
End Function

Private Function FindStoreRow(ByVal store As Worksheet, ByVal y As Long, ByVal m As Long, ByVal pn As String) As Long
    Dim r As Long, found As Long, candidate As Long
    For r = 2 To LastStoreRow(store)
        If StoreYear(store, r) = y And StoreMonth(store, r) = m Then
            If StrComp(ExactCellText(store.Cells(r, 3)), pn, vbBinaryCompare) = 0 Then
                found = found + 1
                candidate = r
            End If
        End If
    Next r
    If found = 1 Then FindStoreRow = candidate
    If found > 1 Then FindStoreRow = -found
End Function

Private Function StoreYear(ByVal store As Worksheet, ByVal rowNumber As Long) As Long
    If IsNumeric(store.Cells(rowNumber, 1).Value2) Then StoreYear = CLng(store.Cells(rowNumber, 1).Value2)
End Function

Private Function StoreMonth(ByVal store As Worksheet, ByVal rowNumber As Long) As Long
    If IsNumeric(store.Cells(rowNumber, 2).Value2) Then StoreMonth = CLng(store.Cells(rowNumber, 2).Value2)
End Function

Private Function LastStoreRow(ByVal store As Worksheet) As Long
    Dim r As Long
    r = store.Cells(store.rows.count, 1).End(xlUp).Row
    If r < 1 Then r = 1
    LastStoreRow = r
End Function

Private Sub RestoreStoredMarker(ByVal cell As Range, ByVal stored As String)
    On Error GoTo Done
    If Left$(stored, 3) = "[F]" Then
        cell.Formula = Mid$(stored, 4)
    ElseIf Left$(stored, 3) = "[D]" Then
        cell.Value2 = CDbl(Mid$(stored, 4))
    Else
        cell.Value2 = stored
    End If
Done:
End Sub

Private Function StoredMarkerValue(ByVal cell As Range) As String
    If cell.HasFormula Then
        StoredMarkerValue = "[F]" & CStr(cell.Formula)
    ElseIf VarType(cell.Value2) = vbDate Then
        StoredMarkerValue = "[D]" & CStr(CDbl(cell.Value2))
    ElseIf isError(cell.Value2) Then
        StoredMarkerValue = "[E]" & CStr(cell.text)
    Else
        StoredMarkerValue = CStr(cell.Value2)
    End If
End Function

Private Function NormalizeAction(ByVal raw As String) As String
    Dim text As String
    text = Trim$(raw)
    If Len(text) = 0 Then Exit Function
    If StrComp(text, JText("update"), vbTextCompare) = 0 Then NormalizeAction = JText("update"): Exit Function
    If StrComp(text, JText("clear"), vbTextCompare) = 0 Then NormalizeAction = JText("clear"): Exit Function
    If StrComp(text, JText("skip"), vbTextCompare) = 0 Then NormalizeAction = JText("skip"): Exit Function
    NormalizeAction = text
End Function

Private Function ParsePersonalNumberTokens(ByVal raw As String) As Collection
    Dim result As New Collection
    Dim normalized As String, parts As Variant, i As Long, token As String
    normalized = Replace$(Replace$(Replace$(Replace$(raw, vbCr, " "), vbLf, " "), vbTab, " "), ",", " ")
    normalized = Replace$(normalized, ";", " ")
    parts = Split(normalized, " ")
    On Error Resume Next
    For i = LBound(parts) To UBound(parts)
        token = Trim$(CStr(parts(i)))
        If Len(token) > 0 Then result.Add token, token
    Next i
    On Error GoTo 0
    Set ParsePersonalNumberTokens = result
End Function

Private Function ParsePersonalNumberTokensPreserveDuplicates(ByVal raw As String) As Collection
    Dim result As New Collection
    Dim normalized As String, parts As Variant, i As Long, token As String
    normalized = Replace$(Replace$(Replace$(Replace$(raw, vbCr, " "), vbLf, " "), vbTab, " "), ",", " ")
    normalized = Replace$(normalized, ";", " ")
    parts = Split(normalized, " ")
    For i = LBound(parts) To UBound(parts)
        token = Trim$(CStr(parts(i)))
        If Len(token) > 0 Then result.Add token
    Next i
    Set ParsePersonalNumberTokensPreserveDuplicates = result
End Function

Private Function CountEmptyJournalRows(ByVal ws As Worksheet) As Long
    Dim r As Long
    If ws Is Nothing Then Exit Function
    For r = JOURNAL_FIRST_DATA_ROW To JOURNAL_LAST_DATA_ROW
        If Len(CellText(ws.Cells(r, 4))) = 0 Then CountEmptyJournalRows = CountEmptyJournalRows + 1
    Next r
End Function

Private Sub AppendEmployeeListDetail(ByRef details As String, ByVal detailText As String)
    If Len(details) > 0 Then details = details & vbCrLf
    details = details & detailText
End Sub

Private Function CellText(ByVal cell As Range) As String
    Dim value As Variant
    On Error GoTo Failed
    If cell Is Nothing Then Exit Function
    value = cell.Value2
    If isError(value) Or IsEmpty(value) Then Exit Function
    CellText = Trim$(CStr(value))
    Exit Function
Failed:
    CellText = vbNullString
End Function

Private Function ExactCellText(ByVal cell As Range) As String
    Dim text As String
    On Error GoTo Fallback
    If cell Is Nothing Then Exit Function
    text = Trim$(CStr(cell.text))
    If Len(text) > 0 And InStr(text, "#") = 0 Then
        ExactCellText = text
    Else
        ExactCellText = CellText(cell)
    End If
    Exit Function
Fallback:
    ExactCellText = CellText(cell)
End Function

Private Function NormalizeText(ByVal value As Variant) As String
    NormalizeText = LCase$(Trim$(Replace$(Replace$(CStr(value), vbCr, " "), vbLf, " ")))
    Do While InStr(NormalizeText, "  ") > 0
        NormalizeText = Replace$(NormalizeText, "  ", " ")
    Loop
End Function

Private Function NewTextDictionary() As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare
    Set NewTextDictionary = result
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    On Error Resume Next
    Set found = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    On Error GoTo 0
    If found Is Nothing Then LastUsedRow = 1 Else LastUsedRow = found.Row
End Function

Private Function LastDsoRow(ByVal ws As Worksheet) As Long
    Dim result As Long
    ' Service formulas far to the right can extend UsedRange to row 208.
    ' DSO data rows are keyed by the personal number in column C.
    result = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If result < 2 Then result = 1
    LastDsoRow = result
End Function

Private Function LastDsoColumn(ByVal ws As Worksheet) As Long
    Dim result As Long
    result = ws.Cells(1, ws.Columns.count).End(xlToLeft).Column
    If result < DSO_LAST_PERIOD_COLUMN Then result = DSO_LAST_PERIOD_COLUMN
    LastDsoColumn = result
End Function

Private Sub UpdateMonthDayStyles(ByVal ws As Worksheet)
    Dim y As Long, m As Long, lastDay As Long
    Dim c As Long, dayNumber As Long
    Dim hdrCell As Range
    Dim colRange As Range
    Dim isWeekend As Boolean

    If ws Is Nothing Then Exit Sub
    If Not ReadJournalPeriod(ws, y, m, False) Then Exit Sub
    lastDay = Day(DateSerial(y, m + 1, 0))
    ws.Range("E6").Value2 = JText("days_of_month") & " " & ChrW$(8212) & " " & MonthNameRu(m) & " " & CStr(y)

    For c = JOURNAL_FIRST_DAY_COLUMN To JOURNAL_LAST_DAY_COLUMN
        dayNumber = c - JOURNAL_FIRST_DAY_COLUMN + 1
        Set hdrCell = ws.Cells(JOURNAL_HEADER_ROW, c)
        Set colRange = ws.Range(ws.Cells(JOURNAL_FIRST_DATA_ROW, c), ws.Cells(JOURNAL_LAST_DATA_ROW, c))
        If dayNumber > lastDay Then
            hdrCell.Interior.Color = RGB(217, 217, 217)
            hdrCell.Font.Color = RGB(140, 140, 140)
            colRange.Interior.Color = RGB(230, 230, 230)
        Else
            isWeekend = (Weekday(DateSerial(y, m, dayNumber), vbMonday) >= 6)
            If isWeekend Then
                hdrCell.Interior.Color = RGB(252, 228, 214)
                hdrCell.Font.Color = RGB(156, 40, 20)
                colRange.Interior.Color = RGB(250, 243, 237)
            Else
                hdrCell.Interior.Color = RGB(217, 226, 243)
                hdrCell.Font.Color = RGB(31, 56, 100)
                colRange.Interior.Color = RGB(255, 255, 255)
            End If
        End If
    Next c
End Sub

Private Sub SetJournalStatus(ByVal statusText As String)
    Dim ws As Worksheet
    Dim previousHandling As Boolean
    Set ws = GetJournalWorksheet(False)
    mLastStatus = statusText
    If Not ws Is Nothing Then
        previousHandling = mHandling
        mHandling = True
        On Error Resume Next
        ws.Range("G4").Value2 = statusText
        ws.Range("G4").WrapText = True
        On Error GoTo 0
        mHandling = previousHandling
    End If
End Sub

Private Function JText(ByVal key As String) As String
    Select Case LCase$(key)
        Case "sheet": JText = J(1046, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103)
        Case "store_sheet": JText = J(1046, 1091, 1088, 1085, 1072, 1083, 1044, 1072, 1085, 1085, 1099, 1077)
        Case "title": JText = J(1069, 1083, 1077, 1082, 1090, 1088, 1086, 1085, 1085, 1099, 1081, 32, 1078, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103)
        Case "title_long": JText = J(1069, 1083, 1077, 1082, 1090, 1088, 1086, 1085, 1085, 1099, 1081, 32, 1078, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1093)
        Case "subtitle": JText = J(1059, 1095, 1105, 1090, 32, 1076, 1085, 1077, 1081, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103, 32, 1079, 1072, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1099, 1081, 32, 1084, 1077, 1089, 1103, 1094, 32, 1089, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1086, 1081, 32, 1080, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1086, 1084, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 171, 1044, 1057, 1054, 187)
        Case "instructions": JText = J(1054, 1090, 1084, 1077, 1090, 1082, 1080, 58, 32, 171, 43, 187, 32, 1080, 1083, 1080, 32, 171, 49, 187, 32, 8212, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1077, 32, 40, 1080, 1076, 1105, 1090, 32, 1074, 32, 1044, 1057, 1054, 41, 59, 32, 171, 1054, 187, 32, 8212, 32, 1086, 1090, 1087, 1091, 1089, 1082, 44, 32, 171, 1050, 187, 32, 8212, 32, 1082, 1086, 1084, 1072, 1085, 1076, 1080, 1088, 1086, 1074, 1082, 1072, 44, 32, 171, 1041, 187, 32, 8212, 32, 1073, 1086, 1083, 1077, 1079, 1085, 1100, 44, 32, 171, 1053, 187, 32, 8212, 32, 1085, 1072, 1088, 1103, 1076, 46, 32, 1052, 1077, 1089, 1103, 1094, 32, 1080, 32, 1075, 1086, 1076, 32, 1084, 1086, 1078, 1085, 1086, 32, 1074, 1099, 1073, 1088, 1072, 1090, 1100, 32, 1080, 1079, 32, 1089, 1087, 1080, 1089, 1082, 1072, 32, 1080, 1083, 1080, 32, 1074, 1074, 1077, 1089, 1090, 1080, 32, 1074, 1088, 1091, 1095, 1085, 1091, 1102, 46)
        Case "month": JText = J(1052, 1077, 1089, 1103, 1094)
        Case "year": JText = J(1043, 1086, 1076)
        Case "status": JText = J(1057, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077)
        Case "person": JText = J(1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082)
        Case "days_of_month": JText = J(1044, 1072, 1090, 1099, 32, 1084, 1077, 1089, 1103, 1094, 1072)
        Case "journal_result": JText = J(1048, 1090, 1086, 1075, 1086, 32, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072)
        Case "number": JText = J(8470, 32, 1087, 47, 1087)
        Case "rank": JText = J(1042, 1086, 1080, 1085, 1089, 1082, 1086, 1077, 32, 1079, 1074, 1072, 1085, 1080, 1077)
        Case "fio": JText = J(1060, 1048, 1054)
        Case "personal_number": JText = J(1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088)
        Case "total_days": JText = J(1048, 1090, 1086, 1075, 1086, 32, 1076, 1085, 1077, 1081)
        Case "action": JText = J(1044, 1077, 1081, 1089, 1090, 1074, 1080, 1077)
        Case "validation": JText = J(1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072)
        Case "add_button": JText = J(1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074)
        Case "preview_button": JText = J(1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072)
        Case "confirm_button": JText = J(1055, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089)
        Case "cancel_button": JText = J(1054, 1090, 1084, 1077, 1085, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088)
        Case "update": JText = J(1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100)
        Case "clear": JText = J(1054, 1095, 1080, 1089, 1090, 1080, 1090, 1100, 32, 1084, 1077, 1089, 1103, 1094)
        Case "skip": JText = J(1055, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1100)
        Case "ready": JText = J(1043, 1086, 1090, 1086, 1074, 1086)
        Case "pending_check": JText = J(1045, 1089, 1090, 1100, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103, 46, 32, 1053, 1072, 1078, 1084, 1080, 1090, 1077, 32, 171, 1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 187, 46)
        Case "valid": JText = J(1054, 1082)
        Case "blocked": JText = J(1055, 1077, 1088, 1077, 1085, 1086, 1089, 32, 1079, 1072, 1073, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1072, 1085)
        Case "preview_ready": JText = J(1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1075, 1086, 1090, 1086, 1074, 46, 32, 1055, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1077, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089)
        Case "nothing_to_transfer": JText = J(1053, 1077, 1090, 32, 1089, 1090, 1088, 1086, 1082, 32, 1076, 1083, 1103, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072)
        Case "bad_period": JText = J(1053, 1077, 1074, 1077, 1088, 1085, 1099, 1081, 32, 1084, 1077, 1089, 1103, 1094, 32, 1080, 1083, 1080, 32, 1075, 1086, 1076)
        Case "add_prompt": JText = J(1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1083, 1080, 1095, 1085, 1099, 1077, 32, 1085, 1086, 1084, 1077, 1088, 1072, 32, 1095, 1077, 1088, 1077, 1079, 32, 1079, 1072, 1087, 1103, 1090, 1091, 1102, 32, 1080, 1083, 1080, 32, 1087, 1088, 1086, 1073, 1077, 1083, 1099, 46)
        Case "repeated_input": JText = J(1055, 1086, 1074, 1090, 1086, 1088, 32, 1074, 1086, 32, 1074, 1093, 1086, 1076, 1085, 1086, 1084, 32, 1089, 1087, 1080, 1089, 1082, 1077)
        Case "no_numbers": JText = J(1053, 1077, 1090, 32, 1074, 1074, 1077, 1076, 1105, 1085, 1085, 1099, 1093, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074)
        Case "already_added": JText = J(1059, 1078, 1077, 32, 1077, 1089, 1090, 1100, 32, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1077)
        Case "added_prefix": JText = J(1044, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1086, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 58, 32)
        Case "journal_full": JText = J(1042, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1077, 32, 1085, 1077, 1090, 32, 1089, 1074, 1086, 1073, 1086, 1076, 1085, 1099, 1093, 32, 1089, 1090, 1088, 1086, 1082)
        Case "staff_sheet_missing": JText = J(1051, 1080, 1089, 1090, 32, 1064, 1090, 1072, 1090, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085)
        Case "staff_columns_missing": JText = J(1042, 32, 1064, 1090, 1072, 1090, 1077, 32, 1085, 1077, 1090, 32, 1085, 1091, 1078, 1085, 1099, 1093, 32, 1082, 1086, 1083, 1086, 1085, 1086, 1082)
        Case "unknown_person": JText = J(1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085)
        Case "missing_personal_number": JText = J(1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 32, 1085, 1077, 32, 1091, 1082, 1072, 1079, 1072, 1085)
        Case "duplicate_person": JText = J(1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 32, 1076, 1091, 1073, 1083, 1080, 1088, 1091, 1077, 1090, 1089, 1103)
        Case "duplicate_journal": JText = J(1042, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1077, 32, 1076, 1091, 1073, 1083, 1100, 32, 1083, 1080, 1095, 1085, 1099, 1093, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074)
        Case "duplicate_dso": JText = J(1042, 32, 1044, 1057, 1054, 32, 1076, 1091, 1073, 1083, 1080, 1088, 1091, 1077, 1090, 1089, 1103, 32, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088)
        Case "staff_identity_missing": JText = J(1042, 32, 1096, 1090, 1072, 1090, 1077, 32, 1085, 1077, 1090, 32, 1060, 1048, 1054, 32, 1080, 1083, 1080, 32, 1079, 1074, 1072, 1085, 1080, 1103)
        Case "staff_identity_mismatch": JText = J(1060, 1048, 1054, 32, 1080, 1083, 1080, 32, 1079, 1074, 1072, 1085, 1080, 1077, 32, 1085, 1077, 32, 1089, 1086, 1074, 1087, 1072, 1076, 1072, 1102, 1090, 32, 1089, 1086, 32, 1064, 1090, 1072, 1090, 1086, 1084)
        Case "dso_sheet_missing": JText = J(1051, 1080, 1089, 1090, 32, 1044, 1057, 1054, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085)
        Case "partial_pair": JText = J(1053, 1077, 1087, 1086, 1083, 1085, 1072, 1103, 32, 1087, 1072, 1088, 1072, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074)
        Case "invalid_dso_date": JText = J(1053, 1077, 1074, 1077, 1088, 1085, 1072, 1103, 32, 1076, 1072, 1090, 1072, 32, 1044, 1057, 1054)
        Case "reversed_pair": JText = J(1050, 1086, 1085, 1077, 1094, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1072, 32, 1088, 1072, 1085, 1100, 1096, 1077, 32, 1085, 1072, 1095, 1072, 1083, 1072)
        Case "duplicate_dso_date": JText = J(1054, 1076, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1087, 1086, 1074, 1090, 1086, 1088, 1103, 1077, 1090, 1089, 1103)
        Case "manual_date_outside_az": JText = J(1056, 1091, 1095, 1085, 1072, 1103, 32, 1076, 1072, 1090, 1072, 32, 1079, 1072, 32, 65, 90, 32, 1079, 1072, 1087, 1088, 1077, 1097, 1077, 1085, 1072)
        Case "unknown_marker": JText = J(1053, 1077, 1080, 1079, 1074, 1077, 1089, 1090, 1085, 1099, 1081, 32, 1084, 1072, 1088, 1082, 1077, 1088)
        Case "formula_marker": JText = J(1060, 1086, 1088, 1084, 1091, 1083, 1072, 32, 1074, 32, 1103, 1095, 1077, 1081, 1082, 1077)
        Case "error_marker": JText = J(1054, 1096, 1080, 1073, 1082, 1072, 32, 1074, 32, 1103, 1095, 1077, 1081, 1082, 1077)
        Case "date_marker": JText = J(1044, 1072, 1090, 1072, 32, 1074, 32, 1103, 1095, 1077, 1081, 1082, 1077)
        Case "invalid_day": JText = J(1053, 1077, 1076, 1086, 1087, 1091, 1089, 1090, 1080, 1084, 1099, 1081, 32, 1076, 1077, 1085, 1100)
        Case "invalid_action": JText = J(1053, 1077, 1080, 1079, 1074, 1077, 1089, 1090, 1085, 1086, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1077)
        Case "missing": JText = J(1085, 1077, 32, 1091, 1082, 1072, 1079, 1072, 1085)
        Case "period": JText = J(1055, 1077, 1088, 1080, 1086, 1076)
        Case "empty_keeps_dso": JText = J(1055, 1091, 1089, 1090, 1086, 32, 1080, 1083, 1080, 32, 1085, 1077, 1090, 32, 1086, 1090, 1084, 1077, 1095, 1077, 1085, 1085, 1099, 1093, 32, 1076, 1085, 1077, 1081, 32, 8212, 32, 1044, 1057, 1054, 32, 1085, 1077, 32, 1086, 1095, 1080, 1097, 1077, 1085)
        Case "explicit_clear": JText = J(1071, 1074, 1085, 1072, 1103, 32, 1086, 1095, 1080, 1089, 1090, 1082, 1072, 32, 1084, 1077, 1089, 1103, 1094, 1072)
        Case "replace_month": JText = J(1047, 1072, 1084, 1077, 1085, 1103, 1102, 1090, 1089, 1103, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1099, 1077, 32, 1076, 1085, 1080, 32, 1090, 1077, 1082, 1091, 1097, 1077, 1075, 1086, 32, 1084, 1077, 1089, 1103, 1094, 1072)
        Case "new_without_days": JText = J(1059, 32, 1085, 1086, 1074, 1086, 1081, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 1085, 1077, 1090, 32, 1086, 1090, 1084, 1077, 1095, 1077, 1085, 1085, 1099, 1093, 32, 1076, 1085, 1077, 1081, 46, 32, 1055, 1086, 1089, 1090, 1072, 1074, 1100, 1090, 1077, 32, 1086, 1090, 1084, 1077, 1090, 1082, 1091, 32, 1080, 1083, 1080, 32, 1074, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 171, 1055, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1100, 187)
        Case "too_many_pairs": JText = J(1055, 1088, 1077, 1074, 1099, 1096, 1077, 1085, 1086, 32, 1084, 1072, 1082, 1089, 1080, 1084, 1091, 1084, 32, 50, 52, 32, 1087, 1072, 1088)
        Case "change_ready": JText = J(1041, 1091, 1076, 1077, 1090, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085)
        Case "no_change": JText = J(1041, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081)
        Case "skipped_reason": JText = J(1055, 1088, 1086, 1087, 1091, 1097, 1077, 1085, 1086)
        Case "will_change": JText = J(1041, 1091, 1076, 1077, 1090, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085)
        Case "preview_result": JText = J(1056, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090)
        Case "before_month": JText = J(1044, 1086, 32, 1084, 1077, 1089, 1103, 1094, 1072)
        Case "after_month": JText = J(1055, 1086, 1089, 1083, 1077, 32, 1084, 1077, 1089, 1103, 1094, 1072)
        Case "confirm_prompt": JText = J(1055, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1080, 32, 1079, 1072, 1087, 1080, 1089, 1072, 1090, 1100, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103, 32, 1074, 32, 1044, 1057, 1054, 63)
        Case "preview_required": JText = J(1057, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088)
        Case "cancelled": JText = J(1055, 1077, 1088, 1077, 1085, 1086, 1089, 32, 1086, 1090, 1084, 1077, 1085, 1077, 1085)
        Case "result": JText = J(1056, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090)
        Case "transfer_failed": JText = J(1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072)
        Case "changed": JText = J(1080, 1079, 1084, 1077, 1085, 1077, 1085, 1086)
        Case "added": JText = J(1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1086)
        Case "skipped": JText = J(1087, 1088, 1086, 1087, 1091, 1097, 1077, 1085, 1086)
        Case "unchanged": JText = J(1073, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081)
        Case "marker_o": JText = J(1054)
        Case "marker_k": JText = J(1050)
        Case "marker_b": JText = J(1041)
        Case "marker_n": JText = J(1053)
        Case Else: JText = key
    End Select
End Function

Private Function J(ParamArray codePoints() As Variant) As String
    Dim i As Long, result As String
    For i = LBound(codePoints) To UBound(codePoints)
        result = result & ChrW$(CLng(codePoints(i)))
    Next i
    J = result
End Function
