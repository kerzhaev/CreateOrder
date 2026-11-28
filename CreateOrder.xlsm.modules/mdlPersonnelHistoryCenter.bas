Attribute VB_Name = "mdlPersonnelHistoryCenter"
Option Explicit

Private Const EMPLOYEES_SHEET As String = "Employees"
Private Const CURRENT_STATE_SHEET As String = "EmployeeCurrentState"
Private Const EVENTS_SHEET As String = "PersonnelEvents"
Private Const SNAPSHOTS_SHEET As String = "PersonnelStateSnapshots"
Private Const ASSIGNMENTS_SHEET As String = "PaymentAssignments"
Private Const DOCUMENTS_SHEET As String = "DocumentRegistry"
Private Const DOCUMENT_LINKS_SHEET As String = "DocumentEventLinks"
Private Const STAFF_SYNC_LOG_SHEET As String = "StaffStateSyncLog"

Public Function ResolvePersonnelHistoryEmployeeID(ByVal query As String) As String
    ResolvePersonnelHistoryEmployeeID = FindEmployeeID(Trim$(query))
End Function

Public Function BuildPersonnelHistoryCenterReport(ByVal query As String, Optional ByVal selectedEventID As String = "", Optional ByVal selectedDocumentID As String = "") As String
    Dim employeeID As String
    Dim employeeRow As Long
    Dim resultText As String
    Dim eventCount As Long
    Dim snapshotCount As Long
    Dim assignmentCount As Long
    Dim documentCount As Long
    Dim syncCount As Long

    On Error GoTo Failed
    employeeID = FindEmployeeID(Trim$(query))
    employeeRow = FindEmployeeRow(employeeID)
    If employeeRow = 0 Then Err.Raise vbObjectError + 760, "mdlPersonnelHistoryCenter", "Employee was not found."

    AppendLine resultText, "HISTORY | employee_id=" & employeeID & " | fio=" & CellText(ThisWorkbook.Worksheets(EMPLOYEES_SHEET).Cells(employeeRow, 2).Value)
    AppendLine resultText, "CARD | personal_number=" & CellText(ThisWorkbook.Worksheets(EMPLOYEES_SHEET).Cells(employeeRow, 3).Value) & " | table_number=" & CellText(ThisWorkbook.Worksheets(EMPLOYEES_SHEET).Cells(employeeRow, 4).Value) & " | active=" & CellText(ThisWorkbook.Worksheets(EMPLOYEES_SHEET).Cells(employeeRow, 10).Value)
    AppendLine resultText, "CURRENT | " & CurrentStateLine(employeeID)
    AppendLine resultText, "-- EVENTS --"
    AppendEvents resultText, employeeID, eventCount
    AppendLine resultText, "-- SNAPSHOTS --"
    AppendSnapshots resultText, employeeID, snapshotCount
    AppendLine resultText, "-- ASSIGNMENTS --"
    AppendAssignments resultText, employeeID, assignmentCount
    AppendLine resultText, "-- DOCUMENTS --"
    AppendDocuments resultText, employeeID, selectedEventID, documentCount
    AppendLine resultText, "-- STAFF SYNC --"
    AppendStaffSync resultText, employeeID, syncCount
    AppendLine resultText, "SUMMARY | events=" & CStr(eventCount) & " | snapshots=" & CStr(snapshotCount) & " | assignments=" & CStr(assignmentCount) & " | documents=" & CStr(documentCount) & " | sync=" & CStr(syncCount)
    BuildPersonnelHistoryCenterReport = resultText
    Debug.Print "INFO history-search events=" & CStr(eventCount) & " snapshots=" & CStr(snapshotCount) & " assignments=" & CStr(assignmentCount) & " documents=" & CStr(documentCount) & " sync=" & CStr(syncCount)
    Exit Function
Failed:
    Debug.Print "ERROR history-failed number=" & CStr(Err.Number)
    Err.Raise Err.Number, "mdlPersonnelHistoryCenter.BuildPersonnelHistoryCenterReport", Err.Description
End Function

Public Function GetPersonnelHistoryDocumentPath(ByVal employeeID As String, ByVal eventID As String, Optional ByVal documentID As String = "") As String
    Dim documentSheet As Worksheet
    Dim linksMap As Object
    Dim rowNum As Long
    Dim lastRow As Long
    Dim pathText As String
    Dim currentDocID As String
    Dim currentEventID As String
    Dim trimmedEventID As String
    Dim trimmedDocID As String
    Dim matchesEvent As Boolean

    On Error GoTo Failed
    If FindEmployeeRow(Trim$(employeeID)) = 0 Then Err.Raise vbObjectError + 761, "mdlPersonnelHistoryCenter", "Employee was not found."
    trimmedEventID = Trim$(eventID)
    trimmedDocID = Trim$(documentID)
    If Not EventBelongsToEmployee(trimmedEventID, Trim$(employeeID)) Then Err.Raise vbObjectError + 762, "mdlPersonnelHistoryCenter", "Event does not belong to the selected employee."
    Set documentSheet = ThisWorkbook.Worksheets(DOCUMENTS_SHEET)
    Set linksMap = BuildDocumentLinksMap()
    lastRow = LastDataRow(documentSheet)
    For rowNum = 2 To lastRow
        currentDocID = CellText(documentSheet.Cells(rowNum, 1).Value)
        currentEventID = CellText(documentSheet.Cells(rowNum, 2).Value)
        matchesEvent = (StrComp(currentEventID, trimmedEventID, vbTextCompare) = 0)
        If Not matchesEvent Then matchesEvent = DocumentLinkedToEvent(linksMap, currentDocID, trimmedEventID)
        If matchesEvent Then
            If Len(trimmedDocID) = 0 Or StrComp(currentDocID, trimmedDocID, vbTextCompare) = 0 Then
                pathText = CellText(documentSheet.Cells(rowNum, 6).Value)
                If Len(pathText) = 0 Then Err.Raise vbObjectError + 763, "mdlPersonnelHistoryCenter", "Document path is empty."
                If Len(Dir$(pathText)) = 0 Then Err.Raise vbObjectError + 764, "mdlPersonnelHistoryCenter", "Registered document file is missing."
                GetPersonnelHistoryDocumentPath = pathText
                Exit Function
            End If
        End If
    Next rowNum
    Err.Raise vbObjectError + 765, "mdlPersonnelHistoryCenter", "Registered document was not found."
Failed:
    If Err.Number >= vbObjectError + 763 And Err.Number <= vbObjectError + 765 Then
        Debug.Print "WARN history-document-missing number=" & CStr(Err.Number)
    Else
        Debug.Print "ERROR history-failed number=" & CStr(Err.Number)
    End If
    Err.Raise Err.Number, "mdlPersonnelHistoryCenter.GetPersonnelHistoryDocumentPath", Err.Description
End Function

Public Sub OpenPersonnelHistoryDocument(ByVal employeeID As String, ByVal eventID As String, Optional ByVal documentID As String = "")
    Dim pathText As String
    pathText = GetPersonnelHistoryDocumentPath(employeeID, eventID, documentID)
    ThisWorkbook.FollowHyperlink Address:=pathText
    Debug.Print "INFO history-document-opened"
End Sub

Public Function RepeatPersonnelHistoryExport(ByVal employeeID As String, ByVal eventID As String) As String
    On Error GoTo Failed
    If Not EventBelongsToEmployee(Trim$(eventID), Trim$(employeeID)) Then Err.Raise vbObjectError + 766, "mdlPersonnelHistoryCenter", "Event does not belong to the selected employee."
    RepeatPersonnelHistoryExport = mdlPersonnelEventOrderExport.ExportPersonnelEventOrder(Trim$(eventID))
    Debug.Print "INFO history-export-requested"
    Exit Function
Failed:
    Debug.Print "ERROR history-failed number=" & CStr(Err.Number)
    Err.Raise Err.Number, "mdlPersonnelHistoryCenter.RepeatPersonnelHistoryExport", Err.Description
End Function

Public Sub PreparePersonnelHistoryCorrectionFromCenter(ByVal employeeID As String, ByVal eventID As String)
    On Error GoTo Failed
    If Not EventBelongsToEmployee(Trim$(eventID), Trim$(employeeID)) Then Err.Raise vbObjectError + 767, "mdlPersonnelHistoryCenter", "Event does not belong to the selected employee."
    mdlPersonnelEvents.PreparePersonnelEventCorrection Trim$(employeeID), Trim$(eventID)
    Debug.Print "INFO history-correction-prepared"
    Exit Sub
Failed:
    Debug.Print "ERROR history-failed number=" & CStr(Err.Number)
    Err.Raise Err.Number, "mdlPersonnelHistoryCenter.PreparePersonnelHistoryCorrectionFromCenter", Err.Description
End Sub

Public Function GetPersonnelHistoryRows(ByVal query As String, Optional ByVal selectedEventID As String = "", Optional ByVal selectedDocumentID As String = "") As Collection
    Dim rows As Collection
    Dim employeeID As String
    Dim trimmedSelectedEventID As String

    Set rows = New Collection
    employeeID = FindEmployeeID(Trim$(query))
    trimmedSelectedEventID = Trim$(selectedEventID)

    CollectHistoryEventRows rows, employeeID
    CollectHistorySnapshotRows rows, employeeID
    CollectHistoryAssignmentRows rows, employeeID
    CollectHistoryDocumentRows rows, employeeID, trimmedSelectedEventID, Trim$(selectedDocumentID)
    CollectHistoryStaffSyncRows rows, employeeID

    Set GetPersonnelHistoryRows = rows
End Function

Private Function FindEmployeeID(ByVal query As String) As String
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Dim matches As Long
    Dim candidate As String

    If Len(query) = 0 Then Err.Raise vbObjectError + 750, "mdlPersonnelHistoryCenter", "Enter EmployeeID, personal number, table number, or exact FIO."
    Set ws = ThisWorkbook.Worksheets(EMPLOYEES_SHEET)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 1).Value), query, vbTextCompare) = 0 _
            Or StrComp(CellText(ws.Cells(rowNum, 2).Value), query, vbTextCompare) = 0 _
            Or StrComp(CellText(ws.Cells(rowNum, 3).Value), query, vbTextCompare) = 0 _
            Or StrComp(CellText(ws.Cells(rowNum, 4).Value), query, vbTextCompare) = 0 Then
            matches = matches + 1
            candidate = CellText(ws.Cells(rowNum, 1).Value)
        End If
    Next rowNum
    If matches = 0 Then Err.Raise vbObjectError + 751, "mdlPersonnelHistoryCenter", "No employee matches the search value."
    If matches > 1 Then Err.Raise vbObjectError + 752, "mdlPersonnelHistoryCenter", "More than one employee matches the search value. Use EmployeeID."
    FindEmployeeID = candidate
End Function

Private Function FindEmployeeRow(ByVal employeeID As String) As Long
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Set ws = ThisWorkbook.Worksheets(EMPLOYEES_SHEET)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 1).Value), employeeID, vbTextCompare) = 0 Then FindEmployeeRow = rowNum: Exit Function
    Next rowNum
End Function

Private Function EventBelongsToEmployee(ByVal eventID As String, ByVal employeeID As String) As Boolean
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Set ws = GetWorksheetOptional(EVENTS_SHEET)
    If ws Is Nothing Then Exit Function
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 1).Value), eventID, vbTextCompare) = 0 Then
            EventBelongsToEmployee = (StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0)
            Exit Function
        End If
    Next rowNum
End Function

Private Sub AppendEvents(ByRef resultText As String, ByVal employeeID As String, ByRef eventCount As Long)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Dim count As Long
    Dim ids() As String
    Dim dates() As Double
    Dim lines() As String
    Dim i As Long
    Dim j As Long
    Dim swapText As String
    Dim swapDate As Double

    Set ws = ThisWorkbook.Worksheets(EVENTS_SHEET)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0 Then
            count = count + 1
            ReDim Preserve ids(1 To count)
            ReDim Preserve dates(1 To count)
            ReDim Preserve lines(1 To count)
            ids(count) = CellText(ws.Cells(rowNum, 1).Value)
            dates(count) = DateSortValue(ws.Cells(rowNum, 4).Value)
            lines(count) = "EVENT | id=" & ids(count) & " | date=" & DateText(ws.Cells(rowNum, 4).Value) & " | effective=" & DateText(ws.Cells(rowNum, 5).Value) & " | type=" & CellText(ws.Cells(rowNum, 3).Value) & " | status=" & CellText(ws.Cells(rowNum, 6).Value) & " | order=" & CellText(ws.Cells(rowNum, 9).Value)
        End If
    Next rowNum
    For i = 1 To count - 1
        For j = i + 1 To count
            If dates(j) < dates(i) Or (dates(j) = dates(i) And StrComp(ids(j), ids(i), vbTextCompare) < 0) Then
                swapDate = dates(i): dates(i) = dates(j): dates(j) = swapDate
                swapText = ids(i): ids(i) = ids(j): ids(j) = swapText
                swapText = lines(i): lines(i) = lines(j): lines(j) = swapText
            End If
        Next j
    Next i
    For i = 1 To count: AppendLine resultText, lines(i): Next i
    eventCount = count
    If count = 0 Then AppendLine resultText, "No saved personnel events."
End Sub

Private Sub AppendSnapshots(ByRef resultText As String, ByVal employeeID As String, ByRef itemCount As Long)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Set ws = ThisWorkbook.Worksheets(SNAPSHOTS_SHEET)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 4).Value), employeeID, vbTextCompare) = 0 Then
            AppendLine resultText, "SNAPSHOT | id=" & CellText(ws.Cells(rowNum, 1).Value) & " | event=" & CellText(ws.Cells(rowNum, 2).Value) & " | kind=" & CellText(ws.Cells(rowNum, 3).Value) & " | date=" & DateText(ws.Cells(rowNum, 16).Value) & " | position=" & CellText(ws.Cells(rowNum, 6).Value)
            itemCount = itemCount + 1
        End If
    Next rowNum
    If itemCount = 0 Then AppendLine resultText, "No state snapshots."
End Sub

Private Sub AppendAssignments(ByRef resultText As String, ByVal employeeID As String, ByRef itemCount As Long)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Set ws = ThisWorkbook.Worksheets(ASSIGNMENTS_SHEET)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0 Then
            AppendLine resultText, "ASSIGNMENT | id=" & CellText(ws.Cells(rowNum, 1).Value) & " | event=" & CellText(ws.Cells(rowNum, 3).Value) & " | type=" & CellText(ws.Cells(rowNum, 4).Value) & " | code=" & CellText(ws.Cells(rowNum, 5).Value) & " | start=" & DateText(ws.Cells(rowNum, 9).Value) & " | end=" & DateText(ws.Cells(rowNum, 10).Value) & " | status=" & CellText(ws.Cells(rowNum, 11).Value)
            itemCount = itemCount + 1
        End If
    Next rowNum
    If itemCount = 0 Then AppendLine resultText, "No payment assignments."
End Sub

Private Sub AppendDocuments(ByRef resultText As String, ByVal employeeID As String, ByVal selectedEventID As String, ByRef itemCount As Long)
    Dim ws As Worksheet
    Dim linksMap As Object
    Dim seenDocs As Object
    Dim rowNum As Long
    Dim lastRow As Long
    Dim docID As String
    Dim docKey As String
    Dim directEventID As String
    Dim matchedEventID As String
    Dim trimmedSelectedEventID As String

    Set ws = ThisWorkbook.Worksheets(DOCUMENTS_SHEET)
    Set linksMap = BuildDocumentLinksMap()
    Set seenDocs = CreateObject("Scripting.Dictionary")
    seenDocs.CompareMode = vbTextCompare
    trimmedSelectedEventID = Trim$(selectedEventID)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        docID = CellText(ws.Cells(rowNum, 1).Value)
        If Len(docID) > 0 Then docKey = docID Else docKey = "ROW:" & CStr(rowNum)
        If Not seenDocs.Exists(docKey) Then
            directEventID = CellText(ws.Cells(rowNum, 2).Value)
            matchedEventID = vbNullString
            If EventMatchesEmployeeFilter(directEventID, employeeID, trimmedSelectedEventID) Then
                matchedEventID = directEventID
            Else
                matchedEventID = FindLinkedEventForEmployee(linksMap, docID, employeeID, trimmedSelectedEventID)
            End If
            If Len(matchedEventID) > 0 Then
                seenDocs.Add docKey, True
                AppendLine resultText, "DOCUMENT | id=" & docID & " | event=" & matchedEventID & " | type=" & CellText(ws.Cells(rowNum, 3).Value) & " | number=" & CellText(ws.Cells(rowNum, 4).Value) & " | date=" & DateText(ws.Cells(rowNum, 5).Value) & " | status=" & CellText(ws.Cells(rowNum, 10).Value) & " | path=" & CellText(ws.Cells(rowNum, 6).Value)
                itemCount = itemCount + 1
            End If
        End If
    Next rowNum
    If itemCount = 0 Then AppendLine resultText, "No registered documents."
End Sub

Private Function EventMatchesEmployeeFilter(ByVal eventID As String, ByVal employeeID As String, ByVal selectedEventID As String) As Boolean
    If Len(eventID) = 0 Then Exit Function
    If Not EventBelongsToEmployee(eventID, employeeID) Then Exit Function
    If Len(selectedEventID) > 0 And StrComp(eventID, selectedEventID, vbTextCompare) <> 0 Then Exit Function
    EventMatchesEmployeeFilter = True
End Function

Private Function BuildDocumentLinksMap() As Object
    Dim ws As Worksheet
    Dim map As Object
    Dim lastRow As Long
    Dim rowNum As Long
    Dim docCol As Long
    Dim eventCol As Long
    Dim docID As String
    Dim eventID As String
    Dim items As Collection

    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = vbTextCompare
    Set ws = GetWorksheetOptional(DOCUMENT_LINKS_SHEET)
    If ws Is Nothing Then
        Set BuildDocumentLinksMap = map
        Exit Function
    End If
    docCol = FindHeaderColumn(ws, "DocumentID", 1)
    eventCol = FindHeaderColumn(ws, "EventID", 2)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        docID = CellText(ws.Cells(rowNum, docCol).Value)
        eventID = CellText(ws.Cells(rowNum, eventCol).Value)
        If Len(docID) > 0 And Len(eventID) > 0 Then
            If Not map.Exists(docID) Then
                Set items = New Collection
                map.Add docID, items
            Else
                Set items = map(docID)
            End If
            items.Add eventID
        End If
    Next rowNum
    Set BuildDocumentLinksMap = map
End Function

Private Function DocumentLinkedToEvent(ByVal linksMap As Object, ByVal docID As String, ByVal eventID As String) As Boolean
    Dim linkedEventID As Variant
    If linksMap Is Nothing Or Len(docID) = 0 Or Len(eventID) = 0 Then Exit Function
    If Not linksMap.Exists(docID) Then Exit Function
    For Each linkedEventID In linksMap(docID)
        If StrComp(CStr(linkedEventID), eventID, vbTextCompare) = 0 Then
            DocumentLinkedToEvent = True
            Exit Function
        End If
    Next linkedEventID
End Function

Private Function FindLinkedEventForEmployee(ByVal linksMap As Object, ByVal docID As String, ByVal employeeID As String, ByVal selectedEventID As String) As String
    Dim linkedEventID As Variant
    If linksMap Is Nothing Or Len(docID) = 0 Then Exit Function
    If Not linksMap.Exists(docID) Then Exit Function
    For Each linkedEventID In linksMap(docID)
        If EventMatchesEmployeeFilter(CStr(linkedEventID), employeeID, selectedEventID) Then
            FindLinkedEventForEmployee = CStr(linkedEventID)
            Exit Function
        End If
    Next linkedEventID
End Function

Private Function GetWorksheetOptional(ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetOptional = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerName As String, ByVal fallbackColumn As Long) As Long
    Dim lastCol As Long
    Dim colNum As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For colNum = 1 To lastCol
        If StrComp(CellText(ws.Cells(1, colNum).Value), headerName, vbTextCompare) = 0 Then
            FindHeaderColumn = colNum
            Exit Function
        End If
    Next colNum
    FindHeaderColumn = fallbackColumn
End Function

Private Sub AppendStaffSync(ByRef resultText As String, ByVal employeeID As String, ByRef itemCount As Long)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(STAFF_SYNC_LOG_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then AppendLine resultText, "No staff state synchronizations.": Exit Sub
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0 Then
            AppendLine resultText, "STAFF_SYNC | id=" & CellText(ws.Cells(rowNum, 1).Value) & " | staff=" & CellText(ws.Cells(rowNum, 3).Value) & " | status=" & CellText(ws.Cells(rowNum, 4).Value) & " | fields=" & CellText(ws.Cells(rowNum, 5).Value) & " | date=" & DateText(ws.Cells(rowNum, 7).Value)
            itemCount = itemCount + 1
        End If
    Next rowNum
    If itemCount = 0 Then AppendLine resultText, "No staff state synchronizations."
End Sub

Private Function CurrentStateLine(ByVal employeeID As String) As String
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Set ws = ThisWorkbook.Worksheets(CURRENT_STATE_SHEET)
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 1).Value), employeeID, vbTextCompare) = 0 Then
            CurrentStateLine = "rank=" & CellText(ws.Cells(rowNum, 2).Value) & " | position=" & CellText(ws.Cells(rowNum, 4).Value) & " | section=" & CellText(ws.Cells(rowNum, 5).Value) & " | unit=" & CellText(ws.Cells(rowNum, 6).Value) & " | state_date=" & DateText(ws.Cells(rowNum, 14).Value) & " | last_event=" & CellText(ws.Cells(rowNum, 16).Value)
            Exit Function
        End If
    Next rowNum
    CurrentStateLine = "not found"
End Function

Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    On Error Resume Next
    Set found = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious, False)
    On Error GoTo 0
    If found Is Nothing Then LastDataRow = 1 Else LastDataRow = found.Row
End Function

Private Function CellText(ByVal value As Variant) As String
    If IsError(value) Or IsEmpty(value) Or IsNull(value) Then Exit Function
    CellText = Trim$(CStr(value))
End Function

Private Function DateText(ByVal value As Variant) As String
    If IsDate(value) Then DateText = Format$(CDate(value), "yyyy-mm-dd hh:nn:ss") Else DateText = CellText(value)
End Function

Private Function DateSortValue(ByVal value As Variant) As Double
    If IsDate(value) Then DateSortValue = CDbl(CDate(value)) Else DateSortValue = 0
End Function

Private Sub AppendLine(ByRef resultText As String, ByVal lineText As String)
    If Len(resultText) > 0 Then resultText = resultText & vbCrLf
    resultText = resultText & lineText
End Sub

Private Sub CollectHistoryEventRows(ByVal rows As Collection, ByVal employeeID As String)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Dim count As Long
    Dim rowNums() As Long
    Dim ids() As String
    Dim dates() As Double
    Dim i As Long
    Dim j As Long
    Dim swapRow As Long
    Dim swapText As String
    Dim swapDate As Double
    Dim r As Long
    Dim eventID As String
    Dim eventType As String
    Dim typeLabel As String
    Dim eventDateText As String
    Dim effDateText As String
    Dim statusText As String
    Dim beforeSnap As String
    Dim afterSnap As String
    Dim orderRef As String
    Dim basisText As String
    Dim operatorText As String
    Dim correctsID As String
    Dim commentText As String
    Dim detailsText As String
    Dim rawLine As String
    Dim typeDisplay As String

    Set ws = GetWorksheetOptional(EVENTS_SHEET)
    If ws Is Nothing Then Exit Sub
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0 Then
            count = count + 1
            ReDim Preserve rowNums(1 To count)
            ReDim Preserve ids(1 To count)
            ReDim Preserve dates(1 To count)
            rowNums(count) = rowNum
            ids(count) = CellText(ws.Cells(rowNum, 1).Value)
            dates(count) = DateSortValue(ws.Cells(rowNum, 4).Value)
        End If
    Next rowNum

    For i = 1 To count - 1
        For j = i + 1 To count
            If dates(j) < dates(i) Or (dates(j) = dates(i) And StrComp(ids(j), ids(i), vbTextCompare) < 0) Then
                swapDate = dates(i): dates(i) = dates(j): dates(j) = swapDate
                swapText = ids(i): ids(i) = ids(j): ids(j) = swapText
                swapRow = rowNums(i): rowNums(i) = rowNums(j): rowNums(j) = swapRow
            End If
        Next j
    Next i

    For i = 1 To count
        r = rowNums(i)
        eventID = ids(i)
        eventType = UCase$(CellText(ws.Cells(r, 3).Value))
        typeLabel = HistoryEventTypeLabel(eventType)
        eventDateText = FormatHistoryDate(ws.Cells(r, 4).Value)
        effDateText = FormatHistoryDate(ws.Cells(r, 5).Value)
        statusText = CellText(ws.Cells(r, 6).Value)
        beforeSnap = CellText(ws.Cells(r, 7).Value)
        afterSnap = CellText(ws.Cells(r, 8).Value)
        orderRef = CellText(ws.Cells(r, 9).Value)
        basisText = CellText(ws.Cells(r, 10).Value)
        operatorText = CellText(ws.Cells(r, 11).Value)
        correctsID = CellText(ws.Cells(r, 14).Value)
        commentText = CellText(ws.Cells(r, 15).Value)

        detailsText = ""
        If orderRef <> "" Then detailsText = JoinNonEmpty(detailsText, "Приказ: " & orderRef)
        If effDateText <> "" Then detailsText = JoinNonEmpty(detailsText, "с " & effDateText)
        If statusText <> "" Then detailsText = JoinNonEmpty(detailsText, "Статус: " & statusText)
        If basisText <> "" Then detailsText = JoinNonEmpty(detailsText, basisText)

        If eventType <> "" And typeLabel <> eventType Then
            typeDisplay = typeLabel & " (" & eventType & ")"
        Else
            typeDisplay = typeLabel
        End If

        rawLine = "Раздел: Событие"
        AppendNonEmptyDetailLine rawLine, "EventID", eventID
        AppendNonEmptyDetailLine rawLine, "Тип", typeDisplay
        AppendNonEmptyDetailLine rawLine, "Статус", statusText
        AppendNonEmptyDetailLine rawLine, "Дата события", eventDateText
        AppendNonEmptyDetailLine rawLine, "Дата вступления в силу", effDateText
        AppendNonEmptyDetailLine rawLine, "Приказ-основание", orderRef
        AppendNonEmptyDetailLine rawLine, "Основание", basisText
        AppendNonEmptyDetailLine rawLine, "Снимок ДО", beforeSnap
        AppendNonEmptyDetailLine rawLine, "Снимок ПОСЛЕ", afterSnap
        AppendNonEmptyDetailLine rawLine, "Корректирует событие", correctsID
        AppendNonEmptyDetailLine rawLine, "Оператор", operatorText
        AppendNonEmptyDetailLine rawLine, "Комментарий", commentText

        AddHistoryRow rows, "Событие", eventDateText, typeLabel, detailsText, eventID, "", rawLine
    Next i
End Sub

Private Sub CollectHistorySnapshotRows(ByVal rows As Collection, ByVal employeeID As String)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Dim snapID As String
    Dim eventID As String
    Dim snapKind As String
    Dim rankText As String
    Dim posText As String
    Dim sectionText As String
    Dim unitText As String
    Dim vusText As String
    Dim tariffText As String
    Dim dateText As String
    Dim detailsText As String
    Dim rawLine As String

    Set ws = GetWorksheetOptional(SNAPSHOTS_SHEET)
    If ws Is Nothing Then Exit Sub
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 4).Value), employeeID, vbTextCompare) = 0 Then
            snapID = CellText(ws.Cells(rowNum, 1).Value)
            eventID = CellText(ws.Cells(rowNum, 2).Value)
            snapKind = CellText(ws.Cells(rowNum, 3).Value)
            rankText = CellText(ws.Cells(rowNum, 5).Value)
            posText = CellText(ws.Cells(rowNum, 6).Value)
            sectionText = CellText(ws.Cells(rowNum, 7).Value)
            unitText = CellText(ws.Cells(rowNum, 8).Value)
            vusText = CellText(ws.Cells(rowNum, 9).Value)
            tariffText = CellText(ws.Cells(rowNum, 10).Value)
            dateText = FormatHistoryDate(ws.Cells(rowNum, 16).Value)

            detailsText = ""
            detailsText = JoinNonEmpty(detailsText, rankText)
            detailsText = JoinNonEmpty(detailsText, posText)
            detailsText = JoinNonEmpty(detailsText, sectionText)
            detailsText = JoinNonEmpty(detailsText, unitText)

            rawLine = "Раздел: Снимок состояния"
            AppendNonEmptyDetailLine rawLine, "SnapshotID", snapID
            AppendNonEmptyDetailLine rawLine, "EventID", eventID
            AppendNonEmptyDetailLine rawLine, "Вид снимка", snapKind
            AppendNonEmptyDetailLine rawLine, "Дата состояния", dateText
            AppendNonEmptyDetailLine rawLine, "Звание", rankText
            AppendNonEmptyDetailLine rawLine, "Должность", posText
            AppendNonEmptyDetailLine rawLine, "Подразделение", sectionText
            AppendNonEmptyDetailLine rawLine, "Воинская часть", unitText
            AppendNonEmptyDetailLine rawLine, "ВУС", vusText
            AppendNonEmptyDetailLine rawLine, "Тарифный разряд", tariffText

            AddHistoryRow rows, "Снимок", dateText, snapKind, detailsText, eventID, "", rawLine
        End If
    Next rowNum
End Sub

Private Sub CollectHistoryAssignmentRows(ByVal rows As Collection, ByVal employeeID As String)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Dim assignID As String
    Dim eventID As String
    Dim payType As String
    Dim payCode As String
    Dim amountKind As String
    Dim amountVal As String
    Dim amountDisplay As String
    Dim startDate As String
    Dim endDate As String
    Dim periodText As String
    Dim statusText As String
    Dim actID As String
    Dim actPoint As String
    Dim factualBasis As String
    Dim docRef As String
    Dim explanation As String
    Dim titleText As String
    Dim detailsText As String
    Dim rawLine As String

    Set ws = GetWorksheetOptional(ASSIGNMENTS_SHEET)
    If ws Is Nothing Then Exit Sub
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0 Then
            assignID = CellText(ws.Cells(rowNum, 1).Value)
            eventID = CellText(ws.Cells(rowNum, 3).Value)
            payType = CellText(ws.Cells(rowNum, 4).Value)
            payCode = CellText(ws.Cells(rowNum, 5).Value)
            amountKind = UCase$(CellText(ws.Cells(rowNum, 6).Value))
            amountVal = CellText(ws.Cells(rowNum, 7).Value)
            startDate = FormatHistoryDate(ws.Cells(rowNum, 9).Value)
            endDate = FormatHistoryDate(ws.Cells(rowNum, 10).Value)
            statusText = CellText(ws.Cells(rowNum, 11).Value)
            actID = CellText(ws.Cells(rowNum, 13).Value)
            actPoint = CellText(ws.Cells(rowNum, 14).Value)
            factualBasis = CellText(ws.Cells(rowNum, 15).Value)
            docRef = CellText(ws.Cells(rowNum, 16).Value)
            explanation = CellText(ws.Cells(rowNum, 20).Value)

            If amountVal <> "" Then
                If amountKind = "PERCENT" Then
                    amountDisplay = amountVal & "%"
                ElseIf amountKind = "FIXED" Then
                    amountDisplay = amountVal & " руб."
                Else
                    amountDisplay = amountVal
                End If
            Else
                amountDisplay = ""
            End If

            If payCode <> "" And amountDisplay <> "" Then
                titleText = payCode & " " & amountDisplay
            ElseIf payCode <> "" Then
                titleText = payCode
            Else
                titleText = payType
            End If

            detailsText = ""
            If statusText <> "" Then detailsText = JoinNonEmpty(detailsText, "Статус: " & statusText)
            If factualBasis <> "" Then detailsText = JoinNonEmpty(detailsText, "Основание: " & factualBasis)
            If actID <> "" Then detailsText = JoinNonEmpty(detailsText, "НПА: " & Trim$(actID & " " & actPoint))
            If endDate <> "" Then detailsText = JoinNonEmpty(detailsText, "по " & endDate)

            periodText = startDate
            If endDate <> "" Then
                If periodText <> "" Then
                    periodText = periodText & " — " & endDate
                Else
                    periodText = "по " & endDate
                End If
            End If

            rawLine = "Раздел: Выплата"
            AppendNonEmptyDetailLine rawLine, "AssignmentID", assignID
            AppendNonEmptyDetailLine rawLine, "EventID", eventID
            AppendNonEmptyDetailLine rawLine, "Код выплаты", payCode
            AppendNonEmptyDetailLine rawLine, "Тип выплаты", payType
            AppendNonEmptyDetailLine rawLine, "Размер", amountDisplay
            AppendNonEmptyDetailLine rawLine, "Период", periodText
            AppendNonEmptyDetailLine rawLine, "Статус", statusText
            AppendNonEmptyDetailLine rawLine, "НПА", Trim$(actID & " " & actPoint)
            AppendNonEmptyDetailLine rawLine, "Фактическое основание", factualBasis
            AppendNonEmptyDetailLine rawLine, "Документ-основание", docRef
            AppendNonEmptyDetailLine rawLine, "Пояснение", explanation

            AddHistoryRow rows, "Выплата", startDate, titleText, detailsText, eventID, "", rawLine
        End If
    Next rowNum
End Sub

Private Sub CollectHistoryDocumentRows(ByVal rows As Collection, ByVal employeeID As String, ByVal selectedEventID As String, ByVal selectedDocumentID As String)
    Dim ws As Worksheet
    Dim linksMap As Object
    Dim seenDocs As Object
    Dim rowNum As Long
    Dim lastRow As Long
    Dim docID As String
    Dim docKey As String
    Dim directEventID As String
    Dim matchedEventID As String
    Dim docType As String
    Dim docNumber As String
    Dim docDate As String
    Dim filePath As String
    Dim templateName As String
    Dim statusText As String
    Dim lastError As String
    Dim detailsText As String
    Dim rawLine As String

    Set ws = GetWorksheetOptional(DOCUMENTS_SHEET)
    If ws Is Nothing Then Exit Sub
    Set linksMap = BuildDocumentLinksMap()
    Set seenDocs = CreateObject("Scripting.Dictionary")
    seenDocs.CompareMode = vbTextCompare
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        docID = CellText(ws.Cells(rowNum, 1).Value)
        If Len(docID) > 0 Then docKey = docID Else docKey = "ROW:" & CStr(rowNum)
        If Not seenDocs.Exists(docKey) Then
            directEventID = CellText(ws.Cells(rowNum, 2).Value)
            matchedEventID = vbNullString
            If EventMatchesEmployeeFilter(directEventID, employeeID, selectedEventID) Then
                matchedEventID = directEventID
            Else
                matchedEventID = FindLinkedEventForEmployee(linksMap, docID, employeeID, selectedEventID)
            End If
            If Len(matchedEventID) > 0 Then
                seenDocs.Add docKey, True
                docType = CellText(ws.Cells(rowNum, 3).Value)
                docNumber = CellText(ws.Cells(rowNum, 4).Value)
                docDate = FormatHistoryDate(ws.Cells(rowNum, 5).Value)
                If docDate = "" Then docDate = FormatHistoryDate(ws.Cells(rowNum, 12).Value)
                filePath = CellText(ws.Cells(rowNum, 6).Value)
                templateName = CellText(ws.Cells(rowNum, 7).Value)
                statusText = CellText(ws.Cells(rowNum, 10).Value)
                lastError = CellText(ws.Cells(rowNum, 11).Value)

                detailsText = ""
                If docNumber <> "" Then detailsText = JoinNonEmpty(detailsText, "№ " & docNumber)
                If statusText <> "" Then detailsText = JoinNonEmpty(detailsText, "Статус: " & statusText)
                If filePath <> "" Then detailsText = JoinNonEmpty(detailsText, filePath)

                rawLine = "Раздел: Документ"
                AppendNonEmptyDetailLine rawLine, "DocumentID", docID
                AppendNonEmptyDetailLine rawLine, "EventID", matchedEventID
                AppendNonEmptyDetailLine rawLine, "Тип документа", docType
                AppendNonEmptyDetailLine rawLine, "Номер документа", docNumber
                AppendNonEmptyDetailLine rawLine, "Дата документа", docDate
                AppendNonEmptyDetailLine rawLine, "Статус", statusText
                AppendNonEmptyDetailLine rawLine, "Шаблон", templateName
                AppendNonEmptyDetailLine rawLine, "Путь к файлу", filePath
                AppendNonEmptyDetailLine rawLine, "Последняя ошибка", lastError

                AddHistoryRow rows, "Документ", docDate, docType, detailsText, matchedEventID, docID, rawLine
            End If
        End If
    Next rowNum
End Sub

Private Sub CollectHistoryStaffSyncRows(ByVal rows As Collection, ByVal employeeID As String)
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim lastRow As Long
    Dim syncID As String
    Dim staffRef As String
    Dim statusText As String
    Dim fieldsText As String
    Dim dateText As String
    Dim detailsText As String
    Dim rawLine As String

    Set ws = GetWorksheetOptional(STAFF_SYNC_LOG_SHEET)
    If ws Is Nothing Then Exit Sub
    lastRow = LastDataRow(ws)
    For rowNum = 2 To lastRow
        If StrComp(CellText(ws.Cells(rowNum, 2).Value), employeeID, vbTextCompare) = 0 Then
            syncID = CellText(ws.Cells(rowNum, 1).Value)
            staffRef = CellText(ws.Cells(rowNum, 3).Value)
            statusText = CellText(ws.Cells(rowNum, 4).Value)
            fieldsText = CellText(ws.Cells(rowNum, 5).Value)
            dateText = FormatHistoryDate(ws.Cells(rowNum, 7).Value)

            detailsText = ""
            If statusText <> "" Then detailsText = JoinNonEmpty(detailsText, "Статус: " & statusText)
            If staffRef <> "" Then detailsText = JoinNonEmpty(detailsText, "Штат: " & staffRef)
            If fieldsText <> "" Then detailsText = JoinNonEmpty(detailsText, "Поля: " & fieldsText)

            rawLine = "Раздел: Синхронизация со Штат"
            AppendNonEmptyDetailLine rawLine, "SyncID", syncID
            AppendNonEmptyDetailLine rawLine, "Штат", staffRef
            AppendNonEmptyDetailLine rawLine, "Статус", statusText
            AppendNonEmptyDetailLine rawLine, "Поля", fieldsText
            AppendNonEmptyDetailLine rawLine, "Дата", dateText

            AddHistoryRow rows, "Синхр. Штат", dateText, "SYNC", detailsText, "", "", rawLine
        End If
    Next rowNum
End Sub

Private Sub AddHistoryRow(ByVal rows As Collection, ByVal kindLabel As String, ByVal dateText As String, ByVal titleText As String, ByVal detailsText As String, ByVal eventID As String, ByVal documentID As String, ByVal rawLine As String)
    Dim item As Object
    Set item = CreateObject("Scripting.Dictionary")
    item.CompareMode = vbTextCompare
    item("kind") = kindLabel
    item("date_text") = dateText
    item("title") = titleText
    item("details") = detailsText
    item("event_id") = eventID
    item("document_id") = documentID
    item("raw_line") = rawLine
    rows.Add item
End Sub

Private Function HistoryEventTypeLabel(ByVal eventType As String) As String
    Select Case UCase$(Trim$(eventType))
        Case "ENROLLMENT": HistoryEventTypeLabel = "Зачисление"
        Case "TRANSFER": HistoryEventTypeLabel = "Перемещение"
        Case "EXCLUSION": HistoryEventTypeLabel = "Исключение"
        Case Else: HistoryEventTypeLabel = eventType
    End Select
End Function

Private Function FormatHistoryDate(ByVal value As Variant) As String
    Dim dt As Date
    If IsDate(value) Then
        dt = CDate(value)
        If Abs(CDbl(dt) - Fix(CDbl(dt))) > 0.00001 Then
            FormatHistoryDate = Format$(dt, "dd.mm.yyyy hh:nn")
        Else
            FormatHistoryDate = Format$(dt, "dd.mm.yyyy")
        End If
    Else
        FormatHistoryDate = CellText(value)
    End If
End Function

Private Function JoinNonEmpty(ByVal baseText As String, ByVal addition As String) As String
    If Trim$(addition) = "" Then
        JoinNonEmpty = baseText
    ElseIf baseText = "" Then
        JoinNonEmpty = addition
    Else
        JoinNonEmpty = baseText & " | " & addition
    End If
End Function

Private Sub AppendNonEmptyDetailLine(ByRef buffer As String, ByVal labelText As String, ByVal valueText As String)
    If Trim$(valueText) = "" Then Exit Sub
    AppendLine buffer, labelText & ": " & valueText
End Sub
