VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAttractionJournalStaffPicker 
   Caption         =   "Select staff"
   ClientHeight    =   10410
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   16155
   OleObjectBlob   =   "frmAttractionJournalStaffPicker.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAttractionJournalStaffPicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mStaffCache() As String
Private mStaffCount As Long
Private mStaffLoaded As Boolean

Private Sub UserForm_Initialize()
    Me.caption = t("operator.picker.title", "Select staff")
    lblTitle.caption = t("operator.picker.instruction", "Select employees and add them to the current journal month.")
    lblSearch.caption = t("operator.picker.search", "Search")
    lblColumns.caption = t("operator.picker.columns", "Personal number | Name | Rank | Position | Unit")
    btnAdd.caption = t("operator.picker.add", "Add to journal")
    btnCancel.caption = t("operator.picker.cancel", "Cancel")
    lstStaff.ColumnWidths = "76 pt;190 pt;124 pt;210 pt;140 pt"
    btnCancel.Cancel = True
    btnAdd.Default = False
    btnAdd.Enabled = False
    mStaffLoaded = False
    mStaffCount = 0
    CacheStaffRows
    RenderStaffRows
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub txtSearch_Change()
    RenderStaffRows
End Sub

Private Sub lstStaff_Click()
    UpdateSelectionStatus
End Sub

Private Sub lstStaff_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If lstStaff.listIndex < 0 Then Exit Sub
    Dim personalNumber As String
    personalNumber = CStr(lstStaff.List(lstStaff.listIndex, 0))
    If Len(Trim$(personalNumber)) = 0 Then Exit Sub
    mdlAttractionJournal.AddAttractionJournalEmployeesFromList personalNumber
    Unload Me
End Sub

Private Sub btnAdd_Click()
    Dim rowIndex As Long
    Dim selectedNumbers As String
    If CountSelectedRows() = 0 Then
        lblStatus.caption = t("operator.picker.no_selection", "Select at least one employee.")
        Exit Sub
    End If
    For rowIndex = 0 To lstStaff.ListCount - 1
        If lstStaff.selected(rowIndex) Then
            If Len(selectedNumbers) > 0 Then selectedNumbers = selectedNumbers & vbCrLf
            selectedNumbers = selectedNumbers & CStr(lstStaff.List(rowIndex, 0))
        End If
    Next rowIndex
    mdlAttractionJournal.AddAttractionJournalEmployeesFromList selectedNumbers
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Sub CacheStaffRows()
    Dim ws As Worksheet
    Dim lastRow As Long, rowNumber As Long, lastCol As Long
    Dim colTable As Long
    Dim dataArr As Variant
    Dim personalNumber As String, fio As String, rankText As String
    Dim positionText As String, unitText As String, tableText As String

    On Error GoTo Failed
    mdlHelper.EnsureStaffColumnsInitialized
    Set ws = mdlHelper.GetStaffWorksheet()
    If ws Is Nothing Then Err.Raise 2103, , "Staff sheet is not available."
    If mdlHelper.colLichniyNomer_Global = 0 Or mdlHelper.colFIO_Global = 0 Then Err.Raise 2104, , "Required staff columns are not available."
    colTable = mdlHelper.FindTableNumberColumn(ws)
    lastRow = ws.Cells(ws.rows.count, mdlHelper.colLichniyNomer_Global).End(xlUp).Row
    mStaffCount = 0
    If lastRow < 2 Then
        mStaffLoaded = True
        Exit Sub
    End If
    lastCol = mdlHelper.colLichniyNomer_Global
    If mdlHelper.colFIO_Global > lastCol Then lastCol = mdlHelper.colFIO_Global
    If mdlHelper.colZvanie_Global > lastCol Then lastCol = mdlHelper.colZvanie_Global
    If mdlHelper.colDolzhnost_Global > lastCol Then lastCol = mdlHelper.colDolzhnost_Global
    If mdlHelper.colVoinskayaChast_Global > lastCol Then lastCol = mdlHelper.colVoinskayaChast_Global
    If colTable > lastCol Then lastCol = colTable

    dataArr = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Value2
    ReDim mStaffCache(1 To UBound(dataArr, 1), 0 To 5)
    For rowNumber = 1 To UBound(dataArr, 1)
        personalNumber = ArrayCellText(dataArr(rowNumber, mdlHelper.colLichniyNomer_Global))
        If Len(personalNumber) > 0 Then
            fio = ArrayCellText(dataArr(rowNumber, mdlHelper.colFIO_Global))
            rankText = vbNullString
            positionText = vbNullString
            unitText = vbNullString
            tableText = vbNullString
            If mdlHelper.colZvanie_Global > 0 Then rankText = ArrayCellText(dataArr(rowNumber, mdlHelper.colZvanie_Global))
            If mdlHelper.colDolzhnost_Global > 0 Then positionText = ArrayCellText(dataArr(rowNumber, mdlHelper.colDolzhnost_Global))
            If mdlHelper.colVoinskayaChast_Global > 0 Then unitText = ArrayCellText(dataArr(rowNumber, mdlHelper.colVoinskayaChast_Global))
            If colTable > 0 Then tableText = ArrayCellText(dataArr(rowNumber, colTable))
            mStaffCount = mStaffCount + 1
            mStaffCache(mStaffCount, 0) = personalNumber
            mStaffCache(mStaffCount, 1) = fio
            mStaffCache(mStaffCount, 2) = rankText
            mStaffCache(mStaffCount, 3) = positionText
            mStaffCache(mStaffCount, 4) = unitText
            mStaffCache(mStaffCount, 5) = LCase$(personalNumber & " " & fio & " " & rankText & " " & positionText & " " & unitText & " " & tableText)
        End If
    Next rowNumber
    mStaffLoaded = True
    Exit Sub
Failed:
    mStaffLoaded = False
    mStaffCount = 0
    lblStatus.caption = Err.description
    btnAdd.Enabled = False
End Sub

Private Sub RenderStaffRows()
    Dim filterText As String
    Dim i As Long
    Dim listIndex As Long

    If Not mStaffLoaded Then Exit Sub
    filterText = LCase$(Trim$(txtSearch.text))
    lstStaff.Clear
    For i = 1 To mStaffCount
        If Len(filterText) = 0 Or InStr(1, mStaffCache(i, 5), filterText, vbTextCompare) > 0 Then
            lstStaff.AddItem mStaffCache(i, 0)
            listIndex = lstStaff.ListCount - 1
            lstStaff.List(listIndex, 1) = mStaffCache(i, 1)
            lstStaff.List(listIndex, 2) = mStaffCache(i, 2)
            lstStaff.List(listIndex, 3) = mStaffCache(i, 3)
            lstStaff.List(listIndex, 4) = mStaffCache(i, 4)
        End If
    Next i
    UpdateSelectionStatus
    If lstStaff.ListCount = 0 Then lblStatus.caption = t("operator.picker.no_match", "No matching employees were found.")
End Sub

Private Sub UpdateSelectionStatus()
    Dim selectedCount As Long
    selectedCount = CountSelectedRows()
    lblStatus.caption = tf("operator.picker.selected", "Selected: {count}", "{count}", CStr(selectedCount))
    btnAdd.Enabled = (selectedCount > 0)
End Sub

Private Function CountSelectedRows() As Long
    Dim rowIndex As Long
    For rowIndex = 0 To lstStaff.ListCount - 1
        If lstStaff.selected(rowIndex) Then CountSelectedRows = CountSelectedRows + 1
    Next rowIndex
End Function

Private Function ArrayCellText(ByVal rawValue As Variant) As String
    On Error GoTo Failed
    If isError(rawValue) Or IsEmpty(rawValue) Then Exit Function
    ArrayCellText = Trim$(CStr(rawValue))
    Exit Function
Failed:
    ArrayCellText = vbNullString
End Function
