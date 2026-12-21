VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAttractionJournalStaffPicker 
   Caption         =   "Select staff"
   ClientHeight    =   9810.001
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

Private Sub UserForm_Initialize()
    Me.caption = t("operator.picker.title", "Select staff")
    lblTitle.caption = t("operator.picker.instruction", "Select employees and add them to the current journal month.")
    lblSearch.caption = t("operator.picker.search", "Search")
    lblColumns.caption = t("operator.picker.columns", "Personal number | Name | Rank | Position | Unit")
    btnAdd.caption = t("operator.picker.add", "Add to journal")
    btnCancel.caption = t("operator.picker.cancel", "Cancel")
    lstStaff.ColumnWidths = "72 pt;180 pt;120 pt;180 pt;100 pt"
    btnCancel.Cancel = True
    btnAdd.Default = False
    btnAdd.Enabled = False
    LoadStaffRows
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub txtSearch_Change()
    LoadStaffRows
End Sub

Private Sub lstStaff_Click()
    UpdateSelectionStatus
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

Private Sub LoadStaffRows()
    Dim ws As Worksheet
    Dim lastRow As Long, rowNumber As Long
    Dim colTable As Long
    Dim personalNumber As String, fio As String, rankText As String
    Dim positionText As String, unitText As String, tableText As String
    Dim filterText As String
    Dim listIndex As Long

    On Error GoTo Failed
    mdlHelper.EnsureStaffColumnsInitialized
    Set ws = mdlHelper.GetStaffWorksheet()
    If ws Is Nothing Then Err.Raise 2103, , "Staff sheet is not available."
    If mdlHelper.colLichniyNomer_Global = 0 Or mdlHelper.colFIO_Global = 0 Then Err.Raise 2104, , "Required staff columns are not available."
    colTable = mdlHelper.FindTableNumberColumn(ws)
    lastRow = ws.Cells(ws.rows.count, mdlHelper.colLichniyNomer_Global).End(xlUp).Row
    filterText = LCase$(Trim$(txtSearch.text))
    lstStaff.Clear
    For rowNumber = 2 To lastRow
        personalNumber = CellText(ws.Cells(rowNumber, mdlHelper.colLichniyNomer_Global))
        If Len(personalNumber) > 0 Then
            fio = CellText(ws.Cells(rowNumber, mdlHelper.colFIO_Global))
            rankText = CellText(ws.Cells(rowNumber, mdlHelper.colZvanie_Global))
            positionText = CellText(ws.Cells(rowNumber, mdlHelper.colDolzhnost_Global))
            unitText = CellText(ws.Cells(rowNumber, mdlHelper.colVoinskayaChast_Global))
            tableText = vbNullString
            If colTable > 0 Then tableText = CellText(ws.Cells(rowNumber, colTable))
            If Len(filterText) = 0 Or InStr(1, LCase$(personalNumber & " " & fio & " " & rankText & " " & positionText & " " & unitText & " " & tableText), filterText, vbTextCompare) > 0 Then
                lstStaff.AddItem personalNumber
                listIndex = lstStaff.ListCount - 1
                lstStaff.List(listIndex, 1) = fio
                lstStaff.List(listIndex, 2) = rankText
                lstStaff.List(listIndex, 3) = positionText
                lstStaff.List(listIndex, 4) = unitText
            End If
        End If
    Next rowNumber
    UpdateSelectionStatus
    If lstStaff.ListCount = 0 Then lblStatus.caption = t("operator.picker.no_match", "No matching employees were found.")
    Exit Sub
Failed:
    lstStaff.Clear
    lblStatus.caption = Err.description
    btnAdd.Enabled = False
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

Private Function CellText(ByVal cell As Range) As String
    On Error GoTo Failed
    If isError(cell.Value2) Or IsEmpty(cell.Value2) Then Exit Function
    CellText = Trim$(CStr(cell.Value2))
    Exit Function
Failed:
    CellText = vbNullString
End Function
