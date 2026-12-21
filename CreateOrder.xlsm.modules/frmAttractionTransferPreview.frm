VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAttractionTransferPreview 
   Caption         =   "Journal transfer preview"
   ClientHeight    =   9900.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15360
   OleObjectBlob   =   "frmAttractionTransferPreview.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAttractionTransferPreview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mStatus As String
Private mFilterMode As String
Private mSearchText As String

Private Sub UserForm_Initialize()
    Me.caption = t("operator.preview.title", "Journal transfer preview")
    lblTitle.caption = t("operator.preview.instruction", "Review the proposed transfer before writing to DSO.")
    lblColumns.caption = t("operator.preview.columns", "Source row | Personal number | Name | Before | After | Days | Action | Result | Reason")
    btnGoToError.caption = t("operator.preview.go_to_error", "Go to error")
    btnSkip.caption = t("operator.preview.skip", "Skip row")
    btnOpenDso.caption = t("operator.preview.open_dso", "Open DSO")
    btnDocuments.caption = t("operator.preview.documents", "Documents")
    btnClose.caption = t("operator.preview.close", "Close")
    btnTransfer.caption = t("operator.preview.transfer", "Transfer to DSO")
    btnFilterAll.caption = t("operator.preview.filter_all", "All")
    btnFilterErrors.caption = t("operator.preview.filter_errors", "Errors only")
    btnFilterChanges.caption = t("operator.preview.filter_changes", "Changes")
    btnFilterUnchanged.caption = t("operator.preview.filter_unchanged", "No changes")
    lblSearch.caption = t("operator.preview.search", "Search")
    txtSearch.text = vbNullString
    mFilterMode = "ALL"
    mSearchText = vbNullString
    btnClose.Cancel = True
    btnTransfer.Default = False
    lstRows.ColumnWidths = "42 pt;70 pt;110 pt;80 pt;80 pt;38 pt;64 pt;92 pt;140 pt"
    btnOpenDso.Enabled = False
    btnDocuments.Enabled = False
    mStatus = mdlOperatorWorkflowV2.GetOperatorJournalPreviewStatus()
    RenderRows
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub RenderRows()
    Dim ws As Worksheet
    Dim rowNumber As Long
    Dim listIndex As Long
    Dim columnNumber As Long
    Dim valueText As String
    Dim sourceRowText As String
    Dim hasPreviewData As Boolean

    lstRows.Clear
    Set ws = ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.JournalSheetName())
    For rowNumber = 306 To 805
        hasPreviewData = False
        For columnNumber = 1 To 8
            If Len(CellText(ws.Cells(rowNumber, columnNumber))) > 0 Then
                hasPreviewData = True
                Exit For
            End If
        Next columnNumber
        If Not hasPreviewData Then Exit For
        valueText = CellText(ws.Cells(rowNumber, 1))
        sourceRowText = CellText(ws.Cells(rowNumber, 9))
        If Len(sourceRowText) = 0 Then sourceRowText = CStr(SourceRowForPersonalNumber(valueText))
        If ShouldShowPreviewRow(valueText, CellText(ws.Cells(rowNumber, 2)), CellText(ws.Cells(rowNumber, 7))) Then
            lstRows.AddItem sourceRowText
            listIndex = lstRows.ListCount - 1
            lstRows.List(listIndex, 1) = valueText
            For columnNumber = 2 To 8
                lstRows.List(listIndex, columnNumber) = CellText(ws.Cells(rowNumber, columnNumber))
            Next columnNumber
        End If
    Next rowNumber
    lblSummary.caption = BuildSummaryCaption()
    txtDetail.text = t("operator.preview.choose_row", "Select a row to see its details.")
    btnTransfer.Enabled = (Left$(mStatus, 3) = "OK|" And mStatus <> "OK|EMPTY")
    If lstRows.ListCount > 0 Then
        lstRows.listIndex = 0
        RenderSelected
    End If
End Sub

Private Function BuildSummaryCaption() As String
    Dim summary As String
    summary = mdlAttractionJournal.GetAttractionJournalPreviewSummary()
    If Len(summary) = 0 Then
        BuildSummaryCaption = FriendlyStatus(mStatus) & " | " & CStr(lstRows.ListCount) & " " & t("operator.preview.rows", "rows")
        Exit Function
    End If
    BuildSummaryCaption = FriendlyStatus(mStatus) & " | " & _
        t("operator.preview.period", "Period") & ": " & SummaryValue(summary, "period") & " | " & _
        t("operator.preview.total", "Total") & ": " & SummaryValue(summary, "total") & " | " & _
        t("operator.preview.add", "add") & ": " & SummaryValue(summary, "add") & "; " & _
        t("operator.preview.change", "change") & ": " & SummaryValue(summary, "change") & "; " & _
        t("operator.preview.unchanged", "unchanged") & ": " & SummaryValue(summary, "unchanged") & "; " & _
        t("operator.preview.skip_count", "skip") & ": " & SummaryValue(summary, "skip") & "; " & _
        t("operator.preview.errors", "errors") & ": " & SummaryValue(summary, "errors")
End Function

Private Function ShouldShowPreviewRow(ByVal personalNumber As String, ByVal fio As String, ByVal resultText As String) As Boolean
    Dim searchableText As String

    Select Case mFilterMode
        Case "ERRORS"
            If Not mdlAttractionJournal.IsAttractionJournalPreviewError(resultText) Then Exit Function
        Case "CHANGES"
            If StrComp(resultText, t("operator.preview.result_change_code", mdlHelper.Ru(1041, 1091, 1076, 1077, 1090, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085)), vbTextCompare) <> 0 Then Exit Function
        Case "UNCHANGED"
            If StrComp(resultText, t("operator.preview.result_no_change_code", mdlHelper.Ru(1041, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081)), vbTextCompare) <> 0 Then Exit Function
    End Select

    searchableText = personalNumber & " " & fio & " " & resultText
    If Len(mSearchText) > 0 And InStr(1, searchableText, mSearchText, vbTextCompare) = 0 Then Exit Function
    ShouldShowPreviewRow = True
End Function

Private Sub SetFilter(ByVal filterMode As String)
    mFilterMode = filterMode
    RenderRows
End Sub

Public Sub SetFilterMode(ByVal filterMode As String)
    SetFilter filterMode
End Sub

Private Sub btnFilterAll_Click()
    SetFilter "ALL"
End Sub

Private Sub btnFilterErrors_Click()
    SetFilter "ERRORS"
End Sub

Private Sub btnFilterChanges_Click()
    SetFilter "CHANGES"
End Sub

Private Sub btnFilterUnchanged_Click()
    SetFilter "UNCHANGED"
End Sub

Private Sub txtSearch_Change()
    mSearchText = Trim$(txtSearch.text)
    RenderRows
End Sub

Private Function SummaryValue(ByVal summary As String, ByVal key As String) As String
    Dim item As Variant
    Dim prefix As String
    prefix = key & "="
    For Each item In Split(summary, "|")
        If Left$(CStr(item), Len(prefix)) = prefix Then
            SummaryValue = Mid$(CStr(item), Len(prefix) + 1)
            Exit Function
        End If
    Next item
End Function

Private Sub lstRows_Click()
    RenderSelected
End Sub

Private Sub lstRows_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    GoToSelectedRow
End Sub

Private Sub RenderSelected()
    Dim selectedIndex As Long
    Dim detailText As String

    selectedIndex = lstRows.listIndex
    If selectedIndex < 0 Then Exit Sub
    detailText = t("operator.preview.source_row", "Source row") & ": " & CStr(lstRows.List(selectedIndex, 0)) & vbCrLf
    detailText = detailText & t("operator.preview.name", "Name") & ": " & CStr(lstRows.List(selectedIndex, 2)) & vbCrLf
    detailText = detailText & t("operator.preview.personal_number", "Personal number") & ": " & CStr(lstRows.List(selectedIndex, 1)) & vbCrLf
    detailText = detailText & t("operator.preview.days", "Days") & ": " & CStr(lstRows.List(selectedIndex, 5)) & vbCrLf
    detailText = detailText & t("operator.preview.before", "Before") & ": " & CStr(lstRows.List(selectedIndex, 3)) & vbCrLf
    detailText = detailText & t("operator.preview.after", "After") & ": " & CStr(lstRows.List(selectedIndex, 4)) & vbCrLf
    detailText = detailText & t("operator.preview.result", "Result") & ": " & CStr(lstRows.List(selectedIndex, 7)) & vbCrLf
    detailText = detailText & t("operator.preview.reason", "Reason") & ": " & CStr(lstRows.List(selectedIndex, 8))
    txtDetail.text = detailText
End Sub

Private Sub btnGoToError_Click()
    Dim i As Long
    For i = 0 To lstRows.ListCount - 1
        If mdlAttractionJournal.IsAttractionJournalPreviewError(CStr(lstRows.List(i, 7))) Then
            lstRows.listIndex = i
            GoToSelectedRow
            Exit Sub
        End If
    Next i
    If mFilterMode <> "ERRORS" Or Len(mSearchText) > 0 Then
        mFilterMode = "ERRORS"
        mSearchText = vbNullString
        txtSearch.text = vbNullString
        RenderRows
        For i = 0 To lstRows.ListCount - 1
            If mdlAttractionJournal.IsAttractionJournalPreviewError(CStr(lstRows.List(i, 7))) Then
                lstRows.listIndex = i
                GoToSelectedRow
                Exit Sub
            End If
        Next i
    End If
    txtDetail.text = t("operator.preview.no_error", "No error row was found.")
End Sub

Private Sub btnSkip_Click()
    Dim personalNumber As String
    If lstRows.listIndex < 0 Then Exit Sub
    personalNumber = CStr(lstRows.List(lstRows.listIndex, 1))
    If mdlOperatorWorkflowV2.SkipJournalRowByPersonalNumber(personalNumber) Then
        mStatus = mdlOperatorWorkflowV2.RebuildOperatorJournalPreview()
        RenderRows
    Else
        txtDetail.text = t("operator.preview.skip_failed", "The selected row cannot be skipped.")
    End If
End Sub

Private Sub btnTransfer_Click()
    Dim resultText As String
    If Left$(mStatus, 3) <> "OK|" Or mStatus = "OK|EMPTY" Then
        txtDetail.text = t("operator.preview.transfer_blocked", "Transfer is blocked. Correct the errors and run the check again.")
        Exit Sub
    End If
    resultText = mdlAttractionJournal.CommitAttractionJournalTransfer(False)
    If Left$(resultText, 3) = "OK|" Then
        txtDetail.text = t("operator.preview.transfer_done", "Transfer completed. The workbook has not been saved.") & vbCrLf & FriendlyTransferResult(resultText)
        btnTransfer.Enabled = False
        btnOpenDso.Enabled = True
        btnDocuments.Enabled = True
    Else
        txtDetail.text = t("operator.preview.transfer_failed", "Transfer was not completed. Review the result and retry.")
    End If
End Sub

Private Function FriendlyTransferResult(ByVal rawResult As String) As String
    If Left$(rawResult, 3) = "OK|" Then
        FriendlyTransferResult = Mid$(rawResult, 4)
    ElseIf Left$(rawResult, 8) = "INVALID|" Then
        FriendlyTransferResult = t("operator.preview.transfer_blocked", "Transfer is blocked. Correct the errors and run the check again.")
    Else
        FriendlyTransferResult = t("operator.preview.transfer_failed", "Transfer was not completed. Review the result and retry.")
    End If
End Function

Private Sub btnOpenDso_Click()
    ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.DsoSheetName()).Activate
    Application.Goto ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.DsoSheetName()).Cells(2, 1), True
End Sub

Private Sub btnDocuments_Click()
    frmDsoDocumentPackage.Show
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub GoToSelectedRow()
    Dim selectedIndex As Long
    If lstRows.listIndex < 0 Then Exit Sub
    selectedIndex = lstRows.listIndex
    Me.Hide
    mdlOperatorWorkflowV2.GoToJournalRowByPersonalNumber CStr(lstRows.List(selectedIndex, 1))
    Unload Me
End Sub

Private Function FriendlyStatus(ByVal rawStatus As String) As String
    If Left$(rawStatus, 3) = "OK|" Then
        FriendlyStatus = t("operator.preview.ready", "Review the proposed changes.")
    ElseIf Left$(rawStatus, 8) = "INVALID|" Then
        FriendlyStatus = t("operator.preview.invalid", "Some rows need attention before transfer.")
    Else
        FriendlyStatus = t("operator.preview.failed", "The preview could not be completed.")
    End If
End Function

Private Function CellText(ByVal cell As Range) As String
    On Error GoTo Failed
    If isError(cell.Value2) Or IsEmpty(cell.Value2) Then Exit Function
    CellText = Trim$(CStr(cell.Value2))
    Exit Function
Failed:
    CellText = vbNullString
End Function

Private Function SourceRowForPersonalNumber(ByVal personalNumber As String) As Long
    Dim rowNumber As Long
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(mdlOperatorWorkflowV2.JournalSheetName())
    For rowNumber = 8 To 300
        If StrComp(CellText(ws.Cells(rowNumber, 4)), personalNumber, vbTextCompare) = 0 Then
            SourceRowForPersonalNumber = rowNumber
            Exit Function
        End If
    Next rowNumber
End Function

