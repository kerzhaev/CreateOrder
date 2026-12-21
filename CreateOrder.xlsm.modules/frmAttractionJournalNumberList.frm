VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAttractionJournalNumberList 
   Caption         =   "Add employees by number"
   ClientHeight    =   9900.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12795
   OleObjectBlob   =   "frmAttractionJournalNumberList.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAttractionJournalNumberList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mPreviewRaw As String
Private mPreviewState As String

Private Sub UserForm_Initialize()
    Me.caption = t("operator.add_list.title", "Add employees by personal number")
    lblTitle.caption = t("operator.add_list.instruction", "Paste one or more personal numbers. You can use spaces, commas, semicolons, line breaks, or an Excel column.")
    lblHint.caption = t("operator.add_list.hint", "Review the preflight summary before adding. Changing the list requires a new check.")
    lblSummaryTitle.caption = t("operator.add_list.summary.title", "Preflight summary")
    btnPreview.caption = t("operator.add_list.preview", "Check list")
    btnAdd.caption = t("operator.add_list.add", "Add to journal")
    btnCancel.caption = t("operator.add_list.cancel", "Cancel")
    txtSummary.text = t("operator.add_list.summary.empty", "Paste personal numbers and click Check list.")
    btnCancel.Cancel = True
    btnAdd.Default = False
    btnAdd.Enabled = False
    mPreviewRaw = vbNullString
    mPreviewState = vbNullString
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub txtNumbers_Change()
    mPreviewRaw = vbNullString
    mPreviewState = vbNullString
    btnAdd.Enabled = False
    lblSummaryTitle.caption = t("operator.add_list.summary.title", "Preflight summary")
End Sub

Private Sub btnPreview_Click()
    Dim resultText As String
    On Error GoTo Failed
    resultText = mdlAttractionJournal.BuildAttractionJournalEmployeeListPreview(txtNumbers.text)
    mPreviewRaw = txtNumbers.text
    mPreviewState = ParseState(resultText)
    txtSummary.text = FormatPreview(resultText)
    btnAdd.Enabled = (mPreviewState = "READY")
    Exit Sub
Failed:
    mPreviewState = "FAIL"
    txtSummary.text = Err.description
    btnAdd.Enabled = False
End Sub

Private Sub btnAdd_Click()
    On Error GoTo Failed
    If mPreviewState <> "READY" Or StrComp(txtNumbers.text, mPreviewRaw, vbBinaryCompare) <> 0 Then
        txtSummary.text = t("operator.add_list.summary.stale", "The list changed. Check it again before adding.")
        btnAdd.Enabled = False
        Exit Sub
    End If
    mdlAttractionJournal.AddAttractionJournalEmployeesFromList txtNumbers.text
    Unload Me
    Exit Sub
Failed:
    txtSummary.text = Err.description
    btnAdd.Enabled = False
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Function ParseState(ByVal resultText As String) As String
    Dim parts As Variant
    parts = Split(resultText, "|")
    If UBound(parts) >= 0 Then ParseState = CStr(parts(0))
End Function

Private Function FormatPreview(ByVal resultText As String) As String
    Dim parts As Variant
    Dim details As String
    Dim summary As String

    parts = Split(resultText, "|")
    If UBound(parts) < 1 Then
        FormatPreview = resultText
        Exit Function
    End If
    If CStr(parts(0)) = "INVALID" Or CStr(parts(0)) = "FAIL" Then
        FormatPreview = Mid$(resultText, InStr(1, resultText, "|", vbBinaryCompare) + 1)
        Exit Function
    End If
    If UBound(parts) < 10 Then
        FormatPreview = resultText
        Exit Function
    End If

    summary = tf("operator.add_list.summary.period", "Period: {period}", "{period}", CStr(parts(1))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.total", "Input values: {count}", "{count}", CStr(parts(2))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.found", "Found in staff: {count}", "{count}", CStr(parts(3))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.addable", "Will be added: {count}", "{count}", CStr(parts(4))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.already", "Already in journal: {count}", "{count}", CStr(parts(5))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.repeated", "Repeated in input: {count}", "{count}", CStr(parts(6))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.unknown", "Not found in staff: {count}", "{count}", CStr(parts(7))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.ambiguous", "Ambiguous matches: {count}", "{count}", CStr(parts(8))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.full", "No free journal row: {count}", "{count}", CStr(parts(9))) & vbCrLf
    summary = summary & tf("operator.add_list.summary.capacity", "Free journal rows: {count}", "{count}", CStr(parts(10)))

    If UBound(parts) >= 11 Then details = CStr(parts(11))
    If Len(details) > 0 Then
        summary = summary & vbCrLf & vbCrLf & t("operator.add_list.summary.details", "Details:") & vbCrLf & details
    ElseIf CStr(parts(0)) = "READY" Then
        summary = summary & vbCrLf & vbCrLf & t("operator.add_list.summary.ready", "Review the summary and click Add to journal.")
    Else
        summary = summary & vbCrLf & vbCrLf & t("operator.add_list.summary.no_addable", "There are no rows to add. Correct the list or close the form.")
    End If
    FormatPreview = summary
End Function
