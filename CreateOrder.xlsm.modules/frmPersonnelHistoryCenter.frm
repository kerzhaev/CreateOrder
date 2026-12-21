VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmPersonnelHistoryCenter 
   Caption         =   "Personnel history and documents"
   ClientHeight    =   11010
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15360
   OleObjectBlob   =   "frmPersonnelHistoryCenter.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmPersonnelHistoryCenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMonitorCenteredOnActivate As Boolean

Private mEmployeeID As String
Private mReport As String
Private mTimelineRows As Collection

Private Sub UserForm_Initialize()
    Me.caption = t("history.center.title", "Personnel history and documents")
    lblDescription.caption = t("history.center.description", "Search and review saved personnel history without changing registries.")
    lblEmployeeQuery.caption = t("history.center.employee_query", "Employee search")
    lblEventID.caption = t("history.center.event_id", "EventID")
    lblDocumentID.caption = t("history.center.document_id", "DocumentID")
    lblTimelineHeader.caption = t("history.center.columns_header", "Раздел | Дата | Тип / Код | Детали | ID")
    lblReadOnly.caption = t("history.center.read_only", "Read-only view: actions run only after an explicit click.")
    btnSearch.caption = t("history.center.search", "Find")
    btnOpenDocument.caption = t("history.center.open_document", "Open document")
    btnRepeatExport.caption = t("history.center.repeat_export", "Repeat export")
    btnPrepareCorrection.caption = t("history.center.prepare_correction", "Prepare correction")
    btnClose.caption = t("history.center.close", "Close")
    lblSummary.caption = t("history.center.not_loaded", "Not loaded.")
    lstTimeline.Clear
    Set mTimelineRows = New Collection
    txtTimeline.Text = t("history.center.select_hint", "Выберите строку из таблицы — EventID и DocumentID подставятся автоматически.")
    mEmployeeID = vbNullString
    mReport = vbNullString
    btnClose.Cancel = True
    btnSearch.Default = True
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

Private Sub txtEmployeeQuery_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        btnSearch_Click
    End If
End Sub

Private Sub btnSearch_Click()
    On Error GoTo Failed
    mEmployeeID = mdlPersonnelHistoryCenter.ResolvePersonnelHistoryEmployeeID(Trim$(txtEmployeeQuery.Text))
    mReport = mdlPersonnelHistoryCenter.BuildPersonnelHistoryCenterReport(Trim$(txtEmployeeQuery.Text), Trim$(txtEventID.Text), Trim$(txtDocumentID.Text))
    PopulateTimelineList
    txtTimeline.Text = mReport
    lblSummary.caption = Replace$(Split(mReport, vbCrLf)(UBound(Split(mReport, vbCrLf))), "SUMMARY | ", vbNullString)
    Exit Sub
Failed:
    mEmployeeID = vbNullString
    mReport = vbNullString
    lstTimeline.Clear
    Set mTimelineRows = New Collection
    txtTimeline.Text = vbNullString
    lblSummary.caption = tf("history.center.action_failed", "History search failed: {error}", "{error}", Err.description)
End Sub

Private Sub PopulateTimelineList()
    Dim item As Object
    Dim rowIdx As Long
    Dim idText As String

    lstTimeline.Clear
    Set mTimelineRows = mdlPersonnelHistoryCenter.GetPersonnelHistoryRows(Trim$(txtEmployeeQuery.Text), Trim$(txtEventID.Text), Trim$(txtDocumentID.Text))
    For Each item In mTimelineRows
        idText = CStr(item("document_id"))
        If Len(idText) = 0 Then idText = CStr(item("event_id"))
        lstTimeline.AddItem CStr(item("kind"))
        rowIdx = lstTimeline.ListCount - 1
        lstTimeline.List(rowIdx, 1) = CStr(item("date_text"))
        lstTimeline.List(rowIdx, 2) = CStr(item("title"))
        lstTimeline.List(rowIdx, 3) = CStr(item("details"))
        lstTimeline.List(rowIdx, 4) = idText
    Next item
End Sub

Private Sub lstTimeline_Click()
    Dim idx As Long
    Dim item As Object

    idx = lstTimeline.ListIndex
    If idx < 0 Or mTimelineRows Is Nothing Then Exit Sub
    If idx + 1 > mTimelineRows.count Then Exit Sub
    Set item = mTimelineRows(idx + 1)
    txtEventID.Text = CStr(item("event_id"))
    txtDocumentID.Text = CStr(item("document_id"))
    txtTimeline.Text = CStr(item("raw_line"))
End Sub

Private Sub lstTimeline_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim idx As Long
    Dim item As Object

    idx = lstTimeline.ListIndex
    If idx < 0 Or mTimelineRows Is Nothing Then Exit Sub
    If idx + 1 > mTimelineRows.count Then Exit Sub
    Set item = mTimelineRows(idx + 1)
    lstTimeline_Click
    If Len(Trim$(CStr(item("document_id")))) > 0 Or StrComp(CStr(item("kind")), "Документ", vbTextCompare) = 0 Then
        btnOpenDocument_Click
    End If
End Sub

Private Function EnsureEmployeeLoaded() As Boolean
    On Error GoTo Failed
    If Len(mEmployeeID) = 0 Then
        mEmployeeID = mdlPersonnelHistoryCenter.ResolvePersonnelHistoryEmployeeID(Trim$(txtEmployeeQuery.Text))
        mReport = mdlPersonnelHistoryCenter.BuildPersonnelHistoryCenterReport(Trim$(txtEmployeeQuery.Text), Trim$(txtEventID.Text), Trim$(txtDocumentID.Text))
        PopulateTimelineList
        txtTimeline.Text = mReport
    End If
    EnsureEmployeeLoaded = (Len(mEmployeeID) > 0)
    Exit Function
Failed:
    lblSummary.caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.description)
End Function

Private Sub btnOpenDocument_Click()
    On Error GoTo Failed
    If Not EnsureEmployeeLoaded Then Exit Sub
    mdlPersonnelHistoryCenter.OpenPersonnelHistoryDocument mEmployeeID, Trim$(txtEventID.Text), Trim$(txtDocumentID.Text)
    lblSummary.caption = t("history.center.action_done", "Document opened.")
    Exit Sub
Failed:
    lblSummary.caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.description)
End Sub

Private Sub btnRepeatExport_Click()
    On Error GoTo Failed
    If Not EnsureEmployeeLoaded Then Exit Sub
    lblSummary.caption = mdlPersonnelHistoryCenter.RepeatPersonnelHistoryExport(mEmployeeID, Trim$(txtEventID.Text))
    Exit Sub
Failed:
    lblSummary.caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.description)
End Sub

Private Sub btnPrepareCorrection_Click()
    On Error GoTo Failed
    If Not EnsureEmployeeLoaded Then Exit Sub
    mdlPersonnelHistoryCenter.PreparePersonnelHistoryCorrectionFromCenter mEmployeeID, Trim$(txtEventID.Text)
    lblSummary.caption = t("history.center.action_done", "Correction is prepared for review.")
    Exit Sub
Failed:
    lblSummary.caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.description)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
