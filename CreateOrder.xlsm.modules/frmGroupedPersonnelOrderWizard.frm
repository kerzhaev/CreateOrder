VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmGroupedPersonnelOrderWizard 
   Caption         =   "Единый кадровый приказ"
   ClientHeight    =   11610
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15360
   OleObjectBlob   =   "frmGroupedPersonnelOrderWizard.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmGroupedPersonnelOrderWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMonitorCenteredOnActivate As Boolean

Private mUpdatingSelection As Boolean

Private Sub UserForm_Initialize()
    Me.caption = t("personnel.grouped.title", "Единый кадровый приказ")
    lblDescription.caption = t("personnel.grouped.description", "Выберите сохранённые EventID через запятую. Порядок строк и параграфов будет сохранён.")
    lblEventsList.caption = t("personnel.grouped.events_list", "Сохранённые кадровые события (отметьте нужные или оставьте все снятыми для полного приказа)")
    btnSelectAll.caption = t("personnel.grouped.select_all", "Выбрать все")
    btnClearSelection.caption = t("personnel.grouped.clear_selection", "Снять выбор")
    lblSelection.caption = t("personnel.grouped.selection", "EventID (необязательно)")
    lblReadOnly.caption = t("personnel.grouped.read_only", "Проверка не изменяет реестры; экспорт блокируется при неполной записи.")
    btnPreview.caption = t("personnel.grouped.preview", "Проверить")
    btnExport.caption = t("personnel.grouped.export", "Сформировать DOCX")
    btnClose.caption = t("common.close", "Закрыть")
    lblSummary.caption = t("personnel.grouped.not_loaded", "Проверка ещё не запускалась.")
    txtReport.Text = vbNullString
    PopulateSelectableEvents ""
    btnClose.Cancel = True
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

Private Sub PopulateSelectableEvents(ByVal preserveCsv As String)
    Dim items As Collection
    Dim item As Object
    Dim rowIdx As Long
    Dim fioText As String
    Dim selectedSet As Object
    Dim token As Variant
    Dim eventIdText As String

    mUpdatingSelection = True
    lstEvents.Clear
    Set selectedSet = CreateObject("Scripting.Dictionary")
    selectedSet.CompareMode = vbTextCompare
    If Len(Trim$(preserveCsv)) > 0 Then
        For Each token In Split(preserveCsv, ",")
            eventIdText = Trim$(CStr(token))
            If eventIdText <> "" Then selectedSet(eventIdText) = True
        Next token
    End If

    On Error Resume Next
    Set items = mdlGroupedPersonnelOrderExport.ListSelectableGroupedEvents()
    On Error GoTo 0
    If Not items Is Nothing Then
        For Each item In items
            fioText = CStr(item("fio"))
            If Len(fioText) = 0 Then fioText = CStr(item("employee_id"))
            lstEvents.AddItem fioText
            rowIdx = lstEvents.ListCount - 1
            lstEvents.List(rowIdx, 1) = CStr(item("event_type_label"))
            lstEvents.List(rowIdx, 2) = CStr(item("event_date"))
            lstEvents.List(rowIdx, 3) = CStr(item("status"))
            eventIdText = CStr(item("event_id"))
            lstEvents.List(rowIdx, 4) = eventIdText
            If selectedSet.exists(eventIdText) Then lstEvents.selected(rowIdx) = True
        Next item
    End If
    mUpdatingSelection = False
End Sub

Private Sub SyncSelectedEventIDs()
    Dim i As Long
    Dim joined As String
    Dim evId As String

    For i = 0 To lstEvents.ListCount - 1
        If lstEvents.selected(i) Then
            evId = Trim$(CStr(lstEvents.List(i, 4)))
            If evId <> "" Then
                If joined <> "" Then joined = joined & ","
                joined = joined & evId
            End If
        End If
    Next i
    txtEventIDs.Text = joined
End Sub

Private Sub lstEvents_Change()
    If mUpdatingSelection Then Exit Sub
    SyncSelectedEventIDs
End Sub

Private Sub btnSelectAll_Click()
    Dim i As Long
    mUpdatingSelection = True
    For i = 0 To lstEvents.ListCount - 1
        lstEvents.selected(i) = True
    Next i
    mUpdatingSelection = False
    SyncSelectedEventIDs
End Sub

Private Sub btnClearSelection_Click()
    Dim i As Long
    mUpdatingSelection = True
    For i = 0 To lstEvents.ListCount - 1
        lstEvents.selected(i) = False
    Next i
    mUpdatingSelection = False
    SyncSelectedEventIDs
End Sub

Private Sub btnPreview_Click()
    Dim rawReport As String
    On Error GoTo Failed
    rawReport = mdlGroupedPersonnelOrderExport.BuildGroupedPersonnelOrderReport(Trim$(txtEventIDs.Text))
    txtReport.Text = mdlGroupedPersonnelOrderExport.FormatGroupedOrderReportForUi(rawReport)
    If Left$(rawReport, 3) = "OK|" Then
        lblSummary.caption = t("personnel.grouped.valid", "Данные готовы к формированию DOCX.")
    Else
        lblSummary.caption = t("personnel.grouped.invalid", "Есть ошибки. Исправьте строки, отмеченные в отчёте.")
    End If
    Exit Sub
Failed:
    lblSummary.caption = tf("personnel.grouped.failed", "Проверка не выполнена: {error}", "{error}", Err.description)
    txtReport.Text = vbNullString
End Sub

Private Sub btnExport_Click()
    Dim outputPath As String
    Dim rawReport As String
    Dim currentSelection As String
    On Error GoTo Failed
    currentSelection = Trim$(txtEventIDs.Text)
    outputPath = mdlGroupedPersonnelOrderExport.ExportGroupedPersonnelOrder(currentSelection)
    lblSummary.caption = tf("personnel.grouped.exported", "DOCX сформирован: {path}", "{path}", outputPath)
    rawReport = mdlGroupedPersonnelOrderExport.BuildGroupedPersonnelOrderReport(currentSelection)
    txtReport.Text = mdlGroupedPersonnelOrderExport.FormatGroupedOrderReportForUi(rawReport)
    PopulateSelectableEvents currentSelection
    Exit Sub
Failed:
    lblSummary.caption = tf("personnel.grouped.failed", "Экспорт не выполнен: {error}", "{error}", Err.description)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
