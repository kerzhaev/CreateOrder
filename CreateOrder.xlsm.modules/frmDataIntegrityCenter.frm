VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDataIntegrityCenter 
   Caption         =   "Data integrity center"
   ClientHeight    =   9810.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14955
   OleObjectBlob   =   "frmDataIntegrityCenter.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmDataIntegrityCenter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMonitorCenteredOnActivate As Boolean

Private mReport As String
Private mFilteredRows As Collection

Private Sub UserForm_Initialize()
    Me.caption = t("integrity.form.title", "Data integrity center")
    lblDescription.caption = t("integrity.form.description", "Read-only diagnostics of personnel registries.")
    lblSeverity.caption = t("integrity.form.severity", "Severity")
    lblCategory.caption = t("integrity.form.category", "Category")
    lblColumnsHeader.caption = t("integrity.form.columns_header", "Уровень | Категория | Запись | Описание | Рекомендация")
    lblReadOnly.caption = t("integrity.form.readonly", "Read-only: no correction is performed.")
    btnScan.caption = t("integrity.form.scan", "Scan")
    btnClose.caption = t("integrity.form.close", "Close")
    cboSeverity.Clear
    cboSeverity.AddItem t("integrity.form.all", "ALL")
    cboSeverity.AddItem "ERROR"
    cboSeverity.AddItem "WARNING"
    cboSeverity.ListIndex = 0
    cboCategory.Clear
    cboCategory.AddItem t("integrity.form.all", "ALL")
    cboCategory.ListIndex = 0
    lstFindings.Clear
    Set mFilteredRows = New Collection
    lblSummary.caption = t("integrity.form.not_scanned", "Not scanned.")
    txtFindings.Text = t("integrity.form.detail_hint", "Выберите строку выше для просмотра подробностей и рекомендации.")
    mReport = vbNullString
    btnClose.Cancel = True
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

Private Sub btnScan_Click()
    On Error GoTo Failed
    mReport = mdlPersonnelDataIntegrity.BuildPersonnelDataIntegrityReport()
    PopulateCategories
    RenderFiltered
    lblSummary.caption = Replace$(Split(mReport, vbCrLf)(0), "Integrity scan | ", vbNullString)
    Exit Sub
Failed:
    mReport = vbNullString
    lstFindings.Clear
    Set mFilteredRows = New Collection
    txtFindings.Text = t("integrity.form.scan_failed", "Integrity scan failed.")
    lblSummary.caption = t("integrity.form.scan_failed", "Integrity scan failed.")
End Sub

Private Sub cboSeverity_Change()
    RenderFiltered
End Sub

Private Sub cboCategory_Change()
    RenderFiltered
End Sub

Private Sub lstFindings_Click()
    ShowSelectedFindingDetails
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub PopulateCategories()
    Dim lines As Variant
    Dim lineText As String
    Dim parts As Variant
    Dim i As Long
    Dim categoryText As String

    cboCategory.Clear
    cboCategory.AddItem t("integrity.form.all", "ALL")
    If Len(mReport) = 0 Then Exit Sub
    lines = Split(mReport, vbCrLf)
    For i = 1 To UBound(lines)
        lineText = CStr(lines(i))
        parts = Split(lineText, " | ")
        If UBound(parts) >= 1 Then
            categoryText = CStr(parts(1))
            If Not CategoryExists(categoryText) Then cboCategory.AddItem categoryText
        End If
    Next i
    cboCategory.ListIndex = 0
End Sub

Private Function CategoryExists(ByVal categoryText As String) As Boolean
    Dim i As Long
    For i = 0 To cboCategory.ListCount - 1
        If StrComp(CStr(cboCategory.List(i)), categoryText, vbTextCompare) = 0 Then
            CategoryExists = True
            Exit Function
        End If
    Next i
End Function

Private Sub RenderFiltered()
    Dim lines As Variant
    Dim lineText As String
    Dim parts As Variant
    Dim allToken As String
    Dim severityFilter As String
    Dim categoryFilter As String
    Dim showAllSeverity As Boolean
    Dim showAllCategory As Boolean
    Dim i As Long
    Dim rowIdx As Long
    Dim sevText As String
    Dim catText As String
    Dim entityText As String
    Dim msgText As String
    Dim actionText As String

    lstFindings.Clear
    Set mFilteredRows = New Collection
    If Len(mReport) = 0 Then
        txtFindings.Text = t("integrity.form.detail_hint", "Выберите строку выше для просмотра подробностей и рекомендации.")
        Exit Sub
    End If
    allToken = UCase$(Trim$(t("integrity.form.all", "ALL")))
    severityFilter = UCase$(Trim$(CStr("" & cboSeverity.value)))
    categoryFilter = UCase$(Trim$(CStr("" & cboCategory.value)))
    showAllSeverity = (cboSeverity.ListIndex <= 0 Or severityFilter = "ALL" Or severityFilter = allToken Or severityFilter = "")
    showAllCategory = (cboCategory.ListIndex <= 0 Or categoryFilter = "ALL" Or categoryFilter = allToken Or categoryFilter = "")
    lines = Split(mReport, vbCrLf)
    For i = 1 To UBound(lines)
        lineText = CStr(lines(i))
        parts = Split(lineText, " | ")
        If UBound(parts) >= 1 Then
            sevText = Trim$(CStr(parts(0)))
            catText = Trim$(CStr(parts(1)))
            If (showAllSeverity Or UCase$(sevText) = severityFilter) And (showAllCategory Or UCase$(catText) = categoryFilter) Then
                entityText = vbNullString
                msgText = vbNullString
                actionText = vbNullString
                If UBound(parts) >= 3 Then
                    entityText = Trim$(CStr(parts(2))) & ": " & Trim$(CStr(parts(3)))
                ElseIf UBound(parts) >= 2 Then
                    entityText = Trim$(CStr(parts(2)))
                End If
                If UBound(parts) >= 4 Then msgText = Trim$(CStr(parts(4)))
                If UBound(parts) >= 5 Then actionText = Trim$(CStr(parts(5)))

                lstFindings.AddItem sevText
                rowIdx = lstFindings.ListCount - 1
                lstFindings.List(rowIdx, 1) = catText
                lstFindings.List(rowIdx, 2) = entityText
                lstFindings.List(rowIdx, 3) = msgText
                lstFindings.List(rowIdx, 4) = actionText
                mFilteredRows.Add lineText
            End If
        End If
    Next i
    If lstFindings.ListCount > 0 Then
        lstFindings.ListIndex = 0
        ShowSelectedFindingDetails
    Else
        txtFindings.Text = CStr(lines(0))
    End If
End Sub

Private Sub ShowSelectedFindingDetails()
    Dim idx As Long
    Dim parts As Variant
    Dim detailText As String

    idx = lstFindings.ListIndex
    If idx < 0 Or mFilteredRows Is Nothing Then Exit Sub
    If idx + 1 > mFilteredRows.count Then Exit Sub
    parts = Split(CStr(mFilteredRows(idx + 1)), " | ")
    If UBound(parts) >= 5 Then
        detailText = "Уровень: " & Trim$(CStr(parts(0))) & vbCrLf & _
            "Категория: " & Trim$(CStr(parts(1))) & vbCrLf & _
            "Запись: " & Trim$(CStr(parts(2))) & " (" & Trim$(CStr(parts(3))) & ")" & vbCrLf & _
            "Описание: " & Trim$(CStr(parts(4))) & vbCrLf & _
            "Рекомендация: " & Trim$(CStr(parts(5)))
    Else
        detailText = CStr(mFilteredRows(idx + 1))
    End If
    txtFindings.Text = detailText
End Sub

