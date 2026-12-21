VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmDsoDocumentPackage 
   Caption         =   "DSO document package"
   ClientHeight    =   10695
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15360
   OleObjectBlob   =   "frmDsoDocumentPackage.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmDsoDocumentPackage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mFailedRoutes As String

Private Sub UserForm_Initialize()
    Me.caption = t("operator.package.title", "DSO document package")
    lblTitle.caption = t("operator.package.instruction", "Choose documents to create from the DSO sheet.")
    lblScope.caption = mdlOperatorWorkflowV2.BuildDsoScopeSummary()
    chkMainOrder.caption = t("operator.package.main", "Main DSO order")
    chkRiskOrder.caption = t("operator.package.risk", "Risk order")
    chkDsoReports.caption = t("operator.package.dso_reports", "DSO reports")
    chkRiskReports.caption = t("operator.package.risk_reports", "Risk reports")
    chkCertificate.caption = t("operator.package.certificate", "DSO certificates")
    chkAttractionList.caption = t("operator.package.attraction_list", "Attraction list")
    lblDateFormat.caption = t("operator.package.date_format", "Date format for the main order")
    optNumeric.caption = t("operator.package.numeric", "Numeric dates")
    optWords.caption = t("operator.package.words", "Months in words")
    lblFolder.caption = t("operator.package.folder", "Output folder")
    btnBrowse.caption = t("operator.package.browse", "Browse")
    btnOpenFolder.caption = t("operator.package.open_folder", "Open last package folder")
    btnRun.caption = t("operator.package.run", "Create selected")
    btnStop.caption = t("operator.package.stop", "Stop after current")
    btnRetry.caption = t("operator.package.retry", "Retry failures")
    btnClose.caption = t("operator.package.close", "Close")
    lblProgress.caption = t("operator.package.ready", "Ready")
    txtFolder.text = mdlOperatorWorkflowV2.BuildDefaultOutputFolder()
    txtResults.text = t("operator.package.summary", "Select documents and an output folder.")
    chkMainOrder.value = True
    chkDsoReports.value = True
    chkCertificate.value = True
    optNumeric.value = True
    btnStop.Enabled = False
    btnRetry.Enabled = False
    btnClose.Cancel = True
    btnRun.Default = False
    mFailedRoutes = vbNullString
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If mdlOperatorWorkflowV2.IsPackageRunning() Then
        Cancel = True
        mdlOperatorWorkflowV2.RequestPackageStop
        lblProgress.caption = t("operator.package.stop_requested", "Stop requested after the current document.")
    End If
End Sub

Public Sub SetProgressText(ByVal progressText As String)
    lblProgress.caption = progressText
    DoEvents
End Sub

Private Sub btnBrowse_Click()
    Dim dialog As Object
    On Error GoTo Failed
    Set dialog = Application.FileDialog(4)
    dialog.AllowMultiSelect = False
    dialog.title = t("operator.package.folder_picker", "Choose the output folder")
    If dialog.Show = -1 Then txtFolder.text = CStr(dialog.SelectedItems(1))
    Exit Sub
Failed:
    lblProgress.caption = Err.description
End Sub

Private Sub btnOpenFolder_Click()
    mdlOperatorWorkflowV2.OpenLastPackageFolder
End Sub

Private Sub btnRun_Click()
    RunPackage SelectedRoutes()
End Sub

Private Sub btnRetry_Click()
    If Len(Trim$(mFailedRoutes)) > 0 Then RunPackage mFailedRoutes
End Sub

Private Sub btnStop_Click()
    If mdlOperatorWorkflowV2.IsPackageRunning() Then
        mdlOperatorWorkflowV2.RequestPackageStop
        lblProgress.caption = t("operator.package.stop_requested", "Stop requested after the current document.")
    End If
End Sub

Private Sub btnClose_Click()
    If mdlOperatorWorkflowV2.IsPackageRunning() Then
        mdlOperatorWorkflowV2.RequestPackageStop
        Exit Sub
    End If
    Unload Me
End Sub

Private Sub RunPackage(ByVal routes As String)
    Dim resultText As String
    If Len(Trim$(routes)) = 0 Then
        lblProgress.caption = t("operator.package.no_selection", "Select at least one document.")
        Exit Sub
    End If
    If Len(Trim$(txtFolder.text)) = 0 Then txtFolder.text = ThisWorkbook.Path
    btnRun.Enabled = False
    btnRetry.Enabled = False
    btnStop.Enabled = True
    lblProgress.caption = t("operator.package.running_short", "Creating documents...")
    resultText = mdlOperatorWorkflowV2.RunDsoDocumentPackage(routes, Trim$(txtFolder.text), CBool(optWords.value))
    mFailedRoutes = mdlOperatorWorkflowV2.GetLastFailedRoutes()
    txtResults.text = FriendlyPackageReport(mdlOperatorWorkflowV2.GetLastPackageReport())
    btnRun.Enabled = True
    btnStop.Enabled = False
    btnRetry.Enabled = (Len(Trim$(mFailedRoutes)) > 0)
    If Left$(resultText, 3) = "OK|" Then
        lblProgress.caption = t("operator.package.completed", "Completed")
    ElseIf Left$(resultText, 7) = "CANCEL|" Then
        lblProgress.caption = t("operator.package.cancelled", "Stopped by the user")
    Else
        lblProgress.caption = t("operator.package.partial", "Completed with issues")
    End If
End Sub

Private Function FriendlyPackageReport(ByVal rawReport As String) As String
    Dim lineText As Variant
    Dim formattedText As String
    For Each lineText In Split(rawReport, vbCrLf)
        If Len(Trim$(CStr(lineText))) > 0 Then
            If Left$(CStr(lineText), 5) = "PASS|" Then
                formattedText = formattedText & t("operator.package.report_ok", "Ready") & ": " & Mid$(CStr(lineText), 6)
            ElseIf Left$(CStr(lineText), 5) = "FAIL|" Then
                formattedText = formattedText & t("operator.package.report_error", "Error") & ": " & Mid$(CStr(lineText), 6)
            ElseIf Left$(CStr(lineText), 9) = "STOPPED |" Then
                formattedText = formattedText & t("operator.package.report_stopped", "Stopped") & ": " & Mid$(CStr(lineText), 10)
            Else
                formattedText = formattedText & CStr(lineText)
            End If
            formattedText = formattedText & vbCrLf
        End If
    Next lineText
    FriendlyPackageReport = formattedText
End Function

Private Function SelectedRoutes() As String
    If chkMainOrder.value Then SelectedRoutes = AddRoute(SelectedRoutes, "MAIN")
    If chkRiskOrder.value Then SelectedRoutes = AddRoute(SelectedRoutes, "RISK")
    If chkDsoReports.value Then SelectedRoutes = AddRoute(SelectedRoutes, "DSO_REPORTS")
    If chkRiskReports.value Then SelectedRoutes = AddRoute(SelectedRoutes, "RISK_REPORTS")
    If chkCertificate.value Then SelectedRoutes = AddRoute(SelectedRoutes, "CERTIFICATE")
    If chkAttractionList.value Then SelectedRoutes = AddRoute(SelectedRoutes, "ATTRACTION_LIST")
End Function

Private Function AddRoute(ByVal currentText As String, ByVal routeKey As String) As String
    If Len(currentText) > 0 Then currentText = currentText & ","
    AddRoute = currentText & routeKey
End Function
