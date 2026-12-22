Attribute VB_Name = "mdlOperatorWorkflowV2"
Option Explicit

Private mPreviewStatus As String
Private mPackageMode As Boolean
Private mPackageOutputFolder As String
Private mPackageStopRequested As Boolean
Private mPackageRunning As Boolean
Private mLastPackageReport As String
Private mLastFailedRoutes As String
Private mLastPackageOutputFolder As String

Public Sub GetOperatorRibbonLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = OperatorRibbonText(CStr(control.Id))
End Sub

Public Sub GetOperatorRibbonScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = OperatorRibbonTip(CStr(control.Id), False)
End Sub

Public Sub GetOperatorRibbonSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = OperatorRibbonTip(CStr(control.Id), True)
End Sub

Private Function OperatorRibbonText(ByVal controlId As String) As String
    Dim key As String
    Dim fallbackText As String

    key = "ribbon.ui." & controlId & ".label"
    Select Case controlId
        Case "journalGroup": fallbackText = mdlHelper.Ru(1046, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103)
        Case "journalOpen": fallbackText = mdlHelper.Ru(49, 46, 32, 1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083)
        Case "journalFillMenu": fallbackText = mdlHelper.Ru(50, 46, 32, 1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083)
        Case "journalCheck": fallbackText = mdlHelper.Ru(51, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083)
        Case "journalTransfer": fallbackText = mdlHelper.Ru(52, 46, 32, 1055, 1077, 1088, 1077, 1085, 1077, 1089, 1090, 1080, 32, 1074, 32, 1044, 1057, 1054)
        Case "journalAddEmployees": fallbackText = mdlHelper.Ru(1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074)
        Case "journalSelectFromStaff": fallbackText = "Select from staff"
        Case "journalLoadLastMonth": fallbackText = mdlHelper.Ru(1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1087, 1086, 1089, 1083, 1077, 1076, 1085, 1080, 1081, 32, 1084, 1077, 1089, 1103, 1094)
        Case "journalRemoveSelected": fallbackText = "Remove selected"
        Case "journalCancelPreview": fallbackText = "Cancel preview"
        Case "dsoPreparationGroup": fallbackText = mdlHelper.Ru(1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1072, 32, 1044, 1057, 1054)
        Case "dsoOpen": fallbackText = mdlHelper.Ru(1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1044, 1057, 1054)
        Case "dsoImportWord": fallbackText = mdlHelper.Ru(1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 1079, 32, 87, 111, 114, 100)
        Case "dsoCheck": fallbackText = mdlHelper.Ru(1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1044, 1057, 1054)
        Case "dsoDocumentsGroup": fallbackText = mdlHelper.Ru(1044, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099, 32, 1087, 1086, 32, 1044, 1057, 1054)
        Case "dsoDocumentPackage": fallbackText = mdlHelper.Ru(53, 46, 32, 1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099)
        Case "dsoDocumentPackageSplit": fallbackText = mdlHelper.Ru(53, 46, 32, 1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099)
        Case "dsoDocumentQuickMenu": fallbackText = "Quick document commands"
        Case "mainExport": fallbackText = "Main DSO order"
        Case "riskOrder": fallbackText = "Risk order"
        Case "raportDsoExport": fallbackText = "DSO reports"
        Case "raportRiskExport": fallbackText = "Risk reports"
        Case "spravkaExport": fallbackText = "DSO certificate"
        Case "attractionListExport": fallbackText = "Attraction list"
        Case "dsoOpenFolder": fallbackText = mdlHelper.Ru(1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1087, 1082, 1091)
        Case "allowancesGroup": fallbackText = mdlHelper.Ru(1054, 1090, 1076, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080)
        Case "allowancesPrepareMenu": fallbackText = mdlHelper.Ru(1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082)
        Case "allowancesExport": fallbackText = mdlHelper.Ru(1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1088, 1080, 1082, 1072, 1079)
        Case "dataReportsMenu": fallbackText = mdlHelper.Ru(1044, 1072, 1085, 1085, 1099, 1077, 32, 1080, 32, 1086, 1090, 1095, 1105, 1090, 1099)
        Case "dataChecksMenu": fallbackText = mdlHelper.Ru(1055, 1088, 1086, 1074, 1077, 1088, 1082, 1080)
        Case "dataServiceMenu": fallbackText = mdlHelper.Ru(1057, 1077, 1088, 1074, 1080, 1089)
         Case "systemGroup": fallbackText = mdlHelper.Ru(1053, 1072, 32, 1080, 1089, 1087, 1099, 1090, 1072, 1085, 1080, 1080)
        Case Else: fallbackText = controlId
    End Select
    OperatorRibbonText = t(key, fallbackText)
End Function

Private Function OperatorRibbonTip(ByVal controlId As String, ByVal isSuper As Boolean) As String
    Dim key As String
    Dim fallbackText As String

    key = "ribbon.ui." & controlId & IIf(isSuper, ".supertip", ".screentip")
    Select Case controlId
        Case "journalGroup": fallbackText = mdlHelper.Ru(1055, 1086, 1096, 1072, 1075, 1086, 1074, 1072, 1103, 32, 1088, 1072, 1073, 1086, 1090, 1072, 32, 1089, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1086, 1084, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103)
        Case "dsoPreparationGroup": fallbackText = mdlHelper.Ru(1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1089, 1086, 1089, 1090, 1072, 1074, 1072, 32, 1044, 1057, 1054)
        Case "dsoDocumentsGroup": fallbackText = mdlHelper.Ru(1060, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 32, 1087, 1086, 32, 1044, 1057, 1054)
        Case Else: fallbackText = OperatorRibbonText(controlId)
    End Select
    OperatorRibbonTip = t(key, fallbackText)
End Function

Public Sub OnOperatorJournalOpenClick(control As IRibbonControl)
    On Error GoTo Failed
    mdlAttractionJournal.OpenAttractionJournal
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_open", Err.Description
End Sub

Public Sub OnOperatorJournalFillClick(control As IRibbonControl)
    On Error GoTo Failed
    mdlAttractionJournal.AddAttractionJournalEmployees
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_fill", Err.Description
End Sub

Public Sub OnOperatorJournalSelectFromStaffClick(control As IRibbonControl)
    On Error GoTo Failed
    frmAttractionJournalStaffPicker.Show
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_fill", Err.Description
End Sub

Public Sub OnOperatorJournalLoadLastMonthClick(control As IRibbonControl)
    On Error GoTo Failed
    mdlAttractionJournal.LoadAttractionJournalLastMonth
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_open", Err.Description
End Sub

Public Sub OnOperatorJournalRemoveSelectedClick(control As IRibbonControl)
    On Error GoTo Failed
    mdlAttractionJournal.RemoveSelectedAttractionJournalEmployees
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_fill", Err.Description
End Sub

Public Sub OnOperatorJournalCheckClick(control As IRibbonControl)
    On Error GoTo Failed
    mPreviewStatus = mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus()
    HideTechnicalJournalPreview
    frmAttractionTransferPreview.Show
    Exit Sub
Failed:
    mPreviewStatus = "FAIL|" & Err.Description
    HideTechnicalJournalPreview
    On Error Resume Next
    frmAttractionTransferPreview.Show
    On Error GoTo 0
End Sub

Public Sub OnOperatorJournalTransferClick(control As IRibbonControl)
    If Left$(mPreviewStatus, 3) = "OK|" And mPreviewStatus <> "OK|EMPTY" Then
        On Error GoTo Failed
        mdlAttractionJournal.ConfirmAttractionJournalTransfer
        Exit Sub
    End If
    OnOperatorJournalCheckClick control
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_fill", Err.Description
End Sub

Public Sub OnOperatorJournalCancelClick(control As IRibbonControl)
    On Error GoTo Failed
    mdlAttractionJournal.CancelAttractionJournalTransfer
    Exit Sub
Failed:
    ShowOperatorError "operator.error.journal_cancel", Err.Description
End Sub

Public Function RebuildOperatorJournalPreview() As String
    mPreviewStatus = mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus()
    HideTechnicalJournalPreview
    RebuildOperatorJournalPreview = mPreviewStatus
End Function

Public Function GetOperatorJournalPreviewStatus() As String
    GetOperatorJournalPreviewStatus = mPreviewStatus
End Function

Public Function SkipJournalRowByPersonalNumber(ByVal personalNumber As String) As Boolean
    Dim ws As Worksheet
    Dim rowNumber As Long
    Dim previousEvents As Boolean

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(JournalSheetName())
    For rowNumber = 8 To 300
        If StrComp(Trim$(CStr(ws.Cells(rowNumber, 4).Value2)), Trim$(personalNumber), vbTextCompare) = 0 Then
            previousEvents = Application.EnableEvents
            Application.EnableEvents = False
            ws.Cells(rowNumber, mdlAttractionJournal.JOURNAL_ACTION_COLUMN).Value2 = mdlHelper.Ru(1055, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1100)
            Application.EnableEvents = previousEvents
            SkipJournalRowByPersonalNumber = True
            Exit Function
        End If
    Next rowNumber
    Exit Function
Failed:
    On Error Resume Next
    Application.EnableEvents = previousEvents
    On Error GoTo 0
End Function

Public Sub GoToJournalRowByPersonalNumber(ByVal personalNumber As String)
    Dim ws As Worksheet
    Dim rowNumber As Long

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(JournalSheetName())
    For rowNumber = 8 To 300
        If StrComp(Trim$(CStr(ws.Cells(rowNumber, 4).Value2)), Trim$(personalNumber), vbTextCompare) = 0 Then
            ws.Activate
            Application.Goto ws.Cells(rowNumber, 4), True
            Exit Sub
        End If
    Next rowNumber
Failed:
End Sub

Public Sub OnOperatorDsoOpenClick(control As IRibbonControl)
    On Error GoTo Failed
    ThisWorkbook.Worksheets(DsoSheetName()).Activate
    Application.Goto ThisWorkbook.Worksheets(DsoSheetName()).Cells(2, 1), True
    Exit Sub
Failed:
    ShowOperatorError "operator.error.dso_open", Err.Description
End Sub

Public Sub OnOperatorDsoImportWordClick(control As IRibbonControl)
    On Error GoTo Failed
    RunWordRaportImport control
    Exit Sub
Failed:
    ShowOperatorError "operator.error.dso_import", Err.Description
End Sub

Public Sub OnOperatorDsoCheckClick(control As IRibbonControl)
    On Error GoTo Failed
    mdlDataValidation.ValidateMainSheetData False
    Exit Sub
Failed:
    ShowOperatorError "operator.error.dso_check", Err.Description
End Sub

Public Sub OnDsoDocumentPackageClick(control As IRibbonControl)
    On Error GoTo Failed
    frmDsoDocumentPackage.Show
    Exit Sub
Failed:
    ShowOperatorError "operator.error.package_open", Err.Description
End Sub

Public Sub OnOperatorOpenOutputFolderClick(control As IRibbonControl)
    On Error GoTo Failed
    OpenLastPackageFolder
    Exit Sub
Failed:
    ShowOperatorError "operator.error.open_folder", Err.Description
End Sub

Public Function JournalSheetName() As String
    JournalSheetName = mdlHelper.Ru(1046, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103)
End Function

Public Function DsoSheetName() As String
    DsoSheetName = mdlHelper.Ru(1044, 1057, 1054)
End Function

Public Sub HideTechnicalJournalPreview()
    On Error Resume Next
    ThisWorkbook.Worksheets(JournalSheetName()).Rows("305:805").Hidden = True
    On Error GoTo 0
End Sub

Public Sub ShowTechnicalJournalPreview()
    On Error Resume Next
    ThisWorkbook.Worksheets(JournalSheetName()).Rows("305:805").Hidden = False
    On Error GoTo 0
End Sub

Private Sub ShowOperatorError(ByVal key As String, ByVal details As String)
    MsgBox tf(key, "Operation failed: {error}", "{error}", details), vbCritical, t("common.error", "Error")
End Sub

Public Function IsPackageMode() As Boolean
    IsPackageMode = mPackageMode
End Function

Public Function ResolveOutputFolder() As String
    If mPackageMode And Len(Trim$(mPackageOutputFolder)) > 0 Then
        ResolveOutputFolder = mPackageOutputFolder
    Else
        ResolveOutputFolder = ThisWorkbook.Path
    End If
End Function

Public Function BuildDefaultOutputFolder() As String
    BuildDefaultOutputFolder = ThisWorkbook.Path & "\" & _
        mdlHelper.Ru(1044, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099) & "\" & _
        mdlHelper.Ru(1044, 1057, 1054) & "\" & Format$(Date, "yyyy") & "\" & Format$(Date, "mm")
End Function

Public Function GetLastPackageOutputFolder() As String
    GetLastPackageOutputFolder = mLastPackageOutputFolder
End Function

Public Sub OpenLastPackageFolder()
    Dim folderPath As String
    Dim fso As Object

    On Error GoTo Failed
    folderPath = Trim$(mLastPackageOutputFolder)
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Len(folderPath) = 0 Then
        folderPath = BuildDefaultOutputFolder()
        If Not fso.FolderExists(folderPath) Then
            MsgBox tf("operator.package.no_last_folder", "No successful package folder is available yet. Default: {folder}", "{folder}", folderPath), vbInformation, t("common.done", "Done")
            Exit Sub
        End If
    End If
    If Not fso.FolderExists(folderPath) Then Err.Raise 2111, , "The last successful output folder is no longer available."
    Shell "explorer.exe " & Chr$(34) & folderPath & Chr$(34), vbNormalFocus
    Exit Sub
Failed:
    ShowOperatorError "operator.error.open_folder", Err.Description
End Sub

Public Sub RequestPackageStop()
    mPackageStopRequested = True
End Sub

Public Function IsPackageStopRequested() As Boolean
    IsPackageStopRequested = mPackageStopRequested
End Function

Public Function IsPackageRunning() As Boolean
    IsPackageRunning = mPackageRunning
End Function

Public Function GetLastPackageReport() As String
    GetLastPackageReport = mLastPackageReport
End Function

Public Function GetLastFailedRoutes() As String
    GetLastFailedRoutes = mLastFailedRoutes
End Function

Public Sub UpdatePackageProgress(ByVal progressText As String)
    Dim formItem As Object

    On Error Resume Next
    If mPackageRunning Then Application.StatusBar = progressText
    For Each formItem In VBA.UserForms
        If TypeName(formItem) = "frmDsoDocumentPackage" Then
            formItem.SetProgressText progressText
            Exit For
        End If
    Next formItem
    On Error GoTo 0
End Sub

Public Function BuildDsoScopeSummary() As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim peopleCount As Long

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(DsoSheetName())
    lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    For rowNumber = 2 To lastRow
        If Len(Trim$(CStr(ws.Cells(rowNumber, 3).Value2))) > 0 Then peopleCount = peopleCount + 1
    Next rowNumber
    BuildDsoScopeSummary = t("operator.package.scope", "Source: DSO sheet | eligible rows: ") & CStr(peopleCount)
    Exit Function
Failed:
    BuildDsoScopeSummary = t("operator.package.scope_error", "Source: DSO sheet is not available.")
End Function

Public Function RunDsoDocumentPackage(ByVal routeCsv As String, ByVal outputFolder As String, ByVal useWordMonthDates As Boolean) As String
    Dim routes As Variant
    Dim routeIndex As Long
    Dim routeKey As String
    Dim reportLines As Collection
    Dim failedRoutes As Collection
    Dim beforeSnapshot As Object
    Dim resultLine As String
    Dim routeCreated As Long
    Dim totalCreated As Long
    Dim startedAt As Date
    Dim previousStatus As Variant

    If mPackageRunning Then
        RunDsoDocumentPackage = "FAIL|PACKAGE_ALREADY_RUNNING"
        Exit Function
    End If
    If Len(Trim$(routeCsv)) = 0 Then
        RunDsoDocumentPackage = "INVALID|NO_ROUTES"
        Exit Function
    End If

    On Error GoTo Failed
    If Len(Trim$(outputFolder)) = 0 Then outputFolder = ThisWorkbook.Path
    If Not EnsureOutputFolder(outputFolder) Then Err.Raise 2110, , "Output folder is not available."

    Set reportLines = New Collection
    Set failedRoutes = New Collection
    routes = Split(routeCsv, ",")
    mPackageMode = True
    mPackageRunning = True
    mPackageStopRequested = False
    mPackageOutputFolder = outputFolder
    mLastPackageReport = vbNullString
    mLastFailedRoutes = vbNullString
    previousStatus = Application.StatusBar
    startedAt = Now

    For routeIndex = LBound(routes) To UBound(routes)
        routeKey = UCase$(Trim$(CStr(routes(routeIndex))))
        If Len(routeKey) = 0 Then GoTo ContinueRoute
        If mPackageStopRequested Then
            failedRoutes.Add routeKey
            reportLines.Add tf("operator.package.stopped_line", "STOPPED | {route}", "{route}", RouteDisplayName(routeKey))
            GoTo ContinueRoute
        End If

        Application.StatusBar = tf("operator.package.running", "Creating {route}...", "{route}", RouteDisplayName(routeKey))
        UpdatePackageProgress tf("operator.package.running", "Creating {route}...", "{route}", RouteDisplayName(routeKey))
        Set beforeSnapshot = SnapshotDocxFiles(outputFolder)
        routeCreated = 0
        resultLine = vbNullString
        RunPackageRoute routeKey, useWordMonthDates, outputFolder, beforeSnapshot, startedAt, routeCreated, resultLine
        totalCreated = totalCreated + routeCreated
        reportLines.Add resultLine
        If Left$(resultLine, 5) <> "PASS|" Then failedRoutes.Add routeKey
        UpdatePackageProgress RouteDisplayName(routeKey) & ": " & resultLine
        DoEvents
ContinueRoute:
    Next routeIndex

    mLastFailedRoutes = CollectionToCsv(failedRoutes)
    mLastPackageReport = CollectionToText(reportLines)
    If failedRoutes.Count = 0 And Not mPackageStopRequested Then
        RunDsoDocumentPackage = "OK|created=" & CStr(totalCreated) & "|failed=0|cancelled=0"
    ElseIf mPackageStopRequested Then
        RunDsoDocumentPackage = "CANCEL|created=" & CStr(totalCreated) & "|failed=" & CStr(failedRoutes.Count) & "|cancelled=1"
    Else
        RunDsoDocumentPackage = "PARTIAL|created=" & CStr(totalCreated) & "|failed=" & CStr(failedRoutes.Count) & "|cancelled=0"
    End If
    Application.StatusBar = previousStatus
    mPackageMode = False
    mPackageRunning = False
    mPackageStopRequested = False
    mPackageOutputFolder = vbNullString
    Exit Function
Failed:
    mLastPackageReport = tf("operator.package.failed", "Package failed: {error}", "{error}", Err.Description)
    mLastFailedRoutes = routeCsv
    On Error Resume Next
    Application.StatusBar = previousStatus
    mPackageMode = False
    mPackageRunning = False
    mPackageStopRequested = False
    mPackageOutputFolder = vbNullString
    On Error GoTo 0
    RunDsoDocumentPackage = "FAIL|" & Err.Description
End Function

Private Function EnsureOutputFolder(ByVal folderPath As String) As Boolean
    Dim fso As Object
    Dim parentPath As String

    On Error GoTo Failed
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(folderPath) Then
        EnsureOutputFolder = True
        Exit Function
    End If
    parentPath = fso.GetParentFolderName(folderPath)
    If Len(parentPath) = 0 Or StrComp(parentPath, folderPath, vbTextCompare) = 0 Then Exit Function
    If Not EnsureOutputFolder(parentPath) Then Exit Function
    fso.CreateFolder folderPath
    EnsureOutputFolder = fso.FolderExists(folderPath)
    Exit Function
Failed:
    EnsureOutputFolder = False
End Function

Private Sub RunPackageRoute(ByVal routeKey As String, ByVal useWordMonthDates As Boolean, ByVal outputFolder As String, ByVal beforeSnapshot As Object, ByVal startedAt As Date, ByRef createdCount As Long, ByRef resultLine As String)
    Dim legacyResult As String
    Dim paths As String

    On Error GoTo Failed
    Select Case routeKey
        Case "MAIN": mdlMainExport.ExportToWordFromStaffByLichniyNomer IIf(useWordMonthDates, 1, 2)
        Case "RISK": mdlRiskExport.ExportRiskAllowanceOrder
        Case "DSO_REPORTS": mdlRaportExport.ExportToWordRaportFromTemplateByLichniyNomer "DSO"
        Case "RISK_REPORTS": mdlRaportExport.ExportToWordRaportFromTemplateByLichniyNomer "Risk"
        Case "CERTIFICATE": mdlSpravkaExport.ExportToWordSpravkaFromTemplate
        Case "ATTRACTION_LIST": legacyResult = mdlAttractionPeriodsWordExport.ExportAttractionListFromTableToFolder(outputFolder)
        Case Else
            resultLine = "FAIL|" & routeKey & "|" & t("operator.package.unknown_route", "Unknown route")
            Exit Sub
    End Select

    createdCount = CountChangedDocxFiles(outputFolder, beforeSnapshot, startedAt, paths)
    If Left$(legacyResult, 8) = "INVALID|" Or Left$(legacyResult, 5) = "FAIL|" Then
        resultLine = "FAIL|" & routeKey & "|" & legacyResult
    ElseIf mPackageStopRequested And createdCount < 1 Then
        resultLine = "STOPPED |" & routeKey & "|files=0|"
    ElseIf createdCount < 1 Then
        resultLine = "FAIL|" & routeKey & "|" & t("operator.package.no_file", "No expected DOCX was found after the route.")
    ElseIf Not HasExpectedRouteFile(routeKey, paths) Then
        resultLine = "FAIL|" & routeKey & "|" & t("operator.package.wrong_file", "The route created a DOCX with an unexpected name or type.")
    Else
        resultLine = "PASS|" & routeKey & "|files=" & CStr(createdCount) & "|" & paths
        mLastPackageOutputFolder = outputFolder
    End If
    If mPackageStopRequested And Left$(resultLine, 5) = "PASS|" Then
        resultLine = "STOPPED |" & routeKey & "|files=" & CStr(createdCount) & "|" & paths
    End If
    Exit Sub
Failed:
    resultLine = "FAIL|" & routeKey & "|" & Err.Description
End Sub

Private Function HasExpectedRouteFile(ByVal routeKey As String, ByVal paths As String) As Boolean
    Dim expectedPrefix As String
    Dim filePath As Variant
    Dim fileName As String
    Dim fso As Object

    Select Case routeKey
        Case "MAIN": expectedPrefix = mdlHelper.Ru(1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079)
        Case "RISK": expectedPrefix = mdlHelper.Ru(1055, 1088, 1080, 1082, 1072, 1079, 1047, 1072, 1056, 1080, 1089, 1082, 95)
        Case "DSO_REPORTS": expectedPrefix = mdlHelper.Ru(1056, 1072, 1087, 1086, 1088, 1090, 95, 1054, 1090, 1075, 1091, 1083, 1099, 95)
        Case "RISK_REPORTS": expectedPrefix = mdlHelper.Ru(1056, 1072, 1087, 1086, 1088, 1090, 95, 1056, 1080, 1089, 1082, 95)
        Case "CERTIFICATE": expectedPrefix = mdlHelper.Ru(1057, 1087, 1088, 1072, 1074, 1082, 1072, 1044, 1057, 1054, 95)
        Case "ATTRACTION_LIST": expectedPrefix = "AttractionList_"
        Case Else: Exit Function
    End Select

    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each filePath In Split(paths, ";")
        If Len(Trim$(CStr(filePath))) > 0 Then
            fileName = fso.GetFileName(Trim$(CStr(filePath)))
            If routeKey = "MAIN" Then
                If StrComp(fileName, expectedPrefix & ".docx", vbTextCompare) = 0 Then HasExpectedRouteFile = True: Exit Function
            ElseIf InStr(1, fileName, expectedPrefix, vbTextCompare) = 1 And LCase$(fso.GetExtensionName(fileName)) = "docx" Then
                HasExpectedRouteFile = True
                Exit Function
            End If
        End If
    Next filePath
End Function

Private Function SnapshotDocxFiles(ByVal folderPath As String) As Object
    Dim result As Object
    Dim fso As Object
    Dim fileItem As Object

    Set result = CreateObject("Scripting.Dictionary")
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        Set SnapshotDocxFiles = result
        Exit Function
    End If
    For Each fileItem In fso.GetFolder(folderPath).Files
        If LCase$(fso.GetExtensionName(fileItem.Name)) = "docx" And Left$(fileItem.Name, 2) <> "~$" Then result(fileItem.Path) = CDbl(fileItem.DateLastModified)
    Next fileItem
    Set SnapshotDocxFiles = result
End Function

Private Function CountChangedDocxFiles(ByVal folderPath As String, ByVal beforeSnapshot As Object, ByVal startedAt As Date, ByRef paths As String) As Long
    Dim fso As Object
    Dim fileItem As Object
    Dim currentValue As Double
    Dim beforeValue As Double

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then Exit Function
    For Each fileItem In fso.GetFolder(folderPath).Files
        If LCase$(fso.GetExtensionName(fileItem.Name)) = "docx" And Left$(fileItem.Name, 2) <> "~$" Then
            currentValue = CDbl(fileItem.DateLastModified)
            beforeValue = 0
            If beforeSnapshot.exists(fileItem.Path) Then beforeValue = CDbl(beforeSnapshot(fileItem.Path))
            If (Not beforeSnapshot.exists(fileItem.Path)) Or currentValue > beforeValue Then
                CountChangedDocxFiles = CountChangedDocxFiles + 1
                If Len(paths) > 0 Then paths = paths & "; "
                paths = paths & fileItem.Path
            End If
        End If
    Next fileItem
End Function

Private Function RouteDisplayName(ByVal routeKey As String) As String
    Select Case routeKey
        Case "MAIN": RouteDisplayName = t("operator.package.main", "Main DSO order")
        Case "RISK": RouteDisplayName = t("operator.package.risk", "Risk order")
        Case "DSO_REPORTS": RouteDisplayName = t("operator.package.dso_reports", "DSO reports")
        Case "RISK_REPORTS": RouteDisplayName = t("operator.package.risk_reports", "Risk reports")
        Case "CERTIFICATE": RouteDisplayName = t("operator.package.certificate", "DSO certificates")
        Case "ATTRACTION_LIST": RouteDisplayName = t("operator.package.attraction_list", "Attraction list")
        Case Else: RouteDisplayName = routeKey
    End Select
End Function

Private Function CollectionToText(ByVal values As Collection) As String
    Dim item As Variant
    For Each item In values
        If Len(CollectionToText) > 0 Then CollectionToText = CollectionToText & vbCrLf
        CollectionToText = CollectionToText & CStr(item)
    Next item
End Function

Private Function CollectionToCsv(ByVal values As Collection) As String
    Dim item As Variant
    For Each item In values
        If Len(CollectionToCsv) > 0 Then CollectionToCsv = CollectionToCsv & ","
        CollectionToCsv = CollectionToCsv & CStr(item)
    Next item
End Function

