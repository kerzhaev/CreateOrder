VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmEnrollmentWizard
   Caption         =   "UserForm1"
   ClientHeight    =   8925.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15240
   OleObjectBlob   =   "frmEnrollmentWizard.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmEnrollmentWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMonitorCenteredOnActivate As Boolean

Private Const RESULT_COL_PERSONAL_NUMBER As Long = 0
Private Const RESULT_COL_FIO As Long = 1
Private Const RESULT_COL_RANK As Long = 2
Private Const RESULT_COL_POSITION As Long = 3
Private Const RESULT_COL_SECTION As Long = 4

' ----- Layout constants for the monthly payments page (CreateMonthlyPage) -----
' Geometry is collected here so the layout can be tuned without reading the body of CreateMonthlyPage.
Private Const FRA727_LEFT As Single = 12
Private Const FRA727_TOP As Single = 52
Private Const FRA727_WIDTH As Single = 744
Private Const FRA727_HEIGHT As Single = 168

Private Const FRA430_LEFT As Single = 12
Private Const FRA430_TOP As Single = 232
Private Const FRA430_WIDTH As Single = 744
Private Const FRA430_HEIGHT As Single = 174

' Standard control sizes used across the monthly page.
Private Const CTRL_PERCENT_WIDTH As Single = 28
Private Const CTRL_PARAM_WIDTH As Single = 96
Private Const CTRL_PARAM_ACHIEVEMENT_WIDTH As Single = 120
Private Const CTRL_DATE_WIDTH As Single = 92
Private Const CTRL_DOC_WIDTH As Single = 160
Private Const CTRL_PREMIUM_WIDTH As Single = 82
Private Const CTRL_PREMIUM_START_WIDTH As Single = 82
Private Const CTRL_PREMIUM_END_WIDTH As Single = 82
Private Const CTRL_HEIGHT_DEFAULT As Single = 18
Private Const CTRL_LBL_TARIFF_WIDTH As Single = 246

' Row baselines inside fraOrder727.
' Each row carries a checkbox (top1) and adjacent percent textbox (top2). The
' textbox is placed 4 points above the checkbox so their visible centres align.
Private Const FRA727_ROW1_CHK_TOP As Single = 18       ' std_duty / std_special checkboxes
Private Const FRA727_ROW1_TXT_TOP As Single = 14       ' std_duty% / std_special% textboxes
Private Const FRA727_ROW2_CHK_TOP As Single = 80       ' secrecy / class checkboxes ("Вкл")
Private Const FRA727_ROW2_TXT_TOP As Single = 62       ' secrecy/class param combo and % textbox
Private Const FRA727_ROW3_CHK_TOP As Single = 126      ' premium checkbox (rendered slightly lower than textboxes)
Private Const FRA727_ROW3_TXT_TOP As Single = 110      ' premium% / premium dates
Private Const FRA727_COL_LEFT As Single = 18
Private Const FRA727_COL_LEFT_PERCENT As Single = 178
Private Const FRA727_COL_RIGHT As Single = 386
Private Const FRA727_COL_RIGHT_PERCENT As Single = 514
Private Const FRA727_COL_RIGHT_CHK As Single = 530
Private Const FRA727_COL_RIGHT_CLASS_PERCENT As Single = 578

' Row baselines inside fraOrder430.
Private Const FRA430_ROW1_CHK_TOP As Single = 18       ' contract430 checkbox / contract430% textbox
Private Const FRA430_ROW1_TXT_TOP As Single = 14       ' contract430% textbox (rendered above the checkbox)
Private Const FRA430_ROW2_LBL_TOP As Single = 54       ' 1-4 tariff label / tariff% textbox
Private Const FRA430_ROW2_TXT_TOP As Single = 50       ' tariff% textbox
Private Const FRA430_ROW3_CHK_TOP As Single = 102      ' fizo / achievement checkboxes ("Вкл")
Private Const FRA430_ROW3_TXT_TOP As Single = 84       ' fizo/achievement param combo and % textbox
Private Const FRA430_ROW4_TOP As Single = 126          ' medal award date / order row
Private Const FRA430_COL_LEFT As Single = 18
Private Const FRA430_COL_LEFT_PERCENT As Single = 168
Private Const FRA430_COL_LEFT_TARIFF_PERCENT As Single = 274
Private Const FRA430_COL_LEFT_FIZO_PERCENT As Single = 210
Private Const FRA430_COL_RIGHT As Single = 386
Private Const FRA430_COL_RIGHT_CHK As Single = 568
Private Const FRA430_COL_RIGHT_AMOUNT As Single = 616
Private Const FRA430_COL_RIGHT_AMOUNT_WIDTH As Single = 36
Private Const FRA430_COL_DATE As Single = 386
Private Const FRA430_COL_DOC As Single = 494

Private mpWizard As Object
Private pgEmployee As Object
Private pgDocs As Object
Private pgMonthly As Object
Private pgOneTime As Object
Private pgAdvanced As Object
Private pgExtras As Object
Private pgPreview As Object
Private fraOrder727 As Object
Private fraOrder430 As Object

Private txtEmployeeFIO As Object
Private txtEmployeeNumber As Object
Private txtEmployeeTableNumber As Object
Private txtEmployeeRank As Object
Private txtEmployeeServiceCategory As Object
Private txtEmployeeContractBasis As Object
Private txtEmployeeVus As Object
Private txtEmployeePosition As Object
Private txtEmployeeSection As Object
Private txtEmployeeTariff As Object
Private txtEmployeePositionSalary As Object
Private txtEmployeeRankSalary As Object
Private lblReferenceAmountHint As Object

Private txtOrderDate As Object
Private txtOrderDraftId As Object
Private txtOrderNumber As Object
Private txtOrderIssuer As Object
Private chkArrivalDetails As Object
Private chkReportDetails As Object
Private txtArrivalSource As Object
Private txtPrescriptionNumber As Object
Private txtPrescriptionDate As Object
Private txtReportNumber As Object
Private txtReportDate As Object
Private txtReportInfo As Object
Private txtAssignmentInfo As Object
Private txtAcceptDate As Object
Private txtEnrollDate As Object
Private txtDutyStartDate As Object
Private txtManualStart As Object
Private txtStandardStart As Object
Private txtPreferentialStart As Object
Private txtBasisSection1 As Object
Private txtBasisSection2 As Object

Private chkStdDuty As Object
Private txtStdDutyPercent As Object
Private chkStdSpecial As Object
Private txtStdSpecialPercent As Object
Private chkStdTariff As Object
Private txtStdTariffPercent As Object
Private chkStdContract430 As Object
Private txtStdContract430Percent As Object
Private chkPremium As Object
Private txtPremiumPercent As Object
Private txtPremiumStart As Object
Private txtPremiumEnd As Object
Private txtClassParam As Object
Private chkClass As Object
Private txtClassPercent As Object
Private txtFizoParam As Object
Private chkFizo As Object
Private txtFizoPercent As Object
Private txtSecrecyParam As Object
Private chkSecrecy As Object
Private txtSecrecyPercent As Object
Private txtAchievementParam As Object
Private chkAchievement As Object
Private txtAchievementAmount As Object
Private txtAchievementAwardDate As Object
Private txtAchievementDocumentReference As Object
Private chkPreferential As Object
Private txtPreferentialCoeff As Object

Private chkLift As Object
Private txtLiftAmount As Object
Private txtLiftDate As Object
Private chkPerDiem As Object
Private txtPerDiemDays As Object
Private txtPerDiemAmount As Object
Private txtPerDiemDate As Object
Private chkEdv As Object
Private txtEdvAmount As Object
Private txtEdvDate As Object
Private chkPersonalDetails As Object
Private chkBankDetails As Object
Private txtBirthDate As Object
Private txtBirthPlace As Object
Private txtCitizenship As Object
Private txtInn As Object
Private txtSnils As Object
Private txtPassportSeries As Object
Private txtPassportNumber As Object
Private txtPassportIssuer As Object
Private txtPassportIssueDate As Object
Private txtPassportCode As Object
Private txtBankAccount As Object
Private txtBankName As Object
Private txtBankBik As Object
Private txtRequisitesNote As Object

Private txtPremiumBasis As Object
Private txtLiftBasis As Object
Private txtPerDiemBasis As Object
Private txtEdvBasis As Object
Private txtClassBasis As Object
Private txtFizoBasis As Object
Private txtSecrecyBasis As Object
Private txtAchievementBasis As Object
Private txtStdContract430Basis As Object
Private lblTariffAllowanceState As Object

Private txtExtraMonthlyName(1 To 4) As Object
Private txtExtraMonthlyParam(1 To 4) As Object
Private txtExtraMonthlyAmount(1 To 4) As Object
Private txtExtraMonthlyStart(1 To 4) As Object
Private txtExtraMonthlyBasis(1 To 4) As Object
Private chkExtraMonthly(1 To 4) As Object

Private txtExtraOneTimeName(1 To 3) As Object
Private txtExtraOneTimeAmount(1 To 3) As Object
Private txtExtraOneTimeDate(1 To 3) As Object
Private txtExtraOneTimeBasis(1 To 3) As Object
Private chkExtraOneTime(1 To 3) As Object

Private txtPreviewStatus As Object
Private txtPreviewReady As Object
Private txtPreviewIssues As Object
Private txtPreviewStandard As Object
Private txtPreviewPersonal As Object
Private txtPreviewSection1 As Object
Private txtPreviewSection2 As Object
Private txtPreviewOutputPath As Object

Private WithEvents btnSaveGenerateDynamic As MSForms.CommandButton
Private WithEvents btnSaveContinueDynamic As MSForms.CommandButton
Private WithEvents btnLoadFromInlineSearchDynamic As MSForms.CommandButton
Private WithEvents btnCheckDynamic As MSForms.CommandButton
Private WithEvents btnSaveCardDynamic As MSForms.CommandButton
Private WithEvents btnExportPackageDynamic As MSForms.CommandButton
Private WithEvents cboEmployeeRankDynamic As MSForms.ComboBox
Private WithEvents cboEmployeeTariffDynamic As MSForms.ComboBox
Private WithEvents cboClassDynamic As MSForms.ComboBox
Private WithEvents cboSecrecyDynamic As MSForms.ComboBox
Private WithEvents cboFizoDynamic As MSForms.ComboBox
Private WithEvents cboAchievementDynamic As MSForms.ComboBox
Private WithEvents cboBankDynamic As MSForms.ComboBox

Private currentSourceMode As String
Private Const PREVIEW_PAGE_INDEX As Long = 6

Private Sub UserForm_Initialize()
    On Error GoTo ErrorHandler

    ' Infrastructure is prepared by the public workflow command before Show.
    ' Do not repeat template initialization during UserForm_Initialize.
    mdlHelper.EnsureStaffColumnsInitialized

    HideLegacyControls
    ConfigureSearchArea
    EnsureDynamicActionButtons
    ConfigureWindow
    ConfigureButtons
    CreateWizardUi
    PopulateOperatorReferenceLists
    currentSourceMode = "manual"
    ReloadFromBackend
    lblStatus.Caption = t("enrollment.form.status.ready_to_pick", "Выберите сотрудника из листа 'Штат' или заполните карточку вручную. После выбора проверьте страницы мастера.")
    mdlHelper.CenterUserFormOnMonitor Me
    Exit Sub

ErrorHandler:
    Err.Raise Err.Number, "frmEnrollmentWizard.UserForm_Initialize", Err.Description
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

Private Sub txtSearch_Change()
    RefreshInlineSearchResults
End Sub

Private Sub RefreshInlineSearchResults()
    On Error GoTo ErrorHandler

    Dim wsStaff As Worksheet
    Dim lastRow As Long
    Dim rowNum As Long
    Dim foundCount As Long
    Dim query As String
    Dim colTableNumber As Long
    Dim fioValue As String
    Dim lnValue As String
    Dim tableValue As String

    Set wsStaff = mdlHelper.GetStaffWorksheet()
    If wsStaff Is Nothing Then Exit Sub

    query = LCase$(Trim$(txtSearch.Text))
    lstResults.Clear

    If Len(query) < 2 Then
        lblStatus.Caption = t("common.status_enter_min_chars", "Введите не менее 2 символов.")
        If Not btnLoadFromInlineSearchDynamic Is Nothing Then btnLoadFromInlineSearchDynamic.Enabled = False
        Exit Sub
    End If

    lastRow = wsStaff.Cells(wsStaff.Rows.Count, mdlHelper.colFIO_Global).End(xlUp).Row
    colTableNumber = mdlHelper.FindTableNumberColumn(wsStaff)

    For rowNum = 2 To lastRow
        fioValue = LCase$(Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colFIO_Global).Value)))
        lnValue = LCase$(Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colLichniyNomer_Global).Value)))
        tableValue = ""
        If colTableNumber > 0 Then tableValue = LCase$(Trim$(CStr(wsStaff.Cells(rowNum, colTableNumber).Value)))

        If InStr(1, fioValue, query, vbTextCompare) > 0 _
            Or InStr(1, lnValue, query, vbTextCompare) > 0 _
            Or (tableValue <> "" And InStr(1, tableValue, query, vbTextCompare) > 0) Then
            AddSearchResult wsStaff, rowNum, foundCount
            foundCount = foundCount + 1
        End If
    Next rowNum

    If foundCount = 0 Then
        lblStatus.Caption = t("common.status_none", "Совпадения не найдены.")
        If Not btnLoadFromInlineSearchDynamic Is Nothing Then btnLoadFromInlineSearchDynamic.Enabled = False
    Else
        lblStatus.Caption = tf("common.status_found", "Найдено: {count}", "{count}", foundCount)
        If foundCount = 1 Then lstResults.ListIndex = 0
        If Not btnLoadFromInlineSearchDynamic Is Nothing Then btnLoadFromInlineSearchDynamic.Enabled = True
    End If
    Exit Sub

ErrorHandler:
    lblStatus.Caption = tf("enrollment.form.error.search", "Ошибка поиска сотрудника: {error}", "{error}", Err.Description)
End Sub

Private Sub txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDown Then
        If lstResults.ListCount > 0 Then
            lstResults.SetFocus
            If lstResults.ListIndex < 0 Then lstResults.ListIndex = 0
        End If
        KeyCode = 0
    ElseIf KeyCode = vbKeyReturn Then
        If lstResults.ListCount = 1 Then
            lstResults.ListIndex = 0
            btnSelect_Click
        End If
        KeyCode = 0
    End If
End Sub

Private Sub lstResults_Click()
    If lstResults.ListCount = 0 Or lstResults.ListIndex < 0 Then Exit Sub
    lblStatus.Caption = tf("enrollment.form.status.preview_found", "Найден сотрудник: {fio}", "{fio}", CStr(lstResults.List(lstResults.ListIndex, RESULT_COL_FIO)))
End Sub

Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    btnSelect_Click
End Sub

Private Sub lstResults_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        btnSelect_Click
        KeyCode = 0
    End If
End Sub

Private Sub btnSelect_Click()
    On Error GoTo ErrorHandler

    Dim selectedNumber As String

    selectedNumber = PickEmployeeFromStaff()
    If selectedNumber = "" Then Exit Sub

    LoadEmployeeFromStaffNumber selectedNumber
    mpWizard.Value = 0
    Exit Sub

ErrorHandler:
    MsgBox tf("enrollment.form.error.load_employee", "Ошибка загрузки сотрудника: {error}", "{error}", Err.Description), vbCritical, t("common.error", "Ошибка")
End Sub

Public Sub LoadEmployeeFromStaffNumber(ByVal employeeNumber As String)
    Dim wsStaff As Worksheet
    Dim staffRow As Long
    Dim tableColumn As Long
    Dim staffData As Object

    mdlHelper.EnsureStaffColumnsInitialized
    Set wsStaff = mdlHelper.GetStaffWorksheet()
    If wsStaff Is Nothing Then
        Err.Raise vbObjectError + 1810, "frmEnrollmentWizard.LoadEmployeeFromStaffNumber", t("form.select_employee.message.staff_columns_error", "Не удалось определить обязательные столбцы листа 'Штат'.")
    End If

    staffRow = ResolveStaffRowByAnyNumber(wsStaff, employeeNumber)
    If staffRow < 2 Then
        Err.Raise vbObjectError + 1811, "frmEnrollmentWizard.LoadEmployeeFromStaffNumber", tf("enrollment.form.error.employee_not_found", "Сотрудник с номером {number} не найден на листе 'Штат'.", "{number}", employeeNumber)
    End If

    tableColumn = mdlHelper.FindTableNumberColumn(wsStaff)
    Set staffData = mdlHelper.GetStaffData(employeeNumber, True)
    currentSourceMode = "staff"
    txtEmployeeNumber.Value = Trim$(CStr(wsStaff.Cells(staffRow, mdlHelper.colLichniyNomer_Global).Value))
    If tableColumn > 0 Then
        txtEmployeeTableNumber.Value = Trim$(CStr(wsStaff.Cells(staffRow, tableColumn).Value))
    Else
        txtEmployeeTableNumber.Value = ""
    End If
    txtEmployeeFIO.Value = Trim$(CStr(wsStaff.Cells(staffRow, mdlHelper.colFIO_Global).Value))
    txtEmployeeRank.Value = mdlEnrollmentWorkflow.GetEnrollmentReferenceDisplayNameOrCode("RANK", Trim$(CStr(wsStaff.Cells(staffRow, mdlHelper.colZvanie_Global).Value)))
    txtEmployeePosition.Value = Trim$(CStr(wsStaff.Cells(staffRow, mdlHelper.colDolzhnost_Global).Value))
    txtEmployeeSection.Value = Trim$(CStr(wsStaff.Cells(staffRow, mdlHelper.colVoinskayaChast_Global).Value))
    txtEmployeeServiceCategory.Value = StaffDictValue(staffData, mdlHelper.Ru(1043, 1088, 1091, 1087, 1087, 1072, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074))
    txtEmployeeVus.Value = StaffDictValue(staffData, mdlHelper.Ru(1042, 1059, 1057))
    txtEmployeeTariff.Value = StaffDictValue(staffData, mdlHelper.Ru(1058, 1072, 1088, 1080, 1092, 1085, 1099, 1081, 32, 1088, 1072, 1079, 1088, 1103, 1076))
    txtBirthDate.Value = StaffDictDateValue(staffData, mdlHelper.Ru(1044, 1072, 1090, 1072, 32, 1088, 1086, 1078, 1076, 1077, 1085, 1080, 1103))
    txtCitizenship.Value = StaffDictValue(staffData, mdlHelper.Ru(1043, 1088, 1072, 1078, 1076, 1072, 1085, 1089, 1090, 1074, 1086))
    txtBankAccount.Value = StaffDictValue(staffData, mdlHelper.Ru(1053, 1086, 1084, 1077, 1088, 32, 1089, 1095, 1077, 1090, 1072, 32, 1074, 32, 1073, 1072, 1085, 1082, 1077))

    PushFormToBackend
    mdlEnrollmentWorkflow.RefreshEnrollmentForm
    ReloadFromBackend

    lblStatus.Caption = tf("enrollment.form.status.employee_loaded", "Данные из листа 'Штат' загружены. Сотрудник: {fio}", "{fio}", txtEmployeeFIO.Value)
End Sub

Private Function StaffDictValue(ByVal staffData As Object, ByVal key As String) As String
    If staffData Is Nothing Then Exit Function
    If Not staffData.Exists(key) Then Exit Function

    StaffDictValue = Trim$(CStr(staffData(key)))
End Function

Private Function StaffDictDateValue(ByVal staffData As Object, ByVal key As String) As String
    Dim rawValue As Variant

    If staffData Is Nothing Then Exit Function
    If Not staffData.Exists(key) Then Exit Function

    rawValue = staffData(key)
    If IsDate(rawValue) Then
        StaffDictDateValue = Format$(CDate(rawValue), "dd.mm.yyyy")
    Else
        StaffDictDateValue = Trim$(CStr(rawValue))
    End If
End Function

Public Function GetEmployeeSnapshot() As String
    GetEmployeeSnapshot = currentSourceMode & "|" & _
        Trim$(CStr(txtEmployeeFIO.Value)) & "|" & _
        Trim$(CStr(txtEmployeeNumber.Value)) & "|" & _
        Trim$(CStr(txtEmployeePosition.Value)) & "|" & _
        Trim$(CStr(txtEmployeeSection.Value)) & "|" & _
        Trim$(CStr(txtEmployeeTableNumber.Value)) & "|" & _
        Trim$(CStr(txtEmployeeServiceCategory.Value)) & "|" & _
        Trim$(CStr(txtEmployeeVus.Value)) & "|" & _
        Trim$(CStr(txtEmployeeTariff.Value)) & "|" & _
        Trim$(CStr(txtBirthDate.Value)) & "|" & _
        Trim$(CStr(txtCitizenship.Value)) & "|" & _
        Trim$(CStr(txtBankAccount.Value))
End Function

Public Function ProbeInlineSearch(ByVal queryText As String) As String
    txtSearch.Text = queryText
    RefreshInlineSearchResults

    ProbeInlineSearch = CStr(lstResults.ListCount)
    If lstResults.ListCount > 0 Then
        ProbeInlineSearch = ProbeInlineSearch & "|" & CStr(lstResults.List(0, RESULT_COL_FIO)) & "|" & CStr(lstResults.List(0, RESULT_COL_PERSONAL_NUMBER))
    End If
End Function

Private Function PickEmployeeFromStaff() As String
    frmSelectEmployee.selectedLichniyNomer = ""
    frmSelectEmployee.selectedFIO = ""
    frmSelectEmployee.isCancelled = True
    frmSelectEmployee.Show

    If frmSelectEmployee.isCancelled Then Exit Function
    PickEmployeeFromStaff = Trim$(frmSelectEmployee.selectedLichniyNomer)
End Function

Private Function ResolveStaffRowByAnyNumber(ByVal wsStaff As Worksheet, ByVal employeeNumber As String) As Long
    Dim tableColumn As Long

    ResolveStaffRowByAnyNumber = mdlHelper.FindStaffRow(wsStaff, Trim$(employeeNumber), mdlHelper.colLichniyNomer_Global)
    If ResolveStaffRowByAnyNumber >= 2 Then Exit Function

    tableColumn = mdlHelper.FindTableNumberColumn(wsStaff)
    If tableColumn > 0 Then
        ResolveStaffRowByAnyNumber = mdlHelper.FindStaffRow(wsStaff, Trim$(employeeNumber), tableColumn)
    End If
End Function

Private Sub btnLoadFromInlineSearchDynamic_Click()
    If lstResults.ListCount = 0 Or lstResults.ListIndex < 0 Then
        MsgBox t("form.select_employee.message.choose_from_list", "Выберите сотрудника из списка."), vbExclamation, t("common.attention", "Внимание")
        Exit Sub
    End If

    LoadEmployeeFromStaffNumber CStr(lstResults.List(lstResults.ListIndex, RESULT_COL_PERSONAL_NUMBER))
    mpWizard.Value = 0
End Sub

Private Sub btnAddPeriod_Click()
    On Error GoTo ErrorHandler
    PerformCheckPreview True
    Exit Sub
ErrorHandler:
    MsgBox tf("enrollment.form.error.refresh", "Ошибка обновления карточки зачисления: {error}", "{error}", Err.Description), vbCritical, t("common.error", "Ошибка")
End Sub
Private Sub btnEditPeriod_Click()
    On Error GoTo ErrorHandler

    PerformSaveCard True
    Exit Sub

ErrorHandler:
    MsgBox tf("enrollment.form.error.save", "Ошибка сохранения карточки зачисления: {error}", "{error}", Err.Description), vbCritical, t("common.error", "Ошибка")
End Sub

Private Sub btnDeletePeriod_Click()
    On Error GoTo ErrorHandler

    PerformExportPackage False
    Exit Sub

ErrorHandler:
    MsgBox tf("enrollment.form.error.export", "Ошибка экспорта приказа о зачислении: {error}", "{error}", Err.Description), vbCritical, t("common.error", "Ошибка")
End Sub

Private Sub btnCheckDynamic_Click()
    btnAddPeriod_Click
End Sub

Private Sub btnSaveCardDynamic_Click()
    btnEditPeriod_Click
End Sub

Private Sub btnExportPackageDynamic_Click()
    btnDeletePeriod_Click
End Sub

Private Sub btnSaveGenerateDynamic_Click()
    On Error GoTo ErrorHandler

    PerformSaveGenerate False, True
    Exit Sub

ErrorHandler:
    MsgBox tf("enrollment.form.error.save_generate", "Ошибка сохранения карточки зачисления с подготовкой выплат: {error}", "{error}", Err.Description), vbCritical, t("common.error", "Ошибка")
End Sub

Private Sub btnSaveContinueDynamic_Click()
    On Error GoTo ErrorHandler

    PerformSaveContinuePackage True
    Exit Sub

ErrorHandler:
    MsgBox tf("enrollment.ribbon.error.package_next", "Ошибка подготовки следующей карточки пакета: {error}", "{error}", Err.Description), vbCritical, t("common.error", "Ошибка")
End Sub

Public Function RunSaveGenerateAction() As String
    RunSaveGenerateAction = PerformSaveGenerate(False, False)
End Function

Public Function RunSaveContinuePackageAction() As String
    RunSaveContinuePackageAction = PerformSaveContinuePackage(False)
End Function

Public Function RunSaveCardAction() As String
    RunSaveCardAction = PerformSaveCard(False)
End Function

Public Function RunCheckAction() As String
    RunCheckAction = PerformCheckPreview(True)
End Function
Public Function RunExportAction() As String
    RunExportAction = PerformExportPackage(False)
End Function

Public Function ProbeLayoutSnapshot() As String
    ProbeLayoutSnapshot = CStr(CLng(Me.Height)) & "|" & _
        CStr(CLng(Me.Width)) & "|" & _
        CStr(CLng(mpWizard.Height)) & "|" & _
        CStr(CLng(mpWizard.Width)) & "|" & _
        CStr(CLng(btnCheckDynamic.Top)) & "|" & _
        CStr(CLng(btnExportPackageDynamic.Top)) & "|" & _
        CStr(CLng(btnClose.Top + btnClose.Height)) & "|" & _
        CStr(CLng(btnSelect.Left + btnSelect.Width)) & "|" & _
        CStr(CLng(chkPreferential.Top)) & "|" & _
        CStr(CLng(chkStdDuty.Top)) & "|" & _
        CStr(CLng(txtRequisitesNote.Left + txtRequisitesNote.Width)) & "|" & _
        CStr(CLng(txtRequisitesNote.Top + txtRequisitesNote.Height)) & "|" & _
        CStr(btnLoadFromInlineSearchDynamic.Caption) & "|" & _
        CStr(CLng(txtExtraMonthlyBasis(1).Top + txtExtraMonthlyBasis(1).Height)) & "|" & _
        CStr(CLng(txtExtraMonthlyName(2).Top)) & "|" & _
        CStr(CLng(txtExtraMonthlyBasis(4).Top + txtExtraMonthlyBasis(4).Height)) & "|" & _
        CStr(CLng(txtExtraOneTimeName(1).Top)) & "|" & _
        CStr(CLng(txtExtraOneTimeBasis(3).Top + txtExtraOneTimeBasis(3).Height)) & "|" & _
        CStr(CLng(pgExtras.ScrollHeight)) & "|" & _
        CStr(CLng(txtExtraMonthlyName(1).Top + txtExtraMonthlyName(1).Height)) & "|" & _
        CStr(CLng(txtExtraMonthlyBasis(1).Top)) & "|" & _
        CStr(CLng(txtExtraOneTimeName(1).Top + txtExtraOneTimeName(1).Height)) & "|" & _
        CStr(CLng(txtExtraOneTimeBasis(1).Top)) & "|" & _
        FindPageLabelCaption(pgExtras, 12, 24) & "|" & _
        FindPageLabelCaption(pgExtras, 12, 248)
End Function

Private Function FindPageLabelCaption(ByVal pageHost As Object, ByVal leftPos As Single, ByVal topPos As Single) As String
    Dim controlItem As Object

    For Each controlItem In pageHost.Controls
        If TypeName(controlItem) = "Label" Then
            If CLng(controlItem.Left) = CLng(leftPos) And CLng(controlItem.Top) = CLng(topPos) Then
                FindPageLabelCaption = CStr(controlItem.Caption)
                Exit Function
            End If
        End If
    Next controlItem
End Function

Public Function ProbeFullCardSnapshot() As String
    ProbeFullCardSnapshot = SafeText(txtEmployeeFIO.Value) & "|" & _
        SafeText(txtEmployeeNumber.Value) & "|" & _
        SafeText(txtOrderDraftId.Value) & "|" & _
        SafeText(txtPremiumEnd.Value) & "|" & _
        SafeText(txtPassportSeries.Value) & "|" & _
        SafeText(txtPassportNumber.Value) & "|" & _
        SafeText(txtBankAccount.Value) & "|" & _
        SafeText(txtBankName.Value) & "|" & _
        SafeText(txtBasisSection2.Value) & "|" & _
        SafeText(txtEdvBasis.Value) & "|" & _
        SafeText(txtExtraMonthlyName(1).Value) & "|" & _
        SafeText(txtExtraMonthlyAmount(1).Value) & "|" & _
        SafeText(txtExtraMonthlyBasis(1).Value) & "|" & _
        SafeText(txtExtraOneTimeName(1).Value) & "|" & _
        SafeText(txtExtraOneTimeAmount(1).Value) & "|" & _
        SafeText(txtExtraOneTimeBasis(1).Value)
End Function

Private Function PerformCheckPreview(Optional ByVal keepPreviewPage As Boolean = True) As String
    PushFormToBackend
    mdlEnrollmentWorkflow.RefreshEnrollmentForm
    ReloadFromBackend
    If keepPreviewPage Then mpWizard.Value = PREVIEW_PAGE_INDEX
    lblStatus.Caption = t("enrollment.form.status.checked", "Карточка зачисления проверена. Открыта вкладка предпросмотра.")
    PerformCheckPreview = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_word_ready")) & "|" & _
        CStr(Len(SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_section1")))) & "|" & _
        CStr(Len(SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_section2")))) & "|" & _
        CStr(Len(SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_issues"))))
End Function

Private Function PerformSaveCard(Optional ByVal showMessage As Boolean = True) As String
    Dim targetRow As Long
    Dim orderDraftId As String

    PushFormToBackend
    targetRow = mdlEnrollmentWorkflow.SaveEnrollmentFormToSheet(False)
    orderDraftId = mdlEnrollmentOrderExport.GetOrderDraftIdForRow(targetRow)
    ReloadFromBackend
    lblStatus.Caption = tf("enrollment.form.status.saved", "Карточка сохранена. OrderDraftId: {draftId}.", "{draftId}", orderDraftId)

    If showMessage Then
        MsgBox tf("enrollment.form.message.saved", "Карточка зачисления сохранена в строку {row}. OrderDraftId: {draftId}.", "{row}", targetRow, "{draftId}", orderDraftId), vbInformation, t("enrollment.caption.main", "Зачисление")
    End If

    PerformSaveCard = CStr(targetRow) & "|" & orderDraftId
End Function

Private Function PerformSaveGenerate(Optional ByVal keepPreviewPage As Boolean = False, Optional ByVal showMessage As Boolean = True) As String
    Dim targetRow As Long
    Dim createdCount As Long
    Dim orderDraftId As String

    PushFormToBackend
    targetRow = mdlEnrollmentWorkflow.SaveEnrollmentFormToSheet(False)
    createdCount = mdlEnrollmentWorkflow.GeneratePaymentsFromEnrollmentRowDirect(targetRow)
    orderDraftId = mdlEnrollmentOrderExport.GetOrderDraftIdForRow(targetRow)
    ReloadFromBackend
    If keepPreviewPage Then mpWizard.Value = PREVIEW_PAGE_INDEX
    lblStatus.Caption = tf("enrollment.form.status.saved_generated", "Карточка сохранена. Подготовлено выплат: {count}.", "{count}", createdCount)

    If showMessage Then
        MsgBox tf("enrollment.form.message.saved_generated", "Карточка сохранена в строку {row}. OrderDraftId: {draftId}.{nl}Подготовлено выплат: {count}.", "{row}", targetRow, "{draftId}", orderDraftId, "{nl}", vbCrLf, "{count}", createdCount), vbInformation, t("enrollment.caption.main", "Зачисление")
    End If

    PerformSaveGenerate = CStr(targetRow) & "|" & orderDraftId & "|" & CStr(createdCount)
End Function

Private Function PerformExportPackage(Optional ByVal showMessage As Boolean = True) As String
    Dim targetRow As Long
    Dim orderDraftId As String
    Dim exportScope As String
    Dim outputPath As String
    Dim exportErrorText As String
    Dim personnelEventID As String

    On Error GoTo ExportBlocked

    lblStatus.Caption = t("enrollment.form.status.export_preparing", "Подготавливается Word-приказ. Пожалуйста, подождите.")
    Me.Repaint
    DoEvents

    PushFormToBackend
    targetRow = mdlEnrollmentWorkflow.SaveEnrollmentFormToSheet(False)
    personnelEventID = CStr(mdlEnrollmentWorkflow.GetBackendValue("personnel_event_id"))
    orderDraftId = mdlEnrollmentOrderExport.GetOrderDraftIdForRow(targetRow)
    exportScope = mdlEnrollmentOrderExport.GetExportScopeText(orderDraftId, targetRow)
    exportErrorText = mdlEnrollmentOrderExport.GetEnrollmentExportBlockingIssues(orderDraftId, targetRow)
    If exportErrorText <> "" Then GoTo ExportBlocked

    outputPath = mdlEnrollmentOrderExport.ExportEnrollmentOrderByDraftId(orderDraftId, targetRow)
    If mdlEnrollmentOrderExport.IsEnrollmentExportErrorResult(outputPath) Then
        exportErrorText = mdlEnrollmentOrderExport.GetEnrollmentExportErrorText(outputPath)
        GoTo ExportBlocked
    End If

    ReloadFromBackend
    mpWizard.Value = PREVIEW_PAGE_INDEX

    lblStatus.Caption = tf("enrollment.form.status.exported", "Сформирован пакет приказа: {scope}.", "{scope}", exportScope)
    mdlEnrollmentEventLink.RegisterEnrollmentOrderForEvent personnelEventID, outputPath, CStr(mdlEnrollmentWorkflow.GetBackendValue("order_number"))
    lblStatus.Caption = tf("enrollment.form.status.exported", "Пакет приказа сформирован: {scope}.", "{scope}", exportScope) & " " & outputPath
    txtPreviewOutputPath.Value = outputPath

    PerformExportPackage = outputPath
    Exit Function

ExportBlocked:
    If exportErrorText = "" Then exportErrorText = Err.Description
    On Error Resume Next
    ReloadFromBackend
    mpWizard.Value = PREVIEW_PAGE_INDEX
    lblStatus.Caption = t("enrollment.form.status.export_blocked", "Экспорт заблокирован. Проверьте замечания на вкладке предпросмотра.")
    On Error GoTo 0

    If showMessage Then
        MsgBox tf("enrollment.form.message.export_blocked", "Word-приказ не сформирован.{nl}{error}", "{nl}", vbCrLf, "{error}", exportErrorText), vbExclamation, t("enrollment.caption.main", "Зачисление")
    End If

    PerformExportPackage = "ERROR: " & exportErrorText
End Function

Private Function PerformSaveContinuePackage(Optional ByVal showMessage As Boolean = True) As String
    Dim orderDraftId As String

    PushFormToBackend
    orderDraftId = mdlEnrollmentWorkflow.SaveEnrollmentFormAndContinuePackage()
    ReloadFromBackend
    mpWizard.Value = 0
    lblStatus.Caption = tf("enrollment.form.status.package_next", "Подготовлена новая карточка в пакете {draftId}. Заполните сведения о следующем военнослужащем.", "{draftId}", orderDraftId)

    If showMessage Then
        MsgBox tf("enrollment.form.message.package_next", "Следующий военнослужащий пакета подготовлен. OrderDraftId: {draftId}", "{draftId}", orderDraftId), vbInformation, t("enrollment.caption.main", "Зачисление")
    End If

    PerformSaveContinuePackage = orderDraftId & "|" & SafeText(mdlEnrollmentWorkflow.GetBackendValue("fio")) & "|" & SafeText(mdlEnrollmentWorkflow.GetBackendValue("order_number")) & "|" & SafeText(mdlEnrollmentWorkflow.GetBackendValue("std_duty_enabled"))
End Function

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub ConfigureWindow()
    Me.Caption = t("enrollment.form.title", "Мастер зачисления")
    Me.Width = 880
    Me.Height = 720

    lblStatus.Left = 18
    lblStatus.Top = 22
    lblStatus.Width = 680
    lblStatus.Height = 36

    ConfigureInlineSearchUi
End Sub

Private Sub HideLegacyControls()
    Frame1.Visible = False
    Frame2.Visible = False
    Frame3.Visible = False
    lstPeriods.Visible = False
    txtPeriodStart.Visible = False
    txtPeriodEnd.Visible = False
    cmbReason.Visible = False
    Label_PeriodStart.Visible = False
    Label_PeriodEnd.Visible = False
    Label_Reason.Visible = False
    lblFIO.Visible = False
    lblZvanie.Visible = False
    lblDolzhnost.Visible = False
    lblChast.Visible = False
End Sub

Private Sub ConfigureSearchArea()
    With lstResults
        .ColumnCount = 5
        .ColumnHeads = False
        .BoundColumn = 1
        .ColumnWidths = "70 pt;140 pt;85 pt;160 pt;140 pt"
        .IntegralHeight = False
        .ListStyle = fmListStylePlain
        .MultiSelect = fmMultiSelectSingle
        .Clear
    End With
End Sub

Private Sub ConfigureInlineSearchUi()
    txtSearch.Left = 18
    txtSearch.Top = 66
    txtSearch.Width = 280
    txtSearch.Height = 22
    txtSearch.Visible = True
    txtSearch.ControlTipText = t("enrollment.form.search.tip", "Введите ФИО, личный или табельный номер.")

    btnLoadFromInlineSearchDynamic.Caption = t("enrollment.form.button.load_from_search", "Загрузить из поиска")
    btnLoadFromInlineSearchDynamic.Left = 310
    btnLoadFromInlineSearchDynamic.Top = 64
    btnLoadFromInlineSearchDynamic.Width = 160
    btnLoadFromInlineSearchDynamic.Height = 26
    btnLoadFromInlineSearchDynamic.Visible = True
    btnLoadFromInlineSearchDynamic.Enabled = False

    lstResults.Left = 18
    lstResults.Top = 98
    lstResults.Width = 610
    lstResults.Height = 58
    lstResults.Visible = True
End Sub

Private Sub ConfigureButtons()
    EnsureDynamicActionButtons

    btnSelect.Caption = t("enrollment.form.button.pick_from_staff", "Выбрать сотрудника из штата")
    btnAddPeriod.Caption = t("enrollment.form.button.check", "Проверить и показать")
    btnEditPeriod.Caption = t("enrollment.form.button.save", "Сохранить")
    btnDeletePeriod.Caption = t("enrollment.form.button.export", "Экспортировать Word")
    btnCheckDynamic.Caption = btnAddPeriod.Caption
    btnSaveCardDynamic.Caption = btnEditPeriod.Caption
    btnExportPackageDynamic.Caption = btnDeletePeriod.Caption
    btnSaveGenerateDynamic.Caption = t("enrollment.form.button.save_generate", "Сохранить и подготовить выплаты")
    btnSaveContinueDynamic.Caption = t("enrollment.form.button.save_continue_package", "Следующий в пакете")
    btnClose.Caption = t("common.close", "Закрыть")

    On Error Resume Next
    btnAddPeriod.Visible = False
    btnEditPeriod.Visible = False
    btnDeletePeriod.Visible = False
    btnSaveGenerateDynamic.Visible = False
    On Error GoTo 0

    btnSelect.Left = 650
    btnSelect.Top = 64
    btnSelect.Width = 195

    btnCheckDynamic.Left = 18
    btnCheckDynamic.Top = 620
    btnCheckDynamic.Width = 130
    btnCheckDynamic.Height = 28

    btnSaveCardDynamic.Left = 158
    btnSaveCardDynamic.Top = 620
    btnSaveCardDynamic.Width = 130
    btnSaveCardDynamic.Height = 28

    btnExportPackageDynamic.Left = 18
    btnExportPackageDynamic.Top = 654
    btnExportPackageDynamic.Width = 160
    btnExportPackageDynamic.Height = 28

    btnSaveContinueDynamic.Left = 188
    btnSaveContinueDynamic.Top = 654
    btnSaveContinueDynamic.Width = 150
    btnSaveContinueDynamic.Height = 28

    btnClose.Left = 350
    btnClose.Top = 654
    btnClose.Width = 64
End Sub

Private Sub EnsureDynamicActionButtons()
    If btnSaveGenerateDynamic Is Nothing Then
        Set btnSaveGenerateDynamic = Me.Controls.Add("Forms.CommandButton.1", "btnSaveGenerateDynamic", True)
        btnSaveGenerateDynamic.TakeFocusOnClick = False
    End If

    If btnSaveContinueDynamic Is Nothing Then
        Set btnSaveContinueDynamic = Me.Controls.Add("Forms.CommandButton.1", "btnSaveContinueDynamic", True)
        btnSaveContinueDynamic.TakeFocusOnClick = False
    End If

    If btnLoadFromInlineSearchDynamic Is Nothing Then
        Set btnLoadFromInlineSearchDynamic = Me.Controls.Add("Forms.CommandButton.1", "btnLoadFromInlineSearchDynamic", True)
        btnLoadFromInlineSearchDynamic.TakeFocusOnClick = False
    End If

    If btnCheckDynamic Is Nothing Then
        Set btnCheckDynamic = Me.Controls.Add("Forms.CommandButton.1", "btnCheckDynamic", True)
        btnCheckDynamic.TakeFocusOnClick = False
    End If

    If btnSaveCardDynamic Is Nothing Then
        Set btnSaveCardDynamic = Me.Controls.Add("Forms.CommandButton.1", "btnSaveCardDynamic", True)
        btnSaveCardDynamic.TakeFocusOnClick = False
    End If

    If btnExportPackageDynamic Is Nothing Then
        Set btnExportPackageDynamic = Me.Controls.Add("Forms.CommandButton.1", "btnExportPackageDynamic", True)
        btnExportPackageDynamic.TakeFocusOnClick = False
    End If
End Sub

Private Sub CreateWizardUi()
    Set mpWizard = Me.Controls.Add("Forms.MultiPage.1", "mpWizard", True)
    With mpWizard
        .Left = 18
        .Top = 166
        .Width = 830
        .Height = 440
    End With

    RemoveDefaultWizardPages

    Set pgEmployee = mpWizard.Pages(0)
    pgEmployee.Caption = t("enrollment.page.employee", "Военнослужащий")
    Set pgDocs = mpWizard.Pages.Add
    pgDocs.Caption = t("enrollment.page.docs", "Документы и даты")
    Set pgMonthly = mpWizard.Pages.Add
    pgMonthly.Caption = t("enrollment.page.monthly", "Ежемесячные выплаты")
    Set pgOneTime = mpWizard.Pages.Add
    pgOneTime.Caption = t("enrollment.page.onetime", "Разовые выплаты и реквизиты")
    Set pgAdvanced = mpWizard.Pages.Add
    pgAdvanced.Caption = t("enrollment.page.advanced", "Основания выплат")
    Set pgExtras = mpWizard.Pages.Add
    pgExtras.Caption = t("enrollment.page.extras", "Иные выплаты")
    Set pgPreview = mpWizard.Pages.Add
    pgPreview.Caption = t("enrollment.page.preview", "Проверка и текст приказа")

    CreateEmployeePage
    CreateDocsPage
    CreateMonthlyPage
    CreateOneTimePage
    CreateAdvancedPage
    CreateExtrasPage
    CreatePreviewPage
End Sub

Private Sub CreateEmployeePage()
    Set txtEmployeeFIO = AddPageTextBoxT(pgEmployee, "enrollment.field.fio", "ФИО", 12, 12, 520)
    Set txtEmployeeNumber = AddPageTextBoxT(pgEmployee, "enrollment.field.personal_number", "Личный номер", 12, 54, 130)
    Set txtEmployeeTableNumber = AddPageTextBoxT(pgEmployee, "enrollment.field.table_number", "Табельный номер", 160, 54, 120)
    Set txtEmployeeRank = AddPageComboBoxT(pgEmployee, "enrollment.field.rank", "Воинское звание", 298, 54, 120)
    Set txtEmployeeServiceCategory = AddPageComboBoxT(pgEmployee, "enrollment.field.service_category", "Категория службы", 436, 54, 96)
    Set txtEmployeeContractBasis = AddPageTextBox(pgEmployee, "Основание службы / контракта", 160, 96, 372)
    Set txtEmployeeVus = AddPageComboBoxT(pgEmployee, "enrollment.field.vus", "ВУС", 12, 138, 120)
    Set txtEmployeePosition = AddPageComboBoxT(pgEmployee, "enrollment.field.position", "Штатная должность", 150, 138, 382, 34, True)
    Set txtEmployeeSection = AddPageComboBoxT(pgEmployee, "enrollment.field.section", "Раздел персонала", 12, 192, 520, 34, True)
    Set txtEmployeeTariff = AddPageComboBoxT(pgEmployee, "enrollment.field.tariff", "Тарифный разряд", 12, 246, 120)
    Set txtEmployeePositionSalary = AddPageTextBoxT(pgEmployee, "enrollment.field.position_salary", "Оклад по должности (из справочника)", 150, 246, 140, 18, False, True)
    Set txtEmployeeRankSalary = AddPageTextBoxT(pgEmployee, "enrollment.field.rank_salary", "Оклад по званию (из справочника)", 308, 246, 140, 18, False, True)
    Set lblReferenceAmountHint = AddLabelToPage(pgEmployee, "", 12, 282, 700)
    lblReferenceAmountHint.ForeColor = RGB(128, 0, 0)
End Sub

Private Sub CreateDocsPage()
    Dim fraOrder As Object
    Dim fraArrival As Object
    Dim fraReport As Object
    Dim fraDates As Object
    Dim fraBasis As Object

    Set fraOrder = AddPageFrame(pgDocs, "fraDocsOrder", "Реквизиты приказа", 12, 8, 744, 64)
    Set txtOrderDraftId = AddPageTextBoxT(fraOrder, "enrollment.field.order_draft_id", "Проект", 12, 14, 150)
    Set txtOrderDate = AddPageTextBoxT(fraOrder, "enrollment.field.order_date", "Дата приказа", 180, 14, 120)
    Set txtOrderNumber = AddPageTextBoxT(fraOrder, "enrollment.field.order_number", "Номер", 318, 14, 110)
    Set txtOrderIssuer = AddPageTextBoxT(fraOrder, "enrollment.field.order_issuer", "Кем издан", 446, 14, 270)

    Set fraArrival = AddPageFrame(pgDocs, "fraDocsArrival", "Прибытие и предписание", 12, 80, 360, 146)
    Set chkArrivalDetails = AddPageCheckBoxT(fraArrival, "enrollment.field.arrival_details_enabled", "Внести сведения о прибытии", 12, 14)
    Set txtArrivalSource = AddPageTextBoxT(fraArrival, "enrollment.field.arrival_source", "Источник прибытия", 12, 38, 324, 24, True)
    Set txtPrescriptionNumber = AddPageTextBoxT(fraArrival, "enrollment.field.prescription_number", "Предписание №", 12, 78, 130)
    Set txtPrescriptionDate = AddPageTextBoxT(fraArrival, "enrollment.field.prescription_date", "Дата", 160, 78, 100)
    Set txtAssignmentInfo = AddPageTextBoxT(fraArrival, "enrollment.field.assignment_info", "Основание / примечание", 12, 112, 324, 18)

    Set fraReport = AddPageFrame(pgDocs, "fraDocsReport", "Рапорт и регистрация", 384, 80, 372, 146)
    Set chkReportDetails = AddPageCheckBoxT(fraReport, "enrollment.field.report_details_enabled", "Внести сведения о рапорте", 12, 14)
    Set txtReportNumber = AddPageTextBoxT(fraReport, "enrollment.field.report_number", "Рапорт №", 12, 38, 130)
    Set txtReportDate = AddPageTextBoxT(fraReport, "enrollment.field.report_date", "Дата", 160, 38, 100)
    Set txtReportInfo = AddPageTextBoxT(fraReport, "enrollment.field.report_info", "Рапорт / регистрация", 12, 78, 336, 52, True)

    Set fraDates = AddPageFrame(pgDocs, "fraDocsDates", "Кадровые даты", 12, 234, 744, 86)
    Set txtAcceptDate = AddPageTextBoxT(fraDates, "enrollment.field.accept_date", "Принял дела", 12, 16, 120)
    Set txtEnrollDate = AddPageTextBoxT(fraDates, "enrollment.field.enroll_date", "Зачислен", 150, 16, 120)
    Set txtDutyStartDate = AddPageTextBoxT(fraDates, "enrollment.field.duty_start_date", "Приступил", 288, 16, 120)
    Set txtManualStart = AddPageTextBoxT(fraDates, "enrollment.field.manual_start", "Ручной старт", 426, 16, 120)
    Set txtStandardStart = AddPageTextBoxT(fraDates, "enrollment.field.standard_start", "Старт выплат", 564, 16, 120)
    Set txtPreferentialStart = AddPageTextBoxT(fraDates, "enrollment.field.preferential_start", "Старт выслуги", 12, 48, 150)

    Set fraBasis = AddPageFrame(pgDocs, "fraDocsBasis", "Общие основания для текста приказа", 12, 328, 744, 78)
    Set txtBasisSection1 = AddPageTextBoxT(fraBasis, "enrollment.field.basis_section1", "Пункт 1", 12, 16, 342, 36, True)
    Set txtBasisSection2 = AddPageTextBoxT(fraBasis, "enrollment.field.basis_section2", "Пункт 2", 372, 16, 342, 36, True)
End Sub

Private Sub CreateMonthlyPage()
    ' Geometry lives in the layout constants at the top of this module.
    Set chkPreferential = AddPageCheckBoxT(pgMonthly, "enrollment.field.preferential_enabled", "Льготная выслуга", 24, 18)
    chkPreferential.Width = 140
    Set txtPreferentialCoeff = AddPageTextBoxT(pgMonthly, "enrollment.field.preferential_coeff", "Коэффициент", 176, 14, 56)
    AddPageSectionLabel pgMonthly, "Льготная выслуга применяется отдельно и включена по умолчанию", 250, 18, 420

    Set fraOrder727 = AddPageFrame(pgMonthly, "fraOrder727", "Приказ МО РФ № 727 — ежемесячные выплаты", FRA727_LEFT, FRA727_TOP, FRA727_WIDTH, FRA727_HEIGHT)
    Set chkStdDuty = AddPageCheckBoxT(fraOrder727, "enrollment.field.std_duty", "Надбавка по должности", FRA727_COL_LEFT, FRA727_ROW1_CHK_TOP)
    chkStdDuty.Width = 150
    Set txtStdDutyPercent = AddPageTextBoxT(fraOrder727, "common.percent", "%", FRA727_COL_LEFT_PERCENT, FRA727_ROW1_TXT_TOP, CTRL_PERCENT_WIDTH)
    Set chkStdSpecial = AddPageCheckBoxT(fraOrder727, "enrollment.field.std_special", "Особые условия", FRA727_COL_RIGHT, FRA727_ROW1_CHK_TOP)
    chkStdSpecial.Width = 120
    Set txtStdSpecialPercent = AddPageTextBoxT(fraOrder727, "common.percent", "%", FRA727_COL_RIGHT_PERCENT, FRA727_ROW1_TXT_TOP, CTRL_PERCENT_WIDTH)

    Set txtSecrecyParam = AddPageComboBoxT(fraOrder727, "enrollment.field.secrecy_param", "Секретность", FRA727_COL_LEFT, FRA727_ROW2_TXT_TOP, CTRL_PARAM_WIDTH)
    Set chkSecrecy = AddPageCheckBoxT(fraOrder727, "common.enabled_short", "Вкл", 162, FRA727_ROW2_CHK_TOP)
    chkSecrecy.Width = 40
    Set txtSecrecyPercent = AddPageTextBoxT(fraOrder727, "common.percent", "%", 210, FRA727_ROW2_TXT_TOP, CTRL_PERCENT_WIDTH, CTRL_HEIGHT_DEFAULT, False, True)
    Set txtClassParam = AddPageComboBoxT(fraOrder727, "enrollment.field.class_param", "Классность", FRA727_COL_RIGHT, FRA727_ROW2_TXT_TOP, CTRL_PARAM_WIDTH)
    Set chkClass = AddPageCheckBoxT(fraOrder727, "common.enabled_short", "Вкл", FRA727_COL_RIGHT_CHK, FRA727_ROW2_CHK_TOP)
    chkClass.Width = 40
    Set txtClassPercent = AddPageTextBoxT(fraOrder727, "common.percent", "%", FRA727_COL_RIGHT_CLASS_PERCENT, FRA727_ROW2_TXT_TOP, CTRL_PERCENT_WIDTH, CTRL_HEIGHT_DEFAULT, False, True)

    Set chkPremium = AddPageCheckBoxT(fraOrder727, "enrollment.field.premium", "Премия", FRA727_COL_LEFT, FRA727_ROW3_CHK_TOP)
    chkPremium.Width = CTRL_PREMIUM_WIDTH
    Set txtPremiumPercent = AddPageTextBoxT(fraOrder727, "enrollment.field.premium_percent", "%", 108, FRA727_ROW3_TXT_TOP, CTRL_PERCENT_WIDTH)
    Set txtPremiumStart = AddPageTextBoxT(fraOrder727, "enrollment.field.premium_start", "Начало", 178, FRA727_ROW3_TXT_TOP, CTRL_PREMIUM_START_WIDTH)
    Set txtPremiumEnd = AddPageTextBoxT(fraOrder727, "enrollment.field.premium_end", "Окончание", 278, FRA727_ROW3_TXT_TOP, CTRL_PREMIUM_END_WIDTH)

    Set fraOrder430 = AddPageFrame(pgMonthly, "fraOrder430", "Приказ МО РФ № 430дсп — индивидуальные основания", FRA430_LEFT, FRA430_TOP, FRA430_WIDTH, FRA430_HEIGHT)
    Set chkStdContract430 = AddPageCheckBoxT(fraOrder430, "enrollment.field.std_contract430", "Контракт / 430дсп", FRA430_COL_LEFT, FRA430_ROW1_CHK_TOP)
    chkStdContract430.Width = 142
    Set txtStdContract430Percent = AddPageTextBoxT(fraOrder430, "common.percent", "%", FRA430_COL_LEFT_PERCENT, FRA430_ROW1_TXT_TOP, CTRL_PERCENT_WIDTH)
    Set chkStdTariff = AddPageCheckBoxT(fraOrder430, "enrollment.field.std_tariff", "", 12, 54)
    chkStdTariff.Visible = False
    Set lblTariffAllowanceState = AddLabelToPage(fraOrder430, "1–4 тариф: определяется по выбранному разряду", FRA430_COL_LEFT, FRA430_ROW2_LBL_TOP, CTRL_LBL_TARIFF_WIDTH)
    Set txtStdTariffPercent = AddPageTextBoxT(fraOrder430, "common.percent", "%", FRA430_COL_LEFT_TARIFF_PERCENT, FRA430_ROW2_TXT_TOP, CTRL_PERCENT_WIDTH, CTRL_HEIGHT_DEFAULT, False, True)

    Set txtFizoParam = AddPageComboBoxT(fraOrder430, "enrollment.field.fizo_param", "ФИЗО", FRA430_COL_LEFT, FRA430_ROW3_TXT_TOP, CTRL_PARAM_WIDTH)
    Set chkFizo = AddPageCheckBoxT(fraOrder430, "common.enabled_short", "Вкл", 162, FRA430_ROW3_CHK_TOP)
    chkFizo.Width = 40
    Set txtFizoPercent = AddPageTextBoxT(fraOrder430, "common.percent", "%", FRA430_COL_LEFT_FIZO_PERCENT, FRA430_ROW3_TXT_TOP, CTRL_PERCENT_WIDTH, CTRL_HEIGHT_DEFAULT, False, True)
    Set txtAchievementParam = AddPageComboBoxT(fraOrder430, "enrollment.field.achievement_param", "Особые достижения / медаль", FRA430_COL_RIGHT, FRA430_ROW3_TXT_TOP, CTRL_PARAM_ACHIEVEMENT_WIDTH)
    Set chkAchievement = AddPageCheckBoxT(fraOrder430, "common.enabled_short", "Вкл", FRA430_COL_RIGHT_CHK, FRA430_ROW3_CHK_TOP)
    chkAchievement.Width = 40
    Set txtAchievementAmount = AddPageTextBoxT(fraOrder430, "enrollment.field.achievement_amount", "% / сумма", FRA430_COL_RIGHT_AMOUNT, FRA430_ROW3_TXT_TOP, FRA430_COL_RIGHT_AMOUNT_WIDTH, CTRL_HEIGHT_DEFAULT, False, True)
    Set txtAchievementAwardDate = AddPageTextBoxT(fraOrder430, "common.date", "Дата приказа", FRA430_COL_DATE, FRA430_ROW4_TOP, CTRL_DATE_WIDTH)
    Set txtAchievementDocumentReference = AddPageTextBoxT(fraOrder430, "enrollment.field.order_number", "Номер приказа", FRA430_COL_DOC, FRA430_ROW4_TOP, CTRL_DOC_WIDTH)

    ConfigureScrollablePage pgMonthly, 0, True
End Sub

Private Sub CreateOneTimePage()
    AddPageSectionLabel pgOneTime, "Разовые выплаты", 12, 2, 500
    Set chkLift = AddPageCheckBoxT(pgOneTime, "enrollment.field.lift_enabled", "Подъёмное пособие", 12, 28)
    Set txtLiftAmount = AddPageTextBoxT(pgOneTime, "common.amount", "Сумма", 130, 24, 120)
    Set txtLiftDate = AddPageTextBoxT(pgOneTime, "common.date", "Дата", 270, 24, 120)
    Set chkPerDiem = AddPageCheckBoxT(pgOneTime, "enrollment.field.per_diem_enabled", "Суточные", 12, 70)
    Set txtPerDiemDays = AddPageTextBoxT(pgOneTime, "common.days", "Дни", 130, 66, 60)
    Set txtPerDiemAmount = AddPageTextBoxT(pgOneTime, "common.amount", "Сумма", 210, 66, 120)
    Set txtPerDiemDate = AddPageTextBoxT(pgOneTime, "common.date", "Дата", 350, 66, 120)
    Set chkEdv = AddPageCheckBoxT(pgOneTime, "enrollment.field.edv_enabled", "ЕДВ 400000", 12, 112)
    Set txtEdvAmount = AddPageTextBoxT(pgOneTime, "common.amount", "Сумма", 130, 108, 120)
    Set txtEdvDate = AddPageTextBoxT(pgOneTime, "common.date", "Дата", 270, 108, 120)

    Set chkPersonalDetails = AddPageCheckBoxT(pgOneTime, "enrollment.field.personal_details_enabled", "Внести персональные данные", 12, 138)
    Set chkBankDetails = AddPageCheckBoxT(pgOneTime, "enrollment.field.bank_details_enabled", "Внести банковские реквизиты", 550, 138)
    Set txtBirthDate = AddPageTextBoxT(pgOneTime, "enrollment.field.birth_date", "Дата рождения", 12, 162, 120)
    Set txtBirthPlace = AddPageTextBoxT(pgOneTime, "enrollment.field.birth_place", "Место рождения", 150, 162, 320)
    Set txtCitizenship = AddPageTextBoxT(pgOneTime, "enrollment.field.citizenship", "Гражданство", 12, 204, 120)
    Set txtInn = AddPageTextBoxT(pgOneTime, "enrollment.field.inn", "ИНН", 150, 204, 120)
    Set txtSnils = AddPageTextBoxT(pgOneTime, "enrollment.field.snils", "СНИЛС", 290, 204, 180)
    Set txtPassportSeries = AddPageTextBoxT(pgOneTime, "enrollment.field.passport_series", "Серия паспорта", 12, 246, 120)
    Set txtPassportNumber = AddPageTextBoxT(pgOneTime, "enrollment.field.passport_number", "Номер паспорта", 150, 246, 120)
    Set txtPassportIssueDate = AddPageTextBoxT(pgOneTime, "enrollment.field.passport_issue_date", "Дата выдачи", 290, 246, 120)
    Set txtPassportCode = AddPageTextBoxT(pgOneTime, "enrollment.field.passport_code", "Код подразделения", 430, 246, 102)
    Set txtPassportIssuer = AddPageTextBoxT(pgOneTime, "enrollment.field.passport_issuer", "Кем выдан", 12, 288, 520, 42, True)
    Set txtBankName = AddPageComboBoxT(pgOneTime, "enrollment.field.bank_name", "Банк (из справочника)", 550, 162, 250)
    Set txtBankBik = AddPageTextBox(pgOneTime, "БИК (из справочника)", 550, 204, 250, 18, False, True)
    Set txtBankAccount = AddPageTextBoxT(pgOneTime, "enrollment.field.bank_account", "Лицевой / банковский счёт", 550, 246, 250)
    Set txtRequisitesNote = AddPageTextBoxT(pgOneTime, "enrollment.field.requisites_note", "Примечание по реквизитам", 550, 288, 250, 42, True)
    ConfigureScrollablePage pgOneTime, 430
End Sub

Private Sub CreateAdvancedPage()
    Dim fraBasis727 As Object
    Dim fraBasis430 As Object
    Dim fraBasisOneTime As Object

    AddPageSectionLabel pgAdvanced, "Заполняйте только реквизиты подтверждающих документов для индивидуальных выплат", 12, 2, 700
    Set fraBasis727 = AddPageFrame(pgAdvanced, "fraBasis727", "Приказ МО РФ № 727 — только индивидуальные документы", 12, 24, 360, 134)
    Set txtSecrecyBasis = AddPageTextBoxT(fraBasis727, "enrollment.field.secrecy_basis", "Секретность", 12, 16, 324, 26, True)
    Set txtClassBasis = AddPageTextBoxT(fraBasis727, "enrollment.field.class_basis", "Классность", 12, 50, 324, 26, True)
    Set txtPremiumBasis = AddPageTextBoxT(fraBasis727, "enrollment.field.premium_basis", "Премия", 12, 84, 324, 26, True)

    Set fraBasis430 = AddPageFrame(pgAdvanced, "fraBasis430", "Приказ МО РФ № 430дсп — индивидуальные документы", 384, 24, 372, 122)
    Set txtStdContract430Basis = AddPageTextBoxT(fraBasis430, "enrollment.field.std_contract430_basis", "Контракт / 430дсп", 12, 16, 336, 22, True)
    Set txtFizoBasis = AddPageTextBoxT(fraBasis430, "enrollment.field.fizo_basis", "ФИЗО", 12, 50, 336, 22, True)
    Set txtAchievementBasis = AddPageTextBoxT(fraBasis430, "enrollment.field.achievement_basis", "Особые достижения / медаль", 12, 84, 336, 22, True)

    Set fraBasisOneTime = AddPageFrame(pgAdvanced, "fraBasisOneTime", "Разовые выплаты", 12, 170, 744, 82)
    Set txtLiftBasis = AddPageTextBoxT(fraBasisOneTime, "enrollment.field.lift_basis", "Подъёмное пособие", 12, 16, 220, 30, True)
    Set txtPerDiemBasis = AddPageTextBoxT(fraBasisOneTime, "enrollment.field.per_diem_basis", "Суточные", 250, 16, 220, 30, True)
    Set txtEdvBasis = AddPageTextBoxT(fraBasisOneTime, "enrollment.field.edv_basis", "ЕДВ", 488, 16, 220, 30, True)
End Sub

Private Sub CreateExtrasPage()
    Dim i As Long
    Dim topPos As Single
    Const MONTHLY_STEP As Single = 48
    Const ONE_TIME_STEP As Single = 48
    Const ONE_TIME_START As Single = 248

    AddPageSectionLabel pgExtras, "Иные приказы: укажите нормативный акт / пункт для каждой выплаты", 12, 2, 740

    For i = 1 To 4
        topPos = 24 + (i - 1) * MONTHLY_STEP
        Set txtExtraMonthlyName(i) = AddPageComboBoxT(pgExtras, "enrollment.field.extra_monthly_name_short", "Вид", 12, topPos, 170, 18, False, i)
        txtExtraMonthlyName(i).Tag = CStr(i)
        Set chkExtraMonthly(i) = AddPageCheckBoxT(pgExtras, "common.enabled_short", "Вкл", 194, topPos + 18)
        chkExtraMonthly(i).Width = 44
        Set txtExtraMonthlyParam(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_monthly_param", "Приказ / пункт", 250, topPos, 105)
        Set txtExtraMonthlyAmount(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_monthly_amount", "Размер", 370, topPos, 80)
        Set txtExtraMonthlyStart(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_monthly_start", "Дата", 466, topPos, 90)
        Set txtExtraMonthlyBasis(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_monthly_basis", "Основание", 572, topPos, 170)
    Next i

    AddPageSectionLabel pgExtras, "Иные разовые выплаты", 12, 224, 740
    For i = 1 To 3
        topPos = ONE_TIME_START + (i - 1) * ONE_TIME_STEP
        Set txtExtraOneTimeName(i) = AddPageComboBoxT(pgExtras, "enrollment.field.extra_onetime_name_short", "Вид", 12, topPos, 220, 18, False, i)
        txtExtraOneTimeName(i).Tag = CStr(i)
        Set chkExtraOneTime(i) = AddPageCheckBoxT(pgExtras, "common.enabled_short", "Вкл", 244, topPos + 18)
        chkExtraOneTime(i).Width = 44
        Set txtExtraOneTimeAmount(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_onetime_amount", "Сумма", 300, topPos, 100)
        Set txtExtraOneTimeDate(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_onetime_date", "Дата", 416, topPos, 100)
        Set txtExtraOneTimeBasis(i) = AddPageTextBoxT(pgExtras, "enrollment.field.extra_onetime_basis", "Приказ / основание", 532, topPos, 210)
    Next i

    ConfigureScrollablePage pgExtras, 392, True
End Sub

Private Function AddPageFrame(ByVal pageHost As Object, ByVal frameName As String, ByVal captionText As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal frameWidth As Single, ByVal frameHeight As Single) As Object
    Dim frameHost As Object

    Set frameHost = pageHost.Controls.Add("Forms.Frame.1", frameName, True)
    With frameHost
        .Caption = captionText
        .Left = leftPos
        .Top = topPos
        .Width = frameWidth
        .Height = frameHeight
        .Font.Name = "Times New Roman"
        .Font.Size = 10
        .Font.Bold = True
    End With
    Set AddPageFrame = frameHost
End Function

Private Sub CreatePreviewPage()
    AddPageSectionLabel pgPreview, "Проверьте результат перед формированием Word", 12, 2, 520
    Set txtPreviewStatus = AddPageTextBox(pgPreview, "Статус", 12, 24, 180, 18, False, True)
    Set txtPreviewReady = AddPageTextBox(pgPreview, "Word готов", 210, 24, 120, 18, False, True)
    Set txtPreviewOutputPath = AddPageTextBox(pgPreview, "Файл Word после экспорта", 348, 24, 408, 18, False, True)
    Set txtPreviewIssues = AddPageTextBox(pgPreview, "Что исправить", 12, 64, 744, 44, True, True)
    Set txtPreviewStandard = AddPageTextBox(pgPreview, "Приказ МО РФ № 727", 12, 128, 360, 48, True, True)
    Set txtPreviewPersonal = AddPageTextBox(pgPreview, "Приказ МО РФ № 430дсп", 396, 128, 360, 48, True, True)
    Set txtPreviewSection1 = AddPageTextBox(pgPreview, "Текст приказа — пункт 1", 12, 196, 744, 72, True, True)
    Set txtPreviewSection2 = AddPageTextBox(pgPreview, "Текст приказа — пункт 2", 12, 288, 744, 72, True, True)
End Sub

Private Sub RemoveDefaultWizardPages()
    Do While mpWizard.Pages.Count > 1
        mpWizard.Pages.Remove mpWizard.Pages.Count - 1
    Loop
End Sub

Private Sub ConfigureScrollablePage(ByVal pageHost As Object, ByVal minimumScrollHeight As Long, Optional ByVal enableVerticalScroll As Boolean = False)
    Dim controlItem As Object
    Dim contentBottom As Long

    contentBottom = minimumScrollHeight
    For Each controlItem In pageHost.Controls
        If CLng(controlItem.Top + controlItem.Height) > contentBottom Then
            contentBottom = CLng(controlItem.Top + controlItem.Height)
        End If
    Next controlItem

    If enableVerticalScroll Then
        pageHost.ScrollBars = fmScrollBarsVertical
        pageHost.ScrollHeight = Application.Max(pageHost.InsideHeight, contentBottom + 14)
    Else
        pageHost.ScrollBars = fmScrollBarsNone
        pageHost.ScrollHeight = pageHost.InsideHeight
    End If
End Sub

Private Sub AddPageSectionLabel(ByVal pageHost As Object, ByVal captionText As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal labelWidth As Single)
    Dim lbl As Object
    Set lbl = pageHost.Controls.Add("Forms.Label.1", "lbl_section_" & CStr(pageHost.Controls.Count + 1), True)
    With lbl
        .Caption = captionText
        .Left = leftPos
        .Top = topPos
        .Width = labelWidth
        .Height = 16
        .BackStyle = fmBackStyleTransparent
        .Font.Name = "Times New Roman"
        .Font.Size = 10
        .Font.Bold = True
    End With
End Sub
Private Function AddPageComboBoxT(ByVal pageHost As Object, ByVal localizationKey As String, ByVal fallbackText As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal controlWidth As Single, Optional ByVal controlHeight As Single = 18, Optional ByVal ignoredMultiline As Boolean = False, Optional ByVal captionIndex As Long = 0) As Object
    Dim lbl As Object
    Dim cbo As Object
    Dim resolvedCaption As String

    resolvedCaption = t(localizationKey, fallbackText)
    If captionIndex > 0 Then resolvedCaption = Replace$(resolvedCaption, "{index}", CStr(captionIndex))

    Set lbl = pageHost.Controls.Add("Forms.Label.1", "lbl_cbo_" & CStr(pageHost.Controls.Count + 1), True)
    With lbl
        .Caption = resolvedCaption
        .Left = leftPos
        .Top = topPos
        .Width = controlWidth
        .Height = 14
        .BackStyle = fmBackStyleTransparent
        .Font.Name = "Times New Roman"
        .Font.Size = 9
    End With
    Set cbo = pageHost.Controls.Add("Forms.ComboBox.1", "cbo_" & CStr(pageHost.Controls.Count + 1), True)
    With cbo
        .Left = leftPos
        .Top = topPos + 15
        .Width = controlWidth
        .Height = 18
        .Font.Name = "Times New Roman"
        .Font.Size = 10
        .Style = fmStyleDropDownCombo
        .MatchRequired = False
        .MatchEntry = fmMatchEntryComplete
    End With
    Set AddPageComboBoxT = cbo
End Function

Private Sub PopulateOperatorReferenceLists()
    PopulateComboBox txtEmployeeRank, "RANK"
    PopulateComboBox txtEmployeeServiceCategory, "SERVICE_CATEGORY"
    PopulateComboBox txtEmployeeTariff, "TARIFF_RANK"
    PopulateComboBox txtClassParam, "CLASS"
    PopulateComboBox txtSecrecyParam, "SECRECY"
    PopulateComboBox txtFizoParam, "FIZO"
    PopulateComboBox txtAchievementParam, "ACHIEVEMENT"
    PopulateComboBox txtBankName, "BANK"
    Set cboEmployeeRankDynamic = txtEmployeeRank
    Set cboEmployeeTariffDynamic = txtEmployeeTariff
    Set cboClassDynamic = txtClassParam
    Set cboSecrecyDynamic = txtSecrecyParam
    Set cboFizoDynamic = txtFizoParam
    Set cboAchievementDynamic = txtAchievementParam
    Set cboBankDynamic = txtBankName
    PopulateExtraPaymentTypeLists
End Sub


Private Sub PopulateExtraPaymentTypeLists()
    Dim i As Long

    For i = 1 To 4
        txtExtraMonthlyName(i).Clear
        txtExtraMonthlyName(i).AddItem "Ежемесячная надбавка"
        txtExtraMonthlyName(i).AddItem "Ежемесячная доплата"
        txtExtraMonthlyName(i).AddItem "Иная ежемесячная выплата"
    Next i
    For i = 1 To 3
        txtExtraOneTimeName(i).Clear
        txtExtraOneTimeName(i).AddItem "Разовая выплата"
        txtExtraOneTimeName(i).AddItem "Материальная помощь"
        txtExtraOneTimeName(i).AddItem "Иная разовая выплата"
    Next i
End Sub
Private Sub PopulateComboBox(ByVal comboBox As Object, ByVal referenceType As String)
    Dim values As Collection
    Dim itemValue As Variant
    Set values = mdlEnrollmentWorkflow.GetEnrollmentReferenceValues(referenceType)
    comboBox.Clear
    For Each itemValue In values
        comboBox.AddItem CStr(itemValue)
    Next itemValue
End Sub

Private Sub UpdateReferenceSalaryPreview()
    Dim amountValue As String
    Dim missingValues As String

    amountValue = mdlEnrollmentWorkflow.GetRankReferenceAmount(SafeText(txtEmployeeRank.Value))
    If amountValue <> "" Then
        txtEmployeeRankSalary.Value = amountValue
    ElseIf SafeText(txtEmployeeRank.Value) <> "" Then
        txtEmployeeRankSalary.Value = ""
        missingValues = t("enrollment.hint.rank_amount_missing", "оклад по званию")
    End If
    amountValue = mdlEnrollmentWorkflow.GetTariffRankReferenceAmount(SafeText(txtEmployeeTariff.Value))
    If amountValue <> "" Then
        txtEmployeePositionSalary.Value = amountValue
    ElseIf SafeText(txtEmployeeTariff.Value) <> "" Then
        txtEmployeePositionSalary.Value = ""
        If missingValues <> "" Then missingValues = missingValues & "; "
        missingValues = missingValues & t("enrollment.hint.tariff_amount_missing", "оклад по должности")
    End If
    UpdateAutomaticTariffAllowance
    amountValue = mdlEnrollmentWorkflow.GetEnrollmentReferenceAmount("CLASS", SafeText(txtClassParam.Value))
    If amountValue <> "" Then txtClassPercent.Value = amountValue
    amountValue = mdlEnrollmentWorkflow.GetEnrollmentReferenceAmount("SECRECY", SafeText(txtSecrecyParam.Value))
    If amountValue <> "" Then txtSecrecyPercent.Value = amountValue
    amountValue = mdlEnrollmentWorkflow.GetEnrollmentReferenceAmount("FIZO", SafeText(txtFizoParam.Value))
    If amountValue <> "" Then txtFizoPercent.Value = amountValue
    amountValue = mdlEnrollmentWorkflow.GetEnrollmentReferenceAmount("ACHIEVEMENT", SafeText(txtAchievementParam.Value))
    If amountValue <> "" Then txtAchievementAmount.Value = amountValue
    txtBankBik.Value = mdlEnrollmentWorkflow.GetEnrollmentReferenceAmount("BANK", SafeText(txtBankName.Value))
    If missingValues = "" Then
        lblReferenceAmountHint.Caption = ""
    Else
        lblReferenceAmountHint.Caption = t("enrollment.hint.reference_amount_missing", "Для выбранного значения не указан {amount} в справочнике EnrollmentReferenceData (столбец Amount).")
        lblReferenceAmountHint.Caption = Replace$(lblReferenceAmountHint.Caption, "{amount}", missingValues)
    End If
End Sub

Private Sub UpdateAutomaticTariffAllowance()
    Dim tariffCode As String
    Dim isAutomaticAllowance As Boolean

    tariffCode = mdlEnrollmentWorkflow.GetEnrollmentReferenceCodeOrDisplay("TARIFF_RANK", SafeText(txtEmployeeTariff.Value))
    If IsNumeric(tariffCode) Then isAutomaticAllowance = CLng(tariffCode) >= 1 And CLng(tariffCode) <= 4
    chkStdTariff.Value = isAutomaticAllowance
    If isAutomaticAllowance Then
        lblTariffAllowanceState.Caption = "1–4 тариф: надбавка назначается автоматически"
    Else
        lblTariffAllowanceState.Caption = "1–4 тариф: для выбранного разряда не применяется"
    End If
End Sub

Private Function AddLabelToPage(ByVal pageHost As Object, ByVal captionText As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal labelWidth As Single) As Object
    Dim lbl As Object

    Set lbl = pageHost.Controls.Add("Forms.Label.1", "lbl_hint_" & CStr(pageHost.Controls.Count + 1), True)
    lbl.Caption = captionText
    lbl.Left = leftPos
    lbl.Top = topPos
    lbl.Width = labelWidth
    lbl.Height = 14
    lbl.BackStyle = fmBackStyleTransparent
    lbl.Font.Name = "Times New Roman"
    lbl.Font.Size = 8
    Set AddLabelToPage = lbl
End Function

Private Sub cboEmployeeRankDynamic_Change()
    UpdateReferenceSalaryPreview
End Sub

Private Sub cboEmployeeTariffDynamic_Change()
    UpdateReferenceSalaryPreview
End Sub

Private Sub cboClassDynamic_Change()
    UpdateReferenceSalaryPreview
End Sub

Private Sub cboFizoDynamic_Change()
    UpdateReferenceSalaryPreview
End Sub

Private Sub cboBankDynamic_Change()
    UpdateReferenceSalaryPreview
End Sub

Private Sub cboSecrecyDynamic_Change()
    UpdateReferenceSalaryPreview
End Sub
Private Function AddPageTextBoxT(ByVal pageHost As Object, ByVal localizationKey As String, ByVal fallbackText As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal textWidth As Single, Optional ByVal textHeight As Single = 18, Optional ByVal isMultiline As Boolean = False, Optional ByVal isReadOnly As Boolean = False) As Object
    Set AddPageTextBoxT = AddPageTextBox(pageHost, t(localizationKey, fallbackText), leftPos, topPos, textWidth, textHeight, isMultiline, isReadOnly)
End Function

Private Function AddPageCheckBoxT(ByVal pageHost As Object, ByVal localizationKey As String, ByVal fallbackText As String, ByVal leftPos As Single, ByVal topPos As Single) As Object
    Set AddPageCheckBoxT = AddPageCheckBox(pageHost, t(localizationKey, fallbackText), leftPos, topPos)
End Function

Private Function AddPageTextBox(ByVal pageHost As Object, ByVal captionText As String, ByVal leftPos As Single, ByVal topPos As Single, ByVal textWidth As Single, Optional ByVal textHeight As Single = 18, Optional ByVal isMultiline As Boolean = False, Optional ByVal isReadOnly As Boolean = False) As Object
    Dim lbl As Object
    Dim txt As Object
    Dim safeName As String

    safeName = Replace$(Replace$(Replace$(captionText, " ", "_"), "%", "pct"), "/", "_")

    Set lbl = pageHost.Controls.Add("Forms.Label.1", "lbl_" & safeName & "_" & CStr(pageHost.Controls.Count + 1), True)
    With lbl
        .Caption = captionText
        .Left = leftPos
        .Top = topPos
        .Width = textWidth
        .Height = 14
        .BackStyle = fmBackStyleTransparent
        .Font.Name = "Times New Roman"
        .Font.Size = 9
    End With

    Set txt = pageHost.Controls.Add("Forms.TextBox.1", "txt_" & safeName & "_" & CStr(pageHost.Controls.Count + 1), True)
    With txt
        .Left = leftPos
        .Top = topPos + 15
        .Width = textWidth
        .Height = textHeight
        .Font.Name = "Times New Roman"
        .Font.Size = 10
        .MultiLine = isMultiline
        .EnterKeyBehavior = isMultiline
        .WordWrap = isMultiline
        .Locked = isReadOnly
        If isReadOnly Then
            .BackColor = RGB(242, 242, 242)
        Else
            .BackColor = RGB(255, 255, 255)
        End If
    End With

    Set AddPageTextBox = txt
End Function

Private Function AddPageCheckBox(ByVal pageHost As Object, ByVal captionText As String, ByVal leftPos As Single, ByVal topPos As Single) As Object
    Dim chk As Object

    Set chk = pageHost.Controls.Add("Forms.CheckBox.1", "chk_" & CStr(pageHost.Controls.Count + 1), True)
    With chk
        .Caption = captionText
        .Left = leftPos
        .Top = topPos
        .Width = 150
        .Height = 18
        .Font.Name = "Times New Roman"
        .Font.Size = 10
    End With

    Set AddPageCheckBox = chk
End Function

Private Sub AddSearchResult(ByVal wsStaff As Worksheet, ByVal rowNum As Long, ByVal listRow As Long)
    lstResults.AddItem Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colLichniyNomer_Global).Value))
    lstResults.List(listRow, RESULT_COL_FIO) = Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colFIO_Global).Value))
    lstResults.List(listRow, RESULT_COL_RANK) = Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colZvanie_Global).Value))
    lstResults.List(listRow, RESULT_COL_POSITION) = Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colDolzhnost_Global).Value))
    lstResults.List(listRow, RESULT_COL_SECTION) = Trim$(CStr(wsStaff.Cells(rowNum, mdlHelper.colVoinskayaChast_Global).Value))
End Sub

Private Sub PushFormToBackend()
    mdlEnrollmentWorkflow.SetBackendValue "source_mode", currentSourceMode
    mdlEnrollmentWorkflow.SetBackendValue "fio", txtEmployeeFIO.Value
    mdlEnrollmentWorkflow.SetBackendValue "personal_number", txtEmployeeNumber.Value
    mdlEnrollmentWorkflow.SetBackendValue "table_number", txtEmployeeTableNumber.Value
    mdlEnrollmentWorkflow.SetBackendValue "rank", mdlEnrollmentWorkflow.GetEnrollmentReferenceCodeOrDisplay("RANK", txtEmployeeRank.Value)
    mdlEnrollmentWorkflow.SetBackendValue "service_category", txtEmployeeServiceCategory.Value
    mdlEnrollmentWorkflow.SetBackendValue "contract_kind", txtEmployeeServiceCategory.Value
    mdlEnrollmentWorkflow.SetBackendValue "contract_basis", txtEmployeeContractBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "vus", txtEmployeeVus.Value
    mdlEnrollmentWorkflow.SetBackendValue "position", txtEmployeePosition.Value
    mdlEnrollmentWorkflow.SetBackendValue "section", txtEmployeeSection.Value
    mdlEnrollmentWorkflow.SetBackendValue "military_unit", txtEmployeeSection.Value
    mdlEnrollmentWorkflow.SetBackendValue "tariff_rank", txtEmployeeTariff.Value
    mdlEnrollmentWorkflow.SetBackendValue "position_salary", txtEmployeePositionSalary.Value
    mdlEnrollmentWorkflow.SetBackendValue "rank_salary", txtEmployeeRankSalary.Value

    mdlEnrollmentWorkflow.SetBackendValue "order_draft_id", txtOrderDraftId.Value
    mdlEnrollmentWorkflow.SetBackendValue "order_date", txtOrderDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "order_number", txtOrderNumber.Value
    mdlEnrollmentWorkflow.SetBackendValue "order_issuer", txtOrderIssuer.Value
    mdlEnrollmentWorkflow.SetBackendValue "arrival_details_enabled", CheckValue(chkArrivalDetails.Value)
    If chkArrivalDetails.Value Then
        mdlEnrollmentWorkflow.SetBackendValue "arrival_source", txtArrivalSource.Value
        mdlEnrollmentWorkflow.SetBackendValue "prescription_number", txtPrescriptionNumber.Value
        mdlEnrollmentWorkflow.SetBackendValue "prescription_date", txtPrescriptionDate.Value
        mdlEnrollmentWorkflow.SetBackendValue "assignment_info", txtAssignmentInfo.Value
    Else
        ClearBackendValues Array("arrival_source", "prescription_number", "prescription_date", "assignment_info")
    End If
    mdlEnrollmentWorkflow.SetBackendValue "report_details_enabled", CheckValue(chkReportDetails.Value)
    If chkReportDetails.Value Then
        mdlEnrollmentWorkflow.SetBackendValue "report_number", txtReportNumber.Value
        mdlEnrollmentWorkflow.SetBackendValue "report_date", txtReportDate.Value
        mdlEnrollmentWorkflow.SetBackendValue "report_info", txtReportInfo.Value
    Else
        ClearBackendValues Array("report_number", "report_date", "report_info")
    End If
    mdlEnrollmentWorkflow.SetBackendValue "accept_date", txtAcceptDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "enroll_date", txtEnrollDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "duty_start_date", txtDutyStartDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "manual_start_date", txtManualStart.Value
    mdlEnrollmentWorkflow.SetBackendValue "standard_start_date", txtStandardStart.Value
    mdlEnrollmentWorkflow.SetBackendValue "preferential_start_date", txtPreferentialStart.Value
    mdlEnrollmentWorkflow.SetBackendValue "basis_section1", txtBasisSection1.Value
    mdlEnrollmentWorkflow.SetBackendValue "basis_section2", txtBasisSection2.Value
    ClearBackendValues Array("preferential_basis", "std_duty_basis", "std_special_basis", "std_tariff_basis")

    mdlEnrollmentWorkflow.SetBackendValue "preferential_enabled", CheckValue(chkPreferential.Value)
    mdlEnrollmentWorkflow.SetBackendValue "preferential_coeff", txtPreferentialCoeff.Value
    mdlEnrollmentWorkflow.SetBackendValue "std_duty_enabled", CheckValue(chkStdDuty.Value)
    mdlEnrollmentWorkflow.SetBackendValue "std_duty_percent", txtStdDutyPercent.Value
    mdlEnrollmentWorkflow.SetBackendValue "std_special_enabled", CheckValue(chkStdSpecial.Value)
    mdlEnrollmentWorkflow.SetBackendValue "std_special_percent", txtStdSpecialPercent.Value
    UpdateAutomaticTariffAllowance
    mdlEnrollmentWorkflow.SetBackendValue "std_tariff_enabled", CheckValue(chkStdTariff.Value)
    mdlEnrollmentWorkflow.SetBackendValue "std_tariff_percent", txtStdTariffPercent.Value
    mdlEnrollmentWorkflow.SetBackendValue "std_contract430_enabled", CheckValue(chkStdContract430.Value)
    mdlEnrollmentWorkflow.SetBackendValue "std_contract430_percent", txtStdContract430Percent.Value
    mdlEnrollmentWorkflow.SetBackendValue "premium_enabled", CheckValue(chkPremium.Value)
    mdlEnrollmentWorkflow.SetBackendValue "premium_percent", txtPremiumPercent.Value
    mdlEnrollmentWorkflow.SetBackendValue "premium_start", txtPremiumStart.Value
    mdlEnrollmentWorkflow.SetBackendValue "premium_end", txtPremiumEnd.Value
    mdlEnrollmentWorkflow.SetBackendValue "premium_basis", txtPremiumBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "class_param", txtClassParam.Value
    mdlEnrollmentWorkflow.SetBackendValue "class_enabled", CheckValue(chkClass.Value)
    mdlEnrollmentWorkflow.SetBackendValue "class_percent", txtClassPercent.Value
    mdlEnrollmentWorkflow.SetBackendValue "class_basis", txtClassBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "fizo_param", txtFizoParam.Value
    mdlEnrollmentWorkflow.SetBackendValue "fizo_enabled", CheckValue(chkFizo.Value)
    mdlEnrollmentWorkflow.SetBackendValue "fizo_percent", txtFizoPercent.Value
    mdlEnrollmentWorkflow.SetBackendValue "fizo_basis", txtFizoBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "secrecy_param", txtSecrecyParam.Value
    mdlEnrollmentWorkflow.SetBackendValue "secrecy_enabled", CheckValue(chkSecrecy.Value)
    mdlEnrollmentWorkflow.SetBackendValue "secrecy_percent", txtSecrecyPercent.Value
    mdlEnrollmentWorkflow.SetBackendValue "secrecy_basis", txtSecrecyBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "achievement_param", txtAchievementParam.Value
    mdlEnrollmentWorkflow.SetBackendValue "achievement_enabled", CheckValue(chkAchievement.Value)
    mdlEnrollmentWorkflow.SetBackendValue "achievement_amount", txtAchievementAmount.Value
    mdlEnrollmentWorkflow.SetBackendValue "achievement_basis", txtAchievementBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "achievement_award_date", txtAchievementAwardDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "achievement_document_reference", txtAchievementDocumentReference.Value
    mdlEnrollmentWorkflow.SetBackendValue "std_contract430_basis", txtStdContract430Basis.Value
    PushExtraPaymentsToBackend

    mdlEnrollmentWorkflow.SetBackendValue "lift_enabled", CheckValue(chkLift.Value)
    mdlEnrollmentWorkflow.SetBackendValue "lift_amount", txtLiftAmount.Value
    mdlEnrollmentWorkflow.SetBackendValue "lift_date", txtLiftDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "lift_basis", txtLiftBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "per_diem_enabled", CheckValue(chkPerDiem.Value)
    mdlEnrollmentWorkflow.SetBackendValue "per_diem_days", txtPerDiemDays.Value
    mdlEnrollmentWorkflow.SetBackendValue "per_diem_amount", txtPerDiemAmount.Value
    mdlEnrollmentWorkflow.SetBackendValue "per_diem_date", txtPerDiemDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "per_diem_basis", txtPerDiemBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "edv_enabled", CheckValue(chkEdv.Value)
    mdlEnrollmentWorkflow.SetBackendValue "edv_amount", txtEdvAmount.Value
    mdlEnrollmentWorkflow.SetBackendValue "edv_date", txtEdvDate.Value
    mdlEnrollmentWorkflow.SetBackendValue "edv_basis", txtEdvBasis.Value
    mdlEnrollmentWorkflow.SetBackendValue "personal_details_enabled", CheckValue(chkPersonalDetails.Value)
    If chkPersonalDetails.Value Then
        mdlEnrollmentWorkflow.SetBackendValue "birth_date", txtBirthDate.Value
        mdlEnrollmentWorkflow.SetBackendValue "birth_place", txtBirthPlace.Value
        mdlEnrollmentWorkflow.SetBackendValue "citizenship", txtCitizenship.Value
        mdlEnrollmentWorkflow.SetBackendValue "inn", txtInn.Value
        mdlEnrollmentWorkflow.SetBackendValue "snils", txtSnils.Value
        mdlEnrollmentWorkflow.SetBackendValue "passport_series", txtPassportSeries.Value
        mdlEnrollmentWorkflow.SetBackendValue "passport_number", txtPassportNumber.Value
        mdlEnrollmentWorkflow.SetBackendValue "passport_issuer", txtPassportIssuer.Value
        mdlEnrollmentWorkflow.SetBackendValue "passport_issue_date", txtPassportIssueDate.Value
        mdlEnrollmentWorkflow.SetBackendValue "passport_code", txtPassportCode.Value
    Else
        ClearBackendValues Array("birth_date", "birth_place", "citizenship", "inn", "snils", "passport_series", "passport_number", "passport_issuer", "passport_issue_date", "passport_code")
    End If
    mdlEnrollmentWorkflow.SetBackendValue "bank_details_enabled", CheckValue(chkBankDetails.Value)
    If chkBankDetails.Value Then
        mdlEnrollmentWorkflow.SetBackendValue "bank_account", txtBankAccount.Value
        mdlEnrollmentWorkflow.SetBackendValue "bank_name", txtBankName.Value
        mdlEnrollmentWorkflow.SetBackendValue "bank_bik", txtBankBik.Value
        mdlEnrollmentWorkflow.SetBackendValue "requisites_note", txtRequisitesNote.Value
    Else
        ClearBackendValues Array("bank_account", "bank_name", "bank_bik", "requisites_note")
    End If
End Sub

Private Sub ClearBackendValues(ByVal fieldKeys As Variant)
    Dim item As Variant

    For Each item In fieldKeys
        mdlEnrollmentWorkflow.SetBackendValue CStr(item), ""
    Next item
End Sub

Private Function CheckValue(ByVal rawValue As Variant) As String
    If CBool(rawValue) Then
        CheckValue = "YES"
    Else
        CheckValue = "NO"
    End If
End Function

Private Sub PushExtraPaymentsToBackend()
    Dim i As Long

    For i = 1 To 4
        mdlEnrollmentWorkflow.SetBackendValue ExtraMonthlyKey(i, "name"), txtExtraMonthlyName(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraMonthlyKey(i, "param"), txtExtraMonthlyParam(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraMonthlyKey(i, "amount"), txtExtraMonthlyAmount(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraMonthlyKey(i, "start"), txtExtraMonthlyStart(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraMonthlyKey(i, "basis"), txtExtraMonthlyBasis(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraMonthlyKey(i, "enabled"), CheckValue(chkExtraMonthly(i).Value)
    Next i

    For i = 1 To 3
        mdlEnrollmentWorkflow.SetBackendValue ExtraOneTimeKey(i, "name"), txtExtraOneTimeName(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraOneTimeKey(i, "amount"), txtExtraOneTimeAmount(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraOneTimeKey(i, "date"), txtExtraOneTimeDate(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraOneTimeKey(i, "basis"), txtExtraOneTimeBasis(i).Value
        mdlEnrollmentWorkflow.SetBackendValue ExtraOneTimeKey(i, "enabled"), CheckValue(chkExtraOneTime(i).Value)
    Next i
End Sub

Private Sub ReloadExtraPaymentsFromBackend()
    Dim i As Long

    For i = 1 To 4
        txtExtraMonthlyName(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraMonthlyKey(i, "name")))
        txtExtraMonthlyParam(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraMonthlyKey(i, "param")))
        txtExtraMonthlyAmount(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraMonthlyKey(i, "amount")))
        txtExtraMonthlyStart(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraMonthlyKey(i, "start")))
        txtExtraMonthlyBasis(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraMonthlyKey(i, "basis")))
        chkExtraMonthly(i).Value = BackendYesNo(ExtraMonthlyKey(i, "enabled"))
    Next i

    For i = 1 To 3
        txtExtraOneTimeName(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraOneTimeKey(i, "name")))
        txtExtraOneTimeAmount(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraOneTimeKey(i, "amount")))
        txtExtraOneTimeDate(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraOneTimeKey(i, "date")))
        txtExtraOneTimeBasis(i).Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue(ExtraOneTimeKey(i, "basis")))
        chkExtraOneTime(i).Value = BackendYesNo(ExtraOneTimeKey(i, "enabled"))
    Next i
End Sub

Private Function ExtraMonthlyKey(ByVal index As Long, ByVal fieldName As String) As String
    ExtraMonthlyKey = "extra_monthly" & CStr(index) & "_" & fieldName
End Function

Private Function ExtraOneTimeKey(ByVal index As Long, ByVal fieldName As String) As String
    ExtraOneTimeKey = "extra_one_time" & CStr(index) & "_" & fieldName
End Function

Public Sub ReloadFromBackend()
    currentSourceMode = SafeText(mdlEnrollmentWorkflow.GetBackendValue("source_mode"))
    If currentSourceMode = "" Then currentSourceMode = "manual"

    txtEmployeeFIO.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("fio"))
    txtEmployeeNumber.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("personal_number"))
    txtEmployeeTableNumber.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("table_number"))
    txtEmployeeRank.Value = mdlEnrollmentWorkflow.GetEnrollmentReferenceDisplayNameOrCode("RANK", SafeText(mdlEnrollmentWorkflow.GetBackendValue("rank")))
    txtEmployeeServiceCategory.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("service_category"))
    txtEmployeeContractBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("contract_basis"))
    txtEmployeeVus.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("vus"))
    txtEmployeePosition.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("position"))
    txtEmployeeSection.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("section"))
    txtEmployeeTariff.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("tariff_rank"))
    txtEmployeePositionSalary.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("position_salary"))
    txtEmployeeRankSalary.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("rank_salary"))
    UpdateReferenceSalaryPreview

    txtOrderDraftId.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("order_draft_id"))
    txtOrderDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("order_date"))
    txtOrderNumber.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("order_number"))
    txtOrderIssuer.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("order_issuer"))
    chkArrivalDetails.Value = BackendYesNo("arrival_details_enabled")
    txtArrivalSource.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("arrival_source"))
    txtPrescriptionNumber.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("prescription_number"))
    txtPrescriptionDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("prescription_date"))
    chkReportDetails.Value = BackendYesNo("report_details_enabled")
    txtReportNumber.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("report_number"))
    txtReportDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("report_date"))
    txtReportInfo.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("report_info"))
    txtAssignmentInfo.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("assignment_info"))
    chkArrivalDetails.Value = BackendYesNo("arrival_details_enabled") Or SafeText(txtArrivalSource.Value) <> "" Or _
        SafeText(txtPrescriptionNumber.Value) <> "" Or SafeText(txtPrescriptionDate.Value) <> "" Or SafeText(txtAssignmentInfo.Value) <> ""
    chkReportDetails.Value = BackendYesNo("report_details_enabled") Or SafeText(txtReportNumber.Value) <> "" Or _
        SafeText(txtReportDate.Value) <> "" Or SafeText(txtReportInfo.Value) <> ""
    txtAcceptDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("accept_date"))
    txtEnrollDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("enroll_date"))
    txtDutyStartDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("duty_start_date"))
    txtManualStart.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("manual_start_date"))
    txtStandardStart.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("standard_start_date"))
    txtPreferentialStart.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preferential_start_date"))
    txtBasisSection1.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("basis_section1"))
    txtBasisSection2.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("basis_section2"))

    chkPreferential.Value = BackendYesNo("preferential_enabled")
    txtPreferentialCoeff.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preferential_coeff"))
    chkStdDuty.Value = BackendYesNo("std_duty_enabled")
    txtStdDutyPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("std_duty_percent"))
    chkStdSpecial.Value = BackendYesNo("std_special_enabled")
    txtStdSpecialPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("std_special_percent"))
    chkStdTariff.Value = BackendYesNo("std_tariff_enabled")
    txtStdTariffPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("std_tariff_percent"))
    chkStdContract430.Value = BackendYesNo("std_contract430_enabled")
    txtStdContract430Percent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("std_contract430_percent"))
    chkPremium.Value = BackendYesNo("premium_enabled")
    txtPremiumPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("premium_percent"))
    txtPremiumStart.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("premium_start"))
    txtPremiumEnd.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("premium_end"))
    txtPremiumBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("premium_basis"))
    txtClassParam.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("class_param"))
    chkClass.Value = BackendYesNo("class_enabled")
    txtClassPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("class_percent"))
    txtClassBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("class_basis"))
    txtFizoParam.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("fizo_param"))
    chkFizo.Value = BackendYesNo("fizo_enabled")
    txtFizoPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("fizo_percent"))
    txtFizoBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("fizo_basis"))
    txtSecrecyParam.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("secrecy_param"))
    chkSecrecy.Value = BackendYesNo("secrecy_enabled")
    txtSecrecyPercent.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("secrecy_percent"))
    txtSecrecyBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("secrecy_basis"))
    txtAchievementParam.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("achievement_param"))
    chkAchievement.Value = BackendYesNo("achievement_enabled")
    txtAchievementAmount.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("achievement_amount"))
    txtAchievementBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("achievement_basis"))
    txtAchievementAwardDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("achievement_award_date"))
    txtAchievementDocumentReference.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("achievement_document_reference"))
    txtStdContract430Basis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("std_contract430_basis"))
    ReloadExtraPaymentsFromBackend

    chkLift.Value = BackendYesNo("lift_enabled")
    txtLiftAmount.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("lift_amount"))
    txtLiftDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("lift_date"))
    txtLiftBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("lift_basis"))
    chkPerDiem.Value = BackendYesNo("per_diem_enabled")
    txtPerDiemDays.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("per_diem_days"))
    txtPerDiemAmount.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("per_diem_amount"))
    txtPerDiemDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("per_diem_date"))
    txtPerDiemBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("per_diem_basis"))
    chkEdv.Value = BackendYesNo("edv_enabled")
    txtEdvAmount.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("edv_amount"))
    txtEdvDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("edv_date"))
    txtEdvBasis.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("edv_basis"))
    txtBirthDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("birth_date"))
    txtBirthPlace.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("birth_place"))
    txtCitizenship.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("citizenship"))
    txtInn.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("inn"))
    txtSnils.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("snils"))
    txtPassportSeries.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("passport_series"))
    txtPassportNumber.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("passport_number"))
    txtPassportIssuer.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("passport_issuer"))
    txtPassportIssueDate.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("passport_issue_date"))
    txtPassportCode.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("passport_code"))
    chkPersonalDetails.Value = BackendYesNo("personal_details_enabled") Or SafeText(txtBirthDate.Value) <> "" Or _
        SafeText(txtBirthPlace.Value) <> "" Or SafeText(txtCitizenship.Value) <> "" Or SafeText(txtInn.Value) <> "" Or _
        SafeText(txtSnils.Value) <> "" Or SafeText(txtPassportSeries.Value) <> "" Or SafeText(txtPassportNumber.Value) <> "" Or _
        SafeText(txtPassportIssuer.Value) <> "" Or SafeText(txtPassportIssueDate.Value) <> "" Or SafeText(txtPassportCode.Value) <> ""
    txtBankAccount.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("bank_account"))
    txtBankName.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("bank_name"))
    txtBankBik.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("bank_bik"))
    chkBankDetails.Value = BackendYesNo("bank_details_enabled") Or SafeText(txtBankAccount.Value) <> "" Or _
        SafeText(txtBankName.Value) <> "" Or SafeText(txtBankBik.Value) <> ""
    txtRequisitesNote.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("requisites_note"))

    txtPreviewStatus.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_status"))
    txtPreviewReady.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_word_ready"))
    txtPreviewIssues.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_issues"))
    txtPreviewStandard.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_standard"))
    txtPreviewPersonal.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_personal"))
    txtPreviewSection1.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_section1"))
    txtPreviewSection2.Value = SafeText(mdlEnrollmentWorkflow.GetBackendValue("preview_section2"))
End Sub

Private Function BackendYesNo(ByVal fieldKey As String) As Boolean
    BackendYesNo = (UCase$(SafeText(mdlEnrollmentWorkflow.GetBackendValue(fieldKey))) = "YES")
End Function

Private Function SafeText(ByVal rawValue As Variant) As String
    If IsError(rawValue) Then Exit Function
    If IsNull(rawValue) Then Exit Function
    SafeText = Trim$(CStr(rawValue))
End Function
