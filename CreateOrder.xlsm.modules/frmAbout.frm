VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAbout 
   Caption         =   "О программе"
   ClientHeight    =   7830
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7260
   OleObjectBlob   =   "frmAbout.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


' ===============================================================================
' @author Кержаев Евгений, ФКУ "95 ФЭС" МО РФ
' @description Код формы "О программе" (Версия с точными именами контролов)
' ===============================================================================
Option Explicit

Private mMonitorCenteredOnActivate As Boolean

Private bIgnoreChange As Boolean



Private Sub lblPhone_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Call modActivation.AdminGeneratePersonalKeyUI
End Sub

Private Sub UserForm_Initialize()
    ' Инициализация данных о программе
    Me.Caption = t("form.about.title", "О программе")
    lblProductName.Caption = modActivation.GetProductNameText()
    lblVersion.Caption = t("form.about.version_prefix", "Версия: ") & modActivation.PRODUCT_VERSION
    lblAuthor.Caption = t("form.about.author_prefix", "Автор: ") & modActivation.GetProductAuthorText()
    lblEmail.Caption = "E-mail: " & modActivation.PRODUCT_EMAIL
    lblPhone.Caption = t("form.about.phone_prefix", "Телефон: ") & modActivation.PRODUCT_PHONE
    lblCompany.Caption = t("form.about.company_prefix", "Организация: ") & modActivation.GetProductCompanyText()
    btnOpenSite.Visible = False
    btnExportRequest.Visible = True
    btnImportResponse.Visible = True
    btnLicenseStatus.Visible = True
    btnExportRequest.Caption = t("form.about.button.export_request", "Подготовить запрос")
    btnImportResponse.Caption = t("form.about.button.import_response", "Загрузить лицензию")
    btnLicenseStatus.Caption = t("form.about.button.license_status", "Состояние лицензии")
    btnActivate.Caption = t("form.about.button.activate", "Активировать")
    Label12.Caption = t("form.about.label.license_key", "Лицензионный ключ")
    Label13.Caption = t("form.about.label.hwid_hint", "Дважды кликните по коду оборудования для копирования")
    ' Выводим HWID компьютера в текстовое поле
    Me.txtHWID.Text = modActivation.GetHardwareID()
    
    ' Обновляем интерфейс
    UpdateLicenseStatusUI
    btnClose.Cancel = True
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

' ПАСХАЛКА: Двойной клик по автору открывает генератор корпоративного кода
Private Sub lblAuthor_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Call modActivation.AdminGenerateCorporateKeyUI
End Sub

' Кнопка активации
Private Sub btnActivate_Click()
    Dim key As String
    Dim activationMessage As String
    key = Trim(txtActivationCode.Text)
    
    If key = "" Then
        MsgBox t("form.about.message.enter_key", "Введите ключ активации."), _
               vbExclamation, t("license.caption.activation", "Активация")
        Exit Sub
    End If
    
    If modActivation.TryActivateLicenseCodeDetailed(key, activationMessage) Then
        MsgBox activationMessage, vbInformation, t("license.caption.activation", "Активация")
        UpdateLicenseStatusUI
        txtActivationCode.Text = ""
    Else
        MsgBox activationMessage, vbExclamation, t("license.caption.activation", "Активация")
    End If
End Sub

Private Sub btnExportRequest_Click()
    Call modActivation.ExportActivationRequestUI
    UpdateLicenseStatusUI
End Sub

Private Sub btnImportResponse_Click()
    Call modActivation.ImportActivationResponseUI
    UpdateLicenseStatusUI
End Sub

Private Sub btnLicenseStatus_Click()
    Call modActivation.ShowLicenseStatusUI
    UpdateLicenseStatusUI
End Sub

Private Sub btnOpenSite_Click()
    frmLicenseActions.Show vbModal
    UpdateLicenseStatusUI
End Sub

' =============================================
' Обновление интерфейса в зависимости от статуса
' =============================================
Private Sub UpdateLicenseStatusUI()
    Dim status As Integer
    status = modActivation.GetLicenseStatus()
    
    Select Case status
        Case 0 ' ПЕРСОНАЛЬНАЯ ЛИЦЕНЗИЯ (По ключу HWID)
            lblActivationStatus.Caption = t("form.about.status.personal", "СТАТУС: ПЕРСОНАЛЬНАЯ ЛИЦЕНЗИЯ")
            lblActivationStatus.ForeColor = RGB(0, 150, 0) ' Зеленый
            lblPremiumMessage.Caption = tf("form.about.message.personal_active", _
                                           "Лицензия надежно привязана к этому ПК." & vbCrLf & "Действует до: {date}", _
                                           "{date}", modActivation.GetLicenseExpiryDateStr())
            lblPremiumMessage.ForeColor = RGB(0, 100, 0)
            
            ' Скрываем поля, так как активация уже выполнена
            txtActivationCode.Visible = False
            btnActivate.Visible = False
            lblActivationHint.Visible = False
            btnExportRequest.Visible = True
            btnImportResponse.Visible = True
            btnLicenseStatus.Visible = True
            
        Case 3 ' КОРПОРАТИВНАЯ ЛИЦЕНЗИЯ (По коду без HWID)
            lblActivationStatus.Caption = t("form.about.status.corporate", "СТАТУС: КОРПОРАТИВНАЯ ЛИЦЕНЗИЯ")
            lblActivationStatus.ForeColor = RGB(0, 150, 0) ' Зеленый
            lblPremiumMessage.Caption = tf("form.about.message.corporate_active", _
                                           "На этом ПК активирован корпоративный код доступа." & vbCrLf & "Действует до: {date}", _
                                           "{date}", modActivation.GetLicenseExpiryDateStr())
            lblPremiumMessage.ForeColor = RGB(0, 100, 0)
            
            ' Скрываем поля
            txtActivationCode.Visible = False
            btnActivate.Visible = False
            lblActivationHint.Visible = False
            btnExportRequest.Visible = True
            btnImportResponse.Visible = True
            btnLicenseStatus.Visible = True
            
        Case 4 ' ПУБЛИЧНАЯ ВЕРСИЯ (Бесплатный период)
            lblActivationStatus.Caption = t("form.about.status.trial", "СТАТУС: ОЗНАКОМИТЕЛЬНЫЙ ПЕРИОД")
            lblActivationStatus.ForeColor = RGB(200, 100, 0) ' Оранжевый
            lblPremiumMessage.Caption = tf("form.about.message.trial_active", _
                                           "Ознакомительная версия активна до: {date}" & vbCrLf & "ВАШ КОД ОБОРУДОВАНИЯ: {hwid}" & vbCrLf & "Вы можете заранее активировать персональный или корпоративный код ниже.", _
                                           "{date}", modActivation.GetLicenseExpiryDateStr(), _
                                           "{hwid}", modActivation.GetHardwareID())
            lblPremiumMessage.ForeColor = RGB(100, 50, 0)
            
            ' ПОКАЗЫВАЕМ ПОЛЯ для заблаговременной активации!
            txtActivationCode.Visible = True
            btnActivate.Visible = True
            lblActivationHint.Visible = True
            lblActivationHint.Caption = modActivation.GetActivationHintText()
            btnExportRequest.Visible = True
            btnImportResponse.Visible = True
            btnLicenseStatus.Visible = True
            
        Case 2 ' ПЕРЕВОД ЧАСОВ НАЗАД
            lblActivationStatus.Caption = t("form.about.status.clock_rollback", "ОШИБКА: ОБНАРУЖЕН ПЕРЕВОД ЧАСОВ")
            lblActivationStatus.ForeColor = RGB(200, 0, 0) ' Красный
            lblPremiumMessage.Caption = tf("form.about.message.clock_rollback", _
                                           "Защитная блокировка." & vbCrLf & "КОД ОБОРУДОВАНИЯ: {hwid}" & vbCrLf & "Исправьте системную дату или примените новый код.", _
                                           "{hwid}", modActivation.GetHardwareID())
            lblPremiumMessage.ForeColor = RGB(200, 0, 0)
            
            txtActivationCode.Visible = True
            btnActivate.Visible = True
            lblActivationHint.Visible = True
            lblActivationHint.Caption = modActivation.GetActivationHintText()
            btnExportRequest.Visible = True
            btnImportResponse.Visible = True
            btnLicenseStatus.Visible = True
            
        Case Else ' ИСТЕКЛО ИЛИ НЕТ ЛИЦЕНЗИИ (1)
            lblActivationStatus.Caption = t("form.about.status.limited", "СТАТУС: ОГРАНИЧЕННАЯ ВЕРСИЯ")
            lblActivationStatus.ForeColor = RGB(200, 0, 0) ' Красный
            lblPremiumMessage.Caption = tf("form.about.message.limited", _
                                           "Ознакомительный период или срок действия лицензии завершен." & vbCrLf & "ВАШ КОД ОБОРУДОВАНИЯ: {hwid}" & vbCrLf & "Для продолжения работы введите новый персональный или корпоративный код.", _
                                           "{hwid}", modActivation.GetHardwareID())
            lblPremiumMessage.ForeColor = RGB(50, 50, 50)
            
            txtActivationCode.Visible = True
            btnActivate.Visible = True
            lblActivationHint.Visible = True
            lblActivationHint.Caption = modActivation.GetActivationHintText()
            btnExportRequest.Visible = True
            btnImportResponse.Visible = True
            btnLicenseStatus.Visible = True
            
    End Select
End Sub

' =============================================
' АВТОМАТИЧЕСКОЕ ФОРМАТИРОВАНИЕ КЛЮЧА
' =============================================
Private Sub txtActivationCode_Change()
    If bIgnoreChange Then Exit Sub
    Dim rawText As String, cleanText As String, formattedText As String
    Dim i As Integer
    
    bIgnoreChange = True
    rawText = UCase(Me.txtActivationCode.Text)
    cleanText = Replace(Replace(rawText, "-", ""), " ", "")
    
    If Len(cleanText) > 16 Then cleanText = Left(cleanText, 16)
    
    formattedText = ""
    For i = 1 To Len(cleanText)
        formattedText = formattedText & Mid(cleanText, i, 1)
        If (i Mod 4 = 0) And (i < 16) Then formattedText = formattedText & "-"
    Next i
    
    Me.txtActivationCode.Text = formattedText
    Me.txtActivationCode.SelStart = Len(formattedText)
    bIgnoreChange = False
End Sub

' Запрет кириллицы
Private Sub txtActivationCode_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Dim char As String
    char = UCase(ChrW(KeyAscii))
    If InStr("0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ", char) = 0 And KeyAscii <> 8 Then
        KeyAscii = 0
    Else
        If KeyAscii >= 97 And KeyAscii <= 122 Then KeyAscii = KeyAscii - 32
    End If
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

' ===============================================================================
' Обработчик двойного клика для быстрого копирования HWID
' ===============================================================================
Private Sub txtHWID_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim clipObj As Object
    
    ' Проверка на пустой или дефолтный HWID
    If Me.txtHWID.Text = "" Or Me.txtHWID.Text = "NODEFAULT" Then Exit Sub
    
    ' Используем позднее связывание (Late Binding) с DataObject для работы с буфером.
    ' GUID {1C3B4210-...} вызывает MSForms.DataObject без необходимости ставить галочки в References.
    On Error Resume Next
    Set clipObj = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    If Err.number = 0 Then
        clipObj.SetText Me.txtHWID.Text
        clipObj.PutInClipboard
        MsgBox tf("form.about.message.copy_success", _
                  "Ваш идентификатор оборудования ({hwid}) скопирован!" & vbCrLf & "Теперь вы можете отправить его администратору (Ctrl+V).", _
                  "{hwid}", Me.txtHWID.Text), _
               vbInformation, t("form.about.message.copy_success_title", "Буфер обмена")
    Else
        ' Фолбэк на случай непредвиденной ошибки создания объекта
        MsgBox t("form.about.message.copy_manual", "Пожалуйста, выделите код и нажмите Ctrl+C для копирования."), _
               vbInformation, t("form.about.message.copy_manual_title", "Ручное копирование")
    End If
    On Error GoTo 0
    
    ' Отменяем стандартное поведение двойного клика (чтобы текст не оставался выделенным целиком)
    Cancel = True
End Sub

