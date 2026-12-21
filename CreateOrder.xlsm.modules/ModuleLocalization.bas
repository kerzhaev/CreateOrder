Attribute VB_Name = "ModuleLocalization"
Option Explicit

Private Const DEFAULT_LANGUAGE_CODE As String = "ru"
Private Const LOCALIZATION_SHEET_NAME As String = "Localization"

Private localizationCache As Object
Private activeLanguageCode As String

Public Function t(ByVal key As String, Optional ByVal fallback As String = "") As String
    t = Translate(key, fallback)
End Function

Public Function tf(ByVal key As String, _
                   ByVal fallback As String, _
                   ParamArray replacements() As Variant) As String
    Dim resultText As String
    Dim i As Long

    resultText = Translate(key, fallback)

    If IsArray(replacements) Then
        For i = LBound(replacements) To UBound(replacements) Step 2
            If i + 1 <= UBound(replacements) Then
                resultText = Replace$(resultText, CStr(replacements(i)), CStr(replacements(i + 1)))
            End If
        Next i
    End If

    tf = resultText
End Function

Public Function Translate(ByVal key As String, Optional ByVal fallback As String = "") As String
    Dim normalizedKey As String
    Dim resolvedText As String

    normalizedKey = NormalizeLocalizationKey(key)
    If Len(normalizedKey) = 0 Then
        If Not IsLikelyBrokenLocalizationText(fallback) Then
            Translate = fallback
        Else
            Translate = key
        End If
        Exit Function
    End If

    EnsureLocalizationLoaded

    resolvedText = ResolveLocalizedText(GetAppLanguage(), normalizedKey)
    If Len(resolvedText) = 0 Then
        resolvedText = ResolveLocalizedText(DEFAULT_LANGUAGE_CODE, normalizedKey)
    End If
    If IsLikelyBrokenLocalizationText(resolvedText) Then
        resolvedText = vbNullString
    End If

    If Len(resolvedText) > 0 Then
        Translate = resolvedText
    ElseIf Len(fallback) > 0 And Not IsLikelyBrokenLocalizationText(fallback) Then
        Translate = fallback
    Else
        Translate = key
    End If
End Function

Public Function GetAppLanguage() As String
    If Len(activeLanguageCode) = 0 Then
        activeLanguageCode = DEFAULT_LANGUAGE_CODE
    End If

    GetAppLanguage = activeLanguageCode
End Function

Public Sub SetAppLanguage(ByVal languageCode As String)
    Dim normalizedLanguage As String

    normalizedLanguage = NormalizeLanguageCode(languageCode)
    If Len(normalizedLanguage) = 0 Then
        normalizedLanguage = DEFAULT_LANGUAGE_CODE
    End If

    activeLanguageCode = normalizedLanguage
End Sub

Public Sub ResetLocalizationCache()
    If Not localizationCache Is Nothing Then
        localizationCache.RemoveAll
        Set localizationCache = Nothing
    End If
End Sub

Public Function GetLocalizationStats() As String
    EnsureLocalizationLoaded

    GetLocalizationStats = "Localization entries: " & localizationCache.Count & vbCrLf & _
                           "Active language: " & GetAppLanguage() & vbCrLf & _
                           "Default language: " & DEFAULT_LANGUAGE_CODE
End Function

Private Function IsLikelyBrokenLocalizationText(ByVal value As String) As Boolean
    Dim sample As String

    sample = Trim$(value)
    If Len(sample) = 0 Then Exit Function

    IsLikelyBrokenLocalizationText = _
        InStr(1, sample, ChrW$(1087) & ChrW$(1111), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(208), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(209), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(65533), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(239), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(191), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(189), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(195), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(194), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(212), vbBinaryCompare) > 0 Or _
        InStr(1, sample, "????", vbBinaryCompare) > 0 Or _
        InStr(1, sample, String$(4, ChrW$(65533)), vbBinaryCompare) > 0 Or _
        InStr(1, sample, ChrW$(1074) & ChrW$(8222) & ChrW$(8211), vbBinaryCompare) > 0
End Function

Private Sub EnsureLocalizationLoaded()
    If localizationCache Is Nothing Then
        Set localizationCache = CreateObject("Scripting.Dictionary")
        localizationCache.CompareMode = vbTextCompare
        LoadBuiltInLocalization
        LoadCoreLocalizationSafe
        LoadLocalizationFromWorkbook
        LoadLegacyUiLocalizationSafe
        LoadEnrollmentLocalizationSafe
        LoadStageBUiLocalizationSafe
        LoadOperatorSurfaceLocalizationSafe
        LoadOperatorWorkflowV2LocalizationSafe
    End If

    If Len(activeLanguageCode) = 0 Then
        activeLanguageCode = DEFAULT_LANGUAGE_CODE
    End If
End Sub

Private Sub LoadBuiltInLocalization()
    AddTranslation "ru", "product.name", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "product.author", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "product.company", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ 95 пїЅпїЅпїЅ пїЅпїЅ пїЅпїЅ"
    AddTranslation "ru", "product.activation_hint", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ (пїЅпїЅпїЅпїЅпїЅпїЅ: XXXX-XXXX-XXXX-XXXX)"

    AddTranslation "ru", "common.ok", "пїЅпїЅ"
    AddTranslation "ru", "common.cancel", "пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "common.error", "пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "common.attention", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "common.status_found", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {count}"
    AddTranslation "ru", "common.status_none", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "common.status_enter_min_chars", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ 2 пїЅпїЅпїЅпїЅпїЅпїЅпїЅ..."

    AddTranslation "ru", "form.about.title", "пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.version_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.about.author_prefix", "пїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.about.phone_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.about.company_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.about.button.activate", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.button.license_service", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.button.export_request", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.button.import_response", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.button.license_status", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.label.license_key", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.label.hwid_hint", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.message.enter_key", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.about.message.copy_success", "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ ({hwid}) пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ!" & vbCrLf & "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ (Ctrl+V)."
    AddTranslation "ru", "form.about.message.copy_success_title", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.message.copy_manual", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ, пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ Ctrl+C пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.about.message.copy_manual_title", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.status.personal", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.status.corporate", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.status.trial", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.status.clock_rollback", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.status.limited", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.about.message.personal_active", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅ." & vbCrLf & "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ: {date}"
    AddTranslation "ru", "form.about.message.corporate_active", "пїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ." & vbCrLf & "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ: {date}"
    AddTranslation "ru", "form.about.message.trial_active", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ: {date}" & vbCrLf & "пїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {hwid}" & vbCrLf & "пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.about.message.clock_rollback", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ." & vbCrLf & "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {hwid}" & vbCrLf & "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ."
    AddTranslation "ru", "form.about.message.limited", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ." & vbCrLf & "пїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {hwid}" & vbCrLf & "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ."
    AddTranslation "ru", "form.license_actions.title", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.license_actions.description", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.license_actions.export", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.license_actions.import", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.license_actions.status", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.license_actions.close", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"

    AddTranslation "ru", "form.search_fio.title", "пїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.button.select", "пїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.button.add_period", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.button.edit_period", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.button.delete_period", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.button.close", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.frame.person", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ / пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.frame.current_periods", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.frame.add_period", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.label.period_start", "пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.label.period_end", "пїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.label.reason", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.status.selected", "пїЅпїЅпїЅпїЅпїЅпїЅ: {fio}"
    AddTranslation "ru", "form.search_fio.status.period_added", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.search_fio.status.period_updated", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.search_fio.status.period_deleted", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.search_fio.status.no_periods", "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.label.rank_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.search_fio.label.position_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.search_fio.label.unit_prefix", "пїЅпїЅпїЅпїЅпїЅ: "
    AddTranslation "ru", "form.search_fio.label.fio_missing", "пїЅпїЅпїЅ: пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.search_fio.message.employee_exists", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅ (пїЅпїЅпїЅпїЅпїЅпїЅ {row})."
    AddTranslation "ru", "form.search_fio.message.employee_added", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅ {row}."
    AddTranslation "ru", "form.search_fio.message.fill_period", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.search_fio.message.employee_not_selected", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ!"
    AddTranslation "ru", "form.search_fio.message.employee_not_found_in_dso", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅ. пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ."

    AddTranslation "ru", "form.select_employee.title", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.select_employee.button.select", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.select_employee.button.cancel", "пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "form.select_employee.label.fio_prefix", "пїЅпїЅпїЅ:"
    AddTranslation "ru", "form.select_employee.label.rank_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅ:"
    AddTranslation "ru", "form.select_employee.label.position_prefix", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ:"
    AddTranslation "ru", "form.select_employee.message.init_error", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ: {error}"
    AddTranslation "ru", "form.select_employee.message.staff_columns_error", "пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ. пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ 'пїЅпїЅпїЅпїЅ' пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ!"
    AddTranslation "ru", "form.select_employee.message.choose_from_list", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "form.select_employee.message.select_error", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {error}"
    AddTranslation "ru", "form.select_employee.message.search_error", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ: {error}"

    AddTranslation "ru", "license.caption.activation", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.caption.generator", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.caption.access_denied", "пїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.caption.required", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.caption.service", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.caption.state", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.caption.success", "пїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.status.personal_active", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.status.corporate_active", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.status.trial_active", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.status.clock_lock", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.status.inactive", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.details.header", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {status}"
    AddTranslation "ru", "license.details.status_code", "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {code}"
    AddTranslation "ru", "license.details.system_date", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {date}"
    AddTranslation "ru", "license.details.system_datetime", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {datetime}"
    AddTranslation "ru", "license.details.hwid", "HWID: {hwid}"
    AddTranslation "ru", "license.details.version", "пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {version}"
    AddTranslation "ru", "license.details.workbook_name", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {name}"
    AddTranslation "ru", "license.details.public_expiry", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ: {date}"
    AddTranslation "ru", "license.details.public_expiry_ignored", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ: {date} (пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ)"
    AddTranslation "ru", "license.details.last_run", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ: {date}"
    AddTranslation "ru", "license.details.last_run_none", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.details.stored_key_ok", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ: {type}, пїЅпїЅ {date}, пїЅпїЅпїЅпїЅпїЅ {mask}"
    AddTranslation "ru", "license.details.stored_key_bad", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ, пїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.details.stored_key_none", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ: пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.details.recommendation", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: {text}"
    AddTranslation "ru", "license.export.saved", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.export.choose_response", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.export.file_filter", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ (*.txt), *.txt"
    AddTranslation "ru", "license.export.file_cancelled", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.export.file_read_error", "пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.export.code_missing", "пїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.service.menu", "пїЅпїЅ - пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ" & vbCrLf & "пїЅпїЅпїЅ - пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ (пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ, пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ)" & vbCrLf & "пїЅпїЅпїЅпїЅпїЅпїЅ - пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.prompt.expired", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ." & vbCrLf & "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.admin.password_prompt", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ:"
    AddTranslation "ru", "license.admin.password_invalid", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ!"
    AddTranslation "ru", "license.admin.type_prompt", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ:" & vbCrLf & "P - пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ" & vbCrLf & "C - пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.admin.type_title", "пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.admin.type_unknown", "пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.admin.hwid_prompt", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ HWID пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ:" & vbCrLf & "(пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ, пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅ)"
    AddTranslation "ru", "license.admin.hwid_title", "пїЅпїЅпїЅпїЅ HWID"
    AddTranslation "ru", "license.admin.expiry_prompt", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ (пїЅпїЅ.пїЅпїЅ.пїЅпїЅпїЅпїЅ):"
    AddTranslation "ru", "license.admin.expiry_title", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.admin.expiry_invalid", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ! пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ.пїЅпїЅ.пїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.admin.generate_failed", "пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.admin.generate_success", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ:" & vbCrLf & vbCrLf & "{key}" & vbCrLf & vbCrLf & "пїЅпїЅпїЅ: {type}" & vbCrLf & "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ: {date}" & vbCrLf & vbCrLf & "(пїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ)"
    AddTranslation "ru", "license.error.invalid_format", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ. пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ XXXX-XXXX-XXXX-XXXX."
    AddTranslation "ru", "license.error.expired", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ {date}."
    AddTranslation "ru", "license.success.activated", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ. пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ {date}."
    AddTranslation "ru", "license.parse.type", "пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.parse.date", "пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ: пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.parse.hwid", "пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ HWID пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.parse.hwid_or_code", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅ пїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.parse.corporate_checksum", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ. пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.parse.generic", "пїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ. пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.recommendation.active", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ. пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.recommendation.trial", "пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.recommendation.clock_lock", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ. пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.recommendation.inactive", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅ пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ."
    AddTranslation "ru", "license.type.personal", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.type.corporate", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
    AddTranslation "ru", "license.type.unknown", "пїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅпїЅ"
End Sub

Private Sub LoadLocalizationFromWorkbook()
    On Error GoTo SafeExit

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim rowIndex As Long
    Dim colIndex As Long
    Dim languageCode As String
    Dim translationKey As String
    Dim translationValue As String

    Set ws = Nothing
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(LOCALIZATION_SHEET_NAME)
    On Error GoTo SafeExit
    If ws Is Nothing Then Exit Sub

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Or lastCol < 2 Then Exit Sub

    For rowIndex = 2 To lastRow
        translationKey = NormalizeLocalizationKey(CStr(ws.Cells(rowIndex, 1).Value))
        If Len(translationKey) > 0 Then
            For colIndex = 2 To lastCol
                languageCode = NormalizeLanguageCode(CStr(ws.Cells(1, colIndex).Value))
                translationValue = CStr(ws.Cells(rowIndex, colIndex).Value)
                If Len(languageCode) > 0 And Len(translationValue) > 0 Then
                    AddTranslation languageCode, translationKey, translationValue
                End If
            Next colIndex
        End If
    Next rowIndex

SafeExit:
End Sub

Private Function ResolveLocalizedText(ByVal languageCode As String, ByVal localizationKey As String) As String
    Dim cacheKey As String

    cacheKey = BuildLocalizationMapKey(languageCode, localizationKey)
    If localizationCache.Exists(cacheKey) Then
        ResolveLocalizedText = CStr(localizationCache(cacheKey))
    End If
End Function

Private Sub AddTranslation(ByVal languageCode As String, ByVal key As String, ByVal value As String)
    Dim normalizedLanguage As String
    Dim normalizedKey As String

    normalizedLanguage = NormalizeLanguageCode(languageCode)
    normalizedKey = NormalizeLocalizationKey(key)

    If Len(normalizedLanguage) = 0 Or Len(normalizedKey) = 0 Then Exit Sub
    If Len(Trim$(value)) > 0 And IsLikelyBrokenLocalizationText(value) Then Exit Sub

    localizationCache(BuildLocalizationMapKey(normalizedLanguage, normalizedKey)) = value
End Sub

Private Function NormalizeLocalizationKey(ByVal key As String) As String
    NormalizeLocalizationKey = LCase$(Trim$(key))
End Function

Private Function NormalizeLanguageCode(ByVal languageCode As String) As String
    NormalizeLanguageCode = LCase$(Trim$(languageCode))
End Function

Private Function BuildLocalizationMapKey(ByVal languageCode As String, ByVal key As String) As String
    BuildLocalizationMapKey = NormalizeLanguageCode(languageCode) & "|" & NormalizeLocalizationKey(key)
End Function

Private Sub LoadCoreLocalizationSafe()
    AddSafe "product.name", "1060, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1077, 1083, 1100, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1074"
    AddSafe "product.author", "1050, 1077, 1088, 1078, 1072, 1077, 1074, 32, 1045, 1074, 1075, 1077, 1085, 1080, 1081, 32, 1040, 1083, 1077, 1082, 1089, 1077, 1077, 1074, 1080, 1095"
    AddSafe "product.company", "1054, 1090, 1076, 1077, 1083, 1077, 1085, 1080, 1077, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103, 32, 57, 53, 32, 1060, 1069, 1057, 32, 1052, 1054, 32, 1056, 1060"
    AddSafe "product.activation_hint", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1082, 1086, 1076, 32, 40, 1092, 1086, 1088, 1084, 1072, 1090, 58, 32, 88, 88, 88, 88, 45, 88, 88, 88, 88, 45, 88, 88, 88, 88, 45, 88, 88, 88, 88, 41"
    AddSafe "common.ok", "1054, 1050"
    AddSafe "common.cancel", "1054, 1090, 1084, 1077, 1085, 1072"
    AddSafe "common.error", "1054, 1096, 1080, 1073, 1082, 1072"
    AddSafe "common.attention", "1042, 1085, 1080, 1084, 1072, 1085, 1080, 1077"
    AddSafe "form.about.title", "1054, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1077"
    AddSafe "form.about.version_prefix", "1042, 1077, 1088, 1089, 1080, 1103, 58, 32"
    AddSafe "form.about.author_prefix", "1040, 1074, 1090, 1086, 1088, 58, 32"
    AddSafe "form.about.phone_prefix", "1058, 1077, 1083, 1077, 1092, 1086, 1085, 58, 32"
    AddSafe "form.about.company_prefix", "1054, 1088, 1075, 1072, 1085, 1080, 1079, 1072, 1094, 1080, 1103, 58, 32"
    AddSafe "form.about.button.activate", "1040, 1082, 1090, 1080, 1074, 1080, 1088, 1086, 1074, 1072, 1090, 1100"
    AddSafe "form.about.button.license_service", "1060, 1072, 1081, 1083, 1099, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "form.about.button.export_request", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1079, 1072, 1087, 1088, 1086, 1089"
    AddSafe "form.about.button.import_response", "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1102"
    AddSafe "form.about.button.license_status", "1057, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "form.about.label.license_key", "1051, 1080, 1094, 1077, 1085, 1079, 1080, 1086, 1085, 1085, 1099, 1081, 32, 1082, 1083, 1102, 1095"
    AddSafe "form.about.label.hwid_hint", "1044, 1074, 1072, 1078, 1076, 1099, 32, 1082, 1083, 1080, 1082, 1085, 1080, 1090, 1077, 32, 1087, 1086, 32, 1082, 1086, 1076, 1091, 32, 1086, 1073, 1086, 1088, 1091, 1076, 1086, 1074, 1072, 1085, 1080, 1103, 32, 1076, 1083, 1103, 32, 1082, 1086, 1087, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103"
    AddSafe "form.about.message.enter_key", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1082, 1083, 1102, 1095, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1080, 46"
    AddSafe "form.about.message.copy_success", "1050, 1086, 1076, 32, 1086, 1073, 1086, 1088, 1091, 1076, 1086, 1074, 1072, 1085, 1080, 1103, 32, 40, 123, 104, 119, 105, 100, 125, 41, 32, 1089, 1082, 1086, 1087, 1080, 1088, 1086, 1074, 1072, 1085, 33, 32, 1058, 1077, 1087, 1077, 1088, 1100, 32, 1077, 1075, 1086, 32, 1084, 1086, 1078, 1085, 1086, 32, 1074, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1074, 32, 1075, 1077, 1085, 1077, 1088, 1072, 1090, 1086, 1088, 32, 40, 67, 116, 114, 108, 43, 86, 41, 46"
    AddSafe "form.about.message.copy_success_title", "1050, 1086, 1076, 32, 1089, 1082, 1086, 1087, 1080, 1088, 1086, 1074, 1072, 1085"
    AddSafe "form.about.message.copy_manual", "1055, 1086, 1078, 1072, 1083, 1091, 1081, 1089, 1090, 1072, 44, 32, 1074, 1099, 1076, 1077, 1083, 1080, 1090, 1077, 32, 1082, 1086, 1076, 32, 1080, 32, 1085, 1072, 1078, 1084, 1080, 1090, 1077, 32, 67, 116, 114, 108, 43, 67, 32, 1076, 1083, 1103, 32, 1082, 1086, 1087, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103, 46"
    AddSafe "form.about.message.copy_manual_title", "1056, 1091, 1095, 1085, 1086, 1077, 32, 1082, 1086, 1087, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "form.about.status.personal", "1057, 1058, 1040, 1058, 1059, 1057, 58, 32, 1055, 1045, 1056, 1057, 1054, 1053, 1040, 1051, 1068, 1053, 1040, 1071, 32, 1051, 1048, 1062, 1045, 1053, 1047, 1048, 1071"
    AddSafe "form.about.status.corporate", "1057, 1058, 1040, 1058, 1059, 1057, 58, 32, 1050, 1054, 1056, 1055, 1054, 1056, 1040, 1058, 1048, 1042, 1053, 1040, 1071, 32, 1051, 1048, 1062, 1045, 1053, 1047, 1048, 1071"
    AddSafe "form.about.status.trial", "1057, 1058, 1040, 1058, 1059, 1057, 58, 32, 1054, 1047, 1053, 1040, 1050, 1054, 1052, 1048, 1058, 1045, 1051, 1068, 1053, 1067, 1049, 32, 1055, 1045, 1056, 1048, 1054, 1044"
    AddSafe "form.about.status.clock_rollback", "1057, 1058, 1040, 1058, 1059, 1057, 58, 32, 1041, 1051, 1054, 1050, 1048, 1056, 1054, 1042, 1050, 1040, 32, 1055, 1054, 32, 1044, 1040, 1058, 1045"
    AddSafe "form.about.status.limited", "1057, 1058, 1040, 1058, 1059, 1057, 58, 32, 1054, 1043, 1056, 1040, 1053, 1048, 1063, 1045, 1053, 1053, 1067, 1049, 32, 1056, 1045, 1046, 1048, 1052"
    AddSafe "form.about.message.personal_active", "1051, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1085, 1072, 1076, 1077, 1078, 1085, 1086, 32, 1087, 1088, 1080, 1074, 1103, 1079, 1072, 1085, 1072, 32, 1082, 32, 1101, 1090, 1086, 1084, 1091, 32, 1055, 1050, 46, 32, 1044, 1077, 1081, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1076, 1086, 58, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "form.about.message.corporate_active", "1053, 1072, 32, 1101, 1090, 1086, 1084, 32, 1055, 1050, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1082, 1086, 1088, 1087, 1086, 1088, 1072, 1090, 1080, 1074, 1085, 1072, 1103, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 46, 32, 1044, 1077, 1081, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1076, 1086, 58, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "form.about.message.trial_active", "1054, 1079, 1085, 1072, 1082, 1086, 1084, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1076, 1086, 58, 32, 123, 100, 97, 116, 101, 125, 32, 1050, 1086, 1076, 32, 1086, 1073, 1086, 1088, 1091, 1076, 1086, 1074, 1072, 1085, 1080, 1103, 58, 32, 123, 104, 119, 105, 100, 125, 32, 1044, 1083, 1103, 32, 1087, 1088, 1086, 1076, 1083, 1077, 1085, 1080, 1103, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1100, 1090, 1077, 32, 1079, 1072, 1087, 1088, 1086, 1089, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1080, 46"
    AddSafe "form.about.message.clock_rollback", "1051, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1079, 1072, 1073, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1072, 1085, 1072, 46, 32, 1050, 1086, 1076, 32, 1086, 1073, 1086, 1088, 1091, 1076, 1086, 1074, 1072, 1085, 1080, 1103, 58, 32, 123, 104, 119, 105, 100, 125, 32, 1054, 1073, 1085, 1072, 1088, 1091, 1078, 1077, 1085, 1086, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1077, 32, 1089, 1080, 1089, 1090, 1077, 1084, 1085, 1086, 1081, 32, 1076, 1072, 1090, 1099, 32, 1085, 1072, 1079, 1072, 1076, 46"
    AddSafe "form.about.message.limited", "1054, 1079, 1085, 1072, 1082, 1086, 1084, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1080, 1083, 1080, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1085, 1077, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 46, 32, 1050, 1086, 1076, 32, 1086, 1073, 1086, 1088, 1091, 1076, 1086, 1074, 1072, 1085, 1080, 1103, 58, 32, 123, 104, 119, 105, 100, 125, 32, 1044, 1083, 1103, 32, 1087, 1088, 1086, 1076, 1086, 1083, 1078, 1077, 1085, 1080, 1103, 32, 1088, 1072, 1073, 1086, 1090, 1099, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1077, 32, 1092, 1072, 1081, 1083, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 46"
    AddSafe "form.license_actions.title", "1060, 1072, 1081, 1083, 1099, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "form.license_actions.description", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1085, 1091, 1078, 1085, 1086, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1077, 32, 1076, 1083, 1103, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 46"
    AddSafe "form.license_actions.export", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1079, 1072, 1087, 1088, 1086, 1089"
    AddSafe "form.license_actions.import", "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1102"
    AddSafe "form.license_actions.status", "1057, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "form.license_actions.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "license.caption.activation", "1040, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1103"
    AddSafe "license.caption.generator", "1043, 1077, 1085, 1077, 1088, 1072, 1090, 1086, 1088, 32, 1082, 1083, 1102, 1095, 1077, 1081"
    AddSafe "license.caption.access_denied", "1054, 1090, 1082, 1072, 1079, 32, 1074, 32, 1076, 1086, 1089, 1090, 1091, 1087, 1077"
    AddSafe "license.caption.required", "1058, 1088, 1077, 1073, 1091, 1077, 1090, 1089, 1103, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1103"
    AddSafe "license.caption.service", "1057, 1077, 1088, 1074, 1080, 1089, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "license.caption.state", "1057, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "license.caption.success", "1059, 1089, 1087, 1077, 1093"
    AddSafe "license.status.personal_active", "1055, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1100, 1085, 1072, 1103, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1072, 1082, 1090, 1080, 1074, 1085, 1072"
    AddSafe "license.status.corporate_active", "1050, 1086, 1088, 1087, 1086, 1088, 1072, 1090, 1080, 1074, 1085, 1072, 1103, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1072, 1082, 1090, 1080, 1074, 1085, 1072"
    AddSafe "license.status.trial_active", "1054, 1079, 1085, 1072, 1082, 1086, 1084, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1072, 1082, 1090, 1080, 1074, 1077, 1085"
    AddSafe "license.status.clock_lock", "1047, 1072, 1097, 1080, 1090, 1085, 1072, 1103, 32, 1073, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1082, 1072, 32, 1087, 1086, 32, 1076, 1072, 1090, 1077"
    AddSafe "license.status.inactive", "1051, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1085, 1077, 32, 1072, 1082, 1090, 1080, 1074, 1085, 1072"
End Sub

Private Sub LoadLegacyUiLocalizationSafe()
    AddSafe "form.search_fio.title", "1055, 1086, 1080, 1089, 1082, 32, 1080, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1099, 32, 1057, 1042, 1054"
    AddSafe "form.search_fio.button.select", "1042, 1099, 1073, 1086, 1088"
    AddSafe "form.search_fio.button.add_period", "1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1080, 1086, 1076"
    AddSafe "form.search_fio.button.edit_period", "1056, 1077, 1076, 1072, 1082, 1090, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1077, 1088, 1080, 1086, 1076"
    AddSafe "form.search_fio.button.delete_period", "1059, 1076, 1072, 1083, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1080, 1086, 1076"
    AddSafe "form.search_fio.button.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "form.search_fio.frame.person", "1044, 1072, 1085, 1085, 1099, 1077, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1077, 1075, 1086, 32, 47, 32, 1080, 1085, 1092, 1086, 1088, 1084, 1072, 1094, 1080, 1103"
    AddSafe "form.search_fio.frame.current_periods", "1058, 1077, 1082, 1091, 1097, 1080, 1077, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1099"
    AddSafe "form.search_fio.frame.add_period", "1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1080, 1086, 1076"
    AddSafe "form.search_fio.label.period_start", "1053, 1072, 1095, 1072, 1083, 1086"
    AddSafe "form.search_fio.label.period_end", "1050, 1086, 1085, 1077, 1094"
    AddSafe "form.search_fio.label.reason", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "form.search_fio.status.selected", "1042, 1099, 1073, 1088, 1072, 1085, 58, 32, 123, 102, 105, 111, 125"
    AddSafe "form.search_fio.status.period_added", "1055, 1077, 1088, 1080, 1086, 1076, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 46"
    AddSafe "form.search_fio.status.period_updated", "1055, 1077, 1088, 1080, 1086, 1076, 32, 1086, 1073, 1085, 1086, 1074, 1077, 1085, 46"
    AddSafe "form.search_fio.status.period_deleted", "1055, 1077, 1088, 1080, 1086, 1076, 32, 1091, 1076, 1072, 1083, 1077, 1085, 46"
    AddSafe "form.search_fio.status.no_periods", "1053, 1077, 1090, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1085, 1099, 1093, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074"
    AddSafe "form.search_fio.label.rank_prefix", "1047, 1074, 1072, 1085, 1080, 1077, 58, 32"
    AddSafe "form.search_fio.label.position_prefix", "1044, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 58, 32"
    AddSafe "form.search_fio.label.unit_prefix", "1063, 1072, 1089, 1090, 1100, 58, 32"
    AddSafe "form.search_fio.label.fio_missing", "1060, 1048, 1054, 58, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1086, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 1077, 32, 1064, 1090, 1072, 1090"
    AddSafe "form.search_fio.message.employee_exists", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1091, 1078, 1077, 32, 1077, 1089, 1090, 1100, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 1077, 32, 1044, 1057, 1054, 32, 40, 1089, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125, 41, 46"
    AddSafe "form.search_fio.message.employee_added", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 123, 114, 111, 119, 125, 46"
    AddSafe "form.search_fio.message.fill_period", "1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 32, 1076, 1072, 1090, 1099, 32, 1080, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "form.search_fio.message.employee_not_selected", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1085, 1077, 32, 1074, 1099, 1073, 1088, 1072, 1085, 46"
    AddSafe "form.search_fio.message.employee_not_found_in_dso", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 1077, 32, 1044, 1057, 1054, 46, 32, 1057, 1085, 1072, 1095, 1072, 32, 1076, 1086, 1073, 1072, 1074, 1100, 1090, 1077, 32, 1077, 1075, 1086, 46"
    AddSafe "form.search_fio.message.invalid_dates", "1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1074, 1074, 1077, 1076, 1077, 1085, 1085, 1099, 1077, 32, 1076, 1072, 1090, 1099, 46"
    AddSafe "form.search_fio.message.end_before_start", "1044, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1085, 1077, 32, 1084, 1086, 1078, 1077, 1090, 32, 1073, 1099, 1090, 1100, 32, 1088, 1072, 1085, 1100, 1096, 1077, 32, 1076, 1072, 1090, 1099, 32, 1085, 1072, 1095, 1072, 1083, 1072, 46"
    AddSafe "form.search_fio.message.long_period_confirm", "1053, 1077, 1087, 1088, 1077, 1088, 1099, 1074, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1089, 1086, 1089, 1090, 1072, 1074, 1083, 1103, 1077, 1090, 32, 123, 100, 97, 121, 115, 125, 32, 1076, 1085, 1077, 1081, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1084, 1077, 1089, 1103, 1094, 32, 1080, 32, 1076, 1072, 1090, 1099, 46, 32, 1055, 1088, 1086, 1076, 1086, 1083, 1078, 1080, 1090, 1100, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1077, 63"
    AddSafe "form.select_employee.title", "1042, 1099, 1073, 1086, 1088, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "form.select_employee.button.select", "1042, 1099, 1073, 1088, 1072, 1090, 1100"
    AddSafe "form.select_employee.button.cancel", "1054, 1090, 1084, 1077, 1085, 1072"
    AddSafe "form.select_employee.search_hint", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1060, 1048, 1054, 44, 32, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1080, 1083, 1080, 32, 1090, 1072, 1073, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088"
    AddSafe "form.select_employee.status.start", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1085, 1077, 32, 1084, 1077, 1085, 1077, 1077, 32, 50, 32, 1089, 1080, 1084, 1074, 1086, 1083, 1086, 1074, 32, 1076, 1083, 1103, 32, 1087, 1086, 1080, 1089, 1082, 1072, 46"
    AddSafe "form.select_employee.status.selected", "1042, 1099, 1073, 1088, 1072, 1085, 58, 32, 123, 102, 105, 111, 125"
    AddSafe "form.select_employee.label.fio_prefix", "1060, 1048, 1054, 58"
    AddSafe "form.select_employee.label.rank_prefix", "1047, 1074, 1072, 1085, 1080, 1077, 58"
    AddSafe "form.select_employee.label.position_prefix", "1044, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 58"
    AddSafe "form.select_employee.label.section_prefix", "1056, 1072, 1079, 1076, 1077, 1083, 32, 1087, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1072, 58"
    AddSafe "form.select_employee.message.init_error", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1080, 1085, 1080, 1094, 1080, 1072, 1083, 1080, 1079, 1072, 1094, 1080, 1080, 32, 1092, 1086, 1088, 1084, 1099, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "form.select_employee.message.search_error", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1086, 1080, 1089, 1082, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "form.select_employee.message.select_error", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1074, 1099, 1073, 1086, 1088, 1072, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "license.details.header", "1057, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 58, 32, 123, 115, 116, 97, 116, 117, 115, 125"
    AddSafe "license.details.status_code", "1050, 1086, 1076, 32, 1089, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1103, 58, 32, 123, 99, 111, 100, 101, 125"
    AddSafe "license.details.system_date", "1058, 1077, 1082, 1091, 1097, 1072, 1103, 32, 1076, 1072, 1090, 1072, 32, 1089, 1080, 1089, 1090, 1077, 1084, 1099, 58, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "license.details.system_datetime", "1058, 1077, 1082, 1091, 1097, 1077, 1077, 32, 1074, 1088, 1077, 1084, 1103, 32, 1089, 1080, 1089, 1090, 1077, 1084, 1099, 58, 32, 123, 100, 97, 116, 101, 116, 105, 109, 101, 125"
    AddSafe "license.details.hwid", "72, 87, 73, 68, 58, 32, 123, 104, 119, 105, 100, 125"
    AddSafe "license.details.version", "1042, 1077, 1088, 1089, 1080, 1103, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1099, 58, 32, 123, 118, 101, 114, 115, 105, 111, 110, 125"
    AddSafe "license.details.workbook_name", "1060, 1072, 1081, 1083, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1099, 58, 32, 123, 110, 97, 109, 101, 125"
    AddSafe "license.details.public_expiry", "1054, 1079, 1085, 1072, 1082, 1086, 1084, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1076, 1086, 58, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "license.details.public_expiry_ignored", "1054, 1079, 1085, 1072, 1082, 1086, 1084, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1076, 1086, 58, 32, 123, 100, 97, 116, 101, 125, 32, 40, 1085, 1077, 32, 1074, 1083, 1080, 1103, 1077, 1090, 32, 1087, 1088, 1080, 32, 1072, 1082, 1090, 1080, 1074, 1085, 1086, 1081, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 41"
    AddSafe "license.details.last_run", "1055, 1086, 1089, 1083, 1077, 1076, 1085, 1080, 1081, 32, 1079, 1072, 1092, 1080, 1082, 1089, 1080, 1088, 1086, 1074, 1072, 1085, 1085, 1099, 1081, 32, 1079, 1072, 1087, 1091, 1089, 1082, 58, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "license.details.last_run_none", "1055, 1086, 1089, 1083, 1077, 1076, 1085, 1080, 1081, 32, 1079, 1072, 1092, 1080, 1082, 1089, 1080, 1088, 1086, 1074, 1072, 1085, 1085, 1099, 1081, 32, 1079, 1072, 1087, 1091, 1089, 1082, 58, 32, 1085, 1077, 1090, 32, 1076, 1072, 1085, 1085, 1099, 1093"
    AddSafe "license.details.stored_key_ok", "1057, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1085, 1099, 1081, 32, 1082, 1083, 1102, 1095, 58, 32, 123, 116, 121, 112, 101, 125, 44, 32, 1076, 1086, 32, 123, 100, 97, 116, 101, 125, 44, 32, 1084, 1072, 1089, 1082, 1072, 32, 123, 109, 97, 115, 107, 125"
    AddSafe "license.details.stored_key_bad", "1057, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1085, 1099, 1081, 32, 1082, 1083, 1102, 1095, 58, 32, 1087, 1086, 1074, 1088, 1077, 1078, 1076, 1077, 1085, 44, 32, 1085, 1077, 32, 1087, 1088, 1086, 1096, 1077, 1083, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1091"
    AddSafe "license.details.stored_key_none", "1057, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1085, 1099, 1081, 32, 1082, 1083, 1102, 1095, 58, 32, 1086, 1090, 1089, 1091, 1090, 1089, 1090, 1074, 1091, 1077, 1090"
    AddSafe "license.details.recommendation", "1056, 1077, 1082, 1086, 1084, 1077, 1085, 1076, 1072, 1094, 1080, 1103, 58, 32, 123, 116, 101, 120, 116, 125"
    AddSafe "license.export.saved", "1060, 1072, 1081, 1083, 32, 1079, 1072, 1087, 1088, 1086, 1089, 1072, 32, 1085, 1072, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1102, 32, 1091, 1089, 1087, 1077, 1096, 1085, 1086, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 46"
    AddSafe "license.export.choose_response", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1092, 1072, 1081, 1083, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "license.export.file_filter", "1060, 1072, 1081, 1083, 1099, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 32, 40, 42, 46, 116, 120, 116, 41, 44, 32, 42, 46, 116, 120, 116"
    AddSafe "license.export.file_cancelled", "1042, 1099, 1073, 1086, 1088, 32, 1092, 1072, 1081, 1083, 1072, 32, 1086, 1090, 1084, 1077, 1085, 1077, 1085, 46"
    AddSafe "license.export.file_read_error", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1087, 1088, 1086, 1095, 1080, 1090, 1072, 1090, 1100, 32, 1092, 1072, 1081, 1083, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 46"
    AddSafe "license.export.code_missing", "1042, 32, 1092, 1072, 1081, 1083, 1077, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 32, 1082, 1086, 1076, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1080, 46"
    AddSafe "license.service.menu", "1044, 1072, 32, 45, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1092, 1072, 1081, 1083, 32, 1079, 1072, 1087, 1088, 1086, 1089, 1072, 32, 1085, 1072, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1102, 13, 10, 1053, 1077, 1090, 32, 45, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1075, 1086, 1090, 1086, 1074, 1099, 1081, 32, 1092, 1072, 1081, 1083, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 13, 10, 1054, 1090, 1084, 1077, 1085, 1072, 32, 45, 32, 1087, 1086, 1082, 1072, 1079, 1072, 1090, 1100, 32, 1089, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077, 32, 1090, 1077, 1082, 1091, 1097, 1077, 1081, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "license.prompt.expired", "1057, 1088, 1086, 1082, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 32, 1080, 1089, 1090, 1077, 1082, 46, 13, 10, 1044, 1083, 1103, 32, 1087, 1088, 1086, 1076, 1086, 1083, 1078, 1077, 1085, 1080, 1103, 32, 1088, 1072, 1073, 1086, 1090, 1099, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1100, 1090, 1077, 32, 1076, 1080, 1072, 1075, 1085, 1086, 1089, 1090, 1080, 1095, 1077, 1089, 1082, 1080, 1081, 32, 1092, 1072, 1081, 1083, 32, 1080, 1083, 1080, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1077, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1102, 46"
    AddSafe "license.admin.password_prompt", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1087, 1072, 1088, 1086, 1083, 1100, 32, 1072, 1076, 1084, 1080, 1085, 1080, 1089, 1090, 1088, 1072, 1090, 1086, 1088, 1072, 32, 1076, 1083, 1103, 32, 1076, 1086, 1089, 1090, 1091, 1087, 1072, 32, 1082, 32, 1075, 1077, 1085, 1077, 1088, 1072, 1090, 1086, 1088, 1091, 58"
    AddSafe "license.admin.password_invalid", "1053, 1077, 1074, 1077, 1088, 1085, 1099, 1081, 32, 1087, 1072, 1088, 1086, 1083, 1100, 33"
    AddSafe "license.admin.type_prompt", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1090, 1080, 1087, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 58, 13, 10, 80, 32, 45, 32, 1087, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1100, 1085, 1072, 1103, 13, 10, 67, 32, 45, 32, 1082, 1086, 1088, 1087, 1086, 1088, 1072, 1090, 1080, 1074, 1085, 1072, 1103"
    AddSafe "license.admin.type_title", "1058, 1080, 1087, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080"
    AddSafe "license.admin.type_unknown", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1080, 1090, 1100, 32, 1090, 1080, 1087, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 46"
    AddSafe "license.admin.hwid_prompt", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 72, 87, 73, 68, 32, 1082, 1086, 1084, 1087, 1100, 1102, 1090, 1077, 1088, 1072, 32, 1087, 1086, 1083, 1100, 1079, 1086, 1074, 1072, 1090, 1077, 1083, 1103, 58, 13, 10, 40, 1086, 1089, 1090, 1072, 1074, 1100, 1090, 1077, 32, 1090, 1077, 1082, 1091, 1097, 1080, 1081, 44, 32, 1077, 1089, 1083, 1080, 32, 1082, 1083, 1102, 1095, 32, 1085, 1091, 1078, 1077, 1085, 32, 1076, 1083, 1103, 32, 1101, 1090, 1086, 1075, 1086, 32, 1055, 1050, 41"
    AddSafe "license.admin.hwid_title", "1042, 1074, 1086, 1076, 32, 72, 87, 73, 68"
    AddSafe "license.admin.expiry_prompt", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1076, 1072, 1090, 1091, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 32, 1082, 1083, 1102, 1095, 1072, 32, 40, 1076, 1076, 46, 1084, 1084, 46, 1075, 1075, 1075, 1075, 41, 58"
    AddSafe "license.admin.expiry_title", "1044, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103"
    AddSafe "license.admin.expiry_invalid", "1053, 1077, 1074, 1077, 1088, 1085, 1099, 1081, 32, 1092, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 1099, 33, 32, 1048, 1089, 1087, 1086, 1083, 1100, 1079, 1091, 1081, 1090, 1077, 32, 1092, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1076, 46, 1084, 1084, 46, 1075, 1075, 1075, 1075"
    AddSafe "license.admin.generate_failed", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1082, 1086, 1076, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1080, 46"
    AddSafe "license.admin.generate_success", "1050, 1083, 1102, 1095, 32, 1091, 1089, 1087, 1077, 1096, 1085, 1086, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 58, 13, 10, 13, 10, 123, 107, 101, 121, 125, 13, 10, 13, 10, 1058, 1080, 1087, 58, 32, 123, 116, 121, 112, 101, 125, 13, 10, 1044, 1077, 1081, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1076, 1086, 58, 32, 123, 100, 97, 116, 101, 125, 13, 10, 13, 10, 40, 1082, 1083, 1102, 1095, 32, 1089, 1082, 1086, 1087, 1080, 1088, 1086, 1074, 1072, 1085, 32, 1074, 32, 1073, 1091, 1092, 1077, 1088, 32, 1086, 1073, 1084, 1077, 1085, 1072, 41"
    AddSafe "license.error.invalid_format", "1053, 1077, 1074, 1077, 1088, 1085, 1099, 1081, 32, 1092, 1086, 1088, 1084, 1072, 1090, 32, 1082, 1083, 1102, 1095, 1072, 46, 32, 1048, 1089, 1087, 1086, 1083, 1100, 1079, 1091, 1081, 1090, 1077, 32, 1092, 1086, 1088, 1084, 1072, 1090, 32, 88, 88, 88, 88, 45, 88, 88, 88, 88, 45, 88, 88, 88, 88, 45, 88, 88, 88, 88, 46"
    AddSafe "license.error.expired", "1057, 1088, 1086, 1082, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 32, 1082, 1083, 1102, 1095, 1072, 32, 1080, 1089, 1090, 1077, 1082, 32, 123, 100, 97, 116, 101, 125, 46"
    AddSafe "license.success.activated", "1050, 1083, 1102, 1095, 32, 1091, 1089, 1087, 1077, 1096, 1085, 1086, 32, 1072, 1082, 1090, 1080, 1074, 1080, 1088, 1086, 1074, 1072, 1085, 46, 32, 1044, 1077, 1081, 1089, 1090, 1091, 1077, 1090, 32, 1076, 1086, 32, 123, 100, 97, 116, 101, 125, 46"
    AddSafe "license.parse.type", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1080, 1090, 1100, 32, 1090, 1080, 1087, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 32, 1087, 1086, 32, 1082, 1083, 1102, 1095, 1091, 46"
    AddSafe "license.parse.date", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1076, 1072, 1090, 1099, 58, 32, 1085, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1087, 1088, 1086, 1095, 1080, 1090, 1072, 1090, 1100, 32, 1076, 1072, 1090, 1091, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 46"
    AddSafe "license.parse.hwid", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1080, 1090, 1100, 32, 72, 87, 73, 68, 32, 1082, 1083, 1102, 1095, 1072, 32, 1076, 1083, 1103, 32, 1087, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1100, 1085, 1086, 1081, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 46"
    AddSafe "license.parse.hwid_or_code", "1050, 1083, 1102, 1095, 32, 1085, 1077, 32, 1089, 1086, 1086, 1090, 1074, 1077, 1090, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1101, 1090, 1086, 1084, 1091, 32, 1082, 1086, 1084, 1087, 1100, 1102, 1090, 1077, 1088, 1091, 32, 1080, 1083, 1080, 32, 1087, 1086, 1074, 1088, 1077, 1078, 1076, 1077, 1085, 46"
    AddSafe "license.parse.corporate_checksum", "1050, 1086, 1088, 1087, 1086, 1088, 1072, 1090, 1080, 1074, 1085, 1099, 1081, 32, 1082, 1083, 1102, 1095, 32, 1085, 1077, 32, 1087, 1088, 1086, 1096, 1077, 1083, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1091, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1082, 1086, 1088, 1088, 1077, 1082, 1090, 1085, 1086, 1089, 1090, 1100, 32, 1092, 1072, 1081, 1083, 1072, 46"
    AddSafe "license.parse.generic", "1050, 1083, 1102, 1095, 32, 1085, 1077, 32, 1087, 1088, 1086, 1096, 1077, 1083, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1091, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1082, 1086, 1088, 1088, 1077, 1082, 1090, 1085, 1086, 1089, 1090, 1100, 32, 1092, 1072, 1081, 1083, 1072, 46"
    AddSafe "license.recommendation.active", "1051, 1080, 1094, 1077, 1085, 1079, 1080, 1103, 32, 1091, 1078, 1077, 32, 1072, 1082, 1090, 1080, 1074, 1085, 1072, 46, 32, 1055, 1088, 1080, 32, 1085, 1077, 1086, 1073, 1093, 1086, 1076, 1080, 1084, 1086, 1089, 1090, 1080, 32, 1084, 1086, 1078, 1085, 1086, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1076, 1080, 1072, 1075, 1085, 1086, 1089, 1090, 1080, 1095, 1077, 1089, 1082, 1080, 1081, 32, 1092, 1072, 1081, 1083, 46"
    AddSafe "license.recommendation.trial", "1052, 1086, 1078, 1085, 1086, 32, 1079, 1072, 1088, 1072, 1085, 1077, 1077, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1092, 1072, 1081, 1083, 32, 1079, 1072, 1087, 1088, 1086, 1089, 1072, 32, 1085, 1072, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1102, 32, 1076, 1083, 1103, 32, 1087, 1088, 1086, 1076, 1083, 1077, 1085, 1080, 1103, 46"
    AddSafe "license.recommendation.clock_lock", "1054, 1073, 1085, 1072, 1088, 1091, 1078, 1077, 1085, 1072, 32, 1073, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1082, 1072, 32, 1089, 1080, 1089, 1090, 1077, 1084, 1085, 1086, 1081, 32, 1076, 1072, 1090, 1099, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1076, 1072, 1090, 1091, 32, 1080, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1077, 32, 1082, 1086, 1088, 1077, 1082, 1090, 1085, 1091, 1102, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1102, 46"
    AddSafe "license.recommendation.inactive", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1100, 1090, 1077, 32, 1079, 1072, 1087, 1088, 1086, 1089, 32, 1072, 1082, 1090, 1080, 1074, 1072, 1094, 1080, 1080, 32, 1080, 1083, 1080, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1077, 32, 1075, 1086, 1090, 1086, 1074, 1099, 1081, 32, 1092, 1072, 1081, 1083, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 46"
    AddSafe "license.type.personal", "1055, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1100, 1085, 1072, 1103"
    AddSafe "license.type.corporate", "1050, 1086, 1088, 1087, 1086, 1088, 1072, 1090, 1080, 1074, 1085, 1072, 1103"
    AddSafe "license.type.unknown", "1053, 1077, 1080, 1079, 1074, 1077, 1089, 1090, 1085, 1072, 1103"
    AddSafe "integrity.form.title", "1062, 1077, 1085, 1090, 1088, 32, 1094, 1077, 1083, 1086, 1089, 1090, 1085, 1086, 1089, 1090, 1080, 32, 1076, 1072, 1085, 1085, 1099, 1093"
    AddSafe "integrity.form.description", "1044, 1080, 1072, 1075, 1085, 1086, 1089, 1090, 1080, 1082, 1072, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1093, 32, 1088, 1077, 1077, 1089, 1090, 1088, 1086, 1074, 32, 1090, 1086, 1083, 1100, 1082, 1086, 32, 1076, 1083, 1103, 32, 1095, 1090, 1077, 1085, 1080, 1103, 46"
    AddSafe "integrity.form.severity", "1059, 1088, 1086, 1074, 1077, 1085, 1100"
    AddSafe "integrity.form.category", "1050, 1072, 1090, 1077, 1075, 1086, 1088, 1080, 1103"
    AddSafe "integrity.form.readonly", "1058, 1086, 1083, 1100, 1082, 1086, 32, 1095, 1090, 1077, 1085, 1080, 1077, 58, 32, 1080, 1089, 1087, 1088, 1072, 1074, 1083, 1077, 1085, 1080, 1077, 32, 1085, 1077, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1103, 1077, 1090, 1089, 1103, 46"
    AddSafe "integrity.form.scan", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100"
    AddSafe "integrity.form.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "integrity.form.all", "1042, 1057, 1045"
    AddSafe "integrity.form.not_scanned", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1077, 1097, 1077, 32, 1085, 1077, 32, 1079, 1072, 1087, 1091, 1089, 1082, 1072, 1083, 1072, 1089, 1100, 46"
    AddSafe "integrity.form.scan_failed", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1094, 1077, 1083, 1086, 1089, 1090, 1085, 1086, 1089, 1090, 1080, 32, 1085, 1077, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 46"
    AddSafe "history.center.title", "1048, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1080, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "history.center.description", "1055, 1086, 1080, 1089, 1082, 32, 1080, 32, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1080, 1089, 1090, 1086, 1088, 1080, 1080, 32, 1073, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103, 32, 1088, 1077, 1077, 1089, 1090, 1088, 1086, 1074, 46"
    AddSafe "history.center.employee_query", "1055, 1086, 1080, 1089, 1082, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "history.center.event_id", "69, 118, 101, 110, 116, 73, 68"
    AddSafe "history.center.document_id", "68, 111, 99, 117, 109, 101, 110, 116, 73, 68"
    AddSafe "history.center.read_only", "1058, 1086, 1083, 1100, 1082, 1086, 32, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 58, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1103, 1102, 1090, 1089, 1103, 32, 1087, 1086, 1089, 1083, 1077, 32, 1103, 1074, 1085, 1086, 1075, 1086, 32, 1085, 1072, 1078, 1072, 1090, 1080, 1103, 46"
    AddSafe "history.center.search", "1053, 1072, 1081, 1090, 1080"
    AddSafe "history.center.open_document", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090"
    AddSafe "history.center.repeat_export", "1055, 1086, 1074, 1090, 1086, 1088, 1080, 1090, 1100, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090"
    AddSafe "history.center.prepare_correction", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1082, 1086, 1088, 1088, 1077, 1082, 1090, 1080, 1088, 1086, 1074, 1082, 1091"
    AddSafe "history.center.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "history.center.not_loaded", "1044, 1072, 1085, 1085, 1099, 1077, 32, 1085, 1077, 32, 1079, 1072, 1075, 1088, 1091, 1078, 1077, 1085, 1099, 46"
    AddSafe "history.center.action_done", "1044, 1077, 1081, 1089, 1090, 1074, 1080, 1077, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 46"
    AddSafe "history.center.action_failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
End Sub

Private Sub LoadEnrollmentLocalizationSafe()
    AddSafe "common.amount", "1057, 1091, 1084, 1084, 1072"
    AddSafe "common.attention", "1042, 1085, 1080, 1084, 1072, 1085, 1080, 1077"
    AddSafe "common.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "common.date", "1044, 1072, 1090, 1072"
    AddSafe "common.days", "1044, 1085, 1080"
    AddSafe "common.enabled_short", "1042, 1082, 1083"
    AddSafe "common.error", "1054, 1096, 1080, 1073, 1082, 1072"
    AddSafe "common.percent", "37"
    AddSafe "common.status_enter_min_chars", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1085, 1077, 32, 1084, 1077, 1085, 1077, 1077, 32, 50, 32, 1089, 1080, 1084, 1074, 1086, 1083, 1086, 1074, 46"
    AddSafe "common.status_found", "1053, 1072, 1081, 1076, 1077, 1085, 1086, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "common.status_none", "1057, 1086, 1074, 1087, 1072, 1076, 1077, 1085, 1080, 1103, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1099, 46"
    AddSafe "ribbon.error.main_export", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1089, 1086, 1079, 1076, 1072, 1085, 1080, 1080, 32, 1086, 1089, 1085, 1086, 1074, 1085, 1086, 1075, 1086, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.spravka_export", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1089, 1086, 1079, 1076, 1072, 1085, 1080, 1080, 32, 1089, 1087, 1088, 1072, 1074, 1082, 1080, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.raport.choice_text", "1050, 1072, 1082, 1086, 1081, 32, 1088, 1072, 1087, 1086, 1088, 1090, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 63, 13, 10, 1044, 1072, 32, 45, 32, 1044, 1057, 1054, 13, 10, 1053, 1077, 1090, 32, 45, 32, 1056, 1048, 1057, 1050, 13, 10, 1054, 1090, 1084, 1077, 1085, 1072, 32, 45, 32, 1074, 1099, 1093, 1086, 1076"
    AddSafe "ribbon.raport.choice_title", "1042, 1099, 1073, 1086, 1088, 32, 1090, 1080, 1087, 1072, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072"
    AddSafe "ribbon.error.raport_export", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1089, 1086, 1079, 1076, 1072, 1085, 1080, 1080, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.risk_order", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1074, 1099, 1079, 1086, 1074, 1077, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.allowances_export", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1077, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1086, 1082, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.periods_report", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1089, 1086, 1079, 1076, 1072, 1085, 1080, 1080, 32, 69, 120, 99, 101, 108, 32, 1086, 1090, 1095, 1077, 1090, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.smart_validation.unsupported_sheet", "1044, 1083, 1103, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1076, 1072, 1085, 1085, 1099, 1093, 32, 1087, 1077, 1088, 1077, 1081, 1076, 1080, 1090, 1077, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 39, 123, 100, 115, 111, 125, 39, 44, 32, 39, 123, 112, 97, 121, 109, 101, 110, 116, 115, 125, 39, 32, 1080, 1083, 1080, 32, 39, 123, 101, 110, 114, 111, 108, 108, 109, 101, 110, 116, 125, 39, 46"
    AddSafe "ribbon.smart_validation.title", "1059, 1084, 1085, 1072, 1103, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072"
    AddSafe "ribbon.error.smart_validation", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1077, 32, 1076, 1072, 1085, 1085, 1099, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.status.validate_dso", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074, 32, 1044, 1057, 1054, 46, 46, 46"
    AddSafe "ribbon.status.validate_enrollment", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1083, 1080, 1089, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 46, 46, 46"
    AddSafe "ribbon.error.about", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1080, 32, 1086, 1082, 1085, 1072, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1099, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.data_import", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1080, 1084, 1087, 1086, 1088, 1090, 1077, 32, 1076, 1072, 1085, 1085, 1099, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.import_title", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1080, 1084, 1087, 1086, 1088, 1090, 1072"
    AddSafe "ribbon.status.raport_import_init", "1048, 1085, 1080, 1094, 1080, 1072, 1083, 1080, 1079, 1072, 1094, 1080, 1103, 32, 1080, 1084, 1087, 1086, 1088, 1090, 1072, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072, 46, 46, 46"
    AddSafe "ribbon.error.word_import", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1074, 1099, 1079, 1086, 1074, 1077, 32, 1080, 1084, 1087, 1086, 1088, 1090, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.mass_import.unsupported_sheet", "1044, 1083, 1103, 32, 1084, 1072, 1089, 1089, 1086, 1074, 1086, 1075, 1086, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1103, 32, 1087, 1077, 1088, 1077, 1081, 1076, 1080, 1090, 1077, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 39, 123, 112, 97, 121, 109, 101, 110, 116, 115, 125, 39, 32, 1080, 1083, 1080, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 39, 123, 115, 116, 97, 102, 102, 125, 39, 46"
    AddSafe "ribbon.error.mass_import", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1084, 1072, 1089, 1089, 1086, 1074, 1086, 1084, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.select_employee", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1074, 1099, 1073, 1086, 1088, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.references.not_found", "1051, 1080, 1089, 1090, 32, 1089, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1086, 1074, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 46"
    AddSafe "ribbon.references.title", "1057, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1080"
    AddSafe "ribbon.error.references", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1080, 32, 1089, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1086, 1074, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.open_payments_sheet", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1080, 32, 1083, 1080, 1089, 1090, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.paste_numbers", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1074, 1089, 1090, 1072, 1074, 1082, 1077, 32, 1089, 1087, 1080, 1089, 1082, 1072, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.create_package", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1089, 1086, 1079, 1076, 1072, 1085, 1080, 1080, 32, 1087, 1072, 1082, 1077, 1090, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.fill_shared", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1080, 1080, 32, 1086, 1073, 1097, 1080, 1093, 32, 1087, 1086, 1083, 1077, 1081, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.recalc_payments", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1087, 1077, 1088, 1077, 1089, 1095, 1077, 1090, 1077, 32, 1089, 1090, 1088, 1086, 1082, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.payments_preview", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1087, 1086, 1089, 1090, 1088, 1086, 1077, 1085, 1080, 1080, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.payments_export", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.open_workbook_folder", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1080, 32, 1087, 1072, 1087, 1082, 1080, 32, 1082, 1085, 1080, 1075, 1080, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.remove_duplicates", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1091, 1076, 1072, 1083, 1077, 1085, 1080, 1080, 32, 1076, 1091, 1073, 1083, 1080, 1082, 1072, 1090, 1086, 1074, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.error.zp12_validation", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1044, 56, 57, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.zp12.title", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1044, 56, 57"
    AddSafe "ribbon.ui.customTab.label", "1057, 1042, 1054, 32, 1052, 1072, 1082, 1088, 1086, 1089, 1099"
    AddSafe "ribbon.ui.docsGroup.label", "1044, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.mainExport.label", "1055, 1088, 1080, 1082, 1072, 1079, 32, 40, 1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 41"
    AddSafe "ribbon.ui.spravkaExport.label", "1057, 1087, 1088, 1072, 1074, 1082, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.raportExport.label", "1056, 1072, 1087, 1086, 1088, 1090"
    AddSafe "ribbon.ui.financeGroup.label", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1080"
    AddSafe "ribbon.ui.riskOrder.label", "1055, 1088, 1080, 1082, 1072, 1079, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.allowancesMenu.label", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1080"
    AddSafe "ribbon.ui.mnuExportAllowances.label", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1074"
    AddSafe "ribbon.ui.mnuMassImport.label", "1052, 1072, 1089, 1089, 1086, 1074, 1086, 1077, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.mnuSelectEmp.label", "1053, 1072, 1081, 1090, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.mnuReferences.label", "1057, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1080"
    AddSafe "ribbon.ui.paymentsGroup.label", "1042, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "ribbon.ui.paymentsOperationsMenu.label", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "ribbon.ui.openPaymentsSheet.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1083, 1080, 1089, 1090, 32, 1074, 1099, 1087, 1072, 1090"
    AddSafe "ribbon.ui.paymentsSelectEmployee.label", "1042, 1099, 1073, 1088, 1072, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.paymentsPasteNumbers.label", "1042, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074"
    AddSafe "ribbon.ui.paymentsCreatePackage.label", "1057, 1086, 1079, 1076, 1072, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090"
    AddSafe "ribbon.ui.paymentsToolsMenu.label", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1087, 1072, 1082, 1077, 1090, 1072"
    AddSafe "ribbon.ui.paymentsFillShared.label", "1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1086, 1073, 1097, 1080, 1077, 32, 1087, 1086, 1083, 1103"
    AddSafe "ribbon.ui.paymentsRecalc.label", "1055, 1077, 1088, 1077, 1089, 1095, 1080, 1090, 1072, 1090, 1100, 32, 1089, 1090, 1088, 1086, 1082, 1080"
    AddSafe "ribbon.ui.paymentsPreview.label", "1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088"
    AddSafe "ribbon.ui.paymentsExportDocx.label", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1074, 32, 87, 111, 114, 100, 32, 40, 46, 100, 111, 99, 120, 41"
    AddSafe "ribbon.ui.paymentsOpenFolder.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1087, 1082, 1091, 32, 1082, 1085, 1080, 1075, 1080"
    AddSafe "personnel.wizard.title.transfer", "1050, 1072, 1076, 1088, 1086, 1074, 1086, 1077, 32, 1087, 1077, 1088, 1077, 1084, 1077, 1097, 1077, 1085, 1080, 1077"
    AddSafe "personnel.wizard.title.exclusion", "1048, 1089, 1082, 1083, 1102, 1095, 1077, 1085, 1080, 1077, 32, 1080, 1079, 32, 1089, 1087, 1080, 1089, 1082, 1086, 1074"
    AddSafe "personnel.wizard.employee_id", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 40, 69, 109, 112, 108, 111, 121, 101, 101, 73, 68, 41"
    AddSafe "personnel.wizard.event_date", "1044, 1072, 1090, 1072, 32, 1089, 1086, 1073, 1099, 1090, 1080, 1103"
    AddSafe "personnel.wizard.effective_date", "1044, 1072, 1090, 1072, 32, 1074, 1089, 1090, 1091, 1087, 1083, 1077, 1085, 1080, 1103, 32, 1074, 32, 1089, 1080, 1083, 1091"
    AddSafe "personnel.wizard.order_reference", "1056, 1077, 1082, 1074, 1080, 1079, 1080, 1090, 1099, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "personnel.wizard.basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "personnel.wizard.comment", "1050, 1086, 1084, 1084, 1077, 1085, 1090, 1072, 1088, 1080, 1081"
    AddSafe "personnel.wizard.new_rank", "1053, 1086, 1074, 1086, 1077, 32, 1079, 1074, 1072, 1085, 1080, 1077"
    AddSafe "personnel.wizard.new_position", "1053, 1086, 1074, 1072, 1103, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100"
    AddSafe "personnel.wizard.new_section", "1053, 1086, 1074, 1086, 1077, 32, 1087, 1086, 1076, 1088, 1072, 1079, 1076, 1077, 1083, 1077, 1085, 1080, 1077"
    AddSafe "personnel.wizard.new_military_unit", "1053, 1086, 1074, 1072, 1103, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1072, 1103, 32, 1095, 1072, 1089, 1090, 1100"
    AddSafe "personnel.wizard.new_vus", "1053, 1086, 1074, 1099, 1081, 32, 1042, 1059, 1057"
    AddSafe "personnel.wizard.handover_date", "1044, 1072, 1090, 1072, 32, 1089, 1076, 1072, 1095, 1080, 32, 1076, 1077, 1083"
    AddSafe "personnel.wizard.acceptance_date", "1044, 1072, 1090, 1072, 32, 1087, 1088, 1080, 1085, 1103, 1090, 1080, 1103, 32, 1076, 1077, 1083"
    AddSafe "personnel.wizard.duty_start_date", "1055, 1088, 1080, 1089, 1090, 1091, 1087, 1080, 1083, 32, 1082, 32, 1086, 1073, 1103, 1079, 1072, 1085, 1085, 1086, 1089, 1090, 1103, 1084"
    AddSafe "personnel.wizard.destination_unit", "1050, 1091, 1076, 1072, 32, 1091, 1073, 1099, 1074, 1072, 1077, 1090"
    AddSafe "personnel.wizard.destination_location", "1052, 1077, 1089, 1090, 1086, 32, 1091, 1073, 1099, 1090, 1080, 1103"
    AddSafe "personnel.wizard.material_assistance_status", "1052, 1072, 1090, 1077, 1088, 1080, 1072, 1083, 1100, 1085, 1072, 1103, 32, 1087, 1086, 1084, 1086, 1097, 1100, 32, 1079, 1072, 32, 1075, 1086, 1076"
    AddSafe "personnel.wizard.main_leave_status", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1086, 1090, 1087, 1091, 1089, 1082, 32, 1079, 1072, 32, 1075, 1086, 1076"
    AddSafe "personnel.wizard.additional_leave_status", "1044, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1086, 1090, 1087, 1091, 1089, 1082, 32, 1079, 1072, 32, 1075, 1086, 1076"
    AddSafe "personnel.preview.page", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072"
    AddSafe "personnel.preview.title", "53, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1087, 1077, 1088, 1077, 1076, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1077, 1084"
    AddSafe "personnel.preview.before", "1044, 1086"
    AddSafe "personnel.preview.after", "1055, 1086, 1089, 1083, 1077"
    AddSafe "personnel.preview.payments", "1042, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "personnel.preview.warnings", "1055, 1088, 1077, 1076, 1091, 1087, 1088, 1077, 1078, 1076, 1077, 1085, 1080, 1103"
    AddSafe "personnel.preview.confirm", "1055, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1100"
    AddSafe "personnel.preview.cancel", "1054, 1090, 1084, 1077, 1085, 1072"
    AddSafe "personnel.preview.ready", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1075, 1086, 1090, 1086, 1074, 1072, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1076, 1072, 1085, 1085, 1099, 1077, 32, 1080, 32, 1087, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1077, 46"
    AddSafe "personnel.preview.invalid", "1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1089, 1086, 1076, 1077, 1088, 1078, 1080, 1090, 32, 1086, 1096, 1080, 1073, 1082, 1080, 46, 32, 1057, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1077, 32, 1085, 1077, 1076, 1086, 1089, 1090, 1091, 1087, 1085, 1086, 46"
    AddSafe "personnel.preview.changed", "1063, 1077, 1088, 1085, 1086, 1074, 1080, 1082, 32, 1080, 1079, 1084, 1077, 1085, 1080, 1083, 1089, 1103, 46, 32, 1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1089, 1073, 1088, 1086, 1096, 1077, 1085, 59, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1077, 1075, 1086, 32, 1089, 1085, 1086, 1074, 1072, 46"
    AddSafe "personnel.preview.cancelled", "1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1086, 1090, 1084, 1077, 1085, 1105, 1085, 46, 32, 1063, 1077, 1088, 1085, 1086, 1074, 1080, 1082, 32, 1085, 1077, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1105, 1085, 46"
    AddSafe "personnel.preview.no_changes", "1048, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081, 32, 1085, 1077, 1090, 46"
    AddSafe "personnel.preview.no_payments", "1048, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1085, 1077, 1090, 46"
    AddSafe "personnel.preview.no_warnings", "1055, 1088, 1077, 1076, 1091, 1087, 1088, 1077, 1078, 1076, 1077, 1085, 1080, 1081, 32, 1085, 1077, 1090, 46"
    AddSafe "personnel.preview.confirm_required", "1055, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1077, 32, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1087, 1077, 1088, 1077, 1076, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1077, 1084, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 46"
    AddSafe "personnel.wizard.load", "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1089, 1086, 1089, 1090, 1086, 1103, 1085, 1080, 1077"
    AddSafe "personnel.wizard.save", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100"
    AddSafe "personnel.wizard.export", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "personnel.wizard.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "personnel.wizard.saved_prefix", "1057, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1086, 58, 32"
    AddSafe "personnel.wizard.section.employee", "49, 46, 32, 1053, 1072, 1081, 1090, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "personnel.wizard.search", "1060, 1072, 1084, 1080, 1083, 1080, 1103, 44, 32, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1080, 1083, 1080, 32, 1090, 1072, 1073, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088"
    AddSafe "personnel.wizard.search_button", "1053, 1072, 1081, 1090, 1080"
    AddSafe "personnel.wizard.search_results", "1056, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090, 32, 1087, 1086, 1080, 1089, 1082, 1072"
    AddSafe "personnel.wizard.section.order", "50, 46, 32, 1056, 1077, 1082, 1074, 1080, 1079, 1080, 1090, 1099, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "personnel.wizard.section.transfer", "51, 46, 32, 1063, 1090, 1086, 32, 1084, 1077, 1085, 1103, 1077, 1090, 1089, 1103, 32, 1087, 1088, 1080, 32, 1087, 1077, 1088, 1077, 1084, 1077, 1097, 1077, 1085, 1080, 1080"
    AddSafe "personnel.wizard.section.dates", "52, 46, 32, 1044, 1072, 1090, 1099, 32, 1080, 32, 1084, 1077, 1089, 1090, 1086, 32, 1091, 1073, 1099, 1090, 1080, 1103"
    AddSafe "personnel.wizard.section.exclusion", "51, 46, 32, 1057, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 32, 1086, 1073, 32, 1080, 1089, 1082, 1083, 1102, 1095, 1077, 1085, 1080, 1080"
    AddSafe "personnel.wizard.search_empty", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 46"
    AddSafe "personnel.wizard.search_choose", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1080, 1079, 32, 1089, 1087, 1080, 1089, 1082, 1072, 46"
    AddSafe "personnel.wizard.employee_loaded", "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1079, 1072, 1075, 1088, 1091, 1078, 1077, 1085, 1072, 46"
    AddSafe "personnel.wizard.export_after_save", "1057, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1077, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1086, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1077, 46"
    AddSafe "personnel.wizard.unsaved_prompt", "1045, 1089, 1090, 1100, 32, 1085, 1077, 1089, 1086, 1093, 1088, 1072, 1085, 1105, 1085, 1085, 1099, 1077, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103, 46, 32, 1047, 1072, 1082, 1088, 1099, 1090, 1100, 32, 1073, 1077, 1079, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1103, 63"
    AddSafe "personnel.wizard.find_load", "1053, 1072, 1081, 1090, 1080, 32, 1080, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100"
    AddSafe "personnel.wizard.search_refine", "1053, 1085, 1077, 1089, 1082, 1086, 1083, 1100, 1082, 1086, 32, 1089, 1086, 1074, 1087, 1072, 1076, 1077, 1085, 1080, 1081, 58, 32, 1091, 1090, 1086, 1095, 1085, 1080, 1090, 1077, 32, 1087, 1086, 1080, 1089, 1082, 32, 1083, 1080, 1095, 1085, 1099, 1084, 32, 1080, 1083, 1080, 32, 1090, 1072, 1073, 1077, 1083, 1100, 1085, 1099, 1084, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1084, 46"
    AddSafe "ribbon.ui.personnelActionsGroup.label", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "ribbon.ui.personnelDocumentsMenu.label", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.openPersonnelActionsMenu.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "ribbon.ui.openPersonnelEnrollmentAction.label", "1047, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.openPersonnelTransferAction.label", "1055, 1077, 1088, 1077, 1084, 1077, 1097, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.openPersonnelExclusionAction.label", "1048, 1089, 1082, 1083, 1102, 1095, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.savePersonnelAction.label", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1077"
    AddSafe "ribbon.ui.openPersonnelHistoryAction.label", "1048, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.exportSavedPersonnelAction.label", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "ribbon.ui.enrollmentGroup.label", "1047, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.enrollmentOperationsMenu.label", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.openEnrollmentForm.label", "1052, 1072, 1089, 1090, 1077, 1088, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.enrollmentRefreshForm.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1080, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088"
    AddSafe "ribbon.ui.enrollmentSaveForm.label", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1095, 1077, 1088, 1085, 1086, 1074, 1080, 1082"
    AddSafe "ribbon.ui.enrollmentSaveAndGeneratePayments.label", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1080, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "ribbon.ui.enrollmentSaveAndContinuePackage.label", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1080, 32, 1089, 1083, 1077, 1076, 1091, 1102, 1097, 1080, 1081, 32, 1074, 32, 1087, 1072, 1082, 1077, 1090, 1077"
    AddSafe "ribbon.ui.enrollmentSaveAndPrepare.label", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 87, 111, 114, 100"
    AddSafe "ribbon.ui.enrollmentJournalMenu.label", "1046, 1091, 1088, 1085, 1072, 1083, 32, 1080, 32, 1089, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.openEnrollmentSheet.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.openSelectedEnrollmentRow.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1091, 1102, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1074, 32, 1084, 1072, 1089, 1090, 1077, 1088, 1077"
    AddSafe "ribbon.ui.continueEnrollmentPackage.label", "1057, 1083, 1077, 1076, 1091, 1102, 1097, 1080, 1081, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1081, 32, 1087, 1072, 1082, 1077, 1090, 1072"
    AddSafe "ribbon.ui.exportSelectedEnrollmentPackage.label", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1081, 32, 1089, 1090, 1088, 1086, 1082, 1080"
    AddSafe "ribbon.ui.exportEnrollmentPackageById.label", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1086, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100"
    AddSafe "ribbon.ui.enrollmentRefresh.label", "1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1083, 1086, 1078, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.enrollmentValidate.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.enrollmentTransfer.label", "1057, 1086, 1079, 1076, 1072, 1090, 1100, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1080, 1079, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.enrollmentClearForm.label", "1054, 1095, 1080, 1089, 1090, 1080, 1090, 1100, 32, 1084, 1072, 1089, 1090, 1077, 1088"
    AddSafe "ribbon.ui.dataGroup.label", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 32, 1086, 1090, 1095, 1105, 1090, 1099"
    AddSafe "ribbon.ui.reportsMenu.label", "1054, 1090, 1095, 1105, 1090, 1099"
    AddSafe "ribbon.ui.excelReport.label", "1042, 1099, 1075, 1088, 1091, 1079, 1082, 1072, 32, 1040, 1083, 1091, 1096, 1090, 1072"
    AddSafe "ribbon.ui.importData.label", "1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1096, 1090, 1072, 1090"
    AddSafe "ribbon.ui.importWordRaport.label", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072"
    AddSafe "ribbon.ui.importWordRaport.screentip", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 1079, 32, 87, 111, 114, 100"
    AddSafe "ribbon.ui.importWordRaport.supertip", "1048, 1079, 1074, 1083, 1077, 1082, 1072, 1077, 1090, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1099, 32, 1080, 1079, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072"
    AddSafe "ribbon.ui.validateZP12.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1044, 56, 57"
    AddSafe "ribbon.ui.validateZP12.screentip", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1096, 1072, 1073, 1083, 1086, 1085, 1072, 32, 1044, 56, 57"
    AddSafe "ribbon.ui.validateZP12.supertip", "1055, 1088, 1086, 1074, 1077, 1088, 1103, 1077, 1090, 32, 1044, 56, 57, 32, 1087, 1086, 32, 1083, 1080, 1089, 1090, 1091, 32, 1064, 1090, 1072, 1090, 44, 32, 1087, 1086, 1076, 1089, 1074, 1077, 1095, 1080, 1074, 1072, 1077, 1090, 32, 1086, 1096, 1080, 1073, 1082, 1080, 32, 1080, 32, 1074, 1077, 1076, 1077, 1090, 32, 1080, 1089, 1090, 1086, 1088, 1080, 1102, 32, 1087, 1088, 1086, 1075, 1086, 1085, 1086, 1074"
    AddSafe "ribbon.ui.systemGroup.label", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1080, 32, 1089, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.systemToolsMenu.label", "1057, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.smartValidate.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1083, 1080, 1089, 1090"
    AddSafe "ribbon.ui.smartValidate.screentip", "1059, 1084, 1085, 1072, 1103, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072"
    AddSafe "ribbon.ui.smartValidate.supertip", "1040, 1074, 1090, 1086, 1084, 1072, 1090, 1080, 1095, 1077, 1089, 1082, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1103, 1077, 1090, 32, 1090, 1077, 1082, 1091, 1097, 1080, 1081, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1099, 1081, 32, 1083, 1080, 1089, 1090, 32, 1085, 1072, 32, 1086, 1096, 1080, 1073, 1082, 1080"
    AddSafe "ribbon.ui.showSettings.label", "1053, 1072, 1089, 1090, 1088, 1086, 1081, 1082, 1080"
    AddSafe "ribbon.ui.showAbout.label", "1054, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1077"
    AddSafe "enrollment.basis.order_prefix", "1055, 1088, 1080, 1082, 1072, 1079"
    AddSafe "enrollment.basis.prescription_prefix", "1087, 1088, 1077, 1076, 1087, 1080, 1089, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.basis.report_prefix", "1088, 1072, 1087, 1086, 1088, 1090"
    AddSafe "enrollment.caption.main", "1047, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1077"
    AddSafe "enrollment.ribbon.caption.export_by_id", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.ribbon.error.export_by_id", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1072, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1087, 1086, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.message.order_draft_id_empty", "79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 32, 1085, 1077, 32, 1091, 1082, 1072, 1079, 1072, 1085, 46, 32, 1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1086, 1090, 1084, 1077, 1085, 1105, 1085, 46"
    AddSafe "enrollment.ribbon.prompt.order_draft_id", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 32, 1087, 1088, 1086, 1077, 1082, 1090, 1072, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 58"
    AddSafe "enrollment.default.achievement_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1079, 1072, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 32, 1074, " & _
        "32, 1089, 1083, 1091, 1078, 1073, 1077, 32, 47, 32, 1084, 1077, 1076, 1072, 1083, 1100"
    AddSafe "enrollment.default.class_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1079, 1072, 32, 1082, 1083, 1072, 1089, 1089, 1085, 1091, 1102, 32, 1082, 1074, 1072, 1083, 1080, 1092, 1080, 1082, 1072, " & _
        "1094, 1080, 1102"
    AddSafe "enrollment.default.fizo_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1079, 1072, 32, 1091, 1088, 1086, 1074, 1077, 1085, 1100, 32, 1092, 1080, 1079, 1080, 1095, 1077, 1089, 1082, 1086, 1081, 32, " & _
        "1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1083, 1077, 1085, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.default.lift_basis", _
        "1042, 32, 1089, 1074, 1103, 1079, 1080, 32, 1089, 32, 1087, 1077, 1088, 1077, 1077, 1079, 1076, 1086, 1084, 32, 1082, 32, 1085, 1086, 1074, 1086, 1084, 1091, 32, 1084, 1077, " & _
        "1089, 1090, 1091, 32, 1089, 1083, 1091, 1078, 1073, 1099"
    AddSafe "enrollment.default.per_diem_basis", _
        "1042, 32, 1089, 1074, 1103, 1079, 1080, 32, 1089, 32, 1087, 1077, 1088, 1077, 1077, 1079, 1076, 1086, 1084, 32, 1082, 32, 1085, 1086, 1074, 1086, 1084, 1091, 32, 1084, 1077, " & _
        "1089, 1090, 1091, 32, 1089, 1083, 1091, 1078, 1073, 1099"
    AddSafe "enrollment.default.preferential_basis", _
        "1051, 1100, 1075, 1086, 1090, 1085, 1072, 1103, 32, 1074, 1099, 1089, 1083, 1091, 1075, 1072, 32, 49, 44, 53, 32, 1087, 1086, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, " & _
        "1080, 1102"
    AddSafe "enrollment.default.premium_basis", _
        "1055, 1088, 1077, 1084, 1080, 1103, 32, 1079, 1072, 32, 1076, 1086, 1073, 1088, 1086, 1089, 1086, 1074, 1077, 1089, 1090, 1085, 1086, 1077, 32, 1080, 32, 1101, 1092, 1092, 1077, " & _
        "1082, 1090, 1080, 1074, 1085, 1086, 1077, 32, 1080, 1089, 1087, 1086, 1083, 1085, 1077, 1085, 1080, 1077, 32, 1086, 1073, 1103, 1079, 1072, 1085, 1085, 1086, 1089, 1090, 1077, " & _
        "1081"
    AddSafe "enrollment.default.secrecy_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1079, 1072, 32, 1088, 1072, 1073, 1086, 1090, 1091, 32, 1089, 1086, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 1084, " & _
        "1080, 44, 32, 1089, 1086, 1089, 1090, 1072, 1074, 1083, 1103, 1102, 1097, 1080, 1084, 1080, 32, 1075, 1086, 1089, 1091, 1076, 1072, 1088, 1089, 1090, 1074, 1077, 1085, 1085, " & _
        "1091, 1102, 32, 1090, 1072, 1081, 1085, 1091"
    AddSafe "enrollment.default.std_contract430_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1079, 1072, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 32, 1074, " & _
        "32, 1089, 1083, 1091, 1078, 1073, 1077, 32, 1087, 1086, 32, 52, 51, 48, 32, 1044, 1057, 1055"
    AddSafe "enrollment.default.std_duty_basis", _
        "1045, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1082, 32, 1076, 1077, 1085, 1077, 1078, 1085, 1086, " & _
        "1084, 1091, 32, 1076, 1086, 1074, 1086, 1083, 1100, 1089, 1090, 1074, 1080, 1102, 32, 1087, 1086, 32, 1079, 1072, 1085, 1080, 1084, 1072, 1077, 1084, 1086, 1081, 32, 1076, 1086, " & _
        "1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.default.std_special_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1079, 1072, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1103, 32, 1074, 1086, 1077, 1085, " & _
        "1085, 1086, 1081, 32, 1089, 1083, 1091, 1078, 1073, 1099"
    AddSafe "enrollment.default.std_tariff_basis", _
        "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1087, 1086, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1103, 1084, 32, 49, 45, 52, 32, 1090, 1072, 1088, 1080, 1092, " & _
        "1085, 1099, 1093, 32, 1088, 1072, 1079, 1088, 1103, 1076, 1086, 1074"
    AddSafe "enrollment.form.button.check", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1080, 32, 1087, 1086, 1082, 1072, 1079, 1072, 1090, 1100"
    AddSafe "enrollment.form.button.export", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 87, 111, 114, 100"
    AddSafe "enrollment.form.button.load_from_search", "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1080, 1079, 32, 1087, 1086, 1080, 1089, 1082, 1072"
    AddSafe "enrollment.form.button.load_from_staff", "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1080, 1079, 32, 1096, 1090, 1072, 1090, 1072"
    AddSafe "enrollment.form.button.pick_from_staff", "1042, 1099, 1073, 1088, 1072, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1080, 1079, 32, 1096, 1090, 1072, 1090, 1072"
    AddSafe "enrollment.form.button.save", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100"
    AddSafe "enrollment.form.button.save_generate", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1080, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "enrollment.form.button.save_continue_package", "1057, 1083, 1077, 1076, 1091, 1102, 1097, 1080, 1081, 32, 1074, 32, 1087, 1072, 1082, 1077, 1090, 1077"
    AddSafe "enrollment.form.error.export", _
        "1054, 1096, 1080, 1073, 1082, 1072, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1072, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 32, 1086, 32, 1079, 1072, 1095, 1080, 1089, " & _
        "1083, 1077, 1085, 1080, 1080, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.form.error.employee_not_found", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 1077, 32, 34, 1064, 1090, 1072, 1090, 34, 46"
    AddSafe "enrollment.form.error.load_employee", _
        "1054, 1096, 1080, 1073, 1082, 1072, 32, 1079, 1072, 1075, 1088, 1091, 1079, 1082, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 58, 32, 123, 101, 114, " & _
        "114, 111, 114, 125"
    AddSafe "enrollment.form.error.refresh", _
        "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, " & _
        "1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.form.error.save", _
        "1054, 1096, 1080, 1073, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1103, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, 1095, " & _
        "1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.form.error.continue_row_required", "1057, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1077, 32, 1090, 1077, 1082, 1091, 1097, 1091, 1102, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 44, 32, 1095, 1090, 1086, 1073, 1099, 32, 1087, 1088, 1086, 1076, 1086, 1083, 1078, 1080, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090, 46"
    AddSafe "enrollment.form.error.save_generate", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1103, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1089, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.form.error.search", _
        "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1086, 1080, 1089, 1082, 1072, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 58, 32, 123, 101, 114, 114, 111, 114, " & _
        "125"
    AddSafe "enrollment.form.message.exported", "1055, 1072, 1082, 1077, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 32, 40, 123, 115, 99, 111, 112, 101, 125, 41, 46, 123, 110, 108, 125, 1060, 1072, 1081, 1083, 58, 32, 123, 112, 97, 116, 104, 125"
    AddSafe "enrollment.form.message.export_blocked", "87, 111, 114, 100, 45, 1087, 1088, 1080, 1082, 1072, 1079, 32, 1085, 1077, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 46, 123, 110, 108, 125, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.form.message.package_next", "1057, 1083, 1077, 1076, 1091, 1102, 1097, 1080, 1081, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1081, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1083, 1077, 1085, 46, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125"
    AddSafe "enrollment.form.prompt.generate_after_save", "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 46, 32, 1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1089, 1077, 1081, 1095, 1072, 1089, 63"
    AddSafe "enrollment.form.prompt.continue_package", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1080, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1089, 1083, 1077, 1076, 1091, 1102, 1097, 1077, 1075, 1086, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1077, 1075, 1086, 32, 1101, 1090, 1086, 1075, 1086, 32, 1087, 1072, 1082, 1077, 1090, 1072, 63"
    AddSafe "enrollment.form.message.saved", _
        "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 32, " & _
        "1074, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 123, 114, 111, 119, 125, 46, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125, 46"
    AddSafe "enrollment.form.message.saved_generated", "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 123, 114, 111, 119, 125, 46, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125, 46, 123, 110, 108, 125, 1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1083, 1077, 1085, 1086, 32, 1074, 1099, 1087, 1083, 1072, 1090, 58, 32, 123, 99, 111, 117, 110, 116, 125, 46"
    AddSafe "enrollment.form.status.exported", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 32, 1087, 1072, 1082, 1077, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 58, 32, 123, 115, 99, 111, 112, 101, 125, 46"
    AddSafe "enrollment.form.status.export_blocked", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1079, 1072, 1073, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1072, 1085, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1079, 1072, 1084, 1077, 1095, 1072, 1085, 1080, 1103, 32, 1085, 1072, 32, 1074, 1082, 1083, 1072, 1076, 1082, 1077, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 1072, 46"
    AddSafe "enrollment.form.status.package_next", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1083, 1077, 1085, 1072, 32, 1085, 1086, 1074, 1072, 1103, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1074, 32, 1087, 1072, 1082, 1077, 1090, 1077, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125, 46, 32, 1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 32, 1086, 32, 1089, 1083, 1077, 1076, 1091, 1102, 1097, 1077, 1084, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1077, 1084, 46"
    AddSafe "enrollment.form.status.saved", "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 46, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125, 46"
    AddSafe "enrollment.form.status.saved_generated", "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 46, 32, 1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1083, 1077, 1085, 1086, 32, 1074, 1099, 1087, 1083, 1072, 1090, 58, 32, 123, 99, 111, 117, 110, 116, 125, 46"
    AddSafe "enrollment.form.status.checked", _
        "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1077, 1085, 1072, 46, 32, " & _
        "1054, 1090, 1082, 1088, 1086, 1081, 1090, 1077, 32, 1089, 1090, 1088, 1072, 1085, 1080, 1094, 1091, 32, 39, 1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1080, 32, 87, " & _
        "111, 114, 100, 39, 46"
    AddSafe "enrollment.form.status.employee_loaded", _
        "1044, 1072, 1085, 1085, 1099, 1077, 32, 1080, 1079, 32, 1083, 1080, 1089, 1090, 1072, 32, 39, 1064, 1090, 1072, 1090, 39, 32, 1079, 1072, 1075, 1088, 1091, 1078, 1077, 1085, " & _
        "1099, 46, 32, 1055, 1088, 1080, 32, 1085, 1077, 1086, 1073, 1093, 1086, 1076, 1080, 1084, 1086, 1089, 1090, 1080, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 32, " & _
        "1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, 32, 1074, 1088, 1091, 1095, 1085, 1091, 1102, 46"
    AddSafe "enrollment.form.status.preview_found", "1053, 1072, 1081, 1076, 1077, 1085, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 58, 32, 123, 102, 105, 111, 125"
    AddSafe "enrollment.form.status.ready_to_pick", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1080, 1079, 32, 1083, 1080, 1089, 1090, 1072, 32, 34, 1064, 1090, 1072, 1090, 34, 32, 1080, 1083, 1080, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, 32, 1074, 1088, 1091, 1095, 1085, 1091, 1102, 46, 32, 1055, 1086, 1089, 1083, 1077, 32, 1074, 1099, 1073, 1086, 1088, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1089, 1090, 1088, 1072, 1085, 1080, 1094, 1099, 32, 1084, 1072, 1089, 1090, 1077, 1088, 1072, 46"
    AddSafe "enrollment.form.status.ready_to_search", _
        "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1060, 1048, 1054, 44, 32, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 32, 1080, 1083, 1080, 32, 1090, " & _
        "1072, 1073, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 46, 32, 1055, 1086, 1089, 1083, 1077, 32, 1074, 1099, 1073, 1086, 1088, 1072, 32, 1087, 1088, " & _
        "1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, 32, 1085, 1072, 32, 1089, 1090, 1088, 1072, 1085, 1080, 1094, 1072, 1093, 32, 1084, " & _
        "1072, 1089, 1090, 1077, 1088, 1072, 46"
    AddSafe "enrollment.form.search.tip", "1042, 1074, 1077, 1076, 1080, 1090, 1077, 32, 1060, 1048, 1054, 44, 32, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1080, 1083, 1080, 32, 1090, 1072, 1073, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 46"
    AddSafe "enrollment.form.title", "1052, 1072, 1089, 1090, 1077, 1088, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.issue.accept_date_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1087, 1088, 1080, 1085, 1103, 1090, 1080, 1103, 32, 1076, 1077, 1083, 32, " & _
        "1080, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "enrollment.issue.achievement_param_missing", _
        "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1099, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 44, 32, 1085, 1086, 32, " & _
        "1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088, 46"
    AddSafe "enrollment.issue.achievement_amount_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1099, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1088, 1072, 1079, 1084, 1077, 1088, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 46"
    AddSafe "enrollment.issue.arrival_source_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1087, 1091, 1085, 1082, 1090, 32, 1086, 1090, 1073, 1086, 1088, 1072, 32, 47, 32, 1080, 1089, 1090, 1086, " & _
        "1095, 1085, 1080, 1082, 32, 1087, 1088, 1080, 1073, 1099, 1090, 1080, 1103, 46"
    AddSafe "enrollment.issue.assignment_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1099, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 32, 1086, 32, 1087, 1088, 1077, 1076, 1087, 1080, 1089, " & _
        "1072, 1085, 1080, 1080, 32, 47, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1080, 32, 1087, 1088, 1080, 1073, 1099, 1090, 1080, 1103, 46"
    AddSafe "enrollment.issue.bank_account_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1083, 1080, 1094, 1077, 1074, 1086, 1081, 32, 47, 32, 1073, 1072, 1085, 1082, 1086, 1074, 1089, 1082, 1080, " & _
        "1081, 32, 1089, 1095, 1105, 1090, 46"
    AddSafe "enrollment.issue.bank_name_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1073, 1072, 1085, 1082, " & _
        "1072, 46"
    AddSafe "enrollment.issue.basis_section1_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1086, 1073, 1097, 1080, 1081, 32, 1073, 1083, 1086, 1082, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, " & _
        "1081, 32, 1076, 1083, 1103, 32, 167, 49, 46"
    AddSafe "enrollment.issue.basis_section2_missing", _
        "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1045, 1044, 1042, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1073, 1083, " & _
        "1086, 1082, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1081, 32, 1076, 1083, 1103, 32, 167, 50, 46"
    AddSafe "enrollment.issue.class_param_missing", _
        "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1082, 1083, 1072, 1089, 1089, 1085, 1086, 1089, 1090, 1100, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, " & _
        "1083, 1085, 1077, 1085, 32, 1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088, 46"
    AddSafe "enrollment.issue.class_percent_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1082, 1083, 1072, 1089, 1089, 1085, 1086, 1089, 1090, 1100, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1105, 1085, 32, 1088, 1072, 1079, 1084, 1077, 1088, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080, 46"
    AddSafe "enrollment.issue.contract_basis_missing", _
        "1044, 1083, 1103, 32, 1045, 1044, 1042, 32, 1078, 1077, 1083, 1072, 1090, 1077, 1083, 1100, 1085, 1086, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1086, 1089, " & _
        "1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1082, 1086, 1085, 1090, 1088, 1072, 1082, 1090, 1072, 32, 47, 32, 1085, 1086, 1088, 1084, 1072, 1090, 1080, 1074, 1085, 1099, 1081, " & _
        "32, 1073, 1083, 1086, 1082, 46"
    AddSafe "enrollment.issue.edv_contract_basis_required", "1044, 1083, 1103, 32, 1045, 1044, 1042, 32, 1085, 1091, 1078, 1085, 1086, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1082, 1086, 1085, 1090, 1088, 1072, 1082, 1090, 1072, 32, 47, 32, 1085, 1086, 1088, 1084, 1072, 1090, 1080, 1074, 1085, 1099, 1081, 32, 1073, 1083, 1086, 1082, 46"
    AddSafe "enrollment.issue.payment_field_missing", "1044, 1083, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 108, 97, 98, 101, 108, 125, 34, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1087, 1086, 1083, 1077, 32, 34, 123, 102, 105, 101, 108, 100, 125, 34, 46"
    AddSafe "enrollment.issue.duty_start_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1074, 1089, 1090, 1091, 1087, 1083, 1077, 1085, 1080, 1103, 32, 1074, 32, " & _
        "1080, 1089, 1087, 1086, 1083, 1085, 1077, 1085, 1080, 1077, 32, 1086, 1073, 1103, 1079, 1072, 1085, 1085, 1086, 1089, 1090, 1077, 1081, 46"
    AddSafe "enrollment.issue.enroll_date_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 46"
    AddSafe "enrollment.issue.fio_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1060, 1048, 1054, 46"
    AddSafe "enrollment.issue.staff_mismatch", _
        "1044, 1072, 1085, 1085, 1099, 1077, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1086, 1090, 1083, 1080, 1095, 1072, 1102, 1090, 1089, 1103, 32, 1086, 1090, 32, " & _
        "1083, 1080, 1089, 1090, 1072, 32, 39, 1064, 1090, 1072, 1090, 39, 58, 32, 123, 102, 105, 101, 108, 100, 125, 58, 32, 39, 123, 118, 97, 108, 117, 101, 125, 39, 32, " & _
        "60, 62, 32, 39, 123, 115, 116, 97, 102, 102, 125, 39, 46"
    AddSafe "enrollment.issue.fizo_param_missing", _
        "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1086, 32, 1060, 1048, 1047, 1054, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1087, " & _
        "1072, 1088, 1072, 1084, 1077, 1090, 1088, 46"
    AddSafe "enrollment.issue.fizo_percent_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1086, 32, 1060, 1048, 1047, 1054, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1105, 1085, 32, 1088, 1072, 1079, 1084, 1077, 1088, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080, 46"
    AddSafe "enrollment.issue.inn_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1048, 1053, 1053, 46"
    AddSafe "enrollment.issue.order_date_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 46"
    AddSafe "enrollment.issue.order_draft_warning", _
        "79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 32, 1087, 1091, 1089, 1090, 46, 32, 1044, 1083, 1103, 32, 1087, 1072, 1082, 1077, 1090, 1085, 1086, 1075, 1086, 32, 1101, " & _
        "1082, 1089, 1087, 1086, 1088, 1090, 1072, 32, 1085, 1091, 1078, 1085, 1086, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1080, 1076, 1077, 1085, 1090, 1080, " & _
        "1092, 1080, 1082, 1072, 1090, 1086, 1088, 32, 1087, 1088, 1086, 1077, 1082, 1090, 1072, 46"
    AddSafe "enrollment.ribbon.error.clear", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1086, 1095, 1080, 1089, 1090, 1082, 1080, 32, 1084, 1072, 1089, 1090, 1077, 1088, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.export", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1072, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 32, 1086, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1080, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.open_form", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1103, 32, 1084, 1072, 1089, 1090, 1077, 1088, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.open_sheet", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1103, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.open_selected", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1080, 1103, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1081, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.preview", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.refresh", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1086, 1073, 1085, 1086, 1074, 1083, 1077, 1085, 1080, 1103, 32, 1087, 1088, 1077, 1076, 1083, 1086, 1078, 1077, 1085, 1080, 1081, 32, 1087, 1086, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1102, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.save", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1080, 1103, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.package_next", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1080, 32, 1089, 1083, 1077, 1076, 1091, 1102, 1097, 1077, 1081, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1087, 1072, 1082, 1077, 1090, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.export_selected", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1072, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1087, 1086, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1081, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.transfer", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1080, 1079, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.error.validate", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.ribbon.exported", "1055, 1072, 1082, 1077, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 32, 40, 123, 115, 99, 111, 112, 101, 125, 41, 46, 123, 110, 108, 125, 1060, 1072, 1081, 1083, 58, 32, 123, 112, 97, 116, 104, 125"
    AddSafe "enrollment.ribbon.saved", "1050, 1072, 1088, 1090, 1086, 1095, 1082, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 123, 114, 111, 119, 125, 46, 123, 110, 108, 125, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125"
    AddSafe "enrollment.ribbon.package_next", "1057, 1083, 1077, 1076, 1091, 1102, 1097, 1080, 1081, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1081, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1083, 1077, 1085, 46, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 58, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125"
    AddSafe "enrollment.ribbon.selected_loaded", "1057, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125, 32, 1079, 1072, 1075, 1088, 1091, 1078, 1077, 1085, 1072, 32, 1074, 32, 1084, 1072, 1089, 1090, 1077, 1088, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 46"
    AddSafe "enrollment.word.scope.package", "1055, 1072, 1082, 1077, 1090, 32, 123, 100, 114, 97, 102, 116, 73, 100, 125, 44, 32, 1089, 1090, 1088, 1086, 1082, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "enrollment.word.scope.single", "1057, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125"
    AddSafe "enrollment.issue.order_issuer_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1087, 1086, 1083, 1077, 32, 39, 1082, 1077, 1084, 32, 1080, 1079, 1076, 1072, 1085, 32, 1087, 1088, " & _
        "1080, 1082, 1072, 1079, 39, 46"
    AddSafe "enrollment.issue.order_number_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1085, 1086, 1084, 1077, 1088, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 46"
    AddSafe "enrollment.issue.passport_date_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1074, 1099, 1076, 1072, 1095, 1080, 32, 1087, 1072, 1089, 1087, 1086, 1088, " & _
        "1090, 1072, 46"
    AddSafe "enrollment.issue.passport_issuer_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1087, 1086, 1083, 1077, 32, 39, 1082, 1077, 1084, 32, 1074, 1099, 1076, 1072, 1085, 32, 1087, 1072, " & _
        "1089, 1087, 1086, 1088, 1090, 39, 46"
    AddSafe "enrollment.issue.passport_number_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1085, 1086, 1084, 1077, 1088, 32, 1087, 1072, 1089, 1087, 1086, 1088, 1090, 1072, 46"
    AddSafe "enrollment.issue.passport_series_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1089, 1077, 1088, 1080, 1103, 32, 1087, 1072, 1089, 1087, 1086, 1088, 1090, 1072, 46"
    AddSafe "enrollment.issue.personal_number_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 46"
    AddSafe "enrollment.issue.position_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1096, 1090, 1072, 1090, 1085, 1072, 1103, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 46"
    AddSafe "enrollment.issue.position_salary_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1086, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "enrollment.issue.premium_basis_missing", _
        "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1087, 1088, 1077, 1084, 1080, 1103, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, " & _
        "1086, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1087, 1088, 1077, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103, 46"
    AddSafe "enrollment.issue.premium_end_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1087, 1088, 1077, " & _
        "1084, 1080, 1080, 46"
    AddSafe "enrollment.issue.rank_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1077, 32, 1079, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "enrollment.issue.report_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1099, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 32, 1086, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1077, " & _
        "32, 47, 32, 1088, 1077, 1075, 1080, 1089, 1090, 1088, 1072, 1094, 1080, 1080, 46"
    AddSafe "enrollment.issue.secrecy_param_missing", _
        "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1089, 1077, 1082, 1088, 1077, 1090, 1085, 1086, 1089, 1090, 1100, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, " & _
        "1086, 1083, 1085, 1077, 1085, 32, 1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088, 46"
    AddSafe "enrollment.issue.secrecy_percent_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1089, 1077, 1082, 1088, 1077, 1090, 1085, 1086, 1089, 1090, 1100, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1105, 1085, 32, 1088, 1072, 1079, 1084, 1077, 1088, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080, 46"
    AddSafe "enrollment.issue.section_missing", _
        "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1087, 1086, 1076, 1088, 1072, 1079, 1076, 1077, 1083, 1077, 1085, 1080, 1077, 32, 47, 32, 1088, 1072, " & _
        "1079, 1076, 1077, 1083, 32, 1087, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1072, 46"
    AddSafe "enrollment.issue.snils_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1057, 1053, 1048, 1051, 1057, 46"
    AddSafe "enrollment.issue.extra_monthly_amount_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1088, 1072, 1079, 1084, 1077, 1088, 46"
    AddSafe "enrollment.issue.extra_monthly_basis_missing", "1044, 1083, 1103, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1086, 1081, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 35, 123, 105, 110, 100, 101, 120, 125, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "enrollment.issue.extra_monthly_name_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "enrollment.issue.extra_monthly_start_missing", "1044, 1083, 1103, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1086, 1081, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 35, 123, 105, 110, 100, 101, 120, 125, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 32, 1085, 1072, 1095, 1072, 1083, 1072, 46"
    AddSafe "enrollment.issue.extra_onetime_amount_missing", "1044, 1083, 1103, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1086, 1081, 32, 1088, 1072, 1079, 1086, 1074, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 35, 123, 105, 110, 100, 101, 120, 125, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1089, 1091, 1084, 1084, 1072, 46"
    AddSafe "enrollment.issue.extra_onetime_basis_missing", "1044, 1083, 1103, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1086, 1081, 32, 1088, 1072, 1079, 1086, 1074, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 35, 123, 105, 110, 100, 101, 120, 125, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "enrollment.issue.extra_onetime_date_missing", "1044, 1083, 1103, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1086, 1081, 32, 1088, 1072, 1079, 1086, 1074, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 35, 123, 105, 110, 100, 101, 120, 125, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 32, 1076, 1072, 1090, 1072, 46"
    AddSafe "enrollment.issue.extra_onetime_name_missing", "1042, 1082, 1083, 1102, 1095, 1077, 1085, 1072, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 44, 32, 1085, 1086, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1086, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "enrollment.message.suggestions_done", _
        "1055, 1088, 1077, 1076, 1083, 1086, 1078, 1077, 1085, 1080, 1103, 32, 1087, 1086, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1102, 32, 1086, 1073, 1085, 1086, " & _
        "1074, 1083, 1077, 1085, 1099, 46"
    AddSafe "enrollment.message.transfer_done", _
        "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1079, 1072, 1074, 1077, 1088, 1096, 1077, 1085, 1072, 46, 32, 1044, 1086, " & _
        "1073, 1072, 1074, 1083, 1077, 1085, 1086, 32, 1089, 1090, 1088, 1086, 1082, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "enrollment.message.validation_done", _
        "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1083, 1080, 1089, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1079, 1072, 1074, 1077, " & _
        "1088, 1096, 1077, 1085, 1072, 46, 32, 1057, 1090, 1088, 1086, 1082, 32, 1089, 32, 1079, 1072, 1084, 1077, 1095, 1072, 1085, 1080, 1103, 1084, 1080, 58, 32, 123, 99, 111, 117, " & _
        "110, 116, 125"
    AddSafe "enrollment.message.validation_error", _
        "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1077, 32, 1083, 1080, 1089, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, " & _
        "1083, 1077, 1085, 1080, 1103, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "enrollment.message.active_row_required", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1085, 1091, 1102, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 1077, 32, 39, 1047, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1077, 39, 46"
    AddSafe "enrollment.field.amount", "1088, 1072, 1079, 1084, 1077, 1088"
    AddSafe "enrollment.field.basis", "1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.basis_section2", "1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1076, 1083, 1103, 32, 167, 50"
    AddSafe "enrollment.field.contract_basis", "1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1082, 1086, 1085, 1090, 1088, 1072, 1082, 1090, 1072"
    AddSafe "enrollment.field.date", "1076, 1072, 1090, 1072"
    AddSafe "enrollment.field.extra_monthly_name_fallback", "1044, 1086, 1087, 46, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly_name_short", "1045, 1078, 1077, 1084, 1077, 1089, 46, 32, 35, 123, 105, 110, 100, 101, 120, 125, 58, 32, 1074, 1080, 1076"
    AddSafe "enrollment.field.extra_onetime_name_fallback", "1044, 1086, 1087, 46, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_onetime_name_short", "1056, 1072, 1079, 1086, 1074, 1072, 1103, 32, 35, 123, 105, 110, 100, 101, 120, 125, 58, 32, 1074, 1080, 1076"
    AddSafe "enrollment.field.name", "1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.param", "1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088"
    AddSafe "enrollment.field.premium", "1055, 1088, 1077, 1084, 1080, 1103"
    AddSafe "enrollment.field.premium_end", "1076, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1087, 1088, 1077, 1084, 1080, 1080"
    AddSafe "enrollment.field.edv_enabled", "1045, 1044, 1042, 32, 52, 48, 48, 48, 48, 48"
    AddSafe "enrollment.field.lift_enabled", "1055, 1086, 1076, 1098, 1105, 1084, 1085, 1086, 1077, 32, 1087, 1086, 1089, 1086, 1073, 1080, 1077"
    AddSafe "enrollment.field.per_diem_enabled", "1057, 1091, 1090, 1086, 1095, 1085, 1099, 1077"
    AddSafe "enrollment.field.start", "1076, 1072, 1090, 1072, 32, 1085, 1072, 1095, 1072, 1083, 1072"
    AddSafe "enrollment.page.advanced", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "enrollment.page.docs", "1044, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099, 32, 1080, 32, 1076, 1072, 1090, 1099"
    AddSafe "enrollment.page.employee", "1042, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1081"
    AddSafe "enrollment.page.extras", "1048, 1085, 1099, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "enrollment.page.monthly", "1045, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1099, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "enrollment.page.onetime", "1056, 1072, 1079, 1086, 1074, 1099, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1080, 32, 1088, 1077, 1082, 1074, 1080, 1079, 1080, 1090, 1099"
    AddSafe "enrollment.page.preview", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1080, 32, 1090, 1077, 1082, 1089, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "enrollment.payment.note", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1086, 32, 1080, 1079, 32, 1083, 1080, 1089, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, " & _
        "1080, 1103"
    AddSafe "enrollment.preview.issues", "1047, 1072, 1084, 1077, 1095, 1072, 1085, 1080, 1103"
    AddSafe "enrollment.preview.personal", "1048, 1084, 1077, 1085, 1085, 1099, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "enrollment.preview.section1", "1058, 1077, 1082, 1089, 1090, 32, 167, 49"
    AddSafe "enrollment.preview.section2", "1058, 1077, 1082, 1089, 1090, 32, 167, 50"
    AddSafe "enrollment.preview.standard", "1057, 1090, 1072, 1085, 1076, 1072, 1088, 1090, 1085, 1099, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "enrollment.preview.status", "1057, 1090, 1072, 1090, 1091, 1089"
    AddSafe "enrollment.preview.word_ready", "87, 111, 114, 100, 82, 101, 97, 100, 121"
    AddSafe "enrollment.status.blocked", "1041, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1072, 1085, 1086"
    AddSafe "enrollment.status.ready", "1043, 1086, 1090, 1086, 1074, 1086"
    AddSafe "enrollment.status.warning", "1055, 1088, 1077, 1076, 1091, 1087, 1088, 1077, 1078, 1076, 1077, 1085, 1080, 1077"
    AddSafe "enrollment.std.contract430", "52, 51, 48, 32, 1044, 1057, 1055"
    AddSafe "enrollment.std.duty", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.std.special", "1054, 1089, 1086, 1073, 1099, 1077, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1103"
    AddSafe "enrollment.std.tariff", "49, 45, 52, 32, 1090, 1072, 1088, 1080, 1092, 1085, 1099, 1081, 32, 1088, 1072, 1079, 1088, 1103, 1076"
    AddSafe "enrollment.word.conflict.order_date", "1044, 1072, 1090, 1072, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "enrollment.word.conflict.order_issuer", "1050, 1077, 1084, 32, 1080, 1079, 1076, 1072, 1085, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "enrollment.word.conflict.order_number", "1053, 1086, 1084, 1077, 1088, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "enrollment.word.conflict.unit", "1042, 1086, 1080, 1085, 1089, 1082, 1072, 1103, 32, 1095, 1072, 1089, 1090, 1100, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1077"
    AddSafe "enrollment.word.error.not_ready", "1053, 1077, 1074, 1086, 1079, 1084, 1086, 1078, 1085, 1086, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 87, 111, 114, 100, 45, 1087, 1088, 1080, 1082, 1072, 1079, 58, 32, 1074, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1099, 1093, 32, 1089, 1090, 1088, 1086, 1082, 1072, 1093, 32, 1077, 1089, 1090, 1100, 32, 1085, 1077, 1079, 1072, 1082, 1088, 1099, 1090, 1099, 1077, 32, 1086, 1073, 1103, 1079, 1072, 1090, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1079, 1072, 1084, 1077, 1095, 1072, 1085, 1080, 1103, 46"
    AddSafe "enrollment.word.error.row_prefix", "1057, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125"
    AddSafe "enrollment.word.core.accept_text", _
        "1089, 32, 123, 100, 97, 116, 101, 125, 32, 1087, 1086, 1083, 1072, 1075, 1072, 1090, 1100, 32, 1087, 1088, 1080, 1085, 1103, 1074, 1096, 1080, 1084, 32, 1076, 1077, 1083, 1072, " & _
        "32, 1080, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100"
    AddSafe "enrollment.word.core.arrived_from", "1087, 1088, 1080, 1073, 1099, 1074, 1096, 1077, 1075, 1086"
    AddSafe "enrollment.word.core.assigned_by", "1085, 1072, 1079, 1085, 1072, 1095, 1077, 1085, 1085, 1086, 1075, 1086"
    AddSafe "enrollment.word.core.duty_text", _
        "1080, 32, 1074, 1089, 1090, 1091, 1087, 1080, 1074, 1096, 1080, 1084, 32, 1074, 32, 1080, 1089, 1087, 1086, 1083, 1085, 1077, 1085, 1080, 1077, 32, 1086, 1073, 1103, 1079, 1072, " & _
        "1085, 1085, 1086, 1089, 1090, 1077, 1081, 32, 1089, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "enrollment.word.core.enroll_prefix", "1089"
    AddSafe "enrollment.word.core.enroll_text", _
        "1079, 1072, 1095, 1080, 1089, 1083, 1080, 1090, 1100, 32, 1074, 32, 1089, 1087, 1080, 1089, 1082, 1080, 32, 1083, 1080, 1095, 1085, 1086, 1075, 1086, 32, 1089, 1086, 1089, 1090, " & _
        "1072, 1074, 1072"
    AddSafe "enrollment.word.core.from", "1086, 1090"
    AddSafe "enrollment.word.core.order_word", "1087, 1088, 1080, 1082, 1072, 1079, 1086, 1084"
    AddSafe "enrollment.word.core.to_position", "1085, 1072, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1091, 1102, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100"
    AddSafe "enrollment.word.core.vus", "1042, 1059, 1057"
    AddSafe "enrollment.word.error.group_conflict", _
        "1053, 1077, 1074, 1086, 1079, 1084, 1086, 1078, 1085, 1086, 32, 1089, 1086, 1073, 1088, 1072, 1090, 1100, 32, 1086, 1076, 1080, 1085, 32, 1087, 1088, 1080, 1082, 1072, 1079, 32, " & _
        "1087, 1086, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100, 32, 1080, 1079, 45, 1079, 1072, 32, 1082, 1086, 1085, 1092, 1083, 1080, 1082, 1090, 1086, 1074, 58"
    AddSafe "enrollment.word.error.no_rows", _
        "1053, 1077, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1099, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1076, 1083, " & _
        "1103, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1072, 46"
    AddSafe "enrollment.word.header.city_prefix", "1075, 46"
    AddSafe "enrollment.word.header.no", "8470"
    AddSafe "enrollment.word.header.year_short", "1075, 46"
    AddSafe "enrollment.word.monthly.std_contract430", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1079, 1072, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 32, 1074, 32, 1089, 1083, 1091, 1078, 1073, 1077, " & _
        "32, 1087, 1086, 32, 52, 51, 48, 32, 1044, 1057, 1055, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077, 32, 123, 112, 101, 114, 99, 101, 110, 116, 125, 37, 46"
    AddSafe "enrollment.word.monthly.std_duty", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1082, 32, 1076, 1077, 1085, 1077, 1078, 1085, 1086, 1084, 1091, 32, 1076, 1086, 1074, 1086, 1083, 1100, 1089, 1090, 1074, 1080, 1102, 32, 1074, 32, 1088, 1072, 1079, " & _
        "1084, 1077, 1088, 1077, 32, 123, 112, 101, 114, 99, 101, 110, 116, 125, 37, 32, 1086, 1082, 1083, 1072, 1076, 1072, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, " & _
        "1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "enrollment.word.monthly.std_special", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1079, 1072, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1103, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1081, 32, 1089, 1083, 1091, " & _
        "1078, 1073, 1099, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077, 32, 123, 112, 101, 114, 99, 101, 110, 116, 125, 37, 32, 1086, 1082, 1083, 1072, 1076, 1072, 32, 1087, " & _
        "1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "enrollment.word.monthly.std_tariff", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1087, 1086, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1103, 1084, 32, 49, 45, 52, 32, 1090, 1072, 1088, 1080, 1092, 1085, 1099, 1093, 32, 1088, 1072, 1079, " & _
        "1088, 1103, 1076, 1086, 1074, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077, 32, 123, 112, 101, 114, 99, 101, 110, 116, 125, 37, 32, 1086, 1082, 1083, 1072, 1076, 1072, " & _
        "32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "enrollment.word.onetime.default_lift_amount", "49, 32, 1054, 1044, 1057"
    AddSafe "enrollment.word.onetime.default_per_diem_amount", "49, 32, 1089, 1091, 1090, 1082, 1080"
    AddSafe "enrollment.word.onetime.header", "1042, 1099, 1087, 1083, 1072, 1090, 1080, 1090, 1100, 58"
    AddSafe "enrollment.word.onetime.lift", "1087, 1086, 1076, 1098, 1105, 1084, 1085, 1086, 1077, 32, 1087, 1086, 1089, 1086, 1073, 1080, 1077, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.onetime.per_diem", "1089, 1091, 1090, 1086, 1095, 1085, 1099, 1077, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.onetime.per_diem_days_prefix", "1079, 1072"
    AddSafe "enrollment.word.onetime.per_diem_days_suffix", "1089, 1091, 1090, 46"
    AddSafe "enrollment.word.personal.achievement", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1079, 1072, 32, 1086, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 32, 1074, 32, 1089, 1083, 1091, 1078, 1073, 1077, " & _
        "32, 47, 32, 1084, 1077, 1076, 1072, 1083, 1100"
    AddSafe "enrollment.word.personal.amount_prefix", "1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.personal.class", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1079, 1072, 32, 1082, 1083, 1072, 1089, 1089, 1085, 1091, 1102, 32, 1082, 1074, 1072, 1083, 1080, 1092, 1080, 1082, 1072, 1094, 1080, 1102"
    AddSafe "enrollment.word.personal.fizo", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1079, 1072, 32, 1091, 1088, 1086, 1074, 1077, 1085, 1100, 32, 1092, 1080, 1079, 1080, 1095, 1077, 1089, 1082, 1086, 1081, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, " & _
        "1074, 1083, 1077, 1085, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.word.personal.secrecy", _
        "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1091, 32, 1079, 1072, 32, 1088, 1072, 1073, 1086, 1090, 1091, 32, 1089, 1086, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 1084, 1080, 44, 32, 1089, 1086, 1089, 1090, " & _
        "1072, 1074, 1083, 1103, 1102, 1097, 1080, 1084, 1080, 32, 1075, 1086, 1089, 1091, 1076, 1072, 1088, 1089, 1090, 1074, 1077, 1085, 1085, 1091, 1102, 32, 1090, 1072, 1081, 1085, " & _
        "1091"
    AddSafe "enrollment.word.placeholder.position_salary", "91, 1091, 1082, 1072, 1079, 1072, 1090, 1100, 32, 1086, 1082, 1083, 1072, 1076, 93"
    AddSafe "enrollment.word.placeholder.rank_salary", "91, 1091, 1082, 1072, 1079, 1072, 1090, 1100, 32, 1086, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1079, 1074, 1072, 1085, 1080, 1102, 93"
    AddSafe "enrollment.word.block.core", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1077, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1086, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1077"
    AddSafe "enrollment.word.block.requisites", "1056, 1077, 1082, 1074, 1080, 1079, 1080, 1090, 1099, 32, 1080, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1103"
    AddSafe "enrollment.word.requisites.bank", "1051, 1080, 1094, 1077, 1074, 1086, 1081, 32, 1089, 1095, 1105, 1090, 32, 47, 32, 1073, 1072, 1085, 1082, 58"
    AddSafe "enrollment.word.requisites.basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 58"
    AddSafe "enrollment.word.requisites.birth_date", "1044, 1072, 1090, 1072, 32, 1088, 1086, 1078, 1076, 1077, 1085, 1080, 1103, 58"
    AddSafe "enrollment.word.requisites.birth_place", "1084, 1077, 1089, 1090, 1086, 32, 1088, 1086, 1078, 1076, 1077, 1085, 1080, 1103, 58"
    AddSafe "enrollment.word.requisites.citizenship", "1075, 1088, 1072, 1078, 1076, 1072, 1085, 1089, 1090, 1074, 1086, 58"
    AddSafe "enrollment.word.requisites.inn", "1048, 1053, 1053"
    AddSafe "enrollment.word.requisites.issue_date", "1076, 1072, 1090, 1072, 32, 1074, 1099, 1076, 1072, 1095, 1080, 58"
    AddSafe "enrollment.word.requisites.issued_by", "1074, 1099, 1076, 1072, 1085"
    AddSafe "enrollment.word.requisites.passport_code", "1082, 1086, 1076, 32, 1087, 1086, 1076, 1088, 1072, 1079, 1076, 1077, 1083, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.word.requisites.passport_series", "1055, 1072, 1089, 1087, 1086, 1088, 1090, 32, 1089, 1077, 1088, 1080, 1103"
    AddSafe "enrollment.word.requisites.snils", "1057, 1053, 1048, 1051, 1057"
    AddSafe "enrollment.word.section1.preferential_prefix", "1057"
    AddSafe "enrollment.word.section1.preferential_suffix", "1084, 1077, 1089, 1103, 1094, 1072, 46"
    AddSafe "enrollment.word.section1.preferential_text", _
        "1080, 1089, 1095, 1080, 1089, 1083, 1103, 1090, 1100, 32, 1074, 1099, 1089, 1083, 1091, 1075, 1091, 32, 1083, 1077, 1090, 32, 1085, 1072, 32, 1087, 1077, 1085, 1089, 1080, 1102, " & _
        "32, 1085, 1072, 32, 1083, 1100, 1075, 1086, 1090, 1085, 1099, 1093, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1103, 1093, 44, 32, 1080, 1079, 32, 1088, 1072, 1089, 1095, 1105, " & _
        "1090, 1072, 32, 1086, 1076, 1080, 1085, 32, 1084, 1077, 1089, 1103, 1094, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1081, 32, 1089, 1083, 1091, 1078, 1073, 1099, 32, 1079, 1072"
    AddSafe "enrollment.word.section1.premium_from", "1089"
    AddSafe "enrollment.word.section1.premium_text", _
        "1044, 1086, 1089, 1090, 1086, 1080, 1085, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1086, 1081, 32, 1087, 1088, " & _
        "1077, 1084, 1080, 1080, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.section1.premium_to", "1087, 1086"
    AddSafe "enrollment.word.section1.salary_prefix", "1057"
    AddSafe "enrollment.word.section1.salary_suffix", "1088, 1091, 1073, 46, 32, 1074, 32, 1084, 1077, 1089, 1103, 1094"
    AddSafe "enrollment.word.section1.salary_text", _
        "1091, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1086, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, " & _
        "1083, 1078, 1085, 1086, 1089, 1090, 1080, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.section1.rank_salary_text", _
        "1091, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1086, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1084, 1091, 32, 1079, 1074, 1072, 1085, 1080, 1102, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.section1.tariff_suffix", "1090, 1072, 1088, 1080, 1092, 1085, 1099, 1081, 32, 1088, 1072, 1079, 1088, 1103, 1076"
    AddSafe "enrollment.word.section2.currency", "1088, 1091, 1073, 1083, 1077, 1081, 46"
    AddSafe "enrollment.word.section2.edv_text", _
        "1074, 1099, 1087, 1083, 1072, 1090, 1080, 1090, 1100, 32, 1077, 1076, 1080, 1085, 1086, 1074, 1088, 1077, 1084, 1077, 1085, 1085, 1091, 1102, 32, 1076, 1077, 1085, 1077, 1078, " & _
        "1085, 1091, 1102, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091, 32, 1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "enrollment.word.section2.intro", _
        "1053, 1080, 1078, 1077, 1087, 1086, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1085, 1099, 1084, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, " & _
        "1080, 1084, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1080, 1090, 1100, 32, 1077, 1076, 1080, 1085, 1086, 1074, 1088, 1077, 1084, 1077, 1085, 1085, 1091, 1102, 32, 1076, 1077, " & _
        "1085, 1077, 1078, 1085, 1091, 1102, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091, 58"
    AddSafe "enrollment.word.signature.position_marker", "1050, 1054, 1052, 1040, 1053, 1044, 1048, 1056, 1040"
    AddSafe "enrollment.word.signature.rank.major", "1084, 1072, 1081, 1086, 1088"
    AddSafe "enrollment.word.extra.monthly_prefix", "1059, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1091, 1102, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091"
    AddSafe "enrollment.word.extra.onetime_prefix", "1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1091, 1102, 32, 1088, 1072, 1079, 1086, 1074, 1091, 1102, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091"
    AddSafe "enrollment.field.accept_date", "1044, 1072, 1090, 1072, 32, 1087, 1088, 1080, 1085, 1103, 1090, 1080, 1103, 32, 1076, 1077, 1083, 32, 1080, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.achievement_amount", "37, 32, 47, 32, 1089, 1091, 1084, 1084, 1072"
    AddSafe "enrollment.field.achievement_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1086, 1089, 1086, 1073, 1099, 1093, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1081"
    AddSafe "enrollment.field.achievement_param", "1054, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 32, 47, 32, 1084, 1077, 1076, 1072, 1083, 1100"
    AddSafe "enrollment.field.arrival_source", "1055, 1091, 1085, 1082, 1090, 32, 1086, 1090, 1073, 1086, 1088, 1072, 32, 47, 32, 1080, 1089, 1090, 1086, 1095, 1085, 1080, 1082, 32, 1087, 1088, 1080, 1073, 1099, 1090, 1080, 1103"
    AddSafe "enrollment.field.assignment_info", "1055, 1088, 1077, 1076, 1087, 1080, 1089, 1072, 1085, 1080, 1077, 32, 47, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.bank_account", "1051, 1080, 1094, 1077, 1074, 1086, 1081, 32, 47, 32, 1073, 1072, 1085, 1082, 1086, 1074, 1089, 1082, 1080, 1081, 32, 1089, 1095, 1105, 1090"
    AddSafe "enrollment.field.bank_name", "1041, 1072, 1085, 1082"
    AddSafe "enrollment.field.basis_section1", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1076, 1083, 1103, 32, 167, 49"
    AddSafe "enrollment.field.birth_date", "1044, 1072, 1090, 1072, 32, 1088, 1086, 1078, 1076, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.field.birth_place", "1052, 1077, 1089, 1090, 1086, 32, 1088, 1086, 1078, 1076, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.field.citizenship", "1043, 1088, 1072, 1078, 1076, 1072, 1085, 1089, 1090, 1074, 1086"
    AddSafe "enrollment.field.class_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1082, 1083, 1072, 1089, 1089, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.class_param", "1050, 1083, 1072, 1089, 1089, 1085, 1086, 1089, 1090, 1100"
    AddSafe "enrollment.field.contract_kind", "1055, 1088, 1080, 1079, 1085, 1072, 1082, 32, 1082, 1086, 1085, 1090, 1088, 1072, 1082, 1090, 1072"
    AddSafe "enrollment.field.duty_start_date", "1044, 1072, 1090, 1072, 32, 1074, 1089, 1090, 1091, 1087, 1083, 1077, 1085, 1080, 1103, 32, 1074, 32, 1086, 1073, 1103, 1079, 1072, 1085, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.edv_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1045, 1044, 1042"
    AddSafe "enrollment.field.enroll_date", "1044, 1072, 1090, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.field.extra_monthly_amount", "1056, 1072, 1079, 1084, 1077, 1088"
    AddSafe "enrollment.field.extra_monthly_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly", "1044, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072"
    AddSafe "enrollment.field.extra_monthly_name", "1044, 1086, 1087, 46, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly1_name", "1044, 1086, 1087, 46, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 49, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly2_name", "1044, 1086, 1087, 46, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 50, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly3_name", "1044, 1086, 1087, 46, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 51, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly4_name", "1044, 1086, 1087, 46, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 52, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_monthly_param", "1055, 1072, 1088, 1072, 1084, 1077, 1090, 1088"
    AddSafe "enrollment.field.extra_monthly_start", "1044, 1072, 1090, 1072, 32, 1085, 1072, 1095, 1072, 1083, 1072"
    AddSafe "enrollment.field.extra_onetime_amount", "1057, 1091, 1084, 1084, 1072"
    AddSafe "enrollment.field.extra_onetime_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_onetime_date", "1044, 1072, 1090, 1072"
    AddSafe "enrollment.field.extra_onetime", "1044, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072"
    AddSafe "enrollment.field.extra_onetime_name", "1044, 1086, 1087, 46, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 123, 105, 110, 100, 101, 120, 125, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_onetime1_name", "1044, 1086, 1087, 46, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 49, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_onetime2_name", "1044, 1086, 1087, 46, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 50, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.extra_onetime3_name", "1044, 1086, 1087, 46, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 32, 35, 51, 58, 32, 1085, 1072, 1080, 1084, 1077, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.fio", "1060, 1048, 1054"
    AddSafe "enrollment.field.fizo_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1060, 1048, 1047, 1054"
    AddSafe "enrollment.field.fizo_param", "1060, 1048, 1047, 1054"
    AddSafe "enrollment.field.inn", "1048, 1053, 1053"
    AddSafe "enrollment.field.lift_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1087, 1086, 1076, 1098, 1105, 1084, 1085, 1086, 1075, 1086, 32, 1087, 1086, 1089, 1086, 1073, 1080, 1103"
    AddSafe "enrollment.field.manual_start", "1056, 1091, 1095, 1085, 1072, 1103, 32, 1076, 1072, 1090, 1072, 32, 1089, 1090, 1072, 1088, 1090, 1072"
    AddSafe "enrollment.field.military_unit", "1042, 1086, 1080, 1085, 1089, 1082, 1072, 1103, 32, 1095, 1072, 1089, 1090, 1100"
    AddSafe "enrollment.field.order_date", "1044, 1072, 1090, 1072, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "enrollment.field.order_draft_id", "79, 114, 100, 101, 114, 68, 114, 97, 102, 116, 73, 100"
    AddSafe "enrollment.field.order_issuer", "1050, 1077, 1084, 32, 1080, 1079, 1076, 1072, 1085, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "enrollment.field.order_number", "1053, 1086, 1084, 1077, 1088, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "enrollment.field.passport_code", "1050, 1086, 1076, 32, 1087, 1086, 1076, 1088, 1072, 1079, 1076, 1077, 1083, 1077, 1085, 1080, 1103"
    AddSafe "enrollment.field.passport_issue_date", "1044, 1072, 1090, 1072, 32, 1074, 1099, 1076, 1072, 1095, 1080"
    AddSafe "enrollment.field.passport_issuer", "1050, 1077, 1084, 32, 1074, 1099, 1076, 1072, 1085"
    AddSafe "enrollment.field.passport_number", "1053, 1086, 1084, 1077, 1088, 32, 1087, 1072, 1089, 1087, 1086, 1088, 1090, 1072"
    AddSafe "enrollment.field.passport_series", "1057, 1077, 1088, 1080, 1103, 32, 1087, 1072, 1089, 1087, 1086, 1088, 1090, 1072"
    AddSafe "enrollment.field.per_diem_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1089, 1091, 1090, 1086, 1095, 1085, 1099, 1093"
    AddSafe "enrollment.field.personal_number", "1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088"
    AddSafe "enrollment.field.position", "1064, 1090, 1072, 1090, 1085, 1072, 1103, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100"
    AddSafe "enrollment.field.position_salary", "1054, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.preferential_enabled", "1051, 1100, 1075, 1086, 1090, 1085, 1072, 1103, 32, 1074, 1099, 1089, 1083, 1091, 1075, 1072"
    AddSafe "enrollment.field.preferential_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1083, 1100, 1075, 1086, 1090, 1085, 1086, 1081, 32, 1074, 1099, 1089, 1083, 1091, 1075, 1080"
    AddSafe "enrollment.field.preferential_coeff", "1050, 1086, 1101, 1092, 1092, 1080, 1094, 1080, 1077, 1085, 1090"
    AddSafe "enrollment.field.preferential_start", "1057, 1090, 1072, 1088, 1090, 32, 1083, 1100, 1075, 1086, 1090, 1085, 1086, 1081, 32, 1074, 1099, 1089, 1083, 1091, 1075, 1080"
    AddSafe "enrollment.field.premium_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1087, 1088, 1077, 1084, 1080, 1080"
    AddSafe "enrollment.field.premium_percent", "1055, 1088, 1077, 1084, 1080, 1103, 32, 37"
    AddSafe "enrollment.field.premium_start", "1053, 1072, 1095, 1072, 1083, 1086, 32, 1087, 1088, 1077, 1084, 1080, 1080"
    AddSafe "enrollment.field.prescription_date", "1044, 1072, 1090, 1072, 32, 1087, 1088, 1077, 1076, 1087, 1080, 1089, 1072, 1085, 1080, 1103"
    AddSafe "enrollment.field.prescription_number", "1053, 1086, 1084, 1077, 1088, 32, 1087, 1088, 1077, 1076, 1087, 1080, 1089, 1072, 1085, 1080, 1103"
    AddSafe "enrollment.field.rank", "1042, 1086, 1080, 1085, 1089, 1082, 1086, 1077, 32, 1079, 1074, 1072, 1085, 1080, 1077"
    AddSafe "enrollment.field.rank_salary", "1054, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1079, 1074, 1072, 1085, 1080, 1102"
    AddSafe "enrollment.field.report_date", "1044, 1072, 1090, 1072, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072"
    AddSafe "enrollment.field.report_info", "1056, 1072, 1087, 1086, 1088, 1090, 32, 47, 32, 1088, 1077, 1075, 1080, 1089, 1090, 1088, 1072, 1094, 1080, 1103"
    AddSafe "enrollment.field.report_number", "1053, 1086, 1084, 1077, 1088, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072"
    AddSafe "enrollment.field.requisites_note", "1055, 1088, 1080, 1084, 1077, 1095, 1072, 1085, 1080, 1077, 32, 1087, 1086, 32, 1088, 1077, 1082, 1074, 1080, 1079, 1080, 1090, 1072, 1084"
    AddSafe "enrollment.field.secrecy_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1089, 1077, 1082, 1088, 1077, 1090, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.secrecy_param", "1057, 1077, 1082, 1088, 1077, 1090, 1085, 1086, 1089, 1090, 1100"
    AddSafe "enrollment.field.section", "1056, 1072, 1079, 1076, 1077, 1083, 32, 1087, 1077, 1088, 1089, 1086, 1085, 1072, 1083, 1072"
    AddSafe "enrollment.field.service_category", "1050, 1072, 1090, 1077, 1075, 1086, 1088, 1080, 1103, 32, 1089, 1083, 1091, 1078, 1073, 1099"
    AddSafe "enrollment.field.snils", "1057, 1053, 1048, 1051, 1057"
    AddSafe "enrollment.field.standard_start", "1057, 1090, 1072, 1088, 1090, 32, 1089, 1090, 1072, 1085, 1076, 1072, 1088, 1090, 1085, 1099, 1093, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "enrollment.field.std_duty", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1087, 1086, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.std_special", "1054, 1089, 1086, 1073, 1099, 1077, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1103"
    AddSafe "enrollment.field.std_tariff", "49, 45, 52, 32, 1090, 1072, 1088, 1080, 1092"
    AddSafe "enrollment.field.std_contract430", "52, 51, 48, 32, 1044, 1057, 1055, 32, 47, 32, 1082, 1086, 1085, 1090, 1088, 1072, 1082, 1090"
    AddSafe "enrollment.field.std_contract430_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 52, 51, 48, 32, 1044, 1057, 1055"
    AddSafe "enrollment.field.std_duty_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080, 32, 1087, 1086, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.field.std_special_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1086, 1089, 1086, 1073, 1099, 1093, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1081"
    AddSafe "enrollment.field.std_tariff_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1090, 1072, 1088, 1080, 1092, 1085, 1086, 1081, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080"
    AddSafe "enrollment.field.table_number", "1058, 1072, 1073, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088"
    AddSafe "enrollment.field.tariff", "1058, 1072, 1088, 1080, 1092, 1085, 1099, 1081, 32, 1088, 1072, 1079, 1088, 1103, 1076"
    AddSafe "enrollment.field.vus", "1042, 1059, 1057"
    AddSafe "form.select_employee.message.choose_from_list", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1080, 1079, 32, 1089, 1087, 1080, 1089, 1082, 1072, 46"
    AddSafe "form.select_employee.message.staff_columns_error", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1080, 1090, 1100, 32, 1086, 1073, 1103, 1079, 1072, 1090, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1089, 1090, 1086, 1083, 1073, 1094, 1099, 32, 1083, 1080, 1089, 1090, 1072, 32, 39, 1064, 1090, 1072, 1090, 39, 46"
    AddSafe "payments.type.achievement", "1054, 1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103"
    AddSafe "payments.type.class_qualification", "1050, 1083, 1072, 1089, 1089, 1085, 1072, 1103, 32, 1082, 1074, 1072, 1083, 1080, 1092, 1080, 1082, 1072, 1094, 1080, 1103"
    AddSafe "payments.type.extra_monthly", "1044, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072"
    AddSafe "payments.type.extra_onetime", "1044, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1088, 1072, 1079, 1086, 1074, 1072, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072"
    AddSafe "payments.type.fizo", "1060, 1048, 1047, 1054"
    AddSafe "payments.type.secrecy", "1057, 1077, 1082, 1088, 1077, 1090, 1085, 1086, 1089, 1090, 1100"
    AddSafe "payments.type.std_contract430", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 52, 51, 48, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "payments.type.std_duty", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "payments.type.std_special", "1054, 1089, 1086, 1073, 1099, 1077, 32, 1091, 1089, 1083, 1086, 1074, 1080, 1103, 32, 1089, 1083, 1091, 1078, 1073, 1099"
    AddSafe "payments.type.std_tariff", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 32, 49, 45, 52, 32, 1090, 1072, 1088, 1080, 1092, 1085, 1099, 1093, 32, 1088, 1072, 1079, 1088, 1103, 1076, 1086, 1074"
    LoadPaymentLegacyLocalizationSafe
End Sub

Private Sub LoadPaymentLegacyLocalizationSafe()
    AddSafe "payments.import.status.mass_add", "1052, 1072, 1089, 1089, 1086, 1074, 1086, 1077, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 46, 46, 46"
    AddSafe "payments.import.error.wrong_sheet", "1040, 1082, 1090, 1080, 1074, 1077, 1085, 32, 1085, 1077, 32, 1090, 1086, 1090, 32, 1083, 1080, 1089, 1090, 46, 32, 1055, 1077, 1088, 1077, 1081, 1076, 1080, 1090, 1077, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 34, 123, 115, 104, 101, 101, 116, 125, 34, 46"
    AddSafe "payments.import.error.select_numbers", "1042, 1099, 1076, 1077, 1083, 1080, 1090, 1077, 32, 1103, 1095, 1077, 1081, 1082, 1080, 32, 1089, 32, 1085, 1086, 1084, 1077, 1088, 1072, 1084, 1080, 32, 1074, 32, 1082, 1086, 1083, 1086, 1085, 1082, 1077, 32, 68, 32, 40, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 41, 46"
    AddSafe "payments.import.error.select_column_d", "1042, 1099, 1076, 1077, 1083, 1077, 1085, 1085, 1099, 1081, 32, 1076, 1080, 1072, 1087, 1072, 1079, 1086, 1085, 32, 1076, 1086, 1083, 1078, 1077, 1085, 32, 1085, 1072, 1093, 1086, 1076, 1080, 1090, 1100, 1089, 1103, 32, 1074, 32, 1082, 1086, 1083, 1086, 1085, 1082, 1077, 32, 68, 32, 40, 1083, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 41, 46"
    AddSafe "payments.import.title.completed", "1052, 1072, 1089, 1089, 1086, 1074, 1086, 1077, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077, 32, 1079, 1072, 1074, 1077, 1088, 1096, 1077, 1085, 1086"
    AddSafe "payments.import.error.failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1084, 1072, 1089, 1089, 1086, 1074, 1086, 1084, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "payments.import.report.title", "1056, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090, 1099, 32, 1084, 1072, 1089, 1089, 1086, 1074, 1086, 1075, 1086, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1103, 58"
    AddSafe "payments.import.report.found", "1053, 1072, 1081, 1076, 1077, 1085, 1086, 32, 1080, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1086, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "payments.import.report.not_found", "1053, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1086, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "payments.import.report.not_found_numbers", "1053, 1086, 1084, 1077, 1088, 1072, 44, 32, 1082, 1086, 1090, 1086, 1088, 1099, 1077, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1099, 58, 32, 123, 110, 117, 109, 98, 101, 114, 115, 125"
    AddSafe "payments.import.report.not_found_too_long", "40, 1057, 1087, 1080, 1089, 1086, 1082, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1085, 1099, 1093, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074, 32, 1089, 1083, 1080, 1096, 1082, 1086, 1084, 32, 1076, 1083, 1080, 1085, 1085, 1099, 1081, 32, 1076, 1083, 1103, 32, 1086, 1090, 1086, 1073, 1088, 1072, 1078, 1077, 1085, 1080, 1103, 41"
    AddSafe "payments.import.error.process_range", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1086, 1073, 1088, 1072, 1073, 1086, 1090, 1082, 1077, 32, 1076, 1080, 1072, 1087, 1072, 1079, 1086, 1085, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "payments.foundation.label", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "payments.preview.package", "1055, 1072, 1082, 1077, 1090"
    AddSafe "payments.preview.payment_type", "1058, 1080, 1087, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099"
    AddSafe "payments.export.status.collecting", "1057, 1073, 1086, 1088, 32, 1076, 1072, 1085, 1085, 1099, 1093, 32, 1086, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 1093, 46, 46, 46"
    AddSafe "payments.export.error.no_ready_rows", "1053, 1077, 1090, 32, 1089, 1090, 1088, 1086, 1082, 44, 32, 1075, 1086, 1090, 1086, 1074, 1099, 1093, 32, 1082, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1091, 44, 32, 1074, 32, 1083, 1080, 1089, 1090, 1077, 32, 34, 123, 115, 104, 101, 101, 116, 125, 34, 46"
    AddSafe "payments.export.status.grouping", "1043, 1088, 1091, 1087, 1087, 1080, 1088, 1086, 1074, 1082, 1072, 32, 1087, 1086, 32, 1090, 1080, 1087, 1072, 1084, 32, 1074, 1099, 1087, 1083, 1072, 1090, 46, 46, 46"
    AddSafe "payments.export.status.generating", "1043, 1077, 1085, 1077, 1088, 1072, 1094, 1080, 1103, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1074, 46, 46, 46"
    AddSafe "payments.export.message.completed", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1079, 1072, 1074, 1077, 1088, 1096, 1077, 1085, 46, 32, 1057, 1086, 1079, 1076, 1072, 1085, 1086, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1074, 58, 32, 123, 115, 117, 99, 99, 101, 115, 115, 125, 32, 1080, 1079, 32, 123, 116, 111, 116, 97, 108, 125"
    AddSafe "payments.export.message.saved_to_workbook_folder", "1060, 1072, 1081, 1083, 1099, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1103, 1102, 1090, 1089, 1103, 32, 1074, 32, 1087, 1072, 1087, 1082, 1091, 32, 1082, 1085, 1080, 1075, 1080, 58"
    AddSafe "payments.export.error.failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1077, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1086, 1082, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "payments.export.title", "1069, 1082, 1089, 1087, 1086, 1088, 1090"
    AddSafe "payments.export.error.word_instance", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1089, 1086, 1079, 1076, 1072, 1090, 1100, 32, 1086, 1090, 1076, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1101, 1082, 1079, 1077, 1084, 1087, 1083, 1103, 1088, 32, 87, 111, 114, 100, 46"
    AddSafe "payments.export.filename.prefix", "1055, 1088, 1080, 1082, 1072, 1079"
    AddSafe "payments.export.title.completed", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1079, 1072, 1074, 1077, 1088, 1096, 1077, 1085"
    AddSafe "payments.export.message.order_created", "1057, 1086, 1079, 1076, 1072, 1085, 32, 1087, 1088, 1080, 1082, 1072, 1079, 32, 1089, 32, 123, 115, 117, 99, 99, 101, 115, 115, 125, 32, 1079, 1072, 1087, 1080, 1089, 1103, 1084, 1080, 32, 1080, 1079, 32, 123, 116, 111, 116, 97, 108, 125"
    AddSafe "payments.export.error.create_order", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1089, 1086, 1079, 1076, 1072, 1085, 1080, 1080, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "payments.export.fallback.rank_not_found", "1047, 1074, 1072, 1085, 1080, 1077, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1086"
    AddSafe "payments.export.fallback.position_not_found", "1044, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1072"
    AddSafe "payments.export.word.personal_number", "1083, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 32, 123, 110, 117, 109, 98, 101, 114, 125"
    AddSafe "payments.export.word.amount_prefix", "1074, 32, 1088, 1072, 1079, 1084, 1077, 1088, 1077"
    AddSafe "payments.export.word.position_salary_percent_suffix", "1087, 1088, 1086, 1094, 1077, 1085, 1090, 1086, 1074, 32, 1086, 1082, 1083, 1072, 1076, 1072, 32, 1087, 1086, 32, 1074, 1086, 1080, 1085, 1089, 1082, 1086, 1081, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "payments.validation.status.warning", "1055, 1088, 1077, 1076, 1091, 1087, 1088, 1077, 1078, 1076, 1077, 1085, 1080, 1077"
    AddSafe "payments.validation.status.error", "1054, 1096, 1080, 1073, 1082, 1072"
    AddSafe "payments.validation.status.duplicate", "1044, 1091, 1073, 1083, 1080, 1082, 1072, 1090, 32, 1087, 1072, 1082, 1077, 1090, 1072"
    AddSafe "payments.validation.status.blocked", "1041, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1072, 1085, 1086"
    AddSafe "payments.validation.status.running", "1042, 1099, 1087, 1086, 1083, 1085, 1103, 1077, 1090, 1089, 1103, 32, 1074, 1072, 1083, 1080, 1076, 1072, 1094, 1080, 1103, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1086, 1082, 46, 46, 46"
    AddSafe "payments.validation.error.sheet_missing", "1051, 1080, 1089, 1090, 32, 34, 123, 115, 104, 101, 101, 116, 125, 34, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 46"
    AddSafe "payments.validation.info.no_data", "1042, 32, 1083, 1080, 1089, 1090, 1077, 32, 34, 123, 115, 104, 101, 101, 116, 125, 34, 32, 1085, 1077, 1090, 32, 1076, 1072, 1085, 1085, 1099, 1093, 32, 1076, 1083, 1103, 32, 1074, 1072, 1083, 1080, 1076, 1072, 1094, 1080, 1080, 46"
    AddSafe "payments.validation.title.info", "1048, 1085, 1092, 1086, 1088, 1084, 1072, 1094, 1080, 1103"
    AddSafe "payments.validation.report.title", "61, 61, 61, 61, 61, 61, 32, 1054, 1058, 1063, 1045, 1058, 32, 1054, 32, 1042, 1040, 1051, 1048, 1044, 1040, 1062, 1048, 1048, 32, 1053, 1040, 1044, 1041, 1040, 1042, 1054, 1050, 32, 61, 61, 61, 61, 61, 61"
    AddSafe "payments.validation.report.date", "1044, 1072, 1090, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 58, 32, 123, 100, 97, 116, 101, 125"
    AddSafe "payments.validation.report.checked", "1055, 1088, 1086, 1074, 1077, 1088, 1077, 1085, 1086, 32, 1079, 1072, 1087, 1080, 1089, 1077, 1081, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "payments.validation.status.row", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 123, 114, 111, 119, 125, 32, 1080, 1079, 32, 123, 116, 111, 116, 97, 108, 125"
    AddSafe "payments.validation.report.row_unknown_type", "1057, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125, 58, 32, 1053, 1077, 1080, 1079, 1074, 1077, 1089, 1090, 1085, 1099, 1081, 32, 1090, 1080, 1087, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 116, 121, 112, 101, 125, 34"
    AddSafe "payments.validation.report.row_type_error", "1057, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125, 58, 32, 1054, 1096, 1080, 1073, 1082, 1072, 32, 1074, 1072, 1083, 1080, 1076, 1072, 1094, 1080, 1080, 32, 1076, 1083, 1103, 32, 1090, 1080, 1087, 1072, 32, 34, 123, 116, 121, 112, 101, 125, 34"
    AddSafe "payments.validation.report.row_message", "1057, 1090, 1088, 1086, 1082, 1072, 32, 123, 114, 111, 119, 125, 58, 32, 123, 109, 101, 115, 115, 97, 103, 101, 125"
    AddSafe "payments.validation.warning.duplicate_employee_package", "1044, 1091, 1073, 1083, 1080, 1082, 1072, 1090, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1074, 1085, 1091, 1090, 1088, 1080, 32, 1086, 1076, 1085, 1086, 1075, 1086, 32, 1087, 1072, 1082, 1077, 1090, 1072, 46"
    AddSafe "payments.validation.report.total", "1048, 1090, 1086, 1075, 1086, 58"
    AddSafe "payments.validation.report.errors", "1054, 1096, 1080, 1073, 1086, 1082, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "payments.validation.report.warnings", "1055, 1088, 1077, 1076, 1091, 1087, 1088, 1077, 1078, 1076, 1077, 1085, 1080, 1081, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "payments.validation.report.all_correct", "1042, 1089, 1077, 32, 1076, 1072, 1085, 1085, 1099, 1077, 32, 1082, 1086, 1088, 1088, 1077, 1082, 1090, 1085, 1099, 33"
    AddSafe "payments.validation.title.completed", "1042, 1072, 1083, 1080, 1076, 1072, 1094, 1080, 1103, 32, 1079, 1072, 1074, 1077, 1088, 1096, 1077, 1085, 1072"
    AddSafe "payments.validation.error.failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1074, 1072, 1083, 1080, 1076, 1072, 1094, 1080, 1080, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1086, 1082, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "payments.validation.warning.type_not_in_reference", "1058, 1080, 1087, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1086, 1090, 1089, 1091, 1090, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1074, 32, 1089, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1077, 46"
    AddSafe "payments.validation.warning.employee_not_found", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 1077, 32, 34, 1064, 1090, 1072, 1090, 34, 46"
    AddSafe "payments.validation.warning.parameter_missing", "1053, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1086, 1073, 1103, 1079, 1072, 1090, 1077, 1083, 1100, 1085, 1099, 1081, 32, 1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 46"
    AddSafe "payments.validation.warning.shared_foundation_missing", "1044, 1083, 1103, 32, 1087, 1072, 1082, 1077, 1090, 1085, 1086, 1081, 32, 1074, 1099, 1075, 1088, 1091, 1079, 1082, 1080, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1077, 1085, 1086, 32, 1086, 1073, 1097, 1077, 1077, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 46"
    AddSafe "payments.validation.warning.zero_amount", "1056, 1072, 1079, 1084, 1077, 1088, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1087, 1091, 1089, 1090, 1086, 1081, 32, 1080, 1083, 1080, 32, 1085, 1091, 1083, 1077, 1074, 1086, 1081, 46"
    AddSafe "payments.validation.warning.other_section", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 32, 1086, 1090, 1085, 1086, 1089, 1080, 1090, 1089, 1103, 32, 1082, 32, 1076, 1088, 1091, 1075, 1086, 1084, 1091, 32, 1087, 1086, 1076, 1088, 1072, 1079, 1076, 1077, 1083, 1077, 1085, 1080, 1102, 32, 1074, 1085, 1091, 1090, 1088, 1080, 32, 1087, 1072, 1082, 1077, 1090, 1072, 46"
    AddSafe "payments.validation.eligibility.param_required", "1044, 1083, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 116, 121, 112, 101, 125, 34, 32, 1085, 1077, 1090, 32, 1086, 1073, 1103, 1079, 1072, 1090, 1077, 1083, 1100, 1085, 1086, 1075, 1086, 32, 1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088, 1072, 46"
    AddSafe "payments.validation.eligibility.position_missing", "1044, 1083, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 116, 121, 112, 101, 125, 34, 32, 1085, 1077, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1077, 1085, 1072, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 46"
    AddSafe "payments.validation.eligibility.position_mismatch", "1044, 1083, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 116, 121, 112, 101, 125, 34, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 32, 1085, 1077, 32, 1089, 1086, 1086, 1090, 1074, 1077, 1090, 1089, 1090, 1074, 1091, 1077, 1090, 32, 1087, 1088, 1072, 1074, 1080, 1083, 1091, 32, 1076, 1086, 1087, 1091, 1089, 1082, 1072, 46"
    AddSafe "payments.validation.eligibility.foundation_missing", "1044, 1083, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 116, 121, 112, 101, 125, 34, 32, 1085, 1077, 1090, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1103, 32, 1076, 1083, 1103, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1076, 1086, 1087, 1091, 1089, 1082, 1072, 46"
    AddSafe "payments.validation.eligibility.foundation_mismatch", "1044, 1083, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 34, 123, 116, 121, 112, 101, 125, 34, 32, 1086, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1085, 1077, 32, 1089, 1086, 1076, 1077, 1088, 1078, 1080, 1090, 32, 1087, 1088, 1080, 1079, 1085, 1072, 1082, 1086, 1074, 32, 1076, 1086, 1087, 1091, 1089, 1082, 1072, 46"
    AddSafe "ribbon.settings.header", "61, 61, 61, 32, 1053, 1040, 1057, 1058, 1056, 1054, 1049, 1050, 1048, 32, 1052, 1040, 1050, 1056, 1054, 1057, 1054, 1042, 32, 61, 61, 61"
    AddSafe "ribbon.settings.current_folder", "91, 1055, 1040, 1055, 1050, 1040, 93, 32, 1058, 1077, 1082, 1091, 1097, 1072, 1103, 32, 1087, 1072, 1087, 1082, 1072, 58, 32, 123, 112, 97, 116, 104, 125"
    AddSafe "ribbon.settings.templates_check", "91, 1055, 1056, 1054, 1042, 1045, 1056, 1050, 1040, 93, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1096, 1072, 1073, 1083, 1086, 1085, 1086, 1074, 58"
    AddSafe "ribbon.settings.template_found", "91, 43, 93, 32, 123, 116, 101, 109, 112, 108, 97, 116, 101, 125, 32, 45, 32, 1085, 1072, 1081, 1076, 1077, 1085"
    AddSafe "ribbon.settings.template_missing", "91, 45, 93, 32, 123, 116, 101, 109, 112, 108, 97, 116, 101, 125, 32, 45, 32, 1053, 1045, 32, 1053, 1040, 1049, 1044, 1045, 1053"
    AddSafe "ribbon.settings.activation_prefix", "91, 1057, 1058, 1040, 1058, 1059, 1057, 32, 1040, 1050, 1058, 1048, 1042, 1040, 1062, 1048, 1048, 93, 58, 32"
    AddSafe "ribbon.settings.license.personal", "1055, 1045, 1056, 1057, 1054, 1053, 1040, 1051, 1068, 1053, 1040, 1071, 32, 1051, 1048, 1062, 1045, 1053, 1047, 1048, 1071, 32, 40, 1076, 1086, 32, 123, 100, 97, 116, 101, 125, 41"
    AddSafe "ribbon.settings.license.corporate", "1050, 1054, 1056, 1055, 1054, 1056, 1040, 1058, 1048, 1042, 1053, 1040, 1071, 32, 1051, 1048, 1062, 1045, 1053, 1047, 1048, 1071, 32, 40, 1076, 1086, 32, 123, 100, 97, 116, 101, 125, 41"
    AddSafe "ribbon.settings.license.trial", "1054, 1047, 1053, 1040, 1050, 1054, 1052, 1048, 1058, 1045, 1051, 1068, 1053, 1067, 1049, 32, 1055, 1045, 1056, 1048, 1054, 1044, 32, 40, 1076, 1086, 32, 123, 100, 97, 116, 101, 125, 41"
    AddSafe "ribbon.settings.license.limited", "1054, 1043, 1056, 1040, 1053, 1048, 1063, 1045, 1053, 1053, 1040, 1071, 32, 1042, 1045, 1056, 1057, 1048, 1071, 32, 40, 1089, 1088, 1086, 1082, 32, 1080, 1089, 1090, 1077, 1082, 41"
    AddSafe "ribbon.settings.license.blocked_time", "1041, 1051, 1054, 1050, 1048, 1056, 1054, 1042, 1050, 1040, 32, 40, 1089, 1073, 1086, 1081, 32, 1089, 1080, 1089, 1090, 1077, 1084, 1085, 1086, 1075, 1086, 32, 1074, 1088, 1077, 1084, 1077, 1085, 1080, 41"
    AddSafe "ribbon.settings.version", "91, 1042, 1045, 1056, 1057, 1048, 1071, 93, 32, 1042, 1077, 1088, 1089, 1080, 1103, 32, 1084, 1072, 1082, 1088, 1086, 1089, 1086, 1074, 58, 32, 123, 118, 101, 114, 115, 105, 111, 110, 125"
    AddSafe "ribbon.settings.title", "1053, 1072, 1089, 1090, 1088, 1086, 1081, 1082, 1080, 32, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072"
    AddSafe "enrollment.form.status.export_preparing", "1055, 1086, 1076, 1075, 1086, 1090, 1072, 1074, 1083, 1080, 1074, 1072, 1077, 1090, 1089, 1103, 32, 87, 111, 114, 100, 45, 1087, 1088, 1080, 1082, 1072, 1079, 46, 32, 1055, 1086, 1078, 1072, 1083, 1091, 1081, 1089, 1090, 1072, 44, 32, 1087, 1086, 1076, 1086, 1078, 1076, 1080, 1090, 1077, 46"
    AddSafe "enrollment.hint.rank_amount_missing", "1054, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1079, 1074, 1072, 1085, 1080, 1102"
    AddSafe "enrollment.hint.tariff_amount_missing", "1054, 1082, 1083, 1072, 1076, 32, 1087, 1086, 32, 1076, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1080"
    AddSafe "enrollment.hint.reference_amount_missing", _
        "1044, 1083, 1103, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1075, 1086, 32, 1079, 1085, 1072, 1095, 1077, 1085, 1080, 1103, 32, 1085, 1077, 32, 1091, 1082, 1072, 1079, 1072, 1085, 32, 123, 97, 109, 111, 117, 110, 116, 125, 32, 1074, 32, 1089, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1077, 32, 69, 110, 114, 111, 108, 108, 109, 101, 110, 116, 82, 101, 102, 101, 114, 101, 110, 99, 101, 68, 97, 116, 97, 32, 40, 1089, 1090, 1086, 1083, 1073, 1077, 1094, 32, 65, 109, 111, 117, 110, 116, 41, 46"
    AddSafe "enrollment.issue.extra_monthly_act_missing", _
        "1044, 1083, 1103, 32, 1076, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1086, 1081, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1086, 1081, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 35, 123, 105, 110, 100, 101, 120, 125, 32, 1085, 1077, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 32, 1053, 1055, 1040, 32, 47, 32, 1087, 1091, 1085, 1082, 1090, 46"
    AddSafe "enrollment.word.legal_act.727.preamble", _
        "1042, 32, 1089, 1086, 1086, 1090, 1074, 1077, 1090, 1089, 1090, 1074, 1080, 1080, 32, 1089, 32, 1055, 1086, 1088, 1103, 1076, 1082, 1086, 1084, 32, 1086, 1073, 1077, 1089, " & _
        "1087, 1077, 1095, 1077, 1085, 1080, 1103, 32, 1076, 1077, 1085, 1077, 1078, 1085, 1099, 1084, 32, 1076, 1086, 1074, 1086, 1083, 1100, 1089, 1090, 1074, 1080, 1077, 1084, 32, " & _
        "1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1093, 32, 1042, 1086, 1086, 1088, 1091, 1078, 1077, 1085, 1085, 1099, 1093, 32, 1057, 1080, 1083, " & _
        "32, 1056, 1086, 1089, 1089, 1080, 1081, 1089, 1082, 1086, 1081, 32, 1060, 1077, 1076, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1080, 32, 1087, 1088, 1077, 1076, 1086, 1089, " & _
        "1090, 1072, 1074, 1083, 1077, 1085, 1080, 1103, 32, 1080, 1084, 32, 1080, 32, 1095, 1083, 1077, 1085, 1072, 1084, 32, 1080, 1093, 32, 1089, 1077, 1084, 1077, 1081, 32, " & _
        "1086, 1090, 1076, 1077, 1083, 1100, 1085, 1099, 1093, 32, 1074, 1099, 1087, 1083, 1072, 1090, 44, 32, 1091, 1090, 1074, 1077, 1088, 1078, 1076, 1105, 1085, 1085, 1099, 1084, " & _
        "32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1084, 32, 1052, 1080, 1085, 1080, 1089, 1090, 1088, 1072, 32, 1086, 1073, 1086, 1088, 1086, 1085, 1099, 32, 1056, 1086, 1089, " & _
        "1089, 1080, 1081, 1089, 1082, 1086, 1081, 32, 1060, 1077, 1076, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1086, 1090, 32, 48, 54, 46, 49, 50, 46, 50, 48, 49, " & _
        "57, 32, 1075, 46, 32, 8470, 32, 55, 50, 55, 44, 32, 1091, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 58"
    AddSafe "enrollment.word.legal_act.430.preamble", _
        "1042, 32, 1089, 1086, 1086, 1090, 1074, 1077, 1090, 1089, 1090, 1074, 1080, 1080, 32, 1089, 32, 1055, 1088, 1072, 1074, 1080, 1083, 1072, 1084, 1080, 32, 1074, 1099, 1087, " & _
        "1083, 1072, 1090, 1099, 32, 1077, 1078, 1077, 1084, 1077, 1089, 1103, 1095, 1085, 1086, 1081, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080, 32, 1079, 1072, 32, 1086, " & _
        "1089, 1086, 1073, 1099, 1077, 32, 1076, 1086, 1089, 1090, 1080, 1078, 1077, 1085, 1080, 1103, 32, 1074, 32, 1089, 1083, 1091, 1078, 1073, 1077, 32, 1074, 1086, 1077, 1085, " & _
        "1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1084, 32, 1042, 1086, 1086, 1088, 1091, 1078, 1077, 1085, 1085, 1099, 1093, 32, 1057, 1080, 1083, 32, 1056, 1086, 1089, " & _
        "1089, 1080, 1081, 1089, 1082, 1086, 1081, 32, 1060, 1077, 1076, 1077, 1088, 1072, 1094, 1080, 1080, 44, 32, 1087, 1088, 1086, 1093, 1086, 1076, 1103, 1097, 1080, 1084, 32, " & _
        "1074, 1086, 1077, 1085, 1085, 1091, 1102, 32, 1089, 1083, 1091, 1078, 1073, 1091, 32, 1087, 1086, 32, 1082, 1086, 1085, 1090, 1088, 1072, 1082, 1090, 1091, 44, 32, 1091, " & _
        "1090, 1074, 1077, 1088, 1078, 1076, 1105, 1085, 1085, 1099, 1084, 1080, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1084, 32, 1052, 1080, 1085, 1080, 1089, 1090, 1088, 1072, " & _
        "32, 1086, 1073, 1086, 1088, 1086, 1085, 1099, 32, 1056, 1086, 1089, 1089, 1080, 1081, 1089, 1082, 1086, 1081, 32, 1060, 1077, 1076, 1077, 1088, 1072, 1094, 1080, 1080, 32, " & _
        "1086, 1090, 32, 51, 49, 32, 1080, 1102, 1083, 1103, 32, 50, 48, 49, 57, 32, 1075, 46, 32, 8470, 32, 52, 51, 48, 1076, 1089, 1087, 44, 32, 1091, " & _
        "1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 58"
    AddSafe "enrollment.word.payment_basis", "1054, 1089, 1085, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 58"
    AddSafe "personnel.grouped.title", "1045, 1076, 1080, 1085, 1099, 1081, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "personnel.grouped.description", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1091, 1076, 1072, 1083, 1077, 1085, 1085, 1099, 1077, 32, 69, 118, 101, 110, 116, 73, 68, 32, 1095, 1077, 1088, 1077, 1079, 32, 1079, 1072, 1087, 1103, 1090, 1091, 1102, 46, 32, 1055, 1086, 1088, 1103, 1076, 1086, 1082, 32, 1089, 1090, 1088, 1086, 1082, 32, 1080, 32, 1087, 1072, 1088, 1072, 1075, 1088, 1072, 1092, 1086, 1074, 32, 1073, 1091, 1076, 1077, 1090, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1103, 1090, 1100, 1089, 1103, 46"
    AddSafe "personnel.grouped.selection", "69, 118, 101, 110, 116, 73, 68, 32, 40, 1085, 1077, 1086, 1073, 1103, 1079, 1072, 1090, 1077, 1083, 1100, 1085, 1086, 41"
    AddSafe "personnel.grouped.read_only", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1085, 1077, 32, 1080, 1079, 1084, 1077, 1085, 1103, 1077, 1090, 32, 1088, 1077, 1077, 1089, 1090, 1088, 1099, 59, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1073, 1083, 1086, 1082, 1080, 1088, 1091, 1077, 1090, 1089, 1103, 32, 1087, 1088, 1080, 32, 1085, 1077, 1087, 1086, 1085, 1085, 1086, 1081, 32, 1079, 1072, 1087, 1080, 1089, 1080, 46"
    AddSafe "personnel.grouped.preview", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100"
    AddSafe "personnel.grouped.export", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 68, 79, 67, 88"
    AddSafe "personnel.grouped.not_loaded", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1077, 1097, 1105, 32, 1085, 1077, 32, 1079, 1072, 1087, 1091, 1089, 1082, 1072, 1083, 1072, 1089, 1100, 46"
    AddSafe "personnel.grouped.valid", "1044, 1072, 1085, 1085, 1099, 1077, 32, 1075, 1086, 1090, 1086, 1074, 1099, 32, 1082, 32, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1102, 32, 68, 79, 67, 88, 46"
    AddSafe "personnel.grouped.invalid", "1045, 1089, 1090, 1100, 32, 1086, 1096, 1080, 1073, 1082, 1080, 46, 32, 1048, 1089, 1087, 1088, 1072, 1074, 1100, 1090, 1077, 32, 1089, 1090, 1088, 1086, 1082, 1080, 44, 32, 1086, 1090, 1084, 1077, 1095, 1077, 1085, 1085, 1099, 1077, 32, 1074, 32, 1086, 1090, 1095, 1105, 1090, 1077, 46"
    AddSafe "personnel.grouped.failed", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1103, 32, 1085, 1077, 32, 1074, 1099, 1077, 1087, 1086, 1083, 1085, 1077, 1085, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "personnel.grouped.exported", "68, 79, 67, 88, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 58, 32, 123, 112, 97, 116, 104, 125"
    AddSafe "attraction.list.title", "1057,1087,1080,1089,1086,1082,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103"
    AddSafe "attraction.list.description", "1048,1089,1090,1086,1095,1085,1080,1082,58,32,1044,1057,1054,46,32,1042,1074,1077,1076,1080,1090,1077,32,1083,1080,1095,1085,1099,1077,32,1085,1086,1084,1077,1088,1072,32,1095,1077,1088,1077,1079,32,1079,1072,1087,1103,1090,1091,1102,32,1080,32,1089,1086,1087,1086,1089,1090,1072,1074,1100,1090,1077,32,1087,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088,32,1089,32,1073,1091,1084,1072,1078,1085,1099,1084,32,1078,1091,1088,1085,1072,1083,1086,1084,46"
    AddSafe "attraction.list.selection", "1051,1080,1095,1085,1099,1077,32,1085,1086,1084,1077,1088,1072"
    AddSafe "attraction.list.read_only", "1055,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088,32,1085,1077,32,1080,1079,1084,1077,1085,1103,1077,1090,32,1076,1072,1085,1085,1099,1077,46,32,1069,1082,1089,1087,1086,1088,1090,32,1076,1086,1089,1090,1091,1087,1077,1085,32,1087,1086,1089,1083,1077,32,1087,1088,1086,1074,1077,1088,1082,1080,46"
    AddSafe "attraction.list.preview", "1055,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088"
    AddSafe "attraction.list.export", "1057,1092,1086,1088,1084,1080,1088,1086,1074,1072,1090,1100,32,68,79,67,88"
    AddSafe "attraction.list.not_loaded", "1055,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088,32,1077,1097,1105,32,1085,1077,32,1087,1086,1089,1090,1088,1086,1077,1085,46"
    AddSafe "attraction.list.valid", "1044,1072,1085,1085,1099,1077,32,1075,1086,1090,1086,1074,1099,32,1076,1083,1103,32,1092,1086,1088,1084,1080,1088,1086,1074,1072,1085,1080,1103,32,68,79,67,88,46"
    AddSafe "attraction.list.invalid", "1045,1089,1090,1100,32,1086,1096,1080,1073,1082,1080,46,32,1048,1089,1087,1088,1072,1074,1100,1090,1077,32,1076,1072,1085,1085,1099,1077,44,32,1086,1090,1084,1077,1095,1077,1085,1085,1099,1077,32,1074,32,1086,1090,1095,1105,1090,1077,46"
    AddSafe "attraction.list.failed", "1054,1087,1077,1088,1072,1094,1080,1103,32,1085,1077,32,1074,1099,1077,1087,1086,1083,1085,1077,1085,1072,58,32,123,101,114,114,111,114,125"
    AddSafe "attraction.list.exported", "68,79,67,88,32,1089,1092,1086,1088,1084,1080,1088,1086,1074,1072,1085,58,32,123,112,97,116,104,125"
    AddSafe "attraction.list.prompt.months", "1042,1074,1077,1076,1080,1090,1077,32,1084,1077,1089,1103,1094,1099,32,1074,32,1092,1086,1088,1084,1072,1090,1077,32,89,89,89,89,45,77,77,32,1080,1083,1080,32,89,89,89,89,45,77,77,47,89,89,89,89,45,77,77,58"
    AddSafe "attraction.list.prompt.title", "1055,1077,1088,1080,1086,1076,32,1089,1087,1080,1089,1082,1072"
    AddSafe "attraction.list.task_phrase", "1042,1099,1087,1086,1083,1085,1077,1085,1080,1077,32,1079,1072,1076,1072,1095,32,1057,1042,1054,32,1074,32,1087,1091,1085,1082,1090,1077,32,1087,1086,1089,1090,1086,1103,1085,1085,1086,1081,32,1076,1080,1089,1083,1086,1082,1072,1094,1080,1080"
    AddSafe "attraction.list.error.month", "1055,1077,1088,1080,1086,1076,32,1084,1077,1089,1103,1094,1077,1074,32,1079,1072,1076,1072,1085,32,1085,1077,1076,1077,1074,1077,1088,1085,1086,46"
    AddSafe "attraction.list.error.selection", "1042,1099,1073,1077,1088,1080,1090,1077,32,1093,1086,1090,1103,32,1073,1099,32,1086,1076,1080,1085,32,1083,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,46"
    AddSafe "attraction.list.error.duplicate_selection", "1051,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,32,1074,1099,1073,1088,1072,1085,32,1087,1086,1074,1090,1086,1088,1085,1086,46"
    AddSafe "attraction.list.error.dso_sheet", "1051,1080,1089,1090,32,1044,1057,1054,32,1085,1077,32,1085,1072,1081,1076,1077,1085,46"
    AddSafe "attraction.list.error.staff_sheet", "1051,1080,1089,1090,32,1064,1090,1072,1090,32,1085,1077,32,1085,1072,1081,1076,1077,1085,46"
    AddSafe "attraction.list.error.dso_person", "1051,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,32,1085,1077,32,1085,1072,1081,1076,1077,1085,32,1085,1072,32,1083,1080,1089,1090,1077,32,1044,1057,1054,32,1080,1083,1080,32,1074,1089,1090,1088,1077,1095,1072,1077,1090,1089,1103,32,1085,1077,1086,1076,1085,1086,1079,1085,1072,1095,1085,1086,46"
    AddSafe "attraction.list.error.staff_person", "1051,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,32,1085,1077,32,1085,1072,1081,1076,1077,1085,32,1074,32,1083,1080,1089,1090,1077,32,1064,1090,1072,1090,46"
    AddSafe "attraction.list.error.staff_duplicate", "1051,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,32,1085,1077,1086,1076,1085,1086,1079,1085,1072,1095,1077,1085,32,1074,32,1083,1080,1089,1090,1077,32,1064,1090,1072,1090,46"
    AddSafe "attraction.list.error.staff_identity", "1042,32,1096,1090,1072,1090,1085,1086,1084,32,1089,1087,1088,1072,1074,1086,1095,1085,1080,1082,1077,32,1085,1091,1078,1085,1099,32,1060,1048,1054,32,1080,32,1074,1086,1080,1085,1089,1082,1086,1077,32,1079,1074,1072,1085,1080,1077,46"
    AddSafe "attraction.list.error.extra_columns", "1042,32,1089,1090,1088,1086,1082,1077,32,1044,1057,1054,32,1079,1072,1087,1086,1083,1085,1077,1085,1099,32,1076,1072,1085,1085,1099,1077,32,1079,1072,32,1087,1088,1077,1076,1077,1083,1072,1084,1080,32,50,52,32,1087,1086,1076,1076,1077,1088,1078,1080,1074,1072,1077,1084,1099,1093,32,1087,1072,1088,46"
    AddSafe "attraction.list.error.partial_pair", "1042,32,1087,1072,1088,1077,32,1087,1077,1088,1080,1086,1076,1086,1074,32,1076,1086,1083,1078,1085,1099,32,1073,1099,1090,1100,32,1079,1072,1087,1086,1083,1085,1077,1085,1099,32,1086,1073,1077,32,1076,1072,1090,1099,46"
    AddSafe "attraction.list.error.date", "1044,1072,1090,1072,32,1087,1077,1088,1080,1086,1076,1072,32,1079,1072,1076,1072,1085,1072,32,1085,1077,1076,1077,1074,1077,1088,1085,1086,46"
    AddSafe "attraction.list.error.order", "1050,1086,1085,1077,1094,32,1087,1077,1088,1080,1086,1076,1072,32,1088,1072,1085,1100,1096,1077,32,1077,1075,1086,32,1085,1072,1095,1072,1083,1072,46"
    AddSafe "attraction.list.error.no_days", "1059,32,1074,1099,1073,1088,1072,1085,1085,1086,1075,1086,32,1095,1077,1083,1086,1074,1077,1082,1072,32,1085,1077,1090,32,1076,1085,1077,1081,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103,32,1074,32,1079,1072,1076,1072,1085,1085,1099,1093,32,1084,1077,1089,1103,1094,1072,1093,46"
    AddSafe "attraction.list.error.no_table_periods", "1053,1072,32,1083,1080,1089,1090,1077,32,1044,1057,1054,32,1085,1077,32,1085,1072,1081,1076,1077,1085,1099,32,1079,1072,1087,1086,1083,1085,1077,1085,1085,1099,1077,32,1087,1077,1088,1080,1086,1076,1099,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103,46"
    AddSafe "attraction.list.error.missing_personal_number", "1057,1090,1088,1086,1082,1072,32,1044,1057,1054,32,1089,32,1087,1077,1088,1080,1086,1076,1072,1084,1080,32,1076,1086,1083,1078,1085,1072,32,1089,1086,1076,1077,1088,1078,1072,1090,1100,32,1083,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,46"
    AddSafe "attraction.list.error.duplicate_dso_person", "1054,1076,1080,1085,32,1083,1080,1095,1085,1099,1081,32,1085,1086,1084,1077,1088,32,1091,1072,1079,1072,1085,32,1074,32,1085,1077,1089,1082,1086,1083,1100,1082,1080,1093,32,1089,1090,1088,1086,1082,1072,1093,32,1044,1057,1054,46"
    AddSafe "attraction.list.warning.overlap", "1055,1077,1088,1080,1086,1076,32,1087,1077,1088,1077,1089,1077,1082,1072,1077,1090,32,1091,1078,1077,32,1091,1095,1090,1105,1085,1085,1091,1102,32,1076,1072,1090,1091,59,32,1089,1091,1090,1082,1080,32,1087,1086,1089,1095,1080,1090,1072,1085,1099,32,1086,1076,1080,1085,32,1088,1072,1079,46"
    AddSafe "attraction.list.error.output_folder", "1055,1072,1087,1082,1072,32,1074,1099,1074,1086,1076,1072,32,1085,1077,32,1089,1091,1097,1077,1089,1090,1074,1091,1077,1090,46"
    AddSafe "attraction.list.error.template", "1057,1086,1075,1083,1072,1089,1086,1074,1072,1085,1085,1099,1081,32,1096,1072,1073,1083,1086,1085,32,87,111,114,100,32,1085,1077,32,1085,1072,1081,1076,1077,1085,46"
    AddSafe "attraction.list.error.word", "1053,1077,32,1091,1076,1072,1083,1086,1089,1100,32,1079,1072,1087,1091,1089,1090,1080,1090,1100,32,77,105,99,114,111,115,111,102,116,32,87,111,114,100,46"
    AddSafe "attraction.list.error.table", "1042,32,1089,1086,1075,1083,1072,1089,1086,1074,1072,1085,1085,1086,1084,32,1096,1072,1073,1083,1086,1085,1077,32,1085,1077,1090,32,1086,1078,1080,1076,1072,1077,1084,1086,1081,32,1090,1072,1073,1083,1080,1094,1099,46"
    AddSafe "attraction.list.error.rows", "1042,32,1089,1086,1075,1083,1072,1089,1086,1074,1072,1085,1085,1086,1084,32,1096,1072,1073,1083,1086,1085,1077,32,1080,1079,1084,1077,1085,1080,1083,1072,1089,1100,32,1089,1090,1088,1091,1082,1090,1091,1088,1091,32,1090,1072,1073,1083,1080,1094,1099,46"
    AddSafe "attraction.list.error.columns", "1042,32,1089,1086,1075,1083,1072,1089,1086,1074,1072,1085,1085,1086,1084,32,1096,1072,1073,1083,1086,1085,1077,32,1080,1079,1084,1077,1085,1080,1083,1086,1086,1089,1100,32,1095,1080,1089,1083,1086,32,1082,1086,1083,1086,1085,1086,1082,46"
    AddSafe "attraction.list.error.no_output_days", "1053,1077,1090,32,1076,1085,1077,1081,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103,32,1076,1083,1103,32,1074,1099,1074,1086,1076,1072,32,1074,32,1076,1086,1082,1091,1084,1077,1085,1090,46"
    AddSafe "attraction.list.error.period_paragraph", "1057,1090,1088,1086,1082,1072,32,1087,1077,1088,1080,1086,1076,1072,32,1085,1077,32,1085,1072,1081,1076,1077,1085,1072,32,1074,32,1089,1086,1075,1083,1072,1089,1086,1074,1072,1085,1085,1086,1084,32,1096,1072,1073,1083,1086,1085,1077,46"
    AddSafe "ribbon.ui.attractionListExport.label", "1057,1087,1080,1089,1086,1082,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103"
    AddSafe "ribbon.ui.attractionListExport.screentip", "1057,1092,1086,1088,1084,1080,1088,1086,1074,1072,1090,1100,32,1089,1087,1080,1089,1086,1082,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103"
    AddSafe "ribbon.ui.attractionListExport.supertip", "1044,1057,1054,58,32,1087,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088,32,1080,32,1074,1099,1087,1091,1089,1082,32,1075,1088,1091,1087,1087,1086,1074,1086,1075,1086,32,87,111,114,100,45,1089,1087,1080,1089,1082,1072,32,1087,1086,32,1087,1077,1088,1080,1086,1076,1072,1084"
    AddSafe "ribbon.ui.transferAttractionJournal.screentip", "1055,1088,1086,1074,1077,1088,1080,1090,1100,32,1087,1077,1088,1077,1085,1086,1089,32,1087,1077,1088,1080,1086,1076,1086,1074,32,1080,1079,32,1078,1091,1088,1085,1072,1083,1072"
    AddSafe "ribbon.ui.openAttractionJournal.supertip", "1052,1077,1089,1103,1095,1085,1099,1081,32,1078,1091,1088,1085,1072,1083,32,1089,32,1089,1086,1093,1088,1072,1085,1077,1085,1080,1077,1084,32,1079,1072,1087,1080,1089,1077,1081,32,1087,1086,32,1075,1086,1076,1091,44,32,1084,1077,1089,1103,1094,1091,32,1080,32,1083,1080,1095,1085,1086,1084,1091,32,1085,1086,1084,1077,1088,1091"
    AddSafe "ribbon.ui.openAttractionJournal.screentip", "1054,1090,1082,1088,1099,1090,1100,32,1101,1083,1077,1082,1090,1088,1086,1085,1085,1099,1081,32,1078,1091,1088,1085,1072,1083,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103"
    AddSafe "ribbon.ui.openAttractionJournal.label", "1046,1091,1088,1085,1072,1083,32,1087,1088,1080,1074,1083,1077,1095,1077,1085,1080,1103"
    AddSafe "ribbon.ui.transferAttractionJournal.supertip", "1055,1086,1089,1090,1088,1086,1080,1090,1100,32,1087,1086,1083,1085,1099,1081,32,1087,1088,1077,1076,1074,1072,1088,1080,1090,1077,1083,1100,1085,1099,1081,32,1087,1088,1086,1089,1084,1086,1090,1088,32,1080,32,1087,1086,1076,1075,1086,1090,1086,1074,1080,1090,1100,32,1087,1086,1076,1090,1074,1077,1088,1078,1076,1072,1077,1084,1099,1081,32,1087,1077,1088,1077,1085,1086,1089,32,1074,32,1044,1057,1054"
    AddSafe "ribbon.ui.transferAttractionJournal.label", "1055,1077,1088,1077,1085,1077,1089,1090,1080,32,1087,1077,1088,1080,1086,1076,1099,32,1074,32,1044,1057,1054"
    AddSafe "ribbon.ui.attractionJournalMenu.label", "1054,1087,1077,1088,1072,1094,1080,1080,32,1078,1091,1088,1085,1072,1083,1072"
    AddSafe "ribbon.ui.attractionJournalMenu.screentip", "1044,1077,1081,1089,1090,1074,1080,1103,32,1101,1083,1077,1082,1090,1088,1086,1085,1085,1086,1075,1086,32,1078,1091,1088,1085,1072,1083,1072"
    AddSafe "ribbon.ui.attractionJournalMenu.supertip", "1054,1090,1082,1088,1086,1081,1090,1077,32,1074,1082,1083,1072,1076,1082,1091,32,1078,1091,1088,1085,1072,1083,1072,32,1080,32,1074,1099,1073,1077,1088,1080,1090,1077,32,1076,1077,1081,1089,1090,1074,1080,1077,32,1080,1079,32,1084,1077,1085,1102,46"
    AddSafe "ribbon.ui.attractionJournalAddEmployees.label", "1044,1086,1073,1072,1074,1080,1090,1100,32,1089,1086,1090,1088,1091,1076,1085,1080,1082,1086,1074"
    AddSafe "ribbon.ui.attractionJournalAddEmployees.screentip", "1044,1086,1073,1072,1074,1080,1090,1100,32,1089,1086,1090,1088,1091,1076,1085,1080,1082,1086,1074"
    AddSafe "ribbon.ui.attractionJournalAddEmployees.supertip", "1044,1086,1073,1072,1074,1080,1090,1100,32,1089,1090,1088,1086,1082,1080,32,1087,1086,32,1083,1080,1095,1085,1099,1084,32,1085,1086,1084,1077,1088,1072,1084,32,1080,1079,32,1083,1080,1089,1090,1072,32,1064,1090,1072,1090,46"
    AddSafe "ribbon.ui.attractionJournalPreview.label", "1055,1088,1086,1074,1077,1088,1080,1090,1100,32,1087,1077,1088,1077,1085,1086,1089"
    AddSafe "ribbon.ui.attractionJournalPreview.screentip", "1055,1086,1089,1090,1088,1086,1080,1090,1100,32,1087,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088"
    AddSafe "ribbon.ui.attractionJournalPreview.supertip", "1055,1088,1086,1074,1077,1088,1080,1090,1100,32,1080,1079,1084,1077,1085,1077,1085,1080,1103,32,1076,1086,32,1079,1072,1087,1080,1089,1080,32,1074,32,1044,1057,1054,46"
    AddSafe "ribbon.ui.attractionJournalConfirm.label", "1055,1086,1076,1090,1074,1077,1088,1076,1080,1090,1100,32,1087,1077,1088,1077,1085,1086,1089"
    AddSafe "ribbon.ui.attractionJournalConfirm.screentip", "1047,1072,1087,1080,1089,1072,1090,1100,32,1087,1077,1088,1077,1085,1086,1090,1099,1089"
    AddSafe "ribbon.ui.attractionJournalConfirm.supertip", "1047,1072,1087,1080,1089,1072,1090,1100,32,1079,1072,1087,1080,1089,1072,1090,1100,32,1087,1088,1086,1074,1077,1088,1077,1085,1085,1099,1081,32,1087,1077,1088,1077,1085,1086,1099,1089,32,1074,32,1044,1057,1054,46"
    AddSafe "ribbon.ui.attractionJournalCancel.label", "1054,1090,1084,1077,1085,1080,1090,1100,32,1087,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088"
    AddSafe "ribbon.ui.attractionJournalCancel.screentip", "1054,1090,1084,1077,1085,1080,1090,1100,32,1087,1088,1077,1076,1087,1088,1086,1089,1084,1086,1090,1088"
    AddSafe "ribbon.ui.attractionJournalCancel.supertip", "1054,1095,1080,1089,1090,1080,1090,1100,32,1077,1079,1073,1078,1072,1090,1100,32,1087,1088,1077,1076,1074,1072,1088,1080,1090,1077,1083,1100,1085,1099,1081,32,1089,1087,1080,1089,1086,1082,32,1073,1077,1079,32,1080,1079,1084,1077,1085,1077,1085,1080,1103,32,1044,1057,1054,46"
    AddSafe "ribbon.ui.documentOtherMenu.label", "1044, 1088, 1091, 1075, 1080, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.staffGroup.label", "1050, 1072, 1076, 1088, 1099"
    AddSafe "ribbon.ui.personnelActionsMenu.label", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "ribbon.ui.openPersonnelHistoryCenter.label", "1048, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.openDataIntegrityCenter.label", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1076, 1072, 1085, 1085, 1099, 1093"
    AddSafe "ribbon.ui.openGroupedPersonnelOrder.label", "1054, 1073, 1097, 1080, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079"
End Sub

Private Sub LoadStageBUiLocalizationSafe()
    AddSafe "ribbon.ui.documentOtherMenu.screentip", "1044, 1088, 1091, 1075, 1080, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.documentOtherMenu.supertip", _
        "1044, 1086, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1076, 1086, 1082, " & _
        "1091, 1084, 1077, 1085, 1090, 1099, 32, 1044, 1057, 1054, 58, 32, 1086, 1089, 1085, 1086, 1074, 1085, " & _
        "1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079, 44, 32, 1089, 1087, 1088, 1072, 1074, 1082, 1072, 32, " & _
        "1044, 1057, 1054, 32, 1080, 32, 1088, 1072, 1087, 1086, 1088, 1090, 46"
    AddSafe "ribbon.ui.mainExport.screentip", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "ribbon.ui.mainExport.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1086, 1089, 1085, 1086, 1074, " & _
        "1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079, 32, 1087, 1086, 32, 1076, 1072, 1085, 1085, " & _
        "1099, 1084, 32, 1083, 1080, 1089, 1090, 1072, 32, 1044, 1057, 1054, 46"
    AddSafe "ribbon.ui.spravkaExport.screentip", "1057, 1087, 1088, 1072, 1074, 1082, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.spravkaExport.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1089, 1087, 1088, 1072, 1074, " & _
        "1082, 1091, 32, 1087, 1086, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1072, 1084, 32, 1044, 1057, 1054, 32, " & _
        "1076, 1083, 1103, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1075, 1086, 32, 1089, 1086, 1090, " & _
        "1088, 1091, 1076, 1085, 1080, 1082, 1072, 46"
    AddSafe "ribbon.ui.raportExport.screentip", "1056, 1072, 1087, 1086, 1088, 1090"
    AddSafe "ribbon.ui.raportExport.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1088, 1072, 1087, 1086, 1088, " & _
        "1090, 32, 1044, 1057, 1054, 32, 1080, 1083, 1080, 32, 1088, 1072, 1087, 1086, 1088, 1090, 32, 1085, 1072, " & _
        "32, 1074, 1099, 1087, 1083, 1072, 1090, 1091, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082, 46"
    AddSafe "ribbon.ui.openPaymentsSheet.screentip", "1051, 1080, 1089, 1090, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "ribbon.ui.openPaymentsSheet.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1083, 1080, 1089, 1090, 32, 1074, 1099, 1087, 1083, 1072, " & _
        "1090, 32, 1073, 1077, 1079, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074, 32, 1076, 1083, 1103, 32, " & _
        "1088, 1072, 1073, 1086, 1090, 1099, 32, 1089, 32, 1087, 1072, 1082, 1077, 1090, 1086, 1084, 46"
    AddSafe "ribbon.ui.paymentsCreatePackage.screentip", _
        "1057, 1086, 1079, 1076, 1072, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090, 32, 1074, 1099, 1087, 1083, " & _
        "1072, 1090"
    AddSafe "ribbon.ui.paymentsCreatePackage.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1085, 1086, 1074, 1099, 1081, " & _
        "32, 1087, 1072, 1082, 1077, 1090, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1087, 1086, 32, 1074, 1099, " & _
        "1073, 1088, 1072, 1085, 1085, 1099, 1084, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, " & _
        "1084, 46"
    AddSafe "ribbon.ui.paymentsOperationsMenu.screentip", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "ribbon.ui.paymentsOperationsMenu.supertip", _
        "1044, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 32, 1089, 32, 1083, 1080, 1089, 1090, 1086, 1084, 32, " & _
        "1074, 1099, 1087, 1083, 1072, 1090, 44, 32, 1087, 1086, 1080, 1089, 1082, 1086, 1084, 32, 1089, 1086, " & _
        "1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1080, 32, 1087, 1072, 1082, 1077, 1090, 1086, " & _
        "1084, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 46"
    AddSafe "ribbon.ui.paymentsSelectEmployee.screentip", "1042, 1099, 1073, 1088, 1072, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.paymentsSelectEmployee.supertip", _
        "1053, 1072, 1081, 1090, 1080, 32, 1080, 32, 1076, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1089, " & _
        "1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1074, 32, 1090, 1077, 1082, 1091, 1097, 1080, " & _
        "1081, 32, 1087, 1072, 1082, 1077, 1090, 32, 1074, 1099, 1087, 1083, 1072, 1090, 46"
    AddSafe "ribbon.ui.paymentsPasteNumbers.screentip", _
        "1042, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1083, 1080, 1095, 1085, 1099, 1077, 32, 1085, 1086, " & _
        "1084, 1077, 1088, 1072"
    AddSafe "ribbon.ui.paymentsPasteNumbers.supertip", _
        "1042, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082, 32, 1083, 1080, " & _
        "1095, 1085, 1099, 1093, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074, 32, 1076, 1083, 1103, 32, 1084, " & _
        "1072, 1089, 1089, 1086, 1074, 1086, 1075, 1086, 32, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, " & _
        "1085, 1080, 1103, 32, 1074, 1099, 1087, 1083, 1072, 1090, 46"
    AddSafe "ribbon.ui.paymentsToolsMenu.screentip", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1087, 1072, 1082, 1077, 1090, 1072"
    AddSafe "ribbon.ui.paymentsToolsMenu.supertip", _
        "1047, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1080, 1077, 32, 1086, 1073, 1097, 1080, 1093, 32, 1087, " & _
        "1086, 1083, 1077, 1081, 44, 32, 1087, 1077, 1088, 1077, 1089, 1095, 1105, 1090, 44, 32, 1087, 1088, 1077, " & _
        "1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1080, 32, 1074, 1099, 1087, 1091, 1089, 1082, " & _
        "32, 87, 111, 114, 100, 45, 1087, 1072, 1082, 1077, 1090, 1072, 46"
    AddSafe "ribbon.ui.paymentsFillShared.screentip", _
        "1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1086, 1073, 1097, 1080, 1077, 32, 1087, 1086, " & _
        "1083, 1103"
    AddSafe "ribbon.ui.paymentsFillShared.supertip", _
        "1055, 1088, 1080, 1084, 1077, 1085, 1080, 1090, 1100, 32, 1086, 1073, 1097, 1080, 1077, 32, 1087, 1072, " & _
        "1088, 1072, 1084, 1077, 1090, 1088, 1099, 32, 1082, 1086, 32, 1074, 1089, 1077, 1084, 32, 1089, 1090, " & _
        "1088, 1086, 1082, 1072, 1084, 32, 1090, 1077, 1082, 1091, 1097, 1077, 1075, 1086, 32, 1087, 1072, 1082, " & _
        "1077, 1090, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 46"
    AddSafe "ribbon.ui.paymentsRecalc.screentip", "1055, 1077, 1088, 1077, 1089, 1095, 1080, 1090, 1072, 1090, 1100, 32, 1089, 1090, 1088, 1086, 1082, 1080"
    AddSafe "ribbon.ui.paymentsRecalc.supertip", _
        "1055, 1077, 1088, 1077, 1089, 1095, 1080, 1090, 1072, 1090, 1100, 32, 1089, 1091, 1084, 1084, 1099, 32, " & _
        "1080, 32, 1087, 1072, 1088, 1072, 1084, 1077, 1090, 1088, 1099, 32, 1074, 1099, 1087, 1083, 1072, 1090, " & _
        "32, 1074, 32, 1072, 1082, 1090, 1080, 1074, 1085, 1086, 1084, 32, 1087, 1072, 1082, 1077, 1090, 1077, 46"
    AddSafe "ribbon.ui.paymentsPreview.screentip", _
        "1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1087, 1072, 1082, 1077, 1090, " & _
        "1072"
    AddSafe "ribbon.ui.paymentsPreview.supertip", _
        "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1088, 1072, 1089, 1095, 1105, 1090, 1099, 32, " & _
        "1080, 32, 1089, 1086, 1076, 1077, 1088, 1078, 1080, 1084, 1086, 1077, 32, 1087, 1072, 1082, 1077, 1090, " & _
        "1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1087, 1077, 1088, 1077, 1076, 32, 1101, 1082, 1089, " & _
        "1087, 1086, 1088, 1090, 1086, 1084, 46"
    AddSafe "ribbon.ui.paymentsExportDocx.screentip", _
        "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1074, 32, 87, 111, 114, 100, 32, 40, 46, 100, 111, 99, 120, " & _
        "41"
    AddSafe "ribbon.ui.paymentsExportDocx.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1076, 1086, 1082, 1091, 1084, " & _
        "1077, 1085, 1090, 1099, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, " & _
        "32, 1074, 32, 1092, 1086, 1088, 1084, 1072, 1090, 1077, 32, 87, 111, 114, 100, 32, 40, 46, 100, 111, 99, " & _
        "120, 41, 46"
    AddSafe "ribbon.ui.paymentsOpenFolder.screentip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1087, 1082, 1091, 32, 1082, 1085, 1080, 1075, " & _
        "1080"
    AddSafe "ribbon.ui.paymentsOpenFolder.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1074, 32, 1087, 1088, 1086, 1074, 1086, 1076, 1085, 1080, " & _
        "1082, 1077, 32, 1087, 1072, 1087, 1082, 1091, 44, 32, 1074, 32, 1082, 1086, 1090, 1086, 1088, 1086, 1081, " & _
        "32, 1088, 1072, 1089, 1087, 1086, 1083, 1086, 1078, 1077, 1085, 1072, 32, 1090, 1077, 1082, 1091, 1097, " & _
        "1072, 1103, 32, 1082, 1085, 1080, 1075, 1072, 46"
    AddSafe "ribbon.ui.allowancesMenu.screentip", "1053, 1072, 1076, 1073, 1072, 1074, 1082, 1080"
    AddSafe "ribbon.ui.allowancesMenu.supertip", _
        "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1089, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, " & _
        "1084, 1080, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082, 44, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, " & _
        "1072, 1084, 1080, 44, 32, 1084, 1072, 1089, 1089, 1086, 1074, 1099, 1084, 32, 1076, 1086, 1073, 1072, " & _
        "1074, 1083, 1077, 1085, 1080, 1077, 1084, 32, 1080, 32, 1089, 1087, 1088, 1072, 1074, 1086, 1095, 1085, " & _
        "1080, 1082, 1072, 1084, 1080, 46"
    AddSafe "ribbon.ui.riskOrder.screentip", "1055, 1088, 1080, 1082, 1072, 1079, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.riskOrder.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1088, 1080, 1082, 1072, " & _
        "1079, 32, 1085, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091, 32, 1085, 1072, 1076, 1073, 1072, " & _
        "1074, 1082, 1080, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082, 46"
    AddSafe "ribbon.ui.mnuExportAllowances.screentip", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1074"
    AddSafe "ribbon.ui.mnuExportAllowances.supertip", _
        "1042, 1099, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1099, 32, " & _
        "1087, 1086, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1072, 1084, 32, 1080, 32, 1085, 1072, 1076, 1073, " & _
        "1072, 1074, 1082, 1072, 1084, 32, 1073, 1077, 1079, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074, " & _
        "46"
    AddSafe "ribbon.ui.mnuMassImport.screentip", _
        "1052, 1072, 1089, 1089, 1086, 1074, 1086, 1077, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, " & _
        "1077"
    AddSafe "ribbon.ui.mnuMassImport.supertip", _
        "1052, 1072, 1089, 1089, 1086, 1074, 1086, 32, 1076, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1089, " & _
        "1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1087, 1086, 32, 1089, 1087, 1080, 1089, " & _
        "1082, 1091, 32, 1083, 1080, 1095, 1085, 1099, 1093, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074, 46"
    AddSafe "ribbon.ui.mnuSelectEmp.screentip", "1053, 1072, 1081, 1090, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.mnuSelectEmp.supertip", _
        "1053, 1072, 1081, 1090, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 32, 1074, " & _
        "32, 1096, 1090, 1072, 1090, 1077, 32, 1080, 32, 1087, 1086, 1076, 1089, 1090, 1072, 1074, 1080, 1090, " & _
        "1100, 32, 1077, 1075, 1086, 32, 1076, 1072, 1085, 1085, 1099, 1077, 46"
    AddSafe "ribbon.ui.mnuReferences.screentip", "1057, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1080"
    AddSafe "ribbon.ui.mnuReferences.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1080, 32, 1085, 1072, 1089, 1090, 1088, 1086, 1080, 1090, " & _
        "1100, 32, 1089, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1080, 32, 1074, 1099, 1087, 1083, " & _
        "1072, 1090, 32, 1080, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1086, 1082, 46"
    AddSafe "ribbon.ui.openEnrollmentForm.screentip", "1052, 1072, 1089, 1090, 1077, 1088, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.openEnrollmentForm.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1086, 1096, 1072, 1075, 1086, 1074, 1099, 1081, 32, " & _
        "1084, 1072, 1089, 1090, 1077, 1088, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, " & _
        "1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, " & _
        "1078, 1072, 1097, 1077, 1075, 1086, 46"
    AddSafe "ribbon.ui.enrollmentOperationsMenu.screentip", _
        "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, " & _
        "1103"
    AddSafe "ribbon.ui.enrollmentOperationsMenu.supertip", _
        "1044, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 32, 1089, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, " & _
        "1086, 1081, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 44, 32, 1095, 1077, 1088, " & _
        "1085, 1086, 1074, 1080, 1082, 1072, 1084, 1080, 44, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1086, 1084, " & _
        "32, 1080, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1086, 1084, 46"
    AddSafe "ribbon.ui.enrollmentSaveAndPrepare.screentip", "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 87, 111, 114, 100"
    AddSafe "ribbon.ui.enrollmentSaveAndPrepare.supertip", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1076, 1072, 1085, 1085, 1099, 1077, 32, 1079, " & _
        "1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1080, 32, 1089, 1092, 1086, 1088, 1084, 1080, " & _
        "1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090, 32, 1076, 1086, 1082, 1091, 1084, " & _
        "1077, 1085, 1090, 1086, 1074, 32, 87, 111, 114, 100, 46"
    AddSafe "ribbon.ui.enrollmentRefreshForm.screentip", _
        "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1080, 32, 1087, 1088, 1077, 1076, 1087, 1088, " & _
        "1086, 1089, 1084, 1086, 1090, 1088"
    AddSafe "ribbon.ui.enrollmentRefreshForm.supertip", _
        "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, " & _
        "1080, 1077, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1080, 32, 1079, 1072, 1095, 1080, 1089, 1083, " & _
        "1077, 1085, 1080, 1103, 32, 1080, 32, 1086, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1087, 1088, " & _
        "1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 46"
    AddSafe "ribbon.ui.enrollmentSaveForm.screentip", "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1095, 1077, 1088, 1085, 1086, 1074, 1080, 1082"
    AddSafe "ribbon.ui.enrollmentSaveForm.supertip", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1090, 1077, 1082, 1091, 1097, 1091, 1102, 32, " & _
        "1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, " & _
        "1103, 32, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083, 32, 1095, 1077, 1088, 1085, 1086, 1074, 1080, " & _
        "1082, 1086, 1074, 46"
    AddSafe "ribbon.ui.enrollmentSaveAndGeneratePayments.screentip", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1080, 32, 1074, 1099, 1087, 1083, 1072, 1090, " & _
        "1099"
    AddSafe "ribbon.ui.enrollmentSaveAndGeneratePayments.supertip", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, " & _
        "32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1080, 32, 1087, 1086, 1076, 1075, " & _
        "1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1089, 1074, 1103, 1079, 1072, 1085, 1085, 1099, 1077, 32, " & _
        "1074, 1099, 1087, 1083, 1072, 1090, 1099, 46"
    AddSafe "ribbon.ui.enrollmentSaveAndContinuePackage.screentip", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1080, 32, 1089, 1083, 1077, 1076, 1091, 1102, " & _
        "1097, 1080, 1081"
    AddSafe "ribbon.ui.enrollmentSaveAndContinuePackage.supertip", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1080, 1090, 1100, 32, 1090, 1077, 1082, 1091, 1097, 1091, 1102, 32, " & _
        "1082, 1072, 1088, 1090, 1086, 1095, 1082, 1091, 32, 1080, 32, 1087, 1077, 1088, 1077, 1081, 1090, 1080, " & _
        "32, 1082, 32, 1089, 1083, 1077, 1076, 1091, 1102, 1097, 1077, 1084, 1091, 32, 1074, 1086, 1077, 1085, " & _
        "1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1077, 1084, 1091, 32, 1087, 1072, 1082, 1077, 1090, 1072, " & _
        "46"
    AddSafe "ribbon.ui.enrollmentJournalMenu.screentip", "1046, 1091, 1088, 1085, 1072, 1083, 32, 1080, 32, 1089, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.enrollmentJournalMenu.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1080, 1077, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 32, 1079, " & _
        "1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 44, 32, 1088, 1072, 1073, 1086, 1090, 1072, 32, " & _
        "1089, 32, 1087, 1072, 1082, 1077, 1090, 1086, 1084, 44, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, " & _
        "1072, 32, 1080, 32, 1086, 1095, 1080, 1089, 1090, 1082, 1072, 32, 1084, 1072, 1089, 1090, 1077, 1088, " & _
        "1072, 46"
    AddSafe "ribbon.ui.openEnrollmentSheet.screentip", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.openEnrollmentSheet.supertip", _
        "1055, 1077, 1088, 1077, 1081, 1090, 1080, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 1078, 1091, " & _
        "1088, 1085, 1072, 1083, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1074, " & _
        "1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1080, 1093, 46"
    AddSafe "ribbon.ui.openSelectedEnrollmentRow.screentip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1074, 32, 1084, " & _
        "1072, 1089, 1090, 1077, 1088, 1077"
    AddSafe "ribbon.ui.openSelectedEnrollmentRow.supertip", _
        "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1091, " & _
        "1102, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 32, 1074, 32, " & _
        "1084, 1072, 1089, 1090, 1077, 1088, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 46"
    AddSafe "ribbon.ui.continueEnrollmentPackage.screentip", "1057, 1083, 1077, 1076, 1091, 1102, 1097, 1080, 1081, 32, 1074, 32, 1087, 1072, 1082, 1077, 1090, 1077"
    AddSafe "ribbon.ui.continueEnrollmentPackage.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1074, 32, 1084, 1072, 1089, 1090, 1077, 1088, 1077, 32, " & _
        "1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1089, 1083, 1077, 1076, 1091, 1102, 1097, " & _
        "1077, 1075, 1086, 32, 1074, 1086, 1077, 1085, 1085, 1086, 1089, 1083, 1091, 1078, 1072, 1097, 1077, 1075, " & _
        "1086, 32, 1080, 1079, 32, 1087, 1072, 1082, 1077, 1090, 1072, 46"
    AddSafe "ribbon.ui.exportSelectedEnrollmentPackage.screentip", _
        "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1075, 1086, " & _
        "32, 1087, 1072, 1082, 1077, 1090, 1072"
    AddSafe "ribbon.ui.exportSelectedEnrollmentPackage.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090, " & _
        "32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 32, 87, 111, 114, 100, 32, 1087, 1086, 32, " & _
        "1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1081, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 1078, " & _
        "1091, 1088, 1085, 1072, 1083, 1072, 46"
    AddSafe "ribbon.ui.exportEnrollmentPackageById.screentip", _
        "1069, 1082, 1089, 1087, 1086, 1088, 1090, 32, 1087, 1086, 32, 79, 114, 100, 101, 114, 68, 114, 97, 102, " & _
        "116, 73, 100"
    AddSafe "ribbon.ui.exportEnrollmentPackageById.supertip", _
        "1042, 1099, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 32, " & _
        "1087, 1072, 1082, 1077, 1090, 1072, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 32, " & _
        "1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1087, 1086, 32, 1080, 1076, 1077, 1085, " & _
        "1090, 1080, 1092, 1080, 1082, 1072, 1090, 1086, 1088, 1091, 32, 1095, 1077, 1088, 1085, 1086, 1074, 1080, " & _
        "1082, 1072, 46"
    AddSafe "ribbon.ui.enrollmentRefresh.screentip", _
        "1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1083, 1086, 1078, 1077, 1085, " & _
        "1080, 1103"
    AddSafe "ribbon.ui.enrollmentRefresh.supertip", _
        "1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1087, 1086, 1076, 1089, 1082, 1072, 1079, 1082, 1080, " & _
        "32, 1080, 32, 1079, 1085, 1072, 1095, 1077, 1085, 1080, 1103, 32, 1087, 1086, 32, 1076, 1072, 1085, 1085, " & _
        "1099, 1084, 32, 1096, 1090, 1072, 1090, 1085, 1086, 1075, 1086, 32, 1089, 1087, 1088, 1072, 1074, 1086, " & _
        "1095, 1085, 1080, 1082, 1072, 46"
    AddSafe "ribbon.ui.enrollmentValidate.screentip", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.enrollmentValidate.supertip", _
        "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1079, 1072, 1087, 1080, 1089, 1080, 32, 1078, " & _
        "1091, 1088, 1085, 1072, 1083, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, " & _
        "1085, 1072, 32, 1086, 1096, 1080, 1073, 1082, 1080, 32, 1080, 32, 1087, 1086, 1083, 1085, 1086, 1090, " & _
        "1091, 32, 1076, 1072, 1085, 1085, 1099, 1093, 46"
    AddSafe "ribbon.ui.enrollmentTransfer.screentip", _
        "1057, 1086, 1079, 1076, 1072, 1090, 1100, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1099, 32, 1080, 1079, " & _
        "32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.enrollmentTransfer.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1089, 1090, 1088, 1086, 1082, " & _
        "1080, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1085, 1072, 32, 1086, 1089, 1085, 1086, 1074, 1072, " & _
        "1085, 1080, 1080, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1105, 1085, 1085, 1086, 1075, 1086, 32, 1079, " & _
        "1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 46"
    AddSafe "ribbon.ui.enrollmentClearForm.screentip", "1054, 1095, 1080, 1089, 1090, 1080, 1090, 1100, 32, 1084, 1072, 1089, 1090, 1077, 1088"
    AddSafe "ribbon.ui.enrollmentClearForm.supertip", _
        "1054, 1095, 1080, 1089, 1090, 1080, 1090, 1100, 32, 1087, 1086, 1083, 1103, 32, 1084, 1072, 1089, 1090, " & _
        "1077, 1088, 1072, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103, 32, 1076, 1083, 1103, " & _
        "32, 1074, 1074, 1086, 1076, 1072, 32, 1085, 1086, 1074, 1086, 1081, 32, 1082, 1072, 1088, 1090, 1086, " & _
        "1095, 1082, 1080, 46"
    AddSafe "ribbon.ui.personnelActionsMenu.screentip", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "ribbon.ui.personnelActionsMenu.supertip", _
        "1054, 1092, 1086, 1088, 1084, 1083, 1077, 1085, 1080, 1077, 32, 1087, 1077, 1088, 1077, 1084, 1077, 1097, " & _
        "1077, 1085, 1080, 1103, 32, 1080, 32, 1080, 1089, 1082, 1083, 1102, 1095, 1077, 1085, 1080, 1103, 44, 32, " & _
        "1080, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, " & _
        "32, 1080, 32, 1086, 1073, 1097, 1080, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079, 46"
    AddSafe "ribbon.ui.openPersonnelActionsMenu.screentip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, " & _
        "1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "ribbon.ui.openPersonnelActionsMenu.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1084, 1072, 1089, 1090, 1077, 1088, 32, 1082, 1072, 1076, " & _
        "1088, 1086, 1074, 1099, 1093, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1081, 32, 40, 1087, 1077, " & _
        "1088, 1077, 1084, 1077, 1097, 1077, 1085, 1080, 1077, 44, 32, 1080, 1089, 1082, 1083, 1102, 1095, 1077, " & _
        "1085, 1080, 1077, 44, 32, 1087, 1077, 1088, 1077, 1093, 1086, 1076, 41, 46"
    AddSafe "ribbon.ui.openPersonnelHistoryCenter.screentip", "1048, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.openPersonnelHistoryCenter.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1083, 1077, 1085, 1090, 1091, 32, 1082, 1072, 1076, 1088, " & _
        "1086, 1074, 1099, 1093, 32, 1089, 1086, 1073, 1099, 1090, 1080, 1081, 44, 32, 1089, 1085, 1080, 1084, " & _
        "1082, 1086, 1074, 44, 32, 1074, 1099, 1087, 1083, 1072, 1090, 32, 1080, 32, 1076, 1086, 1082, 1091, 1084, " & _
        "1077, 1085, 1090, 1086, 1074, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 46"
    AddSafe "ribbon.ui.personnelDocumentsMenu.screentip", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.personnelDocumentsMenu.supertip", _
        "1042, 1099, 1087, 1091, 1089, 1082, 32, 1075, 1088, 1091, 1087, 1087, 1086, 1074, 1099, 1093, 32, 1082, " & _
        "1072, 1076, 1088, 1086, 1074, 1099, 1093, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1086, 1074, 32, 1087, " & _
        "1086, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1105, 1085, 1085, 1099, 1084, 32, 1089, 1086, 1073, 1099, " & _
        "1090, 1080, 1103, 1084, 46"
    AddSafe "ribbon.ui.openGroupedPersonnelOrder.screentip", "1054, 1073, 1097, 1080, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "ribbon.ui.openGroupedPersonnelOrder.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1075, 1088, 1091, 1087, 1087, " & _
        "1086, 1074, 1086, 1081, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1081, 32, 1087, 1088, 1080, 1082, " & _
        "1072, 1079, 32, 1087, 1086, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1099, 1084, 32, 1089, 1086, " & _
        "1073, 1099, 1090, 1080, 1103, 1084, 46"
    AddSafe "ribbon.ui.importData.screentip", "1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1096, 1090, 1072, 1090"
    AddSafe "ribbon.ui.importData.supertip", _
        "1048, 1084, 1087, 1086, 1088, 1090, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1072, 1082, 1090, 1091, " & _
        "1072, 1083, 1100, 1085, 1099, 1077, 32, 1076, 1072, 1085, 1085, 1099, 1077, 32, 1096, 1090, 1072, 1090, " & _
        "1085, 1086, 1075, 1086, 32, 1088, 1072, 1089, 1087, 1080, 1089, 1072, 1085, 1080, 1103, 32, 1074, 32, " & _
        "1082, 1085, 1080, 1075, 1091, 46"
    AddSafe "ribbon.ui.reportsMenu.screentip", "1054, 1090, 1095, 1105, 1090, 1099"
    AddSafe "ribbon.ui.reportsMenu.supertip", _
        "1042, 1099, 1075, 1088, 1091, 1079, 1082, 1072, 32, 1086, 1090, 1095, 1105, 1090, 1086, 1074, 32, 1074, " & _
        "32, 69, 120, 99, 101, 108, 32, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1096, 1072, " & _
        "1073, 1083, 1086, 1085, 1072, 32, 1044, 56, 57, 46"
    AddSafe "ribbon.ui.excelReport.screentip", "1042, 1099, 1075, 1088, 1091, 1079, 1082, 1072, 32, 1040, 1083, 1091, 1096, 1090, 1072"
    AddSafe "ribbon.ui.excelReport.supertip", _
        "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 69, 120, 99, 101, 108, 45, " & _
        "1074, 1099, 1075, 1088, 1091, 1079, 1082, 1091, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074, 32, " & _
        "1076, 1083, 1103, 32, 1040, 1083, 1091, 1096, 1090, 1099, 32, 47, 32, 1060, 1056, 1055, 46"
    AddSafe "ribbon.ui.systemToolsMenu.screentip", "1057, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.systemToolsMenu.supertip", _
        "1062, 1077, 1085, 1090, 1088, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1080, 32, 1094, 1077, 1083, " & _
        "1086, 1089, 1090, 1085, 1086, 1089, 1090, 1080, 32, 1076, 1072, 1085, 1085, 1099, 1093, 44, 32, 1085, " & _
        "1072, 1089, 1090, 1088, 1086, 1081, 1082, 1080, 32, 1080, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, " & _
        "1103, 32, 1086, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1077, 46"
    AddSafe "ribbon.ui.openDataIntegrityCenter.screentip", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1076, 1072, 1085, 1085, 1099, 1093"
    AddSafe "ribbon.ui.openDataIntegrityCenter.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1094, 1077, 1085, 1090, 1088, 32, 1094, 1077, 1083, 1086, " & _
        "1089, 1090, 1085, 1086, 1089, 1090, 1080, 32, 1076, 1072, 1085, 1085, 1099, 1093, 32, 1076, 1083, 1103, " & _
        "32, 1076, 1080, 1072, 1075, 1085, 1086, 1089, 1090, 1080, 1082, 1080, 32, 1082, 1072, 1076, 1088, 1086, " & _
        "1074, 1099, 1093, 32, 1090, 1072, 1073, 1083, 1080, 1094, 46"
    AddSafe "ribbon.ui.showSettings.screentip", "1053, 1072, 1089, 1090, 1088, 1086, 1081, 1082, 1080"
    AddSafe "ribbon.ui.showSettings.supertip", _
        "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1086, 1082, 1085, 1086, 32, 1087, 1072, 1088, 1072, 1084, " & _
        "1077, 1090, 1088, 1086, 1074, 32, 1080, 32, 1085, 1072, 1089, 1090, 1088, 1086, 1077, 1082, 32, 1092, " & _
        "1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103, 32, 1076, 1086, 1082, 1091, 1084, 1077, " & _
        "1085, 1090, 1086, 1074, 46"
    AddSafe "ribbon.ui.showAbout.screentip", "1054, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1077"
    AddSafe "ribbon.ui.showAbout.supertip", _
        "1055, 1086, 1082, 1072, 1079, 1072, 1090, 1100, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 32, " & _
        "1086, 32, 1074, 1077, 1088, 1089, 1080, 1080, 44, 32, 1083, 1080, 1094, 1077, 1085, 1079, 1080, 1080, 32, " & _
        "1080, 32, 1072, 1074, 1090, 1086, 1088, 1077, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1099, " & _
        "46"
    AddSafe "integrity.form.columns_header", _
        "1059, 1088, 1086, 1074, 1077, 1085, 1100, 32, 124, 32, 1050, 1072, 1090, 1077, 1075, 1086, 1088, 1080, " & _
        "1103, 32, 124, 32, 1047, 1072, 1087, 1080, 1089, 1100, 32, 124, 32, 1054, 1087, 1080, 1089, 1072, 1085, " & _
        "1080, 1077, 32, 124, 32, 1056, 1077, 1082, 1086, 1084, 1077, 1085, 1076, 1072, 1094, 1080, 1103"
    AddSafe "integrity.form.detail_hint", _
        "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1074, 1099, " & _
        "1096, 1077, 32, 1076, 1083, 1103, 32, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 1072, 32, 1087, " & _
        "1086, 1076, 1088, 1086, 1073, 1085, 1086, 1089, 1090, 1077, 1081, 32, 1080, 32, 1088, 1077, 1082, 1086, " & _
        "1084, 1077, 1085, 1076, 1072, 1094, 1080, 1080, 46"
    AddSafe "history.center.columns_header", _
        "1056, 1072, 1079, 1076, 1077, 1083, 32, 124, 32, 1044, 1072, 1090, 1072, 32, 124, 32, 1058, 1080, 1087, " & _
        "32, 47, 32, 1050, 1086, 1076, 32, 124, 32, 1044, 1077, 1090, 1072, 1083, 1080, 32, 124, 32, 73, 68"
    AddSafe "history.center.select_hint", _
        "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1080, 1079, " & _
        "32, 1090, 1072, 1073, 1083, 1080, 1094, 1099, 32, 8212, 32, 69, 118, 101, 110, 116, 73, 68, 32, 1080, 32, " & _
        "68, 111, 99, 117, 109, 101, 110, 116, 73, 68, 32, 1087, 1086, 1076, 1089, 1090, 1072, 1074, 1103, 1090, " & _
        "1089, 1103, 32, 1072, 1074, 1090, 1086, 1084, 1072, 1090, 1080, 1095, 1077, 1089, 1082, 1080, 46"
    AddSafe "personnel.grouped.events_list", _
        "1057, 1086, 1093, 1088, 1072, 1085, 1105, 1085, 1085, 1099, 1077, 32, 1082, 1072, 1076, 1088, 1086, 1074, " & _
        "1099, 1077, 32, 1089, 1086, 1073, 1099, 1090, 1080, 1103, 32, 40, 1086, 1090, 1084, 1077, 1090, 1100, " & _
        "1090, 1077, 32, 1085, 1091, 1078, 1085, 1099, 1077, 32, 1080, 1083, 1080, 32, 1086, 1089, 1090, 1072, " & _
        "1074, 1100, 1090, 1077, 32, 1074, 1089, 1077, 32, 1089, 1085, 1103, 1090, 1099, 1084, 1080, 32, 1076, " & _
        "1083, 1103, 32, 1087, 1086, 1083, 1085, 1086, 1075, 1086, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072, " & _
        "41"
    AddSafe "personnel.grouped.select_all", "1042, 1099, 1073, 1088, 1072, 1090, 1100, 32, 1074, 1089, 1077"
    AddSafe "personnel.grouped.clear_selection", "1057, 1085, 1103, 1090, 1100, 32, 1074, 1099, 1073, 1086, 1088"
    AddSafe "personnel.wizard.matches_hint", _
        "1057, 1086, 1074, 1087, 1072, 1076, 1077, 1085, 1080, 1103, 32, 40, 1085, 1072, 1078, 1084, 1080, 1090, " & _
        "1077, 32, 1076, 1083, 1103, 32, 1074, 1099, 1073, 1086, 1088, 1072, 41"
    AddSafe "enrollment.tip.date", _
        "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 1099, 58, 32, 1044, 1044, 46, 1052, 1052, 46, " & _
        "1043, 1043, 1043, 1043"
    AddSafe "enrollment.tip.inn", _
        "1048, 1053, 1053, 32, 1092, 1080, 1079, 1080, 1095, 1077, 1089, 1082, 1086, 1075, 1086, 32, 1083, 1080, " & _
        "1094, 1072, 58, 32, 49, 50, 32, 1094, 1080, 1092, 1088"
    AddSafe "enrollment.tip.snils", _
        "1057, 1053, 1048, 1051, 1057, 58, 32, 49, 49, 32, 1094, 1080, 1092, 1088, 32, 40, 88, 88, 88, 45, 88, 88, " & _
        "88, 45, 88, 88, 88, 32, 88, 88, 41"
    AddSafe "enrollment.tip.passport_series", _
        "1057, 1077, 1088, 1080, 1103, 32, 1087, 1072, 1089, 1087, 1086, 1088, 1090, 1072, 58, 32, 52, 32, 1094, " & _
        "1080, 1092, 1088, 1099"
    AddSafe "enrollment.tip.passport_number", _
        "1053, 1086, 1084, 1077, 1088, 32, 1087, 1072, 1089, 1087, 1086, 1088, 1090, 1072, 58, 32, 54, 32, 1094, " & _
        "1080, 1092, 1088"
    AddSafe "enrollment.tip.passport_code", _
        "1050, 1086, 1076, 32, 1087, 1086, 1076, 1088, 1072, 1079, 1076, 1077, 1083, 1077, 1085, 1080, 1103, 58, " & _
        "32, 88, 88, 88, 45, 88, 88, 88"
End Sub

Private Sub LoadOperatorSurfaceLocalizationSafe()
    AddSafe "main.order.date_format.prompt", "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 32, 1074, 32, 1086, 1089, 1085, 1086, 1074, 1085, 1086, 1084, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1077, 32, 1044, 1057, 1054"
    AddSafe "main.order.date_format.words", "1044, 1072, 58, 32, 1084, 1077, 1089, 1103, 1094, 1099, 32, 1089, 1083, 1086, 1074, 1072, 1084, 1080"
    AddSafe "main.order.date_format.numeric", "1053, 1077, 1090, 58, 32, 1086, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1094, 1080, 1092, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1072, 1090, 1099"
    AddSafe "main.order.date_format.cancel", "1054, 1090, 1084, 1077, 1085, 1072, 58, 32, 1087, 1088, 1077, 1082, 1088, 1072, 1090, 1080, 1090, 1100, 32, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1077"
    AddSafe "main.order.date_format.title", "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "main.order.date_format.title", "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "main.order.validation.incomplete_period", "1053, 1077, 1087, 1086, 1083, 1085, 1099, 1081, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 123, 114, 111, 119, 125, 46, 32, 1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1077, 32, 1086, 1073, 1077, 32, 1076, 1072, 1090, 1099, 32, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1080, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 46"
    AddSafe "main.order.validation.invalid_period", "1053, 1077, 1088, 1072, 1089, 1087, 1086, 1079, 1085, 1072, 1074, 1072, 1077, 1084, 1072, 32, 1076, 1072, 1090, 1072, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1072, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 123, 114, 111, 119, 125, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1086, 1073, 1077, 32, 1076, 1072, 1090, 1099, 46"
    AddSafe "main.order.validation.reversed_period", "1044, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1088, 1072, 1085, 1100, 1096, 1077, 32, 1076, 1072, 1090, 1099, 32, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 123, 114, 111, 119, 125, 46, 32, 1048, 1089, 1087, 1088, 1072, 1074, 1100, 1090, 1077, 32, 1087, 1086, 1088, 1103, 1076, 1086, 1082, 32, 1076, 1072, 1090, 46"
    AddSafe "ribbon.ui.docsGroup.label", "1055, 1088, 1080, 1082, 1072, 1079, 1099, 32, 1087, 1086, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.paymentsGroup.label", "1056, 1072, 1087, 1086, 1088, 1090, 1099, 32, 1080, 32, 1089, 1087, 1088, 1072, 1074, 1082, 1080"
    AddSafe "ribbon.ui.staffGroup.label", "1054, 1090, 1076, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080"
    AddSafe "ribbon.ui.dataGroup.label", "1044, 1072, 1085, 1085, 1099, 1077, 32, 1080, 32, 1089, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.systemGroup.label", "1053, 1072, 32, 1080, 1089, 1087, 1099, 1090, 1072, 1085, 1080, 1080"
    AddSafe "ribbon.ui.mainExport.label", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "ribbon.ui.riskOrder.label", "1055, 1088, 1080, 1082, 1072, 1079, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.raportMenu.label", "1056, 1072, 1087, 1086, 1088, 1090"
    AddSafe "ribbon.ui.raportDso.label", "1056, 1072, 1087, 1086, 1088, 1090, 32, 1085, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.raportRisk.label", "1056, 1072, 1087, 1086, 1088, 1090, 32, 1085, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.spravkaExport.label", "1057, 1087, 1088, 1072, 1074, 1082, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.attractionListExport.label", "1057, 1087, 1080, 1089, 1086, 1082, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.attractionJournalMenu.label", "1046, 1091, 1088, 1085, 1072, 1083, 32, 8594, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.attractionJournalAddEmployees.label", "1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074"
    AddSafe "ribbon.ui.attractionJournalPreview.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089"
    AddSafe "ribbon.ui.attractionJournalConfirm.label", "1055, 1086, 1076, 1090, 1074, 1077, 1088, 1076, 1080, 1090, 1100, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089"
    AddSafe "ribbon.ui.attractionJournalCancel.label", "1054, 1090, 1084, 1077, 1085, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088"
    AddSafe "ribbon.ui.mnuExportAllowances.label", "1055, 1088, 1080, 1082, 1072, 1079, 1099, 32, 1087, 1086, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1072, 1084"
    AddSafe "ribbon.ui.allowancePreparationMenu.label", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1072, 32, 1089, 1087, 1080, 1089, 1082, 1072"
    AddSafe "ribbon.ui.openPaymentsSheet.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1083, 1080, 1089, 1090, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "ribbon.ui.mnuMassImport.label", "1052, 1072, 1089, 1089, 1086, 1074, 1086, 1077, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.mnuSelectEmp.label", "1053, 1072, 1081, 1090, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.smartValidate.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1083, 1080, 1089, 1090"
    AddSafe "ribbon.ui.importReportsMenu.label", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 32, 1086, 1090, 1095, 1105, 1090, 1099"
    AddSafe "ribbon.ui.importData.label", "1054, 1073, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1096, 1090, 1072, 1090"
    AddSafe "ribbon.ui.importWordRaport.label", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072"
    AddSafe "ribbon.ui.excelReport.label", "1042, 1099, 1075, 1088, 1091, 1079, 1082, 1072, 32, 1040, 1083, 1091, 1096, 1090, 1072"
    AddSafe "ribbon.ui.validateZP12.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1044, 56, 57"
    AddSafe "ribbon.ui.serviceMenu.label", "1057, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.mnuReferences.label", "1057, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1080"
    AddSafe "ribbon.ui.showSettings.label", "1053, 1072, 1089, 1090, 1088, 1086, 1081, 1082, 1080"
    AddSafe "ribbon.ui.showAbout.label", "1054, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1077"
    AddSafe "ribbon.ui.personnelOperationsMenu.label", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1086, 1087, 1077, 1088, 1072, 1094, 1080, 1080"
    AddSafe "ribbon.ui.enrollmentOperationsMenu.label", "1047, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1077"
    AddSafe "ribbon.ui.openEnrollmentForm.label", "1052, 1072, 1089, 1090, 1077, 1088, 32, 1079, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.openPersonnelActionsMenu.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"
    AddSafe "ribbon.ui.openPersonnelHistoryCenter.label", "1048, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072"
    AddSafe "ribbon.ui.personnelDocumentsMenu.label", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.openDataIntegrityCenter.label", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1094, 1077, 1083, 1086, 1089, 1090, 1085, 1086, 1089, 1090, 1080"
    AddSafe "ribbon.ui.paymentPackagesMenu.label", "1055, 1072, 1082, 1077, 1090, 1099, 32, 1074, 1099, 1087, 1083, 1072, 1090"

    AddSafe "ribbon.ui.raportMenu.screentip", "1056, 1072, 1087, 1086, 1088, 1090, 1099"
    AddSafe "ribbon.ui.raportMenu.supertip", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1090, 1080, 1087, 32, 1088, 1072, 1087, 1086, 1088, 1090, 1072, 32, 1076, 1083, 1103, 32, 1074, 1099, 1075, 1088, 1091, 1079, 1082, 1080, 32, 1074, 32, 87, 111, 114, 100, 46"
    AddSafe "ribbon.ui.raportDso.screentip", "1056, 1072, 1087, 1086, 1088, 1090, 32, 1085, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.raportDso.supertip", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1088, 1072, 1087, 1086, 1088, 1090, 32, 1085, 1072, 32, 1044, 1057, 1054, 46"
    AddSafe "ribbon.ui.raportRisk.screentip", "1056, 1072, 1087, 1086, 1088, 1090, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.raportRisk.supertip", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1072, 1090, 1100, 32, 1088, 1072, 1087, 1086, 1088, 1090, 32, 1085, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 1091, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082, 46"
    AddSafe "ribbon.ui.allowancePreparationMenu.screentip", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1072, 32, 1089, 1087, 1080, 1089, 1082, 1072"
    AddSafe "ribbon.ui.allowancePreparationMenu.supertip", "1054, 1087, 1077, 1088, 1072, 1094, 1080, 1080, 32, 1087, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1080, 32, 1089, 1087, 1080, 1089, 1082, 1072, 32, 1074, 1099, 1087, 1083, 1072, 1090, 46"
    AddSafe "ribbon.ui.importReportsMenu.screentip", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 32, 1086, 1090, 1095, 1105, 1090, 1099"
    AddSafe "ribbon.ui.importReportsMenu.supertip", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1076, 1072, 1085, 1085, 1099, 1093, 32, 1080, 32, 1086, 1090, 1095, 1105, 1090, 1099, 46"
    AddSafe "ribbon.ui.serviceMenu.screentip", "1057, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.serviceMenu.supertip", "1057, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 1080, 44, 32, 1085, 1072, 1089, 1090, 1088, 1086, 1081, 1082, 1080, 32, 1080, 32, 1089, 1074, 1077, 1076, 1077, 1085, 1080, 1103, 32, 1086, 32, 1087, 1088, 1086, 1075, 1088, 1072, 1084, 1084, 1077, 46"
    AddSafe "ribbon.ui.personnelOperationsMenu.screentip", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1086, 1077, 1088, 1072, 1094, 1080, 1080"
    AddSafe "ribbon.ui.personnelOperationsMenu.supertip", "1047, 1072, 1095, 1080, 1089, 1083, 1077, 1085, 1080, 1077, 44, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103, 44, 32, 1080, 1089, 1090, 1086, 1088, 1080, 1103, 32, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1094, 1077, 1083, 1086, 1089, 1090, 1085, 1086, 1089, 1090, 1080, 46"
    AddSafe "ribbon.ui.paymentPackagesMenu.screentip", "1055, 1072, 1082, 1077, 1090, 1099, 32, 1074, 1099, 1087, 1083, 1072, 1090"
    AddSafe "ribbon.ui.paymentPackagesMenu.supertip", "1057, 1086, 1079, 1076, 1072, 1085, 1080, 1077, 32, 1080, 32, 1086, 1073, 1088, 1072, 1073, 1086, 1090, 1082, 1072, 32, 1087, 1072, 1082, 1077, 1090, 1086, 1074, 32, 1074, 1099, 1087, 1083, 1072, 1090, 46"
    AddSafe "ribbon.ui.attractionJournalMenu.screentip", "1046, 1091, 1088, 1085, 1072, 1083, 32, 8594, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.attractionJournalMenu.supertip", "1044, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1080, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 32, 1076, 1072, 1085, 1085, 1099, 1093, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 32, 1074, 32, 1044, 1057, 1054, 46"

    AddSafe "attraction.ribbon.title", "1046, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103"
    AddSafe "attraction.ribbon.active_required", "1053, 1077, 1086, 1073, 1093, 1086, 1076, 1080, 1084, 1086, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1083, 1080, 1089, 1090, 32, 1046, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103, 32, 1074, 32, 1101, 1090, 1086, 1081, 32, 1082, 1085, 1080, 1075, 1077, 46"
    AddSafe "attraction.ribbon.add_failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1080, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "attraction.ribbon.preview_failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1077, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "attraction.ribbon.confirm_failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 32, 1087, 1086, 1076, 1090, 1074, 1077, 1088, 1078, 1076, 1077, 1085, 1080, 1080, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "attraction.ribbon.cancel_failed", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1087, 1088, 1080, 1086, 1090, 1084, 1077, 1085, 1077, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 1072, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "ribbon.references.edit_hint", "1054, 1090, 1082, 1088, 1086, 1081, 1090, 1077, 32, 1083, 1080, 1089, 1090, 32, 1057, 1087, 1088, 1072, 1074, 1086, 1095, 1085, 1080, 1082, 95, 1058, 1080, 1087, 1099, 95, 1042, 1099, 1087, 1083, 1072, 1090, 32, 1076, 1083, 1103, 32, 1088, 1077, 1076, 1072, 1082, 1090, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103, 46, 32, 1055, 1086, 1089, 1083, 1077, 32, 1087, 1077, 1088, 1077, 1093, 1086, 1076, 1072, 32, 1085, 1072, 32, 1076, 1088, 1091, 1075, 1086, 1081, 32, 1083, 1080, 1089, 1090, 1086, 1085, 32, 1076, 1088, 1091, 1075, 1086, 1081, 32, 1086, 1085, 32, 1073, 1091, 1076, 1077, 1090, 32, 1089, 1082, 1088, 1099, 1090, 46"
End Sub

Private Sub AddSafe(ByVal key As String, ByVal codePointsCsv As String)
    AddTranslation DEFAULT_LANGUAGE_CODE, key, CodePointsCsvToText(codePointsCsv)
End Sub

Private Function CodePointsCsvToText(ByVal codePointsCsv As String) As String
    Dim parts() As String
    Dim i As Long
    Dim token As String
    Dim codePoint As Long
    Dim resultText As String

    If Len(Trim$(codePointsCsv)) = 0 Then Exit Function

    codePointsCsv = Replace$(codePointsCsv, vbCr, "")
    codePointsCsv = Replace$(codePointsCsv, vbLf, "")
    parts = Split(codePointsCsv, ",")
    For i = LBound(parts) To UBound(parts)
        token = Trim$(parts(i))
        If Len(token) = 0 Then GoTo ContinueLoop
        If Not TryParseCodePointToken(token, codePoint) Then GoTo ContinueLoop

        resultText = resultText & ChrW$(codePoint)
ContinueLoop:
    Next i

    CodePointsCsvToText = resultText
End Function

Private Function TryParseCodePointToken(ByVal token As String, ByRef codePoint As Long) As Boolean
    On Error GoTo ParseFailed

    If Not IsNumeric(token) Then Exit Function

    codePoint = CLng(token)
    If codePoint < 0 Or codePoint > 65535 Then Exit Function

    TryParseCodePointToken = True
    Exit Function

ParseFailed:
    codePoint = 0
End Function

Private Sub LoadOperatorWorkflowV2LocalizationSafe()
    AddSafe "ribbon.ui.journalGroup.label", "1046, 1091, 1088, 1085, 1072, 1083, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.journalOpen.label", "49, 46, 32, 1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.journalFillMenu.label", "50, 46, 32, 1047, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.journalAddEmployees.label", "1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1087, 1086, 32, 1085, 1086, 1084, 1077, 1088, 1072, 1084, 32, 47, 32, 1074, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082"
    AddSafe "ribbon.ui.journalSelectFromStaff.label", "1042, 1099, 1073, 1088, 1072, 1090, 1100, 32, 1080, 1079, 32, 1064, 1090, 1072, 1090, 1072"
    AddSafe "ribbon.ui.journalLoadLastMonth.label", "1047, 1072, 1075, 1088, 1091, 1079, 1080, 1090, 1100, 32, 1087, 1086, 1089, 1083, 1077, 1076, 1085, 1080, 1081, 32, 1084, 1077, 1089, 1103, 1094"
    AddSafe "ribbon.ui.journalRemoveSelected.label", "1059, 1076, 1072, 1083, 1080, 1090, 1100, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1099, 1093, 32, 1080, 1079, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072"
    AddSafe "ribbon.ui.journalCancelPreview.label", "1054, 1090, 1084, 1077, 1085, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088"
    AddSafe "ribbon.ui.journalCheck.label", "51, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "ribbon.ui.journalTransfer.label", "52, 46, 32, 1055, 1077, 1088, 1077, 1085, 1077, 1089, 1090, 1080, 32, 1074, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.dsoPreparationGroup.label", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1082, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.dsoOpen.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.dsoImportWord.label", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1080, 1079, 32, 87, 111, 114, 100"
    AddSafe "ribbon.ui.dsoCheck.label", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.dsoDocumentsGroup.label", "1044, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099, 32, 1087, 1086, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.dsoDocumentPackage.label", "53, 46, 32, 1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.dsoDocumentPackageSplit.label", "53, 46, 32, 1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "ribbon.ui.dsoDocumentQuickMenu.label", "1041, 1099, 1089, 1090, 1088, 1099, 1077, 32, 1082, 1086, 1084, 1072, 1085, 1076, 1099, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074"
    AddSafe "ribbon.ui.mainExport.label", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.riskOrder.label", "1055, 1088, 1080, 1082, 1072, 1079, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.raportDsoExport.label", "1056, 1072, 1087, 1086, 1088, 1090, 1099, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.raportRiskExport.label", "1056, 1072, 1087, 1086, 1088, 1090, 1099, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "ribbon.ui.spravkaExport.label", "1057, 1087, 1088, 1072, 1074, 1082, 1072, 32, 1044, 1057, 1054"
    AddSafe "ribbon.ui.attractionListExport.label", "1057, 1087, 1080, 1089, 1086, 1082, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103"
    AddSafe "ribbon.ui.dsoOpenFolder.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1087, 1082, 1091"
    AddSafe "ribbon.ui.allowancesGroup.label", "1054, 1090, 1076, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1085, 1072, 1076, 1073, 1072, 1074, 1082, 1080"
    AddSafe "ribbon.ui.allowancesPrepareMenu.label", "1055, 1086, 1076, 1075, 1086, 1090, 1086, 1074, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082"
    AddSafe "ribbon.ui.allowancesExport.label", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1087, 1088, 1080, 1082, 1072, 1079"
    AddSafe "ribbon.ui.dataGroup.label", "1044, 1072, 1085, 1085, 1099, 1077, 32, 1080, 32, 1089, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.dataReportsMenu.label", "1044, 1072, 1085, 1085, 1099, 1077, 32, 1080, 32, 1086, 1090, 1095, 1105, 1090, 1099"
    AddSafe "ribbon.ui.dataChecksMenu.label", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1080"
    AddSafe "ribbon.ui.dataServiceMenu.label", "1057, 1077, 1088, 1074, 1080, 1089"
    AddSafe "ribbon.ui.systemGroup.label", "1053, 1072, 32, 1080, 1089, 1087, 1099, 1090, 1072, 1085, 1080, 1080"
    AddSafe "operator.preview.title", "1055, 1088, 1086, 1074, 1077, 1088, 1082, 1072, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1072, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 32, 1074, 32, 1044, 1057, 1054"
    AddSafe "operator.preview.instruction", "1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1089, 1090, 1088, 1086, 1082, 1080, 44, 32, 1087, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1077, 32, 1086, 1090, 1076, 1077, 1083, 1100, 1085, 1099, 1077, 32, 1086, 1096, 1080, 1073, 1082, 1080, 32, 1080, 1083, 1080, 32, 1087, 1077, 1088, 1077, 1081, 1076, 1080, 1090, 1077, 32, 1082, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 46"
    AddSafe "operator.preview.columns", "1057, 1090, 1088, 1086, 1082, 1072, 32, 124, 32, 1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 32, 124, 32, 1060, 1048, 1054, 32, 124, 32, 1044, 1086, 32, 124, 32, 1055, 1086, 1089, 1083, 1077, 32, 124, 32, 1044, 1085, 1080, 32, 124, 32, 1044, 1077, 1081, 1089, 1090, 1074, 1080, 1077, 32, 124, 32, 1056, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090, 32, 124, 32, 1055, 1088, 1080, 1095, 1080, 1085, 1072"
    AddSafe "operator.preview.source_row", "1057, 1090, 1088, 1086, 1082, 1072, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072"
    AddSafe "operator.preview.personal_number", "1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088"
    AddSafe "operator.preview.name", "1060, 1048, 1054"
    AddSafe "operator.preview.before", "1044, 1086"
    AddSafe "operator.preview.after", "1055, 1086, 1089, 1083, 1077"
    AddSafe "operator.preview.days", "1044, 1085, 1080"
    AddSafe "operator.preview.result", "1056, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090"
    AddSafe "operator.preview.reason", "1055, 1088, 1080, 1095, 1080, 1085, 1072"
    AddSafe "operator.preview.rows", "1089, 1090, 1088, 1086, 1082"
    AddSafe "operator.preview.period", "1055, 1077, 1088, 1080, 1086, 1076"
    AddSafe "operator.preview.total", "1042, 1089, 1077, 1075, 1086"
    AddSafe "operator.preview.add", "1076, 1086, 1073, 1072, 1074, 1080, 1090, 1100"
    AddSafe "operator.preview.change", "1080, 1079, 1084, 1077, 1085, 1080, 1090, 1100"
    AddSafe "operator.preview.unchanged", "1073, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081"
    AddSafe "operator.preview.skip_count", "1087, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1100"
    AddSafe "operator.preview.errors", "1086, 1096, 1080, 1073, 1082, 1080"
    AddSafe "operator.preview.choose_row", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1076, 1083, 1103, 32, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 1072, 32, 1076, 1077, 1090, 1072, 1083, 1077, 1081, 46"
    AddSafe "operator.preview.go_to_error", "1050, 32, 1086, 1096, 1080, 1073, 1082, 1077"
    AddSafe "operator.preview.skip", "1055, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1100, 32, 1089, 1090, 1088, 1086, 1082, 1091"
    AddSafe "operator.preview.open_dso", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1044, 1057, 1054"
    AddSafe "operator.preview.documents", "1044, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099"
    AddSafe "operator.preview.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "operator.preview.transfer", "1055, 1077, 1088, 1077, 1085, 1077, 1089, 1090, 1080, 32, 1074, 32, 1044, 1057, 1054"
    AddSafe "operator.preview.filter_all", "1042, 1089, 1077"
    AddSafe "operator.preview.filter_errors", "1058, 1086, 1083, 1100, 1082, 1086, 32, 1086, 1096, 1080, 1073, 1082, 1080"
    AddSafe "operator.preview.filter_changes", "1048, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103"
    AddSafe "operator.preview.filter_unchanged", "1041, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081"
    AddSafe "operator.preview.search", "1055, 1086, 1080, 1089, 1082"
    AddSafe "operator.preview.result_change_code", "1041, 1091, 1076, 1077, 1090, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085"
    AddSafe "operator.preview.result_no_change_code", "1041, 1077, 1079, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1081"
    AddSafe "operator.preview.ready", "1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1087, 1088, 1077, 1076, 1083, 1086, 1078, 1077, 1085, 1085, 1099, 1077, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103, 46"
    AddSafe "operator.preview.invalid", "1053, 1077, 1082, 1086, 1090, 1086, 1088, 1099, 1077, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 1090, 1088, 1077, 1073, 1091, 1102, 1090, 32, 1074, 1085, 1080, 1084, 1072, 1085, 1080, 1103, 46"
    AddSafe "operator.preview.failed", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1087, 1086, 1089, 1090, 1088, 1086, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 46"
    AddSafe "operator.preview.no_error", "1057, 1090, 1088, 1086, 1082, 1072, 32, 1089, 32, 1086, 1096, 1080, 1073, 1082, 1086, 1081, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1072, 46"
    AddSafe "operator.preview.skip_failed", "1042, 1099, 1073, 1088, 1072, 1085, 1085, 1091, 1102, 32, 1089, 1090, 1088, 1086, 1082, 1091, 32, 1085, 1077, 1083, 1100, 1079, 1103, 32, 1087, 1088, 1086, 1087, 1091, 1089, 1090, 1080, 1090, 1100, 46"
    AddSafe "operator.preview.transfer_blocked", "1055, 1077, 1088, 1077, 1085, 1086, 1089, 32, 1079, 1072, 1073, 1083, 1086, 1082, 1080, 1088, 1086, 1074, 1072, 1085, 46, 32, 1048, 1089, 1087, 1088, 1072, 1074, 1100, 1090, 1077, 32, 1086, 1096, 1080, 1073, 1082, 1080, 32, 1080, 32, 1087, 1086, 1074, 1090, 1086, 1088, 1080, 1090, 1077, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1091, 46"
    AddSafe "operator.preview.transfer_done", "1055, 1077, 1088, 1077, 1085, 1086, 1089, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1077, 1085, 46, 32, 1050, 1085, 1080, 1075, 1072, 32, 1085, 1077, 32, 1089, 1086, 1093, 1088, 1072, 1085, 1077, 1085, 1072, 32, 1072, 1074, 1090, 1086, 1084, 1072, 1090, 1080, 1095, 1077, 1089, 1082, 1080, 46"
    AddSafe "operator.preview.transfer_failed", "1055, 1077, 1088, 1077, 1085, 1086, 1089, 32, 1085, 1077, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1077, 1085, 46, 32, 1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1088, 1077, 1079, 1091, 1083, 1100, 1090, 1072, 1090, 32, 1080, 32, 1087, 1086, 1074, 1090, 1086, 1088, 1080, 1090, 1077, 32, 1087, 1086, 1087, 1099, 1090, 1082, 1091, 46"
    AddSafe "operator.package.title", "1055, 1072, 1082, 1077, 1090, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 32, 1087, 1086, 32, 1044, 1057, 1054"
    AddSafe "operator.package.instruction", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099, 32, 1080, 32, 1087, 1072, 1087, 1082, 1091, 32, 1076, 1083, 1103, 32, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1103, 46"
    AddSafe "operator.package.scope", "1048, 1089, 1090, 1086, 1095, 1085, 1080, 1082, 58, 32, 1083, 1080, 1089, 1090, 32, 1044, 1057, 1054, 32, 124, 32, 1087, 1086, 1076, 1093, 1086, 1076, 1103, 1097, 1080, 1093, 32, 1089, 1090, 1088, 1086, 1082, 58, 32"
    AddSafe "operator.package.scope_error", "1048, 1089, 1090, 1086, 1095, 1085, 1080, 1082, 58, 32, 1083, 1080, 1089, 1090, 32, 1044, 1057, 1054, 32, 1085, 1077, 1076, 1086, 1089, 1090, 1091, 1087, 1077, 1085, 46"
    AddSafe "operator.package.main", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079, 32, 1044, 1057, 1054"
    AddSafe "operator.package.risk", "1055, 1088, 1080, 1082, 1072, 1079, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "operator.package.dso_reports", "1056, 1072, 1087, 1086, 1088, 1090, 1099, 32, 1044, 1057, 1054"
    AddSafe "operator.package.risk_reports", "1056, 1072, 1087, 1086, 1088, 1090, 1099, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082"
    AddSafe "operator.package.certificate", "1057, 1087, 1088, 1072, 1074, 1082, 1080, 32, 1044, 1057, 1054"
    AddSafe "operator.package.attraction_list", "1057, 1087, 1080, 1089, 1086, 1082, 32, 1087, 1088, 1080, 1074, 1083, 1077, 1095, 1077, 1085, 1080, 1103"
    AddSafe "operator.package.date_format", "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 32, 1086, 1089, 1085, 1086, 1074, 1085, 1086, 1075, 1086, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"
    AddSafe "operator.package.numeric", "1062, 1080, 1092, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1072, 1090, 1099"
    AddSafe "operator.package.words", "1052, 1077, 1089, 1103, 1094, 1099, 32, 1089, 1083, 1086, 1074, 1072, 1084, 1080"
    AddSafe "operator.package.folder", "1055, 1072, 1087, 1082, 1072, 32, 1074, 1099, 1074, 1086, 1076, 1072"
    AddSafe "operator.package.browse", "1054, 1073, 1079, 1086, 1088"
    AddSafe "operator.package.folder_picker", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1087, 1072, 1087, 1082, 1091, 32, 1074, 1099, 1074, 1086, 1076, 1072"
    AddSafe "operator.package.run", "1057, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1086, 1077"
    AddSafe "operator.package.stop", "1054, 1089, 1090, 1072, 1085, 1086, 1074, 1080, 1090, 1100, 32, 1087, 1086, 1089, 1083, 1077, 32, 1090, 1077, 1082, 1091, 1097, 1077, 1075, 1086"
    AddSafe "operator.package.retry", "1055, 1086, 1074, 1090, 1086, 1088, 1080, 1090, 1100, 32, 1086, 1096, 1080, 1073, 1082, 1080"
    AddSafe "operator.package.close", "1047, 1072, 1082, 1088, 1099, 1090, 1100"
    AddSafe "operator.package.ready", "1043, 1086, 1090, 1086, 1074, 1086, 32, 1082, 32, 1079, 1072, 1087, 1091, 1089, 1082, 1091"
    AddSafe "operator.package.summary", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1099, 32, 1080, 32, 1087, 1072, 1087, 1082, 1091, 32, 1074, 1099, 1074, 1086, 1076, 1072, 46"
    AddSafe "operator.package.running_short", "1060, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1077, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 46, 46, 46"
    AddSafe "operator.package.running", "1060, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1077, 58, 32, 123, 114, 111, 117, 116, 101, 125, 46, 46, 46"
    AddSafe "operator.package.stop_requested", "1054, 1089, 1090, 1072, 1085, 1086, 1074, 1082, 1072, 32, 1079, 1072, 1087, 1088, 1086, 1096, 1077, 1085, 1072, 32, 1087, 1086, 1089, 1083, 1077, 32, 1090, 1077, 1082, 1091, 1097, 1077, 1075, 1086, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1072, 46"
    AddSafe "operator.package.completed", "1047, 1072, 1074, 1077, 1088, 1096, 1077, 1085, 1086"
    AddSafe "operator.package.cancelled", "1054, 1089, 1090, 1072, 1085, 1086, 1074, 1083, 1077, 1085, 1086, 32, 1087, 1086, 1083, 1100, 1079, 1086, 1074, 1072, 1090, 1077, 1083, 1077, 1084"
    AddSafe "operator.package.partial", "1047, 1072, 1074, 1077, 1088, 1096, 1077, 1085, 1086, 32, 1089, 32, 1079, 1072, 1084, 1077, 1095, 1072, 1085, 1080, 1103, 1084, 1080"
    AddSafe "operator.package.report_ok", "1043, 1086, 1090, 1086, 1074, 1086"
    AddSafe "operator.package.report_error", "1054, 1096, 1080, 1073, 1082, 1072"
    AddSafe "operator.package.report_stopped", "1054, 1089, 1090, 1072, 1085, 1086, 1074, 1083, 1077, 1085, 1086"
    AddSafe "operator.package.no_selection", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1093, 1086, 1090, 1103, 32, 1073, 1099, 32, 1086, 1076, 1080, 1085, 32, 1090, 1080, 1087, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1072, 46"
    AddSafe "operator.package.no_file", "1055, 1086, 1089, 1083, 1077, 32, 1084, 1072, 1088, 1096, 1088, 1091, 1090, 1072, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 32, 1085, 1086, 1074, 1099, 1081, 32, 1080, 1083, 1080, 32, 1080, 1079, 1084, 1077, 1085, 1105, 1085, 1085, 1099, 1081, 32, 68, 79, 67, 88, 46"
    AddSafe "operator.package.wrong_file", "1052, 1072, 1088, 1096, 1088, 1091, 1090, 32, 1089, 1086, 1079, 1076, 1072, 1083, 32, 68, 79, 67, 88, 32, 1089, 32, 1085, 1077, 1086, 1078, 1080, 1076, 1072, 1085, 1085, 1099, 1084, 32, 1080, 1084, 1077, 1085, 1077, 1084, 32, 1080, 1083, 1080, 32, 1090, 1080, 1087, 1086, 1084, 46"
    AddSafe "operator.package.no_last_folder", "1055, 1086, 1089, 1083, 1077, 1076, 1085, 1103, 1103, 32, 1091, 1089, 1087, 1077, 1096, 1085, 1072, 1103, 32, 1087, 1072, 1087, 1082, 1072, 32, 1087, 1072, 1082, 1077, 1090, 1072, 32, 1077, 1097, 1105, 32, 1085, 1077, 32, 1086, 1087, 1088, 1077, 1076, 1077, 1083, 1077, 1085, 1072, 46, 32, 1055, 1072, 1087, 1082, 1072, 32, 1087, 1086, 32, 1091, 1084, 1086, 1083, 1095, 1072, 1085, 1080, 1102, 58, 32, 123, 102, 111, 108, 100, 101, 114, 125"
    AddSafe "operator.package.open_folder", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1087, 1082, 1091, 32, 1087, 1086, 1089, 1083, 1077, 1076, 1085, 1077, 1075, 1086, 32, 1087, 1072, 1082, 1077, 1090, 1072"
    AddSafe "operator.journal.remove_active_sheet", "1057, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1072, 1082, 1090, 1080, 1074, 1080, 1088, 1091, 1081, 1090, 1077, 32, 1083, 1080, 1089, 1090, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 46"
    AddSafe "operator.journal.remove_none", "1057, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1074, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1086, 1076, 1085, 1091, 32, 1080, 1083, 1080, 32, 1085, 1077, 1089, 1082, 1086, 1083, 1100, 1082, 1086, 32, 1089, 1090, 1088, 1086, 1082, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 46"
    AddSafe "operator.journal.remove_prompt", "1059, 1076, 1072, 1083, 1080, 1090, 1100, 32, 1074, 1099, 1073, 1088, 1072, 1085, 1085, 1099, 1093, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1080, 1079, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 63"
    AddSafe "operator.journal.remove_journal_only", "1048, 1079, 1084, 1077, 1085, 1103, 1077, 1090, 1089, 1103, 32, 1090, 1086, 1083, 1100, 1082, 1086, 32, 1078, 1091, 1088, 1085, 1072, 1083, 59, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 1044, 1057, 1054, 32, 1085, 1077, 32, 1091, 1076, 1072, 1083, 1103, 1102, 1090, 1089, 1103, 46"
    AddSafe "operator.journal.remove_done", "1059, 1076, 1072, 1083, 1077, 1085, 1086, 32, 1080, 1079, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.picker.title", "1042, 1099, 1073, 1086, 1088, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1080, 1079, 32, 1064, 1090, 1072, 1090, 1072"
    AddSafe "operator.picker.instruction", "1054, 1090, 1084, 1077, 1090, 1100, 1090, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1080, 32, 1076, 1086, 1073, 1072, 1074, 1100, 1090, 1077, 32, 1080, 1093, 32, 1074, 32, 1090, 1077, 1082, 1091, 1097, 1080, 1081, 32, 1084, 1077, 1089, 1103, 1094, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 46"
    AddSafe "operator.picker.search", "1055, 1086, 1080, 1089, 1082"
    AddSafe "operator.picker.columns", "1051, 1080, 1095, 1085, 1099, 1081, 32, 1085, 1086, 1084, 1077, 1088, 32, 124, 32, 1060, 1048, 1054, 32, 124, 32, 1047, 1074, 1072, 1085, 1080, 1077, 32, 124, 32, 1044, 1086, 1083, 1078, 1085, 1086, 1089, 1090, 1100, 32, 124, 32, 1063, 1072, 1089, 1090, 1100"
    AddSafe "operator.picker.selected", "1042, 1099, 1073, 1088, 1072, 1085, 1086, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.picker.add", "1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "operator.picker.cancel", "1054, 1090, 1084, 1077, 1085, 1072"
    AddSafe "operator.picker.no_match", "1055, 1086, 1076, 1093, 1086, 1076, 1103, 1097, 1080, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1080, 32, 1085, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1099, 46"
    AddSafe "operator.picker.no_selection", "1042, 1099, 1073, 1077, 1088, 1080, 1090, 1077, 32, 1093, 1086, 1090, 1103, 32, 1073, 1099, 32, 1086, 1076, 1085, 1086, 1075, 1086, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1072, 46"
    AddSafe "operator.add_list.title", "1044, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077, 32, 1089, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 32, 1087, 1086, 32, 1083, 1080, 1095, 1085, 1099, 1084, 32, 1085, 1086, 1084, 1077, 1088, 1072, 1084"
    AddSafe "operator.add_list.instruction", "1042, 1089, 1090, 1072, 1074, 1100, 1090, 1077, 32, 1086, 1076, 1080, 1085, 32, 1080, 1083, 1080, 32, 1085, 1077, 1089, 1082, 1086, 1083, 1100, 1082, 1086, 32, 1083, 1080, 1095, 1085, 1099, 1093, 32, 1085, 1086, 1084, 1077, 1088, 1086, 1074, 46, 32, 1044, 1086, 1087, 1091, 1089, 1090, 1080, 1084, 1099, 32, 1087, 1088, 1086, 1073, 1077, 1083, 1099, 44, 32, 1079, 1072, 1087, 1103, 1090, 1099, 1077, 44, 32, 1090, 1086, 1095, 1082, 1080, 32, 1089, 32, 1079, 1072, 1087, 1103, 1090, 1086, 1081, 44, 32, 1087, 1077, 1088, 1077, 1085, 1086, 1089, 1099, 32, 1089, 1090, 1088, 1086, 1082, 32, 1080, 32, 1089, 1090, 1086, 1083, 1073, 1077, 1094, 32, 1080, 1079, 32, 69, 120, 99, 101, 108, 46"
    AddSafe "operator.add_list.hint", "1055, 1077, 1088, 1077, 1076, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1080, 1077, 1084, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1089, 1074, 1086, 1076, 1082, 1091, 46, 32, 1055, 1086, 1089, 1083, 1077, 32, 1080, 1079, 1084, 1077, 1085, 1077, 1085, 1080, 1103, 32, 1089, 1087, 1080, 1089, 1082, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1091, 32, 1085, 1091, 1078, 1085, 1086, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1079, 1072, 1085, 1086, 1074, 1086, 46"
    AddSafe "operator.add_list.summary.title", "1055, 1088, 1077, 1076, 1074, 1072, 1088, 1080, 1090, 1077, 1083, 1100, 1085, 1072, 1103, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1082, 1072"
    AddSafe "operator.add_list.summary.empty", "1042, 1089, 1090, 1072, 1074, 1100, 1090, 1077, 32, 1083, 1080, 1095, 1085, 1099, 1077, 32, 1085, 1086, 1084, 1077, 1088, 1072, 32, 1080, 32, 1085, 1072, 1078, 1084, 1080, 1090, 1077, 32, 171, 1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082, 187, 46"
    AddSafe "operator.add_list.summary.stale", "1057, 1087, 1080, 1089, 1086, 1082, 32, 1080, 1079, 1084, 1077, 1085, 1080, 1083, 1089, 1103, 46, 32, 1057, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1077, 1075, 1086, 32, 1079, 1072, 1085, 1086, 1074, 1086, 46"
    AddSafe "operator.add_list.preview", "1055, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1089, 1087, 1080, 1089, 1086, 1082"
    AddSafe "operator.add_list.add", "1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083"
    AddSafe "operator.add_list.cancel", "1054, 1090, 1084, 1077, 1085, 1072"
    AddSafe "operator.add_list.summary.period", "1055, 1077, 1088, 1080, 1086, 1076, 58, 32, 123, 112, 101, 114, 105, 111, 100, 125"
    AddSafe "operator.add_list.summary.total", "1047, 1085, 1072, 1095, 1077, 1085, 1080, 1081, 32, 1074, 1086, 32, 1074, 1074, 1086, 1076, 1077, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.found", "1053, 1072, 1081, 1076, 1077, 1085, 1086, 32, 1074, 32, 1064, 1090, 1072, 1090, 1077, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.addable", "1041, 1091, 1076, 1077, 1090, 32, 1076, 1086, 1073, 1072, 1074, 1083, 1077, 1085, 1086, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.already", "1059, 1078, 1077, 32, 1077, 1089, 1090, 1100, 32, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1077, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.repeated", "1055, 1086, 1074, 1090, 1086, 1088, 1086, 1074, 32, 1074, 1086, 32, 1074, 1074, 1086, 1076, 1077, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.unknown", "1053, 1077, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1086, 32, 1074, 32, 1064, 1090, 1072, 1090, 1077, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.ambiguous", "1053, 1077, 1086, 1076, 1085, 1086, 1079, 1085, 1072, 1095, 1085, 1099, 1093, 32, 1089, 1086, 1074, 1087, 1072, 1076, 1077, 1085, 1080, 1081, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.full", "1053, 1077, 1090, 32, 1089, 1074, 1086, 1073, 1086, 1076, 1085, 1086, 1081, 32, 1089, 1090, 1088, 1086, 1082, 1080, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.capacity", "1057, 1074, 1086, 1073, 1086, 1076, 1085, 1099, 1093, 32, 1089, 1090, 1088, 1086, 1082, 32, 1078, 1091, 1088, 1085, 1072, 1083, 1072, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.add_list.summary.details", "1055, 1086, 1076, 1088, 1086, 1073, 1085, 1086, 1089, 1090, 1080, 58"
    AddSafe "operator.add_list.summary.ready", "1055, 1088, 1086, 1074, 1077, 1088, 1100, 1090, 1077, 32, 1089, 1074, 1086, 1076, 1082, 1091, 32, 1080, 32, 1085, 1072, 1078, 1084, 1080, 1090, 1077, 32, 171, 1044, 1086, 1073, 1072, 1074, 1080, 1090, 1100, 32, 1074, 32, 1078, 1091, 1088, 1085, 1072, 1083, 187, 46"
    AddSafe "operator.add_list.summary.no_addable", "1044, 1086, 1073, 1072, 1074, 1083, 1103, 1090, 1100, 32, 1085, 1077, 1095, 1077, 1075, 1086, 46, 32, 1048, 1089, 1087, 1088, 1072, 1074, 1100, 1090, 1077, 32, 1089, 1087, 1080, 1089, 1086, 1082, 32, 1080, 1083, 1080, 32, 1079, 1072, 1082, 1088, 1086, 1081, 1090, 1077, 32, 1092, 1086, 1088, 1084, 1091, 46"
    AddSafe "operator.package.unknown_route", "1053, 1077, 1080, 1079, 1074, 1077, 1089, 1090, 1085, 1099, 1081, 32, 1084, 1072, 1088, 1096, 1088, 1091, 1090, 46"
    AddSafe "operator.package.failed", "1055, 1072, 1082, 1077, 1090, 32, 1085, 1077, 32, 1074, 1099, 1087, 1086, 1083, 1085, 1077, 1085, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.package.stopped_line", "1054, 1057, 1058, 1040, 1053, 1054, 1042, 1051, 1045, 1053, 1054, 32, 124, 32, 123, 114, 111, 117, 116, 101, 125"
    AddSafe "operator.package.single_risk_done", "1055, 1088, 1080, 1082, 1072, 1079, 32, 1079, 1072, 32, 1088, 1080, 1089, 1082, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 46"
    AddSafe "operator.package.single_reports_done", "1056, 1072, 1087, 1086, 1088, 1090, 1099, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1099, 46"
    AddSafe "operator.package.single_certificates_done", "1057, 1087, 1088, 1072, 1074, 1082, 1080, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1099, 46"
    AddSafe "operator.error.journal_open", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.journal_fill", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1080, 1090, 1100, 32, 1078, 1091, 1088, 1085, 1072, 1083, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.journal_cancel", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1090, 1084, 1077, 1085, 1080, 1090, 1100, 32, 1087, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.dso_open", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1044, 1057, 1054, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.dso_import", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1080, 1084, 1087, 1086, 1088, 1090, 1080, 1088, 1086, 1074, 1072, 1090, 1100, 32, 87, 111, 114, 100, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.dso_check", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1087, 1088, 1086, 1074, 1077, 1088, 1080, 1090, 1100, 32, 1044, 1057, 1054, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.package_open", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1082, 1077, 1090, 32, 1076, 1086, 1082, 1091, 1084, 1077, 1085, 1090, 1086, 1074, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.error.open_folder", "1053, 1077, 32, 1091, 1076, 1072, 1083, 1086, 1089, 1100, 32, 1086, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1087, 1072, 1087, 1082, 1091, 58, 32, 123, 101, 114, 114, 111, 114, 125"
    AddSafe "operator.word_import.title", "1055, 1088, 1077, 1076, 1087, 1088, 1086, 1089, 1084, 1086, 1090, 1088, 32, 1080, 1084, 1087, 1086, 1088, 1090, 1072, 32, 87, 111, 114, 100"
    AddSafe "operator.word_import.preview", "1055, 1077, 1088, 1077, 1076, 32, 1079, 1072, 1087, 1080, 1089, 1100, 1102, 32, 1074, 32, 1044, 1057, 1054, 32, 1085, 1072, 1081, 1076, 1077, 1085, 1099, 58"
    AddSafe "operator.word_import.preview_summary", "1057, 1086, 1090, 1088, 1091, 1076, 1085, 1080, 1082, 1086, 1074, 58, 32, 123, 101, 109, 112, 108, 111, 121, 101, 101, 115, 125, 59, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074, 58, 32, 123, 112, 101, 114, 105, 111, 100, 115, 125"
    AddSafe "operator.word_import.capacity_skipped", "1055, 1088, 1086, 1087, 1091, 1097, 1077, 1085, 1086, 32, 1087, 1077, 1088, 1080, 1086, 1076, 1086, 1074, 32, 1080, 1079, 45, 1079, 1072, 32, 1079, 1072, 1087, 1086, 1083, 1085, 1077, 1085, 1085, 1086, 1081, 32, 1086, 1073, 1083, 1072, 1089, 1090, 1080, 32, 1044, 1057, 1054, 58, 32, 123, 99, 111, 117, 110, 116, 125"
    AddSafe "operator.word_import.confirm", "1047, 1072, 1087, 1080, 1089, 1072, 1090, 1100, 32, 1101, 1090, 1080, 32, 1076, 1072, 1085, 1085, 1099, 1077, 32, 1085, 1072, 32, 1083, 1080, 1089, 1090, 32, 1044, 1057, 1054, 63"
    AddSafe "operator.word_import.cancelled", "1048, 1084, 1087, 1086, 1088, 1090, 32, 1086, 1090, 1084, 1077, 1085, 1105, 1085, 46, 32, 1051, 1080, 1089, 1090, 32, 1044, 1057, 1054, 32, 1085, 1077, 32, 1080, 1079, 1084, 1077, 1085, 1105, 1085, 46"
    AddSafe "common.error", "1054, 1096, 1080, 1073, 1082, 1072"
    AddSafe "common.export_error", "1054, 1096, 1080, 1073, 1082, 1072, 32, 1101, 1082, 1089, 1087, 1086, 1088, 1090, 1072, 58, 32"
    AddSafe "common.done", "1043, 1086, 1090, 1086, 1074, 1086"
    AddSafe "main.order.created", "1054, 1089, 1085, 1086, 1074, 1085, 1086, 1081, 32, 1087, 1088, 1080, 1082, 1072, 1079, 32, 1089, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 58, 32"
End Sub
