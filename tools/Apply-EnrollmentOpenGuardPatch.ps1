[CmdletBinding()]
param(
    [string]$Path = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\mdlEnrollmentWorkflow.bas')
)

$resolvedPath = (Resolve-Path -LiteralPath $Path).Path
$encoding = [Text.Encoding]::GetEncoding(1251)
$source = [IO.File]::ReadAllText($resolvedPath, $encoding)

$old = @'
Public Sub EnsureEnrollmentInfrastructure()
    Dim wsJournal As Worksheet
    Dim wsBackend As Worksheet

    If enrollmentInfrastructureReady Then
        On Error Resume Next
        Set wsJournal = ThisWorkbook.Worksheets(mdlReferenceData.SHEET_ENROLLMENT)
        Set wsBackend = ThisWorkbook.Worksheets(mdlReferenceData.SHEET_ENROLLMENT_FORM)
        On Error GoTo 0
        If Not wsJournal Is Nothing And Not wsBackend Is Nothing Then Exit Sub

        Debug.Print "[FIX] Rebuilding enrollment infrastructure after a required sheet was removed."
        enrollmentInfrastructureReady = False
    End If

    Set wsJournal = EnsureWorksheet(mdlReferenceData.SHEET_ENROLLMENT)
    Set wsBackend = EnsureWorksheet(mdlReferenceData.SHEET_ENROLLMENT_FORM)

    EnsureEnrollmentSheetStructure wsJournal
    EnsureEnrollmentFormSheetStructure wsBackend
    EnsureEnrollmentSettings
    EnsureEnrollmentReferenceData
    mdlEnrollmentOrderExport.EnsureEnrollmentTemplateAvailable

    On Error Resume Next
    wsBackend.Visible = xlSheetVeryHidden
    On Error GoTo 0
    HideLegacyEnrollmentFormSheets
    HideTechnicalOperatorSheets
    enrollmentInfrastructureReady = True
End Sub
'@

$replacement = @'
Public Sub EnsureEnrollmentInfrastructure()
    Dim wsJournal As Worksheet
    Dim wsBackend As Worksheet

    On Error Resume Next
    Set wsJournal = ThisWorkbook.Worksheets(mdlReferenceData.SHEET_ENROLLMENT)
    Set wsBackend = ThisWorkbook.Worksheets(mdlReferenceData.SHEET_ENROLLMENT_FORM)
    On Error GoTo 0

    If Not wsJournal Is Nothing And Not wsBackend Is Nothing Then
        If EnrollmentInfrastructureLooksReady(wsJournal, wsBackend) Then
            enrollmentInfrastructureReady = True
            enrollmentReferenceDataReady = True
            enrollmentReferencesSynced = True
            Exit Sub
        End If
    End If

    If enrollmentInfrastructureReady Then
        Debug.Print "[FIX] Rebuilding incomplete enrollment infrastructure."
    End If
    enrollmentInfrastructureReady = False
    enrollmentReferenceDataReady = False
    enrollmentReferencesSynced = False

    Set wsJournal = EnsureWorksheet(mdlReferenceData.SHEET_ENROLLMENT)
    Set wsBackend = EnsureWorksheet(mdlReferenceData.SHEET_ENROLLMENT_FORM)

    EnsureEnrollmentSheetStructure wsJournal
    EnsureEnrollmentFormSheetStructure wsBackend
    EnsureEnrollmentSettings
    EnsureEnrollmentReferenceData
    mdlEnrollmentOrderExport.EnsureEnrollmentTemplateAvailable

    On Error Resume Next
    wsBackend.Visible = xlSheetVeryHidden
    On Error GoTo 0
    HideLegacyEnrollmentFormSheets
    HideTechnicalOperatorSheets
    enrollmentInfrastructureReady = True
End Sub

Private Function EnrollmentInfrastructureLooksReady(ByVal wsJournal As Worksheet, ByVal wsBackend As Worksheet) As Boolean
    Dim wsReference As Worksheet
    Dim requiredTypes As Variant
    Dim requiredType As Variant
    Dim columnNumber As Long

    On Error GoTo NotReady
    If wsJournal Is Nothing Or wsBackend Is Nothing Then Exit Function

    For columnNumber = COL_ENROLLMENT_ID To COL_ENROLLMENT_BANK_BIK
        If Len(Trim$(SafeText(wsJournal.Cells(1, columnNumber).Value))) = 0 Then Exit Function
    Next columnNumber

    If Len(Trim$(SafeText(wsBackend.Cells(BACKEND_HEADER_ROW, BACKEND_COL_KEY).Value))) = 0 Then Exit Function
    If Len(Trim$(SafeText(wsBackend.Cells(BACKEND_HEADER_ROW, BACKEND_COL_LABEL).Value))) = 0 Then Exit Function
    If Len(Trim$(SafeText(wsBackend.Cells(BACKEND_HEADER_ROW, BACKEND_COL_VALUE).Value))) = 0 Then Exit Function
    If Len(Trim$(SafeText(wsBackend.Cells(BACKEND_HEADER_ROW, BACKEND_COL_DERIVED).Value))) = 0 Then Exit Function
    If FindBackendFieldRow(wsBackend, "current_row") = 0 Then Exit Function
    If FindBackendFieldRow(wsBackend, "enrollment_id") = 0 Then Exit Function

    Set wsReference = Nothing
    On Error Resume Next
    Set wsReference = ThisWorkbook.Worksheets(ENROLLMENT_REFERENCE_SHEET)
    On Error GoTo NotReady
    If wsReference Is Nothing Then Exit Function
    For columnNumber = 1 To 6
        If Len(Trim$(SafeText(wsReference.Cells(1, columnNumber).Value))) = 0 Then Exit Function
    Next columnNumber

    requiredTypes = Array("SERVICE_CATEGORY", "TARIFF_RANK", "RANK", "CLASS", "SECRECY", "FIZO", "ACHIEVEMENT")
    For Each requiredType In requiredTypes
        If Not EnrollmentReferenceTypeExists(wsReference, CStr(requiredType)) Then Exit Function
    Next requiredType

    If Not EnrollmentSettingsLooksReady() Then Exit Function
    EnrollmentInfrastructureLooksReady = True
    Exit Function

NotReady:
    EnrollmentInfrastructureLooksReady = False
End Function

Private Function EnrollmentReferenceTypeExists(ByVal ws As Worksheet, ByVal referenceType As String) As Boolean
    Dim lastRow As Long
    Dim rowNum As Long

    On Error GoTo Done
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For rowNum = 2 To lastRow
        If StrComp(SafeText(ws.Cells(rowNum, 1).Value), referenceType, vbTextCompare) = 0 Then
            EnrollmentReferenceTypeExists = True
            Exit Function
        End If
    Next rowNum

Done:
End Function

Private Function EnrollmentSettingsLooksReady() As Boolean
    Dim ws As Worksheet
    Dim requiredKeys As Variant
    Dim requiredKey As Variant

    On Error GoTo NotReady
    Set ws = GetSettingsWorksheet()
    If ws Is Nothing Then Exit Function

    requiredKeys = Array( _
        "enrollment.unit_number", _
        "enrollment.city", _
        "enrollment.signatory_name", _
        "enrollment.signatory_rank", _
        "enrollment.signatory_position", _
        "enrollment.header_text", _
        "enrollment.filename_template", _
        "enrollment.template_file", _
        "enrollment.template_body_marker", _
        "enrollment.def.core.payment_kind")

    For Each requiredKey In requiredKeys
        If FindSettingRow(ws, CStr(requiredKey)) = 0 Then Exit Function
    Next requiredKey

    EnrollmentSettingsLooksReady = True
    Exit Function

NotReady:
    EnrollmentSettingsLooksReady = False
End Function
'@

$old = $old.Trim() -replace "`r?`n", "`r`n"
$replacement = $replacement.Trim() -replace "`r?`n", "`r`n"
$matchCount = ([regex]::Matches($source, [regex]::Escape($old))).Count
if ($matchCount -ne 1) {
    throw "Expected exactly one EnsureEnrollmentInfrastructure block, found $matchCount."
}

$updated = $source.Replace($old, $replacement)
[IO.File]::WriteAllText($resolvedPath, $updated, $encoding)
$hash = (Get-FileHash -LiteralPath $resolvedPath -Algorithm SHA256).Hash
Write-Output "ENROLLMENT_OPEN_GUARD_SOURCE_UPDATED|path=$resolvedPath|sha256=$hash"
