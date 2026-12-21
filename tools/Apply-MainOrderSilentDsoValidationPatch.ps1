[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$mainPath = Join-Path $projectRoot 'CreateOrder.xlsm.modules\mdlMainExport.bas'
$encoding = [Text.Encoding]::GetEncoding(1251)

function Read-Vba([string]$Path) {
    return [IO.File]::ReadAllText($Path, $encoding).Replace("`r`n", "`n")
}

function Write-Vba([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text.Replace("`r`n", "`n").Replace("`n", [Environment]::NewLine), $encoding)
}

$main = Read-Vba $mainPath
if ($main.Contains('Call RefreshMainOrderDsoValidation')) {
    throw 'Main-order silent DSO validation patch is already present.'
}

$entryAnchor = "Sub ExportToWordFromStaffByLichniyNomer()`n`n"
$entryPatch = @'
Sub ExportToWordFromStaffByLichniyNomer()

    On Error GoTo ErrorHandler

    ' Refresh DSO validation silently before the legacy red-fill gate.
    Call RefreshMainOrderDsoValidation

    Dim autoDso As Worksheet
    Dim autoLastRow As Long
    Dim autoValidationMessage As String
    Set autoDso = mdlHelper.GetDsoWorksheet()
    If Not autoDso Is Nothing Then
        autoLastRow = autoDso.Cells(autoDso.Rows.Count, "C").End(xlUp).Row
        autoValidationMessage = GetMainOrderPeriodValidationMessage(autoDso, autoLastRow)
        If Len(autoValidationMessage) > 0 Then
            MsgBox autoValidationMessage, vbCritical, t("common.error")
            Exit Sub
        End If
    End If

'@
if (-not $main.Contains($entryAnchor)) { throw 'Main-order entry anchor was not found.' }
$main = $main.Replace($entryAnchor, $entryPatch.Replace("`r`n", "`n"))

$functionAnchor = 'Private Function GetMainOrderPeriodValidationMessage'
$helperPatch = @'
Private Sub RefreshMainOrderDsoValidation()
    Dim previousEnableEvents As Boolean
    Dim previousScreenUpdating As Boolean
    Dim previousDisplayAlerts As Boolean
    Dim previousCalculation As XlCalculation
    Dim previousStatusBar As Variant
    Dim savedErrorNumber As Long
    Dim savedErrorDescription As String
    Dim savedErrorSource As String

    On Error GoTo Failed
    previousEnableEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    previousDisplayAlerts = Application.DisplayAlerts
    previousCalculation = Application.Calculation
    previousStatusBar = Application.StatusBar

    mdlDataValidation.ValidateMainSheetData True
    GoTo Cleanup

Failed:
    savedErrorNumber = Err.Number
    savedErrorDescription = Err.Description
    savedErrorSource = Err.Source

Cleanup:
    On Error Resume Next
    Application.EnableEvents = previousEnableEvents
    Application.ScreenUpdating = previousScreenUpdating
    Application.DisplayAlerts = previousDisplayAlerts
    Application.Calculation = previousCalculation
    Application.StatusBar = previousStatusBar
    On Error GoTo 0

    If savedErrorNumber <> 0 Then
        Err.Raise savedErrorNumber, savedErrorSource, savedErrorDescription
    End If
End Sub

'@
if (-not $main.Contains($functionAnchor)) { throw 'Main-order validation function anchor was not found.' }
$main = $main.Replace($functionAnchor, $helperPatch.Replace("`r`n", "`n") + $functionAnchor)

Write-Vba $mainPath $main
Write-Output 'MAIN_ORDER_SILENT_DSO_VALIDATION_SOURCE_PATCH_OK'
