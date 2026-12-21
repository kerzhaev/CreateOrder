[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$encoding = [Text.Encoding]::GetEncoding(1251)

function Read-Vba([string]$Path) {
    return ([IO.File]::ReadAllText($Path, $encoding)).Replace("`r`n", "`n")
}

function Write-Vba([string]$Path, [string]$Text) {
    [IO.File]::WriteAllText($Path, $Text.Replace("`r`n", "`n").Replace("`n", [Environment]::NewLine), $encoding)
}

$mainPath = Join-Path $projectRoot 'CreateOrder.xlsm.modules\mdlMainExport.bas'
$main = Read-Vba $mainPath
$duplicateConst = "Private Const MAIN_ORDER_LAST_PERIOD_COLUMN As Long = 52`n`nPrivate Const MAIN_ORDER_LAST_PERIOD_COLUMN As Long = 52"
$duplicateVariable = "    Dim validationMessage As String`n    Dim validationMessage As String"
$constDuplicateCount = ([regex]::Matches($main, [regex]::Escape($duplicateConst))).Count
if ($constDuplicateCount -eq 1) {
    $main = $main.Replace($duplicateConst, "Private Const MAIN_ORDER_LAST_PERIOD_COLUMN As Long = 52`n")
} elseif (([regex]::Matches($main, [regex]::Escape('Private Const MAIN_ORDER_LAST_PERIOD_COLUMN As Long = 52'))).Count -ne 1) {
    throw 'Main-order period constant is missing or duplicated.'
}
$variableDuplicateCount = ([regex]::Matches($main, [regex]::Escape($duplicateVariable))).Count
if ($variableDuplicateCount -eq 1) {
    $main = $main.Replace($duplicateVariable, '    Dim validationMessage As String')
} elseif (([regex]::Matches($main, [regex]::Escape('    Dim validationMessage As String'))).Count -ne 1) {
    throw 'Main-order validation variable is missing or duplicated.'
}
$brokenFunctionHeader = "Private Function FormatDsoMainOrderDateWithWords(ByVal value As Variant) As String`nEnd Sub`n`nPrivate Function GetMainOrderPeriodValidationMessage"
$brokenHeaderCount = ([regex]::Matches($main, [regex]::Escape($brokenFunctionHeader))).Count
if ($brokenHeaderCount -eq 1) {
    $main = $main.Replace($brokenFunctionHeader, 'Private Function GetMainOrderPeriodValidationMessage')
} elseif (([regex]::Matches($main, [regex]::Escape('Private Function GetMainOrderPeriodValidationMessage'))).Count -ne 1) {
    throw 'Main-order period validation function is missing or duplicated.'
}
if (([regex]::Matches($main, [regex]::Escape('Private Const MAIN_ORDER_LAST_PERIOD_COLUMN As Long = 52'))).Count -ne 1) {
    throw 'Main-order period constant repair did not converge.'
}
if (([regex]::Matches($main, [regex]::Escape('Private Function GetMainOrderPeriodValidationMessage'))).Count -ne 1) {
    throw 'Main-order period validation function is missing or duplicated.'
}
Write-Vba $mainPath $main

$localizationPath = Join-Path $projectRoot 'CreateOrder.xlsm.modules\ModuleLocalization.bas'
$localization = Read-Vba $localizationPath
$wrongReversedText = '    AddSafe "main.order.validation.reversed_period", "1044, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1088, 1072, 1085, 1100, 1096, 1077, 32, 1076, 1072, 1090, 1099, 32, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 123, 114, 111, 119, 125, 46, 32, 1048, 1089, 1087, 1088, 1072, 1074, 1100, 1090, 1077, 32, 1075, 1086, 1088, 1103, 1076, 1086, 1082, 32, 1076, 1072, 1090, 46"'
$rightReversedText = '    AddSafe "main.order.validation.reversed_period", "1044, 1072, 1090, 1072, 32, 1086, 1082, 1086, 1085, 1095, 1072, 1085, 1080, 1103, 32, 1088, 1072, 1085, 1100, 1096, 1077, 32, 1076, 1072, 1090, 1099, 32, 1085, 1072, 1095, 1072, 1083, 1072, 32, 1074, 32, 1089, 1090, 1088, 1086, 1082, 1077, 32, 123, 114, 111, 119, 125, 46, 32, 1048, 1089, 1087, 1088, 1072, 1074, 1100, 1090, 1077, 32, 1087, 1086, 1088, 1103, 1076, 1086, 1082, 32, 1076, 1072, 1090, 46"'
$wrongReversedCount = ([regex]::Matches($localization, [regex]::Escape($wrongReversedText))).Count
if ($wrongReversedCount -eq 1) {
    $localization = $localization.Replace($wrongReversedText, $rightReversedText)
} elseif (([regex]::Matches($localization, [regex]::Escape($rightReversedText))).Count -lt 1) {
    throw 'Reversed-period localization text is missing or incorrect.'
}
$wrongLabel = '    AddSafe "ribbon.ui.openPersonnelActionsMenu.label", "1050, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"'
$rightLabel = '    AddSafe "ribbon.ui.openPersonnelActionsMenu.label", "1054, 1090, 1082, 1088, 1099, 1090, 1100, 32, 1082, 1072, 1076, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1077, 1081, 1089, 1090, 1074, 1080, 1103"'
$wrongLabelCount = ([regex]::Matches($localization, [regex]::Escape($wrongLabel))).Count
if ($wrongLabelCount -eq 1) {
    $localization = $localization.Replace($wrongLabel, $rightLabel)
} elseif (([regex]::Matches($localization, [regex]::Escape($rightLabel))).Count -lt 1) {
    throw 'Personnel action label is missing or duplicated.'
}
Write-Vba $localizationPath $localization

Write-Output 'REPAIR_MAIN_ORDER_PIPELINE_HARDENING_OK'
