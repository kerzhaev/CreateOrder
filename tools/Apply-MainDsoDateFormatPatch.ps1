[CmdletBinding()]
param(
    [string]$MainExportPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\mdlMainExport.bas'),
    [string]$LocalizationPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules\ModuleLocalization.bas')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$encoding = [Text.Encoding]::GetEncoding(1251)
$newline = "`r`n"

function Replace-RegexOnce([string]$Text, [string]$Pattern, [string]$NewText, [string]$Label) {
    $matches = [regex]::Matches($Text, $Pattern)
    if ($matches.Count -ne 1) { throw "${Label}: expected one match, found $($matches.Count)." }
    $match = $matches[0]
    return $Text.Substring(0, $match.Index) + $NewText + $Text.Substring($match.Index + $match.Length)
}

$mainPath = [IO.Path]::GetFullPath($MainExportPath)
$localizationPath = [IO.Path]::GetFullPath($LocalizationPath)
if (-not (Test-Path -LiteralPath $mainPath -PathType Leaf)) { throw "Main export source not found: $mainPath" }
if (-not (Test-Path -LiteralPath $localizationPath -PathType Leaf)) { throw "Localization source not found: $localizationPath" }

$main = [IO.File]::ReadAllText($mainPath, $encoding)
$localization = [IO.File]::ReadAllText($localizationPath, $encoding)
if ($main.Contains('dateFormatChoice')) { throw 'The main-export date-format patch is already present.' }
if ($localization.Contains('main.order.date_format.prompt')) { throw 'The main-export date-format localization is already present.' }

$main = Replace-RegexOnce $main '(?m)^    Dim shownToUser As Boolean\r?$' `
    ('    Dim shownToUser As Boolean' + $newline +
     '    Dim dateFormatChoice As VbMsgBoxResult' + $newline +
     '    Dim useWordMonthDates As Boolean' + $newline +
     '    Dim startDateText As String, endDateText As String') `
    'main-export declarations'

$prompt = '    dateFormatChoice = MsgBox(' + $newline +
          '        t("main.order.date_format.prompt") & vbCrLf & _' + $newline +
          '        t("main.order.date_format.words") & vbCrLf & _' + $newline +
          '        t("main.order.date_format.numeric") & vbCrLf & _' + $newline +
          '        t("main.order.date_format.cancel"),' + $newline +
          '        vbYesNoCancel + vbQuestion,' + $newline +
          '        t("main.order.date_format.title"))' + $newline +
          '    If dateFormatChoice = vbCancel Then Exit Sub' + $newline +
          '    useWordMonthDates = (dateFormatChoice = vbYes)'
$main = Replace-RegexOnce $main `
    '(?m)^    If Not modActivation\.CheckLicenseAndPrompt\(\) Then Exit Sub\r?\n\r?\n    Dim wdApp As Object' `
    ('    If Not modActivation.CheckLicenseAndPrompt() Then Exit Sub' + $newline + $newline + $prompt + $newline + $newline + '    Dim wdApp As Object') `
    'main-export format prompt'

$dateBlock = '                If useWordMonthDates Then' + $newline +
             '                    startDateText = FormatDsoMainOrderDateWithWords(periodArr(j, 1))' + $newline +
             '                    endDateText = FormatDsoMainOrderDateWithWords(periodArr(j, 2))' + $newline +
             '                Else' + $newline +
             '                    startDateText = Format(periodArr(j, 1), "dd.mm.yyyy")' + $newline +
             '                    endDateText = Format(periodArr(j, 2), "dd.mm.yyyy")' + $newline +
             '                End If' + $newline + $newline +
             '                textLine = textLine & "- с " & startDateText & " по " & _' + $newline +
             '                                endDateText & " в количестве " & periodArr(j, 3) & " суток"'
$main = Replace-RegexOnce $main `
    '(?ms)^                textLine = textLine & "- .*?Format\(periodArr\(j, 1\), "dd\.mm\.yyyy"\).*?\r?\n                                Format\(periodArr\(j, 2\), "dd\.mm\.yyyy"\).*?periodArr\(j, 3\).*?$' `
    $dateBlock `
    'main-export date branch'

$dateHelpers = 'Private Function FormatDsoMainOrderDateWithWords(ByVal value As Variant) As String' + $newline +
               '    Dim periodDate As Date' + $newline + $newline +
               '    If Not IsDate(value) Then' + $newline +
               '        FormatDsoMainOrderDateWithWords = CStr(value)' + $newline +
               '        Exit Function' + $newline +
               '    End If' + $newline + $newline +
               '    periodDate = CDate(value)' + $newline +
               '    FormatDsoMainOrderDateWithWords = CStr(Day(periodDate)) & " " & _' + $newline +
               '                                      DsoMainOrderMonthName(Month(periodDate)) & " " & _' + $newline +
               '                                      CStr(Year(periodDate))' + $newline +
               'End Function' + $newline + $newline +
               'Private Function DsoMainOrderMonthName(ByVal monthNumber As Long) As String' + $newline +
               '    Select Case monthNumber' + $newline +
               '        Case 1: DsoMainOrderMonthName = mdlHelper.Ru(1103, 1085, 1074, 1072, 1088, 1103)' + $newline +
               '        Case 2: DsoMainOrderMonthName = mdlHelper.Ru(1092, 1077, 1074, 1088, 1072, 1083, 1103)' + $newline +
               '        Case 3: DsoMainOrderMonthName = mdlHelper.Ru(1084, 1072, 1088, 1090, 1072)' + $newline +
               '        Case 4: DsoMainOrderMonthName = mdlHelper.Ru(1072, 1087, 1088, 1077, 1083, 1103)' + $newline +
               '        Case 5: DsoMainOrderMonthName = mdlHelper.Ru(1084, 1072, 1103)' + $newline +
               '        Case 6: DsoMainOrderMonthName = mdlHelper.Ru(1080, 1102, 1085, 1103)' + $newline +
               '        Case 7: DsoMainOrderMonthName = mdlHelper.Ru(1080, 1102, 1083, 1103)' + $newline +
               '        Case 8: DsoMainOrderMonthName = mdlHelper.Ru(1072, 1074, 1075, 1091, 1089, 1090, 1072)' + $newline +
               '        Case 9: DsoMainOrderMonthName = mdlHelper.Ru(1089, 1077, 1085, 1090, 1103, 1073, 1088, 1103)' + $newline +
               '        Case 10: DsoMainOrderMonthName = mdlHelper.Ru(1086, 1082, 1090, 1103, 1073, 1088, 1103)' + $newline +
               '        Case 11: DsoMainOrderMonthName = mdlHelper.Ru(1085, 1086, 1103, 1073, 1088, 1103)' + $newline +
               '        Case 12: DsoMainOrderMonthName = mdlHelper.Ru(1076, 1077, 1082, 1072, 1073, 1088, 1103)' + $newline +
               '        Case Else: DsoMainOrderMonthName = CStr(monthNumber)' + $newline +
               '    End Select' + $newline +
               'End Function' + $newline + $newline
$main = Replace-RegexOnce $main '(?m)^ErrorHandler:\r?$' ($dateHelpers + 'ErrorHandler:') 'main-export date helper'

$localizationBlock = 'Private Sub LoadOperatorSurfaceLocalizationSafe()' + $newline +
    '    AddSafe "main.order.date_format.prompt", "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 32, 1074, 32, 1086, 1089, 1085, 1086, 1074, 1085, 1086, 1084, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1077, 32, 1044, 1057, 1054"' + $newline +
    '    AddSafe "main.order.date_format.words", "1044, 1072, 58, 32, 1084, 1077, 1089, 1103, 1094, 1099, 32, 1089, 1083, 1086, 1074, 1072, 1084, 1080"' + $newline +
    '    AddSafe "main.order.date_format.numeric", "1053, 1077, 1090, 58, 32, 1086, 1089, 1090, 1072, 1074, 1080, 1090, 1100, 32, 1094, 1080, 1092, 1088, 1086, 1074, 1099, 1077, 32, 1076, 1072, 1090, 1099"' + $newline +
    '    AddSafe "main.order.date_format.cancel", "1054, 1090, 1084, 1077, 1085, 1072, 58, 32, 1087, 1088, 1077, 1082, 1088, 1072, 1090, 1080, 1090, 1100, 32, 1092, 1086, 1088, 1084, 1080, 1088, 1086, 1074, 1072, 1085, 1080, 1077"' + $newline +
    '    AddSafe "main.order.date_format.title", "1060, 1086, 1088, 1084, 1072, 1090, 32, 1076, 1072, 1090, 32, 1087, 1088, 1080, 1082, 1072, 1079, 1072"' + $newline +
    '    AddSafe "ribbon.ui.docsGroup.label"'
$localization = Replace-RegexOnce $localization `
    '(?m)^Private Sub LoadOperatorSurfaceLocalizationSafe\(\)\r?\n    AddSafe "ribbon\.ui\.docsGroup\.label"' `
    $localizationBlock `
    'operator localization entries'

[IO.File]::WriteAllText($mainPath, $main, $encoding)
[IO.File]::WriteAllText($localizationPath, $localization, $encoding)

Write-Output ('MAIN_DSO_DATE_FORMAT_SOURCE_UPDATED|mainSha256={0}|localizationSha256={1}' -f `
    (Get-FileHash -LiteralPath $mainPath -Algorithm SHA256).Hash,
    (Get-FileHash -LiteralPath $localizationPath -Algorithm SHA256).Hash)
