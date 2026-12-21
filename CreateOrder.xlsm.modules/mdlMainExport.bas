Attribute VB_Name = "mdlMainExport"
' ===============================================================================
' Module mdlMainExport
' Version: 5.4.0
' Date: 30.10.2025
' Description: Export of the main order with placeholders for missing employees,
' the file is saved as "Основной приказ.docx" in the macro folder and opens immediately
' ===============================================================================

Option Explicit

Private Const MAIN_ORDER_LAST_PERIOD_COLUMN As Long = 52


'If GetProductStatus() = 2 Then
'    frmAbout.Show
'    Exit Sub
'End If

Sub ExportToWordFromStaffByLichniyNomer(Optional ByVal packageDateFormat As Long = 0)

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
            If mdlOperatorWorkflowV2.IsPackageMode() Then
                Err.Raise vbObjectError + 1101, "ExportToWordFromStaffByLichniyNomer", autoValidationMessage
            Else
                MsgBox autoValidationMessage, vbCritical, t("common.error")
                Exit Sub
            End If
        End If
    End If
    ' --- ДОБАВЛЕН БЛОК ПРОВЕРКИ ОШИБОК ---
    If mdlHelper.hasCriticalErrors() Then
        If mdlOperatorWorkflowV2.IsPackageMode() Then
            Err.Raise vbObjectError + 1102, "ExportToWordFromStaffByLichniyNomer", "Экспорт основного приказа заблокирован из-за критических ошибок в данных (красные ячейки в листе ДСО)."
        Else
            MsgBox "Экспорт основного приказа заблокирован из-за критических ошибок в данных!" & vbCrLf & _
                   "Исправьте все ошибки (красные ячейки) в листе ДСО.", vbCritical, "Экспорт невозможен"
            Exit Sub
        End If
    End If
    ' -------------------------------------

    If Not modActivation.CheckLicenseAndPrompt() Then Exit Sub


    Dim wdApp As Object
    Dim wdDoc As Object
    Dim wsMain As Worksheet
    Dim wsStaff As Worksheet
    Dim lastRowMain As Long
    Dim i As Long, j As Long
    Dim colLichniyNomer As Long, colZvanie As Long, colFIO As Long, colDolzhnost As Long, colVoinskayaChast As Long
    Dim currentFIO As String
    Dim currentLichniyNomer As String
    Dim fio As String, lichniyNomer As String, zvanie As String, dolzhnost As String, VoinskayaChast As String, osnovanie As String
    Dim staffRow As Long
    Dim periodList As Collection
    Dim periodArr() As Variant
    Dim cutoffDate As Date
    Dim textLine As String
    Dim fileName As String, savePath As String
    Dim wdVisibleState As Boolean
    Dim shownToUser As Boolean
    Dim dateFormatChoice As VbMsgBoxResult
    Dim useWordMonthDates As Boolean
    Dim startDateText As String, endDateText As String
    Dim validationMessage As String

    On Error GoTo ErrorHandler


    Call mdlHelper.InitStaffColumnIndexes

    Set wsMain = ThisWorkbook.Sheets("ДСО")
    Set wsStaff = ThisWorkbook.Sheets("Штат")

    If Not mdlHelper.FindColumnNumbers(wsStaff, colLichniyNomer, colZvanie, colFIO, colDolzhnost, colVoinskayaChast) Then
        If mdlOperatorWorkflowV2.IsPackageMode() Then
            Err.Raise vbObjectError + 1103, "ExportToWordFromStaffByLichniyNomer", "Не удалось найти необходимые столбцы в листе 'Штат'."
        Else
            MsgBox "Ошибка: Не удалось найти необходимые столбцы в листе 'Штат'. Проверьте заголовки.", vbCritical
            Exit Sub
        End If
    End If

    cutoffDate = mdlHelper.GetExportCutoffDate()
    lastRowMain = wsMain.Cells(wsMain.Rows.count, "C").End(xlUp).Row ' Search by column C (Personal Number)

    If packageDateFormat = 0 Then
        dateFormatChoice = MsgBox( _
            t("main.order.date_format.prompt") & vbCrLf & _
            t("main.order.date_format.words") & vbCrLf & _
            t("main.order.date_format.numeric") & vbCrLf & _
            t("main.order.date_format.cancel"), _
            vbYesNoCancel + vbQuestion, _
            t("main.order.date_format.title"))
        If dateFormatChoice = vbCancel Then Exit Sub
        useWordMonthDates = (dateFormatChoice = vbYes)
    Else
        useWordMonthDates = (packageDateFormat = 1)
    End If

    Set wdApp = CreateObject("Word.Application")
    wdVisibleState = wdApp.Visible
    wdApp.Visible = False
    Set wdDoc = wdApp.Documents.Add

    For i = 2 To lastRowMain
        currentFIO = wsMain.Cells(i, 2).value ' FIO from column B
        currentLichniyNomer = wsMain.Cells(i, 3).value ' Personal Number from column C
        osnovanie = wsMain.Cells(i, 4).value ' Foundation

        staffRow = mdlHelper.FindStaffRow(wsStaff, currentLichniyNomer, colLichniyNomer)
        If staffRow > 0 Then
            lichniyNomer = wsStaff.Cells(staffRow, colLichniyNomer).value
            zvanie = wsStaff.Cells(staffRow, colZvanie).value
            fio = wsStaff.Cells(staffRow, colFIO).value
            dolzhnost = wsStaff.Cells(staffRow, colDolzhnost).value
            VoinskayaChast = mdlHelper.ExtractVoinskayaChast(wsStaff.Cells(staffRow, colVoinskayaChast).value)
        Else
            lichniyNomer = "Заполните личный номер"
            zvanie = "Заполните воинское звание"
            fio = currentFIO
            dolzhnost = "Заполните воинскую должность"
            VoinskayaChast = "Заполните наименование части"
        End If

        textLine = wsMain.Cells(i, 1).value & ". " & mdlHelper.SklonitZvanie(zvanie) & " " & _
                              mdlHelper.SklonitFIO(fio) & ", личный номер " & lichniyNomer & ", " & _
                              mdlHelper.SklonitDolzhnost(dolzhnost, VoinskayaChast) & vbCrLf

        ' Collection of all periods for the row
        Set periodList = New Collection
        mdlHelper.CollectAllPersonPeriods wsMain, i, periodList

        ' Check for erroneous pairs (matching dates allowed — only < is forbidden)
        For j = 1 To periodList.count
            If periodList(j)(2) < periodList(j)(1) Then
                If mdlOperatorWorkflowV2.IsPackageMode() Then
                    Err.Raise vbObjectError + 1104, "ExportToWordFromStaffByLichniyNomer", "Дата окончания меньше даты начала для " & fio & " (" & lichniyNomer & ")."
                End If
                MsgBox "Обнаружена ошибка: дата окончания меньше даты начала. Исправьте периоды для " & fio & " (" & lichniyNomer & ")." & vbCrLf & _
                "Экспорт не будет выполнен!", vbCritical, "Ошибка данных"
                On Error Resume Next
                If Not wdDoc Is Nothing Then wdDoc.Close False
                Set wdDoc = Nothing
                If Not wdApp Is Nothing Then wdApp.Quit False
                Set wdApp = Nothing
                On Error GoTo 0
                Exit Sub
            End If
        Next j

        ' Sorting and assembling period arrays
        If periodList.count > 0 Then
            ReDim periodArr(1 To periodList.count, 1 To 3)
            For j = 1 To periodList.count
                periodArr(j, 1) = periodList(j)(1)
                periodArr(j, 2) = periodList(j)(2)
                periodArr(j, 3) = periodList(j)(3)
            Next j
            ' Bubble sort
            Dim swap As Boolean
            Do
                swap = False
                For j = 1 To UBound(periodArr) - 1
                    If periodArr(j, 1) > periodArr(j + 1, 1) Then
                        Dim t1, t2, t3
                        t1 = periodArr(j, 1)
                        t2 = periodArr(j, 2)
                        t3 = periodArr(j, 3)
                        periodArr(j, 1) = periodArr(j + 1, 1)
                        periodArr(j, 2) = periodArr(j + 1, 2)
                        periodArr(j, 3) = periodArr(j + 1, 3)
                        periodArr(j + 1, 1) = t1
                        periodArr(j + 1, 2) = t2
                        periodArr(j + 1, 3) = t3
                        swap = True
                    End If
                Next j
            Loop While swap

            Dim totalDays As Long, daysList As String, restDays As Long
            totalDays = 0: daysList = ""
            For j = 1 To UBound(periodArr)
                totalDays = totalDays + periodArr(j, 3)
                If daysList = "" Then
                    daysList = periodArr(j, 3)
                Else
                    daysList = daysList & "+" & periodArr(j, 3)
                End If

                If useWordMonthDates Then
                    startDateText = FormatDsoMainOrderDateWithWords(periodArr(j, 1))
                    endDateText = FormatDsoMainOrderDateWithWords(periodArr(j, 2))
                Else
                    startDateText = Format(periodArr(j, 1), "dd.mm.yyyy")
                    endDateText = Format(periodArr(j, 2), "dd.mm.yyyy")
                End If

                textLine = textLine & "- с " & startDateText & " по " & _
                                endDateText & " в количестве " & periodArr(j, 3) & " суток"
                If periodArr(j, 2) < cutoffDate Then
                    textLine = textLine & " (НЕ АКТУАЛЕН — старше 3 лет + 1 месяц!)"
                End If
                textLine = textLine & vbCrLf
            Next j

            If totalDays > 0 Then
                restDays = Int(totalDays / 3) * 2
                textLine = textLine & "(" & daysList & ") = " & totalDays & " суток привлечения /3*2 = " & restDays & " суток отдыха" & vbCrLf
            End If
        Else
            textLine = textLine & "Нет периодов для вывода." & vbCrLf
        End If

        If osnovanie <> "" Then
            textLine = textLine & "Основание: " & osnovanie & vbCrLf
        End If
        textLine = textLine & vbCrLf
        wdDoc.content.InsertAfter textLine
        If mdlOperatorWorkflowV2.IsPackageMode() Then DoEvents
    Next i

    fileName = "Основной приказ.docx"
    savePath = mdlOperatorWorkflowV2.ResolveOutputFolder() & "\" & fileName
    Call mdlHelper.SaveWordDocumentSafe(wdDoc, savePath)
    If mdlOperatorWorkflowV2.IsPackageMode() Then
        wdDoc.Close False
        wdApp.Quit False
        Set wdDoc = Nothing
        Set wdApp = Nothing
    Else
        wdDoc.Activate
        wdApp.Visible = True
        shownToUser = True
        MsgBox t("main.order.created", "Main order created: ") & savePath, vbInformation
    End If
    Exit Sub


ErrorHandler:
    Dim savedErrNum As Long
    Dim savedErrSrc As String
    Dim savedErrDesc As String
    savedErrNum = Err.Number
    savedErrSrc = Err.Source
    savedErrDesc = Err.Description
    If Not mdlOperatorWorkflowV2.IsPackageMode() Then MsgBox t("common.export_error", "Export failed: ") & savedErrDesc, vbCritical, t("common.error", "Error")
    If Not shownToUser Then
        On Error Resume Next
        If Not wdDoc Is Nothing Then
            wdDoc.Close False
            Set wdDoc = Nothing
        End If
        If Not wdApp Is Nothing Then
            wdApp.Quit False
            Set wdApp = Nothing
        End If
        On Error GoTo 0
    End If
    If savedErrNum <> 0 And mdlOperatorWorkflowV2.IsPackageMode() Then
        Err.Raise savedErrNum, savedErrSrc, savedErrDesc
    End If

End Sub

Private Sub RefreshMainOrderDsoValidation()
    Dim previousEnableEvents As Boolean
    Dim previousScreenUpdating As Boolean
    Dim previousDisplayAlerts As Boolean
    Dim previousCalculation As XlCalculation
    Dim previousCalculateBeforeSave As Boolean
    Dim previousStatusBar As Variant
    Dim savedErrorNumber As Long
    Dim savedErrorDescription As String
    Dim savedErrorSource As String

    On Error GoTo Failed
    previousEnableEvents = Application.EnableEvents
    previousScreenUpdating = Application.ScreenUpdating
    previousDisplayAlerts = Application.DisplayAlerts
    previousCalculation = Application.Calculation
    previousCalculateBeforeSave = Application.CalculateBeforeSave
    previousStatusBar = Application.StatusBar

    mdlDataValidation.ValidateMainSheetData True
    Debug.Print "[FIX:MAIN_ORDER_DSO] silent validation completed"
    GoTo Cleanup

Failed:
    savedErrorNumber = Err.Number
    savedErrorDescription = Err.Description
    savedErrorSource = Err.Source
    Debug.Print "[FIX:MAIN_ORDER_DSO] validation failed: " & savedErrorDescription

Cleanup:
    On Error Resume Next
    Application.EnableEvents = previousEnableEvents
    Application.ScreenUpdating = previousScreenUpdating
    Application.DisplayAlerts = previousDisplayAlerts
    Application.Calculation = previousCalculation
    Application.CalculateBeforeSave = previousCalculateBeforeSave
    Application.StatusBar = previousStatusBar
    On Error GoTo 0

    If savedErrorNumber <> 0 Then
        Err.Raise savedErrorNumber, savedErrorSource, savedErrorDescription
    End If
End Sub
Private Function GetMainOrderPeriodValidationMessage(ByVal ws As Worksheet, ByVal lastRow As Long) As String
    Dim rowNum As Long
    Dim columnNumber As Long
    Dim startValue As Variant
    Dim endValue As Variant
    Dim startDate As Date
    Dim endDate As Date
    Dim hasStart As Boolean
    Dim hasEnd As Boolean

    On Error GoTo InvalidPeriod

    For rowNum = 2 To lastRow
        For columnNumber = 5 To MAIN_ORDER_LAST_PERIOD_COLUMN Step 2
            startValue = ws.Cells(rowNum, columnNumber).Value
            endValue = ws.Cells(rowNum, columnNumber + 1).Value
            hasStart = MainOrderPeriodCellHasValue(startValue)
            hasEnd = MainOrderPeriodCellHasValue(endValue)

            If hasStart Xor hasEnd Then
                GetMainOrderPeriodValidationMessage = tf( _
                    "main.order.validation.incomplete_period", _
                    "", _
                    "{row}", CStr(rowNum))
                Exit Function
            End If

            If hasStart Then
                startDate = mdlHelper.ParseDateSafe(startValue)
                endDate = mdlHelper.ParseDateSafe(endValue)
                If startDate = 0 Or endDate = 0 Then
                    GetMainOrderPeriodValidationMessage = tf( _
                        "main.order.validation.invalid_period", _
                        "", _
                        "{row}", CStr(rowNum))
                    Exit Function
                End If
                If endDate < startDate Then
                    GetMainOrderPeriodValidationMessage = tf( _
                        "main.order.validation.reversed_period", _
                        "", _
                        "{row}", CStr(rowNum))
                    Exit Function
                End If
            End If
        Next columnNumber
    Next rowNum
    Exit Function

InvalidPeriod:
    GetMainOrderPeriodValidationMessage = tf( _
        "main.order.validation.invalid_period", _
        "", _
        "{row}", CStr(rowNum))
End Function

Private Function MainOrderPeriodCellHasValue(ByVal value As Variant) As Boolean
    If IsError(value) Or IsEmpty(value) Then Exit Function
    MainOrderPeriodCellHasValue = (Len(Trim$(CStr(value))) > 0)
End Function

Private Function FormatDsoMainOrderDateWithWords(ByVal value As Variant) As String
    Dim periodDate As Date

    If Not IsDate(value) Then
        FormatDsoMainOrderDateWithWords = CStr(value)
        Exit Function
    End If

    periodDate = CDate(value)
    FormatDsoMainOrderDateWithWords = CStr(Day(periodDate)) & " " & _
                                      DsoMainOrderMonthName(Month(periodDate)) & " " & _
                                      CStr(Year(periodDate))
End Function

Private Function DsoMainOrderMonthName(ByVal monthNumber As Long) As String
    Select Case monthNumber
        Case 1: DsoMainOrderMonthName = mdlHelper.Ru(1103, 1085, 1074, 1072, 1088, 1103)
        Case 2: DsoMainOrderMonthName = mdlHelper.Ru(1092, 1077, 1074, 1088, 1072, 1083, 1103)
        Case 3: DsoMainOrderMonthName = mdlHelper.Ru(1084, 1072, 1088, 1090, 1072)
        Case 4: DsoMainOrderMonthName = mdlHelper.Ru(1072, 1087, 1088, 1077, 1083, 1103)
        Case 5: DsoMainOrderMonthName = mdlHelper.Ru(1084, 1072, 1103)
        Case 6: DsoMainOrderMonthName = mdlHelper.Ru(1080, 1102, 1085, 1103)
        Case 7: DsoMainOrderMonthName = mdlHelper.Ru(1080, 1102, 1083, 1103)
        Case 8: DsoMainOrderMonthName = mdlHelper.Ru(1072, 1074, 1075, 1091, 1089, 1090, 1072)
        Case 9: DsoMainOrderMonthName = mdlHelper.Ru(1089, 1077, 1085, 1090, 1103, 1073, 1088, 1103)
        Case 10: DsoMainOrderMonthName = mdlHelper.Ru(1086, 1082, 1090, 1103, 1073, 1088, 1103)
        Case 11: DsoMainOrderMonthName = mdlHelper.Ru(1085, 1086, 1103, 1073, 1088, 1103)
        Case 12: DsoMainOrderMonthName = mdlHelper.Ru(1076, 1077, 1082, 1072, 1073, 1088, 1103)
        Case Else: DsoMainOrderMonthName = CStr(monthNumber)
    End Select
End Function
