Attribute VB_Name = "mdlSpravkaExport"
'===============================================================================
' Module mdlSpravkaExport for creating a certificate of presence in the SVO zone based on a template
' Version: 2.2.2 (WordSafe, process control)
'===============================================================================

Option Explicit

'/**
 ' Procedure for creating certificates of presence of a serviceman in the SVO zone with safe Word instance management.
 ' Guarantees correct closing of the document and Word application, removes "hanging" Word processes.
 '*/
Sub ExportToWordSpravkaFromTemplate()
    If mdlHelper.hasCriticalErrors() Then
        If mdlOperatorWorkflowV2.IsPackageMode() Then
            Err.Raise vbObjectError + 1401, "ExportToWordSpravkaFromTemplate", "Экспорт справок заблокирован из-за критических ошибок в данных (красные ячейки в листе ДСО)."
        Else
            MsgBox "Экспорт справок заблокирован из-за критических ошибок в данных!" & vbCrLf & _
                   "Исправьте все ошибки (красные ячейки) в листе ДСО.", vbCritical, "Экспорт невозможен"
            Exit Sub
        End If
    End If
    
    If Not modActivation.CheckLicenseAndPrompt() Then Exit Sub

    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String
    Dim wdApp As Object
    Dim wordWasNotRunning As Boolean
    Dim wdDoc As Object
    Dim wsMain As Worksheet
    Dim wsStaff As Worksheet
    Dim lastRowMain As Long
    Dim i As Long, j As Long
    Dim colLichniyNomer As Long, colZvanie As Long, colFIO As Long, colDolzhnost As Long, colVoinskayaChast As Long
    Dim currentFIO As String
    Dim currentLichniyNomer As String
    Dim fio As String, lichniyNomer As String, zvanie As String, dolzhnost As String, VoinskayaChast As String
    Dim templatePath As String, savePath As String, fileName As String

    Dim periodList As Collection
    Dim periodArr() As Variant
    Dim cutoffDate As Date

    Dim periodsText As String
    Dim firstDate As String, lastDate As String
    Dim hasValidPeriods As Boolean

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.StatusBar = "Создание справок ДСО..."

    templatePath = ThisWorkbook.Path & "\Шаблон_Справка.docx"
    If dir(templatePath) = "" Then
        errNum = vbObjectError + 1402
        errSrc = "ExportToWordSpravkaFromTemplate"
        errDesc = "Файл шаблона не найден: " & templatePath
        If Not mdlOperatorWorkflowV2.IsPackageMode() Then MsgBox errDesc, vbCritical
        GoTo CleanUp
    End If

    Set wdApp = CreateObject("Word.Application")
    If wdApp Is Nothing Then
        errNum = vbObjectError + 1403
        errSrc = "ExportToWordSpravkaFromTemplate"
        errDesc = "Не удалось создать отдельный экземпляр Word. Операция невозможна."
        If Not mdlOperatorWorkflowV2.IsPackageMode() Then MsgBox errDesc, vbCritical
        GoTo CleanUp
    End If
    wordWasNotRunning = True

    wdApp.Visible = False

    Set wsMain = ThisWorkbook.Sheets("ДСО")
    Set wsStaff = ThisWorkbook.Sheets("Штат")

    If Not mdlHelper.FindColumnNumbers(wsStaff, colLichniyNomer, colZvanie, colFIO, colDolzhnost, colVoinskayaChast) Then
        errNum = vbObjectError + 1404
        errSrc = "ExportToWordSpravkaFromTemplate"
        errDesc = "Ошибка: Не удалось найти необходимые столбцы в листе 'Штат'."
        If Not mdlOperatorWorkflowV2.IsPackageMode() Then MsgBox errDesc, vbCritical
        GoTo CleanUp
    End If

    cutoffDate = mdlHelper.GetExportCutoffDate()
    lastRowMain = wsMain.Cells(wsMain.Rows.count, "C").End(xlUp).Row

    For i = 2 To lastRowMain
        Application.StatusBar = "Создание справки " & (i - 1) & " из " & (lastRowMain - 1)
        currentFIO = Trim(wsMain.Cells(i, 2).value)
        currentLichniyNomer = Trim(wsMain.Cells(i, 3).value)
        If currentLichniyNomer <> "" Then
            Dim staffRow As Long
            staffRow = mdlHelper.FindStaffRow(wsStaff, currentLichniyNomer, colLichniyNomer)
            If staffRow > 0 Then
                Set periodList = New Collection
                mdlHelper.CollectAllPersonPeriods wsMain, i, periodList
                For j = 1 To periodList.count
                    If periodList(j)(2) < periodList(j)(1) Then
                        errNum = vbObjectError + 1405
                        errSrc = "ExportToWordSpravkaFromTemplate"
                        errDesc = "Дата окончания меньше даты начала для " & currentFIO & " (" & currentLichniyNomer & ")."
                        If Not mdlOperatorWorkflowV2.IsPackageMode() Then
                            MsgBox "Обнаружена ошибка: дата окончания меньше даты начала. Исправьте периоды для " & currentFIO & " (" & currentLichniyNomer & ")." & vbCrLf & _
                            "Экспорт не будет выполнен!", vbCritical, "Ошибка данных"
                        End If
                        GoTo CleanUp
                    End If
                Next j

                Set wdDoc = wdApp.Documents.Open(templatePath)
                lichniyNomer = wsStaff.Cells(staffRow, colLichniyNomer).value
                zvanie = wsStaff.Cells(staffRow, colZvanie).value
                fio = wsStaff.Cells(staffRow, colFIO).value
                dolzhnost = wsStaff.Cells(staffRow, colDolzhnost).value
                VoinskayaChast = mdlHelper.ExtractVoinskayaChast(wsStaff.Cells(staffRow, colVoinskayaChast).value)

                periodsText = ""
                hasValidPeriods = False
                firstDate = ""
                lastDate = ""
                If periodList.count > 0 Then
                    ReDim periodArr(1 To periodList.count, 1 To 3)
                    For j = 1 To periodList.count
                        periodArr(j, 1) = periodList(j)(1)
                        periodArr(j, 2) = periodList(j)(2)
                        periodArr(j, 3) = periodList(j)(3)
                    Next j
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

                    For j = 1 To UBound(periodArr)
                        hasValidPeriods = True
                        If firstDate = "" Then firstDate = Format(periodArr(j, 1), "dd.mm.yyyy")
                        lastDate = Format(periodArr(j, 2), "dd.mm.yyyy")
                        periodsText = periodsText & "- с " & Format(periodArr(j, 1), "dd.mm.yyyy") & _
                            " по " & Format(periodArr(j, 2), "dd.mm.yyyy")
                        If periodArr(j, 2) < cutoffDate Then
                            periodsText = periodsText & " (НЕ АКТУАЛЕН — старше 3 лет + 1 месяц!)"
                        End If
                        periodsText = periodsText & vbCrLf
                    Next j
                End If

                If Not hasValidPeriods Then
                    periodsText = "Нет актуальных периодов службы в зоне СВО." & vbCrLf
                End If

                Call mdlWordTemplateSafe.ReplacePlaceholderText(wdDoc, "[ЗВАНИЕ]", mdlHelper.GetZvanieImenitelny(zvanie))
                Call mdlWordTemplateSafe.ReplacePlaceholderText(wdDoc, "[ФИО]", fio)
                Call mdlWordTemplateSafe.ReplacePlaceholderText(wdDoc, "[ЛИЧНЫЙ_НОМЕР]", lichniyNomer)
                Call mdlWordTemplateSafe.ReplacePlaceholderText(wdDoc, "[ДОЛЖНОСТЬ]", mdlHelper.GetDolzhnostImenitelny(dolzhnost, VoinskayaChast))
                Call mdlWordTemplateSafe.ReplacePlaceholderText(wdDoc, "[ПЕРИОДЫ]", periodsText)

                Dim cleanFIO As String, periodForFileName As String
                cleanFIO = Replace(Replace(Replace(fio, " ", "_"), ".", ""), ",", "")
                If firstDate <> "" And lastDate <> "" Then
                    periodForFileName = firstDate & "_по_" & lastDate
                Else
                    periodForFileName = "нет_актуальных_периодов"
                End If
                fileName = "СправкаДСО_" & lichniyNomer & "_" & cleanFIO & "_" & periodForFileName & ".docx"
                savePath = mdlOperatorWorkflowV2.ResolveOutputFolder() & "\" & fileName

                Call mdlHelper.SaveWordDocumentSafe(wdDoc, savePath)
                wdDoc.Close
                Set wdDoc = Nothing
                If mdlOperatorWorkflowV2.IsPackageMode() Then DoEvents
                If mdlOperatorWorkflowV2.IsPackageStopRequested() Then Exit For
            End If
        End If
    Next i

    If Not mdlOperatorWorkflowV2.IsPackageMode() Then MsgBox "Справки созданы и сохранены в папке: " & ThisWorkbook.Path, vbInformation, "Справки готовы"
    GoTo CleanUp

ErrorHandler:
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = "Ошибка при создании справок: " & Err.description
    If Not mdlOperatorWorkflowV2.IsPackageMode() Then
        MsgBox errDesc, vbCritical, "Ошибка"
    End If
    On Error Resume Next
    If Not wdDoc Is Nothing Then
        wdDoc.Close False
        Set wdDoc = Nothing
    End If
    On Error GoTo 0

CleanUp:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If Not wdDoc Is Nothing Then
        wdDoc.Close False
        Set wdDoc = Nothing
    End If
    If Not wdApp Is Nothing Then
        wdApp.Quit False
        Set wdApp = Nothing
    End If
    On Error GoTo 0

    Set wsMain = Nothing
    Set wsStaff = Nothing
    If errNum <> 0 And mdlOperatorWorkflowV2.IsPackageMode() Then
        Err.Raise errNum, errSrc, errDesc
    End If
End Sub

