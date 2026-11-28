Attribute VB_Name = "mdlAttractionPeriodsWordExport"
Option Explicit

' DSO attraction-period list. The module is late-bound so that it does not add
' a reference to Word or Scripting Runtime to the workbook project.

Private Const DSO_SHEET_NAME As String = "ДСО"
Private Const STAFF_SHEET_NAME As String = "Штат"
Private Const REGISTRY_SHEET_NAME As String = "DocumentRegistry"
Private Const DSO_FIRST_PERIOD_COLUMN As Long = 5
Private Const DSO_PERIOD_PAIR_COUNT As Long = 24
Private Const DSO_LAST_PERIOD_COLUMN As Long = 52
Private Const WORD_DOCUMENT_FORMAT_DOCX As Long = 16
Private Const ATTRACTION_DOCUMENT_TYPE As String = "DSO_ATTRACTION_LIST"
Private Const ATTRACTION_DOCUMENT_STATUS As String = "PROJECT_EXPORTED"
Private Const TEMPLATE_VERSION As String = "S2-AB978CAE"

Public CurrentAttractionMonthSpec As String
Public AttractionListTemplateOverride As String

Public Sub OpenAttractionListWizard()
    Dim outputPath As String

    On Error GoTo Failed
    Debug.Print "[FIX:ATTRACTION] direct DSO-table export started"
    outputPath = ExportAttractionListFromTable()
    Debug.Print "[FIX:ATTRACTION] direct DSO-table export completed"
    MsgBox tf("attraction.list.exported", "DOCX created: {path}", "{path}", outputPath), vbInformation, _
        t("attraction.list.title", "Attraction list")
    Exit Sub
Failed:
    MsgBox tf("attraction.list.failed", "Attraction list could not be created: {error}", "{error}", _
        FormatAttractionErrorsForUser(Err.Description)), _
        vbCritical, t("common.error", "Error")
End Sub

Public Sub SetAttractionListTemplateOverride(ByVal templatePath As String)
    AttractionListTemplateOverride = templatePath
End Sub

Public Function BuildAttractionListPreview(ByVal monthSpec As String, _
                                           ByVal selectedPersonalNumbers As String) As String
    Dim people As Collection
    Dim months As Collection
    Dim errors As Collection
    Dim warnings As Collection
    Dim rangeStart As Date
    Dim rangeEnd As Date
    Dim periodCaption As String
    Dim report As String
    Dim person As Object
    Dim monthData As Object
    Dim rawPeriod As Object
    Dim monthDays As Object
    Dim intervals As Collection
    Dim i As Long

    On Error GoTo Failed
    Set people = New Collection
    Set months = New Collection
    Set errors = New Collection
    Set warnings = New Collection

    If Not BuildAttractionModel(monthSpec, selectedPersonalNumbers, people, months, errors, warnings, _
        rangeStart, rangeEnd, periodCaption) Then
        BuildAttractionListPreview = BuildInvalidReport(errors, warnings)
        Exit Function
    End If

    report = "OK|month_spec=" & CleanReportText(monthSpec) & _
        "|month_count=" & CStr(months.Count) & _
        "|people_count=" & CStr(people.Count) & _
        "|warning_count=" & CStr(warnings.Count) & vbCrLf
    AppendLine report, "PERIOD|caption=" & CleanReportText(periodCaption)

    For i = 1 To months.Count
        Set monthData = months(i)
        AppendLine report, "MONTH_SPEC|key=" & CStr(monthData("key")) & _
            "|label=" & CleanReportText(CStr(monthData("label")))
    Next i

    For Each person In people
        AppendLine report, "PERSON|pn=" & CleanReportText(CStr(person("pn"))) & _
            "|fio=" & CleanReportText(CStr(person("fio"))) & _
            "|rank=" & CleanReportText(CStr(person("rank"))) & _
            "|dso_row=" & CStr(person("dso_row")) & _
            "|staff_row=" & CStr(person("staff_row"))

        For Each rawPeriod In person("raw")
            AppendLine report, "RAW|pn=" & CleanReportText(CStr(person("pn"))) & _
                "|row=" & CStr(person("dso_row")) & _
                "|pair=" & CStr(rawPeriod("pair")) & _
                "|start=" & Format$(rawPeriod("start"), "dd.mm.yyyy") & _
                "|end=" & Format$(rawPeriod("end"), "dd.mm.yyyy")
        Next rawPeriod

        For i = 1 To months.Count
            Set monthData = months(i)
            Set monthDays = person("months")(CStr(monthData("key")))
            Set intervals = BuildIntervals(monthDays, monthData("start"), monthData("end"))
            AppendLine report, "PERSON_MONTH|pn=" & CleanReportText(CStr(person("pn"))) & _
                "|month=" & CStr(monthData("key")) & _
                "|intervals=" & CleanReportText(FormatIntervalsForReport(intervals)) & _
                "|days=" & CStr(monthDays.Count)
        Next i
    Next person

    AppendCollectionLines report, warnings
    BuildAttractionListPreview = report
    Exit Function

Failed:
    BuildAttractionListPreview = "INVALID|error_count=1|warning_count=0" & vbCrLf & _
        "ERROR|message=" & CleanReportText(Err.Description)
End Function

Public Function ValidateAttractionList(ByVal monthSpec As String, _
                                       ByVal selectedPersonalNumbers As String) As String
    Dim report As String
    report = BuildAttractionListPreview(monthSpec, selectedPersonalNumbers)
    If Left$(report, 3) = "OK|" Then
        ValidateAttractionList = Replace$(Split(report, vbCrLf)(0), "OK|", "VALID|", 1, 1, vbBinaryCompare)
    Else
        ValidateAttractionList = report
    End If
End Function

Public Function ExportAttractionList(ByVal monthSpec As String, _
                                     ByVal selectedPersonalNumbers As String) As String
    ExportAttractionList = ExportAttractionListToFolder(monthSpec, selectedPersonalNumbers, ThisWorkbook.Path)
End Function

Public Function ExportAttractionListFromTable() As String
    ExportAttractionListFromTable = ExportAttractionListFromTableToFolder(ThisWorkbook.Path)
End Function

Public Function ExportAttractionListFromTableToFolder(ByVal outputFolder As String) As String
    Dim wsDso As Worksheet
    Dim errors As Collection
    Dim selectedPersonalNumbers As String
    Dim firstDate As Date
    Dim lastDate As Date
    Dim monthSpec As String
    Dim selectedCount As Long

    On Error GoTo Failed
    Set errors = New Collection
    Set wsDso = mdlHelper.GetDsoWorksheet()
    If wsDso Is Nothing Then
        errors.Add "ERROR|field=dso_sheet|message=" & CleanReportText(t("attraction.list.error.dso_sheet", "Sheet DSO was not found."))
    ElseIf Not BuildAttractionTableSelection(wsDso, selectedPersonalNumbers, selectedCount, firstDate, lastDate, errors) Then
        If errors.Count = 0 Then errors.Add "ERROR|field=dso_periods|message=" & CleanReportText(t("attraction.list.error.no_table_periods", "No filled attraction periods were found on DSO."))
    End If
    If errors.Count > 0 Then Err.Raise vbObjectError + 1321, "ExportAttractionListFromTable", JoinCollection(errors, vbCrLf)

    monthSpec = BuildAttractionMonthSpec(firstDate, lastDate)
    Debug.Print "[FIX:ATTRACTION] derived month range=" & monthSpec & "; rows=" & CStr(selectedCount)
    ExportAttractionListFromTableToFolder = ExportAttractionListToFolder(monthSpec, selectedPersonalNumbers, outputFolder)
    Exit Function
Failed:
    Err.Raise Err.Number, "ExportAttractionListFromTable", Err.Description
End Function

Public Function ExportAttractionListToFolder(ByVal monthSpec As String, _
                                             ByVal selectedPersonalNumbers As String, _
                                             ByVal outputFolder As String) As String
    Dim people As Collection
    Dim months As Collection
    Dim errors As Collection
    Dim warnings As Collection
    Dim rangeStart As Date
    Dim rangeEnd As Date
    Dim periodCaption As String
    Dim templatePath As String
    Dim tempPath As String
    Dim outputPath As String
    Dim wordApp As Object
    Dim wordDoc As Object
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    Set people = New Collection
    Set months = New Collection
    Set errors = New Collection
    Set warnings = New Collection

    If Not BuildAttractionModel(monthSpec, selectedPersonalNumbers, people, months, errors, warnings, _
        rangeStart, rangeEnd, periodCaption) Then
        Err.Raise vbObjectError + 1301, "mdlAttractionPeriodsWordExport", JoinCollection(errors, vbCrLf)
    End If

    If Len(Trim$(outputFolder)) = 0 Or Len(Dir$(outputFolder, vbDirectory)) = 0 Then
        Err.Raise vbObjectError + 1302, "mdlAttractionPeriodsWordExport", _
            t("attraction.list.error.output_folder", "The output folder does not exist.")
    End If

    templatePath = ResolveAttractionTemplatePath()
    If Len(templatePath) = 0 Then
        Err.Raise vbObjectError + 1303, "mdlAttractionPeriodsWordExport", _
            t("attraction.list.error.template", "The approved Word template was not found.")
    End If

    outputPath = BuildAttractionOutputPath(outputFolder, monthSpec)
    tempPath = outputPath & ".tmp.docx"
    If Len(Dir$(tempPath)) > 0 Then Kill tempPath
    FileCopy templatePath, tempPath

    Set wordApp = CreateObject("Word.Application")
    If wordApp Is Nothing Then Err.Raise vbObjectError + 1304, "mdlAttractionPeriodsWordExport", _
        t("attraction.list.error.word", "Microsoft Word could not be started.")
    wordApp.Visible = False
    Set wordDoc = wordApp.Documents.Open(tempPath, False, False)

    RenderAttractionDocument wordDoc, people, months, periodCaption
    mdlHelper.SaveWordDocumentSafe wordDoc, tempPath

    wordDoc.Close False
    Set wordDoc = Nothing
    wordApp.Quit
    Set wordApp = Nothing

    If Len(Dir$(outputPath)) > 0 Then Kill outputPath
    Name tempPath As outputPath
    tempPath = vbNullString

    RegisterAttractionDocument outputPath, templatePath, monthSpec, people
    ExportAttractionListToFolder = outputPath
    Exit Function

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error Resume Next
    If Not wordDoc Is Nothing Then wordDoc.Close False
    If Not wordApp Is Nothing Then wordApp.Quit
    If Len(tempPath) > 0 And Len(Dir$(tempPath)) > 0 Then Kill tempPath
    If Len(outputPath) > 0 And Len(Dir$(outputPath)) > 0 Then Kill outputPath
    Set wordDoc = Nothing
    Set wordApp = Nothing
    On Error GoTo 0
    Err.Raise failureNumber, "mdlAttractionPeriodsWordExport", failureDescription
End Function

Private Function BuildAttractionModel(ByVal monthSpec As String, _
                                      ByVal selectedPersonalNumbers As String, _
                                      ByRef people As Collection, _
                                      ByRef months As Collection, _
                                      ByRef errors As Collection, _
                                      ByRef warnings As Collection, _
                                      ByRef rangeStart As Date, _
                                      ByRef rangeEnd As Date, _
                                      ByRef periodCaption As String) As Boolean
    Dim selected As Collection
    Dim selectedMap As Object
    Dim wsDso As Worksheet
    Dim wsStaff As Worksheet
    Dim monthMap As Object
    Dim person As Object
    Dim personMonths As Object
    Dim rawPeriods As Collection
    Dim allDays As Object
    Dim dsoRow As Long
    Dim staffRow As Long
    Dim i As Long
    Dim pairNo As Long
    Dim startDate As Date
    Dim endDate As Date
    Dim clippedStart As Date
    Dim clippedEnd As Date
    Dim cursor As Date
    Dim key As String
    Dim valueStart As String
    Dim valueEnd As String
    Dim rankText As String
    Dim fioText As String
    Dim extraColumn As Long
    Dim overlapInPair As Boolean
    Dim monthData As Object
    Dim daySet As Object

    Set people = New Collection
    Set months = New Collection
    Set errors = New Collection
    Set warnings = New Collection

    If Not ParseMonthSpec(monthSpec, months, rangeStart, rangeEnd, periodCaption) Then
        errors.Add "ERROR|field=month_spec|message=" & CleanReportText(t("attraction.list.error.month", "The month range is invalid."))
        Exit Function
    End If

    Set selected = ParsePersonalNumberSelection(selectedPersonalNumbers, selectedMap, errors)
    If errors.Count > 0 Then Exit Function

    Set wsDso = mdlHelper.GetDsoWorksheet()
    On Error Resume Next
    Set wsStaff = ThisWorkbook.Worksheets(STAFF_SHEET_NAME)
    On Error GoTo 0
    If wsDso Is Nothing Then
        errors.Add "ERROR|field=dso_sheet|message=" & CleanReportText(t("attraction.list.error.dso_sheet", "Sheet DSO was not found."))
        Exit Function
    End If
    If wsStaff Is Nothing Then
        errors.Add "ERROR|field=staff_sheet|message=" & CleanReportText(t("attraction.list.error.staff_sheet", "Staff sheet was not found."))
        Exit Function
    End If

    Set monthMap = CreateObject("Scripting.Dictionary")
    monthMap.CompareMode = vbTextCompare
    For i = 1 To months.Count
        Set monthData = months(i)
        monthMap.Add CStr(monthData("key")), monthData
    Next i

    For i = 1 To selected.Count
        key = CStr(selected(i))
        If Not FindDsoPersonRow(wsDso, key, dsoRow) Then
            errors.Add "ERROR|field=dso_person|pn=" & CleanReportText(key) & "|message=" & _
                CleanReportText(t("attraction.list.error.dso_person", "Personal number was not found on DSO."))
            GoTo NextPerson
        End If
        If Not FindStaffPerson(wsStaff, key, staffRow, rankText, fioText, errors) Then GoTo NextPerson
        If Len(fioText) = 0 Or Len(rankText) = 0 Then
            errors.Add "ERROR|field=staff_identity|pn=" & CleanReportText(key) & "|message=" & _
                CleanReportText(t("attraction.list.error.staff_identity", "Staff FIO and rank are required."))
            GoTo NextPerson
        End If

        extraColumn = LastExtraManualDateColumnInRow(wsDso, dsoRow)
        If extraColumn > DSO_LAST_PERIOD_COLUMN Then
            errors.Add "ERROR|field=dso_bounds|pn=" & CleanReportText(key) & "|row=" & CStr(dsoRow) & _
                "|column=" & CStr(extraColumn) & "|message=" & _
                CleanReportText(t("attraction.list.error.extra_columns", "DSO contains data outside the supported 24 period pairs."))
            GoTo NextPerson
        End If

        Set person = CreateObject("Scripting.Dictionary")
        person.CompareMode = vbTextCompare
        person.Add "pn", key
        person.Add "dso_row", dsoRow
        person.Add "staff_row", staffRow
        person.Add "fio", fioText
        person.Add "rank", rankText
        Set personMonths = CreateObject("Scripting.Dictionary")
        personMonths.CompareMode = vbTextCompare
        For Each monthData In months
            Set daySet = CreateObject("Scripting.Dictionary")
            daySet.CompareMode = vbTextCompare
            personMonths.Add CStr(monthData("key")), daySet
        Next monthData
        person.Add "months", personMonths
        Set rawPeriods = New Collection
        person.Add "raw", rawPeriods
        Set allDays = CreateObject("Scripting.Dictionary")
        allDays.CompareMode = vbTextCompare

        For pairNo = 1 To DSO_PERIOD_PAIR_COUNT
            valueStart = CellText(wsDso.Cells(dsoRow, DSO_FIRST_PERIOD_COLUMN + (pairNo - 1) * 2).Value)
            valueEnd = CellText(wsDso.Cells(dsoRow, DSO_FIRST_PERIOD_COLUMN + (pairNo - 1) * 2 + 1).Value)
            If Len(valueStart) = 0 And Len(valueEnd) = 0 Then GoTo NextPair
            If Len(valueStart) = 0 Or Len(valueEnd) = 0 Then
                errors.Add "ERROR|field=dso_period|pn=" & CleanReportText(key) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.partial_pair", "A period pair must contain both dates."))
                GoTo NextPair
            End If
            If Not TryParseAttractionDate(wsDso.Cells(dsoRow, DSO_FIRST_PERIOD_COLUMN + (pairNo - 1) * 2).Value, startDate) Then
                errors.Add "ERROR|field=dso_period_start|pn=" & CleanReportText(key) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.date", "The period start date is invalid."))
                GoTo NextPair
            End If
            If Not TryParseAttractionDate(wsDso.Cells(dsoRow, DSO_FIRST_PERIOD_COLUMN + (pairNo - 1) * 2 + 1).Value, endDate) Then
                errors.Add "ERROR|field=dso_period_end|pn=" & CleanReportText(key) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.date", "The period end date is invalid."))
                GoTo NextPair
            End If
            If endDate < startDate Then
                errors.Add "ERROR|field=dso_period_order|pn=" & CleanReportText(key) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.order", "The period end date is before its start date."))
                GoTo NextPair
            End If

            Set rawPeriods = person("raw")
            Dim rawPeriod As Object
            Set rawPeriod = CreateObject("Scripting.Dictionary")
            rawPeriod.CompareMode = vbTextCompare
            rawPeriod.Add "pair", pairNo
            rawPeriod.Add "start", startDate
            rawPeriod.Add "end", endDate
            rawPeriods.Add rawPeriod

            overlapInPair = False
            clippedStart = startDate
            If clippedStart < rangeStart Then clippedStart = rangeStart
            clippedEnd = endDate
            If clippedEnd > rangeEnd Then clippedEnd = rangeEnd
            If clippedStart <= clippedEnd Then
                cursor = clippedStart
                Do While cursor <= clippedEnd
                    If allDays.Exists(CStr(CLng(cursor))) Then overlapInPair = True
                    allDays(CStr(CLng(cursor))) = True
                    Set monthData = monthMap(CStr(Format$(cursor, "yyyy-mm")))
                    Set personMonths = person("months")
                    Set daySet = personMonths(CStr(monthData("key")))
                    daySet(CStr(CLng(cursor))) = True
                    cursor = DateAdd("d", 1, cursor)
                Loop
            End If
            If overlapInPair Then
                warnings.Add "WARNING|pn=" & CleanReportText(key) & "|pair=" & CStr(pairNo) & "|message=" & _
                    CleanReportText(t("attraction.list.warning.overlap", "The period overlaps an already counted date; the day was counted once."))
            End If
NextPair:
        Next pairNo

        If CountPersonDays(person, months) = 0 Then
            errors.Add "ERROR|field=dso_periods|pn=" & CleanReportText(key) & "|message=" & _
                CleanReportText(t("attraction.list.error.no_days", "The selected person has no attraction days in the selected months."))
        End If
        people.Add person
NextPerson:
    Next i

    If errors.Count > 0 Then Exit Function
    BuildAttractionModel = True
End Function

Private Function BuildAttractionTableSelection(ByVal wsDso As Worksheet, _
                                               ByRef selectedPersonalNumbers As String, _
                                               ByRef selectedCount As Long, _
                                               ByRef firstDate As Date, _
                                               ByRef lastDate As Date, _
                                               ByRef errors As Collection) As Boolean
    Dim seen As Object
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim pairNo As Long
    Dim startColumn As Long
    Dim endColumn As Long
    Dim startText As String
    Dim endText As String
    Dim personalNumber As String
    Dim startDate As Date
    Dim endDate As Date
    Dim extraColumn As Long
    Dim rowHasPeriodData As Boolean
    Dim hasAnyDate As Boolean

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare
    selectedPersonalNumbers = vbNullString
    selectedCount = 0
    lastRow = LastDsoDataRow(wsDso)

    For rowNumber = 2 To lastRow
        rowHasPeriodData = False
        For pairNo = 1 To DSO_PERIOD_PAIR_COUNT
            startColumn = DSO_FIRST_PERIOD_COLUMN + (pairNo - 1) * 2
            endColumn = startColumn + 1
            startText = CellText(wsDso.Cells(rowNumber, startColumn).Value)
            endText = CellText(wsDso.Cells(rowNumber, endColumn).Value)
            If Len(startText) = 0 And Len(endText) = 0 Then GoTo NextTablePair
            rowHasPeriodData = True

            If Len(startText) = 0 Or Len(endText) = 0 Then
                errors.Add "ERROR|field=dso_period|row=" & CStr(rowNumber) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.partial_pair", "A period pair must contain both dates."))
                GoTo NextTablePair
            End If
            If Not TryParseAttractionDate(wsDso.Cells(rowNumber, startColumn).Value, startDate) Then
                errors.Add "ERROR|field=dso_period_start|row=" & CStr(rowNumber) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.date", "The period start date is invalid."))
                GoTo NextTablePair
            End If
            If Not TryParseAttractionDate(wsDso.Cells(rowNumber, endColumn).Value, endDate) Then
                errors.Add "ERROR|field=dso_period_end|row=" & CStr(rowNumber) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.date", "The period end date is invalid."))
                GoTo NextTablePair
            End If
            If endDate < startDate Then
                errors.Add "ERROR|field=dso_period_order|row=" & CStr(rowNumber) & "|pair=" & CStr(pairNo) & _
                    "|message=" & CleanReportText(t("attraction.list.error.order", "The period end date is before its start date."))
                GoTo NextTablePair
            End If

            If Not hasAnyDate Then
                firstDate = startDate
                lastDate = endDate
                hasAnyDate = True
            Else
                If startDate < firstDate Then firstDate = startDate
                If endDate > lastDate Then lastDate = endDate
            End If
NextTablePair:
        Next pairNo

        If rowHasPeriodData Then
            extraColumn = LastExtraManualDateColumnInRow(wsDso, rowNumber)
            If extraColumn > DSO_LAST_PERIOD_COLUMN Then
                errors.Add "ERROR|field=dso_bounds|row=" & CStr(rowNumber) & _
                    "|column=" & CStr(extraColumn) & "|message=" & _
                    CleanReportText(t("attraction.list.error.extra_columns", "DSO contains data outside the supported 24 period pairs."))
            End If
            personalNumber = Trim$(CellText(wsDso.Cells(rowNumber, 3).Value))
            If Len(personalNumber) = 0 Then
                errors.Add "ERROR|field=dso_personal_number|row=" & CStr(rowNumber) & "|message=" & _
                    CleanReportText(t("attraction.list.error.missing_personal_number", "A DSO row with periods must contain a personal number."))
            ElseIf seen.Exists(personalNumber) Then
                errors.Add "ERROR|field=dso_personal_number|row=" & CStr(rowNumber) & "|pn=" & _
                    CleanReportText(personalNumber) & "|message=" & _
                    CleanReportText(t("attraction.list.error.duplicate_dso_person", "A personal number occurs in more than one DSO row."))
            Else
                seen.Add personalNumber, True
                If Len(selectedPersonalNumbers) > 0 Then selectedPersonalNumbers = selectedPersonalNumbers & ","
                selectedPersonalNumbers = selectedPersonalNumbers & personalNumber
                selectedCount = selectedCount + 1
            End If
        End If
    Next rowNumber

    If errors.Count > 0 Then Exit Function
    If selectedCount = 0 Or Not hasAnyDate Then
        errors.Add "ERROR|field=dso_periods|message=" & _
            CleanReportText(t("attraction.list.error.no_table_periods", "No filled attraction periods were found on DSO."))
        Exit Function
    End If
    BuildAttractionTableSelection = True
End Function

Private Function LastDsoDataRow(ByVal wsDso As Worksheet) As Long
    Dim foundCell As Range
    On Error Resume Next
    Set foundCell = wsDso.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If foundCell Is Nothing Then
        LastDsoDataRow = 1
    Else
        LastDsoDataRow = foundCell.Row
    End If
End Function

Private Function BuildAttractionMonthSpec(ByVal firstDate As Date, ByVal lastDate As Date) As String
    Dim firstMonth As Date
    Dim lastMonth As Date

    firstMonth = DateSerial(Year(firstDate), Month(firstDate), 1)
    lastMonth = DateSerial(Year(lastDate), Month(lastDate), 1)
    If firstMonth = lastMonth Then
        BuildAttractionMonthSpec = Format$(firstMonth, "yyyy-mm")
    Else
        BuildAttractionMonthSpec = Format$(firstMonth, "yyyy-mm") & "/" & Format$(lastMonth, "yyyy-mm")
    End If
End Function

Private Function ParseMonthSpec(ByVal monthSpec As String, ByRef months As Collection, _
                                ByRef rangeStart As Date, ByRef rangeEnd As Date, _
                                ByRef periodCaption As String) As Boolean
    Dim normalized As String
    Dim parts() As String
    Dim firstMonth As Date
    Dim lastMonth As Date
    Dim cursor As Date
    Dim monthData As Object
    Dim monthKey As String

    normalized = Replace$(Replace$(Trim$(monthSpec), " ", ""), ".", "-")
    If Len(normalized) = 0 Then Exit Function
    If InStr(1, normalized, "/", vbBinaryCompare) > 0 Then
        parts = Split(normalized, "/")
        If UBound(parts) <> 1 Then Exit Function
    Else
        ReDim parts(0 To 0)
        parts(0) = normalized
    End If
    If Not TryParseMonthToken(parts(0), firstMonth) Then Exit Function
    lastMonth = firstMonth
    If UBound(parts) = 1 Then
        If Not TryParseMonthToken(parts(1), lastMonth) Then Exit Function
    End If
    If lastMonth < firstMonth Then Exit Function
    If DateDiff("m", firstMonth, lastMonth) > 36 Then Exit Function

    Set months = New Collection
    cursor = firstMonth
    Do While cursor <= lastMonth
        Set monthData = CreateObject("Scripting.Dictionary")
        monthData.CompareMode = vbTextCompare
        monthKey = Format$(cursor, "yyyy-mm")
        monthData.Add "key", monthKey
        monthData.Add "start", cursor
        monthData.Add "end", DateAdd("d", -1, DateAdd("m", 1, cursor))
        monthData.Add "label", AttractionMonthNominative(Month(cursor)) & " " & CStr(Year(cursor)) & " года"
        months.Add monthData
        cursor = DateAdd("m", 1, cursor)
    Loop
    SortAttractionMonths months
    rangeStart = firstMonth
    rangeEnd = DateAdd("d", -1, DateAdd("m", 1, lastMonth))
    periodCaption = BuildPeriodCaption(firstMonth, lastMonth)
    ParseMonthSpec = True
End Function

Private Sub SortAttractionMonths(ByRef months As Collection)
    Dim ordered As Collection
    Dim monthData As Object
    Dim existing As Object
    Dim insertAt As Long

    Set ordered = New Collection
    For Each monthData In months
        insertAt = 1
        Do While insertAt <= ordered.Count
            Set existing = ordered.Item(insertAt)
            If CDate(monthData("start")) < CDate(existing("start")) Then Exit Do
            insertAt = insertAt + 1
        Loop
        If insertAt > ordered.Count Then
            ordered.Add monthData
        Else
            ordered.Add monthData, , insertAt
        End If
    Next monthData
    Set months = ordered
End Sub

Private Function TryParseMonthToken(ByVal token As String, ByRef monthStart As Date) As Boolean
    Dim parts() As String
    Dim yearNumber As Long
    Dim monthNumber As Long
    Dim candidate As Date

    token = Trim$(token)
    If Len(token) <> 7 Or Mid$(token, 5, 1) <> "-" Then Exit Function
    If Not IsNumeric(Left$(token, 4)) Or Not IsNumeric(Right$(token, 2)) Then Exit Function
    yearNumber = CLng(Left$(token, 4))
    monthNumber = CLng(Right$(token, 2))
    If yearNumber < 2000 Or yearNumber > 2100 Or monthNumber < 1 Or monthNumber > 12 Then Exit Function
    candidate = DateSerial(yearNumber, monthNumber, 1)
    If Year(candidate) <> yearNumber Or Month(candidate) <> monthNumber Then Exit Function
    monthStart = candidate
    TryParseMonthToken = True
End Function

Private Function AttractionMonthNominative(ByVal monthNumber As Long) As String
    Select Case monthNumber
        Case 1: AttractionMonthNominative = mdlHelper.Ru(1103, 1085, 1074, 1072, 1088, 1100)
        Case 2: AttractionMonthNominative = mdlHelper.Ru(1092, 1077, 1074, 1088, 1072, 1083, 1100)
        Case 3: AttractionMonthNominative = mdlHelper.Ru(1084, 1072, 1088, 1090)
        Case 4: AttractionMonthNominative = mdlHelper.Ru(1072, 1087, 1088, 1077, 1083, 1100)
        Case 5: AttractionMonthNominative = mdlHelper.Ru(1084, 1072, 1081)
        Case 6: AttractionMonthNominative = mdlHelper.Ru(1080, 1102, 1085, 1100)
        Case 7: AttractionMonthNominative = mdlHelper.Ru(1080, 1102, 1083, 1100)
        Case 8: AttractionMonthNominative = mdlHelper.Ru(1072, 1074, 1075, 1091, 1089, 1090)
        Case 9: AttractionMonthNominative = mdlHelper.Ru(1089, 1077, 1085, 1090, 1103, 1073, 1088, 1100)
        Case 10: AttractionMonthNominative = mdlHelper.Ru(1086, 1082, 1090, 1103, 1073, 1088, 1100)
        Case 11: AttractionMonthNominative = mdlHelper.Ru(1085, 1086, 1103, 1073, 1088, 1100)
        Case 12: AttractionMonthNominative = mdlHelper.Ru(1076, 1077, 1082, 1072, 1073, 1088, 1100)
    End Select
End Function

Private Function BuildPeriodCaption(ByVal firstMonth As Date, ByVal lastMonth As Date) As String
    Dim prefix As String
    Dim fromText As String
    Dim toText As String
    prefix = mdlHelper.Ru(1074, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1089, 32)
    fromText = mdlHelper.GetMonthNameRussian(Month(firstMonth)) & " " & CStr(Year(firstMonth)) & _
        mdlHelper.Ru(32, 1075, 1086, 1076, 1072)
    If firstMonth = lastMonth Then
        BuildPeriodCaption = prefix & fromText
    ElseIf Year(firstMonth) = Year(lastMonth) Then
        BuildPeriodCaption = prefix & mdlHelper.GetMonthNameRussian(Month(firstMonth)) & _
            mdlHelper.Ru(32, 1087, 1086, 32) & AttractionMonthNominative(Month(lastMonth)) & _
            " " & CStr(Year(lastMonth)) & mdlHelper.Ru(32, 1075, 1086, 1076, 1072)
    Else
        toText = AttractionMonthNominative(Month(lastMonth)) & " " & CStr(Year(lastMonth)) & _
            mdlHelper.Ru(32, 1075, 1086, 1076, 1072)
        BuildPeriodCaption = prefix & fromText & mdlHelper.Ru(32, 1087, 1086, 32) & toText
    End If
End Function

Private Function IsMonthSpecValid(ByVal monthSpec As String) As Boolean
    Dim testMonths As Collection
    Dim startDate As Date
    Dim endDate As Date
    Dim caption As String
    IsMonthSpecValid = ParseMonthSpec(monthSpec, testMonths, startDate, endDate, caption)
End Function

Private Function ParsePersonalNumberSelection(ByVal selectedPersonalNumbers As String, _
                                              ByRef selectedMap As Object, _
                                              ByRef errors As Collection) As Collection
    Dim result As Collection
    Dim parts() As String
    Dim i As Long
    Dim itemText As String
    Set result = New Collection
    Set selectedMap = CreateObject("Scripting.Dictionary")
    selectedMap.CompareMode = vbTextCompare
    selectedPersonalNumbers = Replace$(Replace$(selectedPersonalNumbers, ";", ","), vbCrLf, ",")
    If Len(Trim$(selectedPersonalNumbers)) = 0 Then
        errors.Add "ERROR|field=selection|message=" & CleanReportText(t("attraction.list.error.selection", "Select at least one personal number."))
        Set ParsePersonalNumberSelection = result
        Exit Function
    End If
    parts = Split(selectedPersonalNumbers, ",")
    For i = LBound(parts) To UBound(parts)
        itemText = Trim$(parts(i))
        If Len(itemText) = 0 Then GoTo ContinueItem
        If selectedMap.Exists(itemText) Then
            errors.Add "ERROR|field=selection|pn=" & CleanReportText(itemText) & "|message=" & _
                CleanReportText(t("attraction.list.error.duplicate_selection", "A personal number was selected more than once."))
        Else
            selectedMap.Add itemText, True
            result.Add itemText
        End If
ContinueItem:
    Next i
    Set ParsePersonalNumberSelection = result
End Function

Private Function FindDsoPersonRow(ByVal ws As Worksheet, ByVal personalNumber As String, ByRef resultRow As Long) As Boolean
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim found As Long
    lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    For rowNumber = 2 To lastRow
        If StrComp(Trim$(CellText(ws.Cells(rowNumber, 3).Value)), personalNumber, vbTextCompare) = 0 Then
            found = found + 1
            resultRow = rowNumber
        End If
    Next rowNumber
    FindDsoPersonRow = (found = 1)
End Function

Private Function FindStaffPerson(ByVal ws As Worksheet, ByVal personalNumber As String, _
                                 ByRef resultRow As Long, ByRef rankText As String, _
                                 ByRef fioText As String, ByRef errors As Collection) As Boolean
    Dim personalColumn As Long
    Dim rankColumn As Long
    Dim fioColumn As Long
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim found As Long

    personalColumn = FindHeaderColumn(ws, "Личный номер", 2)
    rankColumn = FindHeaderColumn(ws, "Воинское звание", 3)
    fioColumn = FindHeaderColumn(ws, "Лицо", 4)
    lastRow = ws.Cells(ws.Rows.Count, personalColumn).End(xlUp).Row
    For rowNumber = 2 To lastRow
        If StrComp(Trim$(CellText(ws.Cells(rowNumber, personalColumn).Value)), personalNumber, vbTextCompare) = 0 Then
            found = found + 1
            resultRow = rowNumber
            rankText = Trim$(CellText(ws.Cells(rowNumber, rankColumn).Value))
            fioText = Trim$(CellText(ws.Cells(rowNumber, fioColumn).Value))
        End If
    Next rowNumber
    If found = 0 Then
        errors.Add "ERROR|field=staff_person|pn=" & CleanReportText(personalNumber) & "|message=" & _
            CleanReportText(t("attraction.list.error.staff_person", "Personal number was not found in Staff."))
        Exit Function
    End If
    If found > 1 Then
        errors.Add "ERROR|field=staff_person|pn=" & CleanReportText(personalNumber) & "|message=" & _
            CleanReportText(t("attraction.list.error.staff_duplicate", "Personal number is ambiguous in Staff."))
        Exit Function
    End If
    FindStaffPerson = True
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerText As String, ByVal fallbackColumn As Long) As Long
    Dim lastColumn As Long
    Dim columnNumber As Long
    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For columnNumber = lastColumn To 1 Step -1
        If StrComp(Trim$(CellText(ws.Cells(1, columnNumber).Value)), headerText, vbTextCompare) = 0 Then
            FindHeaderColumn = columnNumber
            Exit Function
        End If
    Next columnNumber
    FindHeaderColumn = fallbackColumn
End Function

Private Function LastExtraManualDateColumnInRow(ByVal ws As Worksheet, ByVal rowNumber As Long) As Long
    Dim lastColumn As Long
    Dim columnNumber As Long
    Dim cell As Range
    Dim parsedDate As Date

    lastColumn = ws.Cells(rowNumber, ws.Columns.Count).End(xlToLeft).Column
    If lastColumn <= DSO_LAST_PERIOD_COLUMN Then
        LastExtraManualDateColumnInRow = 0
        Exit Function
    End If
    For columnNumber = lastColumn To DSO_LAST_PERIOD_COLUMN + 1 Step -1
        Set cell = ws.Cells(rowNumber, columnNumber)
        If Not CBool(cell.HasFormula) Then
            If Len(CellText(cell.Value)) > 0 Then
                If TryParseAttractionDate(cell.Value, parsedDate) Then
                    Debug.Print "[FIX:ATTRACTION] dso_bounds candidate|row=" & CStr(rowNumber) & "|column=" & CStr(columnNumber) & "|manual_date=true"
                    LastExtraManualDateColumnInRow = columnNumber
                    Exit Function
                End If
            End If
        End If
    Next columnNumber
    Debug.Print "[FIX:ATTRACTION] dso_bounds scan|row=" & CStr(rowNumber) & "|helper_text_and_formulas_ignored=true|manual_date_column=0"
    LastExtraManualDateColumnInRow = 0
End Function

Private Function TryParseAttractionDate(ByVal rawValue As Variant, ByRef resultDate As Date) As Boolean
    Dim serialValue As Double
    Dim textValue As String
    Dim parts() As String
    Dim dayNumber As Long
    Dim monthNumber As Long
    Dim yearNumber As Long
    Dim candidate As Date

    On Error GoTo Failed
    resultDate = 0
    If IsEmpty(rawValue) Or IsNull(rawValue) Then Exit Function
    If VarType(rawValue) = vbDate Then
        resultDate = DateValue(CDate(rawValue))
        TryParseAttractionDate = (Year(resultDate) >= 2000 And Year(resultDate) <= 2100)
        Exit Function
    End If
    textValue = Trim$(CellText(rawValue))
    If Len(textValue) = 0 Then Exit Function
    If IsNumeric(rawValue) Then
        serialValue = CDbl(rawValue)
        If serialValue >= 1 And serialValue <= 100000 Then
            candidate = DateSerial(1899, 12, 30) + Fix(serialValue)
            If Year(candidate) >= 2000 And Year(candidate) <= 2100 Then
                resultDate = DateValue(candidate)
                TryParseAttractionDate = True
                Exit Function
            End If
        End If
    End If
    textValue = Replace$(Replace$(textValue, "/", "."), "-", ".")
    If InStr(1, textValue, ".", vbBinaryCompare) = 0 Then Exit Function
    parts = Split(textValue, ".")
    If UBound(parts) <> 2 Then Exit Function
    If Len(parts(0)) = 4 Then
        yearNumber = CLng(parts(0)): monthNumber = CLng(parts(1)): dayNumber = CLng(parts(2))
    Else
        dayNumber = CLng(parts(0)): monthNumber = CLng(parts(1)): yearNumber = CLng(parts(2))
        If yearNumber < 100 Then yearNumber = 2000 + yearNumber
    End If
    If yearNumber < 2000 Or yearNumber > 2100 Or monthNumber < 1 Or monthNumber > 12 Or dayNumber < 1 Or dayNumber > 31 Then Exit Function
    candidate = DateSerial(yearNumber, monthNumber, dayNumber)
    If Year(candidate) <> yearNumber Or Month(candidate) <> monthNumber Or Day(candidate) <> dayNumber Then Exit Function
    resultDate = candidate
    TryParseAttractionDate = True
    Exit Function
Failed:
    resultDate = 0
End Function

Private Function CountPersonDays(ByVal person As Object, ByVal months As Collection) As Long
    Dim monthData As Object
    Dim personMonths As Object
    Set personMonths = person("months")
    For Each monthData In months
        CountPersonDays = CountPersonDays + personMonths(CStr(monthData("key"))).Count
    Next monthData
End Function

Private Function BuildIntervals(ByVal daySet As Object, ByVal monthStart As Date, ByVal monthEnd As Date) As Collection
    Dim result As Collection
    Dim cursor As Date
    Dim interval As Object
    Dim startDate As Date
    Dim endDate As Date

    Set result = New Collection
    cursor = monthStart
    Do While cursor <= monthEnd
        If daySet.Exists(CStr(CLng(cursor))) Then
            startDate = cursor
            endDate = cursor
            Do While endDate < monthEnd And daySet.Exists(CStr(CLng(DateAdd("d", 1, endDate))))
                endDate = DateAdd("d", 1, endDate)
            Loop
            Set interval = CreateObject("Scripting.Dictionary")
            interval.CompareMode = vbTextCompare
            interval.Add "start", startDate
            interval.Add "end", endDate
            interval.Add "count", DateDiff("d", startDate, endDate) + 1
            result.Add interval
            cursor = DateAdd("d", 1, endDate)
        Else
            cursor = DateAdd("d", 1, cursor)
        End If
    Loop
    Set BuildIntervals = result
End Function

Private Function FormatIntervalsForReport(ByVal intervals As Collection) As String
    Dim interval As Object
    Dim result As String
    For Each interval In intervals
        If Len(result) > 0 Then result = result & ","
        If interval("start") = interval("end") Then
            result = result & Format$(interval("start"), "dd.mm.yyyy")
        Else
            result = result & Format$(interval("start"), "dd.mm.yyyy") & "-" & Format$(interval("end"), "dd.mm.yyyy")
        End If
    Next interval
    FormatIntervalsForReport = result
End Function

Private Function FormatIntervalsForWord(ByVal intervals As Collection) As String
    Dim interval As Object
    Dim result As String
    For Each interval In intervals
        If Len(result) > 0 Then result = result & vbCr
        If interval("start") = interval("end") Then
            result = result & Format$(interval("start"), "dd.mm")
        Else
            result = result & Format$(interval("start"), "dd.mm") & "-" & Format$(interval("end"), "dd.mm")
        End If
    Next interval
    FormatIntervalsForWord = result
End Function

Private Function BuildInvalidReport(ByVal errors As Collection, ByVal warnings As Collection) As String
    Dim result As String
    result = "INVALID|error_count=" & CStr(errors.Count) & "|warning_count=" & CStr(warnings.Count) & vbCrLf
    AppendCollectionLines result, errors
    AppendCollectionLines result, warnings
    BuildInvalidReport = result
End Function

Private Sub AppendCollectionLines(ByRef buffer As String, ByVal values As Collection)
    Dim valueItem As Variant
    For Each valueItem In values
        AppendLine buffer, CStr(valueItem)
    Next valueItem
End Sub

Private Sub AppendLine(ByRef buffer As String, ByVal lineText As String)
    buffer = buffer & lineText & vbCrLf
End Sub

Private Function JoinCollection(ByVal values As Collection, ByVal separator As String) As String
    Dim valueItem As Variant
    Dim result As String
    For Each valueItem In values
        If Len(result) > 0 Then result = result & separator
        result = result & CStr(valueItem)
    Next valueItem
    JoinCollection = result
End Function

Private Function CleanReportText(ByVal valueText As String) As String
    valueText = Replace$(valueText, vbCr, " ")
    valueText = Replace$(valueText, vbLf, " ")
    valueText = Replace$(valueText, "|", "/")
    CleanReportText = Trim$(valueText)
End Function

Private Function CellText(ByVal value As Variant) As String
    On Error GoTo Failed
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    CellText = Trim$(CStr(value))
    Exit Function
Failed:
    CellText = vbNullString
End Function

Private Function ResolveAttractionTemplatePath() As String
    Dim candidate As String
    Dim candidates As Collection
    Dim item As Variant

    Set candidates = New Collection
    If Len(Trim$(AttractionListTemplateOverride)) > 0 Then
        If Len(Dir$(AttractionListTemplateOverride)) > 0 Then
            ResolveAttractionTemplatePath = AttractionListTemplateOverride
        End If
        Exit Function
    End If
    candidates.Add ThisWorkbook.Path & "\ОбразцыДокументов\Список 2.docx"
    candidates.Add ThisWorkbook.Path & "\Список 2.docx"
    candidates.Add ThisWorkbook.Path & "\Шаблон_Список_привлечения.docx"
    For Each item In candidates
        candidate = CStr(item)
        If Len(Dir$(candidate)) > 0 Then
            ResolveAttractionTemplatePath = candidate
            Exit Function
        End If
    Next item
End Function

Private Function BuildAttractionOutputPath(ByVal outputFolder As String, ByVal monthSpec As String) As String
    Dim safeSpec As String
    Dim basePath As String
    Dim candidate As String
    Dim suffix As Long
    safeSpec = Replace$(Replace$(Trim$(monthSpec), "/", "_"), " ", "")
    basePath = outputFolder & "\AttractionList_" & safeSpec & "_" & Format$(Now, "yyyymmdd_hhnnss")
    candidate = basePath & ".docx"
    suffix = 1
    Do While Len(Dir$(candidate)) > 0
        candidate = basePath & "_" & CStr(suffix) & ".docx"
        suffix = suffix + 1
    Loop
    BuildAttractionOutputPath = candidate
End Function

Private Sub RenderAttractionDocument(ByVal wordDoc As Object, ByVal people As Collection, _
                                     ByVal months As Collection, ByVal periodCaption As String)
    Dim wordTable As Object
    Dim monthData As Object
    Dim person As Object
    Dim personMonths As Object
    Dim daySet As Object
    Dim intervals As Collection
    Dim firstBlock As Boolean
    Dim useExistingPersonRow As Boolean
    Dim personNo As Long
    Dim firstPerson As Boolean
    Dim prototypeUnit As Object
    Dim prototypeMonth As Object
    Dim prototypePerson As Object
    Dim insertionAnchor As Object
    Dim unitText As String
    Dim outputPerson As Object
    Dim lastOutputRow As Long

    If wordDoc.Tables.Count < 1 Then Err.Raise vbObjectError + 1310, , _
        t("attraction.list.error.table", "The approved template does not contain the expected table.")
    Set wordTable = wordDoc.Tables.Item(1)
    If wordTable.Rows.Count < 5 Then Err.Raise vbObjectError + 1311, , _
        t("attraction.list.error.rows", "The approved template has an unexpected table layout.")
    If wordTable.Columns.Count < 7 Then Err.Raise vbObjectError + 1312, , _
        t("attraction.list.error.columns", "The approved template has an unexpected column layout.")

    Set prototypeUnit = wordTable.Rows.Item(3)
    Set prototypeMonth = wordTable.Rows.Item(4)
    Set prototypePerson = wordTable.Rows.Item(5)
    If prototypeUnit.Cells.Count <> 1 Or prototypeMonth.Cells.Count <> 1 Then Err.Raise vbObjectError + 1317, , _
        t("attraction.list.error.rows", "The approved template has an unexpected table layout.")
    If prototypePerson.Cells.Count < 7 Then Err.Raise vbObjectError + 1318, , _
        t("attraction.list.error.columns", "The approved template has an unexpected table layout.")
    unitText = WordCellText(prototypeUnit.Cells.Item(1))

    ' The approved file contains sample rows for two months. They are only
    ' formatting prototypes: real DSO data can contain more months and people.
    ' Keep the header and the first body prototypes. A normal blank row stays
    ' at the end as an insertion anchor so added rows keep seven columns even
    ' when the preceding output row is merged across the table.
    Do While wordTable.Rows.Count > 6
        wordTable.Rows.Item(wordTable.Rows.Count).Delete
    Loop
    If wordTable.Rows.Count < 6 Then
        Set insertionAnchor = wordTable.Rows.Add
    Else
        Set insertionAnchor = wordTable.Rows.Item(6)
    End If
    If insertionAnchor.Cells.Count < 7 Then
        insertionAnchor.Delete
        Set insertionAnchor = wordTable.Rows.Add
    End If
    ClearAttractionTableBody wordTable
    lastOutputRow = 4

    firstBlock = True
    For Each monthData In months
        personNo = 0
        For Each person In people
            Set personMonths = person("months")
            Set daySet = personMonths(CStr(monthData("key")))
            If daySet.Count > 0 Then personNo = personNo + 1
        Next person
        If personNo = 0 Then GoTo NextMonth

        personNo = 0
        If firstBlock Then
            useExistingPersonRow = True
            Set prototypeUnit = wordTable.Rows.Item(3)
            Set prototypeMonth = wordTable.Rows.Item(4)
            Set prototypePerson = wordTable.Rows.Item(5)
            SetCellText prototypeUnit.Cells.Item(1), unitText
            SetCellText prototypeMonth.Cells.Item(1), CStr(monthData("label"))
            lastOutputRow = 4
            firstBlock = False
        Else
            useExistingPersonRow = False
            Set prototypeUnit = AppendMergedOutputRow(wordTable, wordTable.Rows.Item(3), unitText, insertionAnchor)
            Set prototypeMonth = AppendMergedOutputRow(wordTable, wordTable.Rows.Item(4), CStr(monthData("label")), insertionAnchor)
            lastOutputRow = wordTable.Rows.Count
        End If

        firstPerson = True
        personNo = 0
        For Each person In people
            Set personMonths = person("months")
            Set daySet = personMonths(CStr(monthData("key")))
            If daySet.Count = 0 Then GoTo NextPersonInMonth
            personNo = personNo + 1
            Set intervals = BuildIntervals(daySet, monthData("start"), monthData("end"))
            If firstPerson And useExistingPersonRow Then
                Set outputPerson = prototypePerson
                lastOutputRow = 5
                firstPerson = False
            Else
                Set outputPerson = AppendPersonOutputRow(wordTable, wordTable.Rows.Item(5), insertionAnchor)
                lastOutputRow = wordTable.Rows.Count
                firstPerson = False
            End If
            WritePersonRow outputPerson, person, personNo, intervals, daySet.Count
NextPersonInMonth:
        Next person
NextMonth:
    Next monthData

    If firstBlock Then Err.Raise vbObjectError + 1313, , _
        t("attraction.list.error.no_output_days", "There are no attraction days to put into the document.")
    insertionAnchor.Delete
    lastOutputRow = wordTable.Rows.Count
    TrimAttractionTableRows wordTable, lastOutputRow
    If Not ReplaceAttractionPeriodParagraph(wordDoc, periodCaption) Then Err.Raise vbObjectError + 1314, , _
        t("attraction.list.error.period_paragraph", "The period paragraph was not found in the approved template.")
End Sub

Private Sub ClearAttractionTableBody(ByVal wordTable As Object)
    Dim rowNumber As Long
    Dim cellNumber As Long
    Dim currentRow As Object

    For rowNumber = 3 To wordTable.Rows.Count
        Set currentRow = wordTable.Rows.Item(rowNumber)
        For cellNumber = 1 To currentRow.Cells.Count
            SetCellText currentRow.Cells.Item(cellNumber), vbNullString
        Next cellNumber
    Next rowNumber
End Sub

Private Sub TrimAttractionTableRows(ByVal wordTable As Object, ByVal lastOutputRow As Long)
    Do While wordTable.Rows.Count > lastOutputRow
        wordTable.Rows.Item(wordTable.Rows.Count).Delete
    Loop
End Sub

Private Function PrepareMergedOutputRow(ByVal wordTable As Object, ByVal rowNumber As Long, _
                                        ByVal sourceRow As Object, ByVal textValue As String) As Object
    Dim targetRow As Object
    If rowNumber > wordTable.Rows.Count Then Err.Raise vbObjectError + 1315, , _
        t("attraction.list.error.rows", "The approved template has an unexpected table layout.")
    Set targetRow = wordTable.Rows.Item(rowNumber)
    If targetRow.Cells.Count > 1 Then targetRow.Cells.Merge
    CopyCellFormattedText sourceRow.Cells.Item(1), targetRow.Cells.Item(1)
    SetCellText targetRow.Cells.Item(1), textValue
    Set PrepareMergedOutputRow = targetRow
End Function

Private Function PreparePersonOutputRow(ByVal wordTable As Object, ByVal rowNumber As Long, _
                                        ByVal sourceRow As Object) As Object
    Dim targetRow As Object
    Dim cellNumber As Long
    If rowNumber > wordTable.Rows.Count Then Err.Raise vbObjectError + 1315, , _
        t("attraction.list.error.rows", "The approved template has an unexpected table layout.")
    Set targetRow = wordTable.Rows.Item(rowNumber)
    If targetRow.Cells.Count < 7 Then Err.Raise vbObjectError + 1316, , _
        t("attraction.list.error.columns", "The approved template has an unexpected table layout.")
    For cellNumber = 1 To 7
        CopyCellFormattedText sourceRow.Cells.Item(cellNumber), targetRow.Cells.Item(cellNumber)
    Next cellNumber
    Set PreparePersonOutputRow = targetRow
End Function

Private Function AppendMergedOutputRow(ByVal wordTable As Object, ByVal sourceRow As Object, _
                                       ByVal textValue As String, ByVal beforeRow As Object) As Object
    Dim targetRow As Object

    Set targetRow = wordTable.Rows.Add(beforeRow)
    If targetRow.Cells.Count > 1 Then targetRow.Cells.Merge
    CopyCellFormattedText sourceRow.Cells.Item(1), targetRow.Cells.Item(1)
    SetCellText targetRow.Cells.Item(1), textValue
    Set AppendMergedOutputRow = targetRow
End Function

Private Function AppendPersonOutputRow(ByVal wordTable As Object, ByVal sourceRow As Object, _
                                       ByVal beforeRow As Object) As Object
    Dim targetRow As Object
    Dim cellNumber As Long

    Set targetRow = wordTable.Rows.Add(beforeRow)
    If targetRow.Cells.Count < 7 Then Err.Raise vbObjectError + 1319, , _
        t("attraction.list.error.columns", "The approved template has an unexpected table layout.")
    For cellNumber = 1 To 7
        CopyCellFormattedText sourceRow.Cells.Item(cellNumber), targetRow.Cells.Item(cellNumber)
    Next cellNumber
    Set AppendPersonOutputRow = targetRow
End Function

Private Function WordCellText(ByVal wordCell As Object) As String
    Dim valueText As String
    valueText = CStr(wordCell.Range.Text)
    valueText = Replace$(valueText, Chr$(13), vbNullString)
    valueText = Replace$(valueText, Chr$(7), vbNullString)
    WordCellText = Trim$(valueText)
End Function

Private Sub WritePersonRow(ByVal wordRow As Object, ByVal person As Object, ByVal personNo As Long, _
                           ByVal intervals As Collection, ByVal totalDays As Long)
    Dim taskText As String
    Dim wordCells(1 To 7) As Object
    Dim cellNumber As Long
    wordRow.AllowBreakAcrossPages = False
    For cellNumber = 1 To 7
        Set wordCells(cellNumber) = wordRow.Cells.Item(cellNumber)
    Next cellNumber
    taskText = t("attraction.list.task_phrase", mdlHelper.Ru(1042, 1099, 1087, 1086, 1083, 1085, 1077, 1085, 1080, 1077, 32, _
        1079, 1072, 1076, 1072, 1095, 32, 1057, 1042, 1054, 32, 1074, 32, 1087, 1091, 1085, 1082, 1090, 1077, 32, _
        1087, 1086, 1089, 1090, 1086, 1103, 1085, 1085, 1086, 1081, 32, 1076, 1080, 1089, 1083, 1086, 1082, 1072, 1094, 1080, 1080))
    SetCellText wordCells(1), CStr(personNo) & "."
    SetCellText wordCells(2), CStr(person("rank"))
    SetCellText wordCells(3), Replace$(CStr(person("fio")), " ", vbCr)
    SetCellText wordCells(4), CStr(person("pn"))
    SetCellText wordCells(5), taskText
    SetCellText wordCells(6), FormatIntervalsForWord(intervals)
    SetCellText wordCells(7), CStr(totalDays)
End Sub

Private Sub CopyCellFormattedText(ByVal sourceCell As Object, ByVal targetCell As Object)
    Dim sourceRange As Object
    Dim targetRange As Object
    Set sourceRange = sourceCell.Range.Duplicate
    If sourceRange.End > sourceRange.Start Then sourceRange.End = sourceRange.End - 1
    Set targetRange = targetCell.Range.Duplicate
    If targetRange.End > targetRange.Start Then targetRange.End = targetRange.End - 1
    targetRange.FormattedText = sourceRange.FormattedText
End Sub

Private Sub SetCellText(ByVal targetCell As Object, ByVal textValue As String)
    Dim targetRange As Object
    Set targetRange = targetCell.Range.Duplicate
    If targetRange.End > targetRange.Start Then targetRange.End = targetRange.End - 1
    targetRange.Text = textValue
End Sub

Private Function ReplaceAttractionPeriodParagraph(ByVal wordDoc As Object, ByVal periodCaption As String) As Boolean
    Dim paragraph As Object
    Dim paragraphText As String
    Dim targetRange As Object
    For Each paragraph In wordDoc.Paragraphs
        paragraphText = CStr(paragraph.Range.Text)
        If InStr(1, paragraphText, mdlHelper.Ru(1074, 32, 1087, 1077, 1088, 1080, 1086, 1076, 32, 1089, 32), vbTextCompare) > 0 Then
            Set targetRange = paragraph.Range.Duplicate
            If targetRange.End > targetRange.Start Then targetRange.End = targetRange.End - 1
            targetRange.Text = periodCaption
            ReplaceAttractionPeriodParagraph = True
            Exit Function
        End If
    Next paragraph
End Function

Private Sub RegisterAttractionDocument(ByVal outputPath As String, ByVal templatePath As String, _
                                       ByVal monthSpec As String, ByVal people As Collection)
    Dim ws As Worksheet
    Dim rowNumber As Long
    Dim lastColumn As Long
    Dim documentID As String
    Dim sourceReference As String
    Dim person As Object
    Dim rowList As String
    Dim sourceTypeText As String
    Dim templateName As String

    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets(REGISTRY_SHEET_NAME)
    EnsureRegistryColumn ws, "SourceType"
    EnsureRegistryColumn ws, "SourceReference"
    rowNumber = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If rowNumber < 2 Then rowNumber = 2
    documentID = "DSO-LIST-" & Format$(Now, "yyyymmddhhnnss") & "-" & Replace$(Format$(Timer, "0.000"), ".", "")
    For Each person In people
        If Len(rowList) > 0 Then rowList = rowList & ","
        rowList = rowList & CStr(person("dso_row"))
    Next person
    sourceTypeText = "DSO"
    sourceReference = "rows=" & rowList & ";months=" & CleanReportText(monthSpec) & ";pairs=1-24"
    templateName = mdlHelper.Ru(1057, 1087, 1080, 1089, 1086, 1082, 32, 50, 46, 100, 111, 99, 120)

    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "DocumentID")).Value = documentID
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "EventID")).Value = vbNullString
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "DocumentType")).Value = ATTRACTION_DOCUMENT_TYPE
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "DocumentNumber")).Value = vbNullString
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "DocumentDate")).Value = vbNullString
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "FilePath")).Value = outputPath
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "TemplateName")).Value = templateName
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "TemplateVersion")).Value = TEMPLATE_VERSION
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "FileHash")).Value = vbNullString
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "Status")).Value = ATTRACTION_DOCUMENT_STATUS
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "LastError")).Value = vbNullString
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "CreatedAt")).Value = Now
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "SourceType")).Value = sourceTypeText
    ws.Cells(rowNumber, RegistryHeaderColumn(ws, "SourceReference")).Value = sourceReference
    Exit Sub
Failed:
    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If rowNumber > 1 And lastColumn > 0 Then ws.Range(ws.Cells(rowNumber, 1), ws.Cells(rowNumber, lastColumn)).ClearContents
    Err.Raise vbObjectError + 1320, "RegisterAttractionDocument", Err.Description
End Sub

Private Sub EnsureRegistryColumn(ByVal ws As Worksheet, ByVal headerText As String)
    Dim columnNumber As Long
    columnNumber = RegistryHeaderColumn(ws, headerText)
    If columnNumber = 0 Then
        columnNumber = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column + 1
        ws.Cells(1, columnNumber).Value = headerText
    End If
End Sub

Private Function RegistryHeaderColumn(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim lastColumn As Long
    Dim columnNumber As Long
    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For columnNumber = 1 To lastColumn
        If StrComp(Trim$(CellText(ws.Cells(1, columnNumber).Value)), headerText, vbTextCompare) = 0 Then
            RegistryHeaderColumn = columnNumber
            Exit Function
        End If
    Next columnNumber
End Function
Private Function FormatAttractionErrorsForUser(ByVal rawErrorText As String) As String
    Dim normalizedText As String
    Dim lines() As String
    Dim nonEmptyLines As Collection
    Dim formattedLines As Collection
    Dim i As Long
    Dim lineText As String
    Dim formatted As String
    Dim maxItems As Long
    Dim totalCount As Long
    Dim outText As String
    Dim hasStructured As Boolean

    normalizedText = Replace$(rawErrorText, vbCrLf, vbLf)
    normalizedText = Replace$(normalizedText, vbCr, vbLf)
    lines = Split(normalizedText, vbLf)

    Set nonEmptyLines = New Collection
    For i = LBound(lines) To UBound(lines)
        lineText = Trim$(lines(i))
        If Len(lineText) > 0 Then
            nonEmptyLines.Add lineText
            If StrComp(Left$(lineText, 6), "ERROR|", vbTextCompare) = 0 Or _
               StrComp(Left$(lineText, 8), "WARNING|", vbTextCompare) = 0 Then
                hasStructured = True
            End If
        End If
    Next i

    If nonEmptyLines.Count = 0 Then
        FormatAttractionErrorsForUser = Trim$(rawErrorText)
        Exit Function
    End If

    If nonEmptyLines.Count = 1 And Not hasStructured Then
        FormatAttractionErrorsForUser = CStr(nonEmptyLines(1))
        Exit Function
    End If

    Set formattedLines = New Collection
    For i = 1 To nonEmptyLines.Count
        formatted = FormatSingleAttractionErrorLine(CStr(nonEmptyLines(i)))
        If Len(formatted) > 0 Then formattedLines.Add formatted
    Next i

    maxItems = 12
    totalCount = formattedLines.Count
    For i = 1 To totalCount
        If i > maxItems Then Exit For
        If Len(outText) > 0 Then outText = outText & vbCrLf
        outText = outText & ChrW$(8226) & " " & CStr(formattedLines(i))
    Next i

    If totalCount > maxItems Then
        outText = outText & vbCrLf & "... " & mdlHelper.Ru(1080, 32, 1077, 1097, 1105) & " " & CStr(totalCount - maxItems)
    End If

    FormatAttractionErrorsForUser = outText
End Function

Private Function FormatSingleAttractionErrorLine(ByVal rawLine As String) As String
    Dim isError As Boolean
    Dim isWarning As Boolean
    Dim parts() As String
    Dim kv() As String
    Dim i As Long
    Dim keyName As String
    Dim keyValue As String
    Dim msgText As String
    Dim pnText As String
    Dim rowText As String
    Dim pairText As String
    Dim colText As String
    Dim contextParts As String
    Dim prefixText As String

    isError = (StrComp(Left$(rawLine, 6), "ERROR|", vbTextCompare) = 0)
    isWarning = (StrComp(Left$(rawLine, 8), "WARNING|", vbTextCompare) = 0)
    If Not isError And Not isWarning Then
        FormatSingleAttractionErrorLine = rawLine
        Exit Function
    End If

    parts = Split(rawLine, "|")
    For i = LBound(parts) + 1 To UBound(parts)
        If InStr(1, parts(i), "=", vbBinaryCompare) > 0 Then
            kv = Split(parts(i), "=", 2)
            keyName = LCase$(Trim$(kv(0)))
            keyValue = Trim$(kv(1))
            Select Case keyName
                Case "message"
                    msgText = keyValue
                Case "pn"
                    pnText = keyValue
                Case "row"
                    rowText = keyValue
                Case "pair"
                    pairText = keyValue
                Case "column"
                    colText = keyValue
            End Select
        End If
    Next i

    If Len(msgText) = 0 Then
        FormatSingleAttractionErrorLine = rawLine
        Exit Function
    End If

    If Len(pnText) > 0 Then AppendContextPart contextParts, mdlHelper.Ru(1083, 1080, 1095, 1085, 1099, 1081, 32, 8470) & " " & pnText
    If Len(rowText) > 0 Then AppendContextPart contextParts, mdlHelper.Ru(1089, 1090, 1088, 1086, 1082, 1072) & " " & rowText
    If Len(pairText) > 0 Then AppendContextPart contextParts, mdlHelper.Ru(1087, 1072, 1088, 1072) & " " & pairText
    If Len(colText) > 0 Then AppendContextPart contextParts, mdlHelper.Ru(1089, 1090, 1086, 1083, 1073, 1077, 1094) & " " & colText

    If isWarning Then
        prefixText = "[" & mdlHelper.Ru(1055, 1088, 1077, 1076, 1091, 1087, 1088, 1077, 1078, 1076, 1077, 1085, 1080, 1077) & "] "
    End If

    If Len(contextParts) > 0 Then
        FormatSingleAttractionErrorLine = prefixText & msgText & " (" & contextParts & ")"
    Else
        FormatSingleAttractionErrorLine = prefixText & msgText
    End If
End Function

Private Sub AppendContextPart(ByRef target As String, ByVal partText As String)
    If Len(Trim$(partText)) = 0 Then Exit Sub
    If Len(target) > 0 Then target = target & ", "
    target = target & partText
End Sub
