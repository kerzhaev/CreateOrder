VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSearchFIO 
   Caption         =   "Поиск и периоды СВО"
   ClientHeight    =   8775.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13515
   OleObjectBlob   =   "frmSearchFIO.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSearchFIO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public selectedLichniyNomer As String

Private Const DSO_COL_NUM As Long = 1
Private Const DSO_COL_FIO As Long = 2
Private Const DSO_COL_LN As Long = 3
Private Const DSO_COL_BASIS As Long = 4
Private Const DSO_FIRST_PERIOD_COL As Long = 5     ' E
Private Const DSO_LAST_PERIOD_COL As Long = 52     ' AZ
Private Const DSO_MAX_PAIRS As Long = 24
Private Const LONG_PERIOD_WARNING_DAYS As Long = 120

Private mMonitorCenteredOnActivate As Boolean
Private mStaffCache() As String
Private mStaffCount As Long
Private mStaffLoaded As Boolean
Private mSuppressPeriodClick As Boolean
Private mHasPeriods As Boolean

Private Sub UserForm_Initialize()
    Me.caption = t("form.search_fio.title", "Search and SVO periods")
    lblSearch.caption = t("form.search_fio.label.search", "Search Staff sheet (FIO, personal number, rank)")
    lblResultsCols.caption = t("form.search_fio.label.results_columns", "Personal number | FIO | Rank | Position | Unit")
    lblPeriodCols.caption = t("form.search_fio.label.period_columns", "No. | Start | End | Days")
    Frame1.caption = t("form.search_fio.frame.person_card", "Service member card")
    Frame2.caption = t("form.search_fio.frame.current_periods", "Current DSO periods")
    Frame3.caption = t("form.search_fio.frame.periods_manage", "Period editor (E:AZ, max 24)")
    Label_PeriodStart.caption = t("form.search_fio.label.period_start", "Start")
    Label_PeriodEnd.caption = t("form.search_fio.label.period_end", "End")
    Label_Reason.caption = t("form.search_fio.label.reason_optional", "Basis for DSO sheet (optional)")
    lblPeriodHint.caption = t("form.search_fio.label.period_hint", "Select a period on the left to edit or delete.")
    btnSelect.caption = t("form.search_fio.button.add_to_dso", "Add to DSO")
    btnAddPeriod.caption = t("form.search_fio.button.add_short", "Add")
    btnEditPeriod.caption = t("form.search_fio.button.edit_short", "Edit")
    btnDeletePeriod.caption = t("form.search_fio.button.delete_short", "Delete")
    btnClose.caption = t("form.search_fio.button.close", "Close")
    btnClose.Cancel = True
    btnSelect.Default = False
    btnSelect.Enabled = False
    btnEditPeriod.Enabled = False
    btnDeletePeriod.Enabled = False
    btnAddPeriod.Enabled = (Len(Trim$(selectedLichniyNomer)) > 0)

    With lstResults
        .ColumnCount = 5
        .ColumnWidths = "64 pt;130 pt;66 pt;82 pt;36 pt"
    End With
    With lstPeriods
        .ColumnCount = 4
        .ColumnWidths = "30 pt;86 pt;86 pt;58 pt"
    End With

    ClearPassportCard
    CacheStaffRows
    PopulateReasonsDropdown
    lblStatus.caption = t("form.search_fio.status.ready", "Enter FIO or personal number, or select a period.")

    If Len(Trim$(selectedLichniyNomer)) > 0 Then
        FillByLichniyNomer
    End If
    mdlHelper.CenterUserFormOnMonitor Me
End Sub

Private Sub UserForm_Activate()
    If Not mMonitorCenteredOnActivate Then
        mMonitorCenteredOnActivate = True
        mdlHelper.CenterUserFormOnMonitor Me
    End If
End Sub

Public Sub FillByLichniyNomer()
    selectedLichniyNomer = Trim$(selectedLichniyNomer)
    If Len(selectedLichniyNomer) = 0 Then
        ClearPassportCard
        lstPeriods.Clear
        mHasPeriods = False
        btnAddPeriod.Enabled = False
        btnEditPeriod.Enabled = False
        btnDeletePeriod.Enabled = False
        Frame2.caption = t("form.search_fio.frame.current_periods", "Current DSO periods")
        Exit Sub
    End If
    If Not mStaffLoaded Then CacheStaffRows
    ShowPassportData selectedLichniyNomer
    LoadPeriodsForLichniy selectedLichniyNomer
    btnAddPeriod.Enabled = True
End Sub

Private Sub ClearPassportCard()
    lblFIO.caption = t("form.search_fio.label.not_selected", "Service member not selected")
    lblLN.caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & "-"
    lblZvanie.caption = t("form.search_fio.label.rank_prefix", "Rank: ") & "-"
    lblDolzhnost.caption = t("form.search_fio.label.position_prefix", "Position: ") & "-"
    lblChast.caption = t("form.search_fio.label.unit_prefix", "Unit: ") & "-"
End Sub

Private Sub CacheStaffRows()
    Dim wsStaff As Worksheet
    Dim lastRow As Long, lastCol As Long, r As Long
    Dim dataArr As Variant
    Dim lnText As String, fioText As String, rankText As String
    Dim posText As String, unitText As String

    On Error GoTo Failed
    mdlHelper.EnsureStaffColumnsInitialized
    Set wsStaff = mdlHelper.GetStaffWorksheet()
    If wsStaff Is Nothing Then Exit Sub
    If mdlHelper.colLichniyNomer_Global <= 0 Or mdlHelper.colFIO_Global <= 0 Then Exit Sub

    lastRow = wsStaff.Cells(wsStaff.rows.count, mdlHelper.colLichniyNomer_Global).End(xlUp).Row
    mStaffCount = 0
    If lastRow < 2 Then
        mStaffLoaded = True
        Exit Sub
    End If

    lastCol = mdlHelper.colLichniyNomer_Global
    If mdlHelper.colFIO_Global > lastCol Then lastCol = mdlHelper.colFIO_Global
    If mdlHelper.colZvanie_Global > lastCol Then lastCol = mdlHelper.colZvanie_Global
    If mdlHelper.colDolzhnost_Global > lastCol Then lastCol = mdlHelper.colDolzhnost_Global
    If mdlHelper.colVoinskayaChast_Global > lastCol Then lastCol = mdlHelper.colVoinskayaChast_Global

    dataArr = wsStaff.Range(wsStaff.Cells(2, 1), wsStaff.Cells(lastRow, lastCol)).Value2
    ReDim mStaffCache(1 To UBound(dataArr, 1), 0 To 5)
    For r = 1 To UBound(dataArr, 1)
        lnText = SafeArrayText(dataArr(r, mdlHelper.colLichniyNomer_Global))
        fioText = SafeArrayText(dataArr(r, mdlHelper.colFIO_Global))
        If Len(lnText) > 0 Or Len(fioText) > 0 Then
            rankText = vbNullString
            posText = vbNullString
            unitText = vbNullString
            If mdlHelper.colZvanie_Global > 0 Then rankText = SafeArrayText(dataArr(r, mdlHelper.colZvanie_Global))
            If mdlHelper.colDolzhnost_Global > 0 Then posText = SafeArrayText(dataArr(r, mdlHelper.colDolzhnost_Global))
            If mdlHelper.colVoinskayaChast_Global > 0 Then unitText = SafeArrayText(dataArr(r, mdlHelper.colVoinskayaChast_Global))
            mStaffCount = mStaffCount + 1
            mStaffCache(mStaffCount, 0) = lnText
            mStaffCache(mStaffCount, 1) = fioText
            mStaffCache(mStaffCount, 2) = rankText
            mStaffCache(mStaffCount, 3) = posText
            mStaffCache(mStaffCount, 4) = unitText
            mStaffCache(mStaffCount, 5) = LCase$(lnText & " " & fioText & " " & rankText & " " & posText & " " & unitText)
        End If
    Next r
    mStaffLoaded = True
    Exit Sub
Failed:
    mStaffLoaded = False
    mStaffCount = 0
    lblStatus.caption = Err.description
End Sub

Private Sub txtSearch_Change()
    Dim query As String
    Dim i As Long, idx As Long, foundCount As Long

    On Error GoTo Failed
    If Not mStaffLoaded Then CacheStaffRows
    query = LCase$(Trim$(txtSearch.text))
    lstResults.Clear
    btnSelect.Enabled = False

    If Len(query) = 0 Then
        lblStatus.caption = t("form.search_fio.status.ready", "Enter FIO or personal number, or select a period.")
        Exit Sub
    End If
    If Len(query) < 2 And Not IsNumeric(query) Then
        lblStatus.caption = t("common.status_enter_min_chars", "Enter at least 2 characters...")
        Exit Sub
    End If

    For i = 1 To mStaffCount
        If InStr(1, mStaffCache(i, 5), query, vbTextCompare) > 0 Then
            lstResults.AddItem mStaffCache(i, 0)
            idx = lstResults.ListCount - 1
            lstResults.List(idx, 1) = mStaffCache(i, 1)
            lstResults.List(idx, 2) = mStaffCache(i, 2)
            lstResults.List(idx, 3) = mStaffCache(i, 3)
            lstResults.List(idx, 4) = mStaffCache(i, 4)
            foundCount = foundCount + 1
        End If
    Next i

    If foundCount = 0 Then
        lblStatus.caption = t("common.status_none", "No matches found.")
    Else
        lblStatus.caption = tf("common.status_found", "Found: {count}", "{count}", CStr(foundCount))
    End If
    Exit Sub
Failed:
    lblStatus.caption = Err.description
End Sub

Private Sub lstResults_Click()
    Dim ln As String
    Dim dsoRow As Long
    Dim wsDSO As Worksheet

    On Error GoTo Failed
    If lstResults.ListCount = 0 Or lstResults.listIndex = -1 Then
        btnSelect.Enabled = False
        Exit Sub
    End If

    btnSelect.Enabled = True
    ln = Trim$(CStr(lstResults.List(lstResults.listIndex, 0)))
    selectedLichniyNomer = ln
    ShowPassportData ln
    LoadPeriodsForLichniy ln
    btnAddPeriod.Enabled = (Len(ln) > 0)

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If Not wsDSO Is Nothing Then
        dsoRow = FindDsoRowByLN(wsDSO, ln)
        If dsoRow > 0 Then NavigateToDSORow wsDSO, dsoRow
    End If
    lblStatus.caption = tf("form.search_fio.status.selected", "Selected: {fio}", "{fio}", CStr(lstResults.List(lstResults.listIndex, 1)))
    Exit Sub
Failed:
    lblStatus.caption = Err.description
End Sub

Private Sub txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDown Then
        If lstResults.ListCount > 0 Then
            lstResults.SetFocus
            If lstResults.listIndex = -1 Then lstResults.listIndex = 0
        End If
        KeyCode = 0
    ElseIf KeyCode = vbKeyReturn Then
        If lstResults.ListCount = 1 Then
            lstResults.listIndex = 0
            lstResults_Click
            txtPeriodStart.SetFocus
        ElseIf lstResults.ListCount > 1 Then
            lstResults.SetFocus
            lstResults.listIndex = 0
        End If
        KeyCode = 0
    End If
End Sub

Private Sub lstResults_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        If lstResults.listIndex > -1 Then
            lstResults_Click
            txtPeriodStart.SetFocus
        End If
        KeyCode = 0
    End If
End Sub

Private Sub lstResults_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    AddSearchResultToDSO_LastRow
End Sub

Private Sub btnSelect_Click()
    AddSearchResultToDSO_LastRow
End Sub

Private Sub AddSearchResultToDSO_LastRow()
    Dim wsDSO As Worksheet
    Dim lnVal As String, fioVal As String
    Dim existingRow As Long, targetRow As Long

    On Error GoTo Failed
    If lstResults.ListCount = 0 Or lstResults.listIndex = -1 Then Exit Sub
    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub

    lnVal = Trim$(CStr(lstResults.List(lstResults.listIndex, 0)))
    fioVal = Trim$(CStr(lstResults.List(lstResults.listIndex, 1)))
    If Len(lnVal) = 0 Then Exit Sub

    existingRow = FindDsoRowByLN(wsDSO, lnVal)
    If existingRow > 0 Then
        selectedLichniyNomer = lnVal
        NavigateToDSORow wsDSO, existingRow
        ShowPassportData lnVal
        LoadPeriodsForLichniy lnVal
        btnAddPeriod.Enabled = True
        lblStatus.caption = tf("form.search_fio.message.employee_exists", "Employee already exists in DSO (row {row}).", "{row}", CStr(existingRow))
        txtPeriodStart.SetFocus
        Exit Sub
    End If

    targetRow = LastDsoRow(wsDSO) + 1
    wsDSO.Cells(targetRow, DSO_COL_NUM).Value2 = targetRow - 1
    wsDSO.Cells(targetRow, DSO_COL_FIO).Value2 = fioVal
    wsDSO.Cells(targetRow, DSO_COL_LN).NumberFormat = "@"
    wsDSO.Cells(targetRow, DSO_COL_LN).Value2 = lnVal
    wsDSO.Cells(targetRow, DSO_COL_BASIS).Value2 = Trim$(cmbReason.text)

    selectedLichniyNomer = lnVal
    NavigateToDSORow wsDSO, targetRow
    ShowPassportData lnVal
    LoadPeriodsForLichniy lnVal
    btnAddPeriod.Enabled = True
    lblStatus.caption = tf("form.search_fio.message.employee_added", "Employee added to row {row}.", "{row}", CStr(targetRow))
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    MsgBox Err.description, vbCritical, t("common.error", "Error")
End Sub

Private Sub ShowPassportData(ByVal lichniyNomer As String)
    Dim i As Long
    Dim lnTarget As String
    Dim wsDSO As Worksheet
    Dim dsoRow As Long

    lnTarget = Trim$(lichniyNomer)
    If Len(lnTarget) = 0 Then
        ClearPassportCard
        Exit Sub
    End If

    For i = 1 To mStaffCount
        If StrComp(mStaffCache(i, 0), lnTarget, vbTextCompare) = 0 Then
            lblFIO.caption = mStaffCache(i, 1)
            lblLN.caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & mStaffCache(i, 0)
            lblZvanie.caption = t("form.search_fio.label.rank_prefix", "Rank: ") & IIf(Len(mStaffCache(i, 2)) > 0, mStaffCache(i, 2), "-")
            lblDolzhnost.caption = t("form.search_fio.label.position_prefix", "Position: ") & IIf(Len(mStaffCache(i, 3)) > 0, mStaffCache(i, 3), "-")
            lblChast.caption = t("form.search_fio.label.unit_prefix", "Unit: ") & IIf(Len(mStaffCache(i, 4)) > 0, mStaffCache(i, 4), "-")
            Exit Sub
        End If
    Next i

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If Not wsDSO Is Nothing Then
        dsoRow = FindDsoRowByLN(wsDSO, lnTarget)
        If dsoRow > 0 Then
            lblFIO.caption = SafeCellText(wsDSO.Cells(dsoRow, DSO_COL_FIO))
            lblLN.caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & lnTarget
            lblZvanie.caption = t("form.search_fio.label.rank_prefix", "Rank: ") & "-"
            lblDolzhnost.caption = t("form.search_fio.label.position_prefix", "Position: ") & "-"
            lblChast.caption = t("form.search_fio.label.unit_prefix", "Unit: ") & "-"
            Exit Sub
        End If
    End If

    lblFIO.caption = t("form.search_fio.label.fio_missing", "FIO: not found on Staff sheet")
    lblLN.caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & lnTarget
    lblZvanie.caption = t("form.search_fio.label.rank_prefix", "Rank: ") & "-"
    lblDolzhnost.caption = t("form.search_fio.label.position_prefix", "Position: ") & "-"
    lblChast.caption = t("form.search_fio.label.unit_prefix", "Unit: ") & "-"
End Sub

Private Sub LoadPeriodsForLichniy(ByVal lichniyNomer As String)
    Dim wsDSO As Worksheet
    Dim dsoRow As Long, col As Long
    Dim periodCounter As Long, totalDays As Long, pairDays As Long
    Dim rowIdx As Long
    Dim dStart As Date, dEnd As Date
    Dim sStart As String, sEnd As String
    Dim captionText As String

    On Error GoTo Failed
    mSuppressPeriodClick = True
    lstPeriods.Clear
    mHasPeriods = False
    btnEditPeriod.Enabled = False
    btnDeletePeriod.Enabled = False

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then GoTo Done

    dsoRow = FindDsoRowByLN(wsDSO, lichniyNomer)
    If dsoRow = 0 Then
        cmbReason.text = vbNullString
        lstPeriods.AddItem t("form.search_fio.status.no_periods", "No saved periods")
        GoTo Done
    End If

    cmbReason.text = SafeCellText(wsDSO.Cells(dsoRow, DSO_COL_BASIS))
    For col = DSO_FIRST_PERIOD_COL To DSO_LAST_PERIOD_COL Step 2
        sStart = SafeCellText(wsDSO.Cells(dsoRow, col))
        sEnd = SafeCellText(wsDSO.Cells(dsoRow, col + 1))
        If Len(sStart) > 0 Or Len(sEnd) > 0 Then
            periodCounter = periodCounter + 1
            dStart = mdlHelper.ParseDateSafe(wsDSO.Cells(dsoRow, col).Value2)
            dEnd = mdlHelper.ParseDateSafe(wsDSO.Cells(dsoRow, col + 1).Value2)
            rowIdx = lstPeriods.ListCount
            lstPeriods.AddItem CStr(periodCounter)
            If dStart > 0 Then
                lstPeriods.List(rowIdx, 1) = Format$(dStart, "dd.mm.yyyy")
            Else
                lstPeriods.List(rowIdx, 1) = sStart
            End If
            If dEnd > 0 Then
                lstPeriods.List(rowIdx, 2) = Format$(dEnd, "dd.mm.yyyy")
            Else
                lstPeriods.List(rowIdx, 2) = sEnd
            End If
            If dStart > 0 And dEnd >= dStart Then
                pairDays = DateDiff("d", dStart, dEnd) + 1
                totalDays = totalDays + pairDays
                lstPeriods.List(rowIdx, 3) = CStr(pairDays)
            Else
                lstPeriods.List(rowIdx, 3) = "?"
            End If
        End If
    Next col

    If periodCounter = 0 Then
        lstPeriods.AddItem t("form.search_fio.status.no_periods", "No saved periods")
    Else
        mHasPeriods = True
    End If

Done:
    captionText = t("form.search_fio.frame.periods_count", "Current DSO periods ({count} of 24, total {days} d.)")
    captionText = Replace$(captionText, "{count}", CStr(periodCounter))
    captionText = Replace$(captionText, "{days}", CStr(totalDays))
    Frame2.caption = captionText
    mSuppressPeriodClick = False
    Exit Sub
Failed:
    mSuppressPeriodClick = False
    lblStatus.caption = Err.description
End Sub

Private Sub lstPeriods_Click()
    Dim idx As Long
    If mSuppressPeriodClick Then Exit Sub
    idx = lstPeriods.listIndex
    If idx < 0 Or Not mHasPeriods Then
        btnEditPeriod.Enabled = False
        btnDeletePeriod.Enabled = False
        Exit Sub
    End If
    If Not IsNumeric(lstPeriods.List(idx, 0)) Then
        btnEditPeriod.Enabled = False
        btnDeletePeriod.Enabled = False
        Exit Sub
    End If
    txtPeriodStart.text = CStr(lstPeriods.List(idx, 1))
    txtPeriodEnd.text = CStr(lstPeriods.List(idx, 2))
    btnEditPeriod.Enabled = True
    btnDeletePeriod.Enabled = True
End Sub

Private Sub PopulateReasonsDropdown()
    Dim wsDSO As Worksheet
    Dim lastRow As Long, i As Long
    Dim dict As Object
    Dim val As String
    Dim k As Variant

    On Error Resume Next
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub
    lastRow = wsDSO.Cells(wsDSO.rows.count, DSO_COL_BASIS).End(xlUp).Row
    cmbReason.Clear
    For i = 2 To lastRow
        val = SafeCellText(wsDSO.Cells(i, DSO_COL_BASIS))
        If Len(val) > 0 Then
            If Not dict.exists(val) Then dict.Add val, True
        End If
    Next i
    For Each k In dict.keys
        cmbReason.AddItem CStr(k)
    Next k
    On Error GoTo 0
End Sub

Private Sub btnAddPeriod_Click()
    Dim wsDSO As Worksheet
    Dim rowNum As Long, freeCol As Long
    Dim dStart As Date, dEnd As Date
    Dim prevEvents As Boolean
    Dim basisText As String

    On Error GoTo Failed
    If Len(Trim$(selectedLichniyNomer)) = 0 Then
        MsgBox t("form.search_fio.message.employee_not_selected", "Employee is not selected."), vbExclamation, t("common.attention", "Attention")
        Exit Sub
    End If
    If Len(Trim$(txtPeriodStart.text)) = 0 Or Len(Trim$(txtPeriodEnd.text)) = 0 Then
        MsgBox t("form.search_fio.message.dates_required", "Fill in start and end dates."), vbExclamation, t("common.attention", "Attention")
        Exit Sub
    End If
    If Not ConfirmPeriodEntry(dStart, dEnd) Then Exit Sub

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub
    rowNum = FindDsoRowByLN(wsDSO, selectedLichniyNomer)
    If rowNum = 0 Then
        MsgBox t("form.search_fio.message.employee_not_found_in_dso", "Employee was not found in DSO. Add them first."), vbExclamation, t("common.attention", "Attention")
        Exit Sub
    End If

    freeCol = FindFirstEmptyPeriodCol(wsDSO, rowNum)
    If freeCol = 0 Then
        MsgBox t("form.search_fio.message.limit_24", "Limit of 24 periods reached on DSO sheet (E:AZ)."), vbExclamation, t("common.attention", "Attention")
        Exit Sub
    End If

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    wsDSO.Cells(rowNum, freeCol).value = CDate(dStart)
    wsDSO.Cells(rowNum, freeCol + 1).value = CDate(dEnd)
    wsDSO.Range(wsDSO.Cells(rowNum, freeCol), wsDSO.Cells(rowNum, freeCol + 1)).NumberFormat = "dd.mm.yyyy"
    basisText = Trim$(cmbReason.text)
    If Len(basisText) > 0 Then
        wsDSO.Cells(rowNum, DSO_COL_BASIS).Value2 = basisText
    End If
    Application.EnableEvents = prevEvents

    PopulateReasonsDropdown
    LoadPeriodsForLichniy selectedLichniyNomer
    NavigateToDSORow wsDSO, rowNum
    txtPeriodStart.text = vbNullString
    txtPeriodEnd.text = vbNullString
    lblStatus.caption = t("form.search_fio.status.period_added", "Period added.")
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    MsgBox Err.description, vbCritical, t("common.error", "Error")
End Sub

Private Sub btnEditPeriod_Click()
    Dim wsDSO As Worksheet
    Dim rowNum As Long, periodNum As Long, colIndex As Long
    Dim dStart As Date, dEnd As Date
    Dim prevEvents As Boolean

    On Error GoTo Failed
    If Len(Trim$(selectedLichniyNomer)) = 0 Or lstPeriods.listIndex = -1 Or Not mHasPeriods Then Exit Sub
    If Not IsNumeric(lstPeriods.List(lstPeriods.listIndex, 0)) Then Exit Sub
    If Len(Trim$(txtPeriodStart.text)) = 0 Or Len(Trim$(txtPeriodEnd.text)) = 0 Then
        MsgBox t("form.search_fio.message.dates_required", "Fill in start and end dates."), vbExclamation, t("common.attention", "Attention")
        Exit Sub
    End If
    If Not ConfirmPeriodEntry(dStart, dEnd) Then Exit Sub

    periodNum = CLng(lstPeriods.List(lstPeriods.listIndex, 0))
    If periodNum < 1 Or periodNum > DSO_MAX_PAIRS Then Exit Sub
    colIndex = DSO_FIRST_PERIOD_COL + (periodNum - 1) * 2
    If colIndex + 1 > DSO_LAST_PERIOD_COL Then Exit Sub

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub
    rowNum = FindDsoRowByLN(wsDSO, selectedLichniyNomer)
    If rowNum = 0 Then Exit Sub

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    wsDSO.Cells(rowNum, colIndex).value = CDate(dStart)
    wsDSO.Cells(rowNum, colIndex + 1).value = CDate(dEnd)
    wsDSO.Range(wsDSO.Cells(rowNum, colIndex), wsDSO.Cells(rowNum, colIndex + 1)).NumberFormat = "dd.mm.yyyy"
    wsDSO.Cells(rowNum, DSO_COL_BASIS).Value2 = Trim$(cmbReason.text)
    Application.EnableEvents = prevEvents

    PopulateReasonsDropdown
    LoadPeriodsForLichniy selectedLichniyNomer
    NavigateToDSORow wsDSO, rowNum
    lblStatus.caption = t("form.search_fio.status.period_updated", "Period updated.")
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    MsgBox Err.description, vbCritical, t("common.error", "Error")
End Sub

Private Sub btnDeletePeriod_Click()
    Dim wsDSO As Worksheet
    Dim rowNum As Long, periodNum As Long, idx As Long
    Dim targetStart As String, targetEnd As String
    Dim promptText As String
    Dim prevEvents As Boolean

    On Error GoTo Failed
    idx = lstPeriods.listIndex
    If Len(Trim$(selectedLichniyNomer)) = 0 Or idx = -1 Or Not mHasPeriods Then Exit Sub
    If Not IsNumeric(lstPeriods.List(idx, 0)) Then Exit Sub

    periodNum = CLng(lstPeriods.List(idx, 0))
    targetStart = CStr(lstPeriods.List(idx, 1))
    targetEnd = CStr(lstPeriods.List(idx, 2))
    promptText = t("form.search_fio.message.confirm_delete", "Delete selected period ({start} - {end}) from DSO?")
    promptText = Replace$(promptText, "{start}", targetStart)
    promptText = Replace$(promptText, "{end}", targetEnd)
    If MsgBox(promptText, vbYesNo + vbQuestion, t("common.attention", "Attention")) <> vbYes Then Exit Sub

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub
    rowNum = FindDsoRowByLN(wsDSO, selectedLichniyNomer)
    If rowNum = 0 Then Exit Sub

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    DeleteAndCompactPeriodInAz wsDSO, rowNum, periodNum
    Application.EnableEvents = prevEvents

    LoadPeriodsForLichniy selectedLichniyNomer
    NavigateToDSORow wsDSO, rowNum
    txtPeriodStart.text = vbNullString
    txtPeriodEnd.text = vbNullString
    lblStatus.caption = t("form.search_fio.status.period_deleted", "Period deleted.")
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    MsgBox Err.description, vbCritical, t("common.error", "Error")
End Sub

Private Sub DeleteAndCompactPeriodInAz(ByVal wsDSO As Worksheet, ByVal rowNum As Long, ByVal deleteIndex As Long)
    Dim starts(1 To DSO_MAX_PAIRS) As Variant
    Dim ends(1 To DSO_MAX_PAIRS) As Variant
    Dim countKept As Long, p As Long, seen As Long, col As Long
    Dim sText As String, eText As String

    For col = DSO_FIRST_PERIOD_COL To DSO_LAST_PERIOD_COL Step 2
        sText = SafeCellText(wsDSO.Cells(rowNum, col))
        eText = SafeCellText(wsDSO.Cells(rowNum, col + 1))
        If Len(sText) > 0 Or Len(eText) > 0 Then
            seen = seen + 1
            If seen <> deleteIndex Then
                countKept = countKept + 1
                starts(countKept) = wsDSO.Cells(rowNum, col).value
                ends(countKept) = wsDSO.Cells(rowNum, col + 1).value
            End If
        End If
    Next col

    wsDSO.Range(wsDSO.Cells(rowNum, DSO_FIRST_PERIOD_COL), wsDSO.Cells(rowNum, DSO_LAST_PERIOD_COL)).ClearContents
    For p = 1 To countKept
        col = DSO_FIRST_PERIOD_COL + (p - 1) * 2
        wsDSO.Cells(rowNum, col).value = starts(p)
        wsDSO.Cells(rowNum, col + 1).value = ends(p)
        wsDSO.Range(wsDSO.Cells(rowNum, col), wsDSO.Cells(rowNum, col + 1)).NumberFormat = "dd.mm.yyyy"
    Next p
End Sub

Private Function FindFirstEmptyPeriodCol(ByVal wsDSO As Worksheet, ByVal rowNum As Long) As Long
    Dim col As Long
    For col = DSO_FIRST_PERIOD_COL To DSO_LAST_PERIOD_COL Step 2
        If Len(SafeCellText(wsDSO.Cells(rowNum, col))) = 0 And Len(SafeCellText(wsDSO.Cells(rowNum, col + 1))) = 0 Then
            FindFirstEmptyPeriodCol = col
            Exit Function
        End If
    Next col
End Function

Private Function FindDsoRowByLN(ByVal wsDSO As Worksheet, ByVal lnValue As String) As Long
    Dim lastRow As Long, r As Long
    Dim target As String
    target = Trim$(lnValue)
    If Len(target) = 0 Then Exit Function
    lastRow = LastDsoRow(wsDSO)
    For r = 2 To lastRow
        If StrComp(SafeCellText(wsDSO.Cells(r, DSO_COL_LN)), target, vbTextCompare) = 0 Then
            FindDsoRowByLN = r
            Exit Function
        End If
    Next r
End Function

Private Function LastDsoRow(ByVal wsDSO As Worksheet) As Long
    Dim r As Long
    r = wsDSO.Cells(wsDSO.rows.count, DSO_COL_LN).End(xlUp).Row
    If r < 2 Then r = 1
    LastDsoRow = r
End Function

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub NavigateToDSORow(ByVal wsDSO As Worksheet, ByVal rowNum As Long)
    On Error Resume Next
    Application.Goto wsDSO.Cells(rowNum, DSO_COL_FIO), True
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.ScrollColumn = 1
        If rowNum > 3 Then ActiveWindow.ScrollRow = rowNum - 2
    End If
    On Error GoTo 0
End Sub

Private Function ConfirmPeriodEntry(ByRef dStart As Date, ByRef dEnd As Date) As Boolean
    Dim dayCount As Long
    dStart = mdlHelper.ParseDateSafe(txtPeriodStart.text)
    dEnd = mdlHelper.ParseDateSafe(txtPeriodEnd.text)
    If dStart = 0 Or dEnd = 0 Then
        MsgBox t("form.search_fio.message.invalid_dates", "Check the entered dates."), vbExclamation, t("common.attention", "Attention")
        Exit Function
    End If
    If dEnd < dStart Then
        MsgBox t("form.search_fio.message.end_before_start", "End date cannot be earlier than start date."), vbExclamation, t("common.attention", "Attention")
        Exit Function
    End If
    dayCount = DateDiff("d", dStart, dEnd) + 1
    If dayCount > LONG_PERIOD_WARNING_DAYS Then
        If MsgBox(Replace$(t("form.search_fio.message.long_period_confirm", _
                     "The continuous period is {days} days. Check month and dates. Continue saving?"), _
                     "{days}", CStr(dayCount)), _
                  vbYesNo + vbExclamation, t("common.attention", "Attention")) <> vbYes Then
            Exit Function
        End If
    End If
    ConfirmPeriodEntry = True
End Function

Private Function SafeCellText(ByVal cell As Range) As String
    On Error GoTo Failed
    If cell Is Nothing Then Exit Function
    If isError(cell.Value2) Or IsEmpty(cell.Value2) Then Exit Function
    SafeCellText = Trim$(CStr(cell.Value2))
    Exit Function
Failed:
    SafeCellText = vbNullString
End Function

Private Function SafeArrayText(ByVal rawValue As Variant) As String
    On Error GoTo Failed
    If isError(rawValue) Or IsEmpty(rawValue) Then Exit Function
    SafeArrayText = Trim$(CStr(rawValue))
    Exit Function
Failed:
    SafeArrayText = vbNullString
End Function

