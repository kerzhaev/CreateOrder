[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$OutputDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) { $OutputDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }

function Set-UiFont {
    param([object]$Control, [double]$Size = 9, [bool]$Bold = $false, [int]$ForeColor = -1)
    try { $Control.Font.Name = 'Segoe UI' } catch {}
    try { $Control.Font.Size = $Size } catch {}
    try { $Control.Font.Bold = $Bold } catch {}
    if ($ForeColor -ge 0) {
        try { $Control.ForeColor = $ForeColor } catch {}
    }
}

function Add-Label {
    param([object]$Parent, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption, [double]$Size = 9, [bool]$Bold = $false, [int]$ForeColor = 0x37291F, [bool]$WordWrap = $false)
    $c = $Parent.Controls.Add('Forms.Label.1', $Name, $true)
    $c.Left = $Left; $c.Top = $Top; $c.Width = $Width; $c.Height = $Height
    $c.Caption = $Caption; $c.WordWrap = $WordWrap; $c.BackStyle = 0
    Set-UiFont $c $Size $Bold $ForeColor
    return $c
}

function Add-Button {
    param([object]$Parent, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption, [bool]$Bold = $false)
    $c = $Parent.Controls.Add('Forms.CommandButton.1', $Name, $true)
    $c.Left = $Left; $c.Top = $Top; $c.Width = $Width; $c.Height = $Height
    $c.Caption = $Caption
    Set-UiFont $c 9 $Bold
    return $c
}

function Add-TextBox {
    param([object]$Parent, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [double]$Size = 9)
    $c = $Parent.Controls.Add('Forms.TextBox.1', $Name, $true)
    $c.Left = $Left; $c.Top = $Top; $c.Width = $Width; $c.Height = $Height
    $c.MultiLine = $false; $c.WordWrap = $false; $c.EnterKeyBehavior = $false
    Set-UiFont $c $Size $false
    return $c
}

function Add-ListBox {
    param([object]$Parent, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [int]$ColumnCount)
    $c = $Parent.Controls.Add('Forms.ListBox.1', $Name, $true)
    $c.Left = $Left; $c.Top = $Top; $c.Width = $Width; $c.Height = $Height
    $c.ColumnCount = $ColumnCount; $c.IntegralHeight = $false
    Set-UiFont $c 9 $false
    return $c
}

function Add-Frame {
    param([object]$Parent, [string]$Name, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [string]$Caption)
    $c = $Parent.Controls.Add('Forms.Frame.1', $Name, $true)
    $c.Left = $Left; $c.Top = $Top; $c.Width = $Width; $c.Height = $Height
    $c.Caption = $Caption
    $c.BackColor = 0xFCFAF8
    $c.ForeColor = 0x784E1F # BGR for RGB(31,78,120)
    Set-UiFont $c 9 $true 0x784E1F
    return $c
}

if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw 'Excel is running. Close Excel before regenerating frmSearchFIO.'
}

$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedOutput = [IO.Path]::GetFullPath($OutputDirectory)
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$buildDir = Join-Path $projectRoot "Trash\search-fio-designer-$stamp"
$buildBook = Join-Path $buildDir 'CreateOrder.search-fio-build.xlsm'
New-Item -ItemType Directory -Path $buildDir -Force | Out-Null
Copy-Item -LiteralPath $resolvedWorkbook -Destination $buildBook -Force

$formCode = @'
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
    Me.Caption = t("form.search_fio.title", "Search and SVO periods")
    lblSearch.Caption = t("form.search_fio.label.search", "Search Staff sheet (FIO, personal number, rank)")
    lblResultsCols.Caption = t("form.search_fio.label.results_columns", "Personal number | FIO | Rank | Position | Unit")
    lblPeriodCols.Caption = t("form.search_fio.label.period_columns", "No. | Start | End | Days")
    Frame1.Caption = t("form.search_fio.frame.person_card", "Service member card")
    Frame2.Caption = t("form.search_fio.frame.current_periods", "Current DSO periods")
    Frame3.Caption = t("form.search_fio.frame.periods_manage", "Period editor (E:AZ, max 24)")
    Label_PeriodStart.Caption = t("form.search_fio.label.period_start", "Start")
    Label_PeriodEnd.Caption = t("form.search_fio.label.period_end", "End")
    Label_Reason.Caption = t("form.search_fio.label.reason_optional", "Basis for DSO sheet (optional)")
    lblPeriodHint.Caption = t("form.search_fio.label.period_hint", "Select a period on the left to edit or delete.")
    btnSelect.Caption = t("form.search_fio.button.add_to_dso", "Add to DSO")
    btnAddPeriod.Caption = t("form.search_fio.button.add_short", "Add")
    btnEditPeriod.Caption = t("form.search_fio.button.edit_short", "Edit")
    btnDeletePeriod.Caption = t("form.search_fio.button.delete_short", "Delete")
    btnClose.Caption = t("form.search_fio.button.close", "Close")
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
    lblStatus.Caption = t("form.search_fio.status.ready", "Enter FIO or personal number, or select a period.")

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
        Frame2.Caption = t("form.search_fio.frame.current_periods", "Current DSO periods")
        Exit Sub
    End If
    If Not mStaffLoaded Then CacheStaffRows
    ShowPassportData selectedLichniyNomer
    LoadPeriodsForLichniy selectedLichniyNomer
    btnAddPeriod.Enabled = True
End Sub

Private Sub ClearPassportCard()
    lblFIO.Caption = t("form.search_fio.label.not_selected", "Service member not selected")
    lblLN.Caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & "-"
    lblZvanie.Caption = t("form.search_fio.label.rank_prefix", "Rank: ") & "-"
    lblDolzhnost.Caption = t("form.search_fio.label.position_prefix", "Position: ") & "-"
    lblChast.Caption = t("form.search_fio.label.unit_prefix", "Unit: ") & "-"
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

    lastRow = wsStaff.Cells(wsStaff.Rows.Count, mdlHelper.colLichniyNomer_Global).End(xlUp).Row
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
    lblStatus.Caption = Err.Description
End Sub

Private Sub txtSearch_Change()
    Dim query As String
    Dim i As Long, idx As Long, foundCount As Long

    On Error GoTo Failed
    If Not mStaffLoaded Then CacheStaffRows
    query = LCase$(Trim$(txtSearch.Text))
    lstResults.Clear
    btnSelect.Enabled = False

    If Len(query) = 0 Then
        lblStatus.Caption = t("form.search_fio.status.ready", "Enter FIO or personal number, or select a period.")
        Exit Sub
    End If
    If Len(query) < 2 And Not IsNumeric(query) Then
        lblStatus.Caption = t("common.status_enter_min_chars", "Enter at least 2 characters...")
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
        lblStatus.Caption = t("common.status_none", "No matches found.")
    Else
        lblStatus.Caption = tf("common.status_found", "Found: {count}", "{count}", CStr(foundCount))
    End If
    Exit Sub
Failed:
    lblStatus.Caption = Err.Description
End Sub

Private Sub lstResults_Click()
    Dim ln As String
    Dim dsoRow As Long
    Dim wsDSO As Worksheet

    On Error GoTo Failed
    If lstResults.ListCount = 0 Or lstResults.ListIndex = -1 Then
        btnSelect.Enabled = False
        Exit Sub
    End If

    btnSelect.Enabled = True
    ln = Trim$(CStr(lstResults.List(lstResults.ListIndex, 0)))
    selectedLichniyNomer = ln
    ShowPassportData ln
    LoadPeriodsForLichniy ln
    btnAddPeriod.Enabled = (Len(ln) > 0)

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If Not wsDSO Is Nothing Then
        dsoRow = FindDsoRowByLN(wsDSO, ln)
        If dsoRow > 0 Then NavigateToDSORow wsDSO, dsoRow
    End If
    lblStatus.Caption = tf("form.search_fio.status.selected", "Selected: {fio}", "{fio}", CStr(lstResults.List(lstResults.ListIndex, 1)))
    Exit Sub
Failed:
    lblStatus.Caption = Err.Description
End Sub

Private Sub txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDown Then
        If lstResults.ListCount > 0 Then
            lstResults.SetFocus
            If lstResults.ListIndex = -1 Then lstResults.ListIndex = 0
        End If
        KeyCode = 0
    ElseIf KeyCode = vbKeyReturn Then
        If lstResults.ListCount = 1 Then
            lstResults.ListIndex = 0
            lstResults_Click
            txtPeriodStart.SetFocus
        ElseIf lstResults.ListCount > 1 Then
            lstResults.SetFocus
            lstResults.ListIndex = 0
        End If
        KeyCode = 0
    End If
End Sub

Private Sub lstResults_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        If lstResults.ListIndex > -1 Then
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
    If lstResults.ListCount = 0 Or lstResults.ListIndex = -1 Then Exit Sub
    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub

    lnVal = Trim$(CStr(lstResults.List(lstResults.ListIndex, 0)))
    fioVal = Trim$(CStr(lstResults.List(lstResults.ListIndex, 1)))
    If Len(lnVal) = 0 Then Exit Sub

    existingRow = FindDsoRowByLN(wsDSO, lnVal)
    If existingRow > 0 Then
        selectedLichniyNomer = lnVal
        NavigateToDSORow wsDSO, existingRow
        ShowPassportData lnVal
        LoadPeriodsForLichniy lnVal
        btnAddPeriod.Enabled = True
        lblStatus.Caption = tf("form.search_fio.message.employee_exists", "Employee already exists in DSO (row {row}).", "{row}", CStr(existingRow))
        txtPeriodStart.SetFocus
        Exit Sub
    End If

    targetRow = LastDsoRow(wsDSO) + 1
    wsDSO.Cells(targetRow, DSO_COL_NUM).Value2 = targetRow - 1
    wsDSO.Cells(targetRow, DSO_COL_FIO).Value2 = fioVal
    wsDSO.Cells(targetRow, DSO_COL_LN).NumberFormat = "@"
    wsDSO.Cells(targetRow, DSO_COL_LN).Value2 = lnVal
    wsDSO.Cells(targetRow, DSO_COL_BASIS).Value2 = Trim$(cmbReason.Text)

    selectedLichniyNomer = lnVal
    NavigateToDSORow wsDSO, targetRow
    ShowPassportData lnVal
    LoadPeriodsForLichniy lnVal
    btnAddPeriod.Enabled = True
    lblStatus.Caption = tf("form.search_fio.message.employee_added", "Employee added to row {row}.", "{row}", CStr(targetRow))
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    MsgBox Err.Description, vbCritical, t("common.error", "Error")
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
            lblFIO.Caption = mStaffCache(i, 1)
            lblLN.Caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & mStaffCache(i, 0)
            lblZvanie.Caption = t("form.search_fio.label.rank_prefix", "Rank: ") & IIf(Len(mStaffCache(i, 2)) > 0, mStaffCache(i, 2), "-")
            lblDolzhnost.Caption = t("form.search_fio.label.position_prefix", "Position: ") & IIf(Len(mStaffCache(i, 3)) > 0, mStaffCache(i, 3), "-")
            lblChast.Caption = t("form.search_fio.label.unit_prefix", "Unit: ") & IIf(Len(mStaffCache(i, 4)) > 0, mStaffCache(i, 4), "-")
            Exit Sub
        End If
    Next i

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If Not wsDSO Is Nothing Then
        dsoRow = FindDsoRowByLN(wsDSO, lnTarget)
        If dsoRow > 0 Then
            lblFIO.Caption = SafeCellText(wsDSO.Cells(dsoRow, DSO_COL_FIO))
            lblLN.Caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & lnTarget
            lblZvanie.Caption = t("form.search_fio.label.rank_prefix", "Rank: ") & "-"
            lblDolzhnost.Caption = t("form.search_fio.label.position_prefix", "Position: ") & "-"
            lblChast.Caption = t("form.search_fio.label.unit_prefix", "Unit: ") & "-"
            Exit Sub
        End If
    End If

    lblFIO.Caption = t("form.search_fio.label.fio_missing", "FIO: not found on Staff sheet")
    lblLN.Caption = t("form.search_fio.label.ln_prefix", "Personal number: ") & lnTarget
    lblZvanie.Caption = t("form.search_fio.label.rank_prefix", "Rank: ") & "-"
    lblDolzhnost.Caption = t("form.search_fio.label.position_prefix", "Position: ") & "-"
    lblChast.Caption = t("form.search_fio.label.unit_prefix", "Unit: ") & "-"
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
        cmbReason.Text = vbNullString
        lstPeriods.AddItem t("form.search_fio.status.no_periods", "No saved periods")
        GoTo Done
    End If

    cmbReason.Text = SafeCellText(wsDSO.Cells(dsoRow, DSO_COL_BASIS))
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
    Frame2.Caption = captionText
    mSuppressPeriodClick = False
    Exit Sub
Failed:
    mSuppressPeriodClick = False
    lblStatus.Caption = Err.Description
End Sub

Private Sub lstPeriods_Click()
    Dim idx As Long
    If mSuppressPeriodClick Then Exit Sub
    idx = lstPeriods.ListIndex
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
    txtPeriodStart.Text = CStr(lstPeriods.List(idx, 1))
    txtPeriodEnd.Text = CStr(lstPeriods.List(idx, 2))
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
    lastRow = wsDSO.Cells(wsDSO.Rows.Count, DSO_COL_BASIS).End(xlUp).Row
    cmbReason.Clear
    For i = 2 To lastRow
        val = SafeCellText(wsDSO.Cells(i, DSO_COL_BASIS))
        If Len(val) > 0 Then
            If Not dict.Exists(val) Then dict.Add val, True
        End If
    Next i
    For Each k In dict.Keys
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
    If Len(Trim$(txtPeriodStart.Text)) = 0 Or Len(Trim$(txtPeriodEnd.Text)) = 0 Then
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
    wsDSO.Cells(rowNum, freeCol).Value = CDate(dStart)
    wsDSO.Cells(rowNum, freeCol + 1).Value = CDate(dEnd)
    wsDSO.Range(wsDSO.Cells(rowNum, freeCol), wsDSO.Cells(rowNum, freeCol + 1)).NumberFormat = "dd.mm.yyyy"
    basisText = Trim$(cmbReason.Text)
    If Len(basisText) > 0 Then
        wsDSO.Cells(rowNum, DSO_COL_BASIS).Value2 = basisText
    End If
    Application.EnableEvents = prevEvents

    PopulateReasonsDropdown
    LoadPeriodsForLichniy selectedLichniyNomer
    NavigateToDSORow wsDSO, rowNum
    txtPeriodStart.Text = vbNullString
    txtPeriodEnd.Text = vbNullString
    lblStatus.Caption = t("form.search_fio.status.period_added", "Period added.")
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    MsgBox Err.Description, vbCritical, t("common.error", "Error")
End Sub

Private Sub btnEditPeriod_Click()
    Dim wsDSO As Worksheet
    Dim rowNum As Long, periodNum As Long, colIndex As Long
    Dim dStart As Date, dEnd As Date
    Dim prevEvents As Boolean

    On Error GoTo Failed
    If Len(Trim$(selectedLichniyNomer)) = 0 Or lstPeriods.ListIndex = -1 Or Not mHasPeriods Then Exit Sub
    If Not IsNumeric(lstPeriods.List(lstPeriods.ListIndex, 0)) Then Exit Sub
    If Len(Trim$(txtPeriodStart.Text)) = 0 Or Len(Trim$(txtPeriodEnd.Text)) = 0 Then
        MsgBox t("form.search_fio.message.dates_required", "Fill in start and end dates."), vbExclamation, t("common.attention", "Attention")
        Exit Sub
    End If
    If Not ConfirmPeriodEntry(dStart, dEnd) Then Exit Sub

    periodNum = CLng(lstPeriods.List(lstPeriods.ListIndex, 0))
    If periodNum < 1 Or periodNum > DSO_MAX_PAIRS Then Exit Sub
    colIndex = DSO_FIRST_PERIOD_COL + (periodNum - 1) * 2
    If colIndex + 1 > DSO_LAST_PERIOD_COL Then Exit Sub

    Set wsDSO = mdlHelper.GetDsoWorksheet()
    If wsDSO Is Nothing Then Exit Sub
    rowNum = FindDsoRowByLN(wsDSO, selectedLichniyNomer)
    If rowNum = 0 Then Exit Sub

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    wsDSO.Cells(rowNum, colIndex).Value = CDate(dStart)
    wsDSO.Cells(rowNum, colIndex + 1).Value = CDate(dEnd)
    wsDSO.Range(wsDSO.Cells(rowNum, colIndex), wsDSO.Cells(rowNum, colIndex + 1)).NumberFormat = "dd.mm.yyyy"
    wsDSO.Cells(rowNum, DSO_COL_BASIS).Value2 = Trim$(cmbReason.Text)
    Application.EnableEvents = prevEvents

    PopulateReasonsDropdown
    LoadPeriodsForLichniy selectedLichniyNomer
    NavigateToDSORow wsDSO, rowNum
    lblStatus.Caption = t("form.search_fio.status.period_updated", "Period updated.")
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    MsgBox Err.Description, vbCritical, t("common.error", "Error")
End Sub

Private Sub btnDeletePeriod_Click()
    Dim wsDSO As Worksheet
    Dim rowNum As Long, periodNum As Long, idx As Long
    Dim targetStart As String, targetEnd As String
    Dim promptText As String
    Dim prevEvents As Boolean

    On Error GoTo Failed
    idx = lstPeriods.ListIndex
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
    txtPeriodStart.Text = vbNullString
    txtPeriodEnd.Text = vbNullString
    lblStatus.Caption = t("form.search_fio.status.period_deleted", "Period deleted.")
    txtPeriodStart.SetFocus
    Exit Sub
Failed:
    On Error Resume Next
    Application.EnableEvents = prevEvents
    On Error GoTo 0
    MsgBox Err.Description, vbCritical, t("common.error", "Error")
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
                starts(countKept) = wsDSO.Cells(rowNum, col).Value
                ends(countKept) = wsDSO.Cells(rowNum, col + 1).Value
            End If
        End If
    Next col

    wsDSO.Range(wsDSO.Cells(rowNum, DSO_FIRST_PERIOD_COL), wsDSO.Cells(rowNum, DSO_LAST_PERIOD_COL)).ClearContents
    For p = 1 To countKept
        col = DSO_FIRST_PERIOD_COL + (p - 1) * 2
        wsDSO.Cells(rowNum, col).Value = starts(p)
        wsDSO.Cells(rowNum, col + 1).Value = ends(p)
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
    r = wsDSO.Cells(wsDSO.Rows.Count, DSO_COL_LN).End(xlUp).Row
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
    dStart = mdlHelper.ParseDateSafe(txtPeriodStart.Text)
    dEnd = mdlHelper.ParseDateSafe(txtPeriodEnd.Text)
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
    If IsError(cell.Value2) Or IsEmpty(cell.Value2) Then Exit Function
    SafeCellText = Trim$(CStr(cell.Value2))
    Exit Function
Failed:
    SafeCellText = vbNullString
End Function

Private Function SafeArrayText(ByVal rawValue As Variant) As String
    On Error GoTo Failed
    If IsError(rawValue) Or IsEmpty(rawValue) Then Exit Function
    SafeArrayText = Trim$(CStr(rawValue))
    Exit Function
Failed:
    SafeArrayText = vbNullString
End Function
'@

$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($buildBook, 0, $false)

    $existing = $null
    try { $existing = $book.VBProject.VBComponents.Item('frmSearchFIO') } catch {}
    if ($null -ne $existing) {
        [void]$book.VBProject.VBComponents.Remove($existing)
        $book.Save()
        $book.Close($false)
        $book = $excel.Workbooks.Open($buildBook, 0, $false)
    }

    $comp = $book.VBProject.VBComponents.Add(3) # vbext_ct_MSForm
    $comp.Name = 'frmSearchFIO'
    $comp.Properties.Item('Caption').Value = 'Поиск и периоды СВО'
    $comp.Properties.Item('Width').Value = 688
    $comp.Properties.Item('Height').Value = 468
    $comp.Properties.Item('StartUpPosition').Value = 1
    $comp.Properties.Item('BackColor').Value = 0xF7F4F0 # clean soft slate-blue background

    $d = $comp.Designer
    try { $d.BackColor = 0xF7F4F0 } catch {}

    # Top search row
    [void](Add-Label $d 'lblSearch' 12 10 518 16 'Поиск по листу «Штат» (ФИО, личный номер, звание)' 9.5 $true 0x784E1F)
    [void](Add-TextBox $d 'txtSearch' 12 28 518 22 9.5)
    [void](Add-Button $d 'btnSelect' 540 27 128 24 'Добавить в ДСО' $true)

    # Upper split: search results + service member card
    [void](Add-Label $d 'lblResultsCols' 12 58 382 15 'Личный номер  |  ФИО  |  Звание  |  Должность  |  Часть' 8.5 $false 0x645850)
    [void](Add-ListBox $d 'lstResults' 12 74 382 118 5)

    $fr1 = Add-Frame $d 'Frame1' 404 60 264 132 'Карточка военнослужащего'
    [void](Add-Label $fr1 'lblFIO' 10 14 244 26 'Военнослужащий не выбран' 9.5 $true 0x64381F $true)
    [void](Add-Label $fr1 'lblLN' 10 42 244 15 'Личный номер: -' 9 $false 0x37291F)
    [void](Add-Label $fr1 'lblZvanie' 10 59 244 15 'Звание: -' 9 $false 0x37291F)
    [void](Add-Label $fr1 'lblDolzhnost' 10 76 244 22 'Должность: -' 9 $false 0x37291F $true)
    [void](Add-Label $fr1 'lblChast' 10 100 244 15 'Часть: -' 9 $false 0x37291F)

    # Lower split: current periods + period editor
    $fr2 = Add-Frame $d 'Frame2' 12 200 338 190 'Текущие периоды в ДСО'
    [void](Add-Label $fr2 'lblPeriodCols' 10 18 318 15 '№  |  Начало  |  Конец  |  Дней' 8.5 $false 0x645850)
    [void](Add-ListBox $fr2 'lstPeriods' 10 34 318 146 4)

    $fr3 = Add-Frame $d 'Frame3' 360 200 308 190 'Управление периодом (E:AZ, до 24 пар)'
    [void](Add-Label $fr3 'Label_PeriodStart' 12 24 136 16 'Начало' 9 $true 0x37291F)
    [void](Add-TextBox $fr3 'txtPeriodStart' 12 42 136 22 9.5)
    [void](Add-Label $fr3 'Label_PeriodEnd' 160 24 136 16 'Конец' 9 $true 0x37291F)
    [void](Add-TextBox $fr3 'txtPeriodEnd' 160 42 136 22 9.5)
    [void](Add-Label $fr3 'Label_Reason' 12 74 284 16 'Основание для листа ДСО (необязательно)' 9 $false 0x37291F)
    $cmb = $fr3.Controls.Add('Forms.ComboBox.1', 'cmbReason', $true)
    $cmb.Left = 12; $cmb.Top = 92; $cmb.Width = 284; $cmb.Height = 22
    Set-UiFont $cmb 9 $false
    [void](Add-Label $fr3 'lblPeriodHint' 12 120 284 22 'Выберите период слева для правки или удаления.' 8.5 $false 0x645850 $true)
    [void](Add-Button $fr3 'btnAddPeriod' 12 150 92 26 'Добавить' $true)
    [void](Add-Button $fr3 'btnEditPeriod' 110 150 92 26 'Изменить' $false)
    [void](Add-Button $fr3 'btnDeletePeriod' 208 150 88 26 'Удалить' $false)

    # Footer
    [void](Add-Label $d 'lblStatus' 12 404 536 22 'Введите ФИО или личный номер для поиска либо выберите период.' 9 $false 0x64381F)
    [void](Add-Button $d 'btnClose' 562 400 106 26 'Закрыть' $false)

    # Insert pure ASCII code-behind
    $cm = $comp.CodeModule
    if ($cm.CountOfLines -gt 0) { [void]$cm.DeleteLines(1, $cm.CountOfLines) }
    [void]$cm.AddFromString($formCode)

    # Geometry audit across top-level and framed controls
    $oob = 0; $overlaps = 0
    $cw = [double]$d.InsideWidth; $ch = [double]$d.InsideHeight
    function Test-Box($controls, $boundW, $boundH, $scope) {
        $items = @($controls)
        for ($i = 0; $i -lt $items.Count; $i++) {
            $a = $items[$i]
            if ($a.Left -lt 0 -or $a.Top -lt 0 -or ($a.Left + $a.Width) -gt ($boundW + 1) -or ($a.Top + $a.Height) -gt ($boundH + 1)) {
                Write-Output "OOB|$scope|$($a.Name)|L=$($a.Left),T=$($a.Top),R=$($a.Left+$a.Width),B=$($a.Top+$a.Height)|bound=${boundW}x${boundH}"
                $script:oob++
            }
            for ($j = $i + 1; $j -lt $items.Count; $j++) {
                $b = $items[$j]
                $ix = [Math]::Min($a.Left + $a.Width, $b.Left + $b.Width) - [Math]::Max($a.Left, $b.Left)
                $iy = [Math]::Min($a.Top + $a.Height, $b.Top + $b.Height) - [Math]::Max($a.Top, $b.Top)
                if ($ix -gt 1 -and $iy -gt 1) {
                    Write-Output "OVERLAP|$scope|$($a.Name) x $($b.Name)|dx=$ix,dy=$iy"
                    $script:overlaps++
                }
            }
        }
    }
    $topControls = @($d.Controls | Where-Object { $_.Parent.Name -eq $comp.Name })
    Test-Box $topControls $cw $ch 'root'
    foreach ($fr in @($fr1, $fr2, $fr3)) {
        $children = @($fr.Controls)
        Test-Box $children ([double]$fr.InsideWidth) ([double]$fr.InsideHeight) $fr.Name
    }

    $outFrm = Join-Path $resolvedOutput 'frmSearchFIO.frm'
    $comp.Export($outFrm)

    # Normalize exported .frm to CRLF + Windows-1251
    $enc1251 = [Text.Encoding]::GetEncoding(1251)
    $rawFrm = [IO.File]::ReadAllText($outFrm, $enc1251)
    [IO.File]::WriteAllText($outFrm, ($rawFrm -replace "`r?`n", "`r`n"), $enc1251)

    $frxPath = Join-Path $resolvedOutput 'frmSearchFIO.frx'
    if (-not (Test-Path -LiteralPath $frxPath -PathType Leaf)) { throw 'Exported frmSearchFIO.frx is missing.' }
    Write-Output "SEARCH_FIO_DESIGNER_OK|frm=$outFrm|frx=$((Get-Item $frxPath).Length)|client=${cw}x${ch}|oob=$oob|overlaps=$overlaps"
    if ($oob -gt 0 -or $overlaps -gt 0) { throw "Geometry check failed: oob=$oob overlaps=$overlaps" }
} finally {
    if ($book) { try { $book.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $buildDir) { Remove-Item -LiteralPath $buildDir -Recurse -Force -ErrorAction SilentlyContinue }
}
