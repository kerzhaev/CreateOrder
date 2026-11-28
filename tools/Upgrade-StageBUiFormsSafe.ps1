[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory,
    [string]$RibbonXmlPath,
    [switch]$SkipWorkingWorkbook
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $projectRoot 'CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $projectRoot 'CreateOrder.xlsm.modules' }
if ([string]::IsNullOrWhiteSpace($RibbonXmlPath)) { $RibbonXmlPath = Join-Path $projectRoot 'resources\customUI14.xml' }

$COLOR_BG_SLATE = 16381684        # RGB(244, 246, 249)
$COLOR_WHITE = 16777215           # RGB(255, 255, 255)
$COLOR_PRIMARY_NAVY = 11034399    # RGB(31, 95, 168)
$COLOR_SECONDARY_SLATE = 15788258 # RGB(226, 232, 240)
$COLOR_TEXT_PRIMARY = 3877150     # RGB(30, 41, 59)
$COLOR_TEXT_MUTED = 9139300       # RGB(100, 116, 139)

function Write-UpgradeLog {
    param(
        [Parameter(Mandatory = $true)][ValidateSet('DEBUG', 'INFO', 'WARN', 'ERROR')][string]$Level,
        [Parameter(Mandatory = $true)][string]$Message,
        [hashtable]$Context = @{}
    )
    $payload = [ordered]@{
        timestamp = (Get-Date).ToString('o')
        level     = $Level
        operation = 'Upgrade-StageBUiFormsSafe'
        message   = $Message
    }
    foreach ($key in $Context.Keys) { $payload[$key] = $Context[$key] }
    $line = $payload | ConvertTo-Json -Compress -Depth 5
    if ($Level -eq 'DEBUG') { Write-Verbose $line }
    elseif ($Level -eq 'WARN') { Write-Warning $line }
    elseif ($Level -eq 'ERROR') { Write-Error $line }
    else { Write-Host $line }
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

if (-not ('StageBUiUpgradeNativeMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class StageBUiUpgradeNativeMethods {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
}

function Get-ExcelProcessId {
    param([Parameter(Mandatory = $true)][object]$ExcelApplication)
    [uint32]$processId = 0
    [void][StageBUiUpgradeNativeMethods]::GetWindowThreadProcessId([IntPtr]$ExcelApplication.Hwnd, [ref]$processId)
    return [int]$processId
}

function Stop-OwnedExcelProcessIfNeeded {
    param([int]$ProcessId)
    if ($ProcessId -le 0) { return }
    for ($attempt = 1; $attempt -le 10; $attempt++) {
        if (-not (Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) { return }
        Start-Sleep -Milliseconds 250
    }
    $process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue
    if ($process -and $process.ProcessName -eq 'EXCEL') {
        Write-UpgradeLog WARN 'Excel did not exit after COM Quit; stopping only the installer-owned process.' @{ processId = $ProcessId }
        Stop-Process -Id $ProcessId -Force
    }
}

function Read-Vba1251 {
    param([Parameter(Mandatory = $true)][string]$Path)
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

function Read-VbaFormCode {
    param([Parameter(Mandatory = $true)][string]$Path)
    $code = Read-Vba1251 -Path $Path
    $idx = $code.IndexOf('Option Explicit', [StringComparison]::OrdinalIgnoreCase)
    if ($idx -lt 0) { throw "Form source has no Option Explicit: $Path" }
    $code = $code.Substring($idx)
    $code = [regex]::Replace($code, '(?m)^Attribute\s+[^\r\n]*(?:\r?\n|$)', '')
    return $code.TrimStart("`r", "`n")
}

function Import-CodeModuleText {
    param([object]$Workbook, [string]$ModuleName, [string]$ModulePath)
    $code = [regex]::Replace((Read-Vba1251 -Path $ModulePath), '(?m)^Attribute\s+[^\r\n]*(?:\r?\n|$)', '')
    $component = $null
    $module = $null
    try {
        try { $component = $Workbook.VBProject.VBComponents.Item($ModuleName) } catch {}
        if ($null -eq $component) {
            $component = $Workbook.VBProject.VBComponents.Add(1)
            $component.Name = $ModuleName
        }
        if ($component.Type -ne 1) { throw "$ModuleName exists but is not a standard module." }
        $module = $component.CodeModule
        if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
        [void]$module.AddFromString($code)
    } finally {
        Release-ComObject $module
        Release-ComObject $component
    }
}

function Set-FormCodeText {
    param([object]$FormComponent, [string]$CodeText)
    $module = $null
    try {
        $module = $FormComponent.CodeModule
        if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
        [void]$module.AddFromString($CodeText)
    } finally {
        Release-ComObject $module
    }
}

function Parse-ModuleLocalizationEntries {
    param([Parameter(Mandatory = $true)][string]$LocalizationBasPath)
    $raw = Read-Vba1251 -Path $LocalizationBasPath
    $joined = [regex]::Replace($raw, '_\r?\n\s*', '')
    $entries = [ordered]@{}
    foreach ($line in ($joined -split "\r?\n")) {
        $m = [regex]::Match($line, '^\s*AddSafe\s+"([^"]+)"\s*,\s*(.+?)\s*$')
        if (-not $m.Success) { continue }
        $key = $m.Groups[1].Value
        $rhs = $m.Groups[2].Value
        $quoteMatches = [regex]::Matches($rhs, '"([^"]*)"')
        if ($quoteMatches.Count -eq 0) { continue }
        $sb = [Text.StringBuilder]::new()
        foreach ($qm in $quoteMatches) {
            foreach ($token in ($qm.Groups[1].Value -split ',')) {
                $trimmed = $token.Trim()
                if ($trimmed -match '^\d+$') {
                    $cp = [int]$trimmed
                    if ($cp -ge 0 -and $cp -le 65535) {
                        [void]$sb.Append([char]$cp)
                    }
                }
            }
        }
        $entries[$key] = $sb.ToString()
    }
    return $entries
}

function Sync-LocalizationWorksheet {
    param([object]$Workbook, [System.Collections.IDictionary]$Entries)
    $sheet = $null
    $lastFound = $null
    try {
        $sheet = $Workbook.Worksheets.Item('Localization')
        $lastColumn = [int]$sheet.Cells.Item(1, $sheet.Columns.Count).End(-4159).Column
        $ruColumn = 0
        for ($column = 2; $column -le $lastColumn; $column++) {
            if ([string]::Equals(([string]$sheet.Cells.Item(1, $column).Value2).Trim(), 'ru', [StringComparison]::OrdinalIgnoreCase)) {
                $ruColumn = $column
                break
            }
        }
        if ($ruColumn -eq 0) { throw 'Localization sheet does not have a ru column.' }
        $lastFound = $sheet.Cells.Find('*', $sheet.Cells.Item(1, 1), -4123, 1, 1, 2, $false)
        $lastRow = if ($null -eq $lastFound) { 1 } else { [int]$lastFound.Row }
        $keyRows = @{}
        for ($row = 2; $row -le $lastRow; $row++) {
            $key = ([string]$sheet.Cells.Item($row, 1).Value2).Trim()
            if ($key -and -not $keyRows.ContainsKey($key.ToLowerInvariant())) {
                $keyRows[$key.ToLowerInvariant()] = $row
            }
        }
        foreach ($key in $Entries.Keys) {
            $norm = $key.ToLowerInvariant()
            if ($keyRows.ContainsKey($norm)) {
                $targetRow = $keyRows[$norm]
            } else {
                $lastRow++
                $targetRow = $lastRow
                $keyRows[$norm] = $targetRow
                $keyCell = $null
                try {
                    $keyCell = $sheet.Cells.Item($targetRow, 1)
                    $keyCell.NumberFormat = '@'
                    $keyCell.Value2 = [string]$key
                } finally {
                    Release-ComObject $keyCell
                }
            }
            $valCell = $null
            try {
                $valCell = $sheet.Cells.Item($targetRow, $ruColumn)
                $valCell.NumberFormat = '@'
                $valCell.Value2 = [string]$Entries[$key]
            } finally {
                Release-ComObject $valCell
            }
        }
    } finally {
        Release-ComObject $lastFound
        Release-ComObject $sheet
    }
}

function Set-ControlTypography {
    param(
        [object]$Control,
        [double]$Size = 0,
        [Nullable[bool]]$Bold = $null
    )
    try {
        $Control.FontName = 'Segoe UI'
        if ($Size -gt 0) { $Control.FontSize = [decimal]$Size }
        if ($null -ne $Bold) { $Control.FontBold = [bool]$Bold }
    } catch {
        $font = $null
        try {
            $font = $Control.Font
            if ($null -ne $font) {
                $font.Name = 'Segoe UI'
                if ($Size -gt 0) { $font.Size = [decimal]$Size }
                if ($null -ne $Bold) { $font.Bold = [bool]$Bold }
            }
        } catch {
        } finally {
            Release-ComObject $font
        }
    }
}

function Set-ButtonPalette {
    param([object]$Button, [bool]$IsPrimary)
    Set-ControlTypography -Control $Button -Size 9 -Bold $IsPrimary
    if ($IsPrimary) {
        $Button.BackColor = $COLOR_PRIMARY_NAVY
        $Button.ForeColor = $COLOR_WHITE
    } else {
        $Button.BackColor = $COLOR_SECONDARY_SLATE
        $Button.ForeColor = $COLOR_TEXT_PRIMARY
    }
}

function Ensure-DesignerControl {
    param(
        [object]$Container,
        [string]$ClassName,
        [string]$Name
    )
    try {
        return $Container.Controls.Item($Name)
    } catch {
        return $Container.Controls.Add($ClassName, $Name, $true)
    }
}

function Set-Rect {
    param([object]$Control, [double]$Left, [double]$Top, [double]$Width, [double]$Height)
    $Control.Left = $Left
    $Control.Top = $Top
    $Control.Width = $Width
    $Control.Height = $Height
}

function Upgrade-DataIntegrityCenterForm {
    param([object]$Workbook)
    $comp = $null
    $designer = $null
    $controls = @()
    try {
        $comp = $Workbook.VBProject.VBComponents.Item('frmDataIntegrityCenter')
        $designer = $comp.Designer
        $comp.Properties.Item('Width').Value = 760
        $comp.Properties.Item('Height').Value = 520
        $comp.Properties.Item('BackColor').Value = $COLOR_BG_SLATE
        $comp.Properties.Item('StartUpPosition').Value = 1

        $lblTitle = $designer.Controls.Item('lblTitle'); $controls += $lblTitle
        Set-Rect $lblTitle 14 10 716 24
        Set-ControlTypography $lblTitle 13 $true
        $lblTitle.ForeColor = $COLOR_TEXT_PRIMARY; $lblTitle.BackStyle = 0

        $lblDesc = $designer.Controls.Item('lblDescription'); $controls += $lblDesc
        Set-Rect $lblDesc 14 36 716 28
        Set-ControlTypography $lblDesc 9 $false
        $lblDesc.ForeColor = $COLOR_TEXT_MUTED; $lblDesc.BackStyle = 0; $lblDesc.WordWrap = $true

        $lblSev = $designer.Controls.Item('lblSeverity'); $controls += $lblSev
        Set-Rect $lblSev 14 72 72 18
        Set-ControlTypography $lblSev 9 $false
        $lblSev.ForeColor = $COLOR_TEXT_PRIMARY; $lblSev.BackStyle = 0

        $cboSev = $designer.Controls.Item('cboSeverity'); $controls += $cboSev
        Set-Rect $cboSev 90 70 130 20
        Set-ControlTypography $cboSev 9 $false
        $cboSev.BackColor = $COLOR_WHITE; $cboSev.ForeColor = $COLOR_TEXT_PRIMARY; $cboSev.Style = 2

        $lblCat = $designer.Controls.Item('lblCategory'); $controls += $lblCat
        Set-Rect $lblCat 236 72 72 18
        Set-ControlTypography $lblCat 9 $false
        $lblCat.ForeColor = $COLOR_TEXT_PRIMARY; $lblCat.BackStyle = 0

        $cboCat = $designer.Controls.Item('cboCategory'); $controls += $cboCat
        Set-Rect $cboCat 312 70 260 20
        Set-ControlTypography $cboCat 9 $false
        $cboCat.BackColor = $COLOR_WHITE; $cboCat.ForeColor = $COLOR_TEXT_PRIMARY; $cboCat.Style = 2

        $lblSum = $designer.Controls.Item('lblSummary'); $controls += $lblSum
        Set-Rect $lblSum 14 100 716 18
        Set-ControlTypography $lblSum 9 $true
        $lblSum.ForeColor = $COLOR_TEXT_PRIMARY; $lblSum.BackStyle = 0

        $lblCols = Ensure-DesignerControl $designer 'Forms.Label.1' 'lblColumnsHeader'; $controls += $lblCols
        Set-Rect $lblCols 14 122 716 16
        Set-ControlTypography $lblCols 8.5 $true
        $lblCols.ForeColor = $COLOR_TEXT_MUTED; $lblCols.BackStyle = 0
        $lblCols.Caption = 'Уровень | Категория | Запись | Описание | Рекомендация'

        $lstFindings = Ensure-DesignerControl $designer 'Forms.ListBox.1' 'lstFindings'; $controls += $lstFindings
        Set-Rect $lstFindings 14 140 716 170
        Set-ControlTypography $lstFindings 9 $false
        $lstFindings.BackColor = $COLOR_WHITE; $lstFindings.ForeColor = $COLOR_TEXT_PRIMARY
        $lstFindings.ColumnCount = 5
        $lstFindings.ColumnHeads = $false
        $lstFindings.ColumnWidths = '65 pt;125 pt;120 pt;220 pt;160 pt'
        $lstFindings.IntegralHeight = $false
        $lstFindings.BorderStyle = 1

        $txtFind = $designer.Controls.Item('txtFindings'); $controls += $txtFind
        Set-Rect $txtFind 14 318 716 114
        Set-ControlTypography $txtFind 9 $false
        $txtFind.BackColor = $COLOR_WHITE; $txtFind.ForeColor = $COLOR_TEXT_PRIMARY
        $txtFind.Locked = $true; $txtFind.MultiLine = $true; $txtFind.ScrollBars = 3; $txtFind.EnterKeyBehavior = $true; $txtFind.WordWrap = $true

        $lblRO = $designer.Controls.Item('lblReadOnly'); $controls += $lblRO
        Set-Rect $lblRO 14 442 500 18
        Set-ControlTypography $lblRO 8.5 $false
        $lblRO.ForeColor = $COLOR_TEXT_MUTED; $lblRO.BackStyle = 0

        $btnScan = $designer.Controls.Item('btnScan'); $controls += $btnScan
        Set-Rect $btnScan 536 438 96 28
        Set-ButtonPalette $btnScan $true

        $btnClose = $designer.Controls.Item('btnClose'); $controls += $btnClose
        Set-Rect $btnClose 640 438 90 28
        Set-ButtonPalette $btnClose $false

        $code = @'
Option Explicit

Private mReport As String
Private mFilteredRows As Collection

Private Sub UserForm_Initialize()
    Me.Caption = t("integrity.form.title", "Data integrity center")
    lblDescription.Caption = t("integrity.form.description", "Read-only diagnostics of personnel registries.")
    lblSeverity.Caption = t("integrity.form.severity", "Severity")
    lblCategory.Caption = t("integrity.form.category", "Category")
    lblColumnsHeader.Caption = t("integrity.form.columns_header", "Уровень | Категория | Запись | Описание | Рекомендация")
    lblReadOnly.Caption = t("integrity.form.readonly", "Read-only: no correction is performed.")
    btnScan.Caption = t("integrity.form.scan", "Scan")
    btnClose.Caption = t("integrity.form.close", "Close")
    cboSeverity.Clear
    cboSeverity.AddItem t("integrity.form.all", "ALL")
    cboSeverity.AddItem "ERROR"
    cboSeverity.AddItem "WARNING"
    cboSeverity.ListIndex = 0
    cboCategory.Clear
    cboCategory.AddItem t("integrity.form.all", "ALL")
    cboCategory.ListIndex = 0
    lstFindings.Clear
    Set mFilteredRows = New Collection
    lblSummary.Caption = t("integrity.form.not_scanned", "Not scanned.")
    txtFindings.Text = t("integrity.form.detail_hint", "Выберите строку выше для просмотра подробностей и рекомендации.")
    mReport = vbNullString
End Sub

Private Sub btnScan_Click()
    On Error GoTo Failed
    mReport = mdlPersonnelDataIntegrity.BuildPersonnelDataIntegrityReport()
    PopulateCategories
    RenderFiltered
    lblSummary.Caption = Replace$(Split(mReport, vbCrLf)(0), "Integrity scan | ", vbNullString)
    Exit Sub
Failed:
    mReport = vbNullString
    lstFindings.Clear
    Set mFilteredRows = New Collection
    txtFindings.Text = t("integrity.form.scan_failed", "Integrity scan failed.")
    lblSummary.Caption = t("integrity.form.scan_failed", "Integrity scan failed.")
End Sub

Private Sub cboSeverity_Change()
    RenderFiltered
End Sub

Private Sub cboCategory_Change()
    RenderFiltered
End Sub

Private Sub lstFindings_Click()
    ShowSelectedFindingDetails
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub PopulateCategories()
    Dim lines As Variant
    Dim lineText As String
    Dim parts As Variant
    Dim i As Long
    Dim categoryText As String

    cboCategory.Clear
    cboCategory.AddItem t("integrity.form.all", "ALL")
    If Len(mReport) = 0 Then Exit Sub
    lines = Split(mReport, vbCrLf)
    For i = 1 To UBound(lines)
        lineText = CStr(lines(i))
        parts = Split(lineText, " | ")
        If UBound(parts) >= 1 Then
            categoryText = CStr(parts(1))
            If Not CategoryExists(categoryText) Then cboCategory.AddItem categoryText
        End If
    Next i
    cboCategory.ListIndex = 0
End Sub

Private Function CategoryExists(ByVal categoryText As String) As Boolean
    Dim i As Long
    For i = 0 To cboCategory.ListCount - 1
        If StrComp(CStr(cboCategory.List(i)), categoryText, vbTextCompare) = 0 Then
            CategoryExists = True
            Exit Function
        End If
    Next i
End Function

Private Sub RenderFiltered()
    Dim lines As Variant
    Dim lineText As String
    Dim parts As Variant
    Dim allToken As String
    Dim severityFilter As String
    Dim categoryFilter As String
    Dim showAllSeverity As Boolean
    Dim showAllCategory As Boolean
    Dim i As Long
    Dim rowIdx As Long
    Dim sevText As String
    Dim catText As String
    Dim entityText As String
    Dim msgText As String
    Dim actionText As String

    lstFindings.Clear
    Set mFilteredRows = New Collection
    If Len(mReport) = 0 Then
        txtFindings.Text = t("integrity.form.detail_hint", "Выберите строку выше для просмотра подробностей и рекомендации.")
        Exit Sub
    End If
    allToken = UCase$(Trim$(t("integrity.form.all", "ALL")))
    severityFilter = UCase$(Trim$(CStr("" & cboSeverity.Value)))
    categoryFilter = UCase$(Trim$(CStr("" & cboCategory.Value)))
    showAllSeverity = (cboSeverity.ListIndex <= 0 Or severityFilter = "ALL" Or severityFilter = allToken Or severityFilter = "")
    showAllCategory = (cboCategory.ListIndex <= 0 Or categoryFilter = "ALL" Or categoryFilter = allToken Or categoryFilter = "")
    lines = Split(mReport, vbCrLf)
    For i = 1 To UBound(lines)
        lineText = CStr(lines(i))
        parts = Split(lineText, " | ")
        If UBound(parts) >= 1 Then
            sevText = Trim$(CStr(parts(0)))
            catText = Trim$(CStr(parts(1)))
            If (showAllSeverity Or UCase$(sevText) = severityFilter) And (showAllCategory Or UCase$(catText) = categoryFilter) Then
                entityText = vbNullString
                msgText = vbNullString
                actionText = vbNullString
                If UBound(parts) >= 3 Then
                    entityText = Trim$(CStr(parts(2))) & ": " & Trim$(CStr(parts(3)))
                ElseIf UBound(parts) >= 2 Then
                    entityText = Trim$(CStr(parts(2)))
                End If
                If UBound(parts) >= 4 Then msgText = Trim$(CStr(parts(4)))
                If UBound(parts) >= 5 Then actionText = Trim$(CStr(parts(5)))

                lstFindings.AddItem sevText
                rowIdx = lstFindings.ListCount - 1
                lstFindings.List(rowIdx, 1) = catText
                lstFindings.List(rowIdx, 2) = entityText
                lstFindings.List(rowIdx, 3) = msgText
                lstFindings.List(rowIdx, 4) = actionText
                mFilteredRows.Add lineText
            End If
        End If
    Next i
    If lstFindings.ListCount > 0 Then
        lstFindings.ListIndex = 0
        ShowSelectedFindingDetails
    Else
        txtFindings.Text = CStr(lines(0))
    End If
End Sub

Private Sub ShowSelectedFindingDetails()
    Dim idx As Long
    Dim parts As Variant
    Dim detailText As String

    idx = lstFindings.ListIndex
    If idx < 0 Or mFilteredRows Is Nothing Then Exit Sub
    If idx + 1 > mFilteredRows.Count Then Exit Sub
    parts = Split(CStr(mFilteredRows(idx + 1)), " | ")
    If UBound(parts) >= 5 Then
        detailText = "Уровень: " & Trim$(CStr(parts(0))) & vbCrLf & _
            "Категория: " & Trim$(CStr(parts(1))) & vbCrLf & _
            "Запись: " & Trim$(CStr(parts(2))) & " (" & Trim$(CStr(parts(3))) & ")" & vbCrLf & _
            "Описание: " & Trim$(CStr(parts(4))) & vbCrLf & _
            "Рекомендация: " & Trim$(CStr(parts(5)))
    Else
        detailText = CStr(mFilteredRows(idx + 1))
    End If
    txtFindings.Text = detailText
End Sub
'@
        Set-FormCodeText -FormComponent $comp -CodeText $code
    } finally {
        foreach ($c in $controls) { Release-ComObject $c }
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Upgrade-PersonnelHistoryCenterForm {
    param([object]$Workbook)
    $comp = $null
    $designer = $null
    $controls = @()
    try {
        $comp = $Workbook.VBProject.VBComponents.Item('frmPersonnelHistoryCenter')
        $designer = $comp.Designer
        $comp.Properties.Item('Width').Value = 780
        $comp.Properties.Item('Height').Value = 580
        $comp.Properties.Item('BackColor').Value = $COLOR_BG_SLATE
        $comp.Properties.Item('StartUpPosition').Value = 1

        $lblTitle = $designer.Controls.Item('lblTitle'); $controls += $lblTitle
        Set-Rect $lblTitle 14 10 736 24; Set-ControlTypography $lblTitle 13 $true; $lblTitle.ForeColor = $COLOR_TEXT_PRIMARY; $lblTitle.BackStyle = 0

        $lblDesc = $designer.Controls.Item('lblDescription'); $controls += $lblDesc
        Set-Rect $lblDesc 14 36 736 28; Set-ControlTypography $lblDesc 9 $false; $lblDesc.ForeColor = $COLOR_TEXT_MUTED; $lblDesc.BackStyle = 0; $lblDesc.WordWrap = $true

        $lblQuery = $designer.Controls.Item('lblEmployeeQuery'); $controls += $lblQuery
        Set-Rect $lblQuery 14 72 110 18; Set-ControlTypography $lblQuery 9 $false; $lblQuery.ForeColor = $COLOR_TEXT_PRIMARY; $lblQuery.BackStyle = 0

        $txtQuery = $designer.Controls.Item('txtEmployeeQuery'); $controls += $txtQuery
        Set-Rect $txtQuery 128 70 300 20; Set-ControlTypography $txtQuery 9 $false; $txtQuery.BackColor = $COLOR_WHITE; $txtQuery.ForeColor = $COLOR_TEXT_PRIMARY

        $btnSearch = $designer.Controls.Item('btnSearch'); $controls += $btnSearch
        Set-Rect $btnSearch 438 68 96 24; Set-ButtonPalette $btnSearch $true

        $lblEv = $designer.Controls.Item('lblEventID'); $controls += $lblEv
        Set-Rect $lblEv 14 102 70 18; Set-ControlTypography $lblEv 9 $false; $lblEv.ForeColor = $COLOR_TEXT_PRIMARY; $lblEv.BackStyle = 0

        $txtEv = $designer.Controls.Item('txtEventID'); $controls += $txtEv
        Set-Rect $txtEv 88 100 190 20; Set-ControlTypography $txtEv 9 $false; $txtEv.BackColor = $COLOR_WHITE; $txtEv.ForeColor = $COLOR_TEXT_PRIMARY

        $lblDoc = $designer.Controls.Item('lblDocumentID'); $controls += $lblDoc
        Set-Rect $lblDoc 296 102 84 18; Set-ControlTypography $lblDoc 9 $false; $lblDoc.ForeColor = $COLOR_TEXT_PRIMARY; $lblDoc.BackStyle = 0

        $txtDoc = $designer.Controls.Item('txtDocumentID'); $controls += $txtDoc
        Set-Rect $txtDoc 384 100 190 20; Set-ControlTypography $txtDoc 9 $false; $txtDoc.BackColor = $COLOR_WHITE; $txtDoc.ForeColor = $COLOR_TEXT_PRIMARY

        $lblSum = $designer.Controls.Item('lblSummary'); $controls += $lblSum
        Set-Rect $lblSum 14 128 736 18; Set-ControlTypography $lblSum 9 $true; $lblSum.ForeColor = $COLOR_TEXT_PRIMARY; $lblSum.BackStyle = 0

        $lblHead = Ensure-DesignerControl $designer 'Forms.Label.1' 'lblTimelineHeader'; $controls += $lblHead
        Set-Rect $lblHead 14 150 736 16; Set-ControlTypography $lblHead 8.5 $true; $lblHead.ForeColor = $COLOR_TEXT_MUTED; $lblHead.BackStyle = 0
        $lblHead.Caption = 'Раздел | Дата | Тип / Код | Детали | ID'

        $lstTimeline = Ensure-DesignerControl $designer 'Forms.ListBox.1' 'lstTimeline'; $controls += $lstTimeline
        Set-Rect $lstTimeline 14 168 736 170; Set-ControlTypography $lstTimeline 9 $false
        $lstTimeline.BackColor = $COLOR_WHITE; $lstTimeline.ForeColor = $COLOR_TEXT_PRIMARY
        $lstTimeline.ColumnCount = 5; $lstTimeline.ColumnHeads = $false
        $lstTimeline.ColumnWidths = '82 pt;92 pt;135 pt;275 pt;125 pt'
        $lstTimeline.IntegralHeight = $false; $lstTimeline.BorderStyle = 1

        $txtTimeline = $designer.Controls.Item('txtTimeline'); $controls += $txtTimeline
        Set-Rect $txtTimeline 14 346 736 128; Set-ControlTypography $txtTimeline 9 $false
        $txtTimeline.BackColor = $COLOR_WHITE; $txtTimeline.ForeColor = $COLOR_TEXT_PRIMARY
        $txtTimeline.Locked = $true; $txtTimeline.MultiLine = $true; $txtTimeline.ScrollBars = 3; $txtTimeline.EnterKeyBehavior = $true; $txtTimeline.WordWrap = $true

        $lblRO = $designer.Controls.Item('lblReadOnly'); $controls += $lblRO
        Set-Rect $lblRO 14 482 736 18; Set-ControlTypography $lblRO 8.5 $false; $lblRO.ForeColor = $COLOR_TEXT_MUTED; $lblRO.BackStyle = 0

        $btnOpenDoc = $designer.Controls.Item('btnOpenDocument'); $controls += $btnOpenDoc
        Set-Rect $btnOpenDoc 14 508 145 28; Set-ButtonPalette $btnOpenDoc $true

        $btnRepeat = $designer.Controls.Item('btnRepeatExport'); $controls += $btnRepeat
        Set-Rect $btnRepeat 167 508 145 28; Set-ButtonPalette $btnRepeat $false

        $btnCorr = $designer.Controls.Item('btnPrepareCorrection'); $controls += $btnCorr
        Set-Rect $btnCorr 320 508 175 28; Set-ButtonPalette $btnCorr $false

        $btnClose = $designer.Controls.Item('btnClose'); $controls += $btnClose
        Set-Rect $btnClose 650 508 100 28; Set-ButtonPalette $btnClose $false

        $code = @'
Option Explicit

Private mEmployeeID As String
Private mReport As String
Private mTimelineRows As Collection

Private Sub UserForm_Initialize()
    Me.Caption = t("history.center.title", "Personnel history and documents")
    lblDescription.Caption = t("history.center.description", "Search and review saved personnel history without changing registries.")
    lblEmployeeQuery.Caption = t("history.center.employee_query", "Employee search")
    lblEventID.Caption = t("history.center.event_id", "EventID")
    lblDocumentID.Caption = t("history.center.document_id", "DocumentID")
    lblTimelineHeader.Caption = t("history.center.columns_header", "Раздел | Дата | Тип / Код | Детали | ID")
    lblReadOnly.Caption = t("history.center.read_only", "Read-only view: actions run only after an explicit click.")
    btnSearch.Caption = t("history.center.search", "Find")
    btnOpenDocument.Caption = t("history.center.open_document", "Open document")
    btnRepeatExport.Caption = t("history.center.repeat_export", "Repeat export")
    btnPrepareCorrection.Caption = t("history.center.prepare_correction", "Prepare correction")
    btnClose.Caption = t("history.center.close", "Close")
    lblSummary.Caption = t("history.center.not_loaded", "Not loaded.")
    lstTimeline.Clear
    Set mTimelineRows = New Collection
    txtTimeline.Text = t("history.center.select_hint", "Выберите строку из таблицы — EventID и DocumentID подставятся автоматически.")
    mEmployeeID = vbNullString
    mReport = vbNullString
End Sub

Private Sub txtEmployeeQuery_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        btnSearch_Click
    End If
End Sub

Private Sub btnSearch_Click()
    On Error GoTo Failed
    mEmployeeID = mdlPersonnelHistoryCenter.ResolvePersonnelHistoryEmployeeID(Trim$(txtEmployeeQuery.Text))
    mReport = mdlPersonnelHistoryCenter.BuildPersonnelHistoryCenterReport(Trim$(txtEmployeeQuery.Text), Trim$(txtEventID.Text), Trim$(txtDocumentID.Text))
    PopulateTimelineList
    txtTimeline.Text = mReport
    lblSummary.Caption = Replace$(Split(mReport, vbCrLf)(UBound(Split(mReport, vbCrLf))), "SUMMARY | ", vbNullString)
    Exit Sub
Failed:
    mEmployeeID = vbNullString
    mReport = vbNullString
    lstTimeline.Clear
    Set mTimelineRows = New Collection
    txtTimeline.Text = vbNullString
    lblSummary.Caption = tf("history.center.action_failed", "History search failed: {error}", "{error}", Err.Description)
End Sub

Private Sub PopulateTimelineList()
    Dim item As Object
    Dim rowIdx As Long
    Dim idText As String

    lstTimeline.Clear
    Set mTimelineRows = mdlPersonnelHistoryCenter.GetPersonnelHistoryRows(Trim$(txtEmployeeQuery.Text), Trim$(txtEventID.Text), Trim$(txtDocumentID.Text))
    For Each item In mTimelineRows
        idText = CStr(item("document_id"))
        If Len(idText) = 0 Then idText = CStr(item("event_id"))
        lstTimeline.AddItem CStr(item("kind"))
        rowIdx = lstTimeline.ListCount - 1
        lstTimeline.List(rowIdx, 1) = CStr(item("date_text"))
        lstTimeline.List(rowIdx, 2) = CStr(item("title"))
        lstTimeline.List(rowIdx, 3) = CStr(item("details"))
        lstTimeline.List(rowIdx, 4) = idText
    Next item
End Sub

Private Sub lstTimeline_Click()
    Dim idx As Long
    Dim item As Object

    idx = lstTimeline.ListIndex
    If idx < 0 Or mTimelineRows Is Nothing Then Exit Sub
    If idx + 1 > mTimelineRows.Count Then Exit Sub
    Set item = mTimelineRows(idx + 1)
    txtEventID.Text = CStr(item("event_id"))
    txtDocumentID.Text = CStr(item("document_id"))
    txtTimeline.Text = CStr(item("raw_line"))
End Sub

Private Sub lstTimeline_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim idx As Long
    Dim item As Object

    idx = lstTimeline.ListIndex
    If idx < 0 Or mTimelineRows Is Nothing Then Exit Sub
    If idx + 1 > mTimelineRows.Count Then Exit Sub
    Set item = mTimelineRows(idx + 1)
    lstTimeline_Click
    If Len(Trim$(CStr(item("document_id")))) > 0 Or StrComp(CStr(item("kind")), "Документ", vbTextCompare) = 0 Then
        btnOpenDocument_Click
    End If
End Sub

Private Function EnsureEmployeeLoaded() As Boolean
    On Error GoTo Failed
    If Len(mEmployeeID) = 0 Then
        mEmployeeID = mdlPersonnelHistoryCenter.ResolvePersonnelHistoryEmployeeID(Trim$(txtEmployeeQuery.Text))
        mReport = mdlPersonnelHistoryCenter.BuildPersonnelHistoryCenterReport(Trim$(txtEmployeeQuery.Text), Trim$(txtEventID.Text), Trim$(txtDocumentID.Text))
        PopulateTimelineList
        txtTimeline.Text = mReport
    End If
    EnsureEmployeeLoaded = (Len(mEmployeeID) > 0)
    Exit Function
Failed:
    lblSummary.Caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.Description)
End Function

Private Sub btnOpenDocument_Click()
    On Error GoTo Failed
    If Not EnsureEmployeeLoaded Then Exit Sub
    mdlPersonnelHistoryCenter.OpenPersonnelHistoryDocument mEmployeeID, Trim$(txtEventID.Text), Trim$(txtDocumentID.Text)
    lblSummary.Caption = t("history.center.action_done", "Document opened.")
    Exit Sub
Failed:
    lblSummary.Caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.Description)
End Sub

Private Sub btnRepeatExport_Click()
    On Error GoTo Failed
    If Not EnsureEmployeeLoaded Then Exit Sub
    lblSummary.Caption = mdlPersonnelHistoryCenter.RepeatPersonnelHistoryExport(mEmployeeID, Trim$(txtEventID.Text))
    Exit Sub
Failed:
    lblSummary.Caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.Description)
End Sub

Private Sub btnPrepareCorrection_Click()
    On Error GoTo Failed
    If Not EnsureEmployeeLoaded Then Exit Sub
    mdlPersonnelHistoryCenter.PreparePersonnelHistoryCorrectionFromCenter mEmployeeID, Trim$(txtEventID.Text)
    lblSummary.Caption = t("history.center.action_done", "Correction is prepared for review.")
    Exit Sub
Failed:
    lblSummary.Caption = tf("history.center.action_failed", "History action failed: {error}", "{error}", Err.Description)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
'@
        Set-FormCodeText -FormComponent $comp -CodeText $code
    } finally {
        foreach ($c in $controls) { Release-ComObject $c }
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Upgrade-GroupedPersonnelOrderWizardForm {
    param([object]$Workbook)
    $comp = $null
    $designer = $null
    $controls = @()
    try {
        $comp = $Workbook.VBProject.VBComponents.Item('frmGroupedPersonnelOrderWizard')
        $designer = $comp.Designer
        $comp.Properties.Item('Width').Value = 780
        $comp.Properties.Item('Height').Value = 610
        $comp.Properties.Item('BackColor').Value = $COLOR_BG_SLATE
        $comp.Properties.Item('StartUpPosition').Value = 1

        $lblTitle = $designer.Controls.Item('lblTitle'); $controls += $lblTitle
        Set-Rect $lblTitle 14 10 736 24; Set-ControlTypography $lblTitle 13 $true; $lblTitle.ForeColor = $COLOR_TEXT_PRIMARY; $lblTitle.BackStyle = 0

        $lblDesc = $designer.Controls.Item('lblDescription'); $controls += $lblDesc
        Set-Rect $lblDesc 14 36 736 28; Set-ControlTypography $lblDesc 9 $false; $lblDesc.ForeColor = $COLOR_TEXT_MUTED; $lblDesc.BackStyle = 0; $lblDesc.WordWrap = $true

        $lblEvents = Ensure-DesignerControl $designer 'Forms.Label.1' 'lblEventsList'; $controls += $lblEvents
        Set-Rect $lblEvents 14 68 540 18; Set-ControlTypography $lblEvents 9 $true; $lblEvents.ForeColor = $COLOR_TEXT_PRIMARY; $lblEvents.BackStyle = 0
        $lblEvents.Caption = 'Сохранённые кадровые события (отметьте нужные или оставьте все снятыми для полного приказа)'

        $btnSelectAll = Ensure-DesignerControl $designer 'Forms.CommandButton.1' 'btnSelectAll'; $controls += $btnSelectAll
        Set-Rect $btnSelectAll 566 64 90 24; Set-ButtonPalette $btnSelectAll $false; $btnSelectAll.Caption = 'Выбрать все'

        $btnClear = Ensure-DesignerControl $designer 'Forms.CommandButton.1' 'btnClearSelection'; $controls += $btnClear
        Set-Rect $btnClear 662 64 88 24; Set-ButtonPalette $btnClear $false; $btnClear.Caption = 'Снять выбор'

        $lstEvents = Ensure-DesignerControl $designer 'Forms.ListBox.1' 'lstEvents'; $controls += $lstEvents
        Set-Rect $lstEvents 14 92 736 140; Set-ControlTypography $lstEvents 9 $false
        $lstEvents.BackColor = $COLOR_WHITE; $lstEvents.ForeColor = $COLOR_TEXT_PRIMARY
        $lstEvents.ColumnCount = 5; $lstEvents.ColumnHeads = $false
        $lstEvents.ColumnWidths = '205 pt;105 pt;75 pt;75 pt;160 pt'
        $lstEvents.MultiSelect = 1
        $lstEvents.ListStyle = 1
        $lstEvents.IntegralHeight = $false; $lstEvents.BorderStyle = 1

        $lblSel = $designer.Controls.Item('lblSelection'); $controls += $lblSel
        Set-Rect $lblSel 14 242 145 18; Set-ControlTypography $lblSel 9 $false; $lblSel.ForeColor = $COLOR_TEXT_PRIMARY; $lblSel.BackStyle = 0

        $txtIds = $designer.Controls.Item('txtEventIDs'); $controls += $txtIds
        Set-Rect $txtIds 164 240 480 20; Set-ControlTypography $txtIds 9 $false; $txtIds.BackColor = $COLOR_WHITE; $txtIds.ForeColor = $COLOR_TEXT_PRIMARY

        $btnPrev = $designer.Controls.Item('btnPreview'); $controls += $btnPrev
        Set-Rect $btnPrev 652 238 98 24; Set-ButtonPalette $btnPrev $false

        $lblSum = $designer.Controls.Item('lblSummary'); $controls += $lblSum
        Set-Rect $lblSum 14 270 736 18; Set-ControlTypography $lblSum 9 $true; $lblSum.ForeColor = $COLOR_TEXT_PRIMARY; $lblSum.BackStyle = 0

        $txtRep = $designer.Controls.Item('txtReport'); $controls += $txtRep
        Set-Rect $txtRep 14 294 736 204; Set-ControlTypography $txtRep 9 $false
        $txtRep.BackColor = $COLOR_WHITE; $txtRep.ForeColor = $COLOR_TEXT_PRIMARY
        $txtRep.Locked = $true; $txtRep.MultiLine = $true; $txtRep.ScrollBars = 3; $txtRep.EnterKeyBehavior = $true; $txtRep.WordWrap = $false

        $lblRO = $designer.Controls.Item('lblReadOnly'); $controls += $lblRO
        Set-Rect $lblRO 14 506 736 18; Set-ControlTypography $lblRO 8.5 $false; $lblRO.ForeColor = $COLOR_TEXT_MUTED; $lblRO.BackStyle = 0

        $btnExp = $designer.Controls.Item('btnExport'); $controls += $btnExp
        Set-Rect $btnExp 14 532 170 28; Set-ButtonPalette $btnExp $true

        $btnClose = $designer.Controls.Item('btnClose'); $controls += $btnClose
        Set-Rect $btnClose 650 532 100 28; Set-ButtonPalette $btnClose $false

        $code = @'
Option Explicit

Private mUpdatingSelection As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = t("personnel.grouped.title", "Единый кадровый приказ")
    lblDescription.Caption = t("personnel.grouped.description", "Выберите сохранённые EventID через запятую. Порядок строк и параграфов будет сохранён.")
    lblEventsList.Caption = t("personnel.grouped.events_list", "Сохранённые кадровые события (отметьте нужные или оставьте все снятыми для полного приказа)")
    btnSelectAll.Caption = t("personnel.grouped.select_all", "Выбрать все")
    btnClearSelection.Caption = t("personnel.grouped.clear_selection", "Снять выбор")
    lblSelection.Caption = t("personnel.grouped.selection", "EventID (необязательно)")
    lblReadOnly.Caption = t("personnel.grouped.read_only", "Проверка не изменяет реестры; экспорт блокируется при неполной записи.")
    btnPreview.Caption = t("personnel.grouped.preview", "Проверить")
    btnExport.Caption = t("personnel.grouped.export", "Сформировать DOCX")
    btnClose.Caption = t("common.close", "Закрыть")
    lblSummary.Caption = t("personnel.grouped.not_loaded", "Проверка ещё не запускалась.")
    txtReport.Text = vbNullString
    PopulateSelectableEvents ""
End Sub

Private Sub PopulateSelectableEvents(ByVal preserveCsv As String)
    Dim items As Collection
    Dim item As Object
    Dim rowIdx As Long
    Dim fioText As String
    Dim selectedSet As Object
    Dim token As Variant
    Dim eventIdText As String

    mUpdatingSelection = True
    lstEvents.Clear
    Set selectedSet = CreateObject("Scripting.Dictionary")
    selectedSet.CompareMode = vbTextCompare
    If Len(Trim$(preserveCsv)) > 0 Then
        For Each token In Split(preserveCsv, ",")
            eventIdText = Trim$(CStr(token))
            If eventIdText <> "" Then selectedSet(eventIdText) = True
        Next token
    End If

    On Error Resume Next
    Set items = mdlGroupedPersonnelOrderExport.ListSelectableGroupedEvents()
    On Error GoTo 0
    If Not items Is Nothing Then
        For Each item In items
            fioText = CStr(item("fio"))
            If Len(fioText) = 0 Then fioText = CStr(item("employee_id"))
            lstEvents.AddItem fioText
            rowIdx = lstEvents.ListCount - 1
            lstEvents.List(rowIdx, 1) = CStr(item("event_type_label"))
            lstEvents.List(rowIdx, 2) = CStr(item("event_date"))
            lstEvents.List(rowIdx, 3) = CStr(item("status"))
            eventIdText = CStr(item("event_id"))
            lstEvents.List(rowIdx, 4) = eventIdText
            If selectedSet.Exists(eventIdText) Then lstEvents.Selected(rowIdx) = True
        Next item
    End If
    mUpdatingSelection = False
End Sub

Private Sub SyncSelectedEventIDs()
    Dim i As Long
    Dim joined As String
    Dim evId As String

    For i = 0 To lstEvents.ListCount - 1
        If lstEvents.Selected(i) Then
            evId = Trim$(CStr(lstEvents.List(i, 4)))
            If evId <> "" Then
                If joined <> "" Then joined = joined & ","
                joined = joined & evId
            End If
        End If
    Next i
    txtEventIDs.Text = joined
End Sub

Private Sub lstEvents_Change()
    If mUpdatingSelection Then Exit Sub
    SyncSelectedEventIDs
End Sub

Private Sub btnSelectAll_Click()
    Dim i As Long
    mUpdatingSelection = True
    For i = 0 To lstEvents.ListCount - 1
        lstEvents.Selected(i) = True
    Next i
    mUpdatingSelection = False
    SyncSelectedEventIDs
End Sub

Private Sub btnClearSelection_Click()
    Dim i As Long
    mUpdatingSelection = True
    For i = 0 To lstEvents.ListCount - 1
        lstEvents.Selected(i) = False
    Next i
    mUpdatingSelection = False
    SyncSelectedEventIDs
End Sub

Private Sub btnPreview_Click()
    Dim rawReport As String
    On Error GoTo Failed
    rawReport = mdlGroupedPersonnelOrderExport.BuildGroupedPersonnelOrderReport(Trim$(txtEventIDs.Text))
    txtReport.Text = mdlGroupedPersonnelOrderExport.FormatGroupedOrderReportForUi(rawReport)
    If Left$(rawReport, 3) = "OK|" Then
        lblSummary.Caption = t("personnel.grouped.valid", "Данные готовы к формированию DOCX.")
    Else
        lblSummary.Caption = t("personnel.grouped.invalid", "Есть ошибки. Исправьте строки, отмеченные в отчёте.")
    End If
    Exit Sub
Failed:
    lblSummary.Caption = tf("personnel.grouped.failed", "Проверка не выполнена: {error}", "{error}", Err.Description)
    txtReport.Text = vbNullString
End Sub

Private Sub btnExport_Click()
    Dim outputPath As String
    Dim rawReport As String
    Dim currentSelection As String
    On Error GoTo Failed
    currentSelection = Trim$(txtEventIDs.Text)
    outputPath = mdlGroupedPersonnelOrderExport.ExportGroupedPersonnelOrder(currentSelection)
    lblSummary.Caption = tf("personnel.grouped.exported", "DOCX сформирован: {path}", "{path}", outputPath)
    rawReport = mdlGroupedPersonnelOrderExport.BuildGroupedPersonnelOrderReport(currentSelection)
    txtReport.Text = mdlGroupedPersonnelOrderExport.FormatGroupedOrderReportForUi(rawReport)
    PopulateSelectableEvents currentSelection
    Exit Sub
Failed:
    lblSummary.Caption = tf("personnel.grouped.failed", "Экспорт не выполнен: {error}", "{error}", Err.Description)
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
'@
        Set-FormCodeText -FormComponent $comp -CodeText $code
    } finally {
        foreach ($c in $controls) { Release-ComObject $c }
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Apply-StageBContainerTheme {
    param([object]$Container)
    foreach ($ctrl in $Container.Controls) {
        try {
            $typeName = [Microsoft.VisualBasic.Information]::TypeName($ctrl)
            if ($typeName -match 'Page') { continue }
            if ($typeName -match 'Label') {
                Set-ControlTypography $ctrl 0 $null
                try {
                    if ([string]$ctrl.Name -match '^(lblDescription|lbl_search_matches_hint|lbl_hint_|lblReadOnly)') {
                        $ctrl.ForeColor = $COLOR_TEXT_MUTED
                    } else {
                        $ctrl.ForeColor = $COLOR_TEXT_PRIMARY
                    }
                    $ctrl.BackStyle = 0
                } catch {}
            } elseif ($typeName -match 'TextBox|ComboBox|ListBox') {
                Set-ControlTypography $ctrl 0 $null
                try {
                    $ctrl.BackColor = $COLOR_WHITE
                    $ctrl.ForeColor = $COLOR_TEXT_PRIMARY
                } catch {}
            } elseif ($typeName -match 'CheckBox|OptionButton') {
                Set-ControlTypography $ctrl 0 $null
                try {
                    $ctrl.ForeColor = $COLOR_TEXT_PRIMARY
                    $ctrl.BackStyle = 0
                } catch {}
            } elseif ($typeName -match 'CommandButton') {
                Set-ControlTypography $ctrl 0 $null
            } elseif ($typeName -match 'Frame') {
                Set-ControlTypography $ctrl 0 $null
                try { $ctrl.BackColor = $COLOR_BG_SLATE; $ctrl.ForeColor = $COLOR_TEXT_PRIMARY } catch {}
                Apply-StageBContainerTheme -Container $ctrl
            } elseif ($typeName -match 'MultiPage') {
                Set-ControlTypography $ctrl 0 $null
                try { $ctrl.BackColor = $COLOR_BG_SLATE; $ctrl.ForeColor = $COLOR_TEXT_PRIMARY } catch {}
                foreach ($page in $ctrl.Pages) {
                    try { Apply-StageBContainerTheme -Container $page } finally { Release-ComObject $page }
                }
            }
        } finally {
            Release-ComObject $ctrl
        }
    }
}

function Upgrade-PersonnelActionWizardV2Form {
    param([object]$Workbook, [string]$SourceFrmPath)
    $comp = $null
    $designer = $null
    $fraWizard = $null
    $fraMenu = $null
    $controls = @()
    try {
        $comp = $Workbook.VBProject.VBComponents.Item('frmPersonnelActionWizardV2')
        $designer = $comp.Designer
        $comp.Properties.Item('BackColor').Value = $COLOR_BG_SLATE

        $fraWizard = $designer.Controls.Item('fraWizard')
        $fraMenu = $designer.Controls.Item('fraActionMenu')
        $fraWizard.BackColor = $COLOR_BG_SLATE
        $fraMenu.BackColor = $COLOR_BG_SLATE

        $lblOrder = $fraWizard.Controls.Item('lbl_section_order'); $controls += $lblOrder
        if ([convert]::ToDouble($lblOrder.Top) -lt 120) {
            $curFormHeight = [convert]::ToSingle($comp.Properties.Item('Height').Value)
            $comp.Properties.Item('Height').Value = [float]($curFormHeight + 56)
            $fraWizard.Height = [convert]::ToSingle($fraWizard.Height) + 56
            foreach ($ctrl in $fraWizard.Controls) {
                try {
                    if ($ctrl.Name -notin @('lbl_search_matches_hint', 'lst_search_matches', 'txt_employee_id') -and ([convert]::ToSingle($ctrl.Top) -ge 80)) {
                        $ctrl.Top = [float]([convert]::ToSingle($ctrl.Top) + 56)
                    }
                } finally {
                    Release-ComObject $ctrl
                }
            }
        }

        $txtEmpId = $fraWizard.Controls.Item('txt_employee_id'); $controls += $txtEmpId
        $txtEmpId.Visible = $false

        $lblHint = Ensure-DesignerControl $fraWizard 'Forms.Label.1' 'lbl_search_matches_hint'; $controls += $lblHint
        Set-Rect $lblHint 12 80 110 24
        Set-ControlTypography $lblHint 8.5 $false
        $lblHint.ForeColor = $COLOR_TEXT_MUTED; $lblHint.BackStyle = 0; $lblHint.WordWrap = $true
        $lblHint.Caption = 'Совпадения (нажмите для выбора)'

        $lstMatches = Ensure-DesignerControl $fraWizard 'Forms.ListBox.1' 'lst_search_matches'; $controls += $lstMatches
        Set-Rect $lstMatches 124 80 610 52
        Set-ControlTypography $lstMatches 9 $false
        $lstMatches.BackColor = $COLOR_WHITE; $lstMatches.ForeColor = $COLOR_TEXT_PRIMARY
        $lstMatches.ColumnCount = 4; $lstMatches.ColumnHeads = $false
        $lstMatches.ColumnWidths = '240 pt;110 pt;110 pt;130 pt'
        $lstMatches.IntegralHeight = $false; $lstMatches.BorderStyle = 1

        foreach ($name in @('btnImportResponse', 'btnLicenseStatus')) {
            $b = $fraWizard.Controls.Item($name); $controls += $b; Set-ButtonPalette $b $true
        }
        foreach ($name in @('btnExportRequest', 'btnClose')) {
            $b = $fraWizard.Controls.Item($name); $controls += $b; Set-ButtonPalette $b $false
        }
        $mp = $fraWizard.Controls.Item('mpAction'); $controls += $mp
        $pgPrev = $mp.Pages.Item('pgPreview'); $controls += $pgPrev
        $bConf = $pgPrev.Controls.Item('btnPreviewConfirm'); $controls += $bConf; Set-ButtonPalette $bConf $true
        $bCanc = $pgPrev.Controls.Item('btnPreviewCancel'); $controls += $bCanc; Set-ButtonPalette $bCanc $false
        foreach ($name in @('menuEnrollment', 'menuTransfer', 'menuExclusion', 'menuHistory', 'menuClose')) {
            $b = $fraMenu.Controls.Item($name); $controls += $b; Set-ButtonPalette $b $false
        }

        Apply-StageBContainerTheme -Container $designer

        $baseCode = Read-VbaFormCode -Path $SourceFrmPath
        if ($baseCode -notmatch 'mSearchMatchesList') {
            $baseCode = $baseCode.Replace(
                "Private WithEvents mSearchText As MSForms.TextBox",
                "Private WithEvents mSearchText As MSForms.TextBox`r`nPrivate WithEvents mSearchMatchesList As MSForms.ListBox`r`nPrivate mSyncingSearchList As Boolean"
            )
            $baseCode = $baseCode.Replace(
                'Set mSearchText = FindDesignerControl("txt_search")',
                "Set mSearchText = FindDesignerControl(`"txt_search`")`r`n    Set mSearchMatchesList = FindDesignerControl(`"lst_search_matches`")"
            )
            $baseCode = $baseCode.Replace(
                'SetDesignerCaption "lbl_search_results", "personnel.wizard.search_results", "Результат поиска"',
                "SetDesignerCaption `"lbl_search_results`", `"personnel.wizard.search_results`", `"Результат поиска`"`r`n    SetDesignerCaption `"lbl_search_matches_hint`", `"personnel.wizard.matches_hint`", `"Совпадения (нажмите для выбора)`""
            )
            $baseCode = $baseCode.Replace(
                "    If Len(query) < 2 Then`r`n        SetText `"search_results`", `"`"`r`n        Exit Sub`r`n    End If",
                "    If Len(query) < 2 Then`r`n        SetText `"search_results`", `"`"`r`n        ClearSearchMatchesList`r`n        Exit Sub`r`n    End If"
            )
            $baseCode = $baseCode.Replace(
                "    SetText `"search_results`", resultText`r`nEnd Sub",
                "    SetText `"search_results`", resultText`r`n    PopulateSearchMatchesList mSearchMatches`r`nEnd Sub"
            )
            $baseCode = $baseCode.Replace(
                "    ElseIf mSearchMatches.count = 0 And Trim`$(TextOf(`"search`")) <> `"`" Then`r`n        SetText `"search_results`", `"`"`r`n        SetText `"status`", t(`"personnel.wizard.search_empty`", `"Сотрудник не найден.`")`r`n    ElseIf mSearchMatches.count > 1 Then`r`n        SetText `"search_results`", resultText`r`n        SetText `"status`", t(`"personnel.wizard.search_refine`", `"Несколько совпадений: уточните поиск личным или табельным номером.`")`r`n    End If",
                "    ElseIf mSearchMatches.count = 0 And Trim`$(TextOf(`"search`")) <> `"`" Then`r`n        SetText `"search_results`", `"`"`r`n        ClearSearchMatchesList`r`n        SetText `"status`", t(`"personnel.wizard.search_empty`", `"Сотрудник не найден.`")`r`n    ElseIf mSearchMatches.count > 1 Then`r`n        SetText `"search_results`", resultText`r`n        PopulateSearchMatchesList mSearchMatches`r`n        SetText `"status`", t(`"personnel.wizard.search_refine`", `"Несколько совпадений: уточните поиск личным или табельным номером.`")`r`n    End If"
            )
            $baseCode = $baseCode.Replace(
                "    If mSearchMatches.count = 1 Then`r`n        Set firstMatch = mSearchMatches(1)`r`n        SetText `"search_results`", resultText",
                "    If mSearchMatches.count = 1 Then`r`n        Set firstMatch = mSearchMatches(1)`r`n        SetText `"search_results`", resultText`r`n        PopulateSearchMatchesList mSearchMatches"
            )
            $searchMatchHandlers = @'

Private Sub ClearSearchMatchesList()
    If mSearchMatchesList Is Nothing Then Exit Sub
    mSyncingSearchList = True
    mSearchMatchesList.Clear
    mSyncingSearchList = False
End Sub

Private Sub PopulateSearchMatchesList(ByVal matches As Collection)
    Dim item As Object
    Dim rowIdx As Long

    If mSearchMatchesList Is Nothing Then Exit Sub
    mSyncingSearchList = True
    mSearchMatchesList.Clear
    If Not matches Is Nothing Then
        For Each item In matches
            mSearchMatchesList.AddItem CStr(item("fio"))
            rowIdx = mSearchMatchesList.ListCount - 1
            mSearchMatchesList.List(rowIdx, 1) = CStr(item("personal_number"))
            mSearchMatchesList.List(rowIdx, 2) = CStr(item("table_number"))
            mSearchMatchesList.List(rowIdx, 3) = CStr(item("employee_id"))
        Next item
    End If
    mSyncingSearchList = False
End Sub

Private Sub SelectSearchMatchAt(ByVal rowIndex As Long)
    Dim selectedEmployeeID As String

    If mSyncingSearchList Or mSearchMatchesList Is Nothing Then Exit Sub
    If rowIndex < 0 Or rowIndex >= mSearchMatchesList.ListCount Then Exit Sub
    selectedEmployeeID = Trim$(CStr(mSearchMatchesList.List(rowIndex, 3)))
    If selectedEmployeeID = "" Then Exit Sub

    If mPreviewState <> "EDITING" And mPreviewState <> "SAVED" Then CancelPreviewInternal False
    SetText "employee_id", selectedEmployeeID
    WriteValues
    If mdlPersonnelEvents.LoadPersonnelWizardCurrentState() Then
        LoadValues
        mLoadedSignature = CurrentSignature
        SetText "status", t("personnel.wizard.employee_loaded", "Карточка сотрудника загружена.")
    Else
        SetText "status", CStr(Application.StatusBar)
    End If
End Sub

Private Sub mSearchMatchesList_Click()
    SelectSearchMatchAt mSearchMatchesList.ListIndex
End Sub

Private Sub mSearchMatchesList_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        SelectSearchMatchAt mSearchMatchesList.ListIndex
    End If
End Sub
'@
            $baseCode = $baseCode.TrimEnd("`r", "`n") + "`r`n" + $searchMatchHandlers.TrimStart("`r", "`n")
        }
        Set-FormCodeText -FormComponent $comp -CodeText $baseCode
    } finally {
        foreach ($c in $controls) { Release-ComObject $c }
        Release-ComObject $fraMenu
        Release-ComObject $fraWizard
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Upgrade-EnrollmentWizardV2Form {
    param([object]$Workbook, [string]$SourceFrmPath)
    $comp = $null
    $designer = $null
    $controls = @()
    try {
        $comp = $Workbook.VBProject.VBComponents.Item('frmEnrollmentWizardV2')
        $designer = $comp.Designer
        $comp.Properties.Item('BackColor').Value = $COLOR_BG_SLATE

        Apply-StageBContainerTheme -Container $designer

        $btnClose = $designer.Controls.Item('btnClose'); $controls += $btnClose
        $btnClose.Height = 28
        Set-ButtonPalette $btnClose $false

        foreach ($name in @('btnSaveCardDynamic', 'btnExportPackageDynamic')) {
            $b = $designer.Controls.Item($name); $controls += $b; Set-ButtonPalette $b $true
        }
        foreach ($name in @('btnCheckDynamic', 'btnSaveContinueDynamic', 'btnSelect', 'btnLoadFromInlineSearchDynamic')) {
            $b = $designer.Controls.Item($name); $controls += $b; Set-ButtonPalette $b $false
        }

        $baseCode = Read-VbaFormCode -Path $SourceFrmPath
        if ($baseCode -notmatch 'enrollment\.tip\.date') {
            $tipBlock = @"
    txtBirthDate.ControlTipText = t("enrollment.tip.date", "Формат даты: ДД.ММ.ГГГГ")
    txtInn.ControlTipText = t("enrollment.tip.inn", "ИНН физического лица: 12 цифр")
    txtSnils.ControlTipText = t("enrollment.tip.snils", "СНИЛС: 11 цифр (XXX-XXX-XXX XX)")
    txtPassportSeries.ControlTipText = t("enrollment.tip.passport_series", "Серия паспорта: 4 цифры")
    txtPassportNumber.ControlTipText = t("enrollment.tip.passport_number", "Номер паспорта: 6 цифр")
    txtPassportCode.ControlTipText = t("enrollment.tip.passport_code", "Код подразделения: XXX-XXX")
End Sub
"@
            $pattern = '(?ms)(Private Sub ApplyDesignerLocalization\(\).*?SetDesignerCaption "lbl___________72"[^\r\n]+\r?\n)End Sub'
            if (-not [regex]::IsMatch($baseCode, $pattern)) {
                throw 'Could not locate ApplyDesignerLocalization End Sub in frmEnrollmentWizardV2.'
            }
            $baseCode = [regex]::Replace($baseCode, $pattern, { param($m) $m.Groups[1].Value + $tipBlock })
        }
        Set-FormCodeText -FormComponent $comp -CodeText $baseCode
    } finally {
        foreach ($c in $controls) { Release-ComObject $c }
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Export-CleanedUserForm {
    param([object]$Workbook, [string]$FormName, [string]$FrmPath)
    $comp = $null
    try {
        $comp = $Workbook.VBProject.VBComponents.Item($FormName)
        [void]$comp.Export($FrmPath)
        $text = Read-Vba1251 -Path $FrmPath
        $text = [regex]::Replace($text, '(?m)^Attribute\s+(?!VB_)\w+\.VB_VarHelpID\s*=\s*-1\r?\n', '')
        $text = $text -replace "\r?\n", "`r`n"
        [IO.File]::WriteAllText($FrmPath, $text, [Text.Encoding]::GetEncoding(1251))
    } finally {
        Release-ComObject $comp
    }
}

function Get-ControlTypeName {
    param([object]$Control)
    $typeName = [Microsoft.VisualBasic.Information]::TypeName($Control)
    $typeMap = @{
        IMdcText = 'TextBox'; TextBoxClass = 'TextBox'
        IMdcList = 'ListBox'; ListBoxClass = 'ListBox'
        IMdcCombo = 'ComboBox'; ComboBoxClass = 'ComboBox'
        IMdcCheckBox = 'CheckBox'; CheckBoxClass = 'CheckBox'
        IMdcLabel = 'Label'; ILabelControl = 'Label'; LabelClass = 'Label'
        IMdcCommandButton = 'CommandButton'; ICommandButton = 'CommandButton'; CommandButtonClass = 'CommandButton'
        IOptionFrame = 'Frame'; IMdcFrame = 'Frame'; FrameClass = 'Frame'
        IMultiPage = 'MultiPage'; IMdcMultiPage = 'MultiPage'; MultiPageClass = 'MultiPage'
        IPage = 'Page'; IMdcPage = 'Page'; PageClass = 'Page'
    }
    if ($typeMap.ContainsKey($typeName)) { return $typeMap[$typeName] }
    return $typeName
}

function Export-SimpleFormLayoutCsv {
    param([object]$Workbook, [string]$FormName, [string]$CsvPath, [ValidateSet('DesignerCols', 'LegacyCols')][string]$Schema)
    $comp = $null
    $designer = $null
    try {
        $comp = $Workbook.VBProject.VBComponents.Item($FormName)
        $designer = $comp.Designer
        $rows = [Collections.Generic.List[object]]::new()
        foreach ($ctrl in $designer.Controls) {
            try {
                $tName = Get-ControlTypeName $ctrl
                $locked = $false; try { $locked = [bool]$ctrl.Locked } catch {}
                $multi = $false; try { $multi = [bool]$ctrl.MultiLine } catch {}
                if ($Schema -eq 'DesignerCols') {
                    [void]$rows.Add([pscustomobject]@{
                        designer_name = [string]$ctrl.Name
                        control_type  = $tName
                        parent        = 'root'
                        left          = [double]$ctrl.Left
                        top           = [double]$ctrl.Top
                        width         = [double]$ctrl.Width
                        height        = [double]$ctrl.Height
                        locked        = $locked
                        multiline     = $multi
                    })
                } else {
                    [void]$rows.Add([pscustomobject]@{
                        Width     = [double]$ctrl.Width
                        Height    = [double]$ctrl.Height
                        Type      = $tName
                        Parent    = 'root'
                        Locked    = $locked
                        Left      = [double]$ctrl.Left
                        Multiline = $multi
                        Name      = [string]$ctrl.Name
                        Top       = [double]$ctrl.Top
                    })
                }
            } finally {
                Release-ComObject $ctrl
            }
        }
        $rows | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8
    } finally {
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Get-ContainerByPath {
    param([object]$Designer, [string]$ContainerPath)
    $tokens = @($ContainerPath -split '/')
    if ($tokens.Count -eq 0 -or $tokens[0] -ne 'root') { throw "Invalid container path: $ContainerPath" }
    $current = $Designer
    for ($index = 1; $index -lt $tokens.Count; $index++) {
        $token = $tokens[$index]
        $next = $null
        try { $next = $current.Controls.Item($token) } catch { $next = $current.Pages.Item($token) }
        $current = $next
    }
    return $current
}

function Export-BaselineFormLayoutCsv {
    param(
        [object]$Workbook,
        [string]$FormName,
        [string]$CsvPath,
        [array]$ExtraAfterControl = @()
    )
    $baseline = @(Import-Csv -LiteralPath $CsvPath)
    $comp = $null
    $designer = $null
    try {
        $comp = $Workbook.VBProject.VBComponents.Item($FormName)
        $designer = $comp.Designer
        $rows = [Collections.Generic.List[object]]::new()
        $seen = @{}

        $emitEntry = {
            param([string]$containerPath, [string]$sourceName, [string]$designerName, [string]$expectedType)
            $container = $null
            $ctrl = $null
            try {
                $container = Get-ContainerByPath -Designer $designer -ContainerPath $containerPath
                if ($expectedType -eq 'Page') { $ctrl = $container.Pages.Item($designerName) }
                else { $ctrl = $container.Controls.Item($designerName) }
                $actualType = Get-ControlTypeName $ctrl
                $cap = ''; try { $cap = [string]$ctrl.Caption } catch {}
                $l = $null; $t = $null; $w = $null; $h = $null
                if ($actualType -ne 'Page') {
                    $l = [double]$ctrl.Left; $t = [double]$ctrl.Top; $w = [double]$ctrl.Width; $h = [double]$ctrl.Height
                }
                [void]$rows.Add([pscustomobject]@{
                    container_path = $containerPath
                    source_name    = $sourceName
                    designer_name  = $designerName
                    control_type   = $actualType
                    caption        = $cap
                    left           = $l
                    top            = $t
                    width          = $w
                    height         = $h
                    visible        = [bool]$ctrl.Visible
                    enabled        = [bool]$ctrl.Enabled
                })
                $seen[$designerName] = $true
            } finally {
                Release-ComObject $ctrl
                if ($container -ne $designer) { Release-ComObject $container }
            }
        }

        foreach ($entry in $baseline) {
            if (-not $seen.ContainsKey($entry.designer_name)) {
                & $emitEntry $entry.container_path $entry.source_name $entry.designer_name $entry.control_type
            }
            foreach ($extra in $ExtraAfterControl) {
                if ($entry.designer_name -eq $extra.After -and -not $seen.ContainsKey($extra.Name)) {
                    & $emitEntry $extra.Container $extra.Name $extra.Name $extra.Type
                }
            }
        }
        $rows | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8
    } finally {
        Release-ComObject $designer
        Release-ComObject $comp
    }
}

function Set-RibbonXmlInWorkbook {
    param([string]$WorkbookFilePath, [string]$XmlFilePath)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tempDir = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrderStageBRibbon-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
    try {
        $zipPath = Join-Path $tempDir 'book.zip'
        Copy-Item -LiteralPath $WorkbookFilePath -Destination $zipPath -Force
        $unpack = Join-Path $tempDir 'unpack'
        Expand-Archive -LiteralPath $zipPath -DestinationPath $unpack -Force
        $customUi = Join-Path $unpack 'customUI'
        New-Item -ItemType Directory -Path $customUi -Force | Out-Null
        Copy-Item -LiteralPath $XmlFilePath -Destination (Join-Path $customUi 'customUI14.xml') -Force
        $relsPath = Join-Path $unpack '_rels\.rels'
        [xml]$rels = Get-Content -LiteralPath $relsPath -Raw
        $ns = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/package/2006/relationships')
        if ($null -eq $rels.SelectSingleNode("//r:Relationship[@Target='customUI/customUI14.xml']", $ns)) {
            $node = $rels.CreateElement('Relationship', 'http://schemas.openxmlformats.org/package/2006/relationships')
            $node.SetAttribute('Id', 'customUIRelID')
            $node.SetAttribute('Type', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility')
            $node.SetAttribute('Target', 'customUI/customUI14.xml')
            [void]$rels.DocumentElement.AppendChild($node)
            $rels.Save($relsPath)
        }
        $outputZip = Join-Path $tempDir 'output.zip'
        $archive = [IO.Compression.ZipFile]::Open($outputZip, [IO.Compression.ZipArchiveMode]::Create)
        try {
            Get-ChildItem -LiteralPath $unpack -Recurse -File | ForEach-Object {
                $entryName = $_.FullName.Substring($unpack.Length + 1).Replace('\', '/')
                [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $_.FullName, $entryName, [IO.Compression.CompressionLevel]::Optimal) | Out-Null
            }
        } finally {
            $archive.Dispose()
        }
        Copy-Item -LiteralPath $outputZip -Destination $WorkbookFilePath -Force
    } finally {
        Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Assert-RibbonXmlEmbedded {
    param([string]$WorkbookFilePath)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($WorkbookFilePath)
    try {
        $entry = $archive.GetEntry('customUI/customUI14.xml')
        if ($null -eq $entry) { throw 'Workbook is missing customUI/customUI14.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $xmlText = $reader.ReadToEnd() } finally { $reader.Dispose() }
        foreach ($needle in @('getScreentip="GetRibbonScreentip"', 'getSupertip="GetRibbonSupertip"', 'openDataIntegrityCenter', 'openPersonnelHistoryCenter', 'openGroupedPersonnelOrder')) {
            if ($xmlText -notmatch [regex]::Escape($needle)) { throw "Embedded customUI14.xml is missing: $needle" }
        }
    } finally {
        $archive.Dispose()
    }
}

function Invoke-StageBUpgradeIntoWorkbook {
    param(
        [string]$TargetWorkbookPath,
        [string]$SrcDir,
        [string]$XmlPath,
        [System.Collections.IDictionary]$LocEntries,
        [bool]$ExportArtifactsToSource
    )
    Add-Type -AssemblyName Microsoft.VisualBasic
    $excel = $null
    $excelProcessId = 0
    $book = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excelProcessId = Get-ExcelProcessId -ExcelApplication $excel
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($TargetWorkbookPath, 0, $false)
        if ($book.ReadOnly) { throw "Workbook opened read-only: $TargetWorkbookPath" }
        if ($book.VBProject.Protection -ne 0) { throw 'VBA project is protected; cannot upgrade Stage B UI.' }

        foreach ($modName in @('ModuleLocalization', 'mdlAttractionPeriodsWordExport', 'mdlGroupedPersonnelOrderExport', 'mdlPersonnelHistoryCenter')) {
            Import-CodeModuleText -Workbook $book -ModuleName $modName -ModulePath (Join-Path $SrcDir ($modName + '.bas'))
        }
        Sync-LocalizationWorksheet -Workbook $book -Entries $LocEntries

        Upgrade-DataIntegrityCenterForm -Workbook $book
        Upgrade-PersonnelHistoryCenterForm -Workbook $book
        Upgrade-GroupedPersonnelOrderWizardForm -Workbook $book
        Upgrade-PersonnelActionWizardV2Form -Workbook $book -SourceFrmPath (Join-Path $SrcDir 'frmPersonnelActionWizardV2.frm')
        Upgrade-EnrollmentWizardV2Form -Workbook $book -SourceFrmPath (Join-Path $SrcDir 'frmEnrollmentWizardV2.frm')

        $book.Save()

        if ($ExportArtifactsToSource) {
            foreach ($formName in @('frmDataIntegrityCenter', 'frmPersonnelHistoryCenter', 'frmGroupedPersonnelOrderWizard', 'frmPersonnelActionWizardV2', 'frmEnrollmentWizardV2')) {
                Export-CleanedUserForm -Workbook $book -FormName $formName -FrmPath (Join-Path $SrcDir ($formName + '.frm'))
            }
            Export-SimpleFormLayoutCsv -Workbook $book -FormName 'frmDataIntegrityCenter' -CsvPath (Join-Path $SrcDir 'frmDataIntegrityCenter.layout.csv') -Schema 'DesignerCols'
            Export-SimpleFormLayoutCsv -Workbook $book -FormName 'frmPersonnelHistoryCenter' -CsvPath (Join-Path $SrcDir 'frmPersonnelHistoryCenter.layout.csv') -Schema 'LegacyCols'
            Export-SimpleFormLayoutCsv -Workbook $book -FormName 'frmGroupedPersonnelOrderWizard' -CsvPath (Join-Path $SrcDir 'frmGroupedPersonnelOrderWizard.layout.csv') -Schema 'LegacyCols'
            Export-BaselineFormLayoutCsv -Workbook $book -FormName 'frmPersonnelActionWizardV2' -CsvPath (Join-Path $SrcDir 'frmPersonnelActionWizardV2.layout.csv') -ExtraAfterControl @(
                @{ After = 'txt_employee_id'; Container = 'root/fraWizard'; Name = 'lbl_search_matches_hint'; Type = 'Label' },
                @{ After = 'lbl_search_matches_hint'; Container = 'root/fraWizard'; Name = 'lst_search_matches'; Type = 'ListBox' }
            )
            Export-BaselineFormLayoutCsv -Workbook $book -FormName 'frmEnrollmentWizardV2' -CsvPath (Join-Path $SrcDir 'frmEnrollmentWizardV2.layout.csv')
        }

        $book.Close($false); Release-ComObject $book; $book = $null
        $excel.Quit(); Release-ComObject $excel; $excel = $null
    } finally {
        if ($null -ne $book) { try { $book.Close($false) } catch {}; Release-ComObject $book }
        if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        Stop-OwnedExcelProcessIfNeeded -ProcessId $excelProcessId
    }
    for ($attempt = 1; $attempt -le 20 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 250 }
    if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained running after Stage B COM operation.' }

    Set-RibbonXmlInWorkbook -WorkbookFilePath $TargetWorkbookPath -XmlFilePath $XmlPath
    Assert-RibbonXmlEmbedded -WorkbookFilePath $TargetWorkbookPath
}

$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)
$resolvedRibbon = (Resolve-Path -LiteralPath $RibbonXmlPath).Path
if (-not $resolvedWorkbook.StartsWith($projectRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
    throw "Workbook must be inside CreateOrder project: $resolvedWorkbook"
}
if (-not $resolvedSource.StartsWith($projectRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
    throw "Source directory must be inside CreateOrder project: $resolvedSource"
}
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close all Office applications before upgrading Stage B UI forms.'
}

$requiredPaths = @(
    $resolvedRibbon,
    (Join-Path $resolvedSource 'ModuleLocalization.bas'),
    (Join-Path $resolvedSource 'mdlAttractionPeriodsWordExport.bas'),
    (Join-Path $resolvedSource 'mdlGroupedPersonnelOrderExport.bas'),
    (Join-Path $resolvedSource 'mdlPersonnelHistoryCenter.bas'),
    (Join-Path $resolvedSource 'frmDataIntegrityCenter.frm'),
    (Join-Path $resolvedSource 'frmPersonnelHistoryCenter.frm'),
    (Join-Path $resolvedSource 'frmGroupedPersonnelOrderWizard.frm'),
    (Join-Path $resolvedSource 'frmPersonnelActionWizardV2.frm'),
    (Join-Path $resolvedSource 'frmPersonnelActionWizardV2.layout.csv'),
    (Join-Path $resolvedSource 'frmEnrollmentWizardV2.frm'),
    (Join-Path $resolvedSource 'frmEnrollmentWizardV2.layout.csv')
)
foreach ($p in $requiredPaths) {
    if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { throw "Missing required Stage B artifact: $p" }
}

$locEntries = Parse-ModuleLocalizationEntries -LocalizationBasPath (Join-Path $resolvedSource 'ModuleLocalization.bas')
if ($locEntries.Count -lt 50) { throw "Parsed unexpectedly few ModuleLocalization entries: $($locEntries.Count)" }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$stagingDir = Join-Path $projectRoot "Trash\stage-b-ui-upgrade-probe-$stamp"
New-Item -ItemType Directory -Path $stagingDir -Force | Out-Null
$stagingWorkbook = Join-Path $stagingDir 'CreateOrder.stageb-probe.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $stagingWorkbook -Force

Write-UpgradeLog INFO 'Running Stage B UI upgrade on disposable staging workbook first.' @{ stagingWorkbook = $stagingWorkbook; locKeys = $locEntries.Count }
Invoke-StageBUpgradeIntoWorkbook -TargetWorkbookPath $stagingWorkbook -SrcDir $resolvedSource -XmlPath $resolvedRibbon -LocEntries $locEntries -ExportArtifactsToSource $false

$backupWorkbook = ''
if (-not $SkipWorkingWorkbook) {
    $backupDir = Join-Path $projectRoot "CreateOrderBackups\stage-b-ui-upgrade-$stamp"
    New-Item -ItemType Directory -Path $backupDir -Force | Out-Null
    $backupWorkbook = Join-Path $backupDir 'CreateOrder.before-stageb-ui.xlsm'
    Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupWorkbook -Force
    foreach ($ext in @('.frm', '.frx', '.layout.csv')) {
        foreach ($formName in @('frmDataIntegrityCenter', 'frmPersonnelHistoryCenter', 'frmGroupedPersonnelOrderWizard', 'frmPersonnelActionWizardV2', 'frmEnrollmentWizardV2')) {
            $srcArt = Join-Path $resolvedSource ($formName + $ext)
            if (Test-Path -LiteralPath $srcArt) { Copy-Item -LiteralPath $srcArt -Destination (Join-Path $backupDir ($formName + $ext)) -Force }
        }
    }
    Write-UpgradeLog INFO 'Created pre-upgrade backup; applying Stage B UI upgrade to working workbook and exporting artifacts.' @{ backup = $backupWorkbook; workbook = $resolvedWorkbook }
    Invoke-StageBUpgradeIntoWorkbook -TargetWorkbookPath $resolvedWorkbook -SrcDir $resolvedSource -XmlPath $resolvedRibbon -LocEntries $locEntries -ExportArtifactsToSource $true
}

Write-Output "STAGE_B_UI_UPGRADE_OK|locKeys=$($locEntries.Count)|staging=$stagingWorkbook|backup=$backupWorkbook"
