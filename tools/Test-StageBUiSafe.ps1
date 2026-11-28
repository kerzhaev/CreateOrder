[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $projectRoot 'CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $projectRoot 'CreateOrder.xlsm.modules' }

function Assert-Condition {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

function Release-ComObject {
    param([object]$Value)
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

if (-not ('StageBUiTestNativeMethods' -as [type])) {
    Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class StageBUiTestNativeMethods {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
}
'@
}

function Get-ExcelProcessId {
    param([Parameter(Mandatory = $true)][object]$ExcelApplication)
    [uint32]$processId = 0
    [void][StageBUiTestNativeMethods]::GetWindowThreadProcessId([IntPtr]$ExcelApplication.Hwnd, [ref]$processId)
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
    if ($process -and $process.ProcessName -eq 'EXCEL') { Stop-Process -Id $ProcessId -Force }
}

function Parse-InvariantDouble {
    param([object]$Raw)
    $s = ([string]$Raw).Trim().Replace(',', '.')
    if ([string]::IsNullOrWhiteSpace($s)) { return 0.0 }
    return [double]::Parse($s, [Globalization.CultureInfo]::InvariantCulture)
}

function Test-LayoutCsvOverlaps {
    param([string]$SrcDir)
    $csvFiles = @(Get-ChildItem -LiteralPath $SrcDir -Filter '*.layout.csv' -File | Sort-Object Name)
    Assert-Condition ($csvFiles.Count -ge 5) "Expected at least 5 .layout.csv files in $SrcDir."
    $eps = 0.1
    $totalRows = 0
    foreach ($file in $csvFiles) {
        $rows = @(Import-Csv -LiteralPath $file.FullName)
        $byParent = @{}
        foreach ($r in $rows) {
            $props = $r.PSObject.Properties.Name
            $ctype = if ('control_type' -in $props) { [string]$r.control_type } else { [string]$r.Type }
            if ($ctype -eq 'Page') { continue }
            if ('visible' -in $props -and [string]::Equals([string]$r.visible, 'False', [StringComparison]::OrdinalIgnoreCase)) { continue }
            $parent = if ('container_path' -in $props) { [string]$r.container_path } else { [string]$r.Parent }
            $name = if ('designer_name' -in $props) { [string]$r.designer_name } else { [string]$r.Name }
            $left = Parse-InvariantDouble $(if ('left' -in $props) { $r.left } else { $r.Left })
            $top = Parse-InvariantDouble $(if ('top' -in $props) { $r.top } else { $r.Top })
            $width = Parse-InvariantDouble $(if ('width' -in $props) { $r.width } else { $r.Width })
            $height = Parse-InvariantDouble $(if ('height' -in $props) { $r.height } else { $r.Height })
            if (-not $byParent.ContainsKey($parent)) { $byParent[$parent] = [Collections.Generic.List[object]]::new() }
            [void]$byParent[$parent].Add([pscustomobject]@{ Name = $name; Left = $left; Top = $top; Width = $width; Height = $height })
            $totalRows++
        }
        foreach ($parentKey in $byParent.Keys) {
            $items = $byParent[$parentKey]
            for ($i = 0; $i -lt $items.Count; $i++) {
                $a = $items[$i]
                for ($j = $i + 1; $j -lt $items.Count; $j++) {
                    $b = $items[$j]
                    $overlaps = ($a.Left -lt ($b.Left + $b.Width - $eps)) -and
                                (($a.Left + $a.Width - $eps) -gt $b.Left) -and
                                ($a.Top -lt ($b.Top + $b.Height - $eps)) -and
                                (($a.Top + $a.Height - $eps) -gt $b.Top)
                    Assert-Condition (-not $overlaps) ("Overlap in $($file.Name) [$parentKey]: $($a.Name) ($($a.Left),$($a.Top),$($a.Width),$($a.Height)) vs $($b.Name) ($($b.Left),$($b.Top),$($b.Width),$($b.Height))")
                }
            }
        }
    }
    return "csvFiles=$($csvFiles.Count);visibleControls=$totalRows"
}

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close Office before running Test-StageBUiSafe.ps1.'
}

$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)
$layoutSummary = Test-LayoutCsvOverlaps -SrcDir $resolvedSource

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDir = Join-Path $projectRoot "Trash\stage-b-ui-test-$stamp"
New-Item -ItemType Directory -Path $testDir -Force | Out-Null
$testWorkbook = Join-Path $testDir 'CreateOrder.stageb-test.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force

$excel = $null
$excelProcessId = 0
$book = $null
$probe = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excelProcessId = Get-ExcelProcessId -ExcelApplication $excel
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($testWorkbook, 0, $false)

    # 1. Verify Design-Time Properties (Segoe UI, ListBoxes, Enrollment btnClose.Height == 28)
    $di = $book.VBProject.VBComponents.Item('frmDataIntegrityCenter').Designer
    try {
        Assert-Condition ([int]$di.Controls.Item('lstFindings').ColumnCount -eq 5) 'frmDataIntegrityCenter.lstFindings must have 5 columns.'
        Assert-Condition ([string]$di.Controls.Item('lstFindings').FontName -eq 'Segoe UI') 'frmDataIntegrityCenter.lstFindings font must be Segoe UI.'
        $null = $di.Controls.Item('lblColumnsHeader')
    } finally { Release-ComObject $di }

    $hc = $book.VBProject.VBComponents.Item('frmPersonnelHistoryCenter').Designer
    try {
        Assert-Condition ([int]$hc.Controls.Item('lstTimeline').ColumnCount -eq 5) 'frmPersonnelHistoryCenter.lstTimeline must have 5 columns.'
        Assert-Condition ([string]$hc.Controls.Item('lstTimeline').FontName -eq 'Segoe UI') 'frmPersonnelHistoryCenter.lstTimeline font must be Segoe UI.'
        $null = $hc.Controls.Item('lblTimelineHeader')
    } finally { Release-ComObject $hc }

    $gp = $book.VBProject.VBComponents.Item('frmGroupedPersonnelOrderWizard').Designer
    try {
        $lstEv = $gp.Controls.Item('lstEvents')
        Assert-Condition ([int]$lstEv.ColumnCount -eq 5) 'frmGroupedPersonnelOrderWizard.lstEvents must have 5 columns.'
        Assert-Condition ([int]$lstEv.MultiSelect -eq 1) 'frmGroupedPersonnelOrderWizard.lstEvents must have MultiSelect=1.'
        Assert-Condition ([int]$lstEv.ListStyle -eq 1) 'frmGroupedPersonnelOrderWizard.lstEvents must have ListStyle=1.'
        Assert-Condition ([string]$lstEv.FontName -eq 'Segoe UI') 'frmGroupedPersonnelOrderWizard.lstEvents font must be Segoe UI.'
        $null = $gp.Controls.Item('lblEventsList')
        $null = $gp.Controls.Item('btnSelectAll')
        $null = $gp.Controls.Item('btnClearSelection')
        Release-ComObject $lstEv
    } finally { Release-ComObject $gp }

    $pa = $book.VBProject.VBComponents.Item('frmPersonnelActionWizardV2').Designer
    try {
        $fw = $pa.Controls.Item('fraWizard')
        $lstM = $fw.Controls.Item('lst_search_matches')
        Assert-Condition ([int]$lstM.ColumnCount -eq 4) 'frmPersonnelActionWizardV2.lst_search_matches must have 4 columns.'
        Assert-Condition ([string]$lstM.FontName -eq 'Segoe UI') 'frmPersonnelActionWizardV2.lst_search_matches font must be Segoe UI.'
        $null = $fw.Controls.Item('lbl_search_matches_hint')
        Release-ComObject $lstM
        Release-ComObject $fw
    } finally { Release-ComObject $pa }

    $en = $book.VBProject.VBComponents.Item('frmEnrollmentWizardV2').Designer
    try {
        $btnClose = $en.Controls.Item('btnClose')
        $btnSave = $en.Controls.Item('btnSaveCardDynamic')
        Assert-Condition ([double]$btnClose.Height -eq 28) "frmEnrollmentWizardV2.btnClose.Height must be 28; got $($btnClose.Height)."
        Assert-Condition ([string]$btnClose.FontName -eq 'Segoe UI') 'frmEnrollmentWizardV2.btnClose font must be Segoe UI.'
        Assert-Condition ([string]$btnSave.FontName -eq 'Segoe UI') 'frmEnrollmentWizardV2.btnSaveCardDynamic font must be Segoe UI.'
        Release-ComObject $btnSave
        Release-ComObject $btnClose
    } finally { Release-ComObject $en }

    # 2. Live VBA Interactivity & Ribbon Callbacks Probe
    $probe = $book.VBProject.VBComponents.Add(1)
    $probe.Name = 'stage_b_ui_probe'
    $probeCode = @'
Option Explicit

Private Function LastRowCol1(ByVal ws As Worksheet) As Long
    LastRowCol1 = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If LastRowCol1 < 1 Then LastRowCol1 = 1
End Function

Private Sub ClearSheets()
    Dim n As Variant
    Dim ws As Worksheet
    Dim lr As Long
    For Each n In Array("Employees", "EmployeeCurrentState", "PersonnelEvents", "PersonnelStateSnapshots", "PaymentAssignments", "DocumentRegistry", "DocumentEventLinks")
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(n))
        On Error GoTo 0
        If Not ws Is Nothing Then
            lr = LastRowCol1(ws)
            If lr >= 2 Then ws.Range("A2:AZ" & CStr(lr)).ClearContents
            Set ws = Nothing
        End If
    Next n
End Sub

Private Sub SetCellByHeader(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal headerName As String, ByVal valText As String)
    Dim c As Long
    Dim lc As Long
    lc = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lc
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value2)), headerName, vbTextCompare) = 0 Then
            ws.Cells(rowNum, c).Value2 = valText
            Exit Sub
        End If
    Next c
    Err.Raise vbObjectError + 940, , "Missing header " & headerName & " on " & ws.Name
End Sub

Public Function RunStageBUiProbe() As String
    Dim wsEmp As Worksheet
    Dim wsCur As Worksheet
    Dim wsEv As Worksheet
    Dim wsSnp As Worksheet
    Dim wsDoc As Worksheet
    Dim tipIds As Variant
    Dim tid As Variant
    Dim st As String
    Dim su As String
    Dim tipCount As Long
    Dim i As Long
    Dim docIdx As Long

    On Error GoTo Failed
    mdlPersonnelEvents.EnsurePersonnelEventInfrastructure
    ClearSheets

    ' A. Ribbon Screentip / Supertip callbacks
    tipIds = Array("attractionListExport", "mainExport", "riskOrder", "openEnrollmentForm", "openPersonnelActionsMenu", "openPersonnelHistoryCenter", "openGroupedPersonnelOrder", "excelReport", "openDataIntegrityCenter", "showAbout")
    For Each tid In tipIds
        st = mdlRibbonHandlers.GetRibbonUiTextById(CStr(tid), "screentip")
        su = mdlRibbonHandlers.GetRibbonUiTextById(CStr(tid), "supertip")
        If Len(Trim$(st)) = 0 Or Len(Trim$(su)) = 0 Then Err.Raise vbObjectError + 941, , "Empty tooltip for ribbon id: " & CStr(tid)
        tipCount = tipCount + 1
    Next tid

    ' Seed fixture data
    Set wsEmp = ThisWorkbook.Worksheets("Employees")
    Set wsCur = ThisWorkbook.Worksheets("EmployeeCurrentState")
    Set wsEv = ThisWorkbook.Worksheets("PersonnelEvents")
    Set wsSnp = ThisWorkbook.Worksheets("PersonnelStateSnapshots")
    Set wsDoc = ThisWorkbook.Worksheets("DocumentRegistry")

    SetCellByHeader wsEmp, 2, "EmployeeID", "E-STAGEB-1"
    SetCellByHeader wsEmp, 2, "FIO", "StageB Тестов Иван"
    SetCellByHeader wsEmp, 2, "PersonalNumber", "SB-001"
    SetCellByHeader wsEmp, 2, "TableNumber", "TB-001"
    SetCellByHeader wsEmp, 2, "IsActive", "YES"

    SetCellByHeader wsCur, 2, "EmployeeID", "E-STAGEB-1"
    SetCellByHeader wsCur, 2, "Rank", "сержант"
    SetCellByHeader wsCur, 2, "Position", "Командир отделения"
    SetCellByHeader wsCur, 2, "Section", "1 взвод"
    SetCellByHeader wsCur, 2, "MilitaryUnit", "12345"
    SetCellByHeader wsCur, 2, "StateDate", "2026-08-01"
    SetCellByHeader wsCur, 2, "LastEventID", "EV-SB-1"

    SetCellByHeader wsEv, 2, "EventID", "EV-SB-1"
    SetCellByHeader wsEv, 2, "EmployeeID", "E-STAGEB-1"
    SetCellByHeader wsEv, 2, "EventType", "ENROLLMENT"
    SetCellByHeader wsEv, 2, "EventDate", "2026-08-01"
    SetCellByHeader wsEv, 2, "EffectiveDate", "2026-08-01"
    SetCellByHeader wsEv, 2, "Status", "SAVED"
    SetCellByHeader wsEv, 2, "AfterSnapshotID", "SNP-SB-1"
    SetCellByHeader wsEv, 2, "OrderReference", "PR-SB-1"
    SetCellByHeader wsEv, 2, "BasisText", "Рапорт"

    SetCellByHeader wsEv, 3, "EventID", "EV-SB-2"
    SetCellByHeader wsEv, 3, "EmployeeID", "E-STAGEB-1"
    SetCellByHeader wsEv, 3, "EventType", "TRANSFER"
    SetCellByHeader wsEv, 3, "EventDate", "2026-08-05"
    SetCellByHeader wsEv, 3, "EffectiveDate", "2026-08-05"
    SetCellByHeader wsEv, 3, "Status", "SAVED"
    SetCellByHeader wsEv, 3, "OrderReference", "PR-SB-2"
    SetCellByHeader wsEv, 3, "BasisText", "Приказ"

    SetCellByHeader wsSnp, 2, "SnapshotID", "SNP-SB-1"
    SetCellByHeader wsSnp, 2, "EventID", "EV-SB-1"
    SetCellByHeader wsSnp, 2, "SnapshotKind", "AFTER"
    SetCellByHeader wsSnp, 2, "EmployeeID", "E-STAGEB-1"
    SetCellByHeader wsSnp, 2, "Position", "Командир отделения"
    SetCellByHeader wsSnp, 2, "StateDate", "2026-08-01"

    SetCellByHeader wsDoc, 2, "DocumentID", "DOC-SB-1"
    SetCellByHeader wsDoc, 2, "EventID", "EV-SB-1"
    SetCellByHeader wsDoc, 2, "DocumentType", "ENROLLMENT_ORDER"
    SetCellByHeader wsDoc, 2, "DocumentNumber", "10"
    SetCellByHeader wsDoc, 2, "DocumentDate", "2026-08-01"
    SetCellByHeader wsDoc, 2, "FilePath", ThisWorkbook.FullName
    SetCellByHeader wsDoc, 2, "Status", "EXPORTED"

    ' B. frmDataIntegrityCenter Master-Detail interactivity
    Load frmDataIntegrityCenter
    frmDataIntegrityCenter.Controls("btnScan").Value = True
    If frmDataIntegrityCenter.Controls("lstFindings").ListCount < 1 Then Err.Raise vbObjectError + 942, , "lstFindings remained empty after scan."
    frmDataIntegrityCenter.Controls("lstFindings").ListIndex = 0
    If InStr(1, frmDataIntegrityCenter.Controls("txtFindings").Text, "ERROR", vbTextCompare) = 0 And _
       InStr(1, frmDataIntegrityCenter.Controls("txtFindings").Text, "WARNING", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 943, , "txtFindings did not render selected finding detail."
    End If
    Unload frmDataIntegrityCenter

    ' C. frmPersonnelHistoryCenter Master-Detail interactivity
    Load frmPersonnelHistoryCenter
    frmPersonnelHistoryCenter.Controls("txtEmployeeQuery").Text = "E-STAGEB-1"
    frmPersonnelHistoryCenter.Controls("btnSearch").Value = True
    If frmPersonnelHistoryCenter.Controls("lstTimeline").ListCount < 3 Then Err.Raise vbObjectError + 944, , "lstTimeline did not populate expected rows."
    docIdx = -1
    For i = 0 To frmPersonnelHistoryCenter.Controls("lstTimeline").ListCount - 1
        If CStr(frmPersonnelHistoryCenter.Controls("lstTimeline").List(i, 4)) = "DOC-SB-1" Then
            docIdx = i
            Exit For
        End If
    Next i
    If docIdx < 0 Then Err.Raise vbObjectError + 945, , "lstTimeline did not contain DOC-SB-1 row."
    frmPersonnelHistoryCenter.Controls("lstTimeline").ListIndex = docIdx
    If Trim$(CStr(frmPersonnelHistoryCenter.Controls("txtDocumentID").Text)) <> "DOC-SB-1" Then
        Err.Raise vbObjectError + 946, , "Clicking lstTimeline did not fill txtDocumentID."
    End If
    Unload frmPersonnelHistoryCenter

    ' D. frmGroupedPersonnelOrderWizard ListBox selection + formatted report
    Load frmGroupedPersonnelOrderWizard
    If frmGroupedPersonnelOrderWizard.Controls("lstEvents").ListCount < 2 Then Err.Raise vbObjectError + 947, , "lstEvents did not populate events."
    frmGroupedPersonnelOrderWizard.Controls("btnSelectAll").Value = True
    If InStr(1, CStr(frmGroupedPersonnelOrderWizard.Controls("txtEventIDs").Text), "EV-SB-1", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 948, , "btnSelectAll did not sync txtEventIDs."
    End If
    frmGroupedPersonnelOrderWizard.Controls("btnClearSelection").Value = True
    If Trim$(CStr(frmGroupedPersonnelOrderWizard.Controls("txtEventIDs").Text)) <> "" Then
        Err.Raise vbObjectError + 949, , "btnClearSelection did not clear txtEventIDs."
    End If
    frmGroupedPersonnelOrderWizard.Controls("lstEvents").Selected(0) = True
    If InStr(1, CStr(frmGroupedPersonnelOrderWizard.Controls("txtEventIDs").Text), "EV-SB-1", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 950, , "Toggling lstEvents did not update txtEventIDs."
    End If
    frmGroupedPersonnelOrderWizard.Controls("btnPreview").Value = True
    If InStr(1, CStr(frmGroupedPersonnelOrderWizard.Controls("txtReport").Text), "§1", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 951, , "txtReport was not formatted in human-readable Russian."
    End If
    Unload frmGroupedPersonnelOrderWizard

    ' E. frmPersonnelActionWizardV2 search matches interactivity
    mdlPersonnelEvents.PrepareNewPersonnelAction "TRANSFER"
    Load frmPersonnelActionWizardV2
    frmPersonnelActionWizardV2.Controls("fraWizard").Controls("txt_search").Value = "StageB"
    If frmPersonnelActionWizardV2.Controls("fraWizard").Controls("lst_search_matches").ListCount < 1 Then
        Err.Raise vbObjectError + 952, , "lst_search_matches did not populate matches."
    End If
    frmPersonnelActionWizardV2.Controls("fraWizard").Controls("lst_search_matches").ListIndex = 0
    If Trim$(CStr(frmPersonnelActionWizardV2.Controls("fraWizard").Controls("txt_employee_id").Value)) <> "E-STAGEB-1" Then
        Err.Raise vbObjectError + 953, , "Selecting lst_search_matches did not fill txt_employee_id."
    End If
    If InStr(1, CStr(frmPersonnelActionWizardV2.Controls("fraWizard").Controls("mpAction").Pages(0).Controls("txt_new_position").Value), "Командир отделения", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 954, , "Selecting lst_search_matches did not load current employee state."
    End If
    Unload frmPersonnelActionWizardV2

    ' F. frmEnrollmentWizardV2 btnClose height and ControlTipText hints
    Load frmEnrollmentWizardV2
    If CLng(frmEnrollmentWizardV2.Controls("btnClose").Height) <> 28 Then
        Err.Raise vbObjectError + 955, , "frmEnrollmentWizardV2.btnClose.Height is not 28."
    End If
    If Len(Trim$(CStr(frmEnrollmentWizardV2.Controls("mpWizard").Pages("pgOneTime").Controls("txt_______________22").ControlTipText))) = 0 Then
        Err.Raise vbObjectError + 956, , "txtBirthDate ControlTipText is empty."
    End If
    If Len(Trim$(CStr(frmEnrollmentWizardV2.Controls("mpWizard").Pages("pgOneTime").Controls("txt_____28").ControlTipText))) = 0 Then
        Err.Raise vbObjectError + 957, , "txtInn ControlTipText is empty."
    End If
    Unload frmEnrollmentWizardV2

    RunStageBUiProbe = "STAGE_B_PROBE_OK|tips=" & CStr(tipCount)
    Exit Function

Failed:
    On Error Resume Next
    Unload frmDataIntegrityCenter
    Unload frmPersonnelHistoryCenter
    Unload frmGroupedPersonnelOrderWizard
    Unload frmPersonnelActionWizardV2
    Unload frmEnrollmentWizardV2
    On Error GoTo 0
    RunStageBUiProbe = "FAILED|" & CStr(Err.Number) & "|" & Err.Description
End Function
'@
    [void]$probe.CodeModule.AddFromString($probeCode)
    $probeResult = [string]$excel.Run("'$($book.Name)'!stage_b_ui_probe.RunStageBUiProbe")
    Assert-Condition ($probeResult -like 'STAGE_B_PROBE_OK|*') "Stage B UI probe failed: $probeResult"

    $book.Close($false); Release-ComObject $book; $book = $null
    $excel.Quit(); Release-ComObject $excel; $excel = $null
    Write-Output "STAGE_B_UI_TEST_OK|$layoutSummary|$probeResult"
} finally {
    Release-ComObject $probe
    if ($null -ne $book) { try { $book.Close($false) } catch {}; Release-ComObject $book }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Stop-OwnedExcelProcessIfNeeded -ProcessId $excelProcessId
}

for ($attempt = 1; $attempt -le 20 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 250 }
Assert-Condition (-not (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue)) 'Office process remained running after Test-StageBUiSafe.ps1.'
