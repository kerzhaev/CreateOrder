[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory,
    [string]$WorkbookModulesDirectory
)

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }
if ([string]::IsNullOrWhiteSpace($WorkbookModulesDirectory)) { $WorkbookModulesDirectory = Join-Path $PSScriptRoot '..\workbook-modules' }

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Read-CodeText([string]$Path) {
    $bytes = [IO.File]::ReadAllBytes($Path)
    try { return ([Text.UTF8Encoding]::new($false, $true)).GetString($bytes) } catch { return [Text.Encoding]::GetEncoding(1251).GetString($bytes) }
}

function Import-CodeModuleText([object]$Workbook, [string]$ModuleName, [string]$ModulePath) {
    $code = Read-CodeText $ModulePath
    $code = [regex]::Replace($code, '(?m)^Attribute .*(?:\r?\n|$)', '')
    $component = $null
    try { $component = $Workbook.VBProject.VBComponents.Item($ModuleName) } catch {}
    if ($null -eq $component) {
        $component = $Workbook.VBProject.VBComponents.Add(1)
        $component.Name = $ModuleName
    }
    if ($component.Type -ne 1) { throw "$ModuleName is not a standard module." }
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { $null = $module.DeleteLines(1, $module.CountOfLines) }
    $null = $module.AddFromString($code)
}

function Import-DocumentModuleText([object]$Workbook, [string]$ComponentName, [string]$FallbackSheetName, [string]$ModulePath) {
    $code = Read-CodeText $ModulePath
    $code = [regex]::Replace($code, '(?ms)^VERSION\s+[\d.]+\s+CLASS\r?\nBEGIN\r?\n.*?\r?\nEND\r?\n', '')
    $code = [regex]::Replace($code, '(?m)^Attribute .*(?:\r?\n|$)', '')
    $component = $null
    try { $component = $Workbook.VBProject.VBComponents.Item($ComponentName) } catch {}
    if ($null -eq $component -and -not [string]::IsNullOrWhiteSpace($FallbackSheetName)) {
        try {
            $sheet = $Workbook.Worksheets.Item($FallbackSheetName)
            $component = $Workbook.VBProject.VBComponents.Item([string]$sheet.CodeName)
        } catch {}
    }
    if ($null -eq $component) { throw "Document module component '$ComponentName' (sheet '$FallbackSheetName') was not found." }
    if ($component.Type -ne 100) { throw "Component '$($component.Name)' is not a document module (Type=$($component.Type))." }
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { $null = $module.DeleteLines(1, $module.CountOfLines) }
    $null = $module.AddFromString($code)
}

function Import-UserForm([object]$Workbook, [string]$FormName, [string]$FormPath) {
    try { $Workbook.VBProject.VBComponents.Remove($Workbook.VBProject.VBComponents.Item($FormName)) } catch {}
    $component = $Workbook.VBProject.VBComponents.Import($FormPath)
    if ($component.Name -ne $FormName -or $component.Type -ne 3) { throw "Unexpected imported form: $($component.Name)/$($component.Type)" }
}

function Add-Probe([object]$Workbook) {
    try { $Workbook.VBProject.VBComponents.Remove($Workbook.VBProject.VBComponents.Item('bugfix_remediation_probe')) } catch {}
    $probe = $Workbook.VBProject.VBComponents.Add(1)
    $probe.Name = 'bugfix_remediation_probe'
    $probeCode = @'
Option Explicit

Private Function LastRowCol1(ByVal ws As Worksheet) As Long
    LastRowCol1 = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If LastRowCol1 < 1 Then LastRowCol1 = 1
End Function

Private Sub ClearIntegritySheets()
    Dim sheetNames As Variant
    Dim i As Long
    Dim ws As Worksheet
    Dim lastRow As Long
    sheetNames = Array("Employees", "EmployeeCurrentState", "PersonnelEvents", "PersonnelStateSnapshots", "PaymentAssignments", "DocumentRegistry")
    For i = LBound(sheetNames) To UBound(sheetNames)
        Set ws = ThisWorkbook.Worksheets(CStr(sheetNames(i)))
        lastRow = LastRowCol1(ws)
        If lastRow >= 2 Then ws.Range("A2:AZ" & CStr(lastRow)).ClearContents
    Next i
End Sub

Private Sub SetSheetHeaderCell(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal headerName As String, ByVal valueText As String)
    Dim lastCol As Long
    Dim c As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value2)), headerName, vbTextCompare) = 0 Then
            ws.Cells(rowNum, c).Value2 = valueText
            Exit Sub
        End If
    Next c
    Err.Raise vbObjectError + 910, "bugfix_remediation_probe", "Missing header '" & headerName & "' on " & ws.Name
End Sub

Private Sub AssertUniqueCollectionAppend(ByVal dict As Object, ByVal keyValue As String, ByVal label As String)
    If Len(keyValue) = 0 Then Err.Raise vbObjectError + 911, "bugfix_remediation_probe", "Empty ID for " & label
    If Not (keyValue Like "???-########-######-####") Then Err.Raise vbObjectError + 919, "bugfix_remediation_probe", "Invalid ID format for " & label & ": " & keyValue
    If dict.Exists(keyValue) Then Err.Raise vbObjectError + 912, "bugfix_remediation_probe", "Duplicate ID generated for " & label & ": " & keyValue
    dict.Add keyValue, True
End Sub

Public Function RunBugfixRemediationProbe() As String
    Dim wsDso As Worksheet
    Dim lastDsoRow As Long
    Dim periods As Collection
    Dim zvanieText As String
    Dim dolzhnostText As String
    Dim findingsText As String
    Dim prevEvents As Boolean
    Dim beforeState As Object
    Dim afterState As Object
    Dim eventData As Object
    Dim assignments As Collection
    Dim assignmentItem As Object
    Dim wsEvents As Worksheet
    Dim wsSnapshots As Worksheet
    Dim wsAssignments As Worksheet
    Dim startEvRow As Long
    Dim startSnpRow As Long
    Dim startPayRow As Long
    Dim endEvRow As Long
    Dim endSnpRow As Long
    Dim endPayRow As Long
    Dim i As Long
    Dim k As Long
    Dim seenIds As Object
    Dim evtCount As Long
    Dim snpCount As Long
    Dim payCount As Long

    On Error GoTo Failed

    ' 1-4. DSO and mdlHelper checks
    Set wsDso = mdlHelper.GetDsoWorksheet()
    If wsDso Is Nothing Then Err.Raise vbObjectError + 901, "bugfix_remediation_probe", "GetDsoWorksheet returned Nothing."

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    lastDsoRow = wsDso.Cells(wsDso.Rows.Count, "C").End(xlUp).Row
    If lastDsoRow < 2 Then lastDsoRow = 2
    wsDso.Range("A2:BH" & CStr(lastDsoRow)).ClearContents
    wsDso.Range("A2:BH" & CStr(lastDsoRow)).Interior.ColorIndex = xlNone
    wsDso.Range("A2:BH" & CStr(lastDsoRow)).ClearComments

    wsDso.Cells(2, 2).Value = "Иванов Иван Иванович"
    wsDso.Cells(2, 3).Value = "ПН-001"
    wsDso.Cells(2, 5).Value = DateSerial(2026, 8, 1)
    wsDso.Cells(2, 6).Value = DateSerial(2026, 8, 5)
    ' Put red fill and marker values beyond column 52 (BA:BH = 53..60)
    wsDso.Cells(2, 53).Value = DateSerial(2026, 9, 1)
    wsDso.Cells(2, 54).Value = DateSerial(2026, 9, 5)
    wsDso.Cells(2, 53).Interior.Color = RGB(255, 100, 100)
    wsDso.Cells(2, 55).Value = "KEEP_BC"
    wsDso.Cells(2, 60).Value = "KEEP_BH"
    wsDso.Cells(2, 60).Interior.Color = RGB(255, 200, 200)
    Application.EnableEvents = prevEvents

    ' Check 1: hasCriticalErrors must ignore cols > 52
    If mdlHelper.hasCriticalErrors() Then Err.Raise vbObjectError + 902, "bugfix_remediation_probe", "hasCriticalErrors returned True when red fill was only in cols 53..60."

    ' Check 2: Cyrillic recovery in SklonitZvanie and SklonitDolzhnost
    zvanieText = mdlHelper.SklonitZvanie("рядовой")
    If zvanieText <> "Рядовому" Then Err.Raise vbObjectError + 903, "bugfix_remediation_probe", "Unexpected SklonitZvanie('рядовой'): " & zvanieText
    dolzhnostText = mdlHelper.SklonitDolzhnost("командир взвода", "12345")
    If InStr(1, dolzhnostText, "войсковой части", vbTextCompare) = 0 Then Err.Raise vbObjectError + 904, "bugfix_remediation_probe", "SklonitDolzhnost missing 'войсковой части': " & dolzhnostText
    If InStr(1, dolzhnostText, "???", vbBinaryCompare) > 0 Then Err.Raise vbObjectError + 905, "bugfix_remediation_probe", "SklonitDolzhnost contains '???': " & dolzhnostText

    ' Check 3: CollectAllPersonPeriods must ignore cols > 52
    Set periods = New Collection
    mdlHelper.CollectAllPersonPeriods wsDso, 2, periods
    If periods.Count <> 1 Then Err.Raise vbObjectError + 906, "bugfix_remediation_probe", "CollectAllPersonPeriods did not ignore columns > 52. Count=" & CStr(periods.Count)

    ' Check 4: ValidateMainSheetData(True) must preserve BA:BH (cols 53..60)
    Application.EnableEvents = False
    wsDso.Cells(2, 53).Value = "KEEP_BA"
    wsDso.Cells(2, 54).Value = "KEEP_BB"
    Application.EnableEvents = prevEvents
    mdlDataValidation.ValidateMainSheetData True
    If CStr(wsDso.Cells(2, 53).Value) <> "KEEP_BA" Then Err.Raise vbObjectError + 907, "bugfix_remediation_probe", "ValidateMainSheetData overwrote BA2: " & CStr(wsDso.Cells(2, 53).Value)
    If CStr(wsDso.Cells(2, 54).Value) <> "KEEP_BB" Then Err.Raise vbObjectError + 908, "bugfix_remediation_probe", "ValidateMainSheetData overwrote BB2: " & CStr(wsDso.Cells(2, 54).Value)
    If CStr(wsDso.Cells(2, 55).Value) <> "KEEP_BC" Then Err.Raise vbObjectError + 909, "bugfix_remediation_probe", "ValidateMainSheetData overwrote BC2: " & CStr(wsDso.Cells(2, 55).Value)
    If CStr(wsDso.Cells(2, 60).Value) <> "KEEP_BH" Then Err.Raise vbObjectError + 913, "bugfix_remediation_probe", "ValidateMainSheetData overwrote BH2: " & CStr(wsDso.Cells(2, 60).Value)

    ' Check 4b: Worksheet_Change on column > 52 must not clear or overwrite BA:BH
    Application.EnableEvents = True
    wsDso.Cells(2, 53).Value = "KEEP_BA_EVT"
    Application.EnableEvents = prevEvents
    If CStr(wsDso.Cells(2, 53).Value) <> "KEEP_BA_EVT" Or CStr(wsDso.Cells(2, 60).Value) <> "KEEP_BH" Then
        Err.Raise vbObjectError + 914, "bugfix_remediation_probe", "Worksheet_Change mutated BA:BH when editing column > 52."
    End If

    ' Check 5: frmDataIntegrityCenter default filter ("ВСЕ" / ListIndex = 0) renders ERROR/WARNING
    mdlPersonnelEvents.EnsurePersonnelEventInfrastructure
    ClearIntegritySheets
    Set wsEvents = ThisWorkbook.Worksheets("PersonnelEvents")
    SetSheetHeaderCell wsEvents, 2, "EventID", "EV-PROBE-BAD"
    SetSheetHeaderCell wsEvents, 2, "EmployeeID", "E-MISSING"
    SetSheetHeaderCell wsEvents, 2, "EventType", "TRANSFER"
    SetSheetHeaderCell wsEvents, 2, "EventDate", "2026-08-01"
    SetSheetHeaderCell wsEvents, 2, "EffectiveDate", "2026-08-01"
    SetSheetHeaderCell wsEvents, 2, "Status", "SAVED"

    Load frmDataIntegrityCenter
    If frmDataIntegrityCenter.Controls("cboSeverity").ListIndex <> 0 Then Err.Raise vbObjectError + 915, "bugfix_remediation_probe", "cboSeverity default ListIndex is not 0."
    If frmDataIntegrityCenter.Controls("cboCategory").ListIndex <> 0 Then Err.Raise vbObjectError + 916, "bugfix_remediation_probe", "cboCategory default ListIndex is not 0."
    frmDataIntegrityCenter.Controls("btnScan").Value = True
    findingsText = CStr(frmDataIntegrityCenter.Controls("txtFindings").Text)
    Unload frmDataIntegrityCenter
    If InStr(1, findingsText, "ERROR", vbTextCompare) = 0 And InStr(1, findingsText, "WARNING", vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 917, "bugfix_remediation_probe", "frmDataIntegrityCenter default filter hid ERROR/WARNING findings: " & findingsText
    End If

    ' Check 6: BuildIdentifier uniqueness across consecutive same-second SavePersonnelEvent / SavePaymentAssignments calls
    ClearIntegritySheets
    Set wsSnapshots = ThisWorkbook.Worksheets("PersonnelStateSnapshots")
    Set wsAssignments = ThisWorkbook.Worksheets("PaymentAssignments")
    startEvRow = LastRowCol1(wsEvents)
    startSnpRow = LastRowCol1(wsSnapshots)
    startPayRow = LastRowCol1(wsAssignments)

    Set beforeState = CreateObject("Scripting.Dictionary")
    beforeState("fio") = "Тестов Тест Тестович"
    beforeState("personal_number") = "ID-001"
    beforeState("rank") = "рядовой"
    beforeState("position") = "стрелок"
    beforeState("section") = "взвод"
    beforeState("military_unit") = "12345"

    Set afterState = CreateObject("Scripting.Dictionary")
    afterState("fio") = "Тестов Тест Тестович"
    afterState("personal_number") = "ID-001"
    afterState("rank") = "рядовой"
    afterState("position") = "старший стрелок"
    afterState("section") = "взвод"
    afterState("military_unit") = "12345"

    For i = 1 To 5
        Set eventData = CreateObject("Scripting.Dictionary")
        eventData("employee_id") = "EMP-ID-TEST"
        eventData("event_type") = "TRANSFER"
        eventData("event_date") = DateSerial(2026, 8, 10)
        eventData("effective_date") = DateSerial(2026, 8, 10)
        eventData("order_reference") = "ORD-" & CStr(i)
        eventData("basis_text") = "Basis " & CStr(i)

        Set assignments = New Collection
        For k = 1 To 3
            Set assignmentItem = CreateObject("Scripting.Dictionary")
            assignmentItem("payment_type") = "TestAllowance"
            assignmentItem("payment_code") = "TEST_" & CStr(k)
            assignmentItem("amount_kind") = "PERCENT"
            assignmentItem("amount_value") = "10"
            assignmentItem("start_date") = DateSerial(2026, 8, 10)
            assignmentItem("status") = "ACTIVE"
            assignments.Add assignmentItem
        Next k

        Call mdlPersonnelEvents.SavePersonnelEvent(eventData, beforeState, afterState, assignments)
    Next i

    endEvRow = LastRowCol1(wsEvents)
    endSnpRow = LastRowCol1(wsSnapshots)
    endPayRow = LastRowCol1(wsAssignments)

    Set seenIds = CreateObject("Scripting.Dictionary")
    For i = startEvRow + 1 To endEvRow
        AssertUniqueCollectionAppend seenIds, Trim$(CStr(wsEvents.Cells(i, 1).Value2)), "EventID"
        evtCount = evtCount + 1
    Next i
    For i = startSnpRow + 1 To endSnpRow
        AssertUniqueCollectionAppend seenIds, Trim$(CStr(wsSnapshots.Cells(i, 1).Value2)), "SnapshotID"
        snpCount = snpCount + 1
    Next i
    For i = startPayRow + 1 To endPayRow
        AssertUniqueCollectionAppend seenIds, Trim$(CStr(wsAssignments.Cells(i, 1).Value2)), "AssignmentID"
        payCount = payCount + 1
    Next i

    If evtCount <> 5 Or snpCount <> 10 Or payCount <> 15 Then
        Err.Raise vbObjectError + 918, "bugfix_remediation_probe", "Unexpected generated ID counts: evt=" & CStr(evtCount) & ", snp=" & CStr(snpCount) & ", pay=" & CStr(payCount)
    End If

    RunBugfixRemediationProbe = "OK|zvanie=" & zvanieText & "|periods=" & CStr(periods.Count) & "|unique_ids=" & CStr(seenIds.Count)
    Exit Function

Failed:
    On Error Resume Next
    Unload frmDataIntegrityCenter
    On Error GoTo 0
    RunBugfixRemediationProbe = "FAILED|" & CStr(Err.Number) & "|" & Err.Description
End Function
'@
    [void]$probe.CodeModule.AddFromString($probeCode)
}

function Release-ComObject([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {} }
}

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Excel or Word is running. Close Office before the bugfix remediation test.' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)
$resolvedWorkbookModules = [IO.Path]::GetFullPath($WorkbookModulesDirectory)
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDirectory = Join-Path $projectRoot "Trash\bugfix-remediation-$stamp"
New-Item -ItemType Directory -Path $testDirectory -Force | Out-Null
$testWorkbook = Join-Path $testDirectory 'CreateOrder.bugfix-remediation.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $workbook = $excel.Workbooks.Open($testWorkbook, 0, $false)

    foreach ($moduleName in @(
        'ModuleLocalization',
        'mdlHelper',
        'mdlDataValidation',
        'mdlPersonnelDataIntegrity',
        'mdlPersonnelEvents',
        'mdlRiskExport',
        'mdlMainExport',
        'mdlWordImport',
        'mdlRaportExport',
        'mdlSpravkaExport',
        'modActivation'
    )) {
        Import-CodeModuleText -Workbook $workbook -ModuleName $moduleName -ModulePath (Join-Path $resolvedSource ($moduleName + '.bas'))
    }

    Import-DocumentModuleText -Workbook $workbook -ComponentName 'Лист1' -FallbackSheetName 'ДСО' -ModulePath (Join-Path $resolvedWorkbookModules 'Лист1 (ДСО).bas')
    Import-UserForm -Workbook $workbook -FormName 'frmDataIntegrityCenter' -FormPath (Join-Path $resolvedSource 'frmDataIntegrityCenter.frm')
    Import-UserForm -Workbook $workbook -FormName 'frmAbout' -FormPath (Join-Path $resolvedSource 'frmAbout.frm')

    Add-Probe $workbook
    $probe = [string]$excel.Run("'$($workbook.Name)'!bugfix_remediation_probe.RunBugfixRemediationProbe")
    if ($probe -notlike 'OK|*') { throw "Bugfix remediation probe failed: $probe" }

    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null
    Write-Output "BUGFIX_REMEDIATION_OK|$probe|workbook=$testWorkbook"
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
for ($attempt = 1; $attempt -le 120 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained after the bugfix remediation test.' }
