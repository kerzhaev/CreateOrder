[CmdletBinding()]
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm'),
    [string]$PerformanceOutputPath = ''
)

$ErrorActionPreference = 'Stop'
function Assert-Test($Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

$performance = [System.Collections.Generic.List[object]]::new()
function Add-PerformanceSample([string]$Name, [System.Diagnostics.Stopwatch]$Timer) {
    $Timer.Stop()
    $performance.Add([pscustomobject]@{
        name = $Name
        duration_ms = [int64]$Timer.ElapsedMilliseconds
    })
}

$source = (Resolve-Path -LiteralPath $WorkbookPath).Path
$hash = (Get-FileHash -LiteralPath $source).Hash
$work = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-pipeline-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$copy = Join-Path $work 'OperatorTest.xlsm'
Copy-Item -LiteralPath $source -Destination $copy
$projectRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
foreach ($template in 'Шаблон_Рапорт.docx','Шаблон_РапортРиск.docx','Шаблон_Справка.docx') {
    $sourceTemplate = Join-Path (Split-Path $source) $template
    if (-not (Test-Path -LiteralPath $sourceTemplate -PathType Leaf)) {
        $sourceTemplate = Join-Path $projectRoot $template
    }
    Copy-Item -LiteralPath $sourceTemplate -Destination $work
}
Write-Output "INPUT|sha256=$hash|scratch=$work"

function Invoke-TestMacro([string]$Name) {
    $excel.Run("'$($book.Name)'!$Name")
}
function Read-DocText([string]$Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $reader = [IO.StreamReader]::new($zip.GetEntry('word/document.xml').Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        return (($xml.SelectNodes("//*[local-name()='t']") | ForEach-Object InnerText) -join ' ')
    } finally { $zip.Dispose() }
}

$excel = $null
$book = $null
try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($copy, 0, $false)
    Add-PerformanceSample 'workbook_open' $timer
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($compile.Enabled) { $compile.Execute(); Start-Sleep -Milliseconds 600 }
    Write-Output "COMPILE_COMMAND_EXECUTED|buttonStateAfter=$($compile.Enabled)|hiddenVbeState=unreliable"

    # Copy-only adaptations: record message boxes, accept transfer confirmation,
    # and close the main-order document after saving it in the scratch directory.
    $probe = $book.VBProject.VBComponents.Add(1)
    $probe.Name = 'OperatorQa'
    $probe.CodeModule.AddFromString(@'
Option Explicit
Private messages As String
Private dateChoice As Long
Public Function MsgBox(ByVal Prompt As Variant, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal Title As Variant, Optional ByVal HelpFile As Variant, Optional ByVal Context As Variant) As VbMsgBoxResult
    If IsMissing(Title) Then Title = ""
    messages = messages & "[" & CStr(Title) & "] " & CStr(Prompt) & vbLf
    If (Buttons And 15) = vbYesNoCancel Then
        MsgBox = dateChoice
    ElseIf (Buttons And 15) = vbYesNo Then
        MsgBox = vbYes
    Else
        MsgBox = vbOK
    End If
End Function
Public Sub ChooseWords()
    dateChoice = vbYes
End Sub
Public Sub ChooseNumeric()
    dateChoice = vbNo
End Sub
Public Sub ChooseCancel()
    dateChoice = vbCancel
End Sub
Public Function TakeMessages() As String
    TakeMessages = messages
    messages = ""
End Function
Public Sub Preview()
    OnAttractionJournalPreviewClick Nothing
End Sub
Public Sub Confirm()
    OnAttractionJournalConfirmClick Nothing
End Sub
Public Sub Validate()
    RunSmartValidation Nothing
End Sub
Public Sub MainOrder()
    RunMainExport Nothing
End Sub
Public Sub ReportDso()
    RunRaportDsoClick Nothing
End Sub
Public Sub ReportRisk()
    RunRaportRiskClick Nothing
End Sub
Public Sub Certificate()
    RunSpravkaExport Nothing
End Sub
Public Function RedCells() As String
    Dim ws As Worksheet, r As Long, c As Long, cell As Range, lastCol As Long, n As Long
    Set ws = ThisWorkbook.Worksheets(ChrW(1044) & ChrW(1057) & ChrW(1054))
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol > 52 Then lastCol = 52
    For r = 2 To ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
        For c = 5 To lastCol Step 2
            Set cell = ws.Cells(r, c)
            If cell.Interior.Color = RGB(255, 100, 100) Or cell.Interior.Color = RGB(255, 200, 200) Then
                n = n + 1
                If n <= 8 Then RedCells = RedCells & cell.Address(False, False) & "(columnHidden=" & cell.EntireColumn.Hidden & ",display=" & cell.DisplayFormat.Interior.Color & ");"
            End If
        Next
    Next
    RedCells = CStr(n) & "|" & RedCells
End Function
'@)
    $main = $book.VBProject.VBComponents.Item('mdlMainExport').CodeModule
    $hit = @(1..$main.CountOfLines | Where-Object { $main.Lines($_, 1).Trim() -eq 'wdDoc.Activate' })
    Assert-Test ($hit.Count -eq 1) 'Main export preview hook not found.'
    $main.ReplaceLine($hit[0], '    wdDoc.Close False')
    $main.ReplaceLine($hit[0] + 1, '    wdApp.Quit False')
    Assert-Test ((Invoke-TestMacro 'modActivation.GetLicenseStatus') -in 0,3,4) 'License status would open an activation dialog.'
    $dso = $book.Worksheets.Item('ДСО')
    $staff = $book.Worksheets.Item('Штат')
    $journal = $book.Worksheets.Item('Журнал привлечения')
    $dso.Activate()
    Write-Output "BASELINE|gate=$(Invoke-TestMacro 'mdlHelper.hasCriticalErrors')|red=$(Invoke-TestMacro 'OperatorQa.RedCells')"
    Invoke-TestMacro 'OperatorQa.Validate'
    Write-Output "BASELINE_VALIDATED|gate=$(Invoke-TestMacro 'mdlHelper.hasCriticalErrors')|red=$(Invoke-TestMacro 'OperatorQa.RedCells')|report=$((Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' ')"
    $excel.EnableEvents = $false
    $lastDso = [int]$dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    if ($lastDso -ge 2) {
        $dso.Range("A2:AZ$lastDso").ClearContents()
        $dso.Range("A2:AZ$lastDso").Interior.ColorIndex = -4142
    }
    $staffRow = [int]$staff.Cells.Item($staff.Rows.Count, 2).End(-4162).Row + 1
    $fio = 'Иванов Иван Иванович'
    $pn = 'ПН-QA-777'
    $staff.Cells.Item($staffRow, 2).Value2 = $pn
    $staff.Cells.Item($staffRow, 3).Value2 = 'рядовой'
    $staff.Cells.Item($staffRow, 4).Value2 = $fio
    $staff.Cells.Item($staffRow, 30).Value2 = 'командир взвода'
    $staff.Cells.Item($staffRow, 37).Value2 = 'Войсковая часть 12345'
    $journal.Range('B4').Value2 = 10
    $journal.Range('D4').Value2 = 2026
    $excel.EnableEvents = $true
    $timer = [Diagnostics.Stopwatch]::StartNew()
    Invoke-TestMacro 'mdlAttractionJournal.OpenAttractionJournal'
    Add-PerformanceSample 'journal_transition' $timer
    $excel.EnableEvents = $false
    $journal.Range('A8:AL300').ClearContents()
    $excel.EnableEvents = $true
    $journal.Range('C8').Value2 = $fio
    $journal.Range('D8').Value2 = $pn
    $journal.Range('E8').Value2 = 'Приказ № 123'
    $journal.Range('F8:L8').ClearContents()
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $journal.Range('F8').Value2 = '1'
    Add-PerformanceSample 'journal_single_change' $timer
    $journal.Range('F8:L8').ClearContents()
    $timer = [Diagnostics.Stopwatch]::StartNew()
    $journal.Range('F8:H8').Value2 = '1'
    $journal.Range('K8:L8').Value2 = '+'
    Add-PerformanceSample 'journal_mass_paste' $timer
    Assert-Test ([int]$journal.Range('AK8').Value2 -eq 0) 'Total changed during operator entry.'
    $timer = [Diagnostics.Stopwatch]::StartNew()
    Invoke-TestMacro 'OperatorQa.Preview'
    Add-PerformanceSample 'journal_validation' $timer
    Assert-Test ([int]$journal.Range('AK8').Value2 -eq 5) 'Expected five days after preview.'
    Assert-Test ([string]$dso.Range('C2').Value2 -eq '') 'Preview wrote to DSO.'
    $timer = [Diagnostics.Stopwatch]::StartNew()
    Invoke-TestMacro 'OperatorQa.Confirm'
    Add-PerformanceSample 'journal_transfer_commit' $timer
    Write-Output "TRANSFER|$((Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' ')"
    $targetRow = [int]$dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    Assert-Test ([string]$dso.Range("C$targetRow").Value2 -eq $pn) "Transfer did not create employee row (last row: $targetRow)."
    Assert-Test ([string]$dso.Range("D$targetRow").Value2 -eq 'Приказ № 123') 'Transfer missed the basis.'
    $dates = '01.10.2026','03.10.2026','06.10.2026','07.10.2026'
    for ($i=0; $i -lt 4; $i++) {
        $cell = $dso.Cells.Item($targetRow, 5 + $i)
        Assert-Test ([string]$cell.Text -eq $dates[$i]) "Incorrect period in $($cell.Address())."
    }
    $dso.Activate()
    Invoke-TestMacro 'OperatorQa.Validate'
    Write-Output "CLEAN_VALIDATION|$((Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' ')"
    Assert-Test (-not (Invoke-TestMacro 'mdlHelper.hasCriticalErrors')) 'Valid transfer blocked by DSO gate.'

    $failures = @()
    Invoke-TestMacro 'OperatorQa.ChooseWords'
    foreach ($scenario in @(
        @{ Macro='MainOrder'; Pattern='Основной приказ.docx'; Person='Иванову Ивану Ивановичу' },
        @{ Macro='ReportDso'; Pattern="Рапорт_Отгулы_${pn}_*.docx"; Person='Иванову' },
        @{ Macro='ReportRisk'; Pattern="Рапорт_Риск_${pn}_*.docx"; Person='Иванову' },
        @{ Macro='Certificate'; Pattern="СправкаДСО_${pn}_*.docx"; Person='Иванов Иван Иванович' }
    )) {
        $timer = [Diagnostics.Stopwatch]::StartNew()
        Invoke-TestMacro "OperatorQa.$($scenario.Macro)"
        Add-PerformanceSample ('document_export_' + $scenario.Macro) $timer
        $message = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
        $files = @(Get-ChildItem -LiteralPath $work -Filter $scenario.Pattern)
        if ($files.Count -ne 1) {
            $failures += "$($scenario.Macro): expected one file, got $($files.Count)"
            Write-Output "EXPORT_FAIL|$($scenario.Macro)|$message"
            continue
        }
        $document = Read-DocText $files[0].FullName
        $expectedDates = if ($scenario.Macro -eq 'MainOrder') {
            @('с 1 октября 2026 по 3 октября 2026', 'с 6 октября 2026 по 7 октября 2026')
        } else {
            $dates
        }
        $missing = @((@($scenario.Person,'12345') + $expectedDates) | Where-Object { -not $document.Contains($_) })
        if ($missing.Count) { $failures += "$($scenario.Macro): missing $($missing -join ', ')" }
        if ($scenario.Macro -eq 'MainOrder' -and $document.Contains('01.10.2026')) {
            $failures += 'MainOrder: words-month choice left numeric dates in the main order'
        }
        Write-Output "EXPORT|$($scenario.Macro)|file=$($files[0].Name)|missing=$($missing -join ',')|$message"
    }

    if (-not [string]::IsNullOrWhiteSpace($PerformanceOutputPath)) {
        $packageFolder = Join-Path $work 'performance-package'
        New-Item -ItemType Directory -Path (Join-Path $work 'ОбразцыДокументов') -Force | Out-Null
        $attractionTemplate = Join-Path $projectRoot 'ОбразцыДокументов\Список 2.docx'
        if (Test-Path -LiteralPath $attractionTemplate -PathType Leaf) {
            Copy-Item -LiteralPath $attractionTemplate -Destination (Join-Path $work 'ОбразцыДокументов\Список 2.docx') -Force
        }
        $timer = [Diagnostics.Stopwatch]::StartNew()
        [void](Invoke-TestMacro 'mdlOperatorWorkflowV2.BuildDsoScopeSummary')
        Add-PerformanceSample 'package_preparation' $timer
        $timer = [Diagnostics.Stopwatch]::StartNew()
        $packageResult = [string]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowV2.RunDsoDocumentPackage", 'MAIN,RISK,DSO_REPORTS,RISK_REPORTS,CERTIFICATE,ATTRACTION_LIST', $packageFolder, $false)
        Add-PerformanceSample 'package_export_all_routes' $timer
        Assert-Test ($packageResult -match '^OK\|created=6\|failed=0\|cancelled=0$') "Performance package route failed: $packageResult"
        Write-Output "PERFORMANCE_PACKAGE|$packageResult"
    }

    $startCell = $dso.Range("E$targetRow")
    $endCell = $dso.Range("F$targetRow")
    $orderFile = Join-Path $work 'Основной приказ.docx'
    $orderHash = (Get-FileHash -LiteralPath $orderFile).Hash
    $excel.EnableEvents = $false

    # Silent validation must clear stale marks without replacing formulas in
    # the period cells or changing the caller's Excel calculation state.
    $startCell.Formula = '=DATE(2026,10,1)'
    $endCell.Formula = '=DATE(2026,10,3)'
    $formulaBefore = "$($startCell.Formula)|$($endCell.Formula)"
    $excel.ScreenUpdating = $false
    $excel.DisplayAlerts = $false
    $excel.Calculation = -4135
    $excel.CalculateBeforeSave = $true
    $excel.StatusBar = 'QA_STATUS'
    $silentStateBefore = "$($excel.EnableEvents)|$($excel.ScreenUpdating)|$($excel.DisplayAlerts)|$($excel.Calculation)|$($excel.CalculateBeforeSave)|$($excel.StatusBar)"
    Invoke-TestMacro 'OperatorQa.ChooseWords'
    Invoke-TestMacro 'OperatorQa.MainOrder'
    $silentMessages = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace 's+', ' '
    $formulaAfter = "$($startCell.Formula)|$($endCell.Formula)"
    $silentStateAfter = "$($excel.EnableEvents)|$($excel.ScreenUpdating)|$($excel.DisplayAlerts)|$($excel.Calculation)|$($excel.CalculateBeforeSave)|$($excel.StatusBar)"
    Assert-Test ($formulaAfter -ceq $formulaBefore) 'Silent DSO validation replaced period formulas.'
    Assert-Test ($silentStateAfter -ceq $silentStateBefore) "Silent DSO validation changed Excel state: $silentStateBefore -> $silentStateAfter"
    Write-Output "SILENT_RECHECK|formulas=preserved|state=preserved|$silentMessages"
    $orderHash = (Get-FileHash -LiteralPath $orderFile).Hash

    # Regression: a partial pair with no red fill and no validation must not
    # silently pass through CollectAllPersonPeriods and overwrite the order.
    $startCell.EntireColumn.Hidden = $false
    $startCell.Interior.ColorIndex = -4142
    $endCell.Interior.ColorIndex = -4142
    $endCell.ClearContents()
    $allDsoRows = [int]$dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    if ($allDsoRows -ge 2) { $dso.Range("E2:BH$allDsoRows").Interior.ColorIndex = -4142 }
    Write-Output "STRUCTURAL_BASELINE|gate=$(Invoke-TestMacro 'mdlHelper.hasCriticalErrors')|red=$(Invoke-TestMacro 'OperatorQa.RedCells')"
    Assert-Test (-not (Invoke-TestMacro 'mdlHelper.hasCriticalErrors')) 'Baseline structural-validation regression was not reproduced.'
    Invoke-TestMacro 'OperatorQa.ChooseNumeric'
    Invoke-TestMacro 'OperatorQa.MainOrder'
    $structuralMessages = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
    Assert-Test ((Get-FileHash -LiteralPath $orderFile).Hash -eq $orderHash) 'Unvalidated partial period replaced the existing order.'
    Assert-Test ($structuralMessages -match 'Неполный период|неполный период|Экспорт невозможен') 'Structural-validation regression did not report a blocking message.'
    Write-Output "STRUCTURAL_PERIOD|DSO!F$targetRow missing|$structuralMessages"
    $endCell.Value2 = $dates[1]

    $startCell.Value2 = 'not-a-date'
    $endCell.Value2 = $dates[1]
    Invoke-TestMacro 'OperatorQa.MainOrder'
    $invalidDateMessages = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
    Write-Output "STRUCTURAL_INVALID_DATE_MESSAGE|$invalidDateMessages"
    Assert-Test ((Get-FileHash -LiteralPath $orderFile).Hash -eq $orderHash) 'Unparseable period replaced the existing order.'
    Assert-Test ($invalidDateMessages -match 'Нераспознаваема дата|Нераспознаваемая дата|неразпознаваемая дата|Экспорт невозможен') 'Unparseable period did not report a blocking message.'
    Write-Output "STRUCTURAL_INVALID_DATE|DSO!E$targetRow invalid|$invalidDateMessages"

    $startCell.Value2 = $dates[2]
    $endCell.Value2 = $dates[1]
    Invoke-TestMacro 'OperatorQa.MainOrder'
    $reversedMessages = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
    Write-Output "STRUCTURAL_REVERSED_DATE_MESSAGE|$reversedMessages"
    Assert-Test ((Get-FileHash -LiteralPath $orderFile).Hash -eq $orderHash) 'Reversed period replaced the existing order.'
    Assert-Test ($reversedMessages -match 'Дата окончания раньше|окончания раньше|Экспорт невозможен') 'Reversed period did not report a blocking message.'
    Write-Output "STRUCTURAL_REVERSED_DATE|DSO!E$targetRow reversed|$reversedMessages"

    $startCell.Value2 = $dates[0]
    $endCell.Value2 = $dates[1]
    $excel.EnableEvents = $true

    Invoke-TestMacro 'OperatorQa.ChooseCancel'
    [IO.File]::WriteAllText($orderFile, 'SENTINEL-CANCEL', [Text.Encoding]::ASCII)
    $cancelExistingHash = (Get-FileHash -LiteralPath $orderFile).Hash
    Invoke-TestMacro 'OperatorQa.MainOrder'
    Assert-Test ((Get-FileHash -LiteralPath $orderFile).Hash -eq $cancelExistingHash) 'Cancel changed the existing pipeline main-order file.'
    Remove-Item -LiteralPath $orderFile -Force
    Invoke-TestMacro 'OperatorQa.MainOrder'
    Assert-Test (-not (Test-Path -LiteralPath $orderFile)) 'Cancel created a missing pipeline main-order file.'
    Write-Output 'PIPELINE_CANCEL_OK|existingFileUnchanged=True|missingFileCreated=False'

    Invoke-TestMacro 'OperatorQa.ChooseWords'
    Invoke-TestMacro 'OperatorQa.MainOrder'
    Assert-Test (Test-Path -LiteralPath $orderFile) 'Main order was not regenerated after cancel.'
    Write-Output 'PIPELINE_REPEAT_CHOICE_OK|cancel->words'
    $orderHash = (Get-FileHash -LiteralPath $orderFile).Hash
    $startCell.EntireColumn.Hidden = $true
    $startCell.Interior.Color = 255 + 200*256 + 200*65536
    Assert-Test (Invoke-TestMacro 'mdlHelper.hasCriticalErrors') 'Expected the stale-fill fixture to be visible before the automatic recheck.'
    Invoke-TestMacro 'OperatorQa.MainOrder'
    $staleFillMessages = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
    Assert-Test (-not (Invoke-TestMacro 'mdlHelper.hasCriticalErrors')) 'Main order did not silently refresh stale DSO validation.'
    Assert-Test ((Invoke-TestMacro 'OperatorQa.RedCells') -match '^0\|') 'Automatic DSO validation left a stale red fill.'
    Assert-Test (Test-Path -LiteralPath $orderFile) 'Main order was not generated after silent DSO validation.'
    Write-Output "STALE_FILL_AUTO_VALIDATION|red=$(Invoke-TestMacro 'OperatorQa.RedCells')|valid_period=$($startCell.Text)..$($endCell.Text)|$staleFillMessages"
    $orderHash = (Get-FileHash -LiteralPath $orderFile).Hash
    Move-Item -LiteralPath $orderFile -Destination (Join-Path $work 'Основной приказ до перепроверки.docx')
    Invoke-TestMacro 'OperatorQa.MainOrder'
    Assert-Test (Test-Path -LiteralPath $orderFile) 'Main order was not generated after revalidation.'
    Write-Output "RECOVERED|$report|$((Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' ')"
    $orderHash = (Get-FileHash -LiteralPath $orderFile).Hash
    $startCell.EntireColumn.Hidden = $false
    $endCell.ClearContents()
    Invoke-TestMacro 'OperatorQa.Validate'
    $report = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
    Assert-Test (Invoke-TestMacro 'mdlHelper.hasCriticalErrors') 'Validation failed to block missing period end.'
    Invoke-TestMacro 'OperatorQa.MainOrder'
    $blocked = (Invoke-TestMacro 'OperatorQa.TakeMessages') -replace '\s+', ' '
    Assert-Test ($blocked -match 'Экспорт невозможен|Неполный период|Нераспознаваема дата|Дата окончания раньше') 'Expected main-order block dialog for missing end date.'
    Assert-Test ((Get-FileHash -LiteralPath $orderFile).Hash -eq $orderHash) 'Invalid export replaced the output.'
    Write-Output "REAL_ERROR|DSO!F$targetRow missing|$report|$blocked"
    Assert-Test ($failures.Count -eq 0) ($failures -join ' | ')
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    Assert-Test ((Get-FileHash -LiteralPath $source).Hash -eq $hash) 'Original workbook hash changed during test.'
    Write-Output "ORIGINAL|sha256=$hash"
}

if (-not [string]::IsNullOrWhiteSpace($PerformanceOutputPath)) {
    $parent = Split-Path -Parent $PerformanceOutputPath
    if (-not [string]::IsNullOrWhiteSpace($parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
    $performance | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $PerformanceOutputPath -Encoding UTF8
    Write-Output "PERFORMANCE_JSON|$PerformanceOutputPath|samples=$($performance.Count)"
}
