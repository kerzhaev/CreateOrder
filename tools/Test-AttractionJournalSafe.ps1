[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$WorkbookPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Cell-Text([object]$Cell) {
    if ($null -eq $Cell) { return '' }
    try {
        $value = $Cell.Value2
        if ($null -eq $value) { return '' }
        return ([string]$value).Trim()
    }
    catch { return '' }
}

function Exact-CellText([object]$Cell) {
    try {
        $text = ([string]$Cell.Text).Trim()
        if ($text -and $text -notmatch '#') { return $text }
    }
    catch {}
    return Cell-Text $Cell
}

function Find-RowByPersonalNumber([object]$Sheet, [string]$PersonalNumber) {
    $last = [int]$Sheet.Cells.Item($Sheet.Rows.Count, 3).End(-4162).Row
    $found = @()
    for ($row = 2; $row -le $last; $row++) {
        if ((Exact-CellText $Sheet.Cells.Item($row, 3)) -ceq $PersonalNumber) { $found += $row }
    }
    Assert-True ($found.Count -eq 1) "Expected one synthetic DSO row for $PersonalNumber, got $($found.Count)."
    return [int]$found[0]
}

function Read-DsoDateSet([object]$Sheet, [int]$Row) {
    $set = @{}
    $pairs = 0
    for ($column = 5; $column -le 52; $column += 2) {
        $startValue = $Sheet.Cells.Item($Row, $column).Value2
        $endValue = $Sheet.Cells.Item($Row, $column + 1).Value2
        if ($null -eq $startValue -or [string]::IsNullOrWhiteSpace([string]$startValue)) { continue }
        Assert-True ($null -ne $endValue -and -not [string]::IsNullOrWhiteSpace([string]$endValue)) "Incomplete DSO pair at row $Row column $column."
        $start = [DateTime]::FromOADate([double]$startValue).Date
        $end = [DateTime]::FromOADate([double]$endValue).Date
        Assert-True ($end -ge $start) "Reversed synthetic DSO pair at row $Row column $column."
        $pairs++
        for ($day = $start; $day -le $end; $day = $day.AddDays(1)) {
            $set[$day.ToString('yyyy-MM-dd')] = $true
        }
    }
    return [pscustomobject]@{ Set = $set; Pairs = $pairs }
}

function Set-JournalMarker([object]$Sheet, [int]$Row, [int]$Day, [object]$Value) {
    $markerValue = if ($null -eq $Value) { '' } else { [string]$Value }
    [void]($Sheet.Cells.Item([int]$Row, [int](4 + $Day)).Value2 = $markerValue)
}

function Get-JournalRow([object]$Sheet, [string]$PersonalNumber) {
    for ($row = 8; $row -le 300; $row++) {
        if ((Cell-Text $Sheet.Cells.Item($row, 4)) -ceq $PersonalNumber) { return $row }
    }
    return 0
}

$source = (Resolve-Path -LiteralPath $WorkbookPath).Path
$testPath = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-attraction-journal-test-' + [guid]::NewGuid().ToString('N') + '.xlsm')
Copy-Item -LiteralPath $source -Destination $testPath -Force
$excel = $null
$book = $null
$dso = $null
$journal = $null
$oldDsoRow = 0
$testResult = $null

$oldPN = '000QA-JOURNAL-OLD'
$newPN = '000QA-JOURNAL-NEW'
$oldFio = 'QA Journal Existing'
$newFio = 'QA Journal New'
$rank = 'QA rank'
$basis = 'QA synthetic basis'
$update = 'Обновить'
$clear = 'Очистить месяц'

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($testPath, 0, $false)
    $staff = $book.Worksheets.Item('Штат')
    $dso = $book.Worksheets.Item('ДСО')
    $journal = $book.Worksheets.Item('Журнал привлечения')
    # Start from the operator's normal Automatic mode so the regression proves
    # that preview itself does not force a full-workbook recalculation.
    $excel.Calculation = -4105
    $excel.CalculateBeforeSave = $true
    $calculationBaseline = [int]$excel.Calculation

    $expectedVisibleSheets = @('ДСО', 'Выплаты_Без_Периодов', 'Штат', 'Настройки', 'Зачисление', 'Журнал привлечения')
    foreach ($sheetName in $expectedVisibleSheets) {
        $sheet = $book.Worksheets.Item($sheetName)
        Assert-True ([int]$sheet.Visible -eq -1) "Operator sheet is not visible: $sheetName."
    }
    foreach ($sheetName in @('PaymentCaps', 'PaymentRules', 'Employees', 'EmployeeCurrentState', 'PersonnelEvents', 'PersonnelStateSnapshots', 'PaymentAssignments', 'DocumentRegistry', 'LegalActs', 'PositionClassification', 'StaffStateSyncLog', 'EnrollmentReferenceData', 'Справочник_ВУС_Экипаж', 'Справочник_Типы_Выплат')) {
        $sheet = $book.Worksheets.Item($sheetName)
        Assert-True ([int]$sheet.Visible -ne -1) "Technical sheet is still visible: $sheetName."
    }
    foreach ($shapeName in @('ajAddEmployees', 'ajPreview', 'ajConfirm', 'ajCancel')) {
        $shape = $null
        try { $shape = $journal.Shapes.Item($shapeName) } catch {}
        Assert-True ($null -eq $shape) "Journal still contains an in-sheet button: $shapeName."
    }
    $formulaTotalRows = @()
    for ($row = 8; $row -le 300; $row++) {
        if ([bool]$journal.Cells.Item($row, 36).HasFormula) { $formulaTotalRows += $row }
    }
    Assert-True ($formulaTotalRows.Count -eq 0) ('Journal total column still contains formulas at rows: ' + ($formulaTotalRows -join ', '))

    # Verify new 38-column journal schema (no Основание) and DSO 24-pair headers (E1:AZ1)
    Assert-True ((Cell-Text $journal.Cells.Item(7, 5)) -eq '1') "Journal E7 expected '1', got '$(Cell-Text $journal.Cells.Item(7, 5))'."
    Assert-True ((Cell-Text $journal.Cells.Item(7, 35)) -eq '31') "Journal AI7 expected '31', got '$(Cell-Text $journal.Cells.Item(7, 35))'."
    Assert-True ((Cell-Text $journal.Cells.Item(7, 36)) -eq 'Итого дней') "Journal AJ7 expected 'Итого дней', got '$(Cell-Text $journal.Cells.Item(7, 36))'."
    Assert-True ((Cell-Text $journal.Cells.Item(7, 37)) -eq 'Действие') "Journal AK7 expected 'Действие', got '$(Cell-Text $journal.Cells.Item(7, 37))'."
    Assert-True ((Cell-Text $journal.Cells.Item(7, 38)) -eq 'Проверка') "Journal AL7 expected 'Проверка', got '$(Cell-Text $journal.Cells.Item(7, 38))'."
    Assert-True ((Cell-Text $journal.Cells.Item(7, 39)) -eq '') "Journal AM7 should be empty after removing Основание, got '$(Cell-Text $journal.Cells.Item(7, 39))'."
    Assert-True ([int]$journal.Range('B4').Validation.Type -eq 3 -and -not [bool]$journal.Range('B4').Validation.ShowError) 'Month dropdown B4 validation missing or blocks manual entry.'
    Assert-True ([int]$journal.Range('D4').Validation.Type -eq 3 -and -not [bool]$journal.Range('D4').Validation.ShowError) 'Year dropdown D4 validation missing or blocks manual entry.'
    Assert-True ([int]$journal.Range('AK8').Validation.Type -eq 3) 'Action dropdown AK8 validation missing.'
    for ($p = 1; $p -le 24; $p++) {
        $sc = 3 + (2 * $p)
        $ec = $sc + 1
        Assert-True ((Cell-Text $dso.Cells.Item(1, $sc)) -ceq "Начало$p") "DSO header mismatch at col $sc`: expected Начало$p, got '$(Cell-Text $dso.Cells.Item(1, $sc))'."
        Assert-True ((Cell-Text $dso.Cells.Item(1, $ec)) -ceq "Конец$p") "DSO header mismatch at col $ec`: expected Конец$p, got '$(Cell-Text $dso.Cells.Item(1, $ec))'."
    }
    Assert-True ((Cell-Text $dso.Range('AA1')) -ceq 'Начало12' -and (Cell-Text $dso.Range('AB1')) -ceq 'Конец12' -and (Cell-Text $dso.Range('AY1')) -ceq 'Начало24' -and (Cell-Text $dso.Range('AZ1')) -ceq 'Конец24') 'DSO AA1:AB1 / AY1:AZ1 headers mismatch.'

    # The test copy may originate from a workbook with a real current-month
    # roster. Isolate the synthetic scenario without touching the owner's file.
    [void]$journal.Range('A8:AL300').ClearContents()

    $excel.EnableEvents = $false
    $staffRow1 = [int]$staff.Cells.Item($staff.Rows.Count, 2).End(-4162).Row + 1
    $staffRow2 = $staffRow1 + 1
    foreach ($fixture in @(
        [pscustomobject]@{ Row = $staffRow1; PN = $oldPN; Fio = $oldFio },
        [pscustomobject]@{ Row = $staffRow2; PN = $newPN; Fio = $newFio }
    )) {
        $staff.Cells.Item($fixture.Row, 1).Value2 = $fixture.Fio
        $staff.Cells.Item($fixture.Row, 4).Value2 = $fixture.Fio
        $staff.Cells.Item($fixture.Row, 2).NumberFormat = '@'
        $staff.Cells.Item($fixture.Row, 2).Value2 = $fixture.PN
        $staff.Cells.Item($fixture.Row, 3).Value2 = $rank
        $staff.Cells.Item($fixture.Row, 27).Value2 = 'QA position'
    }

    $dsoRow = [int]$dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row + 1
    $dso.Cells.Item($dsoRow, 2).Value2 = $oldFio
    $dso.Cells.Item($dsoRow, 3).NumberFormat = '@'
    $dso.Cells.Item($dsoRow, 3).Value2 = $oldPN
    $dso.Cells.Item($dsoRow, 4).Value2 = $basis
    [void]($dso.Cells.Item($dsoRow, 5).Value2 = '31.05.2026')
    [void]($dso.Cells.Item($dsoRow, 6).Value2 = '02.06.2026')
    [void]($dso.Cells.Item($dsoRow, 7).Value2 = '01.07.2026')
    [void]($dso.Cells.Item($dsoRow, 8).Value2 = '02.07.2026')
    [void]($dso.Cells.Item($dsoRow, 9).Value2 = '20.06.2026')
    [void]($dso.Cells.Item($dsoRow, 10).Value2 = '22.06.2026')
    $dso.Range($dso.Cells.Item($dsoRow, 5), $dso.Cells.Item($dsoRow, 10)).NumberFormat = 'dd.mm.yyyy'

    # Verify month name & blank-year fallback work cleanly
    $journal.Range('B4').Value2 = 'Июнь'
    $journal.Range('D4').ClearContents()
    $excel.EnableEvents = $true
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.OpenAttractionJournal")
    Assert-True ((Cell-Text $journal.Range('B4')) -ceq 'Июнь' -and [int]$journal.Range('D4').Value2 -eq [DateTime]::Today.Year) 'Optional year fallback or Russian month name failed.'
    $excel.EnableEvents = $false
    $journal.Range('B4').Value2 = 6
    $journal.Range('D4').Value2 = 2026
    $excel.EnableEvents = $true
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.OpenAttractionJournal")
    Assert-True ((Cell-Text $journal.Range('B4')) -ceq 'Июнь' -and [int]$journal.Range('D4').Value2 -eq 2026) 'Numeric month normalization to Russian name failed.'

    # Regression: switching to the journal must not cancel Excel copy-mode.
    # This models copying a surname from Штат before opening the journal tab.
    $staff.Activate()
    $staff.Cells.Item($staffRow1, 1).Copy()
    $copyBeforeActivation = [bool]$excel.CutCopyMode
    $dso.Activate()
    $journal.Activate()
    $copyAfterActivation = [bool]$excel.CutCopyMode
    Assert-True $copyBeforeActivation 'Excel copy-mode was not established for the activation regression.'
    Assert-True $copyAfterActivation 'Activating Журнал привлечения cancelled Excel copy-mode.'
    $excel.EnableEvents = $false
    $oldJournalRow = 8
    $newJournalRow = 9
    foreach ($rowInfo in @(
        [pscustomobject]@{ Row = $oldJournalRow; PN = $oldPN; Fio = $oldFio },
        [pscustomobject]@{ Row = $newJournalRow; PN = $newPN; Fio = $newFio }
    )) {
        [void]($journal.Cells.Item([int]$rowInfo.Row, [int]1).Value2 = [int]($rowInfo.Row - 7))
        $journal.Cells.Item($rowInfo.Row, 2).Value2 = $rank
        $journal.Cells.Item($rowInfo.Row, 3).Value2 = $rowInfo.Fio
        $journal.Cells.Item($rowInfo.Row, 4).NumberFormat = '@'
        $journal.Cells.Item($rowInfo.Row, 4).Value2 = $rowInfo.PN
        $journal.Cells.Item($rowInfo.Row, 37).Value2 = $update
        foreach ($day in @(3, 4, 7, 8)) { Set-JournalMarker $journal $rowInfo.Row $day '+' }
        for ($day = 14; $day -le 20; $day++) { Set-JournalMarker $journal $rowInfo.Row $day 1 }
    }
    $excel.EnableEvents = $true

    # A live edit must defer validation and workbook calculation until the
    # explicit top-level preview command, without creating a formula.
    $calculationBeforeJournalEdit = $calculationBaseline
    $deferredTotalBeforeEdit = Cell-Text $journal.Cells.Item($oldJournalRow, 36)
    Set-JournalMarker $journal $oldJournalRow 9 '+'
    Assert-True (-not [bool]$journal.Cells.Item($oldJournalRow, 36).HasFormula) 'Journal total became a formula after a marker edit.'
    Assert-True ([int]$excel.Calculation -eq -4135) 'Journal edit did not switch Excel to manual calculation mode.'
    Assert-True ((Cell-Text $journal.Cells.Item($oldJournalRow, 36)) -ceq $deferredTotalBeforeEdit) 'Journal total changed before the explicit preview command.'
    Set-JournalMarker $journal $oldJournalRow 9 $null
    Assert-True ((Cell-Text $journal.Cells.Item($oldJournalRow, 36)) -ceq $deferredTotalBeforeEdit) 'Journal total changed during deferred marker removal.'

    $preview = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($preview -eq 'OK|2') "Expected two valid preview rows, got $preview."
    Assert-True ([int]$excel.Calculation -eq -4135) 'Preview triggered a full-workbook calculation before transfer confirmation.'
    Assert-True ((Cell-Text $journal.Cells.Item($oldJournalRow, 38)) -match '^Ок \(' -and (Cell-Text $journal.Cells.Item($oldJournalRow, 38)) -notmatch 'Замена') 'Preview replaced a valid row status with an action explanation.'
    Assert-True ((Cell-Text $journal.Cells.Item(306, 3)) -match '01\.06\.2026|02\.06\.2026') 'Preview did not show the old target-month periods.'
    Assert-True ((Cell-Text $journal.Cells.Item(306, 4)) -match '03\.06\.2026') 'Preview did not show the replacement target-month period.'
    Assert-True ([int]$journal.Cells.Item(306, 5).Value2 -eq 11) 'Preview day count is not 11 for the June control example.'
    Assert-True ([int]$journal.Cells.Item($oldJournalRow, 36).Value2 -eq 11) 'Explicit preview did not write the macro journal total.'

    # Any edit after preview must invalidate the preview and defer calculation
    # again, so confirmation cannot transfer stale data.
    Set-JournalMarker $journal $oldJournalRow 9 '+'
    Assert-True ([int]$excel.Calculation -eq -4135) 'Post-preview journal edit did not defer calculation.'
    Assert-True ([string]::IsNullOrWhiteSpace((Cell-Text $journal.Cells.Item(306, 1)))) 'Post-preview journal edit retained a stale preview.'
    Set-JournalMarker $journal $oldJournalRow 9 $null
    $preview = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($preview -eq 'OK|2') "Preview did not rebuild after a post-preview edit: $preview."
    Assert-True ([int]$excel.Calculation -eq -4135) 'Rebuilt preview triggered a full-workbook calculation before transfer confirmation.'

    $commit = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.CommitAttractionJournalTransfer", $true)
    Assert-True ($commit -like 'OK|*') "Commit did not succeed: $commit"
    Assert-True ([int]$excel.Calculation -eq $calculationBeforeJournalEdit) "Transfer confirmation did not restore the calculation mode active before the journal edit. expected=$calculationBeforeJournalEdit actual=$([int]$excel.Calculation)."
    $oldDsoRow = Find-RowByPersonalNumber $dso $oldPN
    $newDsoRow = Find-RowByPersonalNumber $dso $newPN
    $oldDates = Read-DsoDateSet $dso $oldDsoRow
    $newDates = Read-DsoDateSet $dso $newDsoRow
    $expectedOld = @{}
    foreach ($date in @('2026-05-31', '2026-06-03', '2026-06-04', '2026-06-07', '2026-06-08', '2026-06-14', '2026-06-15', '2026-06-16', '2026-06-17', '2026-06-18', '2026-06-19', '2026-06-20', '2026-07-01', '2026-07-02')) { $expectedOld[$date] = $true }
    Assert-True ($oldDates.Set.Count -eq $expectedOld.Count) 'Existing DSO row changed days outside the selected month or kept removed days.'
    foreach ($date in $expectedOld.Keys) { Assert-True $oldDates.Set.ContainsKey($date) "Existing DSO row is missing $date." }
    Assert-True ($oldDates.Pairs -eq 5) "Existing DSO row should contain five inclusive pairs, got $($oldDates.Pairs)."
    Assert-True ((Cell-Text $dso.Cells.Item($oldDsoRow, 2)) -ceq $oldFio) 'Existing DSO FIO changed.'
    Assert-True ((Cell-Text $dso.Cells.Item($oldDsoRow, 4)) -ceq $basis) 'Existing DSO basis changed.'
    Assert-True ($newDates.Set.Count -eq 11 -and $newDates.Pairs -eq 3) 'New DSO row does not contain the 11-day / three-pair result.'
    Assert-True ((Cell-Text $dso.Cells.Item($newDsoRow, 4)) -ceq '') 'New DSO row should have empty basis after removing Основание from journal.'

    $excel.EnableEvents = $true
    $journal.Range('B4').Value2 = 7
    $journal.Range('D4').Value2 = 2026
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.OpenAttractionJournal")
    $journal.Range('B4').Value2 = 6
    $journal.Range('D4').Value2 = 2026
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.OpenAttractionJournal")
    $loadedNewRow = Get-JournalRow $journal $newPN
    Assert-True ($loadedNewRow -gt 0) 'Stored June row was not restored after switching month and reopening the journal.'
    Assert-True ((Cell-Text $journal.Cells.Item($loadedNewRow, 7)) -eq '+') 'Stored day 3 marker was not restored.'

    $excel.EnableEvents = $false
    Set-JournalMarker $journal $loadedNewRow 5 'X'
    $excel.EnableEvents = $true
    $invalid = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($invalid -like 'INVALID|*') 'Unknown journal marker did not block the preview.'
    Assert-True ((Cell-Text $journal.Cells.Item($loadedNewRow, 38)) -match 'PN=.*I[0-9]+') 'Invalid marker status does not include personal number and cell address.'
    $stalePreviewSentinel = 'STALE_PREVIEW_SENTINEL'
    $journal.Cells.Item(306, 1).Value2 = $stalePreviewSentinel
    $invalidAfterSentinel = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($invalidAfterSentinel -like 'INVALID|*') 'Invalid marker did not remain blocked on the stale-preview check.'
    $stalePreviewCells = @()
    for ($previewRow = 305; $previewRow -le 307; $previewRow++) {
        for ($previewColumn = 1; $previewColumn -le 8; $previewColumn++) {
            if ((Cell-Text $journal.Cells.Item($previewRow, $previewColumn)) -ceq $stalePreviewSentinel) { $stalePreviewCells += "$previewRow/$previewColumn" }
        }
    }
    Assert-True ($stalePreviewCells.Count -eq 0) ('Invalid preview retained stale content at: ' + ($stalePreviewCells -join ', '))
    $dso.Activate()
    Assert-True (-not [bool]$excel.Run("'$($book.Name)'!mdlAttractionJournal.IsAttractionJournalActive")) 'Journal active-sheet guard accepted a different sheet.'
    $journal.Activate()
    Assert-True ([bool]$excel.Run("'$($book.Name)'!mdlAttractionJournal.IsAttractionJournalActive")) 'Journal active-sheet guard rejected the journal sheet.'
    $excel.EnableEvents = $false
    Set-JournalMarker $journal $loadedNewRow 5 $null
    $excel.EnableEvents = $true

    $journal.Range('B4').Value2 = 2
    $journal.Range('D4').Value2 = 2028
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.OpenAttractionJournal")
    $excel.EnableEvents = $false
    $leapRow = 8
    $journal.Cells.Item($leapRow, 1).Value2 = 1
    $journal.Cells.Item($leapRow, 2).Value2 = $rank
    $journal.Cells.Item($leapRow, 3).Value2 = $newFio
    $journal.Cells.Item($leapRow, 4).NumberFormat = '@'
    $journal.Cells.Item($leapRow, 4).Value2 = $newPN
    $journal.Cells.Item($leapRow, 37).Value2 = $update
    Set-JournalMarker $journal $leapRow 29 '+'
    $excel.EnableEvents = $true
    $leapPreview = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($leapPreview -eq 'OK|1') "Leap-year day 29 did not pass preview: $leapPreview"

    $journal.Range('B4').Value2 = 6
    $journal.Range('D4').Value2 = 2026
    [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.OpenAttractionJournal")
    $loadedNewRow = Get-JournalRow $journal $newPN
    $excel.EnableEvents = $false
    for ($day = 1; $day -le 31; $day++) { Set-JournalMarker $journal $loadedNewRow $day $null }
    $journal.Cells.Item($loadedNewRow, 37).Value2 = $update
    $excel.EnableEvents = $true
    $emptyPreview = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($emptyPreview -eq 'OK|2') "Empty marker row should be a safe no-op: $emptyPreview"
    Assert-True ((Cell-Text $journal.Cells.Item(307, 8)) -match 'ДСО|дн|месяц|month|empty|Empty') 'Preview did not explain why empty markers do not clear DSO.'
    $excel.EnableEvents = $false
    $journal.Cells.Item($loadedNewRow, 37).Value2 = $clear
    $excel.EnableEvents = $true
    $clearPreview = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
    Assert-True ($clearPreview -eq 'OK|2') "Explicit clear should be previewable: $clearPreview"
    Assert-True ([string]::IsNullOrWhiteSpace((Cell-Text $journal.Cells.Item(307, 4))) -or (Cell-Text $journal.Cells.Item(307, 4)) -eq '') 'Explicit clear did not show an empty after-month preview.'

    $testResult = 'ATTRACTION_JOURNAL_TEST_OK|activation-copy=PASS|deferred-calc=PASS|macro-totals=PASS|preview=PASS|commit=PASS|persistence=PASS|markers=PASS|leap=PASS|explicit-clear=PASS|rollback=NOT_RUN'
}
catch {
    $details = ''
    if ($null -ne $journal) {
        for ($diagnosticRow = 306; $diagnosticRow -le 307; $diagnosticRow++) {
            $details += '|diag' + $diagnosticRow + '=' + (Cell-Text $journal.Cells.Item($diagnosticRow, 7)) + ':' + (Cell-Text $journal.Cells.Item($diagnosticRow, 8))
        }
    }
    if ($null -ne $dso -and $oldDsoRow -gt 0) {
        $details += '|dsoE24=' + (Cell-Text $dso.Cells.Item($oldDsoRow, 5)) + '|formula=' + ([string]$dso.Cells.Item($oldDsoRow, 5).Formula) + '|hasFormula=' + ([string]$dso.Cells.Item($oldDsoRow, 5).HasFormula) + '|type=' + ([string]$dso.Cells.Item($oldDsoRow, 5).Value2.GetType().FullName)
    }
    $testResult = 'ATTRACTION_JOURNAL_TEST_FAIL|line=' + $_.InvocationInfo.ScriptLineNumber + '|' + $_.Exception.Message + $details
}
finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $testPath) { Remove-Item -LiteralPath $testPath -Force -ErrorAction SilentlyContinue }
}

Write-Output $testResult
if ($testResult -like 'ATTRACTION_JOURNAL_TEST_FAIL|*') { exit 1 }
