[CmdletBinding()]
param([string]$WorkbookPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm'))
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Check($ok, $why) { if (!$ok) { throw $why } }
function Preview { [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus") }
function Commit { [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.CommitAttractionJournalTransfer", $true) }
function State { "$($excel.EnableEvents)|$($excel.ScreenUpdating)|$($excel.DisplayAlerts)|$($excel.Calculation)|$($excel.CalculateBeforeSave)|$($book.ActiveSheet.Name)|$($book.Sheets.Count)" }
function Cells {
    # Include cells outside the write set, the reference into the blank row,
    # the existing formula, validation and formatting on the prospective row.
    $items = foreach ($addr in 'B2','C2','D2','E2','F2','G2','H2','BA2','BB2','A3','B3','C3','D3','E3','F3','G3','BA3','BB3','E4') {
        $cell = $d.Range($addr)
        "$addr/$($cell.Formula)/$($cell.NumberFormat)/$($cell.Interior.Color)/$($cell.Borders.Item(9).LineStyle)"
    }
    $validationType = ''
    $commentText = ''
    try { $validationType = [string]$d.Range('C3').Validation.Type } catch {}
    try { if ($null -ne $d.Range('E2').Comment) { $commentText = [string]$d.Range('E2').Comment.Text() } } catch {}
    ($items -join '|') + "|$validationType|$commentText"
}
function Blocked($case, $address, $pattern) {
    $before = Cells
    $preview = Preview
    $reason = [string]$j.Range($address).Value2
    Check ($preview -like 'INVALID|*' -and $reason -match $pattern) "$case preview=$preview reason=$reason"
    Check ((Commit) -like 'INVALID|*' -and (Cells) -ceq $before) "$case wrote DSO"
    "BLOCKED|$case|$address|$reason"
}

$src = (Resolve-Path -LiteralPath $WorkbookPath).Path
$sha = (Get-FileHash $src).Hash
$dir = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-rollback-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $dir
$copy = Join-Path $dir 'JournalQA.xlsm'
Copy-Item -LiteralPath $src -Destination $copy
"INPUT|$sha|$dir"
$excel = $book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($copy,0,$false)
    $mod = $book.VBProject.VBComponents.Item('mdlAttractionJournal').CodeModule
    # Only in the unsaved scratch project. Fail after two real writes and before
    # the third. A different exception or an earlier failure cannot pass.
    $code = $mod.Lines(1,$mod.CountOfLines) -split '\r?\n'
    $hits = @(0..($code.Count-1) | Where-Object { $code[$_] -match '^\s+ApplyTransferPlanItem wsDso,' })
    Check ($hits.Count -eq 1) 'No unique post-write injection point'
    $mod.InsertLines($hits[0]+2,@'
            If plan("pn") = "000-QA-B" And ws.Range("BA4").Value2 = "INJECT" Then
                If wsDso.Range("C3").Value2 <> "000-QA-B" Or CLng(wsDso.Range("E3").Value2) <> CLng(DateSerial(2026, 6, 4)) Or CLng(wsDso.Range("E2").Value2) <> CLng(DateSerial(2026, 6, 3)) Then Err.Raise 2106, , "QA writes missing"
                Err.Raise 2107, , "QA_AFTER_TWO_WRITES"
            End If
'@)
    $d = $book.Worksheets.Item('ДСО')
    $j = $book.Worksheets.Item('Журнал привлечения')
    $s = $book.Worksheets.Item('Штат')
    $j.Activate()
    $j.Range('B4').Value2 = 6
    $j.Range('D4').Value2 = 2026
    $j.Range('A8:AM300').ClearContents()
    $d.Range("B2:AZ$([Math]::Max(4,$d.UsedRange.Rows.Count))").ClearContents()
    $r = [int]$s.Cells.Item($s.Rows.Count,2).End(-4162).Row + 1
    foreach ($n in 0..2) {
        $id = '000-QA-' + ('A','B','C')[$n]
        $name = ('Первый Тест','Второй Тест','Третий Тест')[$n]
        $s.Cells.Item($r+$n,2).Value2 = $id
        $s.Cells.Item($r+$n,3).Value2 = 'рядовой'
        $s.Cells.Item($r+$n,4).Value2 = $name
        $j.Cells.Item(8+$n,3).Value2 = $name
        $j.Cells.Item(8+$n,4).Value2 = $id
        $j.Cells.Item(8+$n,5).Value2 = 'QA'
        $j.Cells.Item(8+$n,8+$n).Value2 = '+'
    }
    $d.Range('B2').Value2 = 'Первый Тест'
    $d.Range('C2').Value2 = '000-QA-A'
    $d.Range('D2').Value2 = 'basis'
    $d.Range('E2').Value2 = '01.06.2026'
    $d.Range('F2').Value2 = '01.06.2026'
    $d.Range('E2:F2').NumberFormat = 'yyyy-mm-dd'
    $d.Range('E2').ClearComments()
    $null = $d.Range('E2').AddComment('keep')
    $d.Range('BA1').Value2 = 'QA formula'
    $d.Range('BA2').Formula = '=F2-E2+1'
    $d.Range('BB2').Formula = '=ISBLANK(C3)'
    $d.Range('E3').Interior.Color = 123456
    $d.Range('E3').Borders.Item(9).LineStyle = 1
    $d.Range('E4').Interior.Color = 654321
    $d.Range('C3').Validation.Delete()
    $d.Range('C3').Validation.Add(6,1,1,0,40)
    $j.Range('BA4').Value2 = 'INJECT'
    $excel.EnableEvents = $true
    $excel.ScreenUpdating = $false
    $excel.Calculation = -4135
    $excel.CalculateBeforeSave = $true

    # Regression: a blocked preview is still a completed preview attempt.
    # Confirm must report the validation block, not the generic
    # "preview required" message, and it must not write to DSO.
    $j.Range('E9').ClearContents()
    $blockedDsoBefore = Cells
    $blockedPreview = Preview
    $blockedConfirm = Commit
    Check ($blockedPreview -like 'INVALID|*') "Blocked-preview fixture unexpectedly passed: $blockedPreview"
    Check ($blockedConfirm -like 'INVALID|*' -and $blockedConfirm -notmatch 'Сначала предпросмотр' -and $blockedConfirm -match 'Предпросмотр выполнен|перенос заблокирован') "Confirm hid the blocked preview: $blockedConfirm"
    Check ((Cells) -ceq $blockedDsoBefore) 'Blocked preview confirmation wrote to DSO.'
    "BLOCKED_PREVIEW_CONFIRM|preview=$blockedPreview|confirm=$blockedConfirm"
    $j.Range('E9').Value2 = 'QA'

    # A newly pasted journal row without a day mark must explain the exact
    # correction and block the whole transfer without touching DSO.
    $j.Range('J10').ClearContents()
    $noDaysDsoBefore = Cells
    $noDaysPreview = Preview
    $noDaysReason = [string]$j.Range('AM10').Value2
    $noDaysConfirm = Commit
    Check ($noDaysPreview -like 'INVALID|*' -and $noDaysReason -match '^У новой строки нет отмеченных дней\.') "New-row day validation was unclear: preview=$noDaysPreview reason=$noDaysReason"
    Check ($noDaysConfirm -like 'INVALID|*' -and (Cells) -ceq $noDaysDsoBefore) 'New row without days changed DSO.'
    "BLOCKED_NEW_NO_DAYS|preview=$noDaysPreview|reason=$noDaysReason|confirm=$noDaysConfirm"
    $j.Range('J10').Value2 = '+'

    $preview = Preview
    Check ($preview -eq 'OK|3') "Rollback fixture preview=$preview $($j.Range('AM8').Value2)"
    $before = Cells
    $flags = State
    $failed = Commit
    $after = Cells
    "INJECTION|$failed|cells=$($after -ceq $before)|flags=$((State) -ceq $flags)|before=$flags|after=$(State)|reference=$($d.Range('BB2').Formula)|format=$($d.Range('E2').NumberFormat)"
    Check ($failed -like 'FAIL|*QA_AFTER_TWO_WRITES*') 'Original injected failure lost'
    Check ($after -ceq $before) "Rollback changed cells. Before $before. After $after"
    Check ((State) -ceq $flags) "Rollback changed Excel settings $flags -> $(State)"
    Check ((Commit) -like 'INVALID|*') 'Failed transfer could be confirmed again without review'
    $j.Range('BA4').ClearContents()
    $excel.EnableEvents = $false
    $excel.Calculation = -4105
    $excel.CalculateBeforeSave = $false
    $flags = State
    Check ((Preview) -eq 'OK|3') 'Recovery preview failed'
    $retry = Commit
    Check ($retry -like 'OK|*' -and (State) -ceq $flags) "Retry failed $retry"
    Check ($d.Range('C3').Value2 -eq '000-QA-B' -and $d.Range('C4').Value2 -eq '000-QA-C') 'New rows misplaced'
    Check ($d.Range('BA3').Formula -eq '=F3-E3+1' -and $d.Range('BA2').Formula -eq '=F2-E2+1') 'Incorrect relative formula'
    $post = Cells
    Check ((Commit) -like 'INVALID|*') 'Double confirmation passed'
    Check ((Preview) -eq 'OK|3') 'Repeat preview failed'
    $repeat = Commit
    Check ($repeat -like 'OK|*' -and (Cells) -ceq $post -and $d.Cells.Item($d.Rows.Count,3).End(-4162).Row -eq 4) "Repeat changed DSO $repeat"
    "RETRY_AND_REPEAT|$retry|$repeat"

    $j.Range('D9').Value2 = '000-QA-A'
    Blocked 'journal duplicate' AM9 'дубл|повтор'
    $j.Range('D9').Value2 = '000-QA-B'
    $s.Cells.Item($r+3,2).Value2 = '000-QA-A'
    Blocked 'staff duplicate' AM8 'дубл|повтор|несколько'
    $s.Cells.Item($r+3,2).ClearContents()
    $d.Range('C5').Value2 = '000-QA-A'
    Blocked 'DSO duplicate' AM8 'дубл|повтор|несколько'
    $d.Range('C5').ClearContents()
    $j.Range('D8').Value2 = '000-QA-X'
    Blocked 'unknown' AM8 'не найден|отсутств|неизвест'
    $j.Range('D8').Value2 = '000-QA-A'
    $j.Range('C8').Value2 = 'Второй Тест'
    Blocked 'wrong name' AM8 'сопад|совпад|отлич|расхожд'
    $j.Range('C8').Value2 = 'Первый Тест'
    $j.Range('B8').Value2 = 'другое'
    Blocked 'wrong rank' AM8 'сопад|совпад|отлич|расхожд'
    $j.Range('B8').ClearContents()
    $d.Range('B2').Value2 = 'Второй Тест'
    Blocked 'wrong DSO name' AM8 'сопад|совпад|отлич|расхожд'
    $d.Range('B2').Value2 = 'Первый Тест'
    $j.Range('D9').ClearContents()
    Blocked 'name without number mixed with valid rows' AM9 'номер'
    $j.Range('D9').Value2 = '000-QA-B'
    $excel.EnableEvents = $true
    Check ((Preview) -eq 'OK|3') 'Edit fixture invalid'
    $j.Range('K8').Value2 = '+'
    Check ((Commit) -like 'INVALID|*' -and (Cells) -ceq $post) 'Journal edit did not invalidate confirmation'
    Check ((Preview) -eq 'OK|3') 'DSO edit fixture invalid'
    $d.Range('F2').Value2 = '06.06.2026'
    $changed = Cells
    Check ((Commit) -like 'INVALID|*' -and (Cells) -ceq $changed) 'Unreviewed DSO replacement committed'

    # Exact J05 fixture from the operator specification: four rows have day
    # marks and two rows are initially empty. The whole transfer must stay
    # blocked until both rows are corrected, then all six rows must commit
    # without duplication. This remains on the disposable workbook only.
    $excel.EnableEvents = $false
    $j05LastDso = [int]$d.Cells.Item($d.Rows.Count, 3).End(-4162).Row
    if ($j05LastDso -ge 2) { $d.Range("A2:AZ$j05LastDso").ClearContents() }
    $j.Range('A8:AM300').ClearContents()
    $j.Range('B4').Value2 = 12
    $j.Range('D4').Value2 = 2026
    $j05People = @(
        @{ id = 'J05-QA-A'; name = 'J05 Alpha'; marked = $true },
        @{ id = 'J05-QA-B'; name = 'J05 Bravo'; marked = $true },
        @{ id = 'J05-QA-C'; name = 'J05 Charlie'; marked = $true },
        @{ id = 'J05-QA-D'; name = 'J05 Delta'; marked = $true },
        @{ id = 'J05-QA-E'; name = 'J05 Echo'; marked = $false },
        @{ id = 'J05-QA-F'; name = 'J05 Foxtrot'; marked = $false }
    )
    $j05StaffRow = [int]$s.Cells.Item($s.Rows.Count, 2).End(-4162).Row + 1
    for ($i = 0; $i -lt $j05People.Count; $i++) {
        $person = $j05People[$i]
        $staffLine = $j05StaffRow + $i
        $journalLine = 8 + $i
        $s.Cells.Item($staffLine, 2).Value2 = $person.id
        $s.Cells.Item($staffLine, 3).Value2 = 'рядовой'
        $s.Cells.Item($staffLine, 4).Value2 = $person.name
        $j.Cells.Item($journalLine, 3).Value2 = $person.name
        $j.Cells.Item($journalLine, 4).Value2 = $person.id
        $j.Cells.Item($journalLine, 5).Value2 = 'J05 basis'
        if ($person.marked) { $j.Cells.Item($journalLine, 6).Value2 = '+' }
    }
    $excel.EnableEvents = $true
    $j05Fixture = @(8..13 | ForEach-Object { 'row={0};D={1};F={2};AL={3}' -f $_, $j.Cells.Item($_, 4).Value2, $j.Cells.Item($_, 6).Value2, $j.Cells.Item($_, 38).Value2 })
    "J05_FIXTURE|$($j05Fixture -join ',')"
    $j05PreviewBlocked = Preview
    $j05Reasons = @(8..13 | ForEach-Object { [string]$j.Range("AM$_").Value2 } | Where-Object { $_ -match 'нет отмеченных дней' })
    Check ($j05PreviewBlocked -like 'INVALID|*' -and $j05Reasons.Count -eq 2) "J05 did not expose exactly two no-day errors: preview=$j05PreviewBlocked errors=$($j05Reasons.Count)"
    $j05BlockedCommit = Commit
    Check ($j05BlockedCommit -like 'INVALID|*' -and [string]$d.Range('C2').Value2 -eq '') 'J05 blocked confirmation changed DSO.'
    "J05_BLOCKED|preview=$j05PreviewBlocked|errors=$($j05Reasons.Count)|confirm=$j05BlockedCommit"

    $j.Range('F12').Value2 = '+'
    $j.Range('F13').Value2 = '+'
    $j05PreviewFixed = Preview
    Check ($j05PreviewFixed -eq 'OK|6') "J05 correction did not unblock all six rows: $j05PreviewFixed"
    $j05Commit = Commit
    Check ($j05Commit -like 'OK|*') "J05 corrected transfer failed: $j05Commit"
    $j05Ids = @($j05People | ForEach-Object id)
    $j05Written = @(2..100 | ForEach-Object { [string]$d.Cells.Item($_, 3).Value2 } | Where-Object { $j05Ids -contains $_ })
    Check ($j05Written.Count -eq 6) "J05 wrote $($j05Written.Count) employees instead of six"
    $j05RepeatPreview = Preview
    Check ($j05RepeatPreview -eq 'OK|6') "J05 repeat preview failed: $j05RepeatPreview"
    $j05RepeatCommit = Commit
    Check ($j05RepeatCommit -like 'OK|*' -and $j05RepeatCommit -match 'добавлено=0|added=0') "J05 repeat created a duplicate: $j05RepeatCommit"
    "J05_FOUR_PLUS_TWO_OK|blockedErrors=$($j05Reasons.Count)|preview=$j05PreviewFixed|commit=$j05Commit|repeat=$j05RepeatCommit|written=$($j05Written.Count)"
    'JOURNAL_SAFETY_OK|rollback|retry|repeat|identity|stale-preview|settings|no-save'
} finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Check ((Get-FileHash $copy).Hash -eq $sha) 'Scratch workbook saved'
    Check ((Get-FileHash $src).Hash -eq $sha) 'Source changed during test'
}
