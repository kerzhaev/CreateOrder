[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$WorkbookPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Component-Code([object]$Workbook, [string]$ComponentName) {
    $component = $Workbook.VBProject.VBComponents.Item($ComponentName)
    $module = $component.CodeModule
    if ($module.CountOfLines -le 0) { return '' }
    return $module.Lines(1, $module.CountOfLines)
}

function Cell-Text([object]$Cell) {
    try {
        if ($null -eq $Cell.Value2) { return '' }
        return ([string]$Cell.Value2).Trim()
    } catch { return '' }
}

$source = (Resolve-Path -LiteralPath $WorkbookPath).Path
$testPath = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-number-list-' + [guid]::NewGuid().ToString('N') + '.xlsm')
Copy-Item -LiteralPath $source -Destination $testPath -Force
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($testPath, 0, $false)

    $journalCode = Component-Code $book 'mdlAttractionJournal'
    Assert-True ($journalCode.Contains('frmAttractionJournalNumberList.Show')) 'Journal add command does not route to the multiline form.'
    Assert-True (-not ($journalCode -match 'Application\.InputBox')) 'Native Application.InputBox remains in the journal add module.'
    Assert-True ($journalCode.Contains('BuildAttractionJournalEmployeeListPreview')) 'Journal list preflight API is missing.'

    $formCode = Component-Code $book 'frmAttractionJournalNumberList'
    foreach ($requiredText in @('txtNumbers_Change', 'BuildAttractionJournalEmployeeListPreview', 'mPreviewRaw', 'btnAdd.Enabled = False')) {
        Assert-True ($formCode.Contains($requiredText)) "Number-list form is missing: $requiredText"
    }

    $probeComponent = $book.VBProject.VBComponents.Add(1)
    $probeComponent.Name = 'mdlNumberListCompileProbe'
    $probeCode = @'
Option Explicit
Public Function ProbeNumberListForm() As String
    Dim numberListForm As Object
    Set numberListForm = VBA.UserForms.Add("frmAttractionJournalNumberList")
    ProbeNumberListForm = CStr(numberListForm.Controls("txtNumbers").MultiLine) & "|" & _
        CStr(numberListForm.Controls("txtSummary").Locked) & "|" & _
        CStr(numberListForm.Controls("btnPreview").Enabled) & "|" & _
        CStr(numberListForm.Controls("btnAdd").Enabled)
    Unload numberListForm
End Function
'@
    [void]$probeComponent.CodeModule.AddFromString($probeCode)
    $formProbe = [string]$excel.Run("'$($book.Name)'!mdlNumberListCompileProbe.ProbeNumberListForm")
    [void]$book.VBProject.VBComponents.Remove($probeComponent)
    Assert-True ($formProbe -eq 'True|True|True|False') "Unexpected number-list form controls: $formProbe"

    $journal = $book.Worksheets.Item('Журнал привлечения')
    $staff = $book.Worksheets.Item('Штат')
    $excel.EnableEvents = $false
    $journal.Range('A8:AM300').ClearContents()
    $journal.Range('B4').Value2 = 12
    $journal.Range('D4').Value2 = 2026
    $prefix = 'NL-QA-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    $validA = $prefix + '-A'
    $validB = $prefix + '-B'
    $unknown = $prefix + '-X'
    $staffRow = [int]$staff.Cells.Item($staff.Rows.Count, 2).End(-4162).Row + 1
    $staff.Cells.Item($staffRow, 2).NumberFormat = '@'
    $staff.Cells.Item($staffRow, 2).Value2 = $validA
    $staff.Cells.Item($staffRow, 3).Value2 = 'рядовой'
    $staff.Cells.Item($staffRow, 4).Value2 = 'Список Тестов Антон'
    $staff.Cells.Item($staffRow + 1, 2).NumberFormat = '@'
    $staff.Cells.Item($staffRow + 1, 2).Value2 = $validB
    $staff.Cells.Item($staffRow + 1, 3).Value2 = 'рядовой'
    $staff.Cells.Item($staffRow + 1, 4).Value2 = 'Список Тестов Борис'
    $excel.EnableEvents = $true

    $before = (Cell-Text $journal.Range('A8')) + '|' + (Cell-Text $journal.Range('D8')) + '|' + (Cell-Text $journal.Range('AM8'))
    $raw = $validA + ',' + $validA + [Environment]::NewLine + $validB + ' ' + $unknown
    $preview = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalEmployeeListPreview", $raw)
    $after = (Cell-Text $journal.Range('A8')) + '|' + (Cell-Text $journal.Range('D8')) + '|' + (Cell-Text $journal.Range('AM8'))
    $parts = $preview -split '\|', 12
    Assert-True ($parts.Count -ge 11) "Number-list preview has too few fields: $preview"
    Assert-True ($parts[0] -eq 'READY' -and $parts[1] -eq '2026-12') "Number-list preview state/period is wrong: $preview"
    Assert-True ($parts[2] -eq '4' -and $parts[3] -eq '2' -and $parts[4] -eq '2') "Number-list counts are wrong: $preview"
    Assert-True ($parts[5] -eq '0' -and $parts[6] -eq '1' -and $parts[7] -eq '1' -and $parts[8] -eq '0' -and $parts[9] -eq '0') "Number-list duplicate/unknown counts are wrong: $preview"
    Assert-True ($before -ceq $after) 'Number-list preview changed the journal before confirmation.'
    Assert-True ($preview.Contains($validA) -and $preview.Contains($unknown)) 'Number-list preview omitted problem details.'

    $book.Close($false)
    $book = $null
    $excel.Quit()
    $excel = $null
    Write-Output "ATTRACTION_JOURNAL_NUMBER_LIST_OK|preview=$preview|controls=$formProbe|no-write=PASS|native-input=REMOVED"
}
finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $testPath) { Remove-Item -LiteralPath $testPath -Force -ErrorAction SilentlyContinue }
}
