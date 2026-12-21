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

$modulePath = Join-Path $SourceDirectory 'mdlWordImport.bas'
$vbaEncoding = [Text.Encoding]::GetEncoding(1251)
$moduleText = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $modulePath).Path, $vbaEncoding)

function Assert-Condition([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

Assert-Condition ($moduleText.Contains('Private Const DSO_LAST_PERIOD_COLUMN As Long = 52')) 'DSO period upper bound is missing.'
Assert-Condition ($moduleText.Contains('pCol <= DSO_LAST_PERIOD_START_COLUMN')) 'Free-pair search is not bounded to E:AZ.'
Assert-Condition ($moduleText.Contains('If maxCol > DSO_LAST_PERIOD_COLUMN Then maxCol = DSO_LAST_PERIOD_COLUMN')) 'Duplicate scan is not bounded to E:AZ.'
Assert-Condition ($moduleText.Contains('If lastCol > DSO_LAST_PERIOD_COLUMN Then lastCol = DSO_LAST_PERIOD_COLUMN')) 'Period sorting is not bounded to E:AZ.'
Assert-Condition ($moduleText.Contains('HasDsoDataAfterPeriodZone(ws, lastRow)')) 'Row sorting does not protect service data after AZ.'
Assert-Condition ($moduleText.Contains('On Error GoTo Failed')) 'Word import does not have a rollback error path.'
Assert-Condition ($moduleText.Contains('snapshotRange.Formula = snapshotValues')) 'Word import rollback does not restore the DSO snapshot.'
Assert-Condition ($moduleText.Contains('ApplyDictToDSOSheet = "FAIL|" & failureDescription')) 'Word import failure is not returned to the caller.'
Assert-Condition ($moduleText.Contains('previousScreenUpdating = Application.ScreenUpdating') -and $moduleText.Contains('Application.StatusBar = previousStatusBar')) 'Word import does not restore the caller Excel settings.'
$previewIndex = $moduleText.IndexOf('previewText = BuildWordImportPreviewText', [StringComparison]::Ordinal)
$applyIndex = $moduleText.IndexOf('finalReport = ApplyDictToDSOSheet', [StringComparison]::Ordinal)
$cancelIndex = $moduleText.IndexOf('GoTo CleanUp', $previewIndex, [StringComparison]::Ordinal)
Assert-Condition ($previewIndex -ge 0 -and $applyIndex -gt $previewIndex -and $cancelIndex -gt $previewIndex -and $cancelIndex -lt $applyIndex) 'Word import preview/cancel guard is not before the write call.'

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$artifactDirectory = Join-Path $projectRoot ('Trash\word-import-bounds-' + $stamp)
New-Item -ItemType Directory -Path $artifactDirectory -Force | Out-Null
$probeWorkbook = Join-Path $artifactDirectory 'CreateOrder.word-import-bounds.probe.xlsm'
Copy-Item -LiteralPath (Resolve-Path -LiteralPath $WorkbookPath).Path -Destination $probeWorkbook -Force
$fixturePath = Join-Path $artifactDirectory 'word-import-bounds-fixture.htm'
$personNumber = 'W14TEST001'
$fixture = @"
<html><body><table>
<tr><th>FIO</th><th>Unused</th><th>Unused2</th><th>ID</th><th>Start</th><th>End</th></tr>
<tr><td>W14 TEST</td><td></td><td>W14 TEST</td><td>$personNumber</td><td>02.02.2026</td><td>02.02.2026</td></tr>
</table></body></html>
"@
[IO.File]::WriteAllText($fixturePath, $fixture, $vbaEncoding)

$excel = $null
$book = $null
$dso = $null
$parsed = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $book = $excel.Workbooks.Open($probeWorkbook, 0, $false)
    $excel.EnableEvents = $false
    $dsoSheetName = [string]::Concat([char]0x0414, [char]0x0421, [char]0x041E)
    $dso = $book.Worksheets.Item($dsoSheetName)

    $lastRow = $dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    if ($lastRow -lt 2) { $lastRow = 1 }
    $seedRow = $lastRow + 1
    $dso.Cells.Item($seedRow, 1).Value2 = $seedRow - 1
    $dso.Cells.Item($seedRow, 2).Value2 = 'W14 TEST'
    $dso.Cells.Item($seedRow, 3).Value = [string]$personNumber
    for ($column = 5; $column -le 51; $column += 2) {
        $dso.Cells.Item($seedRow, $column).Value2 = '01.01.2026'
        $dso.Cells.Item($seedRow, $column + 1).Value2 = '01.01.2026'
    }
    $dso.Cells.Item($seedRow, 53).Value2 = 'SERVICE-BA'
    $dso.Cells.Item($seedRow, 54).Formula = '=1+1'
    $dso.Cells.Item($seedRow, 55).Value2 = 'SERVICE-BC'
    $dso.Cells.Item($seedRow, 56).Formula = '=2+2'
    $excel.EnableEvents = $true

    $macroPrefix = "'{0}'!mdlWordImport." -f $book.Name
    $parsed = $excel.Run($macroPrefix + 'ParseHTMLToDict', $fixturePath)
    Assert-Condition ($null -ne $parsed -and $parsed.Count -eq 1) 'Word fixture did not produce exactly one parsed employee.'
    $result = [string]$excel.Run($macroPrefix + 'ApplyDictToDSOSheet', $parsed, '')

    $foundRows = @()
    $lastCheckRow = $dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    for ($row = 2; $row -le $lastCheckRow; $row++) {
        if ([string]$dso.Cells.Item($row, 3).Value2 -eq $personNumber) { $foundRows += $row }
    }
    Assert-Condition ($foundRows.Count -eq 1) 'The seeded employee was not found after the bounded import.'
    $foundRow = [int]$foundRows[0]

    Assert-Condition ([string]$dso.Cells.Item($foundRow, 53).Value2 -eq 'SERVICE-BA') 'BA was changed by Word import.'
    Assert-Condition ([string]$dso.Cells.Item($foundRow, 54).Formula -eq '=1+1') 'BB formula was changed by Word import.'
    Assert-Condition ([string]$dso.Cells.Item($foundRow, 55).Value2 -eq 'SERVICE-BC') 'BC was changed by Word import.'
    Assert-Condition ([string]$dso.Cells.Item($foundRow, 56).Formula -eq '=2+2') 'BD formula was changed by Word import.'
    for ($column = 57; $column -le 60; $column++) {
        Assert-Condition ([string]$dso.Cells.Item($foundRow, $column).Value2 -eq '') ('Unexpected write after AZ at column ' + $column)
    }
    Assert-Condition ([string]$dso.Cells.Item($foundRow, 52).Value2 -eq '01.01.2026') 'AZ was not preserved.'
    Assert-Condition ($result -match '0') 'A full E:AZ row unexpectedly received another period.'
    Assert-Condition ($result -match '1') 'Capacity skip was not reported.'
    Assert-Condition ([bool]$excel.EnableEvents) 'Excel events were not restored after bounded import.'

    Write-Output ('WORD_IMPORT_BOUNDS_OK|row=' + $foundRow + '|result=' + [regex]::Replace($result, '\r?\n', ';') + '|service=preserved|zone=E:AZ|preview-cancel=guarded|artifact=' + $artifactDirectory)
}
finally {
    if ($book) { $book.Close($false) }
    if ($excel) { $excel.Quit() }
    foreach ($object in @($dso, $parsed, $book, $excel)) {
        if ($object) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
