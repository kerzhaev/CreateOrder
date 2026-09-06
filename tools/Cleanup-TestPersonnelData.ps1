[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$OutputDirectory,
    [switch]$Execute
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $projectRoot 'CreateOrder.xlsm' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $OutputDirectory = Join-Path $projectRoot "Trash\data-cleanup-$stamp"
}
$outputRoot = [IO.Path]::GetFullPath($OutputDirectory)
New-Item -ItemType Directory -Path $outputRoot -Force | Out-Null

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) {
    throw 'Excel or Word is running. Close Office before the data cleanup.'
}

$oldDatePattern = '(20260714|20260715|20260716|20260718|20260719|20260828|20260829|20260830)'
$testIdRegex = [regex]::new("^(EMP|EVT|SNP|PAY|DOC|ENR|ORD)-$oldDatePattern-", [Text.RegularExpressions.RegexOptions]::IgnoreCase)
$employeeIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$eventIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$snapshotIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$assignmentIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$documentIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$enrollmentIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$orderIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$allTestIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

function Release-ComObject {
    param([AllowNull()][object]$Value)
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

function Get-LastRow {
    param([Parameter(Mandatory = $true)][object]$Worksheet)
    $found = $Worksheet.Cells.Find('*', $Worksheet.Cells.Item(1, 1), -4123, 1, 1, 2, $false)
    if ($null -eq $found) {
        $used = $Worksheet.UsedRange
        try { return [int]($used.Row + $used.Rows.Count - 1) } finally { Release-ComObject $used }
    }
    try { return [int]$found.Row } finally { Release-ComObject $found }
}

function Get-LastColumn {
    param([Parameter(Mandatory = $true)][object]$Worksheet)
    $used = $Worksheet.UsedRange
    try { return [int]($used.Column + $used.Columns.Count - 1) } finally { Release-ComObject $used }
}

function Get-HeaderMap {
    param([Parameter(Mandatory = $true)][object]$Worksheet, [int]$LastColumn)
    $map = @{}
    for ($column = 1; $column -le $LastColumn; $column++) {
        $value = [string]$Worksheet.Cells.Item(1, $column).Value2
        if (-not [string]::IsNullOrWhiteSpace($value)) { $map[$value] = $column }
    }
    return $map
}

function Read-SheetRows {
    param([Parameter(Mandatory = $true)][object]$Worksheet)
    $used = $Worksheet.UsedRange
    try {
        $startRow = [int]$used.Row
        $startColumn = [int]$used.Column
        $rowCount = [int]$used.Rows.Count
        $columnCount = [int]$used.Columns.Count
        $lastRow = $startRow + $rowCount - 1
        $lastColumn = $startColumn + $columnCount - 1
        $raw = $used.Value2
    }
    finally { Release-ComObject $used }
    $headers = @{}
    if ($startRow -eq 1) {
        for ($columnOffset = 1; $columnOffset -le $columnCount; $columnOffset++) {
            $headerValue = if ($rowCount -eq 1 -and $columnCount -eq 1) { $raw } else { $raw[1, $columnOffset] }
            $headerText = [string]$headerValue
            if (-not [string]::IsNullOrWhiteSpace($headerText)) { $headers[$startColumn + $columnOffset - 1] = $headerText }
        }
    }
    $headerByColumn = @{}
    foreach ($headerEntry in $headers.GetEnumerator()) { $headerByColumn[[int]$headerEntry.Key] = [string]$headerEntry.Value }
    $rows = [Collections.Generic.List[object]]::new()
    for ($rowOffset = 1; $rowOffset -le $rowCount; $rowOffset++) {
        $rowNumber = $startRow + $rowOffset - 1
        $values = [ordered]@{}
        $nonEmpty = [Collections.Generic.List[string]]::new()
        for ($columnOffset = 1; $columnOffset -le $columnCount; $columnOffset++) {
            $column = $startColumn + $columnOffset - 1
            $value = if ($rowCount -eq 1 -and $columnCount -eq 1) { $raw } else { $raw[$rowOffset, $columnOffset] }
            if ($null -ne $value -and [string]$value -ne '') {
                $text = [string]$value
                [void]$nonEmpty.Add($text)
                $key = if ($headerByColumn.ContainsKey($column)) { [string]$headerByColumn[$column] } else { "Column$column" }
                $values[$key] = $text
            }
        }
        [void]$rows.Add([pscustomobject]@{ Row = $rowNumber; Values = $values; NonEmpty = @($nonEmpty) })
    }
    return [pscustomobject]@{ Name = $Worksheet.Name; LastRow = $lastRow; LastColumn = $lastColumn; Headers = $headers; Rows = @($rows) }
}

function Get-RowField {
    param([Parameter(Mandatory = $true)][object]$Row, [Parameter(Mandatory = $true)][string]$Name)
    if ($Row.Values.Contains($Name)) { return [string]$Row.Values[$Name] }
    return ''
}

function Add-TestId {
    param([Parameter(Mandatory = $true)][string]$Value)
    $text = $Value.Trim()
    if (-not $testIdRegex.IsMatch($text)) { return }
    [void]$allTestIds.Add($text)
    $prefix = ($text -split '-', 2)[0].ToUpperInvariant()
    switch ($prefix) {
        'EMP' { [void]$employeeIds.Add($text) }
        'EVT' { [void]$eventIds.Add($text) }
        'SNP' { [void]$snapshotIds.Add($text) }
        'PAY' { [void]$assignmentIds.Add($text) }
        'DOC' { [void]$documentIds.Add($text) }
        'ENR' { [void]$enrollmentIds.Add($text) }
        'ORD' { [void]$orderIds.Add($text) }
    }
}

function Row-ContainsAnyTestId {
    param([Parameter(Mandatory = $true)][object]$Row)
    foreach ($value in $Row.NonEmpty) {
        if ($testIdRegex.IsMatch([string]$value)) { return $true }
    }
    return $false
}

$excel = $null
$workbook = $null
$sheetData = @{}
$rowTargets = @{}
$rowReasons = @{}
$formClearRows = @{}
$files = [Collections.Generic.List[object]]::new()
$unmanagedMatches = [Collections.Generic.List[object]]::new()

function Add-TargetRow {
    param([Parameter(Mandatory = $true)][string]$Sheet, [Parameter(Mandatory = $true)][int]$Row, [Parameter(Mandatory = $true)][string]$Reason)
    if (-not $rowTargets.ContainsKey($Sheet)) { $rowTargets[$Sheet] = [Collections.Generic.HashSet[int]]::new() }
    if (-not $rowReasons.ContainsKey("$Sheet|$Row")) { $rowReasons["$Sheet|$Row"] = [Collections.Generic.List[string]]::new() }
    [void]$rowTargets[$Sheet].Add($Row)
    if ($rowReasons["$Sheet|$Row"] -notcontains $Reason) { [void]$rowReasons["$Sheet|$Row"].Add($Reason) }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try { $excel.AutomationSecurity = 1 } catch {}
    $workbook = $excel.Workbooks.Open($resolvedWorkbook, 0, (-not $Execute))

    foreach ($worksheet in $workbook.Worksheets) {
        $data = Read-SheetRows $worksheet
        $sheetData[$worksheet.Name] = $data
        foreach ($row in $data.Rows) {
            foreach ($value in $row.NonEmpty) { Add-TestId ([string]$value) }
        }
        Release-ComObject $worksheet
    }

    $coreSheets = @('Employees', 'EmployeeCurrentState', 'PersonnelEvents', 'PersonnelStateSnapshots', 'PaymentAssignments', 'DocumentRegistry')
    foreach ($sheetName in $coreSheets) {
        if (-not $sheetData.ContainsKey($sheetName)) { continue }
        foreach ($row in $sheetData[$sheetName].Rows | Where-Object { $_.Row -gt 1 }) {
            $employee = Get-RowField $row 'EmployeeID'
            $event = Get-RowField $row 'EventID'
            $sourceEvent = Get-RowField $row 'SourceEventID'
            $lastEvent = Get-RowField $row 'LastEventID'
            $terminationEvent = Get-RowField $row 'TerminationEventID'
            $before = Get-RowField $row 'BeforeSnapshotID'
            $after = Get-RowField $row 'AfterSnapshotID'
            $snapshot = Get-RowField $row 'SnapshotID'
            $assignment = Get-RowField $row 'AssignmentID'
            $document = Get-RowField $row 'DocumentID'
            if ($sheetName -eq 'Employees' -and $employeeIds.Contains($employee)) { Add-TargetRow $sheetName $row.Row 'test EmployeeID' }
            if ($sheetName -eq 'PersonnelEvents' -and ($eventIds.Contains($event) -or $employeeIds.Contains($employee))) { Add-TargetRow $sheetName $row.Row 'test EventID or EmployeeID' }
            if ($sheetName -eq 'PersonnelStateSnapshots' -and ($snapshotIds.Contains($snapshot) -or $eventIds.Contains($event) -or $employeeIds.Contains($employee))) { Add-TargetRow $sheetName $row.Row 'test SnapshotID, EventID or EmployeeID' }
            if ($sheetName -eq 'EmployeeCurrentState' -and ($employeeIds.Contains($employee) -or $eventIds.Contains($sourceEvent) -or $eventIds.Contains($lastEvent))) { Add-TargetRow $sheetName $row.Row 'test EmployeeID or event link' }
            if ($sheetName -eq 'PaymentAssignments' -and ($assignmentIds.Contains($assignment) -or $employeeIds.Contains($employee) -or $eventIds.Contains($event) -or $eventIds.Contains($terminationEvent))) { Add-TargetRow $sheetName $row.Row 'test payment or event link' }
            if ($sheetName -eq 'DocumentRegistry' -and ($documentIds.Contains($document) -or $eventIds.Contains($event) -or (Row-ContainsAnyTestId $row))) { Add-TargetRow $sheetName $row.Row 'test document or event link' }
        }
    }

    foreach ($specialSheet in @('Зачисление', 'DocumentEventLinks', 'StaffStateSyncLog', 'PersonnelHistory', 'StaffLinkReview', 'PersonnelEventInput')) {
        if (-not $sheetData.ContainsKey($specialSheet)) { continue }
        foreach ($row in $sheetData[$specialSheet].Rows | Where-Object { $_.Row -gt 1 }) {
            if (Row-ContainsAnyTestId $row) { Add-TargetRow $specialSheet $row.Row 'test identifier in link/input row' }
        }
    }

    if ($sheetData.ContainsKey('EnrollmentForm')) {
        $formRows = @($sheetData['EnrollmentForm'].Rows | Where-Object { $_.Row -ge 3 -and (Row-ContainsAnyTestId $_) } | ForEach-Object { [int]$_.Row })
        if (@($formRows).Count -gt 0) {
            $formClearRows['EnrollmentForm'] = [pscustomobject]@{ FirstRow = 3; LastRow = [int]$sheetData['EnrollmentForm'].LastRow; TriggerRows = $formRows }
        }
    }

    if ($sheetData.ContainsKey('DocumentRegistry')) {
        foreach ($row in $sheetData['DocumentRegistry'].Rows | Where-Object { $_.Row -gt 1 -and (Row-ContainsAnyTestId $_) }) {
            $pathText = Get-RowField $row 'FilePath'
            if (-not [string]::IsNullOrWhiteSpace($pathText)) {
                [void]$files.Add([pscustomobject]@{ Sheet = 'DocumentRegistry'; Row = [int]$row.Row; OriginalPath = $pathText; Exists = [IO.File]::Exists($pathText); MovedPath = $null })
            }
        }
    }

    $protectedSheets = @('LegalActs', 'PaymentRules', 'PaymentCaps', 'PositionClassification', 'Штат', 'Localization', 'Настройки', 'Справочник_ВУС_Экипаж', 'Справочник_Типы_Выплат', 'ДСО', 'Выплаты_Без_Периодов', 'Обновления', 'Мастер_Зачисления', 'PositionClassificationInput', 'PaymentRuleInput', 'LegalActInput')
    foreach ($protected in $protectedSheets) {
        if (-not $sheetData.ContainsKey($protected)) { continue }
        foreach ($row in $sheetData[$protected].Rows | Where-Object { $_.Row -gt 1 -and (Row-ContainsAnyTestId $_) }) {
            [void]$unmanagedMatches.Add([pscustomobject]@{ Sheet = $protected; Row = [int]$row.Row; Message = 'Test-like identifier found in protected/reference sheet; row was not deleted.' })
        }
    }

    $rowManifest = [Collections.Generic.List[object]]::new()
    foreach ($sheetName in ($rowTargets.Keys | Sort-Object)) {
        foreach ($rowNumber in ($rowTargets[$sheetName] | Sort-Object)) {
            $row = $sheetData[$sheetName].Rows | Where-Object { $_.Row -eq $rowNumber } | Select-Object -First 1
            $keyValues = [ordered]@{}
            if ($null -ne $row) {
                foreach ($entry in $row.Values.GetEnumerator()) {
                    if ($entry.Key -match '(?i)(^|ID$|Event|Employee|Snapshot|Assignment|Document|Order|FIO|FilePath|Status)') { $keyValues[$entry.Key] = $entry.Value }
                }
            }
            [void]$rowManifest.Add([pscustomobject]@{ Sheet = $sheetName; Row = [int]$rowNumber; Reasons = @($rowReasons["$sheetName|$rowNumber"]); KeyValues = $keyValues })
        }
    }

    $manifest = [ordered]@{
        GeneratedAt = (Get-Date).ToString('o')
        Workbook = $resolvedWorkbook
        Execute = [bool]$Execute
        TestIds = [ordered]@{
            Employees = @($employeeIds | Sort-Object)
            Events = @($eventIds | Sort-Object)
            Snapshots = @($snapshotIds | Sort-Object)
            Assignments = @($assignmentIds | Sort-Object)
            Documents = @($documentIds | Sort-Object)
            EnrollmentRows = @($enrollmentIds | Sort-Object)
            OrderRows = @($orderIds | Sort-Object)
        }
        Rows = @($rowManifest)
        EnrollmentFormClear = if ($formClearRows.ContainsKey('EnrollmentForm')) { $formClearRows['EnrollmentForm'] } else { $null }
        Files = @($files)
        ProtectedMatches = @($unmanagedMatches)
    }
    $manifestBeforePath = Join-Path $outputRoot 'manifest-before.json'
    $manifest | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $manifestBeforePath -Encoding UTF8

    if (-not $Execute) {
        $report = @(
            '# Data cleanup dry-run',
            '',
            ("Workbook: {0}" -f $resolvedWorkbook),
            "Target rows: $($rowManifest.Count)",
            "EnrollmentForm reset: $([bool]$formClearRows.ContainsKey('EnrollmentForm'))",
            "Existing linked files: $(@($files | Where-Object { $_.Exists }).Count)",
            "Protected-sheet matches: $($unmanagedMatches.Count)",
            '',
            'No workbook or external file was changed.'
        ) -join "`r`n"
        $reportPath = Join-Path $outputRoot 'report.md'
        $report | Set-Content -LiteralPath $reportPath -Encoding UTF8
        Write-Output "CLEANUP_DRY_RUN|rows=$($rowManifest.Count)|manifest=$manifestBeforePath|report=$reportPath"
        return
    }

    $backupDirectory = Join-Path $projectRoot ("CreateOrderBackups\data-cleanup-" + (Split-Path $outputRoot -Leaf).Replace('data-cleanup-', ''))
    New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
    $backupPath = Join-Path $backupDirectory 'CreateOrder.before-data-cleanup.xlsm'
    Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupPath -Force

    foreach ($sheetName in ($rowTargets.Keys | Sort-Object)) {
        $worksheet = $workbook.Worksheets.Item($sheetName)
        foreach ($rowNumber in ($rowTargets[$sheetName] | Sort-Object -Descending)) { $null = $worksheet.Rows.Item([int]$rowNumber).Delete() }
        Release-ComObject $worksheet
    }
    if ($formClearRows.ContainsKey('EnrollmentForm')) {
        $worksheet = $workbook.Worksheets.Item('EnrollmentForm')
        $lastFormRow = [int]$formClearRows['EnrollmentForm'].LastRow
        if ($lastFormRow -ge 3) { $null = $worksheet.Range("C3:D$lastFormRow").ClearContents() }
        Release-ComObject $worksheet
    }
    $workbook.Save()
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null

    $fileMoveResults = [Collections.Generic.List[object]]::new()
    $filesDirectory = Join-Path $outputRoot 'files'
    New-Item -ItemType Directory -Path $filesDirectory -Force | Out-Null
    foreach ($file in $files | Where-Object Exists) {
        $source = [IO.Path]::GetFullPath($file.OriginalPath)
        $rootPrefix = $projectRoot.TrimEnd('\') + '\'
        if (-not $source.StartsWith($rootPrefix, [StringComparison]::OrdinalIgnoreCase)) {
            [void]$fileMoveResults.Add([pscustomobject]@{ OriginalPath = $file.OriginalPath; Status = 'SKIPPED_OUTSIDE_PROJECT_ROOT' })
            continue
        }
        $destination = Join-Path $filesDirectory ([IO.Path]::GetFileName($source))
        if ([IO.File]::Exists($destination)) { Remove-Item -LiteralPath $destination -Force }
        Move-Item -LiteralPath $source -Destination $destination -Force
        $file.MovedPath = $destination
        [void]$fileMoveResults.Add([pscustomobject]@{ OriginalPath = $file.OriginalPath; MovedPath = $destination; Status = 'MOVED' })
    }

    $manifestAfter = [ordered]@{ Before = $manifest; Backup = $backupPath; Files = @($fileMoveResults); CompletedAt = (Get-Date).ToString('o') }
    $manifestAfterPath = Join-Path $outputRoot 'manifest-after.json'
    $manifestAfter | ConvertTo-Json -Depth 12 | Set-Content -LiteralPath $manifestAfterPath -Encoding UTF8
    $reportLines = [Collections.Generic.List[string]]::new()
    [void]$reportLines.Add('# Data cleanup completed')
    [void]$reportLines.Add('')
    [void]$reportLines.Add(("Workbook: {0}" -f $resolvedWorkbook))
    [void]$reportLines.Add(("Backup: {0}" -f $backupPath))
    [void]$reportLines.Add("Deleted rows: $($rowManifest.Count)")
    [void]$reportLines.Add("EnrollmentForm reset: $([bool]$formClearRows.ContainsKey('EnrollmentForm'))")
    [void]$reportLines.Add("Moved DOCX: $(($fileMoveResults | Where-Object Status -eq 'MOVED').Count)")
    [void]$reportLines.Add(("Manifest: {0}" -f $manifestAfterPath))
    [void]$reportLines.Add('')
    [void]$reportLines.Add('Integrity scan must be run after this operation; no protected/reference row was deleted.')
    $reportPath = Join-Path $outputRoot 'report.md'
    ($reportLines -join "`r`n") | Set-Content -LiteralPath $reportPath -Encoding UTF8
    Write-Output "CLEANUP_EXECUTED|rows=$($rowManifest.Count)|backup=$backupPath|manifest=$manifestAfterPath|report=$reportPath|moved_docx=$(($fileMoveResults | Where-Object Status -eq 'MOVED').Count)"
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

for ($attempt = 1; $attempt -le 120 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained running after data cleanup.' }
