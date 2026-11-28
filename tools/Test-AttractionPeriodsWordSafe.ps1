[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)
$templatePath = Join-Path $projectRoot 'ОбразцыДокументов\Список 2.docx'
$expectedTemplateHash = 'AB978CAEE840A13961CDD7BCC06A87A3FFCCFF7C6B1DACEDE4589F4515D53364'
$attractionModulePath = Join-Path $resolvedSource 'mdlAttractionPeriodsWordExport.bas'

function Read-CodeText([string]$Path) {
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

function Import-CodeModuleText([object]$Workbook, [string]$ModuleName, [string]$ModulePath) {
    $code = [regex]::Replace((Read-CodeText $ModulePath), '(?m)^Attribute .*(?:\r?\n|$)', '')
    $component = $null
    try { $component = $Workbook.VBProject.VBComponents.Item($ModuleName) } catch {}
    if ($null -eq $component) { $component = $Workbook.VBProject.VBComponents.Add(1); $component.Name = $ModuleName }
    if ($component.Type -ne 1) { throw "$ModuleName exists but is not a standard module." }
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
    [void]$module.AddFromString($code)
}

function Import-UserForm([object]$Workbook, [string]$FormName, [string]$FormPath) {
    try { $Workbook.VBProject.VBComponents.Remove($Workbook.VBProject.VBComponents.Item($FormName)) } catch {}
    $component = $Workbook.VBProject.VBComponents.Import($FormPath)
    if ($component.Name -ne $FormName -or $component.Type -ne 3) { throw "Unexpected imported form: $($component.Name)/$($component.Type)" }
}

function Add-FormProbe([object]$Workbook) {
    try { $Workbook.VBProject.VBComponents.Remove($Workbook.VBProject.VBComponents.Item('attraction_periods_probe')) } catch {}
    $probe = $Workbook.VBProject.VBComponents.Add(1)
    $probe.Name = 'attraction_periods_probe'
    $probeCode = @(
        'Option Explicit',
        '',
        'Public Function RunAttractionFormProbe() As String',
        '    On Error GoTo Failed',
        '    Load frmAttractionPeriodsWordWizard',
        '    If Not frmAttractionPeriodsWordWizard.Controls.Item("txtReport").Locked Then Err.Raise vbObjectError + 1401, , "Report control is not read-only."',
        '    If Not frmAttractionPeriodsWordWizard.Controls.Item("txtReport").MultiLine Then Err.Raise vbObjectError + 1402, , "Report control is not multiline."',
        '    Unload frmAttractionPeriodsWordWizard',
        '    RunAttractionFormProbe = "ATTRACTION_FORM_OK"',
        '    Exit Function',
        'Failed:',
        '    On Error Resume Next',
        '    Unload frmAttractionPeriodsWordWizard',
        '    RunAttractionFormProbe = "FAILED|" & CStr(Err.Number) & "|" & Err.Description',
        'End Function',
        '',
        'Public Function RunAttractionExportProbe(ByVal monthSpec As String, ByVal selectedNumbers As String, ByVal outputFolder As String) As String',
        '    On Error GoTo FailedExport',
        '    RunAttractionExportProbe = "OK|" & mdlAttractionPeriodsWordExport.ExportAttractionListToFolder(monthSpec, selectedNumbers, outputFolder)',
        '    Exit Function',
        'FailedExport:',
        '    RunAttractionExportProbe = "FAILED|" & CStr(Err.Number) & "|" & Err.Description',
        'End Function'
    ) -join "`r`n"
    [void]$probe.CodeModule.AddFromString($probeCode)
}

function Release-ComObject([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {} }
}

function Assert-AttractionLocalization([object]$Workbook) {
    $sheet = $null
    try {
        $sheet = $Workbook.Worksheets.Item('Localization')
        foreach ($key in @('attraction.list.error.no_table_periods', 'attraction.list.error.missing_personal_number', 'attraction.list.error.duplicate_dso_person')) {
            $match = $sheet.Columns.Item(1).Find($key, $sheet.Cells.Item(1, 1), -4123, 1, 1, 1, $false)
            if ($null -eq $match) { throw "Localization key is missing from the workbook: $key" }
            Release-ComObject $match
        }
    } finally {
        Release-ComObject $sheet
    }
}

function Set-DateValue([object]$Worksheet, [int]$Row, [int]$Column, [datetime]$DateValue) {
    [void]($Worksheet.Cells.Item($Row, $Column).Value2 = $DateValue.ToOADate())
    [void]($Worksheet.Cells.Item($Row, $Column).NumberFormat = 'dd.mm.yy')
}

function Clear-Fixture([object]$Worksheet) {
    [void]$Worksheet.Rows('2:200').ClearContents()
}

function Seed-Fixture([object]$Workbook) {
    $dso = $Workbook.Worksheets.Item('ДСО')
    $staff = $Workbook.Worksheets.Item('Штат')
    Clear-Fixture $dso
    Clear-Fixture $staff

    $staff.Cells.Item(2, 2).Value2 = 'TEST-001'
    $staff.Cells.Item(2, 3).Value2 = 'старший лейтенант'
    $staff.Cells.Item(2, 4).Value2 = 'Тестовый Один Первый'
    $staff.Cells.Item(3, 2).Value2 = 'TEST-002'
    $staff.Cells.Item(3, 3).Value2 = 'капитан'
    $staff.Cells.Item(3, 4).Value2 = 'Тестовый Два Второй'

    $dso.Cells.Item(2, 1).Value2 = 1
    $dso.Cells.Item(2, 2).Value2 = 'Тестовый Один Первый'
    $dso.Cells.Item(2, 3).Value2 = 'TEST-001'
    $dso.Cells.Item(2, 4).Value2 = 'fixture'
    Set-DateValue $dso 2 5 ([datetime]'2026-05-01'); Set-DateValue $dso 2 6 ([datetime]'2026-05-05')
    Set-DateValue $dso 2 7 ([datetime]'2026-05-08'); Set-DateValue $dso 2 8 ([datetime]'2026-05-10')
    Set-DateValue $dso 2 9 ([datetime]'2026-05-21'); Set-DateValue $dso 2 10 ([datetime]'2026-05-21')
    Set-DateValue $dso 2 11 ([datetime]'2026-05-03'); Set-DateValue $dso 2 12 ([datetime]'2026-05-04')

    $dso.Cells.Item(3, 1).Value2 = 2
    $dso.Cells.Item(3, 2).Value2 = 'Тестовый Два Второй'
    $dso.Cells.Item(3, 3).Value2 = 'TEST-002'
    $dso.Cells.Item(3, 4).Value2 = 'fixture'
    Set-DateValue $dso 3 5 ([datetime]'2026-05-31'); Set-DateValue $dso 3 6 ([datetime]'2026-06-02')
    Set-DateValue $dso 3 7 ([datetime]'2026-12-31'); Set-DateValue $dso 3 8 ([datetime]'2027-01-01')

    # The real DSO sheet has a helper block after AZ (for example ZY contains
    # FIO/declension values). These are not additional attraction periods and
    # must not make the table export fail with dso_bounds.
    $dso.Cells.Item(2, 701).Value2 = 'Служебное ФИО'
    $dso.Cells.Item(2, 702).Formula = '=1'
    $dso.Cells.Item(3, 701).Formula = '=C3'
    $dso.Cells.Item(3, 702).Formula = '=2'
}

function Seed-ExpansionFixture([object]$Workbook) {
    $dso = $Workbook.Worksheets.Item('ДСО')
    $staff = $Workbook.Worksheets.Item('Штат')
    Clear-Fixture $dso
    Clear-Fixture $staff

    for ($index = 1; $index -le 9; $index++) {
        $row = $index + 1
        $personalNumber = 'EXP-{0:D3}' -f $index
        $fio = 'Расширение {0} Тест' -f $index
        $staff.Cells.Item([int]$row, [int]2).Value2 = [string]$personalNumber
        $staff.Cells.Item([int]$row, [int]3).Value2 = [string]'капитан'
        $staff.Cells.Item([int]$row, [int]4).Value2 = [string]$fio
        $dso.Cells.Item([int]$row, [int]1).Value2 = [int]$index
        $dso.Cells.Item([int]$row, [int]2).Value2 = [string]$fio
        $dso.Cells.Item([int]$row, [int]3).Value2 = [string]$personalNumber
        $dso.Cells.Item([int]$row, [int]4).Value2 = [string]'fixture'
        Set-DateValue $dso $row 5 ([datetime]'2026-05-01')
        Set-DateValue $dso $row 6 ([datetime]'2026-05-02')
        Set-DateValue $dso $row 7 ([datetime]'2026-06-01')
        Set-DateValue $dso $row 8 ([datetime]'2026-06-02')
        Set-DateValue $dso $row 9 ([datetime]'2026-07-01')
        Set-DateValue $dso $row 10 ([datetime]'2026-07-02')
    }
}

function Get-RegistrySnapshot([object]$Worksheet) {
    $lastRow = [int]$Worksheet.Cells.Item($Worksheet.Rows.Count, 1).End(-4162).Row
    $lastColumn = [int]$Worksheet.Cells.Item(1, $Worksheet.Columns.Count).End(-4159).Column
    $rows = @()
    for ($row = 2; $row -le $lastRow; $row++) {
        if ([string]$Worksheet.Cells.Item($row, 1).Value2) { $rows += $row }
    }
    return [pscustomobject]@{ LastRow = $lastRow; DataRows = $rows; LastColumn = $lastColumn }
}

function Get-DocxText([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $archive.GetEntry('word/document.xml')
        if ($null -eq $entry) { throw 'DOCX is missing word/document.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $xml = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
        $namespace = [Xml.XmlNamespaceManager]::new($xml.NameTable)
        $namespace.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        return (($xml.SelectNodes('//w:t', $namespace) | ForEach-Object { $_.InnerText }) -join ' ')
    } finally { $archive.Dispose() }
}

function Get-DocxFirstTableText([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $archive.GetEntry('word/document.xml')
        if ($null -eq $entry) { throw 'DOCX is missing word/document.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $xml = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
        $namespace = [Xml.XmlNamespaceManager]::new($xml.NameTable)
        $namespace.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        return (($xml.SelectNodes('//w:tbl[1]//w:t', $namespace) | ForEach-Object { $_.InnerText }) -join ' ')
    } finally { $archive.Dispose() }
}

function Get-DocxFirstTableRowCount([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $archive.GetEntry('word/document.xml')
        if ($null -eq $entry) { throw 'DOCX is missing word/document.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $xml = [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
        $namespace = [Xml.XmlNamespaceManager]::new($xml.NameTable)
        $namespace.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        return @($xml.SelectNodes('//w:tbl[1]/w:tr', $namespace)).Count
    } finally { $archive.Dispose() }
}

function Invoke-AttractionMacro([object]$Excel, [string]$WorkbookName, [string]$FunctionName, [object[]]$Arguments) {
    $macro = "'$WorkbookName'!mdlAttractionPeriodsWordExport.$FunctionName"
    switch ($Arguments.Count) {
        0 { return [string]$Excel.Run($macro) }
        1 { return [string]$Excel.Run($macro, $Arguments[0]) }
        2 { return [string]$Excel.Run($macro, $Arguments[0], $Arguments[1]) }
        3 { return [string]$Excel.Run($macro, $Arguments[0], $Arguments[1], $Arguments[2]) }
        default { throw 'Unsupported VBA argument count in test helper.' }
    }
}

function Assert-Contains([string]$Text, [string]$Needle, [string]$Message) {
    if ($Text.IndexOf($Needle, [StringComparison]::OrdinalIgnoreCase) -lt 0) { throw $Message }
}

function Assert-Before([string]$Text, [string]$FirstNeedle, [string]$SecondNeedle, [string]$Message) {
    $firstIndex = $Text.IndexOf($FirstNeedle, [StringComparison]::OrdinalIgnoreCase)
    $secondIndex = $Text.IndexOf($SecondNeedle, [StringComparison]::OrdinalIgnoreCase)
    if ($firstIndex -lt 0 -or $secondIndex -lt 0 -or $firstIndex -ge $secondIndex) { throw $Message }
}

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Excel or Word is running. Close Office before attraction-periods test.' }
if ((Get-FileHash -LiteralPath $templatePath -Algorithm SHA256).Hash.ToUpperInvariant() -ne $expectedTemplateHash) { throw 'Approved template hash mismatch.' }
$attractionModuleSource = Read-CodeText $attractionModulePath
$openAttractionBody = [regex]::Match($attractionModuleSource, '(?s)Public Sub OpenAttractionListWizard\(\).*?End Sub').Value
if ([string]::IsNullOrWhiteSpace($openAttractionBody)) { throw 'OpenAttractionListWizard procedure was not found.' }
if ($openAttractionBody -match 'InputBox|frmAttractionPeriodsWordWizard\.Show') { throw 'Ribbon attraction command still opens the manual period/form workflow.' }
if ($openAttractionBody -notmatch 'ExportAttractionListFromTable') { throw 'Ribbon attraction command does not use direct DSO-table export.' }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDirectory = Join-Path $projectRoot "Trash\attraction-periods-word-$stamp"
New-Item -ItemType Directory -Path $testDirectory -Force | Out-Null
$testWorkbook = Join-Path $testDirectory 'CreateOrder.attraction-test.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $testWorkbook -Force
Copy-Item -LiteralPath $templatePath -Destination (Join-Path $testDirectory 'Список 2.docx') -Force
$inputHashBefore = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash

$excel = $null
$workbook = $null
$dso = $null
$staff = $null
$registry = $null
$outputPath = $null
$formProbe = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $workbook = $excel.Workbooks.Open($testWorkbook, 0, $false)
    Import-CodeModuleText $workbook 'mdlAttractionPeriodsWordExport' $attractionModulePath
    Import-CodeModuleText $workbook 'ModuleLocalization' (Join-Path $resolvedSource 'ModuleLocalization.bas')
    Import-UserForm $workbook 'frmAttractionPeriodsWordWizard' (Join-Path $resolvedSource 'frmAttractionPeriodsWordWizard.frm')
    Add-FormProbe $workbook
    Assert-AttractionLocalization $workbook
    Seed-Fixture $workbook

    $directRegistry = $workbook.Worksheets.Item('DocumentRegistry')
    $directRegistryBefore = Get-RegistrySnapshot $directRegistry
    $directOutputPath = Invoke-AttractionMacro $excel $workbook.Name 'ExportAttractionListFromTableToFolder' @($testDirectory)
    if (-not (Test-Path -LiteralPath $directOutputPath -PathType Leaf)) { throw "Direct table export did not create DOCX: $directOutputPath" }
    if ([IO.Path]::GetFileName($directOutputPath) -notmatch 'AttractionList_2026-05_2027-01_') { throw 'Direct table export did not derive the month range from DSO dates.' }
    $directDocxText = Get-DocxText $directOutputPath
    Assert-Contains $directDocxText 'Тестовый Один Первый' 'Direct DOCX is missing first DSO person.'
    Assert-Contains $directDocxText 'Тестовый Два Второй' 'Direct DOCX is missing second DSO person.'
    Assert-Contains $directDocxText 'Выполнение задач СВО в пункте постоянной дислокации' 'Direct DOCX is missing the fixed task phrase.'
    $directTableText = Get-DocxFirstTableText $directOutputPath
    Assert-Before $directTableText 'май 2026 года' 'июнь 2026 года' 'DOCX month blocks are not in chronological order for May and June.'
    Assert-Before $directTableText 'декабрь 2026 года' 'январь 2027 года' 'DOCX month blocks are not in chronological order across the year boundary.'
    $directRegistryAfter = Get-RegistrySnapshot $directRegistry
    if ($directRegistryAfter.DataRows.Count -ne ($directRegistryBefore.DataRows.Count + 1)) { throw 'Direct table export did not add exactly one registry row.' }

    $probeName = [string]$excel.Run("'$($workbook.Name)'!attraction_periods_probe.RunAttractionFormProbe")
    if ($probeName -ne 'ATTRACTION_FORM_OK') { throw "Form probe failed: $probeName" }
    $formProbe = $probeName

    $single = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-001')
    Assert-Contains $single 'OK|month_spec=2026-05' 'Single-month preview did not pass.'
    Assert-Contains $single 'month=2026-05|intervals=01.05.2026-05.05.2026,08.05.2026-10.05.2026,21.05.2026|days=9' 'Inclusive/gap calculation is incorrect.'
    Assert-Contains $single 'WARNING|pn=TEST-001' 'Overlap warning was not emitted.'

    $dso = $workbook.Worksheets.Item('ДСО')
    $dso.Cells.Item(2, 5).Value2 = ([datetime]'2026-05-05').ToOADate(); $dso.Cells.Item(2, 6).Value2 = ([datetime]'2026-05-05').ToOADate()
    $dso.Cells.Item(2, 7).Value2 = ([datetime]'2026-05-29').ToOADate(); $dso.Cells.Item(2, 8).Value2 = ([datetime]'2026-05-29').ToOADate()
    [void]$dso.Range('I2:AZ2').ClearContents()
    $gap = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-001')
    Assert-Contains $gap 'intervals=05.05.2026,29.05.2026|days=2' 'Separated one-day periods were merged or counted incorrectly.'

    $dso.Cells.Item(2, 5).Value2 = ([datetime]'2026-05-05').ToOADate(); $dso.Cells.Item(2, 6).Value2 = ([datetime]'2026-05-05').ToOADate()
    [void]$dso.Range('G2:AZ2').ClearContents()
    $oneDay = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-001')
    Assert-Contains $oneDay '|days=1' 'Calendar-day calculation did not remain date-based.'
    Seed-Fixture $workbook

    $crossMonth = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05/2026-06', 'TEST-002')
    Assert-Contains $crossMonth 'month=2026-05|intervals=31.05.2026|days=1' 'Month boundary start was not clipped correctly.'
    Assert-Contains $crossMonth 'month=2026-06|intervals=01.06.2026-02.06.2026|days=2' 'Month boundary end was not clipped correctly.'
    Assert-Before $crossMonth 'month=2026-05|' 'month=2026-06|' 'Preview month lines are not in chronological order.'

    $crossYear = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-12/2027-01', 'TEST-002')
    Assert-Contains $crossYear 'PERIOD|caption=' 'Cross-year caption was not returned.'
    Assert-Contains $crossYear 'month=2026-12|intervals=31.12.2026|days=1' 'Cross-year December period is incorrect.'
    Assert-Contains $crossYear 'month=2027-01|intervals=01.01.2027|days=1' 'Cross-year January period is incorrect.'
    Assert-Before $crossYear 'month=2026-12|' 'month=2027-01|' 'Cross-year preview month lines are not in chronological order.'

    $invalidSelection = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', '')
    if (-not $invalidSelection.StartsWith('INVALID|')) { throw 'Empty personal-number selection was accepted.' }
    $missingPerson = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-MISSING')
    if (-not $missingPerson.StartsWith('INVALID|')) { throw 'Missing DSO person was accepted.' }

    $dso.Cells.Item(2, 5).Value2 = 'not-a-date'; $dso.Cells.Item(2, 6).Value2 = 'not-a-date'
    $invalidDate = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-001')
    if (-not $invalidDate.StartsWith('INVALID|')) { throw 'Invalid date was accepted.' }
    Seed-Fixture $workbook

    $staff = $workbook.Worksheets.Item('Штат')
    $staff.Cells.Item(4, 2).Value2 = 'TEST-001'
    $ambiguous = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-001')
    if (-not $ambiguous.StartsWith('INVALID|')) { throw 'Ambiguous Staff personal number was accepted.' }
    [void]$staff.Cells.Item(4, 2).ClearContents()
    Set-DateValue $dso 2 53 ([datetime]'2026-08-01')
    $extraColumns = Invoke-AttractionMacro $excel $workbook.Name 'BuildAttractionListPreview' @('2026-05', 'TEST-001')
    if (-not $extraColumns.StartsWith('INVALID|')) { throw 'DSO data beyond AZ was silently ignored.' }
    [void]$dso.Cells.Item(2, 53).ClearContents()
    Seed-Fixture $workbook

    $expansionNumbers = (1..9 | ForEach-Object { 'EXP-{0:D3}' -f $_ }) -join ','
    Seed-ExpansionFixture $workbook
    $expansionOutputPath = Invoke-AttractionMacro $excel $workbook.Name 'ExportAttractionListToFolder' @('2026-05/2026-07', $expansionNumbers, $testDirectory)
    if (-not (Test-Path -LiteralPath $expansionOutputPath -PathType Leaf)) { throw "Dynamic template export did not create DOCX: $expansionOutputPath" }
    if ([IO.Path]::GetFileName($expansionOutputPath) -notmatch 'AttractionList_2026-05_2026-07_') { throw 'Dynamic template export did not preserve the requested month range.' }
    $expansionDocxText = Get-DocxText $expansionOutputPath
    Assert-Contains $expansionDocxText 'Расширение 9 Тест' 'Dynamic template export is missing the ninth synthetic person.'
    Assert-Contains $expansionDocxText 'июнь 2026 года' 'Dynamic template export is missing the second month block.'
    Assert-Contains $expansionDocxText 'июль 2026 года' 'Dynamic template export is missing the third month block.'
    $expansionTableText = Get-DocxFirstTableText $expansionOutputPath
    Assert-Before $expansionTableText 'май 2026 года' 'июнь 2026 года' 'Expansion DOCX month blocks are not in chronological order for May and June.'
    Assert-Before $expansionTableText 'июнь 2026 года' 'июль 2026 года' 'Expansion DOCX month blocks are not in chronological order for June and July.'
    if ((Get-DocxFirstTableRowCount $expansionOutputPath) -ne 35) { throw 'Dynamic template export did not grow the table to the expected 35 rows.' }
    Seed-Fixture $workbook

    $registry = $workbook.Worksheets.Item('DocumentRegistry')
    $registryBefore = Get-RegistrySnapshot $registry
    $exportResult = [string]$excel.Run("'$($workbook.Name)'!attraction_periods_probe.RunAttractionExportProbe", '2026-05/2026-06', 'TEST-001,TEST-002', $testDirectory)
    if (-not $exportResult.StartsWith('OK|')) { throw "Export probe failed: $exportResult" }
    $outputPath = $exportResult.Substring(3)
    if (-not (Test-Path -LiteralPath $outputPath -PathType Leaf)) { throw "DOCX was not created: $outputPath" }
    $docxText = Get-DocxText $outputPath
    Assert-Contains $docxText 'Тестовый Один Первый' 'DOCX is missing first synthetic person.'
    Assert-Contains $docxText 'Тестовый Два Второй' 'DOCX is missing second synthetic person.'
    Assert-Contains $docxText 'Выполнение задач СВО в пункте постоянной дислокации' 'Fixed task phrase is missing.'
    Assert-Contains $docxText '01.05-05.05' 'DOCX is missing first gap-preserving interval.'
    Assert-Contains $docxText '08.05-10.05' 'DOCX is missing second gap-preserving interval.'
    Assert-Contains $docxText '21.05' 'DOCX is missing one-day interval.'
    Assert-Contains $docxText '31.05' 'DOCX is missing month-boundary interval.'
    Assert-Contains $docxText '01.06-02.06' 'DOCX is missing clipped June interval.'
    if ($docxText -match 'АСЕЕВ|Х-512910') { throw 'DOCX contains demo data from the template.' }
    Assert-Contains $docxText 'УТВЕРЖДАЮ' 'Template approval block was not preserved.'
    Assert-Contains $docxText 'Для служебного пользования' 'Template security marking was not preserved.'
    $registryAfter = Get-RegistrySnapshot $registry
    if ($registryAfter.DataRows.Count -ne ($registryBefore.DataRows.Count + 1)) { throw 'Successful export did not add exactly one registry row.' }
    $lastRegistryRow = $registryAfter.DataRows[-1]
    $headers = @{}
    for ($column = 1; $column -le $registryAfter.LastColumn; $column++) { $headers[[string]$registry.Cells.Item(1, $column).Value2] = $column }
    if ([string]$registry.Cells.Item($lastRegistryRow, $headers['DocumentType']).Value2 -ne 'DSO_ATTRACTION_LIST') { throw 'Registry document type is incorrect.' }
    if ([string]$registry.Cells.Item($lastRegistryRow, $headers['EventID']).Value2) { throw 'Project list must not fake an EventID.' }
    if ([string]$registry.Cells.Item($lastRegistryRow, $headers['SourceType']).Value2 -ne 'DSO') { throw 'Registry source type is incorrect.' }
    if ([string]$registry.Cells.Item($lastRegistryRow, $headers['Status']).Value2 -ne 'PROJECT_EXPORTED') { throw 'Registry status is incorrect.' }

    $registryBeforeFailure = Get-RegistrySnapshot $registry
    $missingTemplate = Join-Path $testDirectory 'missing-template.docx'
    [void]$excel.Run("'$($workbook.Name)'!mdlAttractionPeriodsWordExport.SetAttractionListTemplateOverride", $missingTemplate)
    $missingTemplateFailed = $false
    $missingResult = [string]$excel.Run("'$($workbook.Name)'!attraction_periods_probe.RunAttractionExportProbe", '2026-05', 'TEST-001', $testDirectory)
    if ($missingResult.StartsWith('FAILED|')) { $missingTemplateFailed = $true }
    if (-not $missingTemplateFailed) { throw 'Missing template did not block export.' }
    [void]$excel.Run("'$($workbook.Name)'!mdlAttractionPeriodsWordExport.SetAttractionListTemplateOverride", '')
    $invalidFolderFailed = $false
    $invalidFolderResult = [string]$excel.Run("'$($workbook.Name)'!attraction_periods_probe.RunAttractionExportProbe", '2026-05', 'TEST-001', (Join-Path $testDirectory 'missing-folder'))
    if ($invalidFolderResult.StartsWith('FAILED|')) { $invalidFolderFailed = $true }
    if (-not $invalidFolderFailed) { throw 'Invalid output folder did not block export.' }
    $registryAfterFailure = Get-RegistrySnapshot $registry
    if ($registryAfterFailure.DataRows.Count -ne $registryBeforeFailure.DataRows.Count) { throw 'Failed export changed DocumentRegistry.' }

    Write-Output "ATTRACTION_PERIODS_WORD_OK|docx=$outputPath|directDocx=$directOutputPath|expansionDocx=$expansionOutputPath|form=$formProbe|scenarios=direct-table,derived-months,dynamic-template-capacity,single-day,gaps,month-boundary,cross-year,overlap,invalid-input,registry-rollback"
}
finally {
    Release-ComObject $registry
    Release-ComObject $staff
    Release-ComObject $dso
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

for ($attempt = 1; $attempt -le 120 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained after attraction-periods test.' }

$inputHashAfter = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash
if ($inputHashBefore -ne $inputHashAfter) { throw 'The supplied workbook path was mutated by the test.' }

