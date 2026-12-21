[CmdletBinding()]
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Assert-True([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw $Message }
}

function Read-DocxText([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $entry = $archive.GetEntry('word/document.xml')
        if ($null -eq $entry) { throw "DOCX has no word/document.xml: $Path" }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { return ([regex]::Replace($reader.ReadToEnd(), '<[^>]+>', ' ') -replace '\s+', ' ').Trim() }
        finally { $reader.Dispose() }
    } finally { $archive.Dispose() }
}

function Get-ComponentCode([object]$Workbook, [string]$Name) {
    $component = $Workbook.VBProject.VBComponents.Item($Name)
    return $component.CodeModule.Lines(1, $component.CodeModule.CountOfLines)
}

$source = (Resolve-Path -LiteralPath $WorkbookPath).Path
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$testDirectory = Join-Path $projectRoot ('Trash\dso-document-package-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
New-Item -ItemType Directory -Path $testDirectory -Force | Out-Null
$candidate = Join-Path $testDirectory 'CreateOrder.package-candidate.xlsm'
Copy-Item -LiteralPath $source -Destination $candidate -Force
foreach ($template in @('Шаблон_Рапорт.docx', 'Шаблон_РапортРиск.docx', 'Шаблон_Справка.docx')) {
    Copy-Item -LiteralPath (Join-Path $projectRoot $template) -Destination (Join-Path $testDirectory $template) -Force
}
$attractionTemplateDirectory = Join-Path $testDirectory 'ОбразцыДокументов'
New-Item -ItemType Directory -Path $attractionTemplateDirectory -Force | Out-Null
Copy-Item -LiteralPath (Join-Path $projectRoot 'ОбразцыДокументов\Список 2.docx') -Destination (Join-Path $attractionTemplateDirectory 'Список 2.docx') -Force
$outputFolder = Join-Path $testDirectory 'nested-output\run-01'
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($candidate, 0, $false)
    $excel.EnableEvents = $false

    $staff = $book.Worksheets.Item('Штат')
    $dso = $book.Worksheets.Item('ДСО')
    $staffLastRow = $staff.Cells.Item($staff.Rows.Count, 2).End(-4162).Row
    $staffRow = $staffLastRow + 1
    $people = @(
        @{ Pn = 'ПН-PACKAGE-701'; Fio = 'Иванов Иван Иванович' },
        @{ Pn = 'ПН-PACKAGE-702'; Fio = 'Петров Петр Петрович' },
        @{ Pn = 'ПН-PACKAGE-703'; Fio = 'Сидоров Сидор Сидорович' },
        @{ Pn = 'ПН-PACKAGE-704'; Fio = 'Кузнецов Алексей Сергеевич' },
        @{ Pn = 'ПН-PACKAGE-705'; Fio = 'Смирнов Николай Андреевич' },
        @{ Pn = 'ПН-PACKAGE-706'; Fio = 'Попов Дмитрий Викторович' }
    )
    for ($index = 0; $index -lt $people.Count; $index++) {
        $row = $staffRow + $index
        $staff.Cells.Item($row, 2).Value2 = $people[$index].Pn
        $staff.Cells.Item($row, 3).Value2 = 'рядовой'
        $staff.Cells.Item($row, 4).Value2 = $people[$index].Fio
        $staff.Cells.Item($row, 30).Value2 = 'командир взвода'
        $staff.Cells.Item($row, 37).Value2 = 'Войсковая часть 12345'
    }
    $dsoLastRow = $dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row
    if ($dsoLastRow -ge 2) { $dso.Range("A2:BH$dsoLastRow").ClearContents() }
    for ($index = 0; $index -lt $people.Count; $index++) {
        $row = 2 + $index
        $dso.Cells.Item($row, 1).Value2 = [string]($index + 1)
        $dso.Cells.Item($row, 2).Value2 = $people[$index].Fio
        $dso.Cells.Item($row, 3).Value2 = $people[$index].Pn
        $dso.Cells.Item($row, 4).Value2 = 'Приказ № PACKAGE'
        $dso.Cells.Item($row, 5).Value = [datetime]'2026-10-01'
        $dso.Cells.Item($row, 6).Value = [datetime]'2026-10-05'
    }
    $excel.EnableEvents = $true

    $macro = "'$($book.Name)'!mdlOperatorWorkflowV2.RunDsoDocumentPackage"
    $result = [string]$excel.Run($macro, 'MAIN,RISK,DSO_REPORTS,RISK_REPORTS,CERTIFICATE,ATTRACTION_LIST', $outputFolder, $false)
    if ($result -notmatch '^OK\|created=21\|failed=0\|cancelled=0$') {
        $diagnosticReport = [string]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowV2.GetLastPackageReport")
        throw "Unexpected package result: $result | report=$diagnosticReport"
    }
    Assert-True (Test-Path -LiteralPath $outputFolder -PathType Container) 'Nested output folder was not created.'

    $mainFiles = @(Get-ChildItem -LiteralPath $outputFolder -Filter 'Основной приказ.docx' -File | Select-Object -ExpandProperty FullName)
    $riskFiles = @(Get-ChildItem -LiteralPath $outputFolder -Filter 'ПриказЗаРиск_*.docx' -File | Select-Object -ExpandProperty FullName)
    $dsoReportFiles = @(Get-ChildItem -LiteralPath $outputFolder -Filter 'Рапорт_Отгулы_*.docx' -File | Select-Object -ExpandProperty FullName)
    $riskReportFiles = @(Get-ChildItem -LiteralPath $outputFolder -Filter 'Рапорт_Риск_*.docx' -File | Select-Object -ExpandProperty FullName)
    $certificateFiles = @(Get-ChildItem -LiteralPath $outputFolder -Filter 'СправкаДСО_*.docx' -File | Select-Object -ExpandProperty FullName)
    $attractionFiles = @(Get-ChildItem -LiteralPath $outputFolder -Filter 'AttractionList_*.docx' -File | Select-Object -ExpandProperty FullName)
    $expected = @($mainFiles + $riskFiles + $dsoReportFiles + $riskReportFiles + $certificateFiles + $attractionFiles)
    Assert-True ($mainFiles.Count -eq 1 -and $riskFiles.Count -eq 1 -and $dsoReportFiles.Count -eq 6 -and $riskReportFiles.Count -eq 6 -and $certificateFiles.Count -eq 6 -and $attractionFiles.Count -eq 1) 'Package output route counts are incorrect; expected 1+1+6+6+6+1 DOCX.'
    Assert-True ($expected.Count -eq 21) 'Package output discovery returned an unexpected number of files.'
    foreach ($path in $expected) {
        Assert-True (Test-Path -LiteralPath $path -PathType Leaf) "Missing package DOCX: $path"
        $text = Read-DocxText $path
        Assert-True ($text.Length -gt 0) "Package DOCX is empty: $path"
    }
    $report = [string]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowV2.GetLastPackageReport")
    foreach ($route in @('PASS|MAIN|', 'PASS|RISK|', 'PASS|DSO_REPORTS|', 'PASS|RISK_REPORTS|', 'PASS|CERTIFICATE|', 'PASS|ATTRACTION_LIST|')) {
        Assert-True ($report.Contains($route)) "Package report is missing $route"
    }
    $invalid = [string]$excel.Run("'$($book.Name)'!mdlOperatorWorkflowV2.RunDsoDocumentPackage", '', $outputFolder, $false)
    Assert-True ($invalid -eq 'INVALID|NO_ROUTES') "Empty route validation failed: $invalid"
    $operatorCode = Get-ComponentCode $book 'mdlOperatorWorkflowV2'
    $packageFormCode = Get-ComponentCode $book 'frmDsoDocumentPackage'
    $raportCode = Get-ComponentCode $book 'mdlRaportExport'
    $spravkaCode = Get-ComponentCode $book 'mdlSpravkaExport'
    $riskCode = Get-ComponentCode $book 'mdlRiskExport'
    $mainCode = Get-ComponentCode $book 'mdlMainExport'
    Assert-True ($operatorCode.Contains('mPackageStopRequested') -and $operatorCode.Contains('If mPackageStopRequested And Left$(resultLine, 5) = "PASS|" Then')) 'Package stop state/result handling is missing.'
    Assert-True ($packageFormCode.Contains('RequestPackageStop') -and $packageFormCode.Contains('btnStop.Enabled = True')) 'Package stop button wiring is missing.'
    Assert-True ($mainCode.Contains('If mdlOperatorWorkflowV2.IsPackageMode() Then DoEvents') -and $raportCode.Contains('If mdlOperatorWorkflowV2.IsPackageMode() Then DoEvents') -and $spravkaCode.Contains('If mdlOperatorWorkflowV2.IsPackageMode() Then DoEvents') -and $riskCode.Contains('If mdlOperatorWorkflowV2.IsPackageMode() Then DoEvents')) 'Legacy export loops do not yield to the stop button.'

    $book.Close($false); $book = $null
    $excel.Quit(); $excel = $null
    Write-Output "DSO_DOCUMENT_PACKAGE_OK|result=$result|output=$outputFolder|docx=21|routes=1+1+6+6+6+1|emptyRoutes=$invalid|stop-wiring=PASS"
}
finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
