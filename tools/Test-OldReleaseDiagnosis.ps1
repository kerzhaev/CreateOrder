[CmdletBinding()]
param(
    [string]$WorkbookPath = 'C:\Users\Nachfin\Desktop\Projets\CreateOrder\CreateOrder_Release_20261105_000409.xlsm'
)

$ErrorActionPreference = 'Stop'
if (-not (Test-Path -LiteralPath $WorkbookPath -PathType Leaf)) {
    throw "Workbook not found: $WorkbookPath"
}

function Release-Com([object]$Value) {
    if ($null -ne $Value) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

$inputHash = (Get-FileHash -LiteralPath $WorkbookPath -Algorithm SHA256).Hash
$testPath = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrder-old-release-' + [guid]::NewGuid().ToString('N') + '.xlsm')
Copy-Item -LiteralPath $WorkbookPath -Destination $testPath -Force
$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 1
    $book = $excel.Workbooks.Open($testPath, 0, $false)
    $compile = $excel.VBE.CommandBars.FindControl(1, 578)
    if ($null -eq $compile) { throw 'VBE Compile command was not found.' }
    if ($compile.Enabled) { $compile.Execute(); Start-Sleep -Milliseconds 600 }
    if ($compile.Enabled) { throw 'Old release did not finish VBE compilation.' }

    $sheetNames = @($book.Worksheets | ForEach-Object { [string]$_.Name })
    $componentNames = @($book.VBProject.VBComponents | ForEach-Object { [string]$_.Name })
    $dso = $book.Worksheets.Item('ДСО')
    $testRow = [int]$dso.Cells.Item($dso.Rows.Count, 3).End(-4162).Row + 1
    if ($testRow -lt 2) { $testRow = 2 }
    $dso.Cells.Item($testRow, 2).Value2 = 'Иванов Иван Иванович'
    $dso.Cells.Item($testRow, 3).NumberFormat = '@'
    $dso.Cells.Item($testRow, 3).Value2 = 'ПН-OLD-QA'
    $dso.Cells.Item($testRow, 4).Value2 = 'Основание QA'
    $dso.Cells.Item($testRow, 5).Value2 = [datetime]'2026-10-01'
    $dso.Cells.Item($testRow, 6).Value2 = [datetime]'2026-10-03'
    $validGate = [bool]$excel.Run("'$($book.Name)'!mdlHelper.hasCriticalErrors")
    $dso.Cells.Item($testRow, 5).Interior.Color = 13158655
    $redGate = [bool]$excel.Run("'$($book.Name)'!mdlHelper.hasCriticalErrors")
    [void]$excel.Run("'$($book.Name)'!mdlDataValidation.ValidateMainSheetData", $true)
    $afterValidationGate = [bool]$excel.Run("'$($book.Name)'!mdlHelper.hasCriticalErrors")
    $cellColorAfterValidation = [int]$dso.Cells.Item($testRow, 5).Interior.Color

    $ribbonXml = ''
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($WorkbookPath)
    try {
        $entry = $zip.GetEntry('customUI/customUI14.xml')
        $reader = [IO.StreamReader]::new($entry.Open())
        try { $ribbonXml = $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }
    $callbacks = @([regex]::Matches($ribbonXml, 'onAction="([^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
    $missingCallbacks = @()
    foreach ($callback in $callbacks) {
        if ($componentNames -notcontains $callback) { $missingCallbacks += $callback }
    }
    $hasJournalSheet = $sheetNames -contains 'Журнал привлечения'
    $hasJournalModule = $componentNames -contains 'mdlAttractionJournal'
    $hasMainExportModule = $componentNames -contains 'mdlMainExport'
    Write-Output "OLD_RELEASE|sha256=$inputHash|compile=PASS|testRow=$testRow|validGate=$validGate|afterRedFill=$redGate|afterValidation=$afterValidationGate|cellColorAfterValidation=$cellColorAfterValidation"
    Write-Output "OLD_STRUCTURE|hasJournalSheet=$hasJournalSheet|hasJournalModule=$hasJournalModule|hasMainExportModule=$hasMainExportModule|missingRibbonCallbacks=$($missingCallbacks -join ',')"
} finally {
    if ($null -ne $book) { try { $book.Close($false) } catch {} }
    if ($null -ne $excel) { try { $excel.Quit() } catch {} }
    Release-Com $book
    Release-Com $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (Test-Path -LiteralPath $testPath) { Remove-Item -LiteralPath $testPath -Force -ErrorAction SilentlyContinue }
}

$afterHash = (Get-FileHash -LiteralPath $WorkbookPath -Algorithm SHA256).Hash
if ($afterHash -ne $inputHash) { throw 'The original old release changed during diagnosis.' }
Write-Output "ORIGINAL_UNCHANGED|sha256=$afterHash"
