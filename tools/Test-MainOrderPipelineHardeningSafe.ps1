[CmdletBinding()]
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
if (@(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
    throw 'Excel or Word is running. Close Office processes before the hidden pipeline-hardening acceptance test.'
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$testDirectory = Join-Path $projectRoot "Trash\main-order-pipeline-hardening-$stamp"
New-Item -ItemType Directory -Path $testDirectory -Force | Out-Null
$candidate = Join-Path $testDirectory 'CreateOrder.pipeline-hardening-candidate.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $candidate -Force
foreach ($template in @('Шаблон_Рапорт.docx', 'Шаблон_РапортРиск.docx', 'Шаблон_Справка.docx')) {
    Copy-Item -LiteralPath (Join-Path $projectRoot $template) -Destination $testDirectory -Force
}

Write-Output "CANDIDATE|path=$candidate"

function Wait-OfficeClean([string]$Stage) {
    for ($attempt = 1; $attempt -le 80; $attempt++) {
        if (@(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue).Count -eq 0) { return }
        Start-Sleep -Milliseconds 250
    }
    $processes = @(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue | ForEach-Object { "$($_.ProcessName)#$($_.Id)" })
    throw "Office processes remained after ${Stage}: $($processes -join ', ')"
}

$installer = Join-Path $PSScriptRoot 'Install-MainOrderPipelineHardeningSafe.ps1'
$journalTest = Join-Path $PSScriptRoot 'Test-JournalOperatorPipeline.ps1'
$dateTest = Join-Path $PSScriptRoot 'Test-MainDsoDateFormatSafe.ps1'
$ribbonTest = Join-Path $PSScriptRoot 'Test-PersonnelRibbonSafe.ps1'

& pwsh.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File $installer -WorkbookPath $candidate
if ($LASTEXITCODE -ne 0) { throw "Pipeline hardening installer failed with exit code $LASTEXITCODE." }

& pwsh.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File $journalTest -WorkbookPath $candidate
if ($LASTEXITCODE -ne 0) { throw "Journal-to-document pipeline test failed with exit code $LASTEXITCODE." }
Wait-OfficeClean 'journal-to-document pipeline test'

& pwsh.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File $dateTest -WorkbookPath $candidate
if ($LASTEXITCODE -ne 0) { throw "Main DSO date-format test failed with exit code $LASTEXITCODE." }
Wait-OfficeClean 'main DSO date-format test'

& pwsh.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File $ribbonTest -WorkbookPath $candidate
if ($LASTEXITCODE -ne 0) { throw "Personnel Ribbon test failed with exit code $LASTEXITCODE." }

if (@(Get-Process -Name EXCEL,WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
    throw 'Office processes remained after the hidden pipeline-hardening acceptance test.'
}

Write-Output "MAIN_ORDER_PIPELINE_HARDENING_TEST_OK|candidate=$candidate|dir=$testDirectory"
