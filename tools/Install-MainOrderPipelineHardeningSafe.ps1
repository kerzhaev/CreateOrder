[CmdletBinding()]
param(
    [string]$WorkbookPath = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm'),
    [string]$SourceRoot = (Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules')
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Release-ComObject([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value) } catch {}
    }
}

function Read-Vba1251([string]$Path) {
    return [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

function Normalize-Vba([string]$Text) {
    $normalized = [regex]::Replace($Text, '(?m)^Attribute VB_Name\s*=\s*"[^"]+"\r?\n', '')
    return ($normalized.Trim() -replace "`r?`n", "`n")
}

function Import-CodeModuleText([object]$Workbook, [string]$ModuleName, [string]$ModulePath) {
    $component = $null
    $codeModule = $null
    try {
        $component = $Workbook.VBProject.VBComponents.Item($ModuleName)
        if ($component.Type -ne 1) { throw "$ModuleName exists but is not a standard VBA module." }
        $codeModule = $component.CodeModule
        $sourceText = [regex]::Replace((Read-Vba1251 $ModulePath), '(?m)^Attribute VB_Name\s*=\s*"[^"]+"\r?\n', '')
        if ($codeModule.CountOfLines -gt 0) { [void]$codeModule.DeleteLines(1, $codeModule.CountOfLines) }
        [void]$codeModule.AddFromString($sourceText)
        $embeddedText = if ($codeModule.CountOfLines -gt 0) { $codeModule.Lines(1, $codeModule.CountOfLines) } else { '' }
        if ((Normalize-Vba $embeddedText) -ne (Normalize-Vba (Read-Vba1251 $ModulePath))) {
            throw "Embedded source mismatch after importing $ModuleName."
        }
    }
    finally {
        Release-ComObject $codeModule
        Release-ComObject $component
    }
}

function Set-LocalizationEntry([object]$Workbook, [string]$Key, [string]$RussianText) {
    $sheet = $null
    try {
        $sheet = $Workbook.Worksheets.Item('Localization')
        $lastRow = [int]$sheet.Cells($sheet.Rows.Count, 1).End(-4162).Row
        for ($row = 2; $row -le $lastRow; $row++) {
            $existingKey = ([string]$sheet.Cells($row, 1).Value2).Trim()
            if ([string]::Equals($existingKey, $Key, [StringComparison]::OrdinalIgnoreCase)) {
                $sheet.Cells($row, 1).NumberFormat = '@'
                $sheet.Cells($row, 2).NumberFormat = '@'
                $sheet.Cells($row, 2).Value2 = $RussianText
                return
            }
        }
        $newRow = [Math]::Max(2, $lastRow + 1)
        $sheet.Cells($newRow, 1).NumberFormat = '@'
        $sheet.Cells($newRow, 1).Value2 = $Key
        $sheet.Cells($newRow, 2).NumberFormat = '@'
        $sheet.Cells($newRow, 2).Value2 = $RussianText
    }
    finally { Release-ComObject $sheet }
}

$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSourceRoot = (Resolve-Path -LiteralPath $SourceRoot).Path
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
if (-not $resolvedWorkbook.StartsWith($projectRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
    throw "Workbook must be inside the CreateOrder project: $resolvedWorkbook"
}
foreach ($name in @('mdlMainExport.bas', 'mdlDataValidation.bas', 'ModuleLocalization.bas', 'mdlRibbonHandlers.bas')) {
    if (-not (Test-Path -LiteralPath (Join-Path $resolvedSourceRoot $name) -PathType Leaf)) {
        throw "Missing source module: $name"
    }
}
if (@(Get-Process -Name EXCEL -ErrorAction SilentlyContinue).Count -gt 0) {
    throw 'Excel is running. Close the user workbook before importing the pipeline hardening change. No workbook was changed.'
}

$beforeHash = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$backupDirectory = Join-Path $projectRoot ("CreateOrderBackups\main-order-pipeline-hardening-installed-$stamp")
$backupPath = Join-Path $backupDirectory 'CreateOrder.before-main-order-pipeline-hardening.xlsm'
New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupPath -Force

$excel = $null
$workbook = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    try { $excel.AutomationSecurity = 3 } catch {}
    $workbook = $excel.Workbooks.Open($resolvedWorkbook, 0, $false)
    if ($workbook.VBProject.Protection -ne 0) { throw 'VBA project is protected; import is unavailable.' }
    $excel.EnableEvents = $false

    Import-CodeModuleText $workbook 'mdlMainExport' (Join-Path $resolvedSourceRoot 'mdlMainExport.bas')
    Import-CodeModuleText $workbook 'mdlDataValidation' (Join-Path $resolvedSourceRoot 'mdlDataValidation.bas')
    Import-CodeModuleText $workbook 'ModuleLocalization' (Join-Path $resolvedSourceRoot 'ModuleLocalization.bas')
    Import-CodeModuleText $workbook 'mdlRibbonHandlers' (Join-Path $resolvedSourceRoot 'mdlRibbonHandlers.bas')

    Set-LocalizationEntry $workbook 'main.order.validation.incomplete_period' 'Неполный период в строке {row}. Заполните обе даты начала и окончания.'
    Set-LocalizationEntry $workbook 'main.order.validation.invalid_period' 'Нераспознаваемая дата периода в строке {row}. Проверьте обе даты.'
    Set-LocalizationEntry $workbook 'main.order.validation.reversed_period' 'Дата окончания раньше даты начала в строке {row}. Исправьте порядок дат.'
    Set-LocalizationEntry $workbook 'ribbon.ui.openPersonnelActionsMenu.label' 'Открыть кадровые действия'

    $workbook.Save()
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null
    $excel.Quit()
    Release-ComObject $excel
    $excel = $null

    $afterHash = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash
    Write-Output ('MAIN_ORDER_PIPELINE_HARDENING_INSTALL_OK|backup={0}|beforeSha256={1}|afterSha256={2}' -f $backupPath, $beforeHash, $afterHash)
}
finally {
    if ($null -ne $workbook) { try { $workbook.Close($false) } catch {}; Release-ComObject $workbook }
    if ($null -ne $excel) { try { $excel.Quit() } catch {}; Release-ComObject $excel }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
