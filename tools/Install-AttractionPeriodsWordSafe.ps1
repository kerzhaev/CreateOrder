[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory,
    [string]$RibbonXmlPath,
    [string]$TemplatePath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }
if ([string]::IsNullOrWhiteSpace($RibbonXmlPath)) { $RibbonXmlPath = Join-Path $PSScriptRoot '..\resources\customUI14.xml' }
if ([string]::IsNullOrWhiteSpace($TemplatePath)) { $TemplatePath = Join-Path $PSScriptRoot '..\ОбразцыДокументов\Список 2.docx' }

$expectedTemplateHash = 'AB978CAEE840A13961CDD7BCC06A87A3FFCCFF7C6B1DACEDE4589F4515D53364'

function Read-VbaText([string]$Path) {
    [IO.File]::ReadAllText($Path, [Text.Encoding]::GetEncoding(1251))
}

function Import-CodeModuleText([object]$Workbook, [string]$ModuleName, [string]$ModulePath) {
    $code = [regex]::Replace((Read-VbaText $ModulePath), '(?m)^Attribute .*(?:\r?\n|$)', '')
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

function Ensure-AttractionLocalization([object]$Workbook) {
    $sheet = $Workbook.Worksheets.Item('Localization')
    $lastColumn = $sheet.Cells.Item(1, $sheet.Columns.Count).End(-4159).Column
    $ruColumn = 0
    for ($column = 2; $column -le $lastColumn; $column++) {
        if ([string]::Equals([string]$sheet.Cells.Item(1, $column).Value2, 'ru', [StringComparison]::OrdinalIgnoreCase)) { $ruColumn = $column; break }
    }
    if ($ruColumn -eq 0) { throw 'Localization sheet does not have a ru column.' }
    $lastFound = $sheet.Cells.Find('*', $sheet.Cells.Item(1, 1), -4123, 1, 1, 2, $false)
    $lastRow = if ($null -eq $lastFound) { 1 } else { [int]$lastFound.Row }
    $keyRows = @{}
    for ($row = 2; $row -le $lastRow; $row++) {
        $key = ([string]$sheet.Cells.Item($row, 1).Value2).Trim()
        if ($key) { $keyRows[$key.ToLowerInvariant()] = $row }
    }
    $translations = [ordered]@{
        'attraction.list.title' = 'Список привлечения'
        'attraction.list.description' = 'Источник: ДСО. Введите личные номера через запятую и сопоставьте предпросмотр с бумажным журналом.'
        'attraction.list.selection' = 'Личные номера'
        'attraction.list.read_only' = 'Предпросмотр не изменяет данные. Экспорт доступен после проверки.'
        'attraction.list.preview' = 'Предпросмотр'
        'attraction.list.export' = 'Сформировать DOCX'
        'attraction.list.not_loaded' = 'Предпросмотр ещё не построен.'
        'attraction.list.valid' = 'Данные готовы для формирования DOCX.'
        'attraction.list.invalid' = 'Есть ошибки. Исправьте данные, отмеченные в отчёте.'
        'attraction.list.failed' = 'Операция не выполнена: {error}'
        'attraction.list.exported' = 'DOCX сформирован: {path}'
        'attraction.list.prompt.months' = 'Введите месяцы в формате YYYY-MM или YYYY-MM/YYYY-MM:'
        'attraction.list.prompt.title' = 'Период списка'
        'attraction.list.task_phrase' = 'Выполнение задач СВО в пункте постоянной дислокации'
        'attraction.list.error.month' = 'Период месяцев задан неверно.'
        'attraction.list.error.selection' = 'Выберите хотя бы один личный номер.'
        'attraction.list.error.duplicate_selection' = 'Личный номер выбран повторно.'
        'attraction.list.error.dso_sheet' = 'Лист ДСО не найден.'
        'attraction.list.error.staff_sheet' = 'Лист Штат не найден.'
        'attraction.list.error.dso_person' = 'Личный номер не найден на листе ДСО или встречается неоднозначно.'
        'attraction.list.error.staff_person' = 'Личный номер не найден в листе Штат.'
        'attraction.list.error.staff_duplicate' = 'Личный номер неоднозначен в листе Штат.'
        'attraction.list.error.staff_identity' = 'В штатном справочнике нужны ФИО и воинское звание.'
        'attraction.list.error.extra_columns' = 'В строке ДСО заполнены данные за пределами 24 поддерживаемых пар.'
        'attraction.list.error.partial_pair' = 'В паре периодов должны быть заполнены обе даты.'
        'attraction.list.error.date' = 'Дата периода задана неверно.'
        'attraction.list.error.order' = 'Конец периода раньше его начала.'
        'attraction.list.error.no_days' = 'У выбранного человека нет дней привлечения в заданных месяцах.'
        'attraction.list.error.no_table_periods' = 'На листе ДСО не найдены заполненные периоды привлечения.'
        'attraction.list.error.missing_personal_number' = 'Строка ДСО с периодами должна содержать личный номер.'
        'attraction.list.error.duplicate_dso_person' = 'Один личный номер указан в нескольких строках ДСО.'
        'attraction.list.warning.overlap' = 'Период пересекает уже учтённую дату; сутки посчитаны один раз.'
        'attraction.list.error.output_folder' = 'Папка вывода не существует.'
        'attraction.list.error.template' = 'Согласованный шаблон Word не найден.'
        'attraction.list.error.word' = 'Не удалось запустить Microsoft Word.'
        'attraction.list.error.table' = 'В согласованном шаблоне нет ожидаемой таблицы.'
        'attraction.list.error.rows' = 'В согласованном шаблоне изменилась структура таблицы.'
        'attraction.list.error.columns' = 'В согласованном шаблоне изменилось число колонок.'
        'attraction.list.error.no_output_days' = 'Нет дней привлечения для вывода в документ.'
        'attraction.list.error.period_paragraph' = 'Строка периода не найдена в согласованном шаблоне.'
        'ribbon.ui.attractionListExport.label' = 'Список привлечения'
        'ribbon.ui.attractionListExport.screentip' = 'Сформировать список привлечения'
        'ribbon.ui.attractionListExport.supertip' = 'ДСО: предпросмотр и выпуск группового Word-списка по периодам'
        'ribbon.ui.documentOtherMenu.label' = 'Другие документы'
        'ribbon.ui.staffGroup.label' = 'Кадры'
        'ribbon.ui.personnelActionsMenu.label' = 'Кадровые действия'
        'ribbon.ui.openPersonnelHistoryCenter.label' = 'История сотрудника'
        'ribbon.ui.openPersonnelActionsMenu.label' = 'Открыть кадровые действия'
        'ribbon.ui.allowancesMenu.label' = 'Надбавки'
        'ribbon.ui.riskOrder.label' = 'Приказ за риск'
        'ribbon.ui.openDataIntegrityCenter.label' = 'Проверка данных'
        'ribbon.ui.openGroupedPersonnelOrder.label' = 'Общий приказ'
        'ribbon.ui.systemGroup.label' = 'Проверка и сервис'
    }
    foreach ($key in $translations.Keys) {
        if ($keyRows.ContainsKey($key.ToLowerInvariant())) { $row = $keyRows[$key.ToLowerInvariant()] } else { $lastRow++; $row = $lastRow; $null = $sheet.Cells.Item($row, 1).Value2 = [string]$key }
        $null = $sheet.Cells.Item($row, $ruColumn).Value2 = [string]$translations[$key]
    }
}

function Set-RibbonXmlInWorkbook([string]$WorkbookFilePath, [string]$XmlFilePath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tempDirectory = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrderAttractionRibbon-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDirectory -Force | Out-Null
    try {
        $zipPath = Join-Path $tempDirectory 'book.zip'
        Copy-Item -LiteralPath $WorkbookFilePath -Destination $zipPath -Force
        $unpack = Join-Path $tempDirectory 'unpack'
        Expand-Archive -LiteralPath $zipPath -DestinationPath $unpack -Force
        $customUi = Join-Path $unpack 'customUI'
        New-Item -ItemType Directory -Path $customUi -Force | Out-Null
        Copy-Item -LiteralPath $XmlFilePath -Destination (Join-Path $customUi 'customUI14.xml') -Force
        $relsPath = Join-Path $unpack '_rels\.rels'
        [xml]$rels = Get-Content -LiteralPath $relsPath -Raw
        $ns = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/package/2006/relationships')
        if ($null -eq $rels.SelectSingleNode("//r:Relationship[@Target='customUI/customUI14.xml']", $ns)) {
            $node = $rels.CreateElement('Relationship', 'http://schemas.openxmlformats.org/package/2006/relationships')
            $node.SetAttribute('Id', 'customUIRelID')
            $node.SetAttribute('Type', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility')
            $node.SetAttribute('Target', 'customUI/customUI14.xml')
            [void]$rels.DocumentElement.AppendChild($node)
            $rels.Save($relsPath)
        }
        $outputZip = Join-Path $tempDirectory 'output.zip'
        $archive = [IO.Compression.ZipFile]::Open($outputZip, [IO.Compression.ZipArchiveMode]::Create)
        try {
            Get-ChildItem -LiteralPath $unpack -Recurse -File | ForEach-Object {
                $entryName = $_.FullName.Substring($unpack.Length + 1).Replace('\', '/')
                [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $_.FullName, $entryName, [IO.Compression.CompressionLevel]::Optimal) | Out-Null
            }
        } finally { $archive.Dispose() }
        Copy-Item -LiteralPath $outputZip -Destination $WorkbookFilePath -Force
    } finally { Remove-Item -LiteralPath $tempDirectory -Recurse -Force -ErrorAction SilentlyContinue }
}

function Assert-AttractionRibbon([string]$WorkbookFilePath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($WorkbookFilePath)
    try {
        $entry = $archive.GetEntry('customUI/customUI14.xml')
        if ($null -eq $entry) { throw 'Workbook has no customUI14.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        if ($xml -notmatch 'attractionListExport' -or $xml -notmatch 'OnOpenAttractionListClick') { throw 'Ribbon XML does not contain the attraction-list button.' }
        if ($xml -notmatch 'staffGroup' -or $xml -notmatch 'documentOtherMenu' -or $xml -notmatch 'openPersonnelHistoryCenter') { throw 'Ribbon XML does not contain the clarity groups and personnel history command.' }
    } finally { $archive.Dispose() }
}

function Install-IntoWorkbook([string]$TargetPath, [bool]$Save, [string]$ProbeTemplatePath) {
    $excel = $null
    $book = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($TargetPath, 0, $false)
        Import-CodeModuleText $book 'mdlAttractionPeriodsWordExport' (Join-Path $resolvedSource 'mdlAttractionPeriodsWordExport.bas')
        Import-CodeModuleText $book 'ModuleLocalization' (Join-Path $resolvedSource 'ModuleLocalization.bas')
        Import-CodeModuleText $book 'mdlRibbonHandlers' (Join-Path $resolvedSource 'mdlRibbonHandlers.bas')
        Import-UserForm $book 'frmAttractionPeriodsWordWizard' (Join-Path $resolvedSource 'frmAttractionPeriodsWordWizard.frm')
        Ensure-AttractionLocalization $book
        $report = [string]$excel.Run("'$($book.Name)'!mdlAttractionPeriodsWordExport.BuildAttractionListPreview", '2026-05', '')
        if ($report -notmatch '^(OK|INVALID)\|') { throw "Attraction-list module did not run: $report" }
        if ($Save) { [void]$book.Save() }
        $book.Close($false); $book = $null
        $excel.Quit(); $excel = $null
        return $report
    } finally {
        if ($null -ne $book) { try { $book.Close($false) } catch {} }
        if ($null -ne $excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Excel or Word is running. Close Office before the attraction-list import.' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)
$resolvedRibbon = (Resolve-Path -LiteralPath $RibbonXmlPath).Path
$resolvedTemplate = (Resolve-Path -LiteralPath $TemplatePath).Path
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))

if ((Get-FileHash -LiteralPath $resolvedTemplate -Algorithm SHA256).Hash.ToUpperInvariant() -ne $expectedTemplateHash) { throw 'Approved template SHA-256 does not match the fixed project hash.' }
$required = @(
    (Join-Path $resolvedSource 'mdlAttractionPeriodsWordExport.bas'),
    (Join-Path $resolvedSource 'ModuleLocalization.bas'),
    (Join-Path $resolvedSource 'mdlRibbonHandlers.bas'),
    (Join-Path $resolvedSource 'frmAttractionPeriodsWordWizard.frm'),
    (Join-Path $resolvedSource 'frmAttractionPeriodsWordWizard.frx'),
    $resolvedRibbon,
    $resolvedTemplate
)
foreach ($path in $required) { if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing attraction-list source: $path" } }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$stagingDirectory = Join-Path $projectRoot "Trash\attraction-periods-install-probe-$stamp"
$backupDirectory = Join-Path $projectRoot "CreateOrderBackups\attraction-periods-installed-$stamp"
New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
$stagingWorkbook = Join-Path $stagingDirectory 'CreateOrder.attraction-install-probe.xlsm'
$backupWorkbook = Join-Path $backupDirectory 'CreateOrder.before-attraction-periods-install.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $stagingWorkbook -Force
Copy-Item -LiteralPath $resolvedTemplate -Destination (Join-Path $stagingDirectory 'Список 2.docx') -Force

$stagingReport = Install-IntoWorkbook $stagingWorkbook $true (Join-Path $stagingDirectory 'Список 2.docx')
Set-RibbonXmlInWorkbook $stagingWorkbook $resolvedRibbon
Assert-AttractionRibbon $stagingWorkbook
for ($attempt = 1; $attempt -le 120 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained after staging attraction-list import.' }

Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupWorkbook -Force
$workingReport = Install-IntoWorkbook $resolvedWorkbook $true $resolvedTemplate
Set-RibbonXmlInWorkbook $resolvedWorkbook $resolvedRibbon
Assert-AttractionRibbon $resolvedWorkbook
for ($attempt = 1; $attempt -le 120 -and (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue); $attempt++) { Start-Sleep -Milliseconds 500 }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Office process remained after working attraction-list import.' }

Write-Output "ATTRACTION_PERIODS_INSTALL_OK|backup=$backupWorkbook|staging=$stagingWorkbook|stagingReport=$stagingReport|workingReport=$workingReport|templateHash=$expectedTemplateHash"

