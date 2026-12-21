[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [string]$SourceDirectory,
    [string]$WorkbookModulesDirectory,
    [string]$RibbonXmlPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) { $WorkbookPath = Join-Path $PSScriptRoot '..\CreateOrder.xlsm' }
if ([string]::IsNullOrWhiteSpace($SourceDirectory)) { $SourceDirectory = Join-Path $PSScriptRoot '..\CreateOrder.xlsm.modules' }
if ([string]::IsNullOrWhiteSpace($WorkbookModulesDirectory)) { $WorkbookModulesDirectory = Join-Path $PSScriptRoot '..\workbook-modules' }
if ([string]::IsNullOrWhiteSpace($RibbonXmlPath)) { $RibbonXmlPath = Join-Path $PSScriptRoot '..\resources\customUI14.xml' }

$journalSheetName = 'Журнал привлечения'
$journalCodeModulePath = Join-Path $WorkbookModulesDirectory 'Лист30 (Журнал привлечения).bas'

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

function Import-DocumentModuleText([object]$Workbook, [string]$ComponentName, [string]$ModulePath) {
    $code = [regex]::Replace((Read-VbaText $ModulePath), '(?m)^Attribute .*(?:\r?\n|$)', '')
    $component = $Workbook.VBProject.VBComponents.Item($ComponentName)
    if ($component.Type -ne 100) { throw "$ComponentName is not a worksheet/workbook document module." }
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
    [void]$module.AddFromString($code)
}

function Get-WorkbookDocumentComponentName([object]$Workbook) {
    $codeName = [string]$Workbook.CodeName
    try {
        $component = $Workbook.VBProject.VBComponents.Item($codeName)
        if ($component.Type -eq 100) { return [string]$component.Name }
    } catch {}

    foreach ($component in $Workbook.VBProject.VBComponents) {
        if ($component.Type -eq 100 -and [string]$component.Name -eq 'ThisWorkbook') {
            return [string]$component.Name
        }
    }

    throw "Could not locate the workbook document module ($codeName)."
}

function Set-WorkbookRibbonLocalization([object]$Workbook) {
    $sheet = $Workbook.Worksheets.Item('Localization')
    $entries = [ordered]@{
        'ribbon.ui.docsGroup.label' = 'Приказы по ДСО'
        'ribbon.ui.paymentsGroup.label' = 'Рапорты и справки'
        'ribbon.ui.staffGroup.label' = 'Отдельные надбавки'
        'ribbon.ui.dataGroup.label' = 'Данные и сервис'
        'ribbon.ui.systemGroup.label' = 'На испытании'
        'ribbon.ui.mainExport.label' = 'Основной приказ'
        'ribbon.ui.riskOrder.label' = 'Приказ за риск'
        'ribbon.ui.raportMenu.label' = 'Рапорт'
        'ribbon.ui.raportDso.label' = 'Рапорт на ДСО'
        'ribbon.ui.raportRisk.label' = 'Рапорт на выплату за риск'
        'ribbon.ui.spravkaExport.label' = 'Справка ДСО'
        'ribbon.ui.attractionListExport.label' = 'Список привлечения'
        'ribbon.ui.attractionJournalMenu.label' = 'Журнал → ДСО'
        'ribbon.ui.attractionJournalAddEmployees.label' = 'Добавить сотрудников'
        'ribbon.ui.attractionJournalPreview.label' = 'Проверить перенос'
        'ribbon.ui.attractionJournalConfirm.label' = 'Подтвердить перенос'
        'ribbon.ui.attractionJournalCancel.label' = 'Отменить предпросмотр'
        'ribbon.ui.mnuExportAllowances.label' = 'Приказы по надбавкам'
        'ribbon.ui.allowancePreparationMenu.label' = 'Подготовка списка'
        'ribbon.ui.openPaymentsSheet.label' = 'Открыть лист выплат'
        'ribbon.ui.mnuMassImport.label' = 'Массовое добавление'
        'ribbon.ui.mnuSelectEmp.label' = 'Найти сотрудника'
        'ribbon.ui.smartValidate.label' = 'Проверить лист'
        'ribbon.ui.importReportsMenu.label' = 'Импорт и отчёты'
        'ribbon.ui.importData.label' = 'Обновить штат'
        'ribbon.ui.importWordRaport.label' = 'Импорт рапорта'
        'ribbon.ui.excelReport.label' = 'Выгрузка Алушта'
        'ribbon.ui.validateZP12.label' = 'Проверить Д89'
        'ribbon.ui.serviceMenu.label' = 'Сервис'
        'ribbon.ui.mnuReferences.label' = 'Справочники'
        'ribbon.ui.showSettings.label' = 'Настройки'
        'ribbon.ui.showAbout.label' = 'О программе'
        'ribbon.ui.personnelOperationsMenu.label' = 'Кадровые операции'
        'ribbon.ui.enrollmentOperationsMenu.label' = 'Зачисление'
        'ribbon.ui.openEnrollmentForm.label' = 'Мастер зачисления'
        'ribbon.ui.openPersonnelActionsMenu.label' = 'Кадровые действия'
        'ribbon.ui.openPersonnelHistoryCenter.label' = 'История сотрудника'
        'ribbon.ui.personnelDocumentsMenu.label' = 'Кадровые документы'
        'ribbon.ui.openDataIntegrityCenter.label' = 'Проверка целостности'
        'ribbon.ui.paymentPackagesMenu.label' = 'Пакеты выплат'
        'ribbon.ui.raportMenu.screentip' = 'Рапорты'
        'ribbon.ui.raportMenu.supertip' = 'Выберите тип рапорта для выгрузки в Word.'
        'ribbon.ui.raportDso.screentip' = 'Рапорт на ДСО'
        'ribbon.ui.raportDso.supertip' = 'Сформировать рапорт на ДСО.'
        'ribbon.ui.raportRisk.screentip' = 'Рапорт за риск'
        'ribbon.ui.raportRisk.supertip' = 'Сформировать рапорт на выплату за риск.'
        'ribbon.ui.allowancePreparationMenu.screentip' = 'Подготовка списка'
        'ribbon.ui.allowancePreparationMenu.supertip' = 'Операции подготовки списка выплат.'
        'ribbon.ui.importReportsMenu.screentip' = 'Импорт и отчёты'
        'ribbon.ui.importReportsMenu.supertip' = 'Импорт данных и отчёты.'
        'ribbon.ui.serviceMenu.screentip' = 'Сервис'
        'ribbon.ui.serviceMenu.supertip' = 'Справочники, настройки и сведения о программе.'
        'ribbon.ui.personnelOperationsMenu.screentip' = 'Кадровые операции'
        'ribbon.ui.personnelOperationsMenu.supertip' = 'Зачисление, кадровые действия, история и проверка целостности.'
        'ribbon.ui.paymentPackagesMenu.screentip' = 'Пакеты выплат'
        'ribbon.ui.paymentPackagesMenu.supertip' = 'Создание и обработка пакетов выплат.'
        'ribbon.ui.attractionJournalMenu.screentip' = 'Журнал → ДСО'
        'ribbon.ui.attractionJournalMenu.supertip' = 'Добавление сотрудников и перенос данных журнала в ДСО.'
        'attraction.ribbon.title' = 'Журнал привлечения'
        'attraction.ribbon.active_required' = 'Необходимо открыть лист Журнал привлечения в этой книге.'
        'attraction.ribbon.add_failed' = 'Ошибка при добавлении сотрудников журнала: {error}'
        'attraction.ribbon.preview_failed' = 'Ошибка при проверке переноса журнала: {error}'
        'attraction.ribbon.confirm_failed' = 'Ошибка при подтверждении переноса журнала: {error}'
        'attraction.ribbon.cancel_failed' = 'Ошибка при отмене предпросмотра журнала: {error}'
        'ribbon.references.edit_hint' = 'Откройте лист Справочник_Типы_Выплат для редактирования. После перехода на другой лист он будет скрыт.'
    }

    $lastRow = [int]$sheet.Cells($sheet.Rows.Count, 1).End(-4162).Row
    if ($lastRow -lt 1) { $lastRow = 1 }
    $rowsByKey = @{}
    for ($row = 2; $row -le $lastRow; $row++) {
        $key = ([string]$sheet.Cells($row, 1).Value2).Trim().ToLowerInvariant()
        if ($key.Length -gt 0 -and -not $rowsByKey.ContainsKey($key)) { $rowsByKey[$key] = $row }
    }

    foreach ($entry in $entries.GetEnumerator()) {
        $key = [string]$entry.Key
        $normalizedKey = $key.ToLowerInvariant()
        if ($rowsByKey.ContainsKey($normalizedKey)) {
            $row = [int]$rowsByKey[$normalizedKey]
        } else {
            $lastRow++
            $row = $lastRow
            $sheet.Cells($row, 1).Value2 = $key
            $rowsByKey[$normalizedKey] = $row
        }
        $sheet.Cells($row, 2).Value2 = [string]$entry.Value
    }
}

function Get-JournalDocumentComponentName([object]$Workbook) {
    $maxNumber = 0
    foreach ($component in $Workbook.VBProject.VBComponents) {
        if ($component.Type -eq 100 -and [string]$component.Name -match '^Лист(\d+)$') {
            $number = [int]$Matches[1]
            if ($number -gt $maxNumber) { $maxNumber = $number }
        }
    }
    if ($maxNumber -lt 2) { throw 'Could not determine the worksheet document module created for the journal.' }
    $candidate = 'Лист' + ($maxNumber - 1)
    try {
        $candidateComponent = $Workbook.VBProject.VBComponents.Item($candidate)
        if ($candidateComponent.Type -ne 100) { throw 'Candidate is not a worksheet document module.' }
        return $candidate
    }
    catch { throw "Could not locate the journal document module ($candidate)." }
}

function Set-RibbonXmlInWorkbook([string]$WorkbookFilePath, [string]$XmlFilePath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tempDirectory = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrderJournalRibbon-' + [guid]::NewGuid().ToString('N'))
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
        [xml]$rels = Get-Content -LiteralPath $relsPath -Raw -Encoding UTF8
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
    } finally {
        Remove-Item -LiteralPath $tempDirectory -Recurse -Force -ErrorAction SilentlyContinue
    }
}

function Assert-AttractionJournalRibbon([string]$WorkbookFilePath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($WorkbookFilePath)
    try {
        $entry = $archive.GetEntry('customUI/customUI14.xml')
        if ($null -eq $entry) { throw 'Workbook has no customUI14.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $xmlText = $reader.ReadToEnd() } finally { $reader.Dispose() }
        [xml]$xml = $xmlText
        $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
        $ns.AddNamespace('ui', 'http://schemas.microsoft.com/office/2009/07/customui')
        $groups = @($xml.SelectNodes('//ui:tab[@id="customTab"]/ui:group', $ns))
        if ($groups.Count -ne 5) { throw "Ribbon group count changed: $($groups.Count)." }
        $expectedGroups = [ordered]@{
            docsGroup = @('mainExport', 'riskOrder')
            paymentsGroup = @('raportMenu', 'spravkaExport', 'attractionListExport', 'attractionJournalMenu')
            staffGroup = @('mnuExportAllowances', 'allowancePreparationMenu')
            dataGroup = @('smartValidate', 'importReportsMenu', 'serviceMenu')
            systemGroup = @('personnelOperationsMenu', 'paymentPackagesMenu')
        }
        $actualGroupIds = @($groups | ForEach-Object { [string]$_.id })
        if (($actualGroupIds -join '|') -ne ($expectedGroups.Keys -join '|')) { throw 'Ribbon group order changed.' }
        foreach ($group in $groups) {
            $groupId = [string]$group.id
            $actualChildren = @($group.ChildNodes | Where-Object { $_.NamespaceURI -eq 'http://schemas.microsoft.com/office/2009/07/customui' -and $_.HasAttribute('id') } | ForEach-Object { [string]$_.id })
            if (($actualChildren -join '|') -ne ($expectedGroups[$groupId] -join '|')) { throw "Ribbon children changed in $groupId." }
        }
        foreach ($forbidden in @('documentOtherMenu', 'allowancesMenu', 'reportsMenu', 'systemToolsMenu', 'paymentsOperationsMenu', 'paymentsToolsMenu', 'personnelActionsMenu')) {
            if ($null -ne $xml.SelectSingleNode("//*[@id='$forbidden']")) { throw "Obsolete Ribbon node is still present: $forbidden." }
        }
        foreach ($needle in @('attractionListExport', 'attractionJournalMenu', 'attractionJournalAddEmployees', 'attractionJournalPreview', 'attractionJournalConfirm', 'attractionJournalCancel', 'staffGroup', 'openPersonnelHistoryCenter', 'raportDso', 'raportRisk', 'paymentPackagesMenu')) {
            if ($xmlText -notmatch [regex]::Escape($needle)) { throw "Ribbon XML is missing $needle." }
        }
        foreach ($callback in @('OnAttractionJournalAddEmployeesClick', 'OnAttractionJournalPreviewClick', 'OnAttractionJournalConfirmClick', 'OnAttractionJournalCancelClick')) {
            if ($xmlText -notmatch ('onAction="' + [regex]::Escape($callback) + '"')) { throw "Journal ribbon callback is missing: $callback." }
        }
        foreach ($callback in @('RunRaportDsoClick', 'RunRaportRiskClick')) {
            if ($xmlText -notmatch ('onAction="' + [regex]::Escape($callback) + '"')) { throw "Report ribbon callback is missing: $callback." }
        }
    } finally { $archive.Dispose() }
}

function Apply-OperatorSurface([object]$Workbook) {
    $visibleSheetNames = @(
        'ДСО',
        'Выплаты_Без_Периодов',
        'Штат',
        'Настройки',
        'Зачисление',
        'Журнал привлечения'
    )
    $technicalSheetNames = @(
        'PositionClassificationInput', 'PaymentRuleInput', 'LegalActInput',
        'StaffLinkReview', 'PersonnelHistory', 'PersonnelEventInput',
        'Employees', 'EmployeeCurrentState', 'PersonnelEvents',
        'PersonnelStateSnapshots', 'PaymentAssignments', 'DocumentRegistry',
        'LegalActs', 'PaymentRules', 'PaymentCaps', 'PositionClassification',
        'StaffStateSyncLog', 'EnrollmentReferenceData', 'Localization',
        'Справочник_ВУС_Экипаж', 'Справочник_Типы_Выплат', 'Обновления',
        'EnrollmentForm', 'Мастер_Зачисления'
    )

    foreach ($sheet in @($Workbook.Worksheets)) {
        $name = [string]$sheet.Name
        if ($visibleSheetNames -contains $name) {
            $sheet.Visible = -1
        } elseif ($technicalSheetNames -contains $name) {
            $sheet.Visible = 0
        }
    }

    try {
        $store = $Workbook.Worksheets.Item('ЖурналДанные')
        $store.Visible = 2
    } catch {}

    foreach ($veryHiddenName in @('EnrollmentForm', 'Мастер_Зачисления', 'ЖурналДанные')) {
        try { $Workbook.Worksheets.Item($veryHiddenName).Visible = 2 } catch {}
    }

    try {
        $journal = $Workbook.Worksheets.Item('Журнал привлечения')
        foreach ($shapeName in @('ajAddEmployees', 'ajPreview', 'ajConfirm', 'ajCancel')) {
            try { $journal.Shapes.Item($shapeName).Delete() } catch {}
        }
    } catch {}
}

function Install-IntoWorkbook([string]$TargetPath, [bool]$Save) {
    $excel = $null
    $book = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($TargetPath, 0, $false)
        Import-CodeModuleText $book 'ModuleLocalization' (Join-Path $resolvedSource 'ModuleLocalization.bas')
        Import-CodeModuleText $book 'mdlRibbonHandlers' (Join-Path $resolvedSource 'mdlRibbonHandlers.bas')
        Import-CodeModuleText $book 'mdlAttractionJournal' (Join-Path $resolvedSource 'mdlAttractionJournal.bas')
        Import-CodeModuleText $book 'mdlAttractionJournalRibbon' (Join-Path $resolvedSource 'mdlAttractionJournalRibbon.bas')
        $null = $excel.Run("'$($book.Name)'!mdlAttractionJournal.EnsureAttractionJournalInfrastructure")
        $journal = $book.Worksheets.Item($journalSheetName)
        $journalComponentName = Get-JournalDocumentComponentName $book
        Import-DocumentModuleText $book $journalComponentName $journalCodeModulePath
        $workbookComponentName = Get-WorkbookDocumentComponentName $book
        Import-DocumentModuleText $book $workbookComponentName $workbookCodeModulePath
        Set-WorkbookRibbonLocalization $book
        Apply-OperatorSurface $book
        $null = $excel.Run("'$($book.Name)'!mdlAttractionJournal.MigrateAttractionJournalTotalsToMacros")
        $probe = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
        if ($probe -notmatch '^(OK|INVALID|FAIL)\|') { throw "Journal module did not run: $probe" }
        if ($Save) { [void]$book.Save() }
        $book.Close($false); $book = $null
        $excel.Quit(); $excel = $null
        return $probe
    } finally {
        if ($null -ne $book) { try { $book.Close($false) } catch {} }
        if ($null -ne $excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Excel or Word is running. Close Office before the attraction-journal import.' }
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = [IO.Path]::GetFullPath($SourceDirectory)
$resolvedWorkbookModules = [IO.Path]::GetFullPath($WorkbookModulesDirectory)
$resolvedRibbon = (Resolve-Path -LiteralPath $RibbonXmlPath).Path
$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$journalCodeModulePath = Join-Path $resolvedWorkbookModules 'Лист30 (Журнал привлечения).bas'
$workbookCodeModulePath = Join-Path $resolvedWorkbookModules 'ЭтаКнига.bas'

$required = @(
    (Join-Path $resolvedSource 'mdlAttractionJournal.bas'),
    (Join-Path $resolvedSource 'mdlAttractionJournalRibbon.bas'),
    (Join-Path $resolvedSource 'ModuleLocalization.bas'),
    (Join-Path $resolvedSource 'mdlRibbonHandlers.bas'),
    $journalCodeModulePath,
    $workbookCodeModulePath,
    $resolvedRibbon
)
foreach ($path in $required) { if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing attraction-journal source: $path" } }

$xmlText = [IO.File]::ReadAllText($resolvedRibbon, [Text.Encoding]::UTF8)
if ($xmlText -notmatch '<group id="docsGroup"' -or $xmlText -notmatch '<group id="paymentsGroup"' -or $xmlText -notmatch '<group id="staffGroup"' -or $xmlText -notmatch '<group id="dataGroup"' -or $xmlText -notmatch '<group id="systemGroup"') { throw 'Ribbon source must retain the five existing groups.' }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$stagingDirectory = Join-Path ([IO.Path]::GetTempPath()) "CreateOrder-attraction-journal-install-$stamp"
$backupDirectory = Join-Path $projectRoot "CreateOrderBackups\attraction-journal-installed-$stamp"
New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
$stagingWorkbook = Join-Path $stagingDirectory 'CreateOrder.attraction-journal-probe.xlsm'
$backupWorkbook = Join-Path $backupDirectory 'CreateOrder.before-attraction-journal-install.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $stagingWorkbook -Force

$stagingReport = Install-IntoWorkbook $stagingWorkbook $true
Set-RibbonXmlInWorkbook $stagingWorkbook $resolvedRibbon
Assert-AttractionJournalRibbon $stagingWorkbook

Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupWorkbook -Force
$workingReport = Install-IntoWorkbook $resolvedWorkbook $true
Set-RibbonXmlInWorkbook $resolvedWorkbook $resolvedRibbon
Assert-AttractionJournalRibbon $resolvedWorkbook

Write-Output "ATTRACTION_JOURNAL_INSTALL_OK|backup=$backupWorkbook|staging=$stagingWorkbook|stagingReport=$stagingReport|workingReport=$workingReport"
