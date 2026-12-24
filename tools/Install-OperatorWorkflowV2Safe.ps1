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

$projectRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$resolvedWorkbook = (Resolve-Path -LiteralPath $WorkbookPath).Path
$resolvedSource = (Resolve-Path -LiteralPath $SourceDirectory).Path
$resolvedWorkbookModules = (Resolve-Path -LiteralPath $WorkbookModulesDirectory).Path
$resolvedRibbon = (Resolve-Path -LiteralPath $RibbonXmlPath).Path
$journalSheetName = 'Журнал привлечения'
$encoding1251 = [Text.Encoding]::GetEncoding(1251)

function Read-Vba([string]$Path) {
    return [IO.File]::ReadAllText($Path, $encoding1251)
}

function Import-CodeModuleText([object]$Workbook, [string]$ModuleName, [string]$ModulePath) {
    $code = [regex]::Replace((Read-Vba $ModulePath), '(?m)^Attribute .*(?:\r?\n|$)', '')
    $component = $null
    try { $component = $Workbook.VBProject.VBComponents.Item($ModuleName) } catch {}
    if ($null -eq $component) {
        $component = $Workbook.VBProject.VBComponents.Add(1)
        $component.Name = $ModuleName
    }
    if ($component.Type -ne 1) { throw "$ModuleName exists but is not a standard module." }
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
    [void]$module.AddFromString($code)
}

function Import-DocumentModuleText([object]$Workbook, [string]$ComponentName, [string]$ModulePath) {
    $code = [regex]::Replace((Read-Vba $ModulePath), '(?m)^Attribute .*(?:\r?\n|$)', '')
    $component = $Workbook.VBProject.VBComponents.Item($ComponentName)
    if ($component.Type -ne 100) { throw "$ComponentName is not a worksheet/workbook document module." }
    $module = $component.CodeModule
    if ($module.CountOfLines -gt 0) { [void]$module.DeleteLines(1, $module.CountOfLines) }
    [void]$module.AddFromString($code)
}

function Import-UserForm([object]$Workbook, [string]$FormName, [string]$FormPath) {
    $existing = $null
    try { $existing = $Workbook.VBProject.VBComponents.Item($FormName) } catch {}
    if ($null -ne $existing) {
        if ($existing.Type -ne 3) { throw "$FormName exists but is not a UserForm." }
        [void]$Workbook.VBProject.VBComponents.Remove($existing)
    }
    $imported = $Workbook.VBProject.VBComponents.Import($FormPath)
    if ([string]$imported.Name -ne $FormName) { throw "Imported form name mismatch: expected $FormName, got $($imported.Name)." }
}

function Set-WorkbookLocalization([object]$Workbook) {
    $sheet = $Workbook.Worksheets.Item('Localization')
    $entries = [ordered]@{
        'ribbon.ui.journalGroup.label' = 'Журнал привлечения'
        'ribbon.ui.journalOpen.label' = '1. Открыть журнал'
        'ribbon.ui.journalFillMenu.label' = '2. Заполнить журнал'
        'ribbon.ui.journalAddEmployees.label' = 'Добавить по номерам / вставить список'
        'ribbon.ui.journalSelectFromStaff.label' = 'Выбрать из Штата'
        'ribbon.ui.journalLoadLastMonth.label' = 'Загрузить последний месяц'
        'ribbon.ui.journalRemoveSelected.label' = 'Удалить выбранных из журнала'
        'ribbon.ui.journalCancelPreview.label' = 'Отменить предпросмотр'
        'ribbon.ui.journalCheck.label' = '3. Проверить журнал'
        'ribbon.ui.journalTransfer.label' = '4. Перенести в ДСО'
        'ribbon.ui.dsoPreparationGroup.label' = 'Подготовка ДСО'
        'ribbon.ui.dsoOpen.label' = 'Открыть ДСО'
        'ribbon.ui.dsoImportWord.label' = 'Импорт из Word'
        'ribbon.ui.dsoCheck.label' = 'Проверить ДСО'
        'ribbon.ui.dsoDocumentsGroup.label' = 'Документы по ДСО'
        'ribbon.ui.dsoDocumentPackage.label' = '5. Сформировать документы'
        'ribbon.ui.dsoDocumentPackageSplit.label' = '5. Сформировать документы'
        'ribbon.ui.dsoDocumentQuickMenu.label' = 'Быстрые команды документов'
        'ribbon.ui.mainExport.label' = 'Основной приказ ДСО'
        'ribbon.ui.riskOrder.label' = 'Приказ за риск'
        'ribbon.ui.raportDsoExport.label' = 'Рапорты ДСО'
        'ribbon.ui.raportRiskExport.label' = 'Рапорты за риск'
        'ribbon.ui.spravkaExport.label' = 'Справка ДСО'
        'ribbon.ui.attractionListExport.label' = 'Список привлечения'
        'ribbon.ui.dsoOpenFolder.label' = 'Открыть папку'
        'ribbon.ui.allowancesGroup.label' = 'Отдельные надбавки'
        'ribbon.ui.allowancesPrepareMenu.label' = 'Подготовить список'
        'ribbon.ui.allowancesExport.label' = 'Сформировать приказ'
        'ribbon.ui.dataGroup.label' = 'Данные и сервис'
        'ribbon.ui.dataReportsMenu.label' = 'Данные и отчёты'
        'ribbon.ui.dataChecksMenu.label' = 'Проверки'
        'ribbon.ui.dataServiceMenu.label' = 'Сервис'
        'ribbon.ui.systemGroup.label' = 'На испытании'
        'operator.preview.title' = 'Проверка переноса журнала в ДСО'
        'operator.preview.instruction' = 'Проверьте строки, пропустите отдельные ошибки или перейдите к строке журнала.'
        'operator.preview.columns' = 'Строка | Личный номер | ФИО | До | После | Дни | Действие | Результат | Причина'
        'operator.preview.source_row' = 'Строка журнала'
        'operator.preview.personal_number' = 'Личный номер'
        'operator.preview.name' = 'ФИО'
        'operator.preview.before' = 'До'
        'operator.preview.after' = 'После'
        'operator.preview.days' = 'Дни'
        'operator.preview.result' = 'Результат'
        'operator.preview.reason' = 'Причина'
        'operator.preview.rows' = 'строк'
        'operator.preview.period' = 'Период'
        'operator.preview.total' = 'Всего'
        'operator.preview.add' = 'добавить'
        'operator.preview.change' = 'изменить'
        'operator.preview.unchanged' = 'без изменений'
        'operator.preview.skip_count' = 'пропустить'
        'operator.preview.errors' = 'ошибки'
        'operator.preview.choose_row' = 'Выберите строку для просмотра деталей.'
        'operator.preview.go_to_error' = 'К ошибке'
        'operator.preview.skip' = 'Пропустить строку'
        'operator.preview.open_dso' = 'Открыть ДСО'
        'operator.preview.documents' = 'Документы'
        'operator.preview.close' = 'Закрыть'
        'operator.preview.transfer' = 'Перенести в ДСО'
        'operator.preview.filter_all' = 'Все'
        'operator.preview.filter_errors' = 'Только ошибки'
        'operator.preview.filter_changes' = 'Изменения'
        'operator.preview.filter_unchanged' = 'Без изменений'
        'operator.preview.search' = 'Поиск'
        'operator.preview.result_change_code' = 'Будет изменен'
        'operator.preview.result_no_change_code' = 'Без изменений'
        'operator.preview.ready' = 'Проверьте предложенные изменения.'
        'operator.preview.invalid' = 'Некоторые строки требуют внимания.'
        'operator.preview.failed' = 'Не удалось построить предпросмотр.'
        'operator.preview.no_error' = 'Строка с ошибкой не найдена.'
        'operator.preview.skip_failed' = 'Выбранную строку нельзя пропустить.'
        'operator.preview.transfer_blocked' = 'Перенос заблокирован. Исправьте ошибки и повторите проверку.'
        'operator.preview.transfer_done' = 'Перенос выполнен. Книга не сохранена автоматически.'
        'operator.preview.transfer_failed' = 'Перенос не выполнен. Проверьте результат и повторите попытку.'
        'operator.package.title' = 'Пакет документов по ДСО'
        'operator.package.instruction' = 'Выберите документы и папку для формирования.'
        'operator.package.scope' = 'Источник: лист ДСО | подходящих строк: '
        'operator.package.scope_error' = 'Источник: лист ДСО недоступен.'
        'operator.package.main' = 'Основной приказ ДСО'
        'operator.package.risk' = 'Приказ за риск'
        'operator.package.dso_reports' = 'Рапорты ДСО'
        'operator.package.risk_reports' = 'Рапорты за риск'
        'operator.package.certificate' = 'Справки ДСО'
        'operator.package.attraction_list' = 'Список привлечения'
        'operator.package.date_format' = 'Формат дат основного приказа'
        'operator.package.numeric' = 'Цифровые даты'
        'operator.package.words' = 'Месяцы словами'
        'operator.package.folder' = 'Папка вывода'
        'operator.package.browse' = 'Обзор'
        'operator.package.folder_picker' = 'Выберите папку вывода'
        'operator.package.run' = 'Сформировать выбранное'
        'operator.package.stop' = 'Остановить после текущего'
        'operator.package.retry' = 'Повторить ошибки'
        'operator.package.close' = 'Закрыть'
        'operator.package.ready' = 'Готово к запуску'
        'operator.package.summary' = 'Выберите документы и папку вывода.'
        'operator.package.running_short' = 'Формирование документов...'
        'operator.package.running' = 'Формирование: {route}...'
        'operator.package.stop_requested' = 'Остановка запрошена после текущего документа.'
        'operator.package.completed' = 'Завершено'
        'operator.package.cancelled' = 'Остановлено пользователем'
        'operator.package.partial' = 'Завершено с замечаниями'
        'operator.package.report_ok' = 'Готово'
        'operator.package.report_error' = 'Ошибка'
        'operator.package.report_stopped' = 'Остановлено'
        'operator.package.no_selection' = 'Выберите хотя бы один тип документа.'
        'operator.package.no_file' = 'После маршрута не найден новый или изменённый DOCX.'
        'operator.package.wrong_file' = 'Маршрут создал DOCX с неожиданным именем или типом.'
        'operator.package.no_last_folder' = 'Последняя успешная папка пакета ещё не определена. Папка по умолчанию: {folder}'
        'operator.package.open_folder' = 'Открыть папку последнего пакета'
        'operator.journal.remove_active_sheet' = 'Сначала активируйте лист журнала.'
        'operator.journal.remove_none' = 'Сначала выберите одну или несколько строк журнала.'
        'operator.journal.remove_prompt' = 'Удалить выбранных сотрудников из журнала?'
        'operator.journal.remove_journal_only' = 'Изменяется только журнал; строки ДСО не удаляются.'
        'operator.journal.remove_done' = 'Удалено из журнала: {count}'
        'operator.picker.title' = 'Выбор сотрудников из Штата'
        'operator.picker.instruction' = 'Отметьте сотрудников и добавьте их в текущий месяц журнала.'
        'operator.picker.search' = 'Поиск'
        'operator.picker.columns' = 'Личный номер | ФИО | Звание | Должность | Часть'
        'operator.picker.selected' = 'Выбрано: {count}'
        'operator.picker.add' = 'Добавить в журнал'
        'operator.picker.cancel' = 'Отмена'
        'operator.picker.no_match' = 'Подходящие сотрудники не найдены.'
        'operator.picker.no_selection' = 'Выберите хотя бы одного сотрудника.'
        'operator.add_list.title' = 'Добавление сотрудников по личным номерам'
        'operator.add_list.instruction' = 'Вставьте один или несколько личных номеров. Допустимы пробелы, запятые, точки с запятой, переносы строк и столбец из Excel.'
        'operator.add_list.hint' = 'Перед добавлением проверьте сводку. После изменения списка проверку нужно выполнить заново.'
        'operator.add_list.summary.title' = 'Предварительная проверка'
        'operator.add_list.summary.empty' = 'Вставьте личные номера и нажмите «Проверить список».'
        'operator.add_list.summary.stale' = 'Список изменился. Сначала проверьте его заново.'
        'operator.add_list.preview' = 'Проверить список'
        'operator.add_list.add' = 'Добавить в журнал'
        'operator.add_list.cancel' = 'Отмена'
        'operator.add_list.summary.period' = 'Период: {period}'
        'operator.add_list.summary.total' = 'Значений во вводе: {count}'
        'operator.add_list.summary.found' = 'Найдено в Штате: {count}'
        'operator.add_list.summary.addable' = 'Будет добавлено: {count}'
        'operator.add_list.summary.already' = 'Уже есть в журнале: {count}'
        'operator.add_list.summary.repeated' = 'Повторов во вводе: {count}'
        'operator.add_list.summary.unknown' = 'Не найдено в Штате: {count}'
        'operator.add_list.summary.ambiguous' = 'Неоднозначных совпадений: {count}'
        'operator.add_list.summary.full' = 'Нет свободной строки журнала: {count}'
        'operator.add_list.summary.capacity' = 'Свободных строк журнала: {count}'
        'operator.add_list.summary.details' = 'Подробности:'
        'operator.add_list.summary.ready' = 'Проверьте сводку и нажмите «Добавить в журнал».'
        'operator.add_list.summary.no_addable' = 'Добавлять нечего. Исправьте список или закройте форму.'
        'operator.package.unknown_route' = 'Неизвестный маршрут.'
        'operator.package.failed' = 'Пакет не выполнен: {error}'
        'operator.package.stopped_line' = 'ОСТАНОВЛЕНО | {route}'
        'operator.package.single_risk_done' = 'Приказ за риск сформирован.'
        'operator.package.single_reports_done' = 'Рапорты сформированы.'
        'operator.package.single_certificates_done' = 'Справки сформированы.'
        'operator.error.journal_open' = 'Не удалось открыть журнал: {error}'
        'operator.error.journal_fill' = 'Не удалось заполнить журнал: {error}'
        'operator.error.journal_cancel' = 'Не удалось отменить предпросмотр: {error}'
        'operator.error.dso_open' = 'Не удалось открыть ДСО: {error}'
        'operator.error.dso_import' = 'Не удалось импортировать Word: {error}'
        'operator.error.dso_check' = 'Не удалось проверить ДСО: {error}'
        'operator.error.package_open' = 'Не удалось открыть пакет документов: {error}'
        'operator.error.open_folder' = 'Не удалось открыть папку: {error}'
        'operator.word_import.title' = 'Предпросмотр импорта Word'
        'operator.word_import.preview' = 'Перед записью в ДСО найдены:'
        'operator.word_import.preview_summary' = 'Сотрудников: {employees}; периодов: {periods}'
        'operator.word_import.capacity_skipped' = 'Пропущено периодов из-за заполненной области ДСО: {count}'
        'operator.word_import.confirm' = 'Записать эти данные на лист ДСО?'
        'operator.word_import.cancelled' = 'Импорт отменён. Лист ДСО не изменён.'
        'common.error' = 'Ошибка'
        'common.export_error' = 'Ошибка экспорта: '
        'common.done' = 'Готово'
        'main.order.created' = 'Основной приказ сформирован: '
        'form.search_fio.label.search' = 'Поиск по листу «Штат» (ФИО, личный номер, звание)'
        'form.search_fio.label.results_columns' = 'Личный номер  |  ФИО  |  Звание  |  Должность  |  Часть'
        'form.search_fio.label.period_columns' = '№  |  Начало  |  Конец  |  Дней'
        'form.search_fio.label.ln_prefix' = 'Личный номер: '
        'form.search_fio.label.not_selected' = 'Военнослужащий не выбран'
        'form.search_fio.label.period_hint' = 'Выберите период слева для правки или удаления.'
        'form.search_fio.label.reason_optional' = 'Основание для листа ДСО (необязательно)'
        'form.search_fio.frame.person_card' = 'Карточка военнослужащего'
        'form.search_fio.frame.periods_manage' = 'Управление периодом (E:AZ, до 24 пар)'
        'form.search_fio.button.add_to_dso' = 'Добавить в ДСО'
        'form.search_fio.button.add_short' = 'Добавить'
        'form.search_fio.button.edit_short' = 'Изменить'
        'form.search_fio.button.delete_short' = 'Удалить'
        'form.search_fio.status.ready' = 'Введите ФИО или личный номер для поиска либо выберите период.'
        'form.search_fio.message.dates_required' = 'Заполните дату начала и дату окончания периода.'
        'form.search_fio.message.limit_24' = 'Достигнут лимит 24 периодов на листе ДСО (зона E:AZ).'
        'form.search_fio.message.confirm_delete' = 'Удалить выбранный период ({start} — {end}) из листа ДСО?'
        'form.search_fio.frame.periods_count' = 'Текущие периоды в ДСО ({count} из 24, всего {days} дн.)'
        'form.search_fio.status.reason_updated' = 'Основание обновлено на листе ДСО.'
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

function Apply-OperatorSurface([object]$Workbook) {
    $visible = @('ДСО', 'Выплаты_Без_Периодов', 'Штат', 'Настройки', 'Зачисление', $journalSheetName)
    $technical = @('PositionClassificationInput', 'PaymentRuleInput', 'LegalActInput', 'StaffLinkReview', 'PersonnelHistory', 'PersonnelEventInput', 'Employees', 'EmployeeCurrentState', 'PersonnelEvents', 'PersonnelStateSnapshots', 'PaymentAssignments', 'DocumentRegistry', 'LegalActs', 'PaymentRules', 'PaymentCaps', 'PositionClassification', 'StaffStateSyncLog', 'EnrollmentReferenceData', 'Localization', 'Справочник_ВУС_Экипаж', 'Справочник_Типы_Выплат', 'EnrollmentForm')
    foreach ($sheet in @($Workbook.Worksheets)) {
        $name = [string]$sheet.Name
        if ($visible -contains $name) { $sheet.Visible = -1 }
        elseif ($technical -contains $name) { $sheet.Visible = 0 }
    }
    foreach ($name in @('ЖурналДанные', 'EnrollmentForm')) {
        try { $Workbook.Worksheets.Item($name).Visible = 2 } catch {}
    }
    $prevAlerts = [bool]$Workbook.Application.DisplayAlerts
    $prevEvents = [bool]$Workbook.Application.EnableEvents
    $Workbook.Application.DisplayAlerts = $false
    $Workbook.Application.EnableEvents = $false
    try {
        foreach ($obsoleteName in @('Обновления', 'Мастер_Зачисления')) {
            $obsoleteSheet = $null
            try { $obsoleteSheet = $Workbook.Worksheets.Item($obsoleteName) } catch {}
            if ($null -ne $obsoleteSheet) {
                $obsoleteSheet.Visible = -1
                [void]$obsoleteSheet.Delete()
            }
            $stillThere = $null
            try { $stillThere = $Workbook.Worksheets.Item($obsoleteName) } catch {}
            if ($null -ne $stillThere) { throw "Failed to delete obsolete sheet: $obsoleteName" }
        }
    } finally {
        $Workbook.Application.DisplayAlerts = $prevAlerts
        $Workbook.Application.EnableEvents = $prevEvents
    }
    try {
        $journal = $Workbook.Worksheets.Item($journalSheetName)
        $journal.Rows('305:805').Hidden = $true
        foreach ($shapeName in @('ajAddEmployees', 'ajPreview', 'ajConfirm', 'ajCancel')) {
            try { $journal.Shapes.Item($shapeName).Delete() } catch {}
        }
    } catch {}
    try {
        # Ensure all 24 DSO period header pairs (E1:AZ1) are intact, including Начало12/Конец12..Начало24/Конец24
        $dso = $Workbook.Worksheets.Item('ДСО')
        $templateHeader = $dso.Cells.Item(1, 5)
        for ($i = 1; $i -le 24; $i++) {
            $startCol = 3 + (2 * $i)
            $endCol = $startCol + 1
            $dso.Cells.Item(1, $startCol).Value2 = "Начало$i"
            $dso.Cells.Item(1, $endCol).Value2 = "Конец$i"
            if ($startCol -ge 27) {
                $templateHeader.Copy() | Out-Null
                $dso.Cells.Item(1, $startCol).PasteSpecial(-4122) | Out-Null # xlPasteFormats
                $dso.Cells.Item(1, $endCol).PasteSpecial(-4122) | Out-Null
                $Workbook.Application.CutCopyMode = $false
            }
        }
        $dso.Columns.Item(52).ColumnWidth = 11.5
    } catch {}
    try {
        # Trim bloated empty trailing columns past BH (60) on ДСО when completely blank
        $dso = $Workbook.Worksheets.Item('ДСО')
        $ur = $dso.UsedRange
        $lastUsedCol = [int]($ur.Column + $ur.Columns.Count - 1)
        if ($lastUsedCol -gt 60) {
            $trailing = $dso.Range($dso.Cells(1, 61), $dso.Cells($ur.Row + $ur.Rows.Count - 1, $lastUsedCol))
            $nonEmpty = [double]$Workbook.Application.WorksheetFunction.CountA($trailing)
            if ($nonEmpty -eq 0) {
                $trailing.Delete() | Out-Null
            }
        }
    } catch {}
}

function Set-RibbonXmlInWorkbook([string]$WorkbookFilePath, [string]$XmlFilePath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $tempDirectory = Join-Path ([IO.Path]::GetTempPath()) ('CreateOrderOperatorRibbon-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tempDirectory -Force | Out-Null
    try {
        $zipPath = Join-Path $tempDirectory 'book.zip'
        Copy-Item -LiteralPath $WorkbookFilePath -Destination $zipPath -Force
        $unpack = Join-Path $tempDirectory 'unpack'
        Expand-Archive -LiteralPath $zipPath -DestinationPath $unpack -Force
        $customUi = Join-Path $unpack 'customUI'
        New-Item -ItemType Directory -Path $customUi -Force | Out-Null
        Copy-Item -LiteralPath $XmlFilePath -Destination (Join-Path $customUi 'customUI14.xml') -Force

        $contentTypesPath = Join-Path $unpack '[Content_Types].xml'
        [xml]$contentTypes = Get-Content -LiteralPath $contentTypesPath -Raw -Encoding UTF8
        $contentTypesNs = New-Object System.Xml.XmlNamespaceManager($contentTypes.NameTable)
        $contentTypesNs.AddNamespace('ct', 'http://schemas.openxmlformats.org/package/2006/content-types')
        $customUiContentType = $contentTypes.SelectSingleNode("//ct:Override[@PartName='/customUI/customUI14.xml']", $contentTypesNs)
        if ($null -eq $customUiContentType) {
            $contentTypeOverride = $contentTypes.CreateElement('Override', 'http://schemas.openxmlformats.org/package/2006/content-types')
            $contentTypeOverride.SetAttribute('PartName', '/customUI/customUI14.xml')
            # RibbonX customUI parts are ordinary XML parts in Excel workbooks.
            # The special vendor content type makes Excel silently ignore the UI.
            $contentTypeOverride.SetAttribute('ContentType', 'application/xml')
            [void]$contentTypes.DocumentElement.AppendChild($contentTypeOverride)
            $contentTypes.Save($contentTypesPath)
        } elseif ([string]$customUiContentType.ContentType -ne 'application/xml') {
            # Normalize an earlier/bad import instead of leaving a conflicting
            # content type that prevents Excel from loading the Ribbon part.
            $customUiContentType.SetAttribute('ContentType', 'application/xml')
            $contentTypes.Save($contentTypesPath)
        }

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
        if (Test-Path -LiteralPath $tempDirectory) { Remove-Item -LiteralPath $tempDirectory -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

function Assert-RibbonEqualsSource([string]$WorkbookFilePath, [string]$XmlFilePath) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::OpenRead($WorkbookFilePath)
    try {
        $entry = $archive.GetEntry('customUI/customUI14.xml')
        if ($null -eq $entry) { throw 'Workbook has no customUI14.xml.' }
        $reader = [IO.StreamReader]::new($entry.Open(), [Text.Encoding]::UTF8)
        try { $actual = $reader.ReadToEnd() } finally { $reader.Dispose() }

        $contentTypesEntry = $archive.GetEntry('[Content_Types].xml')
        if ($null -eq $contentTypesEntry) { throw 'Workbook has no [Content_Types].xml.' }
        $contentTypesReader = [IO.StreamReader]::new($contentTypesEntry.Open(), [Text.Encoding]::UTF8)
        try { $contentTypesText = $contentTypesReader.ReadToEnd() } finally { $contentTypesReader.Dispose() }
        [xml]$contentTypes = $contentTypesText
        $contentTypesNs = New-Object System.Xml.XmlNamespaceManager($contentTypes.NameTable)
        $contentTypesNs.AddNamespace('ct', 'http://schemas.openxmlformats.org/package/2006/content-types')
        $customUiContentType = $contentTypes.SelectSingleNode("//ct:Override[@PartName='/customUI/customUI14.xml']", $contentTypesNs)
        if ($null -ne $customUiContentType) {
            if ([string]$customUiContentType.ContentType -ne 'application/xml') {
                throw 'Workbook customUI14 override content-type must be application/xml.'
            }
        } else {
            $defaultXmlContentType = $contentTypes.SelectSingleNode("//ct:Default[@Extension='xml']", $contentTypesNs)
            if ($null -eq $defaultXmlContentType -or [string]$defaultXmlContentType.ContentType -ne 'application/xml') {
                throw 'Workbook customUI14 content-type must be application/xml (Override or Default xml).'
            }
        }

        $relsEntry = $archive.GetEntry('_rels/.rels')
        if ($null -eq $relsEntry) { throw 'Workbook has no package relationships.' }
        $relsReader = [IO.StreamReader]::new($relsEntry.Open(), [Text.Encoding]::UTF8)
        try { $relsText = $relsReader.ReadToEnd() } finally { $relsReader.Dispose() }
        [xml]$rels = $relsText
        $relsNs = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
        $relsNs.AddNamespace('r', 'http://schemas.openxmlformats.org/package/2006/relationships')
        $customUiRelationship = $rels.SelectSingleNode("//r:Relationship[@Target='customUI/customUI14.xml' and @Type='http://schemas.microsoft.com/office/2007/relationships/ui/extensibility']", $relsNs)
        if ($null -eq $customUiRelationship) { throw 'Workbook is missing the customUI14 package relationship.' }
    } finally { $archive.Dispose() }
    $expected = [IO.File]::ReadAllText($XmlFilePath, [Text.Encoding]::UTF8)
    if ($actual.Trim() -ne $expected.Trim()) { throw 'Embedded Ribbon XML does not match resources/customUI14.xml.' }
    [xml]$xml = $actual
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace('ui', 'http://schemas.microsoft.com/office/2009/07/customui')
    $groups = @($xml.SelectNodes('//ui:tab[@id="customTab"]/ui:group', $ns))
    $expectedGroupIds = @('journalGroup', 'dsoPreparationGroup', 'dsoDocumentsGroup', 'allowancesGroup', 'dataGroup', 'systemGroup')
    $actualGroupIds = @($groups | ForEach-Object { [string]$_.id })
    if (($actualGroupIds -join '|') -ne ($expectedGroupIds -join '|')) { throw 'Operator Ribbon group order is incorrect.' }
    if ($actual -match 'importWordRaport|attractionJournalMenu') { throw 'Obsolete duplicate Word/journal Ribbon node remains.' }
}

function Install-IntoWorkbook([string]$TargetPath) {
    $excel = $null
    $book = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.AutomationSecurity = 1
        $book = $excel.Workbooks.Open($TargetPath, 0, $false)
        foreach ($name in @('ModuleLocalization', 'mdlHelper', 'mdlDataValidation', 'mdlFRPExport', 'mdlRibbonHandlers', 'mdlWordImport', 'mdlAttractionJournal', 'mdlAttractionJournalRibbon', 'mdlOperatorWorkflowV2', 'mdlMainExport', 'mdlRiskExport', 'mdlRaportExport', 'mdlSpravkaExport')) {
            Import-CodeModuleText $book $name (Join-Path $resolvedSource ($name + '.bas'))
        }
        Import-UserForm $book 'frmAttractionTransferPreview' (Join-Path $resolvedSource 'frmAttractionTransferPreview.frm')
        Import-UserForm $book 'frmDsoDocumentPackage' (Join-Path $resolvedSource 'frmDsoDocumentPackage.frm')
        Import-UserForm $book 'frmAttractionJournalStaffPicker' (Join-Path $resolvedSource 'frmAttractionJournalStaffPicker.frm')
        Import-UserForm $book 'frmAttractionJournalNumberList' (Join-Path $resolvedSource 'frmAttractionJournalNumberList.frm')
        foreach ($activeFormName in @('frmAbout', 'frmLicenseActions', 'frmSelectEmployee', 'frmSearchFIO', 'frmDataIntegrityCenter', 'frmPersonnelHistoryCenter', 'frmGroupedPersonnelOrderWizard', 'frmEnrollmentWizardV2', 'frmPersonnelActionWizardV2')) {
            $activeFormPath = Join-Path $resolvedSource ($activeFormName + '.frm')
            if (Test-Path -LiteralPath $activeFormPath -PathType Leaf) {
                Import-UserForm $book $activeFormName $activeFormPath
            }
        }
        [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.EnsureAttractionJournalInfrastructure")
        $journal = $book.Worksheets.Item($journalSheetName)
        $journal.Visible = -1
        $journal.Activate()
        [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.RefreshAttractionJournalLayout")
        [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.MigrateAttractionJournalTotalsToMacros")
        Import-DocumentModuleText $book ([string]$journal.CodeName) $journalCodeModulePath
        Import-DocumentModuleText $book ([string]$book.CodeName) $workbookCodeModulePath
        Set-WorkbookLocalization $book
        Apply-OperatorSurface $book
        $probe = [string]$excel.Run("'$($book.Name)'!mdlAttractionJournal.BuildAttractionJournalTransferPreviewStatus")
        if ($probe -notmatch '^(OK|INVALID|FAIL)\|') { throw "Journal preview probe returned an unexpected status: $probe" }
        [void]$excel.Run("'$($book.Name)'!mdlAttractionJournal.CancelAttractionJournalTransfer")
        $excel.Calculation = -4105 # xlCalculationAutomatic so the workbook is never saved in Manual mode
        if ($book.VBProject.VBComponents.Item('frmAttractionTransferPreview').Type -ne 3) { throw 'Preview form was not imported as a UserForm.' }
        if ($book.VBProject.VBComponents.Item('frmDsoDocumentPackage').Type -ne 3) { throw 'Package form was not imported as a UserForm.' }
        if ($book.VBProject.VBComponents.Item('frmAttractionJournalStaffPicker').Type -ne 3) { throw 'Staff picker form was not imported as a UserForm.' }
        if ($book.VBProject.VBComponents.Item('frmAttractionJournalNumberList').Type -ne 3) { throw 'Number-list form was not imported as a UserForm.' }
        [void]$book.Save()
        $book.Close($false); $book = $null
        $excel.Quit(); $excel = $null
        return $probe
    } finally {
        if ($null -ne $book) { try { $book.Close($false) } catch {} }
        if ($null -ne $excel) { try { $excel.Quit() } catch {} }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

$journalCodeModulePath = Join-Path $resolvedWorkbookModules 'Лист30 (Журнал привлечения).bas'
$workbookCodeModulePath = Join-Path $resolvedWorkbookModules 'ЭтаКнига.bas'
$required = @(
    (Join-Path $resolvedSource 'ModuleLocalization.bas'),
    (Join-Path $resolvedSource 'mdlHelper.bas'),
    (Join-Path $resolvedSource 'mdlDataValidation.bas'),
    (Join-Path $resolvedSource 'mdlFRPExport.bas'),
    (Join-Path $resolvedSource 'mdlRibbonHandlers.bas'),
    (Join-Path $resolvedSource 'mdlWordImport.bas'),
    (Join-Path $resolvedSource 'mdlAttractionJournal.bas'),
    (Join-Path $resolvedSource 'mdlAttractionJournalRibbon.bas'),
    (Join-Path $resolvedSource 'mdlOperatorWorkflowV2.bas'),
    (Join-Path $resolvedSource 'mdlMainExport.bas'),
    (Join-Path $resolvedSource 'mdlRiskExport.bas'),
    (Join-Path $resolvedSource 'mdlRaportExport.bas'),
    (Join-Path $resolvedSource 'mdlSpravkaExport.bas'),
    (Join-Path $resolvedSource 'frmAttractionTransferPreview.frm'),
    (Join-Path $resolvedSource 'frmAttractionTransferPreview.frx'),
    (Join-Path $resolvedSource 'frmDsoDocumentPackage.frm'),
    (Join-Path $resolvedSource 'frmDsoDocumentPackage.frx'),
    (Join-Path $resolvedSource 'frmAttractionJournalStaffPicker.frm'),
    (Join-Path $resolvedSource 'frmAttractionJournalStaffPicker.frx'),
    (Join-Path $resolvedSource 'frmAttractionJournalNumberList.frm'),
    (Join-Path $resolvedSource 'frmAttractionJournalNumberList.frx'),
    $journalCodeModulePath,
    $workbookCodeModulePath,
    $resolvedRibbon
)
foreach ($path in $required) { if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw "Missing operator workflow source: $path" } }
if (Get-Process EXCEL, WINWORD -ErrorAction SilentlyContinue) { throw 'Excel or Word is running. Close Office before the operator workflow import.' }

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$stagingDirectory = Join-Path ([IO.Path]::GetTempPath()) "CreateOrder-operator-workflow-install-$stamp"
$backupDirectory = Join-Path $projectRoot "CreateOrderBackups\operator-workflow-v2-$stamp"
New-Item -ItemType Directory -Path $stagingDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $backupDirectory -Force | Out-Null
$stagingWorkbook = Join-Path $stagingDirectory 'CreateOrder.operator-workflow-probe.xlsm'
$backupWorkbook = Join-Path $backupDirectory 'CreateOrder.before-operator-workflow-v2.xlsm'
Copy-Item -LiteralPath $resolvedWorkbook -Destination $stagingWorkbook -Force
$stagingProbe = Install-IntoWorkbook $stagingWorkbook
Set-RibbonXmlInWorkbook $stagingWorkbook $resolvedRibbon
Assert-RibbonEqualsSource $stagingWorkbook $resolvedRibbon

Copy-Item -LiteralPath $resolvedWorkbook -Destination $backupWorkbook -Force
$workingProbe = Install-IntoWorkbook $resolvedWorkbook
Set-RibbonXmlInWorkbook $resolvedWorkbook $resolvedRibbon
Assert-RibbonEqualsSource $resolvedWorkbook $resolvedRibbon

$hash = (Get-FileHash -LiteralPath $resolvedWorkbook -Algorithm SHA256).Hash
Write-Output "OPERATOR_WORKFLOW_V2_INSTALL_OK|backup=$backupWorkbook|staging=$stagingWorkbook|stagingProbe=$stagingProbe|workingProbe=$workingProbe|workbookSha256=$hash"
