# Спецификация и план: Stage B — улучшение интерфейса, читаемости и подсказок (CreateOrder)

**Дата:** 28.11.2026  
**Статус:** реализовано и проверено (Wave 1 и Wave 2 завершены 28.11.2026)  
**Ветка:** `feature/stage-b-ui-improvements`

## Цель

Повысить визуальную согласованность, читаемость и удобство работы оператора в ключевых пользовательских формах и на вкладке Ribbon «СВО Макросы», не нарушая существующую бизнес-логику, контракты машинной валидации и правила designer-архитектуры MSForms.

## Границы и инварианты

1. **Без runtime-позиционирования и `Controls.Add(`**: во всех формах (`*.frm`) запрещены `Controls.Add(` и присваивания `.Left =`, `.Top =`, `.Width =`, `.Height =` в VBA-коде. Вся геометрия, шрифты и цвета задаются на уровне design-time через Excel Designer COM и фиксируются в `.frm`, `.frx` и `.layout.csv`.
2. **Обратная совместимость тестов и обработчиков**:
   - Сохраняются все существующие имена контролов, обязательные публичные/event-процедуры и лог-маркеры.
   - Машинные контракты отчётов `mdlAttractionPeriodsWordExport` (`BuildAttractionListPreview`, `ValidateAttractionList`, `ExportAttractionList*`), `mdlGroupedPersonnelOrderExport` (`BuildGroupedPersonnelOrderReport`, `ValidateGroupedPersonnelOrder`, `ExportGroupedPersonnelOrder`) и `mdlPersonnelHistoryCenter` (`BuildPersonnelHistoryCenterReport`, `GetPersonnelHistoryDocumentPath`, и др.) остаются без изменений.
3. **Кодировка и переводы строк**:
   - Все `.bas` и `.frm` файлы: строго Windows-1251 (`cp1251`) + `CRLF`, с `Option Explicit` и без незакрытых `On Error Resume Next`.
   - В `ModuleLocalization.bas` все новые локализационные строки добавляются через `AddSafe "<key>", "<decimal codepoints>"` без не-ASCII литералов.
   - `resources/customUI14.xml` — UTF-8 без изменения порядка элементов, существующих `id`, `onAction`, `getLabel`, `imageMso` и `size`.
4. **Безопасность книги**: при правке исходников Excel/рабочая книга `CreateOrder.xlsm` не открывается; безопасный импорт и синхронизация выполняются отдельным скриптом с резервной копией и строгой очисткой owned Excel PID.

---

## 1. Визуальная система Stage B (MSForms Design System)

### Типографика
- **Основной шрифт:** `Segoe UI` для заголовков, подписей, полей ввода, списков и кнопок.

### Цветовая палитра (RGB и OLE BGR long для Excel Designer COM)

| Назначение | RGB | OLE BGR (`r + g*256 + b*65536`) | Применение |
|---|---|---|---|
| Фон формы (Slate) | `RGB(244, 246, 249)` | `16381684` | Фон UserForm и рамок-контейнеров |
| Поверхность (White) | `RGB(255, 255, 255)` | `16777215` | Карточки, поля ввода, `ListBox`, многострочные детали |
| Основная кнопка (Primary Navy) | `RGB(31, 95, 168)` | `11034399` | Главные действия (`btnScan`, `btnSearch`, `btnExport`, `btnSaveCardDynamic`, `btnExportPackageDynamic` и т.п.), `ForeColor = 16777215` |
| Вторичная кнопка (Secondary Neutral) | `RGB(226, 232, 240)` | `15788258` | Второстепенные и отменяющие действия (`btnClose`, `btnClearSelection`, `btnPreview` и т.п.), `ForeColor = 3877150` |
| Основной текст | `RGB(30, 41, 59)` | `3877150` | Заголовки, метки, значения полей |
| Приглушённый текст | `RGB(100, 116, 139)` | `9139300` | Пояснения, подсказки (`lblDescription`, `lblReadOnly`, `*_hint`) |
| Статус: Успех (Success) | `RGB(21, 128, 61)` | `4030485` | Подтверждённые/корректные состояния |
| Статус: Предупреждение (Warning) | `RGB(180, 83, 9)` | `611252` | Предупреждения и состояния, требующие внимания |
| Статус: Ошибка (Error) | `RGB(185, 28, 28)` | `1842361` | Критические ошибки и блокировки |

---

## 2. Модернизация форм (Master-Detail и полировка)

### 2.1. `frmDataIntegrityCenter` (Master-Detail список находок)
- **Сохраняется:** все 11 исходных контролов (`lblTitle`, `lblDescription`, `lblSeverity`, `cboSeverity`, `lblCategory`, `cboCategory`, `lblSummary`, `txtFindings` с `Locked=True`, `MultiLine=True`, `ScrollBars=3`, `lblReadOnly`, `btnScan`, `btnClose`) и обязательные процедуры (`btnScan_Click`, `cboSeverity_Change`, `cboCategory_Change`, `btnClose_Click`, метка `Read-only`).
- **Добавляется:**
  - `lblColumnsHeader` (`Label`) — заголовок колонок по ключу `integrity.form.columns_header`.
  - `lstFindings` (`ListBox`, 5 колонок: `Уровень | Категория | Запись | Описание | Рекомендация`).
- **Поведение:** выбор строки в `lstFindings` выводит подробное описание и рекомендацию в `txtFindings` (по умолчанию отображается подсказка `integrity.form.detail_hint`).

### 2.2. `frmPersonnelHistoryCenter` (Master-Detail лента событий)
- **Сохраняется:** все 16 исходных контролов (`lblTitle`..`btnClose`, включая `txtTimeline` с `Locked=True`, `MultiLine=True`, `ScrollBars=3`, `txtEventID`, `txtDocumentID`, `txtEmployeeQuery`) и обработчики (`btnSearch_Click`, `btnOpenDocument_Click`, `btnRepeatExport_Click`, `btnPrepareCorrection_Click`).
- **Добавляется:**
  - `lblTimelineHeader` (`Label`) — заголовок колонок по ключу `history.center.columns_header`.
  - `lstTimeline` (`ListBox`, 5 колонок: `Раздел | Дата | Тип / Код | Детали | ID`), заполняемый из read-only функции `mdlPersonnelHistoryCenter.GetPersonnelHistoryRows` (с использованием `DocumentEventLinks`, без дублей групповых приказов).
- **Поведение:**
  - Клик по строке `lstTimeline` автоматически подставляет `txtEventID` / `txtDocumentID` и отображает полную карточку события/документа в `txtTimeline`.
  - Двойной клик по строке документа вызывает `btnOpenDocument_Click`.
  - Нажатие `Enter` в `txtEmployeeQuery` вызывает `btnSearch_Click`.

### 2.3. `frmGroupedPersonnelOrderWizard` (интерактивный выбор событий)
- **Сохраняется:** все 10 исходных контролов (`lblTitle`..`btnClose`, `txtEventIDs`, `txtReport` с `Locked=True`, `MultiLine=True`, `ScrollBars=3`).
- **Добавляется:**
  - `lblEventsList` (`Label`) — подпись по ключу `personnel.grouped.events_list`.
  - `lstEvents` (`ListBox`, `MultiSelect = 1 fmMultiSelectMulti`, `ListStyle = 1 fmListStyleOption`, 5 колонок: `ФИО | Действие | Дата | Статус | EventID`), заполняемый из `mdlGroupedPersonnelOrderExport.ListSelectableGroupedEvents`.
  - `btnSelectAll` (`personnel.grouped.select_all`) и `btnClearSelection` (`personnel.grouped.clear_selection`).
- **Поведение:** изменение выделения в `lstEvents` и кнопки массового выбора синхронизируют `txtEventIDs`; предпросмотр и экспорт отображают человекочитаемый текст в `txtReport` через `mdlGroupedPersonnelOrderExport.FormatGroupedOrderReportForUi(...)`.

### 2.4. `frmPersonnelActionWizardV2` (интерактивный выбор совпадений поиска)
- **Сохраняется:** все 80 исходных контролов (`fraWizard`, `fraActionMenu`, `mpAction`, `pgTransfer`, `pgExclusion`, `pgPreview`, `txt_search`, `txt_search_results`, `txt_employee_id`, кнопки и меню) и все процедуры/лог-маркеры предпросмотра (`PrepareConfirmationPreview`, `ConfirmConfirmationPreview`, `CancelConfirmationPreview`, `confirmation-opened`, `confirmation-cancelled`, `confirmation-confirmed`).
- **Добавляется:** `lbl_search_matches_hint` (`Label`, `personnel.wizard.matches_hint`) и `lst_search_matches` (`ListBox`, 4 колонки: `ФИО | Личный № | Табельный № | EmployeeID`) в `fraWizard` под `txt_search_results`.
- **Геометрия:** контролы внутри `fraWizard` с `Top >= 80` (`lbl_section_order` и ниже) сдвигаются вниз на `+56 pt`; высота `fraWizard` и формы увеличивается на `+56 pt` (0 перекрытий).
- **Поведение:** `WithEvents mSearchMatchesList As MSForms.ListBox`; при результатах поиска список заполняется совпадениями; клик или нажатие `Enter` на строке подставляет `txt_employee_id` и вызывает `LoadPersonnelWizardCurrentState` + `LoadValues`.

### 2.5. `frmEnrollmentWizardV2` (типографика, выравнивание кнопок, подсказки форматов)
- **Сохраняется:** все 300 контролов, 7 страниц (`pgEmployee`..`pgPreview`) и все проверки `Test-EnrollmentWizardV2Designer.ps1` (`InsideWidth >= 850`, `InsideHeight >= 680`).
- **Улучшения:**
  - Единая типографика `Segoe UI` и палитра Stage B.
  - Выравнивание нижней панели кнопок (`btnClose.Height` приведена с `24` к `28`, унифицированы цвета `btnSaveCardDynamic`, `btnExportPackageDynamic`, `btnCheckDynamic`, `btnClose`).
  - В `ApplyDesignerLocalization` добавлены подсказки форматов `ControlTipText` (`enrollment.tip.date`, `enrollment.tip.inn`, `enrollment.tip.snils`, `enrollment.tip.passport_series`, `enrollment.tip.passport_number`, `enrollment.tip.passport_code`) для полей `txtBirthDate`, `txtInn`, `txtSnils`, `txtPassportSeries`, `txtPassportNumber`, `txtPassportCode`.

---

## 3. Подсказки Ribbon и локализация

- В `resources/customUI14.xml` для всех 50 кнопок и меню, не имевших всплывающих подсказок, добавлены атрибуты `getScreentip="GetRibbonScreentip" getSupertip="GetRibbonSupertip"` (4 элемента — `attractionListExport`, `importWordRaport`, `validateZP12`, `smartValidate` — уже содержали их).
- Все существующие `id`, `onAction`, `getLabel`, `imageMso`, `size` и порядок элементов сохранены без изменений.
- В `CreateOrder.xlsm.modules/ModuleLocalization.bas` через `AddSafe` добавлены русские `ribbon.ui.<id>.screentip` и `ribbon.ui.<id>.supertip` для всех 50 элементов и 14 ключей интерфейса (`integrity.form.*`, `history.center.*`, `personnel.grouped.*`, `personnel.wizard.matches_hint`, `enrollment.tip.*`).

---

## 4. Человекочитаемое форматирование ошибок

- В `CreateOrder.xlsm.modules/mdlAttractionPeriodsWordExport.bas` добавлена приватная функция `FormatAttractionErrorsForUser`, используемая **только** в ветке `Failed:` процедуры `OpenAttractionListWizard`.
- Машинные строки вида `ERROR|field=...|message=...` (и `WARNING|...`) преобразуются в понятный маркированный список на русском языке с контекстом (`личный №`, `строка`, `столбец`, `пара периодов`) и ограничением числа выводимых пунктов в `MsgBox`.
- Функции `BuildAttractionListPreview`, `ValidateAttractionList`, `ExportAttractionList*` не изменяют формат вывода.

---

## 5. Критерии верификации

1. **Ribbon и XML:** `resources/customUI14.xml` проходит проверку well-formed XML и `powershell -ExecutionPolicy Bypass -File tools/Test-RibbonClarity.ps1` (`RIBBON_CLARITY_OK|groups=5|ids=69|actions=44|primaryAttraction=first`).
2. **Кодировка и синтаксис VBA:** все изменённые `.bas` и `.frm` декодируются в `cp1251`, используют только `CRLF`, содержат `Option Explicit`, не имеют не-ASCII литералов внутри `AddSafe`, не содержат `Controls.Add(` и runtime-присваиваний геометрии.
3. **PowerShell-скрипты:** все новые/обновлённые `.ps1` сохранены с UTF-8 BOM и проходят разбор `[System.Management.Automation.Language.Parser]::ParseFile` с 0 ошибками.
4. **Безопасное внедрение и живые COM-тесты (Wave 2):**
   - `tools/Upgrade-StageBUiFormsSafe.ps1` создаёт резервную копию книги, обновляет `customUI14.xml`, `Localization`, модули и формы через Excel Designer COM, экспортирует `.frm`/`.frx`/`.layout.csv` и корректно освобождает COM/Excel PID.
   - `tools/Test-StageBUiSafe.ps1` подтверждает 0 пересечений соседних контролов во всех `.layout.csv`, наличие `Segoe UI`, интерактивную работу новых `ListBox`-контролов (`lstFindings`, `lstTimeline`, `lstEvents`, `lst_search_matches`), `frmEnrollmentWizardV2.btnClose.Height == 28` и непустые русские `GetRibbonScreentip` / `GetRibbonSupertip`.
   - Существующие регрессионные тесты (`Test-DataIntegrityCenterDesigner.ps1`, `Test-PersonnelHistoryCenterDesigner.ps1`, `Test-PersonnelActionWizardV2Designer.ps1`, `Test-EnrollmentWizardV2Designer.ps1`, `Test-GroupedPersonnelOrderSafe.ps1`, `Test-AttractionPeriodsWord*`) проходят без регрессий.

---

## 6. Результаты внедрения и проверок (Wave 2, 28.11.2026)

- **Исправления Wave 2:**
  - `tools/Upgrade-StageBUiFormsSafe.ps1`: исправлены `Sync-LocalizationWorksheet` (`NumberFormat = '@'` до `.Value2` для строк с `=`), `Set-ControlTypography` (запись `.FontName`, `.FontSize`, `.FontBold` напрямую на MSForms-контролы), `Upgrade-PersonnelActionWizardV2Form` (`[convert]::ToSingle()`/`[float]()` для высоты, удаление невалидного `Set-Rect` `1x1` для скрытого `txt_employee_id`, порядок COM-освобождения кнопок до `Apply-StageBContainerTheme`), дедупликация в `Export-BaselineFormLayoutCsv` и вызов `WriteValues` перед `LoadPersonnelWizardCurrentState()` в `SelectSearchMatchAt`.
  - `CreateOrder.xlsm.modules/frmPersonnelActionWizardV2.frm`: добавлен `WriteValues` перед `LoadPersonnelWizardCurrentState()` в `FindAndLoadEmployee` и `SelectSearchMatchAt`.
  - `tools/Test-StageBUiSafe.ps1` и `tools/Test-*Designer.ps1` (`DataIntegrityCenter`, `PersonnelHistoryCenter`, `PersonnelActionWizardV2`): проверка шрифта переведена на `.FontName -eq 'Segoe UI'`.
- **Резервные копии перед импортом:**
  - Финальная: `CreateOrderBackups/stage-b-ui-upgrade-20261128-150215/CreateOrder.before-stageb-ui.xlsm` (предварительные снимки Wave 2: `20261128-134213`, `20261128-145311`).
- **SHA-256 `CreateOrder.xlsm`:** `6E994D4C49CCC06D28FE654640759C01553CFDCFD5635939ED960D041F3B36AD`.
- **Результаты проверок (после финального импорта):**
  - `tools/Upgrade-StageBUiFormsSafe.ps1`: exit 0 (`STAGE_B_UI_UPGRADE_OK|locKeys=935`).
  - `tools/Test-StageBUiSafe.ps1`: exit 0 (`STAGE_B_UI_TEST_OK|csvFiles=6;visibleControls=423|STAGE_B_PROBE_OK|tips=10`).
  - `tools/Test-RibbonClarity.ps1`: exit 0 (`RIBBON_CLARITY_OK|groups=5|ids=69|actions=44|primaryAttraction=first`).
  - `tools/Test-ComCompileAndLegacyExportsSafe.ps1`: exit 0 (`VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0`, `COM_DEEP_VERIFY_ALL_OK`).
  - `tools/Test-BugfixRemediationSafe.ps1`: exit 0 (`BUGFIX_REMEDIATION_OK|OK|zvanie=Рядовому|periods=1|unique_ids=30`).
  - `tools/Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual`: exit 0 (`source-book-sync = PASS`, `full-acceptance = PASS`, 25/25 автопроверок `PASS`, `manual-owner-gate = WARN` из-за `-SkipManual`). Отчёт: `Trash/release-gate-20261128-150448/report.md` (`report.json`).
