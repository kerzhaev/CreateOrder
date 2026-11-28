# Исправление 7 дефектов целостности, кириллицы, границ ДСО, COM-очистки и ID (28.11.2026)

Дата: 28.11.2026  
Статус: Реализовано, внедрено в `CreateOrder.xlsm` и проверено (Wave 1 + Wave 2 завершены; `Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` = `exit 0`).

## Цель

Устранить 7 подтверждённых дефектов в модулях и формах книги `CreateOrder.xlsm` без регрессий в существующих кадровых и расчётных сценариях, соблюдая правила проекта (`Windows-1251` и `CRLF` для `.bas`/`.frm`, запрет ручной правки `.frx`, неизменность `modActivation.GetPublicExpiryDate`, безопасность disposable-проверок).

---

## Перечень исправлений

### 1. `mdlHelper.bas` и `frmAbout.frm` — восстановление кириллицы, лимит столбца 52 (`AZ`) в `ДСО` и закрытие `On Error Resume Next`
- **Проблема:** в `mdlHelper.bas` и `frmAbout.frm` часть кириллических строк повреждена (`???` / UTF-8 mojibake). `hasCriticalErrors()` ищет лист `Sheets("???")` вместо `GetDsoWorksheet()`, не ограничивает `lastCol` столбцом 52 (`AZ`) и не сбрасывает `On Error Resume Next`. `CollectAllPersonPeriods` не ограничивает `lastCol` столбцом 52 и не проверяет границу пары `j + 1 <= lastCol`. В `mdlHelper.bas` присутствуют незакрытые `On Error Resume Next`.
- **Исправление:**
  - В `mdlHelper.bas` точечно восстановить кириллицу (опираясь на неповреждённый коммит `340f70c`) в процедурах `GetSettingCutBattalion`, `SetupSettingsSheet`, `SaveWordDocumentSafe`, `FormatPeriodsForWord`, `hasCriticalErrors`, `SklonitDolzhnost`, `CutUnitTail`, `SplitRoleAndBody`, `SklonitVoennayaDolzhnost`, `GetDolzhnostImenitelny`, `SklonitZvanie`, `GetZvanieSkrasheno`, сохранив все функции `HEAD` (`Ru`, `DeclineSurnameByCase`, `StaffHeader*`, `StaffKey*`, `GetDsoWorksheet`, `GetStaffWorksheet`, `FillStaffDictionaryFromRow` и др.).
  - В `hasCriticalErrors()` использовать `GetDsoWorksheet()`, ограничить `lastCol` константой `DSO_LAST_PERIOD_COLUMN = 52` и закрыть `On Error GoTo 0` перед выходом.
  - В `CollectAllPersonPeriods` ограничить `lastCol` до `52` и добавить проверку `If j + 1 <= lastCol`.
  - Закрыть все незакрытые `On Error Resume Next` в `mdlHelper.bas` через `On Error GoTo 0`.
  - В `frmAbout.frm` восстановить `Caption = "О программе"` и русские fallback-строки в `t(..., "...")` по эталону `d81f53a`, не затрагивая вызовы `modActivation`, имена контролов, шапку формы и `.frx`.

### 2. `frmDataIntegrityCenter.frm` — исправление фильтра по умолчанию `"ВСЕ"`
- **Проблема:** `t("integrity.form.all", "ALL")` возвращает `"ВСЕ"` (`ModuleLocalization.bas`), тогда как `RenderFiltered` сравнивает `severityFilter = "ALL"` и `categoryFilter = "ALL"`. При открытии формы и нажатии «Проверить» (`ListIndex = 0`) отображались только заголовок/пустой список, а находки `ERROR`/`WARNING` скрывались.
- **Исправление:**
  - В `RenderFiltered` вычислять `allToken = UCase$(Trim$(t("integrity.form.all", "ALL")))`.
  - Считать фильтр отключённым («показывать все»), если `cboSeverity.ListIndex <= 0 Or severityFilter = "ALL" Or severityFilter = allToken Or severityFilter = ""` (аналогично для `cboCategory`).
  - Сохранить имена процедур (`btnScan_Click`, `cboSeverity_Change`, `cboCategory_Change`, `btnClose_Click`), текст `Read-only` и запрет runtime `Controls.Add(` / `.Left/.Top/.Width/.Height =` (требование `tools/Test-DataIntegrityCenterDesigner.ps1`).

### 3. `mdlPersonnelHistoryCenter.bas` — поддержка групповых приказов через `DocumentEventLinks`
- **Проблема:** в `DocumentRegistry` для `PERSONNEL_GROUPED_ORDER` поле `EventID` содержит только первое событие приказа, а все связанные события записаны на листе `DocumentEventLinks` (`DocumentID, EventID, ParagraphNo, Role, CreatedAt`). `AppendDocuments` и `GetPersonnelHistoryDocumentPath` читали только `DocumentRegistry.EventID`, поэтому у 2-го и последующих сотрудников групповой документ не выводился в отчёте и не открывался.
- **Исправление:**
  - В `AppendDocuments` и `GetPersonnelHistoryDocumentPath` учитывать связи из `DocumentEventLinks` по `EventID` событий сотрудника.
  - Корректно обрабатывать отсутствие листа `DocumentEventLinks` без ошибки.
  - Дедуплицировать документы по `DocumentID`, чтобы у первого сотрудника групповой документ не дублировался (при совпадении `DocumentRegistry.EventID` и записи в `DocumentEventLinks`).
  - Сохранить существующие коды ошибок (`vbObjectError + 761..765`) и read-only поведение (нулевая мутация листов).

### 4. `mdlDataValidation.bas` и `workbook-modules/Лист1 (ДСО).bas` — ограничение зоны периодов `ДСО` столбцом 52 (`AZ`)
- **Проблема:** `ValidateRowLogic` в `mdlDataValidation.bas` сканировала, очищала заливку/комментарии и затирала содержимое вплоть до столбца `60` (`BH`), а `Лист1 (ДСО).bas` реагировал на изменения правее `AZ` и очищал до `54`/`55`, повреждая служебные/расчётные столбцы в `BA:BH` правее 24-й пары периодов (`E:AZ`).
- **Исправление:**
  - В `mdlDataValidation.bas` объявить `DSO_FIRST_PERIOD_COL = 5`, `DSO_LAST_PERIOD_COL = 52`, `DSO_MAX_PERIOD_PAIRS = 24`; ограничить `lastCol` до `52`, очистку заливки/комментариев выполнять только в `5..52`, размерность `rawPeriods`/`validPeriods` задать на `24` пары, проверять `j + 1 <= 52`, очистку хвоста после сортировки выполнять в `colIdx..52` только при `colIdx <= 52`.
  - В `workbook-modules/Лист1 (ДСО).bas` в `Worksheet_Change` игнорировать `Target.Column > 52`; в `ValidateRowCompletely` ограничить `lastCol` до `52`, очищать форматирование/комментарии только в `5..52`, размерность `periodDates` задать на `24` пары и проверять `j + 1 <= 52`.

### 5. Очистка COM/Excel-состояния и закрытие `On Error Resume Next`
- **Модули:** `mdlRiskExport.bas`, `mdlMainExport.bas`, `mdlWordImport.bas`, `mdlDataValidation.bas`, `mdlRaportExport.bas`, `mdlSpravkaExport.bas`, `modActivation.bas`.
- **Исправление:**
  - `mdlRiskExport.bas` (`GenerateRiskWordDocument`): добавить `On Error GoTo ErrorHandler` и `CleanUp`; держать `wordApp.Visible = False` до успешного `SaveWordDocumentSafe`, после чего показывать Word и выставлять `savedAndShown = True`; при ошибке до показа закрывать `doc` (`False`), вызывать `wordApp.Quit False`, освобождать ссылки и пробрасывать ошибку через `Err.Raise` в `ExportRiskAllowanceOrder`, чтобы не выводилось ложное «Готово».
  - `mdlMainExport.bas` (`ExportToWordFromStaffByLichniyNomer`): ввести флаг `shownToUser As Boolean` (`True` только после `wdApp.Visible = True`); в `ErrorHandler` при `Not shownToUser` закрывать `wdDoc` (`False`) и вызывать `wdApp.Quit False`.
  - `mdlWordImport.bas` (`ExecuteWordImport`, `ParseHTMLToDict`): сохранять исходные значения `ScreenUpdating` / `DisplayAlerts` и гарантированно восстанавливать `ScreenUpdating = True`, `DisplayAlerts = True`, `EnableEvents = True`, `StatusBar = False` в `CleanUp:` как при успехе, так и при ошибке.
  - Закрыть незакрытые `On Error Resume Next` через `On Error GoTo 0` в `mdlDataValidation.bas`, `mdlRaportExport.bas`, `mdlSpravkaExport.bas` и `modActivation.bas` (при этом `modActivation.GetPublicExpiryDate` с `DateSerial(2026,12,31)` не изменять).

### 6. `frmEnrollmentWizardV2` — устранение наложений элементов разметки
- **Выявленные наложения (по `frmEnrollmentWizardV2.layout.csv`):**
  - Контейнер `root`: `lblSearch` (`top=6, height=18`, нижняя граница `24`) пересекается с `lblStatus` (`top=22`); `Label_NewPeriod` (`456,390..516,408`) перекрывается контейнером `mpWizard` (`18,166..848,678`).
  - Контейнер `pgDocs/fraDocsDates`: поля `txt_______________________________2` и `txt_________________4` (`top=31, height=18`, нижняя граница `49`) пересекаются с подписью `lbl________________________11` (`top=48`).
  - Контейнер `pgOneTime`: чекбоксы `chk_2`, `chk_7`, `one_chk_14` (`left=12, width=150`, правая граница `162`) перекрывают метки/поля сумм `lbl_______3`/`txt_______4`, `lbl_____8`/`txt_____9`, `lbl_______15`/`txt_______16` (`left=130`), а `txt_______16` (`top=123, height=18`, нижняя граница `141`) перекрывает `chk_19` (`top=138`).
- **Ограничение и способ исправления:** `.frx` запрещено редактировать вручную; исправление координат должно выполняться через Excel VBA Designer / designer-скрипт с повторным экспортом `.frm`/`.frx`/`.layout.csv` и прогоном `tools/Test-EnrollmentWizardV2Designer.ps1` и `tools/Test-EnrollmentWizardV2Logic.ps1` (отдельный Designer-шаг вне текстовых правок `.bas` Wave 1).

### 7. `mdlPersonnelEvents.bas` (`BuildIdentifier`) — защита от коллизий ID в пределах одной секунды
- **Проблема:** вызов `Randomize` перед `Rnd()` внутри `BuildIdentifier` сбрасывает генератор по секундному таймеру, из-за чего при нескольких сохранениях за одну секунду (`SavePersonnelEvent` + `SaveStateSnapshot` + `SavePaymentAssignments`) возможны повторяющиеся суффиксы `-0000`.
- **Исправление:** использовать `Static seqCounter As Long` (`seqCounter = (seqCounter + 1) Mod 10000`) и однократное зерно вместо повторного `Randomize` в каждой генерации, сохраняя точный формат `PREFIX-YYYYMMDD-HHNNSS-0000`.

---

## Критерии приёмки

1. **Кодировка и статический контроль VBA:**
   - Все изменённые `.bas` и `.frm` декодируются без ошибок как `Windows-1251 (cp1251)`, используют только `CRLF`, не содержат `???` в некомментарных строках, не содержат UTF-8 mojibake и не содержат незакрытых `On Error Resume Next`.
   - `modActivation.GetPublicExpiryDate` сохранён без изменений (`DateSerial(2026, 12, 31)`).
   - `frmDataIntegrityCenter.frm` проходит `tools/Test-DataIntegrityCenterDesigner.ps1`.
2. **Расширенная регрессия истории (`tools/Test-PersonnelHistoryCenterSafe.ps1`):**
   - `Seed-Fixture` дополнительно засевает `DocumentEventLinks` с `PERSONNEL_GROUPED_ORDER` (`DOC-GRP`), где `DocumentRegistry.EventID` указывает на `EV1` (`E1`), а `DocumentEventLinks` связывает `DOC-GRP` и с `EV1`, и со вторым сотрудником/событием `E4`/`EV4`.
   - `BuildPersonnelHistoryCenterReport("E4")` содержит строку `DOCUMENT | id=DOC-GRP`, у `E1` нет дубликата `DOC-GRP`, `GetPersonnelHistoryDocumentPath("E4", "EV4")` возвращает существующий путь, а хеши всех листов до и после проверки совпадают.
3. **Комплексная disposable-проверка ремедиации (`tools/Test-BugfixRemediationSafe.ps1`):**
   - Запускается только на disposable-копии в `Trash\`, проверяет закрытие `EXCEL` и `WINWORD` до и после теста.
   - Корректно обновляет стандартные `.bas`, формы `.frm` и document-модуль `Лист1` (без `VERSION..Attribute` шапки через `CodeModule.DeleteLines`/`AddFromString`).
   - `mdlHelper.hasCriticalErrors()` возвращает `False` на чистом листе `ДСО`, даже если ячейки в столбцах `53..60` (`BA:BH`) имеют красную заливку.
   - `mdlHelper.SklonitZvanie("рядовой") = "Рядовому"`, `mdlHelper.SklonitDolzhnost(...)` содержит `"войсковой части"` и не содержит `"???"`.
   - `mdlHelper.CollectAllPersonPeriods` игнорирует даты в столбцах правее `52` (`AZ`).
   - `mdlDataValidation.ValidateMainSheetData(True)` не очищает и не перезаписывает значения в `BA:BH` (столбцы `53..60`).
   - `frmDataIntegrityCenter` при значении фильтра по умолчанию (`ListIndex = 0`, `"ВСЕ"`) отображает находки `ERROR`/`WARNING` в `txtFindings.Text` после сканирования и корректно выгружается.
   - Последовательные вызовы `mdlPersonnelEvents.SavePersonnelEvent` (с несколькими назначениями через `SavePaymentAssignments`) в пределах одной секунды создают строго уникальные идентификаторы формата `PREFIX-YYYYMMDD-HHNNSS-0000`.
4. **Безопасное внедрение:**
   - После прохождения тестов в Wave 2 проверенные модули и формы импортируются в закрытую `CreateOrder.xlsm` после резервной копии, а `docs/PROJECT_STATUS.md`, `.spec/PROJECT_CONTEXT.md` и (при необходимости) `docs/UserGuide.md` обновляются по фактическому результату.

---

## Итоги внедрения и проверки (Wave 2, 28.11.2026)

- **Резервные копии:**
  - До внедрения: `CreateOrderBackups/bugfix-remediation-20261128-124904/CreateOrder.before-bugfix.xlsm`
  - Перед экспортом обновлённой разметки V2: `CreateOrderBackups/enrollment-designer-v2-bugfix-layout-20261128-125025/CreateOrder.owner-layout.xlsm`
- **Разметка `frmEnrollmentWizardV2`:**
  - `tools/Fix-EnrollmentWizardV2LayoutSafe.ps1` обновил координаты на `root` (`lblSearch.Height=14`, `lblStatus.Top=24`, `lblStatus.Height=34`, `Label_NewPeriod`: `Visible=False, Top=2, Left=700`), `pgDocs/fraDocsDates` (`lbl________________________11.Top=52`, `txt________________________12.Top=67`) и `pgOneTime` (сдвиг полей сумм/дней/дат на `+42` по `Left` и сдвиг всех контролов с `Top >= 138` на `+12` вниз).
  - `tools/Export-EnrollmentWizardV2Designer.ps1` обновил `frmEnrollmentWizardV2.frm`, `frmEnrollmentWizardV2.frx` и `frmEnrollmentWizardV2.layout.csv` (`300` строк, `58` изменений геометрии; `.frx` вручную не редактировался). Проверка `frmEnrollmentWizardV2.layout.csv` подтвердила `0` пересечений видимых соседних элементов. Из `.frm` убраны 7 строк `Attribute cbo*.VB_VarHelpID = -1` для точного совпадения с `CodeModule`.
- **Импорт в `CreateOrder.xlsm` (SHA-256 `B2C5F161FB55459646A5DF84C748A7F22D9E0B1B7B159A01F08B5A18136D389E`):**
  - Стандартные модули (`cp1251`, без `Attribute VB_*`): `mdlHelper`, `mdlDataValidation`, `mdlRiskExport`, `mdlMainExport`, `mdlWordImport`, `mdlRaportExport`, `mdlSpravkaExport`, `modActivation`, `mdlPersonnelHistoryCenter`, `mdlPersonnelEvents`.
  - UserForms (CodeModule-only с сохранением `.frx`): `frmAbout` (включая `Designer.Caption = "О программе"`), `frmDataIntegrityCenter`.
  - Document-модуль `Лист1`: `workbook-modules/Лист1 (ДСО).bas`.
- **Результаты проверок (после финального импорта):**
  - `tools/Test-EnrollmentWizardV2Designer.ps1` — PASS (`300 manifest rows, 7 pages, V1 retained, V2 active`).
  - `tools/Test-EnrollmentWizardV2Logic.ps1` — PASS (`OK|7|Проверить и показать|Сохранить|Экспортировать Word|Закрыть`).
  - `tools/Test-BugfixRemediationSafe.ps1` — PASS (`BUGFIX_REMEDIATION_OK|OK|zvanie=Рядовому|periods=1|unique_ids=30`).
  - `tools/Test-PersonnelHistoryCenterSafe.ps1` — PASS (`PERSONNEL_HISTORY_CENTER_OK|OK|missing_error=-2147220739|ambiguous_error=-2147220752|grouped_e4_path_len=123`).
  - `tools/Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` — `exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`, все 24 автоматические проверки `PASS`, `manual-owner-gate = WARN` (`-SkipManual`). Отчёт: `Trash/release-gate-20261128-125453/report.md` (`report.json`).
- **Открытое решение владельца:** `modActivation.GetPublicExpiryDate` (`DateSerial(2026, 12, 31)`, `31.12.2026`) намеренно не изменялся.
