# Project Context & Knowledge Base
> Этот файл — "мозг" проекта. Агент обязан читать его в начале каждой сессии и обновлять после завершения задач.

## 0. System Instructions (Agent Rules)
* **Encoding:** ВСЕГДА используй кодировку **Windows-1251** для всех файлов исходного кода VBA (`.bas`, `.cls`, `.frm`). Файлы `.md` и конфигурации хранятся в UTF-8.
* **VBA Standards:** Передавай пользовательские типы данных (UDT) только через **ByRef**.
* **UI/Forms:** Файлы форм (`.frm`) редактируются как текстовые документы. Бинарные файлы `.frx` запрещено изменять вручную — они должны оставаться нетронутыми.
* **Localization:** Все новые пользовательские русские строки для форм и диалогов должны проходить через `ModuleLocalization.bas` и лист книги `Localization`. Не размножать хардкод русских строк по формам и модулям без крайней необходимости.
* **Excel VBA Module Types:** Никогда не импортируй `ThisWorkbook` / `ЭтаКнига` и модули листов (`Лист1`, `Sheet1` и т.п.) как обычные `.bas`-модули через `VBComponents.Import`. Это **document/class modules**, а не standard modules. Их код нужно загружать только в уже существующий document-компонент через `CodeModule.DeleteLines/AddFromString` после нормализации текста без служебной шапки `VERSION 1.0 CLASS / BEGIN / Attribute VB_Name`.
* **Excel COM Hygiene:** Перед любыми изменениями `.xlsm` через Excel COM сначала проверяй висящие `EXCEL.EXE`. Фоновые зависшие процессы без окна могут silently ломать импорт модулей, формы и сохранение книги. Если процесс явно наш и без пользовательского окна, его нужно завершить до начала правок.
* **Workflow:** Мы следуем Spec-Driven Development. Любое изменение кода начинается с обновления или создания спецификации в папке `.spec/tasks/`.
* **Context Maintenance:** После выполнения задачи Агент обязан обновить разделы `Active State` и `Log` в этом файле.
* **Обновление документации:** При добавлении новой функции (кнопки на ленте, нового листа), Агент обязан также обновлять файл `docs/UserGuide.md`, добавляя описание новой функции для пользователей.

## 1. Глобальная цель
Разработка генератора приказов и QR-кодов для воинской части на базе Excel/VBA с использованием VbaModuleManager https://github.com/Rabadash8820/VbaModuleManager.

## 2. Текущее состояние (Active State)

- **2026-12-25 02:58 — редизайн `frmSearchFIO`, PDF-руководство v2 и сборка `CreateOrder_Release_20261225_024450.xlsm` (`AUTOMATED_PASS_WITH_OWNER_GATE`):**
  - Спецификация: [search-fio-redesign-and-pdf-guide-2026-12-25.md](tasks/search-fio-redesign-and-pdf-guide-2026-12-25.md).
  - Переработана форма `frmSearchFIO` (двойной щелчок `ДСО!B:C`) через `tools/New-SearchFioFormDesigner.ps1` (`oob=0|overlaps=0`), добавлены 19 ключей `form.search_fio.*` в `ModuleLocalization.bas` и `Install-OperatorWorkflowV2Safe.ps1`.
  - Импортировано в разблокированную `CreateOrder.xlsm` (SHA `A2462C58...`, `29` листов). Backup запароленной копии: `CreateOrderBackups/before-frmSearchFIO-redesign-20261225-023444/CreateOrder.password-protected.xlsm` (пароль не хранился).
  - Целевые пробы: `SEARCH_FIO_PROBE_OK` и `SEARCH_FIO_ACTIONS_OK` (`addDateType=7|numFmt=dd.mm.yyyy|emptyBasisPreserved=True|limit24=True|edit=True|delCount=23|trailEmpty=True|ba=KEEP_BA2`, `OFFICE_LEFT=0`).
  - `docs/UserGuide.md` переписан под схему v2 (6 групп, без Variant 1). Создан `tools/Build-UserGuidePdf.ps1` (headless Edge), собран и постранично проверен 6-страничный `docs/Инструкция_пользователя_CreateOrder.pdf` (`445 223` байт, SHA `8A1F57E1...`).
  - Собрана `CreateOrder_Release_20261225_024450.xlsm` (`2 023 215` байт, SHA `1DADC79C...`, `ghosted modules=10`), скопирована в корень (`GIT_IGNORED=True`), PDF скопирован в `CreateOrderReleases/`.
  - **Проверки:** `RELEASE_OPENXML=OK|entries=53|backslash=0|hasUi=True|hasVba=True|sheets=29|obsoleteAbsent=True`, `RIBBON_CLARITY_OK|groups=6|ids=82|actions=57|embeddedSync=ok`, `RELEASE_COM_OPEN=OK|sheets=29|calc=-4105`, `VBA_UTF8_ISSUES=0`, `PS_SYNTAX_ERRORS=0`, `OFFICE_LEFT=0`.
  - **Полный 34-этапный Verify** (`Trash/release-gate-20261225-024850/report.md`): **`exit=0`**, все **34 автоматических проверки — `PASS`**, `manual-owner-gate=WARN` (`-SkipManual`). Остаётся только визуальная приёмка владельцем на целевом DPI и при необходимости — пароль VBA перед распространением.

- **2026-12-23 01:35 — выпущена релизная сборка `CreateOrder_Release_20261223_013541.xlsm`:**
  коммит `b5c4ff0` (редизайн журнала без «Основание», выпадающие списки
  `JournalMonths`/`JournalYears`/`JournalActions`, восстановление `ДСО!E1:AZ1`,
  удаление `Обновления` и `Мастер_Зачисления`, `29` листов). Собрана через
  `Build-Release.ps1 -SourceFile CreateOrder.xlsm -SkipGate` из `CreateOrder.xlsm`
  (`SHA: 13F33BE7...`, `ghosted modules=10`, без пароля VBA). Релиз
  (`2 012 715` байт, SHA:
  `694A7067FA0BE2B574E7AF2E7B6579A241CE2A99A11730E9F9337FBE5C759242`)
  размещён в `CreateOrderReleases/CreateOrder_Release_20261223_013541.xlsm`
  (рядом со `Список 2.docx`) и скопирован в корень рядом с `CreateOrder.xlsm`
  (`GIT_IGNORED=True`). Проверки: `RELEASE_OPENXML=OK|entries=53|sheets=29|obsoleteAbsent=True`,
  `RIBBON_CLARITY_OK|groups=6|ids=82|actions=57|embeddedSync=ok`,
  `RELEASE_COM_OPEN=OK|sheets=29|calc=-4105`.

- **2026-12-22 22:42 — удалены неиспользуемые листы `Обновления` и `Мастер_Зачисления` (`31 → 29` листов):**
  - В `tools/Install-OperatorWorkflowV2Safe.ps1` добавлено идемпотентное
    удаление `Обновления` и `Мастер_Зачисления` с явным
    `DisplayAlerts = $false`/`EnableEvents = $false` (из-за сброса
    `DisplayAlerts` в `Workbook_Open`) и пост-проверкой.
  - Очищены списки в `tools/Install-AttractionJournalSafe.ps1`,
    `tools/Cleanup-TestPersonnelData.ps1` и удалён fallback на
    `Мастер_Зачисления` в `Test-PaymentsEnrollmentAcceptance.ps1`.
    `HideLegacyEnrollmentFormSheets` в `mdlEnrollmentWorkflow.bas` сохранён как
    no-op для старых книг.
  - Проверка OpenXML: `TOTAL_SHEETS=29|HAS_UPDATES=False|HAS_MASTER=False`.
    Backup: `CreateOrderBackups/operator-workflow-v2-20261222-223320/CreateOrder.before-operator-workflow-v2.xlsm`;
    новый SHA `CreateOrder.xlsm`:
    `13F33BE7F1FD294BBA0FA95D5E725CF052C84950AF8075B02139B2A3BA110B89`.
  - Полный Verify `Trash/release-gate-20261222-223403/report.md`: `exit=0`,
    все 34 автоматических gates `PASS`, `manual-owner-gate=WARN` (`-SkipManual`).
    Commit/push и пересборка релиза не выполнялись.

- **2026-12-22 21:17 — удалена колонка «Основание» из журнала, выполнен редизайн листа и исправлен пропуск `Начало12` на листе `ДСО`:**
  - Спецификация: [journal-ui-and-dso-headers-2026-12-22.md](tasks/journal-ui-and-dso-headers-2026-12-22.md).
  - `Журнал привлечения` переведён на 38 колонок (`A:AL`: `E:AI` — дни `1..31`,
    `AJ` — итоги, `AK` — действие, `AL` — проверка; `AM` очищена). Из
    `mdlAttractionJournal.bas` удалены копирование и обязательная проверка
    `basis_required`; `mdlOperatorWorkflowV2.SkipJournalRowByPersonalNumber`
    переведён на `mdlAttractionJournal.JOURNAL_ACTION_COLUMN` (`37`).
  - `ЖурналДанные` получил идемпотентную миграцию удаления `F=Basis` (все 5
    сохранённых строк декабря 2026 сохранены) и справочные списки в `AO:AQ`.
  - Через именованные диапазоны `JournalMonths`, `JournalYears`,
    `JournalActions` настроены выпадающие списки `B4` (месяц с ручным вводом
    числа/названия/префикса), `D4` (опциональный год с автоподстановкой текущего
    года) и `AK8:AK300` (действие). Исправлены искажённые строки `JText`,
    включая `too_many_pairs` (`50, 52` вместо codepoint `24`). Выполнено
    оформление `Segoe UI`, выделение выходных/дней вне месяца и `FreezePanes`
    на `E8`.
  - На листе `ДСО` восстановлены все 24 пары заголовков `E1:AZ1`
    (`DSO_HEADERS_BAD=0|AA1=Начало12|AB1=Конец12|AY1=Начало24|AZ1=Конец24`).
  - Запароленная книга (`C20165E0...`) сохранена в
    `CreateOrderBackups/before-journal-ui-dso-headers-20261222-210145/CreateOrder.password-protected.xlsm`
    (пароль нигде не сохранялся). Новый SHA `CreateOrder.xlsm`:
    `4A072C8E0B5DA731E204857B58265A8DC76577FA3EEE9C2C456E213D403651F9`.
  - Обновлены 5 тестовых скриптов журнала/оператора; полный Verify
    `Trash/release-gate-20261222-210936/report.md` завершён `exit=0` (все 34
    автоматических gates `PASS`, `manual-owner-gate=WARN` из-за `-SkipManual`,
    `VBA_UTF8_ISSUES=0`, `PS_SYNTAX_ERRORS=0`, `OFFICE_LEFT=0`).
  - Предыдущий релиз `CreateOrder_Release_20261222_033832.xlsm` не
    пересобирался; commit/push не выполнялись.

- **2026-12-22 03:38 — выпущена релизная сборка `CreateOrder_Release_20261222_033832.xlsm`:**
  собрана через `Build-Release.ps1 -SourceFile CreateOrder.xlsm -SkipGate` из
  актуальной книги владельца `CreateOrder.xlsm` (SHA:
  `C20165E0F33BDA9DF3850ED061D4FE7200931D9A504EDBE5E952A19E903EA1B4`, сохранена
  в `03:36:36` поверх проверенного среза `870B3906...` с парольной защитой VBA
  `DPB=`). Релиз (SHA:
  `5EBD2ED7A7AE853883063983779723307495AE545A4BFD96536621CF2B960F26`,
  `2 610 606` байт, `ghosted modules=10`) лежит в
  `CreateOrderReleases/CreateOrder_Release_20261222_033832.xlsm` (рядом со
  `Список 2.docx`) и скопирован в корень проекта рядом с `CreateOrder.xlsm`
  (`GIT_IGNORED=True`). Проверки релиза: `RELEASE_OPENXML=OK|entries=55`,
  `RIBBON_CLARITY_OK|...|embeddedSync=ok`, `RELEASE_COM_OPEN=OK|sheets=31|calc=-4105`,
  `OFFICE_LEFT=0`.

- **2026-12-22 (VBE-компиляция, lint и чистка кракозябр):** исправлена ошибка
  компиляции `frmAbout` (`Compile error: Variable not defined` на несуществующем
  `btnClose.Cancel = True`). В `frmAttractionTransferPreview` и
  `New-OperatorWorkflowFormsDesigner.ps1` устранены runtime-кракозябры
  `"????? ???????"`/`"??? ?????????"` через `mdlHelper.Ru(...)`.
  `mdlDataValidation.bas`, `mdlFRPExport.bas`, `ModuleLocalization.bas`
  (перекрытый `LoadBuiltInLocalization`, 0 непокрытых ключей) и
  `frmSearchFIO.frm` очищены от mojibake и переведены в чистый Windows-1251
  (`STATIC_LINT_ISSUES=0`, `PS_SYNTAX_ERRORS=0`). В
  `Invoke-CreateOrderReleaseGate.ps1` добавлен обязательный первый этап
  `com-compile-and-legacy-exports` (`Debug -> Compile VBAProject`). Импорт в
  закрытую `CreateOrder.xlsm` выполнен с backup
  `CreateOrderBackups/operator-workflow-v2-20261222-032552/CreateOrder.before-operator-workflow-v2.xlsm`
  (`A0F661A7...` → `870B3906FE1823335CBB80E113A5AC1D7FA427ABB33B51AEB23A0FC30D38934D`).
  Полный Verify `Trash/release-gate-20261222-032629/report.md`: `exit=0`, все
  автоматические gates (включая `com-compile-and-legacy-exports`) — `PASS`,
  `manual-owner-gate=WARN` (`-SkipManual`), Office-процессов нет (`0`).

- **2026-12-22 (UI/UX ремедиация ленты и форм):** устранены 8 сломанных
  `imageMso` в `resources/customUI14.xml` (добавлен регрессионный запрет в
  `Test-RibbonClarity.ps1`; `ICON_VERIFY|total=39|broken=0`) и назначены разные
  иконки 6 документам в `dsoDocumentQuickMenu`. Кнопка «4. Перенести в ДСО»
  теперь подтверждает готовый валидный preview. В
  `mdlHelper.CenterUserFormOnMonitor` добавлено автоограничение по рабочей
  области монитора с включением `ScrollBars` для 768p / высокого DPI. Во всех
  активных формах добавлен `Cancel = True` (`Esc`), в `frmSelectEmployee`
  убран `Times New Roman`. Через Excel Designer перегенерированы 4 боевые формы
  ДСО (`Segoe UI 9pt`, `oob=0|overlaps=0|tight=0`, кэшированный поиск и
  `DblClick` в `frmAttractionJournalStaffPicker`, `On Error` в
  `frmDsoDocumentPackage`/`frmAttractionJournalNumberList`). Импорт выполнен в
  закрытую `CreateOrder.xlsm` с backup
  `CreateOrderBackups/operator-workflow-v2-20261222-031029/CreateOrder.before-operator-workflow-v2.xlsm`
  (`7EA1C278...` → `A0F661A7736EF503DA5544C49FAD860A3200C67DFABB2CA5FBAB7D9EBC2D4AB3`).
  На `ДСО!ZX:AAA` (строки 1 и 200–208) выявлены непустые ячейки — защитная
  проверка `CountA == 0` не стала их удалять. Полный Verify
  `Trash/release-gate-20261222-031127/report.md`: `exit=0`, все автоматические
  gates — `PASS`, `manual-owner-gate=WARN` (`-SkipManual`), Office-процессов
  нет (`0`). `OWNER_ACCEPTANCE` и visible target-DPI остаются `NOT_RUN`.

- **2026-12-22 — закрыты дефекты независимого read-only аудита (`DEF-01..DEF-04`
  и укрепление пакета/локализации/UI):** в закрытую `CreateOrder.xlsm` безопасно
  импортированы правки с backup
  `CreateOrderBackups/operator-workflow-v2-20261222-014032/CreateOrder.before-operator-workflow-v2.xlsm`
  (backup SHA: `DF559DC4971BEFDEAA2DC89A89C94C8E36A1BF1701556819C50538EF9F8281CC`);
  новый SHA книги:
  `7EA1C2787491C2AD01FE93AE55EFAE2FBE67BA37BE8C96B761893B242C1E2D56`.
  Исправлены: content-type проверка `customUI14.xml` (`Override` или
  `Default xml`), восстановление `xlCalculationAutomatic` в
  `CancelAttractionJournalTransfer` / `Workbook_BeforeSave` и installer,
  сохранение несохранённых видимых строк в `OpenAttractionJournal`, граница
  `E:AZ` и буфер `lastRow * 24` в `mdlRiskExport`, отказ от усечённых DOCX при
  остановке и честный `PARTIAL|...|failed=1` без модальных `MsgBox` в
  package-режиме для `mdlMainExport`/`mdlRiskExport`/`mdlRaportExport`/`mdlSpravkaExport`,
  проверка чётных колонок в `hasCriticalErrors`, защита от переполнения
  `DateSerial` в `ParseDateSafe`, `UserForm_QueryClose` + центрирование 4 новых
  форм, перенос 170 ключей `ribbon.ui.*`/`operator.*` в `ModuleLocalization.bas`
  (`missing=0`), перекодировка `mdlPaymentTypes.bas`/`mdlReferenceData.bas` в
  CP1251 и расширение `source-book-sync` на `workbook-modules/`.
  Полный Verify `Trash/release-gate-20261222-015540/report.md`: `exit=0`, все
  автоматические gates — `PASS`, `manual-owner-gate=WARN` (`-SkipManual`),
  Office-процессов нет. `OWNER_ACCEPTANCE` и visible target-DPI остаются
  `NOT_RUN`.

- **2026-12-20 — нормализованный архив периодов ДСО оставлен в дальнем
  backlog:** по результату проверки сценария «ноябрь → декабрь» подтверждено,
  что текущий перенос `Обновить` накапливает месяцы и не затирает предыдущие
  интервалы. Идея будущего улучшения — скрытый нормализованный реестр, где одна
  запись хранит одного сотрудника и один интервал, а документные маршруты
  собирают весь архив без раздувания видимой строки `ДСО`. Это не реализовано,
  не входит в ближайший релиз и не должно удаляться из рассмотрения.
  Спецификация и план: [dso-period-registry-backlog-2026-12-20.md](tasks/dso-period-registry-backlog-2026-12-20.md).
  До отдельного решения владельца физическая зона `ДСО!E:AZ` не меняется,
  `BA:BH` не переиспользуется под периоды; в рамках этой записи основная книга
  и VBA не изменялись.

- **2026-12-19 03:49 — актуальный финальный срез operator workflow v2:**
  именно закрытая основная книга `CreateOrder.xlsm` импортирована из текущих
  источников после backup
  `CreateOrderBackups/operator-workflow-v2-20261219-034817/`. Backup SHA:
  `06E7C5395C2C916C9624714A7F90E4F4CEA498E016B6141B1A61C2556E622C21`;
  текущий SHA:
  `16BEF97D78931C9B1262A8CBB2CFBCAC049B949B5BBF5CD111E8332DA57FDA24`.
  `mdlWordImport` восстанавливает исходные настройки Excel в cleanup.
  `mdlMainExport`, `mdlRaportExport`, `mdlSpravkaExport` и `mdlRiskExport`
  получили безопасные точки `DoEvents`/stop-request в package-режиме; форма
  пакета связана с `RequestPackageStop`. Свежий Verify
  `Trash/release-gate-20261219-034946/report.md` завершён `exit=0`: все
  автоматические gates и `full-acceptance` — `PASS`,
  `manual-owner-gate=WARN` из-за явного `-SkipManual`; Office-процессов после
  проверки нет. `INDEPENDENT_REVIEW_VERIFIED=PASS` с замечаниями зафиксирован в
  `.spec/tasks/operator-workflow-v2/independent-audit-2026-12-19.md`.
  Остались только отдельные owner-gates: target-DPI/видимый финальный UI,
  exact visible J05 4+2, mid-route visible stop и реальная эксплуатация.
  Computer Use в этой сессии не запускать.

- **2026-12-18 — operator workflow v2 прошёл аудит, Ribbon-ремедиацию и
  финальный импорт в закрытую книгу:** спецификация
  [.spec/tasks/operator-workflow-v2/spec.md](tasks/operator-workflow-v2/spec.md)
  выполнена по вертикальному контуру. Ribbon содержит шесть групп
  `journalGroup`, `dsoPreparationGroup`, `dsoDocumentsGroup`,
  `allowancesGroup`, `dataGroup`, `systemGroup`; старый дублирующий
  `importWordRaport` удалён. Добавлен `frmAttractionJournalStaffPicker`, а
  `frmAttractionTransferPreview` и `frmDsoDocumentPackage` обновлены через
  Excel Designer на disposable-копии; `.frx` вручную не изменялся.
  Preview использует существующий planner и скрывает техническую область
  305:805. Импорт Word получил предварительный подсчёт и безопасную отмену.
  Риск записи правее `AZ` сначала воспроизведён на старой резервной книге
  (`LEGACY_W14_REPRO` записал `BA:BB`), затем исправлен в `mdlWordImport`.
  Пакет вызывает шесть независимых Word-маршрутов, проверяет ожидаемые DOCX,
  умеет остановку после текущего и повтор ошибок.
  Адресная Ribbon-диагностика локализовала прежнее молчаливое игнорирование
  вкладки на `dsoDocumentPackageSplit`: `getLabel/getScreentip/getSupertip`
  ошибочно стояли на splitButton вместо его внутренней primary-кнопки. Эти
  атрибуты удалены из `resources/customUI14.xml`, а
  `tools/Test-RibbonClarity.ps1` теперь проверяет запрет на их возврат.
  Исправленный disposable-кандидат и затем основной `CreateOrder.xlsm` были
  открыты в обычном Excel; AX подтвердил видимую вкладку `СВО Макросы`.
  Последний импорт выполнен `tools/Install-OperatorWorkflowV2Safe.ps1` после
  backup `CreateOrderBackups/operator-workflow-v2-20261218-225449/`.
  Backup SHA:
  `6F653F79BAF6984580970A4069E66986BF6121041D8B66921A577597ABC5D9A3`;
  текущий SHA книги:
  `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`.
  Автоматический Ribbon gate: `groups=6 ids=82 actions=57`,
  `embeddedSync=ok`; полный Verify
  `Trash/release-gate-20261219-005623/report.md` завершён с `exit=0`, все
  автоматические gates и `full-acceptance` — `PASS`, `manual-owner-gate=WARN`
  только из-за `-SkipManual`. После этого точная копия текущего SHA была один раз
  открыта в обычном Excel при масштабе 100%: визуально проверены меню журнала,
  лист журнала и `Пакет документов по ДСО` с шестью маршрутами, форматами дат,
  папкой вывода, статусом и кнопками управления. Генерация не запускалась; копия
  закрыта через `Не сохранять`, текущий SHA не изменился, процессов Excel/Word не
  осталось. Визуальная компоновка формы подтверждена, но owner-visible e2e,
  целевой DPI и `OWNER_ACCEPTANCE` остаются открытыми. Самостоятельный read-only
  проход по текущему diff, Ribbon callbacks/XML, границам `mdlWordImport`, planner
  журнала, snapshot/rollback и package routing новых дефектов не выявил; отдельный
  независимый ревьюер не предоставил завершённого отчёта. Unified Center отложен.

- **2026-12-19 — видимый UI-прогон пакета на релизном артефакте:** disposable-копия
  `Trash/release-ui-20261218/CreateOrder.release-ui.xlsm` совпала с артефактом
  `CreateOrderReleases/CreateOrder_Release_20261218_235109.xlsm` (SHA
  `BBDA0BCDFE9657B9E0AEE980541CF17EE9139CD99593776BB4CBACC7D561FB45`) и была
  открыта в обычном Excel при масштабе 100%. Через форму `Пакет документов по ДСО`
  выбраны все шесть маршрутов; UI вернул `Готово` для матрицы
  `MAIN=1|RISK=1|DSO_REPORTS=6|RISK_REPORTS=6|CERTIFICATE=6|ATTRACTION_LIST=1`,
  то есть 21 DOCX. На диске осталось 22 файла, потому что один риск-приказ
  `ПриказЗаРиск_18.12.2026.docx` был создан предыдущей диагностической попыткой;
  все 22 прошли ZIP/Open XML проверку. Копия закрыта через `Не сохранять`,
  процессов Excel/Word не осталось, основной SHA сохранён. Это закрывает
  агентскую проверку пакетной формы, но не owner-visible target-DPI и не полный
  перенос журнала → ДСО.

- **2026-12-19 — видимый сквозной прогон журнал → ДСО → пакет и performance-сравнение:**
  на disposable-копии `Trash/owner-e2e-20261219/CreateOrder.owner-e2e.xlsm`
  через реальный Ribbon выполнены проверка журнала (`2026-12`, 6 строк,
  `добавить=6`, `ошибки=0`), подтверждение переноса (`добавлено=6`) и пакет
  `Основной приказ ДСО + Рапорты ДСО + Справки ДСО` с выбором `Месяцы словами`.
  Видимый результат — `1+6+6=13` DOCX. Пост-проверка дала
  `OWNER_E2E_DOCX_OPENXML=True|count=13|bad=0|month_word_hits=7|duplicate_names=0`;
  копия закрыта без сохранения, процессов Excel/Word не осталось, SHA основной
  книги `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`
  не изменился. Все шесть строк были заранее корректными; exact 4+2 visible
  repair-сценарий не заявляется, его блокирующая логика покрыта автоматическими
  тестами. Сравнение baseline/current по двум запускам на каждой стороне
  сохранено в `Trash/performance-20261219/comparison.json`: все 12 этапов без
  регрессии, package total `12942.5→12690 ms (-2.0%)`; вариативность Word
  отдельно отмечена. Техническая часть подтверждена, но target DPI и owner
  acceptance остаются `PARTIAL / OWNER_GATE`.

- **2026-12-19 — точное автоматическое покрытие J05 усилено:** в
  `tools/Test-JournalTransferSafety.ps1` добавлен отдельный disposable fixture
  из четырёх строк с отметками и двух строк без отметок. Текущий прогон на SHA
  основной книги дал `J05_BLOCKED|preview=INVALID|6|errors=2`, подтверждение не
  изменило ДСО, затем `J05_FOUR_PLUS_TWO_OK` с `добавлено=6`, а повтор —
  `добавлено=0; без изменений=6`; итог `JOURNAL_SAFETY_OK`. Это закрывает
  автоматическое требование J05, но не подменяет отдельный visible owner/DPI
  checkpoint.

- **2026-12-19 — финальная попытка видимого exact J05:** на disposable-копии
  `Trash/owner-e2e-20261219-j05/CreateOrder.j05-visible.xlsm` навигация по
  Ribbon до `Журнал привлечения → 2. Заполнить журнал → Добавить по номерам /
  вставить список` была подтверждена. Далее Excel остался в нативном режиме
  `Ввод/Укажите`, а `Application.InputBox` не появился в screenshot/AX;
  шесть номеров не были приняты, строки и документы не созданы. Копия закрыта
  без сохранения после проверки единственного временного процесса Excel, SHA
  основной книги не изменился. Этот checkpoint имеет статус
  `NOT_RUN / BLOCKED_NATIVE_MODAL`, не является product FAIL/PASS; автоматический
  J05 остаётся `PASS`, owner target-DPI и бизнес-приёмка остаются открытыми.

- **2026-12-19 — native-modal gap закрыт многострочной формой списка:**
  `frmAttractionJournalNumberList` создана через Designer и импортирована в
  закрытую `CreateOrder.xlsm` скриптом `Install-OperatorWorkflowV2Safe.ps1`.
  Маршрут `Добавить по номерам / вставить список` больше не вызывает
  `Application.InputBox`; форма принимает многострочный ввод/Excel-колонку,
  выполняет read-only preflight и требует явного добавления после проверки.
  `Test-AttractionJournalNumberListSafe.ps1` дал
  `ATTRACTION_JOURNAL_NUMBER_LIST_OK` с `no-write=PASS` и
  `native-input=REMOVED`; `Test-OperatorWorkflowV2Safe.ps1` дал `forms=4`.
  Backup импорта —
  `CreateOrderBackups/operator-workflow-v2-20261219-015523/` (SHA
  `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`),
  текущий SHA —
  `CC00C0D2DE85EF571CB4371FC7EA25C66091CCDBF30144429C4309985AC70FCC`.
  В одном visible-сеансе на
  `Trash/owner-e2e-20261219-number-list-j05/CreateOrder.number-list-j05.xlsm`
  форма показала `6/6/6`, нули ошибок и `293` свободные строки, после чего
  добавила шесть сотрудников; положительный перенос завершился
  `изменено=6; добавлено=0`. Exact negative 4+2 с пустым ДСО остаётся
  owner-checkpoint, поскольку в visible-кандидате строки ДСО были заранее
  существующими и две пустые строки корректно стали `Без изменений`.

- **2026-12-19 — адресные legacy/UI-перепроверки после J05:** на disposable-
  копиях текущего SHA повторно пройдены `MAIN_DSO_DATE_FORMAT_TEST_OK`
  (cancel, words/numeric, 12 месяцев, leap-year, year boundary и template
  safety), `MAIN_ORDER_PIPELINE_HARDENING_TEST_OK` (silent recheck,
  structural invalid/reversed/partial periods и cancel),
  `COM_DEEP_VERIFY_ALL_OK` с четырьмя Word-маршрутами и
  `UI_CENTER_COMPACT_OK`. Основная книга не изменялась; эти результаты не
  переводят manual owner/DPI gate в PASS.

- **2026-12-17 — историческая ручная приёмка visible Excel для pipeline журнала → ДСО → документов:**
  в открытом `CreateOrder.xlsm` через ленту «СВО Макросы» введены шесть
  тестовых строк/периодов, построен предпросмотр и подтверждён перенос.
  Первый commit дал `изменено=0; добавлено=6; пропущено=0; без изменений=0`,
  а на `ДСО` визуально появились все шесть сотрудников, включая две
  однодневные строки. Повторный commit дал
  `изменено=0; добавлено=0; пропущено=0; без изменений=6`, дубли не созданы.
  `Основной приказ` с выбором «Да — месяцы словами» открыл Word-документ;
  на обеих страницах проверены словесные даты, расчёты, основания и
  однодневные строки. Команды `Справка ДСО` и `Рапорт → Рапорт на ДСО`
  завершились штатными сообщениями и создали по шесть DOCX в папке проекта.
  Книга закрыта через «Не сохранять»; SHA после сессии
  `8686CBB599D075015A211BD85C68A8090DC99A4045D4789628F35371C82B1670`.
  Это подтверждение относится только к предыдущей несохранённой сессии и не
  распространяется на текущий SHA после последнего импорта. Текущий ручной
  owner-gate для актуальной книги — `BLOCKED_OWNER_GATE/NOT_RUN`; ветки
  `Нет`/`Отмена`, приказ за риск и список привлечения в той сессии не запускались.

- **2026-12-13 — предпросмотр журнала переведён на расчёт только после подтверждения; silent gate и заблокированный preview повторно проверены:**
  перед маршрутом «Основной приказ» выполняется silent validation ДСО с
  сохранением формул и настроек Excel; stale-заливка снимается при корректных
  текущих данных, а неполный, нераспознаваемый или обратный период блокирует
  DOCX без перезаписи прежнего файла. На disposable-копии пройден полный
  `MAIN_ORDER_PIPELINE_HARDENING_TEST_OK`, включая
  `SILENT_RECHECK|formulas=preserved|state=preserved` и
  `STALE_FILL_AUTO_VALIDATION`.
  В `mdlAttractionJournal` заблокированный предпросмотр теперь сохраняет
  объяснимый статус до команды подтверждения: подтверждение не пишет в `ДСО`
  и сообщает «Перенос заблокирован. Есть изменения. Нажмите «Проверить
  перенос»», а не ошибочное «Сначала предпросмотр». После исправления данных
  preview нужно запустить повторно. Проверка `tools/Test-JournalTransferSafety.ps1`
  дала `BLOCKED_PREVIEW_CONFIRM` и `JOURNAL_SAFETY_OK`.
  Дополнительная регрессия `tools/Test-AttractionJournalSafe.ps1` подтвердила,
  что при обычном режиме Automatic предпросмотр не вызывает полный расчёт,
  корректная строка сохраняет статус `Ок (N)`, а расчёт выполняется только
  после подтверждения. Новая строка без отметок дней теперь явно объясняет,
  что нужно поставить отметку или выбрать «Пропустить».
  Исправление импортировано в закрытую книгу с backup
  `CreateOrderBackups/attraction-journal-installed-20261213-042315`.
  Текущий SHA книги
  `8686CBB599D075015A211BD85C68A8090DC99A4045D4789628F35371C82B1670`.
  Полный Verify `Trash/release-gate-20261213-042350/report.md` завершён
  `exit=0`: все автоматические gate-проверки `PASS`, включая
  `source-book-sync`, `journal-transfer-safety`, `journal-operator-pipeline`,
  `office-export-failure-safety` и `full-acceptance`. `manual-owner-gate=WARN`
  остаётся намеренно: Computer Use запрещён, ручной ввод владельца не выполнен.
  Релизный артефакт не собирать до ручного checkpoint 5.

- **2026-12-10 — pipeline журнала → ДСО → документы укреплён и импортирован:**
  создана спецификация `.spec/tasks/main-order-pipeline-hardening-2026-12-10.md`;
  `mdlMainExport` теперь до создания Word проверяет каждую пару `ДСО!E:AZ` и
  блокирует неполную, нераспознаваемую или обратную пару с номером строки даже
  без предварительной проверки и без красной заливки. Старый общий gate
  `mdlHelper.hasCriticalErrors` всё ещё вызывается раньше и блокирует корректный
  экспорт при оставшейся красной заливке до запуска «Проверить лист»; это
  подтверждено тестом `STALE_FILL` и оставлено отдельным открытым решением.
  Исправлена подпись
  `openPersonnelActionsMenu` на «Открыть кадровые действия» в исходнике и
  `Localization`. Добавлены тесты оператора: журнал → ДСО → основной приказ,
  два рапорта и справка, `Да/Нет/Отмена`, повторный выбор, отсутствие/сохранение
  DOCX при отмене, read-only существующего основного DOCX, отсутствие шаблонов
  рапорта/справки, все 12 месяцев, 29.02.2028 и переход года. Полный Verify
  рабочей книги `Trash/release-gate-20261210-234351/report.md` завершён
  `exit=0`; все автоматические проверки `PASS`, ручной owner-gate `WARN` только
  из-за запрета видимого Computer Use. Импорт выполнен в закрытую книгу с backup
  `CreateOrderBackups/main-order-pipeline-hardening-installed-20261210-234138`;
  итоговый SHA `ABD3D47B60CABBAC2066616F5ED29DCF5F400AED905B3BFA56A6F869BC91AD6A`.
  Спецификация и статус проекта обновлены; `UI_VISUAL_VERIFIED=NOT_RUN` остаётся
  сознательным owner-gate.

- **2026-12-10 — добавлен выбор формата дат для основного приказа ДСО:**
  `mdlMainExport` перед экспортом предлагает «Да» (месяцы словами), «Нет»
  (цифровые даты) или «Отмена» (выход до создания/перезаписи DOCX). Формат
  применяется только к строкам основного приказа; рапорты, справки, приказ за
  риск, список привлечения, журнал, `ДСО` и его расчёты не менялись. Новые
  строки прошли через `ModuleLocalization.bas` и `Localization`. На disposable-
  копии и на рабочей книге пройдены VBE compile, cancel/words/numeric branches,
  COM legacy exports и `ATTRACTION_JOURNAL_TEST_OK`. Импорт сделан в закрытую
  книгу с backup
  `CreateOrderBackups/main-dso-date-format-installed-20261210-213843`;
  SHA рабочей книги после импорта
  `5460B2DFCB0575BD6EA0FE87A5C6929FE202E9370E4C7E8D3D841E5C24AC182A`.
  Визуальный owner retest не выполнялся по просьбе владельца. Спецификация:
  `.spec/tasks/main-dso-order-date-format-2026-12-10.md`.

- **2026-12-10 — диагностирован релиз `CreateOrder_Release_20261105_000409.xlsm`:**
  SHA-256 `17EF2C449CC73199847F9E410C5C7AD4CAD31BBAB50D9F314474C6125BED1A3D`.
  В embedded `mdlHelper.hasCriticalErrors` повреждено имя листа
  `ThisWorkbook.Sheets("???")`, поэтому экспорт всегда получает критическую
  ошибку даже при нулевой красной заливке. В старом релизе также нет журнала
  привлечения и модулей текущего прямого экспорта, а Ribbon XML ссылается на
  отсутствующие callbacks. Исходный файл не изменялся, проверка выполнена на
  disposable-копии. Спецификация:
  `.spec/tasks/old-release-export-gate-diagnosis-2026-12-10.md`.

- **2026-12-10 — операторский прогон журнала, ДСО и Word:** добавлен
  `tools/Test-JournalOperatorPipeline.ps1`. На изолированной копии подтверждены
  ручной ввод, перенос двух периодов и содержимое четырёх документов Word.
  Скрытая старая красная заливка блокирует приказ при правильных датах,
  повторная проверка ДСО снимает такую блокировку. Реальная ошибка даты
  блокирует запись. Основная книга не менялась.

- **2026-12-10 — устранена остановка «Проверить перенос» журнала:** в
  `CreateOrder.xlsm.modules/mdlAttractionJournal.bas` готовая инфраструктура
  теперь используется через read-only fast path; `LoadJournalMonth` и
  `PersistVisibleJournalToKey` больше не вызывают повторный `PageSetup` во
  время preview/commit. `SetPrintSettings` оставлен только в одноразовом пути
  конфигурации. Для вручную вставленных строк личный номер остаётся
  каноническим ключом: пустое звание разрешается из `Штат`, конфликтующее
  непустое значение блокируется. Exact-flow на disposable-копии с номерами
  `Ю-111131`…`Ю-111134` дал без основания четыре объяснимые блокировки
  `Нужно основание для новой строки`; после заполнения основания —
  `preview=OK|4`, `commit=OK`, добавлены четыре строки в `ДСО` (209–212).
  VBE-компиляция кандидата завершилась без диалога, а
  `ATTRACTION_JOURNAL_TEST_OK` сохранил все прежние `PASS`. После проверки при
  нулевом числе запущенных `EXCEL.EXE` исходник импортирован в основную книгу
  безопасным `tools/Install-JournalPreviewGuardSafe.ps1` с backup
  `CreateOrderBackups/journal-preview-guard-installed-20261210-033846`;
  SHA после импорта
  `5E0760081A2036A73E195A29FDD139A1E9A86A92A2B3759C37961CF26DD3D8DB`.
  Статусы: `SOURCE_VERIFIED=PASS`, `TEST_VERIFIED=PASS`,
  `MIGRATION_VERIFIED=PASS`, `UI_VISUAL_VERIFIED=NOT_RUN`; видимый запуск через
  Computer Use не выполнялся по просьбе владельца. Спецификация:
  `.spec/tasks/journal-preview-interruption-2026-12-10.md`.

- **2026-12-10 — устранена остановка VBA при открытии книги:** воспроизведён
  видимый `Code execution has been interrupted` в старом embedded-коде на
  `mdlEnrollmentWorkflow.SetEnrollmentHeader`; вторичное `Can't execute code in
  break mode` возникало уже после остановки. Причина — повторная тяжёлая запись
  `EnsureEnrollmentInfrastructure` из `Workbook_Open` (151 заголовок/ширина,
  backend, настройки и справочник). Добавлен read-only
  `EnrollmentInfrastructureLooksReady`: готовая структура больше не получает
  записи/форматирования при открытии, а неполная книга сохраняет полный recovery
  path. Импорт выполнен в закрытую `CreateOrder.xlsm` с backup
  `CreateOrderBackups/enrollment-open-guard-installed-20261210-030334`;
  SHA после импорта `FF09125659409CBCFA1973435761CAD1D72016C80929BD44208E5A02BF4A5125`.
  На disposable-копии пройдены `ENROLLMENT_OPEN_GUARD_OK` (COM-open, VBE compile,
  fast path и hash unchanged), `ENROLLMENT_RECOVERY_OK`,
  `EMBEDDED_SOURCE_SYNC_OK`, `RIBBON_CLARITY_OK` и полный
  `ATTRACTION_JOURNAL_TEST_OK`. Legacy Word-smoke в этом повторе `NOT_RUN`, так
  как открыт пользовательский Word; видимое повторное открытие Excel не
  выполнялось по просьбе владельца (`UI_VISUAL_VERIFIED=NOT_RUN`). Спецификация:
  `.spec/tasks/workbook-open-infrastructure-guard-2026-12-10.md`.

- **2026-12-09 — журнал переведён на явную проверку перед подсчётом и переносом:**
  в `Журнал привлечения!AK8:AK300` нет формул `COUNTIF`; макрос считает `+` и `1`
  и хранит итог как значение, а `О`/`К`/`Б`/`Н` не учитывает. Правка строки или
  отметки журнала больше не нормализует строки, не пишет `ЖурналДанные`, не
  строит preview и не запускает пересчёт книги. Смена месяца сохраняет текущий
  месяц для персистентности, но также выполняется в ручном режиме. После первого изменения включается ручной режим
  расчёта, а команда `СВО Макросы` → `Рапорты и справки` → `Журнал → ДСО` →
  **`Проверить перенос`** выполняет нормализацию, макросный подсчёт, проверку,
  один явный расчёт и строит preview. `Подтвердить перенос` повторно проверяет
  актуальные данные и пишет результат в `ДСО`; изменение после preview его
  инвалидирует. Дублирующая локализация подписи Ribbon устранена. Кандидат и
  рабочая книга прошли `activation-copy=PASS`, `deferred-calc=PASS`, preview,
  commit/persistence/leap/explicit-clear, `VBE_FULL_COMPILE_OK`, четыре legacy
  export smoke, `COM_DEEP_VERIFY_ALL_OK` и `RIBBON_CLARITY_OK`. Рабочий импорт
  выполнен с backup
  `CreateOrderBackups/attraction-journal-installed-20261209-010546/CreateOrder.before-attraction-journal-install.xlsm`;
  SHA рабочей книги `48EA7142EA4BBF248F0F123AA6A21C62A1EAC54A1BAD52A15C042BB12F227FC8`.
  Визуальная owner-проверка, rollback injection и независимый архитектурный
  verdict остаются `NOT_RUN`/`PENDING`.

- **2026-12-08 — исправлена регрессия активации журнала и потери copy-mode:**
  подтверждённый дефект был в `Worksheet_Activate`: он вызывал повторную
  тяжёлую настройку `Журнал привлечения` и переформатирование строк 8–300 при
  каждом переходе. `HandleAttractionJournalActivate` переведён в read-only
  режим: он только читает месяц/год и обновляет состояние модуля. Флаг
  `mInfrastructureReady` и проверки `JournalWorksheetNeedsConfiguration` /
  `JournalStoreNeedsConfiguration` разрешают полную подготовку только для
  реально неинициализированной структуры перед явной командой. Старый
  embedded-код воспроизвёл проблему `Activating Журнал привлечения cancelled
  Excel copy-mode`; после staging и рабочего импорта тест вернул
  `activation-copy=PASS`. Рабочая книга импортирована поверх актуального
  состояния с backup
  `CreateOrderBackups/attraction-journal-installed-20261208-230129/CreateOrder.before-attraction-journal-install.xlsm`
  (SHA до импорта `1B5483A208D56526B4DFF266FE3185AC3EAD5482D4726FC76B08B0CD8AD3365D`);
  новый SHA `430A09E48C9ECC421D0014D856B78D9ED3073C108A2F7A7294AE3B55BBD3B0F2`.
  Визуальный owner-retest и rollback injection остаются `NOT_RUN`.

- **2026-12-08 — компактная пользовательская лента, согласованный вариант 1,
  реализована и импортирована:** в `resources/customUI14.xml` и рабочей книге
  оставлены ровно пять групп в порядке `Приказы по ДСО` → `Рапорты и справки`
  → `Отдельные надбавки` → `Данные и сервис` → `На испытании`. Удалён старый
  контейнер `Другие документы`; `Основной приказ` и `Приказ за риск` оставлены
  крупными верхнеуровневыми DSO-командами, рапорт получил явные пункты `Рапорт
  на ДСО`/`Рапорт на выплату за риск`, а `Журнал → ДСО` сохранён как компактное
  меню из четырёх операций. Справочники временно показывают скрытый лист типов
  выплат и возвращают его в скрытое состояние при уходе, Save или Close.
  Кандидат `Trash/operator-surface-variant1-20261208-024116/CreateOrder.variant1-candidate.xlsm`
  имеет SHA-256 `3F7506CA39949C157BCD60550876400BBBD67327E4D065CE9C1838957ED25019`.
  Рабочий импорт выполнен в закрытую `CreateOrder.xlsm` с backup
  `CreateOrderBackups/attraction-journal-installed-20261208-221613/CreateOrder.before-attraction-journal-install.xlsm`
  (backup SHA `56A852CE619BBB984B7F2593D7ACD8020A1149C055DB9BDF39F77FA0F82B9082`);
  итоговый SHA `58603574E0C83BE427EB52192B789762AA807D71BCD26FBD5C492E66EEC54D0D`.
  `RIBBON_CLARITY_OK`, `ATTRACTION_JOURNAL_TEST_OK`, `VBE_FULL_COMPILE_OK`,
  `COM_DEEP_VERIFY_ALL_OK` и четыре legacy export-smoke прошли на рабочей книге.
  `SOURCE_VERIFIED=PASS`, `TEST_VERIFIED=PASS`, `MIGRATION_VERIFIED=PASS`,
  `UI_VISUAL_VERIFIED=NOT_RUN`; rollback injection и независимый архитектурный
  verdict остаются `NOT_RUN`/`PENDING`. Полный чистый повторный release-gate
  report отсутствует: первый gate дошёл до исправленной BOM-проблемы Ribbon,
  второй запуск был прерван до отчёта.

- **2026-12-08 (промежуточный этап до варианта 1) — операторский интерфейс журнала упрощён:** лист `Журнал привлечения`
  оставлен обычной рабочей вкладкой книги; управляющие shapes с листа удаляются
  и больше не создаются. Отдельные Ribbon-команды открытия/создания журнала
  убраны. В существующей группе `Документы` оставлено компактное меню
  `Операции журнала` с добавлением сотрудников, preview, подтверждением и
  отменой preview. В рабочей книге сохранены видимыми только `ДСО`,
  `Выплаты_Без_Периодов`, `Штат`, `Настройки`, `Зачисление` и `Журнал
  привлечения`; технические реестры, включая `PaymentCaps`, скрыты без удаления.
  Итоговый импорт с backup `CreateOrderBackups/attraction-journal-installed-20261208-011020/CreateOrder.before-attraction-journal-install.xlsm`
  завершён `stagingReport=OK|EMPTY|workingReport=OK|EMPTY`; SHA книги
  `6169E2E3F918FD876F5689FE3417C020B9B9B598DCC777C88CAFC7734FD68BDB`.
  Адресные тесты Ribbon/журнала и полный Verify `Trash/release-gate-20261208-011259/report.md`
  завершены с `exit=0`; `manual-owner-gate=WARN` только из-за `-SkipManual`.
  Визуальная проверка владельцем и rollback injection остаются `NOT_RUN`.

- **2026-12-06 — финальное состояние электронного журнала и ремонт `Print_Area` (`piscine/attraction-journal-20261206`):** реализованы `mdlAttractionJournal`, `mdlAttractionJournalRibbon`, document-модуль `Журнал привлечения`, лист `ЖурналДанные`, локализационные ключи Ribbon и безопасный установщик `tools/Install-AttractionJournalSafe.ps1`. Журнал хранит записи по `год + месяц + точный личный номер`, поддерживает `+`/`1` и `О`/`К`/`Б`/`Н`, точный поиск по `Штат`, preview и подтверждаемый перенос месяца в `ДСО` с сохранением дат за границей месяца, `B:C:D` и формул правее `AZ`; очистка месяца требует явного действия. Старый прямой Word-маршрут `Список привлечения` не изменён. Финальный импорт в закрытую рабочую книгу: backup `CreateOrderBackups/attraction-journal-installed-20261206-185125/CreateOrder.before-attraction-journal-install.xlsm`, backup SHA-256 `8E63E7AD0E7D39CD4023605CAA6D87F1DA669A8A805EDE18B0F76B7AEBD80AD7`, итоговый SHA-256 `36D136605D0C12A9BAF454F1F76BE38F81D05B1B950D315A232C6575870A045F`, installer output `stagingReport=OK|EMPTY|workingReport=OK|EMPTY`. Исправлен повторяющийся конфликт имён Excel: удалён только дубликат `Print_Area` журнала, добавлена `RemoveJournalPrintAreaNames` в `SetPrintSettings`; `ДСО` и `_xlnm.Print_Area` журнала сохранены. Полный Verify `Trash/release-gate-20261206-185209/report.md` завершён `exit=0`: `source-book-sync`, `openxml-probe`, `attraction-journal`, `ribbon-clarity`, старый Word-маршрут и `full-acceptance` — `PASS`; `manual-owner-gate=WARN` только из-за `-SkipManual`. Адресный rollback injection и ручная визуальная проверка остаются `NOT_RUN`; текущий статус: `MIGRATION_VERIFIED=true`, `SOURCE_VERIFIED=true`, `TEST_VERIFIED=true`, `UI_VISUAL_VERIFIED=not_run`, `LIVE_DEPLOY_VERIFIED=false`.

- **2026-11-28 — центрирование всех пользовательских форм по активному монитору и компактная компоновка мастеров (`feature/ui-centering-compact`):**
  - В `mdlHelper.bas` добавлены Win32 API-функции (`#If VBA7`, `MonitorFromWindow`/`GetMonitorInfoA`/`GetDeviceCaps` DPI scaling/`SystemParametersInfoA` fallback) и процедуры `GetActiveMonitorWorkAreaPoints`, `CenterUserFormOnMonitor`, `ResizeAndCenterUserForm`.
  - Все 12 форм (`frmEnrollmentWizardV2`, `frmPersonnelActionWizardV2`, `frmDataIntegrityCenter`, `frmPersonnelHistoryCenter`, `frmGroupedPersonnelOrderWizard`, `frmAttractionPeriodsWordWizard`, `frmSearchFIO`, `frmSelectEmployee`, `frmAbout`, `frmLicenseActions`, `frmEnrollmentWizard`, `frmPersonnelActionWizard`) центрируются по рабочей области активного монитора при `Initialize` и первом `Activate` (через `mdlHelper`, без прямого переопределения геометрии в `.frm` и без повторного сдвига при ручном перетаскивании), плюс `StartUpPosition = 2 'CenterScreen'` в заголовках `.frm`.
  - В `CreateOrder.xlsm` через `tools/Compact-AndCenterUiFormsSafe.ps1` (backup `CreateOrderBackups/ui-center-compact-20261128-153336/CreateOrder.before.xlsm`, новый SHA-256 `B037A71CF2A0D117B73779EF8CEA2CE86C4F3DC1F05931841577431A9838190E`) скомпонованы `frmEnrollmentWizardV2` (`Inside=813.75x597.75` вместо `867.75x772.5`, 5 кнопок в 1 ряд, расширенная `pgEmployee`, сжатые `pgDocs`/`pgMonthly`/`pgOneTime`/`pgPreview`) и `frmPersonnelActionWizardV2` (`Inside=758.25x588`, убраны пустые зоны `62–68 pt` в `pgTransfer`/`pgExclusion`/`pgPreview`, меню `fraActionMenu` подгоняется к `492x326`).
  - Проверены `0` перекрытий во всех `.layout.csv`, `Test-UiCenteringAndCompactLayoutSafe.ps1` (`PASSED: UI_CENTER_COMPACT_OK`), `Test-EnrollmentWizardV2Designer.ps1` (`300 manifest rows`), `Test-EnrollmentWizardV2Logic.ps1` (`OK`), `Test-ComCompileAndLegacyExportsSafe.ps1` (`VBE_FULL_COMPILE_OK`), `Test-StageBUiSafe.ps1` (`STAGE_B_UI_TEST_OK`) и `Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` (`exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`, 25/25 `PASS`, отчёт `Trash/release-gate-20261128-153813/report.md`).

- **2026-11-28 — завершены Wave 1 и Wave 2 Stage B (модернизация UI, читаемость и подсказки) на ветке `feature/stage-b-ui-improvements`:**
  - Внедрены дизайн-система `Segoe UI`/палитра Stage B и интерактивные улучшения в 5 форм (`frmDataIntegrityCenter` 5-кол. `lstFindings`, `frmPersonnelHistoryCenter` 5-кол. `lstTimeline` с кликом/двойным кликом/`Enter`, `frmGroupedPersonnelOrderWizard` чекбокс-выбор `lstEvents` + `btnSelectAll`/`btnClearSelection` + `FormatGroupedOrderReportForUi`, `frmPersonnelActionWizardV2` кликабельный 4-кол. `lst_search_matches` + `WriteValues` перед загрузкой состояния, `frmEnrollmentWizardV2` выравнивание `btnClose.Height=28` и `ControlTipText`-подсказки форматов), добавлены русские `getScreentip`/`getSupertip` на все 50 элементов в `resources/customUI14.xml`, синхронизированы `935` ключей `Localization` и добавлен `FormatAttractionErrorsForUser` в `mdlAttractionPeriodsWordExport.bas` без изменения машинных контрактов.
  - Исправлены COM/скриптовые баги Wave 2: запись `FontName`/`FontSize`/`FontBold` в `Set-ControlTypography`, проверка `FontName` в `Test-StageBUiSafe.ps1` и `Test-*Designer.ps1`, `NumberFormat='@'` для `=`-строк локализации, `[float]`-приведение высоты формы, порядок COM-освобождения кнопок, дедупликация `Export-BaselineFormLayoutCsv` и вызов `WriteValues` в `frmPersonnelActionWizardV2.frm`.
  - Импорт выполнен в закрытую `CreateOrder.xlsm` с экспортом `.frm`/`.frx`/`.layout.csv`; финальный SHA-256 книги — `6E994D4C49CCC06D28FE654640759C01553CFDCFD5635939ED960D041F3B36AD`, финальная резервная копия — `CreateOrderBackups/stage-b-ui-upgrade-20261128-150215/CreateOrder.before-stageb-ui.xlsm` (ранние Wave 2 backup: `20261128-134213`, `20261128-145311`).
  - После финального импорта пройдены: `Upgrade-StageBUiFormsSafe.ps1` (`STAGE_B_UI_UPGRADE_OK|locKeys=935`), `Test-StageBUiSafe.ps1` (`STAGE_B_UI_TEST_OK|csvFiles=6;visibleControls=423|STAGE_B_PROBE_OK|tips=10`), `Test-RibbonClarity.ps1` (`RIBBON_CLARITY_OK|groups=5|ids=69|actions=44|primaryAttraction=first`), `Test-ComCompileAndLegacyExportsSafe.ps1` (`VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0`, `COM_DEEP_VERIFY_ALL_OK`), `Test-BugfixRemediationSafe.ps1` (`BUGFIX_REMEDIATION_OK`) и полный Release-Gate Verify `Trash/release-gate-20261128-150448/report.md` (`exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`, 25/25 автопроверок `PASS`, `manual-owner-gate = WARN` при `-SkipManual`). При проверке утечек Excel/Word процессов не осталось (`0 EXCEL`, `0 WINWORD`). `SOURCE_VERIFIED=true`, `TEST_VERIFIED=true`, `MIGRATION_VERIFIED=true`, `UI_VISUAL_VERIFIED=partial`, `LIVE_DEPLOY_VERIFIED=false`.

- **2026-11-28 — выполнена и внедрена ремедиация 7 дефектов и разметки `frmEnrollmentWizardV2`:** исправлены кириллица (`mdlHelper`, `frmAbout`), фильтр `"ВСЕ"` (`frmDataIntegrityCenter`), поддержка `DocumentEventLinks` (`mdlPersonnelHistoryCenter`), граница столбца `52` (`AZ`) на листе `ДСО` (`mdlDataValidation`, `Лист1 (ДСО).bas`, `mdlHelper`), очистка COM/Word-ошибок и `On Error GoTo 0` (`mdlRiskExport`, `mdlMainExport`, `mdlWordImport`, `mdlRaportExport`, `mdlSpravkaExport`, `modActivation`), монотонная генерация ID в пределах секунды (`mdlPersonnelEvents`) и наложения разметки `frmEnrollmentWizardV2` (`tools/Fix-EnrollmentWizardV2LayoutSafe.ps1` + `Export-EnrollmentWizardV2Designer.ps1`, `0` пересечений в `.layout.csv`, `300` строк, `58` изменений геометрии). Все модули/формы импортированы в закрытую `CreateOrder.xlsm` (SHA-256 `B2C5F161FB55459646A5DF84C748A7F22D9E0B1B7B159A01F08B5A18136D389E`); backup `CreateOrderBackups/bugfix-remediation-20261128-124904/CreateOrder.before-bugfix.xlsm` (и backup экспорта V2 `CreateOrderBackups/enrollment-designer-v2-bugfix-layout-20261128-125025/CreateOrder.owner-layout.xlsm`). Пройдены `Test-EnrollmentWizardV2Designer.ps1`, `Test-EnrollmentWizardV2Logic.ps1`, `Test-BugfixRemediationSafe.ps1`, `Test-PersonnelHistoryCenterSafe.ps1`, `Test-DataIntegrityCenterDesigner.ps1`, глубокая проверка `Test-ComCompileAndLegacyExportsSafe.ps1` (`VBE_FULL_COMPILE_OK`, 4 Word-экспорта через COM с `ComDialogWatchdog` без утечек `EXCEL`/`WINWORD`), статический аудит `59` VBA-файлов и всех `.ps1` (`0` ошибок) и полный Verify `Trash/release-gate-20261128-125453/report.md` (`exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`, `manual-owner-gate = WARN` из-за `-SkipManual`). `modActivation.GetPublicExpiryDate` (`31.12.2026`) оставлен без изменений как открытое решение владельца. `SOURCE_VERIFIED=true`, `TEST_VERIFIED=true`, `MIGRATION_VERIFIED=true`, `UI_VISUAL_VERIFIED=partial`, `LIVE_DEPLOY_VERIFIED=false`.

- **2026-11-05 — текущий релиз выпущен в корень проекта:** из локальной `CreateOrder.xlsm` после полного `Release`-gate собран [CreateOrder_Release_20261105_000409.xlsm](../CreateOrder_Release_20261105_000409.xlsm), SHA-256 `17EF2C449CC73199847F9E410C5C7AD4CAD31BBAB50D9F314474C6125BED1A3D`; рядом размещён утверждённый `Список 2.docx` с SHA-256 `AB978CAEE840A13961CDD7BCC06A87A3FFCCFF7C6B1DACEDE4589F4515D53364`. Отчёт `Trash/release-gate-20261104-235724/report.md`: `exit=0`, source/book sync, все автоматические тесты, Open XML и Excel read-only — PASS; `manual-owner-gate` — WARN из-за `-SkipManual`. Backup: `CreateOrderBackups/release-gate-20261104-235724/CreateOrder.xlsm.before-release-gate.xlsm`. `SOURCE_VERIFIED=true`, `TEST_VERIFIED=true`, `MIGRATION_VERIFIED=true`, `BUILD_VERIFIED=true`, `UI_VISUAL_VERIFIED=partial`, `LIVE_DEPLOY_VERIFIED=false`.
- **2026-11-04 — реальная ошибка переполнения шаблона устранена, календарный порядок закреплён и изменения повторно импортированы:** после предыдущего отчёта на реальной книге воспроизведён `-2147220185` / «В согласованном шаблоне изменилась структура таблицы»: в `ДСО` было 22 строки, а в `Список 2.docx` — 21 демонстрационная строка. Причина была в недостаточном тесте на двух людях и жёстком использовании строк шаблона как лимита. `mdlAttractionPeriodsWordExport` теперь удаляет demo-строки в рабочей копии, сохраняет обычный семиколонный якорь и добавляет строки перед ним; месячные блоки и строки людей строятся динамически, строки людей не разрываются между страницами. Коллекция месяцев явно сортируется по календарному `start`, поэтому январь идёт перед февралем, май перед июнем, а декабрь перед январём следующего года. Кнопка по-прежнему сразу создаёт DOCX по `Список 2.docx`, без `InputBox` и `frmAttractionPeriodsWordWizard`; период сканируется из `ДСО!E:AZ`, helper-блок `ZY` игнорируется, ручная дата правее `AZ` блокирует выпуск. Focused тест `Trash/attraction-periods-word-20261104-230526/` включает `dynamic-template-capacity` и проверки порядка; реальный embedded export `Trash/repro-embedded-order-20261104-231549/` и Word render `Trash/repro-embedded-order-20261104-231549/render-word/` прошли. Full Verify `Trash/release-gate-20261104-230702/report.md` завершён `exit=0`. Backup последнего импорта: `CreateOrderBackups/attraction-periods-installed-20261104-230623/CreateOrder.before-attraction-periods-install.xlsm`; текущий SHA-256 книги `20B9E1DDB827DA1076212E3E4965E6F7A4D6E91758CDB9EAB784716E2CE2D86D`. `SOURCE_VERIFIED=true`, `TEST_VERIFIED=true`, `MIGRATION_VERIFIED=true`, `BUILD_VERIFIED=true`, `UI_VISUAL_VERIFIED=partial`, `LIVE_DEPLOY_VERIFIED=false`; ручное нажатие владельцем остаётся отдельным gate.

- **2026-11-04 — групповой «Список» привлечения реализован и импортирован:** добавлены `mdlAttractionPeriodsWordExport`, `frmAttractionPeriodsWordWizard`, локализация и отдельная Ribbon-кнопка `attractionListExport` в `docsGroup`; действующая команда `Рапорт` не менялась. Источник — `ДСО!E:AZ` (24 пары), ФИО/звание — `Штат`; дата считается одними сутками, интервалы инклюзивны, разрывы сохраняются, пересечения дедуплицируются с предупреждением, служебные формулы и текст правее `AZ` игнорируются, а ручная дата правее `AZ` блокирует выпуск. Утверждённый `ОбразцыДокументов/Список 2.docx` сохранён по SHA-256 `AB978CAEE840A13961CDD7BCC06A87A3FFCCFF7C6B1DACEDE4589F4515D53364`; в Word меняются таблица и один абзац периода, задача фиксирована как «Выполнение задач СВО в пункте постоянной дислокации», служебный/утверждающий/подписной текст шаблона сохраняется. Таблица расширяется динамически относительно demo-прототипа, исходный шаблон не перезаписывается. `DocumentRegistry.EventID` остаётся пустым, `SourceType=DSO`, статус пишется только после DOCX.
- **2026-11-04 — Ribbon приведён к понятной иерархии и импортирован:** `resources/customUI14.xml` теперь содержит 5 верхнеуровневых групп — «Документы», «Выплаты», «Кадры», «Импорт и отчёты», «Проверка и сервис». «Список привлечения» стоит первой крупной кнопкой; связанные вторичные действия собраны в «Другие документы», «Операции выплат», «Надбавки», «Операции зачисления», «Кадровые действия», «Отчёты» и «Сервис». Существующие `id`, `onAction` и обработчики сохранены; `tools/Test-RibbonClarity.ps1` подтвердил 5 групп, 69 уникальных ID, 44 обработчика и локализацию; `Test-PersonnelRibbonSafe.ps1` и полный Verify `Trash/release-gate-20261104-224137/report.md` завершились успешно. Post-import check подтвердил встроенный XML и 10 подписей, включая «Проверка и сервис». Нативное визуальное открытие изменённой ленты в Excel после последнего импорта не выполнялось, поэтому `UI_VISUAL_VERIFIED=partial`; live/deployment/store-доказательств нет.
- **Доказательства 04.11.2026:** focused и post-import `tools/Test-AttractionPeriodsWordSafe.ps1` — `ATTRACTION_PERIODS_WORD_OK`, форма — `ATTRACTION_FORM_OK`; полный Verify `Trash/release-gate-20261104-160541/report.md` — `exit=0`, формальный Release `Trash/release-gate-20261104-161858/report.md` — `exit=0`. Реальная закрытая книга импортирована после staging с backup `CreateOrderBackups/attraction-periods-installed-20261104-155908/CreateOrder.before-attraction-periods-install.xlsm`; release `CreateOrderReleases/CreateOrder_Release_20261104_162525.xlsm`, SHA-256 `387CF724E4723285896B4B32EF09E4681FDE7932A1A00016CD00092D5A8B157E`, release-backup `CreateOrderBackups/release-gate-20261104-161858/CreateOrder.xlsm.before-release-gate.xlsm`, сопровождается шаблоном с утверждённым SHA. Word PDF/PNG визуально просмотрен; нативная Excel-форма вручную не открывалась, поэтому UI visual gate остаётся частичным. Бумажный журнал не импортируется и автоматически не сверяется; live/deployment/store доказательств нет.

- **2026-09-06 — очищен подтверждённый тестовый контур:** read-only манифест зафиксировал 85 строк (15 `Employees`, 15 `PersonnelEvents`, 29 `PersonnelStateSnapshots`, 1 `PaymentAssignments`, 5 `DocumentRegistry`, 5 строк `Зачисление`) и сохранённое тестовое состояние `EnrollmentForm`. После резервной копии `CreateOrderBackups/data-cleanup-20260906-173500/CreateOrder.before-data-cleanup.xlsm` строки удалены каскадно снизу вверх, orphan-ссылки обработаны, а три существующих тестовых DOCX перемещены в `Trash/data-cleanup-20260906-173500/files`. Защищённые справочники не затронуты. `Invoke-RealPersonnelIntegritySafe.ps1` дал `findings=0; errors=0; warnings=0`, повторный dry-run — 0 строк; финальный Verify `Trash/release-gate-20260906-173720/report.md` завершён `exit=0`. Сценарий очистки и манифест: `.spec/tasks/cleanup-test-personnel-data-2026-09-06.md`, `tools/Cleanup-TestPersonnelData.ps1`; P6 по-прежнему ждёт owner gate. Коммит `9aed9b9` создан на `main` и отправлен в `origin/main`; visual/owner gate остаётся отдельным ручным этапом.

- **2026-09-06 — исправление P5-Q2/Q5:** визуальная проверка группового DOCX на пяти перемешанных событиях выявила повторяющиеся заголовки `§1, §2, §1, §3, §2`. В `mdlGroupedPersonnelOrderExport.ReadGroupedEvents` добавлена финальная перегруппировка коллекции: категории идут по первому появлению, события внутри категории — в порядке строк `PersonnelEvents`, каждый `§` непрерывен. Регрессионный `tools/Test-GroupedPersonnelOrderSafe.ps1` теперь проверяет заголовки, состав/порядок сотрудников и локальную нумерацию. До исправления тест падал, после исправления полный `Release -SkipManual` завершился `exit=0`; релиз `CreateOrderReleases/CreateOrder_Release_20260906_165426.xlsm` (SHA-256 `0E104DE08360575F023ACF722185F13645F4A4631E2B5D30088A028B0131B3D7`), backup `CreateOrderBackups/release-gate-20260906-164832/CreateOrder.xlsm.before-release-gate.xlsm`. P6 по-прежнему ждёт письменного owner gate по НПА.

- **2026-08-29/30 — P2, P3, P4 и P5 полностью завершены технически:** установлен read-only сканер `mdlPersonnelDataIntegrity`, design-time `frmDataIntegrityCenter`, локализация и Ribbon-кнопка. `tools/Test-PersonnelDataIntegritySafe.ps1` завершился `PERSONNEL_DATA_INTEGRITY_OK` (clean=0, corrupt categories покрыты, schema finding, нулевая мутация); до отдельной очистки реальная книга диагностически давала 8 baseline findings (6 ошибок, 2 предупреждения), после очистки 06.09.2026 — 0 findings. Единый `tools/Invoke-CreateOrderReleaseGate.ps1` реализует Verify/Release; Verify и Release P5 завершились exit 0, негативные fixtures остановились с exit 20/10, релиз проверен Open XML и Excel read-only. P4 добавил read-only `mdlPersonnelHistoryCenter`, форму `frmPersonnelHistoryCenter` с 16 статическими контролами, локализацию/Ribbon и безопасные явные действия. P5 добавил `mdlGroupedPersonnelOrderExport`, design-time `frmGroupedPersonnelOrderWizard`, отдельную кнопку Ribbon, строгую валидацию и grouped DOCX; в `frmEnrollmentWizardV2` добавлено мгновенное обновление подсветки после ввода основания. Backup P2: `CreateOrderBackups/data-integrity-center-installed-20260829-220800`; P3/P5: `CreateOrderBackups/release-gate-20260830-030504`; P4: `CreateOrderBackups/personnel-history-center-installed-20260829-234654`; актуальный релиз: `CreateOrderReleases/CreateOrder_Release_20260830_031131.xlsm` (SHA-256 `6145731EE72A6456E4670470E4E5BACBBA05693E9A4DEDCD1F852E65D446F29C`). P6 остаётся на owner gate.
- **2026-08-30 — решение владельца P5-Q1:** `C:\Users\Nachfin\Desktop\ОбразецПриказа_распознан.pdf` подтверждён как утверждённый образец P5; его SHA-256 зафиксирован в `.spec/tasks/p5-grouped-personnel-order.md`. Весь PDF принят как эталон отображения: шапка, кадровой блок, блок надбавок, основание и подпись. Версия/дата владельцем не указана; код и книга не изменялись.
- **2026-08-30 — решение владельца P5-Q2:** `ENROLLMENT`, `TRANSFER` и `EXCLUSION` допускаются в одном документе, но отдельными `§` для каждой присутствующей аналогичной категории; внутри `§` идут отдельные подпункты сотрудников (пример: `§1` зачисления, `§2` перемещения, `§3` увольнения; отсутствующие категории не создают пустой параграф). Выплаты разных сотрудников никогда не объединяются; особые достижения ограничены 100%, водительская надбавка начисляется сверх этого лимита, контрактное 60%-ное основание хранится отдельно. Код и книга не изменялись.
- **2026-08-30 — решения владельца P5-Q4/Q5/Q6/Q7/Q8:** выбранная выплата без обязательного основания подсвечивается и блокирует общий экспорт до исправления или снятия выбора; невыбранная выплата не проверяется; различия выплат между сотрудниками не являются ошибкой; макрос читает сохранённые строки таблицы в порядке их заведения; параграфы получают номера по первому появлению категории, сотрудники внутри `§` сохраняют порядок ввода; каждый документ начинается с `§1`, сотрудники нумеруются 1, 2, 3…; сначала событие сохраняется в реестре, затем макрос собирает приказ; выбран безопасный формат `PERSONNEL_GROUPED_ORDER`/`EXPORTED` с первым `EventID` в legacy-поле и всеми связями в `DocumentEventLinks`; готовый DOCX визуально проверяет и печатает оператор. Owner gate P5 закрыт; P6 остаётся отдельным будущим этапом. Реализация P5 завершена, код/формы импортированы в закрытую книгу после backup.
- **2026-08-29 — P2.1 начат и закрыт спецификацией:** создан `.spec/tasks/p2-business-data-integrity.md` с read-only контрактом Finding (`Severity`, `Category`, `EntityType`, `EntityID`, `Message`, `SuggestedAction`), каталогом проверок связности всех кадровых реестров, fixture/severity-матрицей и запретом автоисправления. Следующий шаг — `mdlPersonnelDataIntegrity.bas` и безопасный disposable-тест P2.2; рабочая книга пока не изменялась.
- **2026-08-29 — P1.5/P1.6 реализованы и импортированы:** `frmPersonnelActionWizardV2` теперь строит transient preview до записи: «Сохранить» открывает `pgPreview`, `ConfirmConfirmationPreview` — единственная точка записи, `CancelConfirmationPreview` очищает draft без мутаций, duplicate-confirm идемпотентен, stale draft сбрасывается, экспорт разрешён только после `SAVED`. Установщик обновляет существующую UserForm через очищенный `CodeModule.AddFromString` без `Attribute`-строк и сохраняет ручную геометрию/`.frx`; синтаксическая ошибка на `Attribute` устранена. Рабочий импорт выполнен после staging и backup `CreateOrderBackups/personnel-action-v2-installed-20260829-202814/CreateOrder.before-personnel-action-v2-install.xlsm`; owner geometry экспортирована с `geometryChanges=5` и backup `CreateOrderBackups/personnel-action-v2-owner-layout-20260829-202943`. Designer-test, preview smoke, V2 E2E, кадровая регрессия, ribbon и полный acceptance (`ACCEPTANCE_SMOKE_OK`) зелёные; P3–P6 ещё не начинались. Визуальное открытие preview остаётся рекомендуемой ручной проверкой владельца.

- **2026-08-29 — P1.3 реализован и импортирован:** добавлен чистый `CreateOrder.xlsm.modules/mdlPersonnelOrderText.bas`, который формирует общий DTO/text model для кадрового preview и индивидуального Word. `mdlPersonnelActionPreview` вкладывает модель в `order_projection.text_model`; `mdlPersonnelEventOrderExport` использует её через новые model-based renderers, сохраняя API экспорта и запись только в финальном export. V2 E2E построил preview до SaveAction и подтвердил точное совпадение общего transfer core text с DOCX; P1.2 read-only test также зелёный. Связанные модули установлены в рабочую книгу после staging и backup `CreateOrderBackups/personnel-action-preview-installed-20260829-182928/CreateOrder.before-personnel-action-preview-install.xlsm`. Следующий шаг — owner gate P1.4 (решения по design-time preview); P2–P6 не начинались.

- **2026-08-29 — P1.4 design-time экран предпросмотра подготовлен:** через Excel Designer добавлена третья страница `pgPreview` в `mpAction` и read-only/multiline блоки `txt_preview_before`, `txt_preview_after`, `txt_preview_payments`, `txt_preview_warnings` с кнопками `btnPreviewConfirm`/`btnPreviewCancel`. Всего 80 manifest-строк; существующие имена, типы и контейнеры не менялись, runtime `Controls.Add`/геометрия отсутствуют. Добавлены локализационные ключи `personnel.preview.*` в `ModuleLocalization.bas` и лист `Localization`; после ручной компоновки владельца экспорт зафиксировал `geometryChanges=5`. Решения владельца: отдельная MultiPage, только существенные строки, after=before — предупреждение. P1.5 подключён отдельной верхней записью; следующий шаг — P1.6.

- **2026-08-29 — P1.2 реализован и импортирован:** добавлен `CreateOrder.xlsm.modules/mdlPersonnelActionPreview.bas` с публичным `BuildPersonnelActionPreview(draftValues)`. Builder без записи читает текущее состояние/активные назначения, строит before/after, детерминированный diff, прогноз выплат, предупреждения, counts и `order_projection`; вызовы сохранения, создание листов и runtime-геометрия отсутствуют. `tools/Test-PersonnelActionPreviewSafe.ps1` прошёл на disposable copy для TRANSFER/EXCLUSION/invalid draft с неизменными шестью кадровыми реестрами. `tools/Install-PersonnelActionPreviewSafe.ps1` выполнил staging и рабочий импорт после закрытия Office и backup `CreateOrderBackups/personnel-action-preview-installed-20260829-181811/CreateOrder.before-personnel-action-preview-install.xlsm`; post-install smoke зелёный. P1.3 выполнен следующим этапом; UI двухфазного подтверждения ещё не подключён.

- **2026-08-29 — P1.1 закрыт спецификацией предпросмотра:** `.spec/tasks/p1-personnel-action-confirmation.md` фиксирует поля TRANSFER/EXCLUSION, transient draft, diff и выплаты, запрет записи до подтверждения, Word-согласованность, UI-состояния и приёмочную матрицу. Код, книга и релиз не менялись; следующий шаг — P1.2, чистый builder preview без записи.

- **2026-08-29 — подготовлен подробный runbook P1–P6 для исполнения Luna:** `.spec/tasks/createorder-p1-p6-luna-implementation-runbook-2026-08-29.md` разбивает ближайшую очередь на малые задачи с точными файлами, границами записи, адресными проверками, безопасным импортом и документационным чекпойнтом. P1–P4 готовы к последовательному началу; P5 заблокирован до утверждённых образцов Word и правил группировки; P6 — до утверждённых НПА, ролей и матрицы переходов. План не меняет VBA или рабочую книгу.

- **2026-08-29 — P0 завершён, `frmPersonnelActionWizardV2` активирована:** владелец разрешил закончить этап на текущей базовой компоновке; экспорт подтвердил 68 элементов, две страницы и 0 изменений геометрии. Две рабочие точки `mdlPersonnelEvents` переведены на V2; V1 сохранена как UserForm Type 3 для отката. Пройдены active-V2 designer-test, V2 E2E с двумя DOCX, прямая V1-регрессия, ribbon-тест и полный acceptance (`ACCEPTANCE_SMOKE_OK`). Встроенный модуль совпадает с исходником. Меню, перемещение и исключение визуально открыты read-only без сохранения данных. Резервная копия: `CreateOrderBackups/personnel-action-v2-activated-20260829-161815/CreateOrder.before-personnel-action-v2-activation.xlsm`. Следующий этап — P1 только по отдельной команде; косметическую геометрию V2 владелец может править позже вручную.

- **2026-08-29 — текущий релиз выпущен и технически проверен:** `CreateOrderReleases/CreateOrder_Release_20260829_160203.xlsm` создан штатным `Build-Release.ps1`. Исправлены две релизные проблемы: новые `tools/*.ps1` теперь имеют UTF-8 BOM и вычисляют дефолтные пути после `param`, а ZIP-пересборка использует Open XML-разделитель `/` вместо `\`. Полный acceptance дал `ACCEPTANCE_SMOKE_OK`; V2, кадровые, тарифные, ФИЗО-, медальные, UI и ribbon-проверки прошли. Релизный файл содержит обязательные Open XML-части, не имеет путей с обратными слэшами и открыт Excel read-only (29 листов, 61 VBA-компонент). Состав закоммичен и отправлен в GitHub коммитом `0a49f52`. Этот релиз является снимком до последующей активации кадровой V2 в P0.

- **2026-08-29 — зафиксирован ближайший план улучшений:** создана приоритетная очередь `.spec/tasks/createorder-improvement-priorities-2026-08-29.md`: P0 — завершение и активация `frmPersonnelActionWizardV2`, P1 — подтверждение «до → после», P2 — центр целостности, P3 — единый release gate, P4 — центр истории/документов, P5 — групповой приказ, P6 — жизненный цикл НПА и симулятор правил. P0 завершён; P1–P6 не начаты. Ближайший горизонт ограничен P1–P4; P5–P6 заблокированы до утверждения образцов и юридических правил.

- **2026-08-29 — подготовительный этап `frmPersonnelActionWizardV2`:** создана design-time UserForm с 68 уникальными элементами, отдельными контейнерами рабочего мастера и меню и страницами `pgTransfer`/`pgExclusion`. К статическим контролам подключены поиск, загрузка, сохранение, защита от несохранённых изменений и Word-экспорт; runtime `Controls.Add` и присваивания геометрии отсутствуют. На этом этапе форма была установлена рядом с V1, а маршрутизация временно оставалась на V1. Последующая активация и итоговая QA зафиксированы отдельной верхней записью P0.

- **2026-08-28/29 — legacy-БИК и индивидуальные кадровые приказы исправлены и внедрены:** пустой результат справочника `BANK` больше не очищает непустой БИК старой карточки; полный legacy-resave завершился успешно. `TRANSFER`/`EXCLUSION` получили фактические дату/номер, общую настраиваемую шапку/подпись, реквизиты снимков, даты, ВУС, тариф, оклады и заполненные сведения отпусков/матпомощи. В форме исключения эти три поля доступны оператору и не перекрывают кнопки; ключи находятся в `ModuleLocalization` и строках 651–653 листа `Localization`. Адресный DOCX-тест и полный acceptance прошли после финального импорта; оба приказа отрендерены и просмотрены без наложений/обрезаний. Финальная резервная копия: `CreateOrderBackups/personnel-order-legacy-bik-fixed-20260829-034731/CreateOrder.before-personnel-order-legacy-bik-fix.xlsm`. Обязательных действий по этим дефектам нет; групповые/единые приказы остаются отдельным расширением.

- **2026-08-28 — базовая сквозная кадровая приёмка после V2 пройдена:** в изолированной копии книги создан тестовый сотрудник `QA E2E Employee`; `frmEnrollmentWizardV2` выполнила зачисление и экспорт Word, `frmPersonnelActionWizard` — перемещение и исключение с двумя дополнительными Word-приказами. Все три файла существуют, не пусты, связаны с событиями в `DocumentRegistry` и визуально просмотрены в Word при 100% без наложений/обрезаний. После исключения `Employees.IsActive = NO`. Материалы теста изолированы в `Trash\qa-e2e-personnel-v2-20260828\run-20260828-203911\`; рабочая `CreateOrder.xlsm` и реальные данные не изменялись. Расширенная проверка выше уточняет остающиеся дефекты.

- **2026-08-28 — дизайнерская `frmEnrollmentWizardV2` подключена и принята:** владелец завершил основную ручную компоновку; экспорт сохранил 300 элементов и семь страниц, зафиксировав 79 изменений геометрии без изменений имён/иерархии. К статическим контролам подключены 167 связей бизнес-логики и 133 локализуемые подписи; `Controls.Add` и runtime-присваивания геометрии отсутствуют. Рабочие маршруты `mdlEnrollmentWorkflow`/`mdlRibbonHandlers` переведены на V2, V1 оставлена резервной. До и после импорта полный acceptance завершился `ACCEPTANCE_SMOKE_OK`; post-install проверки V2, V1-регрессия и тарифная проверка зелёные. Live-проверка подтвердила открытие и переключение вкладки «Ежемесячные выплаты» с ручной компоновкой без сохранения данных. Резервная копия перед активацией: `CreateOrderBackups/enrollment-designer-v2-installed-20260828-185918/CreateOrder.before-enrollment-designer-v2-activation.xlsm`. Обязательных технических шагов V2 нет; будущие косметические правки выполняются в дизайнере без изменения `(Name)`, затем повторяются экспорт и проверки.

- **2026-08-28/29 — регрессия мастера зачисления полностью закрыта:** исправлены шкала ФИЗО 80/90/100, локализация, самовосстановление листов, прокрутка дополнительных выплат, восстановление флажков legacy-блоков, номера строк «Иных выплат» и сохранение legacy-БИК при пустом справочном результате. Усиленный полный acceptance завершён `ACCEPTANCE_SMOKE_OK` после финального импорта.

- **Безопасная уборка временных артефактов (внедрено, 09.08.2026):** из корня проекта перенесены 14 одноразовых папок `_tmp_*` автоматических VBA-проверок и пустая устаревшая `old_form_modules`. Архив расположен в `Trash\2026-08-09_test-sandboxes`; внутри есть список материалов и инструкция восстановления. Рабочие исходники, `CreateOrderBackups`, релизы, `tmp`, `workbook-modules`, шаблоны и отдельный `antigravity_glm_mcp` не менялись. Карта назначения каталогов: `docs/WORKSPACE_LAYOUT.md`. Следующий шаг — только при отдельном решении владельца определить сроки хранения старых резервных копий; автоматического удаления нет.

- **Подгонка ширин по визуальной приёмке (внедрено и проверено, 19.07.2026):** в `CreateMonthlyPage` все поля `%` ужаты до 28 px (`CTRL_PERCENT_WIDTH` 52→28), комбобоксы секретности/классности/ФИЗО — до 96 px (`CTRL_PARAM_WIDTH` 136→96), комбобокс медали — до 120 px (`CTRL_PARAM_ACHIEVEMENT_WIDTH` 174→120), поле «% / сумма» медали — до 36 px (`FRA430_COL_RIGHT_AMOUNT_WIDTH` 70→36), поле «Номер приказа» — до 160 px (`CTRL_DOC_WIDTH` 192→160), строка «Премия» опущена со 114 на 126 (`FRA727_ROW3_CHK_TOP`). Колонки (Left) не двигались. Логика не изменилась. `Test-EnrollmentCompactUiSafe.ps1` (`0,477 с`) и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены; форма импортирована как UserForm Type 3 с резервной копией `CreateOrderBackups\enrollment-compact-ui-installed-20260719-221145\CreateOrder.before-enrollment-compact-ui.xlsm`. Подписи чекбоксов (через лист `Localization`) и расположение колонок (Left) не правились — следующий раунд по запросу владельца.

- **Вынос геометрии в константы (внедрено и проверено, 19.07.2026):** в начале `frmEnrollmentWizard.frm` добавлен блок из 47 `Private Const` (`FRA727_LEFT`, `FRA727_TOP`, `FRA727_HEIGHT`, `FRA430_LEFT`, `CTRL_PERCENT_WIDTH`, `CTRL_PARAM_WIDTH`, `FRA430_COL_DATE`, …) — геометрия двух фреймов ежемесячных выплат теперь задаётся семантическими именами. Тело `CreateMonthlyPage` переписано так, что каждое магическое число в вызовах `AddPageFrame`/`AddPageCheckBoxT`/`AddPageTextBoxT`/`AddPageComboBoxT`/`AddLabelToPage` заменено на соответствующую константу; логика и визуальная геометрия не изменились. Все 31 присваивание проверены скриптом `tools/verify_geometry.py` — побайтовое совпадение с исходными числами. `Test-EnrollmentCompactUiSafe.ps1` (`0,492 с`) и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены; форма импортирована как UserForm Type 3 с резервной копией `CreateOrderBackups\enrollment-compact-ui-installed-20260719-214443\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — владелец правит числовые константы в начале `frmEnrollmentWizard.frm` для будущих визуальных корректировок.

- **Корректировка сетки выплат №430дсп и чистка рабочего дерева (внедрено и проверено, 19.07.2026):** фрейм №727 уменьшен 184→168, фрейм №430дсп увеличен 152→174 и сдвинут 248→232; контролы ФИЗО/«Особые достижения» подняты на 8 пунктов, поля даты и номера приказа о медали вынесены в отдельную строку (126) и расширены до читаемой ширины. Все размеры и отступы по-прежнему задаются программно в `CreateMonthlyPage`; ручное визуальное редактирование UserForm не используется. Из корня проекта удалены три устаревших `.bas` (`ModuleLocalization.bas`, `mdlPersonnelEvents.bas`, `mdlPersonnelEventOrderExport.bas`); их содержимое уже сохранено в `CreateOrder.xlsm.modules/` (актуальная версия) и `tmp/old_form_modules/` (исторический снимок). Папка `tmp/` добавлена в `.gitignore`. Установщик `Install-EnrollmentCompactUiSafe.ps1` создал резервную копию `CreateOrderBackups\enrollment-compact-ui-installed-20260719-174833\CreateOrder.before-enrollment-compact-ui.xlsm`, прошёл preflight (`Test-EnrollmentTariffReferenceSafe.ps1` и `Test-EnrollmentCompactUiSafe.ps1` — `0,559 с`), импортировал форму как UserForm Type 3 и сохранил книгу. После импорта оба теста повторно пройдены (`Test-EnrollmentCompactUiSafe.ps1` — `0,492 с`, новая проверка вложенных контролов подтвердила отсутствие обрезаний). Следующий шаг — ручная визуальная приёмка мастера зачисления оператором без Computer Use.

- **Компактная сетка ежемесячных выплат №727/№430дсп (внедрено и проверено, 18.07.2026):** вкладка «Ежемесячные выплаты» переразмечена в плотную сетку: у каждой надбавки процент расположен рядом с её названием, размеры полей рассчитаны на значения до `100%`, а выпадающие списки не растягиваются на фрейм. Классность перенесена из №430дсп в фрейм №727; её запись теперь также относится к преамбуле №727 в Word (`MO_727`). В №430дсп остались контракт, автоматический 1–4 тариф, ФИЗО и достижения/медали. Только для вкладки выплат включена штатная вертикальная прокрутка MSForms, автоматически рассчитывающая высоту содержимого; внешние API-перехватчики колеса мыши намеренно не используются. Пройдены `Test-EnrollmentTariffReferenceSafe.ps1` и `Test-EnrollmentCompactUiSafe.ps1` (0,543 с), форма и модуль сразу импортированы в `CreateOrder.xlsm`. Резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260718-130310\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — ручная проверка визуальной сетки оператором.

- **Нормативные разделы Word и обязательный предзапуск (внедрено и проверено, 18.07.2026):** по образцу `ОбразецПриказа_распознан.pdf` результативная часть теперь строится самостоятельными блоками: полная преамбула №727 + только его выплаты; полная преамбула №430дсп + только его выплаты; затем самостоятельные иные НПА по полю «Приказ / пункт». Персональное подтверждение хранится только для тех выплат, где оно нужно, и печатается рядом с конкретной выплатой. Автоматический 1–4 тариф подтверждающего документа не требует. В установщик добавлен предзапуск двух изолированных тестов до открытия `CreateOrder.xlsm`; пробник ловит ошибки и возвращает их текстом. Пройдены `Test-EnrollmentTariffReferenceSafe.ps1` и `Test-EnrollmentCompactUiSafe.ps1` (0,543 с); исходники импортированы сразу. Резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260718-121402\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — ручная сверка Word с утверждаемой формой.

- **Автоматический 1–4 тариф и компактные вкладки (исправлено и внедрено, 16.07.2026):** выбор разряда 1–4 автоматически включает `std_tariff_enabled`, иной разряд — выключает; ручной флажок скрыт, на форме остаётся наблюдаемый результат с процентом. Льготная выслуга вынесена из №727, включена по умолчанию и формирует отдельный Word-абзац. Поля индивидуальных оснований льготной выслуги, надбавки по должности, особых условий и 1–4 тарифа удалены из формы, очищаются при сохранении и не выводятся в Word. Две вкладки переразмечены в компактную сетку; нижние поля документов подняты. `Test-EnrollmentCompactUiSafe.ps1` (0,500 с) и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены, включая разряды 1 и 5. Исходники сразу импортированы в `CreateOrder.xlsm`; резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-011503\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — обычная ручная проверка формы без Computer Use.

- **Обрезание вкладок и основания выплат (исправлено и внедрено, 16.07.2026):** фреймы «Прибытие и предписание», «Рапорт и регистрация», «Кадровые даты», а также блоки оснований №727/№430дсп увеличены, поэтому не обрезают нижние поля. Индивидуальное основание включённой выплаты теперь не только сохраняется и проверяется, но и дописывается в соответствующий абзац Word как «Основание выплаты: …»; выключенная выплата его не выводит. Пройдены `Test-EnrollmentCompactUiSafe.ps1` (0,475 с) и `Test-EnrollmentTariffReferenceSafe.ps1`, в том числе проверка основания ФИЗО в предпросмотре. Исходники сразу импортированы в `CreateOrder.xlsm`; резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-004650\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — ручная проверка оператора без Computer Use.

- **Управляемые документы и нормативная сетка выплат (внедрено и проверено, 16.07.2026):** документы и даты мастера разделены на фреймы. Флажки прибытия/предписания и рапорта/регистрации отключают проверку, очищают соответствующие значения из записи и не допускают их в Word. Фреймы оснований поясняют связь с выплатами: текст основания используется только при включённой выплате. Надбавка 1–4 тарифных разрядов показана и выводится в группе №430дсп; секретность — в №727. Дата и номер приказа о медали помещаются внутри фрейма. `Test-EnrollmentCompactUiSafe.ps1` и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены, включая проверку отсутствия отключённых данных в Word-предпросмотре. Изменения сразу импортированы в `CreateOrder.xlsm`; резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-003558\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **Чистый справочник и необязательные реквизиты (внедрено и проверено, 16.07.2026):** `EnrollmentReferenceData` больше не получает копии должностей, ВУС, разделов и частей из «Штата»: устаревшие `POSITION`, `VUS`, `SECTION` и `MILITARY_UNIT` очищаются, а сам код их импорта удалён. В справочнике остаются только расчётные/справочные значения. На первой вкладке убрана дублирующая «Воинская часть». Паспортный и банковский блоки включаются отдельными флажками: выключенный пустой блок не препятствует Word, включённый требует полное и корректное заполнение. `Test-EnrollmentCompactUiSafe.ps1` подтвердил очистку и загрузку за 0,502 с; `Test-EnrollmentTariffReferenceSafe.ps1` — оба режима валидации. Проверенные модули немедленно импортированы в `CreateOrder.xlsm`; резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-000859\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — обычная ручная проверка оператора без Computer Use.

- **Справочник окладов на 01.10.2025 (внедрено и проверено, 15.07.2026):** в `EnrollmentReferenceData` заполнены 50 тарифных разрядов (`14 330–64 473 ₽`) и 15 общевойсковых званий от рядового до полковника (`7 166–18 629 ₽`). Основание значений: постановление Правительства РФ №464 в редакции №1390 (коэффициент 1,076) и приложения №2/№3 к приказу МО РФ №727. `SeedCurrentContractSalaryReferenceData` заполняет только пустой `Amount`, поэтому ручная корректировка оператора сохраняется. Подготовка самого справочника удаляет дубли и не синхронизирует его со «Штатом». В рабочей книге проверены 50/50 тарифов и 15/15 званий; резервная копия импорта: `CreateOrderBackups\enrollment-compact-ui-installed-20260715-234144\CreateOrder.before-enrollment-compact-ui.xlsm`. Следующий шаг — пользовательская проверка автоподстановки выбранных звания и разряда.

- **Группировка выплат по приказам и немодальная карточка (внедрено, 15.07.2026):** ежемесячные выплаты визуально разделены фреймами приказа МО РФ №727 и МО РФ №430дсп; контрактная надбавка 430дсп находится в своём блоке. Для иных выплат оператор указывает приказ/пункт или приказ/основание, и этот реквизит попадает в Word-текст. `OpenEnrollmentForm` и открытие выбранной строки показывают `frmEnrollmentWizard` немодально, поэтому можно перейти на лист `EnrollmentReferenceData`, изменить `Amount` и вернуться без закрытия карточки. Поставляемые числовые значения окладов не выдумываются: в `Штат` их нет, внешние данные расходятся по периодам индексации. Установщик импортирует также `mdlEnrollmentOrderExport`; резервная копия установки: `CreateOrderBackups\enrollment-compact-ui-installed-20260715-232704\CreateOrder.before-enrollment-compact-ui.xlsm`. Проверки `Test-EnrollmentCompactUiSafe.ps1` и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены.

- **Компактный мастер зачисления и производительность (внедрено и изолированно проверено, 15.07.2026):** `frmEnrollmentWizard` переразмечен без вертикальной прокрутки на всех семи вкладках; документы, даты, основания, иные выплаты и предварительный просмотр сгруппированы компактно. Путь созданного Word показывается на вкладке проверки. `mdlEnrollmentWorkflow` кэширует подготовку инфраструктуры на сеанс и перед синхронизацией очищает дубли `EnrollmentReferenceData`; это устраняет повторный рост тысяч одинаковых строк и связанную задержку открытия. Поиск окладов по рангу и тарифному разряду проверен с заполненным `Amount`; в текущей книге суммы пусты, поэтому форма показывает конкретную причину вместо безмолвного пустого поля. После закрытия Excel исходники безопасно импортированы в `CreateOrder.xlsm`; резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260715-224706\CreateOrder.before-enrollment-compact-ui.xlsm`. Повторные `tools/Test-EnrollmentCompactUiSafe.ps1` (0,531 секунды) и `tools/Test-EnrollmentTariffReferenceSafe.ps1` пройдены на обновлённой книге. Спецификация: `.spec/tasks/enrollment-compact-performance-2026-07-15.md`.

- **Компактные кадровые формы (внедрено в `CreateOrder.xlsm`, 15.07.2026):** `frmPersonnelActionWizard` для перемещения и исключения показывает только смысловые блоки и короткие поля дат. Оператор ищет сотрудника по фрагменту ФИО, личному, табельному или внутреннему номеру; с двух символов совпадения появляются автоматически, а единственную карточку загружает кнопка. Текст основания сохраняется только явной командой, пишется в `PersonnelEvents.BasisText` и включается в Word; закрытие несохранённой изменённой формы требует подтверждения. Устранена ошибка `Invalid outside procedure`: `.frm` имел LF-окончания и импортировался как стандартный модуль; теперь используется CP1251/CRLF и импорт подтверждён как `UserForm` Type 3. Инфраструктура кадровых реестров подготавливается один раз за сеанс. Спецификация: `.spec/tasks/personnel-action-wizard-usability-2026-07-15.md`; проверки: `tools/Test-PersonnelActionWizardSafe.ps1`, `tools/Test-PersonnelRibbonSafe.ps1`.

- **Уточнение интерфейса зачисления (внедрено в `CreateOrder.xlsm`, 15.07.2026):** размеры ФИЗО обновлены по последнему согласованию: `SECOND=80%`, `FIRST=90%`, `HIGH=100%`. В карточку и Word добавлен БИК: оператор выбирает банк из `EnrollmentReferenceData` (тип `BANK`), а БИК берётся из столбца размера. Паспортные и банковские реквизиты разделены, технические листы скрываются от обычной навигации, действия формы сокращены до проверки, сохранения, Word-экспорта и пакетного продолжения. В справочник внесены общевойсковые звания от рядового до полковника; дальнейшие звания оператор добавляет вручную. Оклады не подставились на скриншоте потому, что `Amount` в справочнике пусты; значения не выдумываются. После безопасного импорта подтверждены поля БИК, уровни ФИЗО и скрытие технических листов. Спецификация: `.spec/tasks/enrollment-operator-clarity-2026-07-15.md`.

- **Проверка Д89 (исправлено и проверено, 15.07.2026):** `mdlZP12Validation` больше не использует номер листа для доступа к штату: он находит лист строго по имени `Штат`. Это устраняет ложные `IDENTITY_NOT_FOUND` после добавления служебных листов. `Test-ZP12Validation.ps1` изолирован от основной книги: VBA импортируется только во временную копию `_tmp_zp12_validation_test`. Двухпроходный сценарий прошёл с ожидаемыми статусами `NEW=7`, `OPEN=4`, `RESOLVED=3`; модуль импортирован в `CreateOrder.xlsm`, резервная копия — `CreateOrderBackups\zp12-staff-sheet-name-20260715-202041\CreateOrder.before-zp12-staff-sheet-name.xlsm`.

- **Медали в мастере зачисления (реализовано, 14.07.2026):** поле «Особые достижения / медаль» читает справочник `ACHIEVEMENT`; четыре подтверждённых медали выбираются из списка, а размер 30/20/20/10% только подставляется. Дата и реквизиты приказа о награждении обязательны; они передаются в текущее кадровое состояние для срочного назначения до дня перед первой годовщиной. `tools/Test-EnrollmentMedalReferenceSafe.ps1` создаёт изолированное зачисление и подтверждает перенос кода, даты и реквизитов в `EmployeeCurrentState`; также пройдена полная регрессия `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`). Визуальная приёмка отложена по запрету пользователя на Computer Use.
- **Аудит замечаний по мастеру (14.07.2026):** создана `.spec/tasks/enrollment-operator-ui/acceptance-matrix.md`: реализация и доказательства для чистой карточки, справочников, проверок, групп выплат, ФИЗО, медалей, мобилизации, оснований, дополнительных выплат и единого кадрового входа. Остатки ограничены только явно неутверждёнными процентами и визуальной приёмкой, которая ждёт отдельного разрешения пользователя.
- **Краткие подписи ранга и разряда (14.07.2026):** операторская форма показывает стандартные звания сокращённо и разряды как `1 т.р.`. Полный код воинского звания сохраняется в записи и применяется в Word, сокращение существует только для интерфейса. Поиск оклада теперь принимает и код разряда, и краткое отображаемое название; пройдены `tools/Test-EnrollmentTariffReferenceSafe.ps1` и полный `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`).

- **Операторский интерфейс зачисления (базовая визуальная приёмка, 15.07.2026):** создана спецификация `.spec/tasks/enrollment-operator-ui/`. Обычное открытие мастера очищает черновик; уже сохранённая строка открывается только через отдельную команду. Убрано визуальное поле-дубликат «Признак контракта»; категория службы хранится как единое поле, а основание названо «Основание службы / контракта». Звание, категория службы, ВУС, штатная должность, раздел, воинская часть, тарифный разряд, классность, ФИЗО и секретность стали комбинируемыми полями с вводом. Добавлен лист `EnrollmentReferenceData`: при первом обращении в сеансе он синхронизирует уникальные звания, ВУС, должности и части из `Штат`, но оператор может править/отключать строки. Оклады и проценты классности/ФИЗО/секретности в карточке доступны только для чтения и берутся из справочника. Для подтверждённого «2 уровня» ФИЗО в справочник внесены 15%. Ежемесячные выплаты сгруппированы по МО № 727 и МО № 430дсп, разовые выплаты отделены от реквизитов, а дополнительные выплаты получили список видов с возможностью ручного ввода. Новая карточка показывает стандартные флажки и параметры выплат сразу по настройкам, но персональные данные и документы остаются пустыми. Вкладка оснований поясняет назначение полей; предпросмотр объясняет статус, замечания, выплаты и оба текста приказа. Валидация блокирует неверные даты, ИНН, СНИЛС, серию/номер паспорта и код подразделения. Повторная инициализация формы при `Show` устранена. 15.07.2026 в открытой рабочей книге без сохранения подтверждены чистое открытие мастера, вкладки/справочные поля и безопасная навигация к перемещению и исключению; до сохранения экспорт приказа отключён. Сквозное создание тестовых записей и Word-файлов намеренно не выполнялось.
- **Безопасный импорт VBA:** `.bas` содержит экспортную строку `Attribute VB_Name`, но перед `CodeModule.AddFromString` она должна быть вырезана. Неверный импорт 14.07.2026 вызвал `Syntax error` в VBE; рабочая книга восстановлена из резервной копии `CreateOrderBackups/operator-ui-20260714-213200/`, затем `mdlEnrollmentWorkflow` загружен с очисткой строки и скомпилирован. Не повторять прямой `AddFromString` над полным содержимым `.bas`.
* **Версия:** 1.7.9 (Licensing Localization)
* **Текущий статус:** Стабильно. Реализованы базовый поток зачисления, групповые выплаты и первый слой кадровых событий: журналы, снимки состояния, назначения выплат и API перемещения/исключения.
* **В работе:**
  - Кадровые события и движок надбавок: реализованы `mdlPersonnelEvents`, `mdlPersonnelAllowanceRules`, `mdlPersonnelEventOrderExport` и рабочий лист `PersonnelEventInput` для `TRANSFER`/`EXCLUSION`. При сумме оснований пункта 2 свыше 100% Word выводит верхний абзац о пределе 100% и ниже все исходные основания с их процентами. Для `MOBILIZED` действует отдельная фиксированная выплата 158 000 ₽ по подтверждённому Указу № 788.
  - В рабочую книгу импортирована карточка истории `mdlPersonnelHistory` и создан лист `PersonnelHistory`: поиск по внутреннему ID, личному номеру и точному ФИО, отображение событий, назначений и Word-документов по неизменяемым реестрам. Сквозной тест пройден после импорта.
  - В рабочую книгу импортирован `mdlStaffLinking` и создан лист `StaffLinkReview`: точный личный номер формирует только кандидата, а связь `LINKED` требует явного `CONFIRM` и повторной проверки. Кадровая история и назначения при связывании не меняются.
  - `PersonnelEventInput` теперь поддерживает `ENROLLMENT`: создаётся внутренний ID при пустом значении, сохраняются пустой снимок до/после, карточка, состояние и назначенные выплаты. Сквозной тест подтверждает создание ровно одной карточки и одного события.
  - Успешный `mdlPersonnelEventOrderExport` регистрирует Word-файл и переводит связанное событие в `EXPORTED`; эта связка проверена сквозным тестом.
  - Корректировка кадрового события выполняется через `corrects_event_id`: создаётся новая строка с новыми снимками, исходная строка получает `CORRECTED`, а исторические значения не изменяются.
  - Из `PersonnelHistory` можно выбрать сохранённый `EventID` и запустить `PreparePersonnelHistoryCorrection`: команда проверяет принадлежность события карточке, подготавливает форму новой корректировки и не создаёт запись до явного сохранения.
  - Текущее состояние хранит условия, влияющие на надбавки (ФИЗО, спорт, медаль, дату и реквизиты приказа о награждении, водительское и контрактное основания); пустая форма не стирает прежнее значение, а подготовка корректировки подставляет его для проверки оператором.
  - Добавлен безопасный `ResetPersonnelEventInput`: он очищает только пользовательские значения кадровой формы и не создаёт события или изменяет служебные реестры.
  - Для подтверждённой связи со `Штат` доступно явное действие `SYNC`: после повторной сверки личного номера и ссылки обновляет только звание, должность и воинскую часть текущего состояния и пишет аудит в `StaffStateSyncLog`; кадровые события, снимки и назначения не изменяются.
  - `PersonnelHistory` показывает аудит `StaffStateSyncLog` в отдельном разделе открытой карточки. Эта запись не смешивается с кадровыми событиями и не используется для экспорта Word.
  - В книгу импортирован `mdlLegalActs` и создан `LegalActInput`: вводит новые версии НПА в `LegalActs`, не допускает перезапись существующего ActID и не содержит предположительных реквизитов для 158 000 ₽.
  - В книгу импортирован `mdlEnrollmentEventLink`: существующий Word-приказ зачисления вручную, но строго по EventID, регистрируется как `ENROLLMENT_ORDER` и переводит событие зачисления в `EXPORTED`.
  - В книгу добавлены `PaymentRules`, `PaymentRuleInput` и `mdlPaymentRuleCatalog`. Ввод создаёт только версии-черновики и не подключает правило к расчёту без подтверждённого НПА.
  - Добавлена `PaymentCaps`; расчёт пункта 2 читает подтверждённый предел 100% группы `SPECIAL_ACHIEVEMENTS_P2` из таблицы, а не из числовой константы.
  - Добавлены `PositionClassification`, `PositionClassificationInput` и `mdlPositionClassification` для ручной проверяемой классификации должностей; черновики не меняют расчёт выплат.
  - Переданная выписка приказа №430дсп разобрана в `.spec/tasks/enrollment-allowance-rules/source-analysis-430.md`; правила из неё пока не считаются автоматически утверждёнными для реализации.
  - Подтверждённое правило для `MOBILIZED`: отдельная ежемесячная социальная выплата 158 000 ₽ активируется по Указу Президента РФ от 02.11.2022 № 788; порядок осуществления связан с приказом МО РФ от 19.12.2022 № 780. Она не входит в процентные лимиты, а произвольный ввод `ActID` не подменяет предустановленное основание. Уровень ФИЗО `SECOND` создаёт назначение 15%. Четыре медальные надбавки 10/20/30% действуют один год со дня приказа о награждении и требуют его даты и реквизитов.
  - Word-проект кадрового события выводит отдельные вводные абзацы для выплат по приказу МО № 727, приказу МО № 430дсп и Указу № 788; строки из разных актов не смешиваются.
  - В кадровом событии хранятся реквизиты образца приказа: даты сдачи, принятия и вступления в обязанности, место убытия, материальная помощь и статусы отпусков. Проверяется хронология дат; заполненные данные выводятся в Word.
  - Единый краткий статус проекта ведётся в `docs/PROJECT_STATUS.md`. После каждой содержательной задачи обязательны обновления этого файла, `Active State` и `Log`.
  - Приёмочные сценарии не завершают пользовательские процессы Office: `Test-PaymentsEnrollmentAcceptance.ps1` и `Test-FIODeclension.ps1` прекращают запуск с понятным сообщением, если Excel или Word уже открыт.
  - Единый вход в кадровые действия установлен в `CreateOrder.xlsm` 14.07.2026: команды ленты открывают зачисление, `frmPersonnelActionWizard` для перемещения и исключения и историю. Сохранение и экспорт выполняются внутри контекстного мастера, а не отдельными командами ленты. Перед очисткой ленты создана копия `CreateOrderBackups/personnel-ribbon-cleanup-20260714-010821/CreateOrder.before-personnel-ribbon-cleanup.xlsm`; см. `.spec/tasks/personnel-unified-wizard/`.
  - Уточнение 14.07.2026: в ленте остаётся единая кнопка «Открыть кадровые действия», открывающая пользовательское меню выбора сценария. Оператор не пользуется `Alt+F8` и не видит технические команды. Меню и мастера вызывают внутренние процедуры только через собственные кнопки. Исправлена гонка инициализации: форма получает режим меню до построения элементов. Рабочая книга обновлена с копиями `CreateOrderBackups/personnel-actions-menu-20260714-225829/CreateOrder.before-personnel-actions-menu.xlsm` и `CreateOrderBackups/personnel-actions-menu-init-20260714-230601/CreateOrder.before-menu-init-fix.xlsm`; адресные тесты кадрового мастера и ленты пройдены. Визуальную приёмку новой точки входа не выполнять без отдельного разрешения пользователя.
  - Ручная проверка в открытой рабочей книге 14.07.2026 подтвердила меню «Кадровые действия», запуск «Мастера зачисления», а также открытие форм «Кадровое перемещение» и «Исключение из списков». В формах доступны загрузка состояния, сохранение, формирование приказа (до сохранения отключено) и закрытие. Проверка была только навигационной: формы закрыты без ввода, поэтому записи кадровых реестров и документы не изменялись.
  - Для продолжения без истории чата создан подробный снимок состояния `docs/SESSION_HANDOFF_2026-07-14.md`: реализованные компоненты, правила надбавок, результаты ручной и автоматической проверки, известные ошибки и точный следующий E2E-сценарий. Следующее действие требует согласия пользователя на создание тестовых записей и Word-файлов.
  - Повторная регрессия 14.07.2026 при закрытом Office подтверждена: `Test-PersonnelEvents.ps1`, `tools/Test-PersonnelActionWizardSafe.ps1`, `tools/Test-PersonnelRibbonSafe.ps1`, полный `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`) и `Test-FIODeclension.ps1` (`RESULT: PASS`) завершились успешно. Полной проверке зачисления требуется около 120 секунд; прежняя остановка через 120 секунд была ограничением запуска, а не ошибкой теста.
  - Исправлен жизненный цикл исключённого сотрудника: `EnsureEmployee` синхронизирует столбец `Employees.IsActive` из снимка состояния. После `EXCLUSION` карточка получает `NO`; обновлён модуль импортирован в `CreateOrder.xlsm` с копией `CreateOrderBackups/employee-active-status-20260714-200420/CreateOrder.before-employee-active-status.xlsm`. Расширенный тест мастера проверяет `ENROLLMENT → TRANSFER → EXCLUSION`, оба Word-проекта и статус карточки.
  - Мастер зачисления подключён к кадровому журналу: при сохранении создаются карточка, снимки, `ENROLLMENT` и текущее состояние, повторное сохранение той же карточки возвращает исходный `EventID`. При штатном экспорте Word-файл автоматически регистрируется как `ENROLLMENT_ORDER`, событие получает `EXPORTED`; успех показан в строке статуса без дублирующего `MsgBox`. Изолированная проверка подтвердила весь мост, а регрессия 14.07.2026 прошла полностью.
  - Полная E2E-проверка рабочей книги завершена 14.07.2026 на согласованных тестовых данных: `ENROLLMENT` `EVT-20260714-202648-0261`, `TRANSFER` `EVT-20260714-204518-8488` и `EXCLUSION` `EVT-20260714-204523-0689`. Все три Word-файла существуют и зарегистрированы в `DocumentRegistry`; документы содержат ФИО, итоговая карточка `EMP-20260714-202648-3285` имеет `IsActive = NO`. Копия до сценария — `CreateOrderBackups/actual-e2e-20260714-204516/`.
  - Улучшение импорта рапортов (mdlWordImport). Добавлен интерактивный запрос текста основания (номера приказа/распоряжения) с автоматическим внесением в колонку "Основание" (D) листа ДСО для всех импортированных сотрудников.
  - Licensing v2 (Time-Bomb & Admin Panel); Self-Healing Architecture — автоматическое восстановление структуры книги. См. `.spec/tasks/self-healing/`.
  - File-Based Activation Flow: `CreateOrder.xlsm` умеет сохранять файл-запрос на активацию и загружать файл-ответ, а `CreateOrderLicenseGenerator.xlsm` умеет загружать запрос и выпускать ответный файл лицензии.
  - Локализация UI: `ModuleLocalization.bas` и лист `Localization` теперь являются единым источником текстов для форм лицензирования и поисковых форм.

## 3. Архитектурные решения (ADR)
* [2025-12-28] Используем кодировку Windows-1251 для всех файлов кода (кроме документов .md).
* [2025-12-28] Формы храним в формате .frm, бинарные файлы .frx не редактируем руками.
* [2025-12-28] Используем Spec-Driven Development (Spec -> Plan -> Code).

## 3.1. AI Factory / Pipeline Notes
* **Plan First:** Для новой фичи или заметного изменения сначала обязателен этап обсуждения/планирования, и только после согласованного плана разрешается реализация.
* **Branch First:** Перед началом новой фичи или нового самостоятельного change-set обязательно создавать отдельную рабочую ветку от актуального `main`. Не делать feature-реализацию прямо в `main`.
* **Merge Discipline:** Если изменения в ветке проходят проверку без ошибок, их нужно обязательно коммитить в этой ветке и только потом вливать обратно в `main`. Следующее изменение снова начинается с новой ветки.
* **Release Protection:** Не использовать `DPB -> DPx` как основной механизм `Unviewable Project`. На практике Excel показывает `contains invalid key 'DPx'`, предлагает recovery и затем все равно загружает проект. Текущая рекомендуемая схема релиза: штатный пароль на VBA-проект + `Ghost Modules`.
* **Build-Release:** `xl/vbaProject.bin` нельзя патчить через перекодировку всего файла в текст и обратно. Это повреждает OLE-стрим и дает repair/recovery-поведение. Патчинг релиза должен быть только byte-level и только по ASCII-сигнатурам фиксированной длины.
* **Ribbon Sync:** Недостаточно изменить только `resources/customUI14.xml` или только `.bas`-исходник. После добавления кнопки на ленту нужно синхронизировать и `customUI14.xml`, и callback-модуль (`mdlRibbonHandlers`) внутрь `CreateOrder.xlsm`, иначе кнопка видна, но не работает.
* **Workbook Verification:** После изменений в Ribbon или модулях, которые импортируются в книгу, проверять не только файлы в репозитории, но и содержимое самой `CreateOrder.xlsm`.
* **Document Modules:** `ThisWorkbook`/`ЭтаКнига` и worksheet-модули Excel нельзя переносить тем же пайплайном, что `bas/cls/frm`. Если экспортированный файл document-модуля загрузить как обычный модуль, Excel вставляет в код служебные строки `VERSION 1.0 CLASS`, `BEGIN`, `MultiUse = -1`, что ломает компиляцию (`Expected: end of statement`). Для document-модулей использовать только адресную запись кода в существующий компонент или `VbaModuleManager.importDocumentModule`.
* **Scripting.Dictionary:** Нельзя класть объектные ссылки в `Scripting.Dictionary` через `dict(key) = obj` для сценариев позднего связывания. Для объектов использовать `dict.Add key, obj`, иначе возможны runtime-ошибки `438 Object doesn't support this property or method`.
* **Validation Flow:** Если строка сотрудника однозначно разрешается хотя бы по одному идентификатору, валидация должна продолжать сбор всех доступных ошибок по строке. Полный early-exit допустим только для конфликтующих идентификаторов, дублей в `Штат` или полной невозможности разрешить сотрудника.
* **Safe Merge/Release:** Если рабочее дерево грязное и содержит посторонние изменения пользователя, merge в `main` и сборку релиза выполнять через отдельный чистый `git worktree`, чтобы не утянуть лишние файлы в push или в релиз.
* **Word Placeholder Limit:** Для Word COM нельзя полагаться на `.Find.Replacement.Text` для произвольных строк. При длинных значениях Word выбрасывает `Слишком длинный строковый параметр`. Длинные и потенциально длинные плейсхолдеры нужно вставлять через `Range`/`InsertAfter` кусками фиксированной длины.
* **Word Process Isolation:** Batch-экспорт не должен цепляться к уже открытому пользовательскому `Word.Application` и тем более не должен завершать все `WINWORD.EXE` через WMI. Для фоновой генерации документов использовать отдельный экземпляр Word и закрывать только его.

## 4. Карта модулей (Module Map)

 *каталог workbook-modules - МОДУЛИ листов
 *каталог resources - customUI14.xml - пользовательская лента команд

### 4.1. Основные модули экспорта документов
* `mdlMainExport.bas` — Экспорт основного приказа с заполнителями.
* `mdlRaportExport.bas` — Экспорт рапортов в Word по шаблонам.
* `mdlSpravkaExport.bas` — Экспорт справок о нахождении в зоне СВО.
* `mdlRiskExport.bas` — Формирование приказа о надбавке за риск (2% в день).
* `mdlFRPExport.bas` — Формирование Excel-отчётов: ДСО и ФРП Риск.
* `mdlUniversalPaymentExport.bas` — Универсальный экспорт надбавок, включает массовый импорт сотрудников.
* `mdlPersonnelOrderText.bas` — Чистая общая модель существенного текста кадрового preview и индивидуального Word-экспорта.

### 4.2. Модули работы с данными
* `mdlDataImport.bas` — Импорт данных на лист "Штат".
* `mdlDataValidation.bas` — Валидация данных и проверка периодов.
* `mdlPaymentValidation.bas` — Валидация надбавок без периодов.
* `mdlReferenceData.bas` — Работа со справочниками системы надбавок.
* `mdlPersonnelActionPreview.bas` — Read-only before/after preview и прогноз выплат для TRANSFER/EXCLUSION до сохранения события.
* `mdlWordImport.bas` — Импорт периодов СВО из утвержденных Word-документов через HTML-конвертацию и работу с Dictionary.
* `mdlZP12Validation.bas` — Проверка внешнего шаблона Д89 по листу "Штат" с подсветкой ошибок и историей прогонов.
* `mdlOperatorWorkflowV2.bas` — Новая операторская Ribbon-поверхность, журнал-preview и шесть маршрутов пакета документов ДСО.

### 4.3. Вспомогательные и Системные модули
* `mdlHelper.bas` — Общие функции, поиск по личному и табельному номеру.
* `mdlRibbonHandlers.bas` — Обработчики событий пользовательской ленты (Ribbon).
* `modActivation.bas` — Лицензирование и активация.
* `MdlBackup.bas` — Создание резервных копий (снапшотов) проекта.

### 4.4. Пользовательские формы (UserForms)
* `frmSearchFIO.frm` — Автоматизированный поиск и внесение периодов.
* `frmSelectEmployee.frm` — Форма выбора сотрудника с поиском по ФИО и номерам.
* `frmAttractionTransferPreview.frm` — Операторский preview строк журнала, переход к ошибке и явный пропуск.
* `frmAttractionJournalNumberList.frm` — Многострочный ввод личных номеров с preflight-сводкой перед добавлением в журнал.
* `frmDsoDocumentPackage.frm` — Выбор маршрутов документов ДСО, папки, формата дат и повтор ошибок.

## 5. История изменений (Log)

- **2026-12-20 — зафиксировано отложенное направление нормализованного архива
  периодов ДСО:** создана спецификация
  `.spec/tasks/dso-period-registry-backlog-2026-12-20.md`. В ней описаны цель,
  предполагаемая модель «одна запись = один сотрудник + один интервал»,
  переходная совместимость с `ДСО!E:AZ`, защита области правее `AZ`, план
  миграции, проверки всех Word-маршрутов и критерии будущей приёмки. Статус
  оставлен `BACKLOG / DEFERRED / NOT_IMPLEMENTED`; код, книга и ближайший
  пользовательский маршрут не изменялись.

- **2026-12-19 03:49 — финальный автоматический gate и безопасный импорт
  operator workflow v2:** после независимого read-only аудита исправлены
  восстановление `ScreenUpdating`/`DisplayAlerts`/`EnableEvents`/`StatusBar`
  в `mdlWordImport` и отзывчивые stop-checkpoints в package-циклах основного
  приказа, рапортов, справок и приказа за риск. Создан backup
  `CreateOrderBackups/operator-workflow-v2-20261219-034817/`, импортирована
  закрытая `CreateOrder.xlsm` с SHA
  `16BEF97D78931C9B1262A8CBB2CFBCAC049B949B5BBF5CD111E8332DA57FDA24`.
  `Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` дал
  `exit=0`, свежий отчёт `Trash/release-gate-20261219-034946/report.md`;
  все автоматические gates PASS, manual owner gate WARN. Остаточные ручные
  статусы не повышены автоматически.

- **2026-12-19 — исправлен маршрут массового ввода сотрудников:** нативный
  `Application.InputBox` заменён на Designer-форму
  `frmAttractionJournalNumberList`; добавлены счётчики найденных, добавляемых,
  уже присутствующих, повторных, неизвестных, неоднозначных номеров и свободных
  строк, а также invalidation preview после редактирования. Проверки
  `Test-AttractionJournalNumberListSafe.ps1`, `Test-OperatorWorkflowV2Safe.ps1`,
  `Test-JournalTransferSafety.ps1` и полный Verify
  `Trash/release-gate-20261219-022716/report.md` пройдены; основной SHA
  `CC00C0D2DE85EF571CB4371FC7EA25C66091CCDBF30144429C4309985AC70FCC` сохранён.
  Видимый disposable-run подтвердил форму и положительный перенос; exact
  negative 4+2 остаётся отдельным owner/DPI checkpoint.

- **2026-12-19 — финальный видимый UI-прогон пакетной формы:** на копии
  релизного артефакта `Trash/release-ui-20261218/CreateOrder.release-ui.xlsm`
  в обычном Excel при масштабе 100% выбраны все шесть маршрутов и нажата
  `Сформировать выбранное`. Форма вернула `Готово` по маршрутам
  `1+1+6+6+6+1=21`; все 21 файла из итогового статуса и один старый файл от
  предыдущей попытки валидны как DOCX ZIP с непустым `word/document.xml`.
  Копия закрыта без сохранения, Excel/Word-процессов не осталось; основной SHA
  `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD` не
  изменился. Поскольку запуск выполнен агентом на disposable-копии, owner-gate
  целевого DPI и ручной pipeline журнала → ДСО остаются открытыми.

- **2026-12-19 — финальный видимый сквозной disposable e2e:** одна непрерывная
  сессия обычного Excel на `Trash/owner-e2e-20261219/CreateOrder.owner-e2e.xlsm`
  прошла `СВО Макросы → Проверить журнал → Перенести в ДСО → Документы →
  Сформировать выбранное`. В форме журнала виден итог `period=2026-12`,
  `total=6`, `добавить=6`, `ошибки=0`; после подтверждения показано
  `добавлено=6`. В пакете выбраны основной приказ, рапорты и справки,
  `Месяцы словами`; форма вернула 13 результатов (`1+6+6`). Независимая
  проверка файлов: 13 валидных DOCX, `word/document.xml` присутствует,
  month-word hits=7, повторяющихся имён нет. Книга закрыта через
  `Не сохранять`, `OFFICE_PROCESSES=0`, main SHA сохранён. Это агентское
  подтверждение текущего пути, а не owner target-DPI acceptance; точный visible
  4+2 error-repair сценарий оставлен отдельным owner checkpoint.

- **2026-12-19 — финальная попытка exact J05 в видимом Excel:** на копии
  `Trash/owner-e2e-20261219-j05/CreateOrder.j05-visible.xlsm` через Ribbon
  подтверждена навигация `Журнал привлечения → 2. Заполнить журнал → Добавить
  по номерам / вставить список`. Нативное окно `Application.InputBox` в этой
  среде не стало доступно для CUA: Excel остался в `Ввод/Укажите`, шесть
  номеров и строки не появились, пакет не запускался, в output было `0` DOCX.
  Результат зафиксирован как `NOT_RUN / BLOCKED_NATIVE_MODAL`; это не подмена
  автоматического `J05_FOUR_PLUS_TWO_OK` и не visible PASS. Временная копия
  закрыта без сохранения, основной SHA не изменился.

- **2026-12-19 — performance baseline/final:** `tools/Test-JournalOperatorPipeline.ps1`
  получил опциональный `-PerformanceOutputPath` и записал 12 этапов в
  `Trash/performance-20261219/comparison.json`. Два запуска backup и два
  запуска текущей книги на сопоставимых синтетических данных показали
  `workbook_open 1899→1643.5 ms`, `journal_validation 232.5→226 ms`,
  `journal_transfer_commit 290→283 ms`, `package_export_all_routes
  12942.5→12690 ms`; ни один этап не ухудшился. Word startup variance для
  отдельных экспортов явно отмечена в статусе, скрытых процессов после тестов
  нет.

- **2026-12-18 — Ribbon-ремедиация завершена и подтверждена в основной книге:**
  автоматические group probes локализовали отказ Excel на
  `dsoDocumentPackageSplit`. У splitButton были запрещённые унаследованные
  primary-button атрибуты `getLabel/getScreentip/getSupertip`; они удалены из
  `resources/customUI14.xml`, а `tools/Test-RibbonClarity.ps1` получил
  регрессионное правило. Исправленный disposable-кандидат SHA
  `429DE62E4F923C01E42948F07EC5AC2915B9452CDF7E3CF491A4BE7302337F0F`
  показал `СВО Макросы` в Excel. После backup
  `CreateOrderBackups/operator-workflow-v2-20261218-225449/` (SHA
  `6F653F79BAF6984580970A4069E66986BF6121041D8B66921A577597ABC5D9A3`)
  исправление импортировано в закрытую `CreateOrder.xlsm`; текущий SHA
  `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`.
  `Test-RibbonClarity`, COM deep verify и полный Verify
  `Trash/release-gate-20261218-225618/report.md` завершились PASS/exit 0;
  основная книга визуально показала `СВО Макросы`. Формы/DPI и полный
  owner-visible business e2e остаются отдельным `NOT_RUN` checkpoint.

- **2026-12-18 — финальный изолированный UI-осмотр текущего SHA:** точная копия
  `Trash/manual-ui-20261218/CreateOrder.manual-ui.xlsm` была один раз открыта в
  обычном Excel. При масштабе 100% визуально подтверждены шесть Ribbon-групп,
  меню журнала, активация листа `Журнал привлечения`, splitButton шести маршрутов
  и форма `Пакет документов по ДСО` с шестью флажками, двумя форматами дат,
  папкой вывода, статусом и кнопками `Сформировать выбранное`, остановки,
  повтора ошибок, открытия последней папки и закрытия. Генерация и перенос не
  запускались; копия закрыта через `Не сохранять`. Основная книга осталась с
  SHA `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`,
  после закрытия процессов Excel/Word не осталось. Визуальный layout gate —
  `PASS`; owner-visible e2e, целевой DPI и `OWNER_ACCEPTANCE` — `PARTIAL/OPEN`.

- **2026-12-18 — callback-гипотеза отвергнута, подготовлен минимальный probe:**
  disposable-копия со статической подписью корневой вкладки также открылась
  без `СВО Макросы`; source возвращён к callback-варианту. Подготовлена копия
  с одной статической вкладкой/группой/кнопкой, SHA
  `2EB321CE7671EA573398830FE251992A325B9B054B4AE0E1F0C159F33950D4FB`.
  Её визуальная проверка не выполнена: Computer Use снова остановлен
  физическим Escape.

- **2026-12-18 — текущая видимая проверка выявила фактический Ribbon FAIL:**
  после повторного полного Verify (`Trash/release-gate-20261218-214041/report.md`,
  exit 0) открыт именно текущий `CreateOrder.xlsm` с SHA
  `6F653F79BAF6984580970A4069E66986BF6121041D8B66921A577597ABC5D9A3`.
  Screenshot и AX-дерево Excel показали лист `ДСО` и только стандартные вкладки
  `Главная` ... `Inquire`; `СВО Макросы` отсутствует. ZIP-пакет при этом содержит
  `customUI/customUI14.xml`, `application/xml` и relationship `office/2007`.
  Следовательно, причина находится дальше простого наличия ZIP-части и требует
  исправления/проверки структуры или загрузки Ribbon. Сессия оставлена с
  диалогом сохранения после физического Escape; временное состояние не
  сохранялось. Статус: `RIBBON_VISUAL_VERIFIED=FAIL`, `UI_VISUAL_VERIFIED=FAIL`.

- **2026-12-18 — нормализован content type RibbonX и выполнен повторный импорт:**
  сравнением с локальными рабочими `.xlsm` подтверждено, что для
  `customUI/customUI14.xml` нужен `application/xml`, а не vendor content type.
  `Install-OperatorWorkflowV2Safe.ps1` теперь исправляет существующий неверный
  override и проверяет `application/xml`; `Test-RibbonClarity.ps1` проверяет ту
  же инварианту. Импорт в закрытую основную книгу завершён с backup
  `CreateOrderBackups/operator-workflow-v2-20261218-211324/`, SHA книги
  `6F653F79BAF6984580970A4069E66986BF6121041D8B66921A577597ABC5D9A3`.
  Автоматический Ribbon gate PASS; финальная видимая проверка остаётся
  `NOT_RUN`, потому что Computer Use был остановлен физической клавишей Escape.

- **2026-12-18 — предыдущая попытка исправления невидимой вкладки Ribbon
  признана недостаточной:** после открытия предыдущего SHA в видимом Excel
  отображались только стандартные вкладки. ZIP-инспекция показала, что
  добавленный vendor content type не соответствует фактическим рабочим
  RibbonX-книгам на машине. Эта запись относится к промежуточному импорту
  `CreateOrderBackups/operator-workflow-v2-20261218-034556/` и SHA
  `93603C7787816517CE749A040077B8B7EEB1DD27B870FDED8FF5F651EBA95057`;
  актуальное исправление и новый импорт зафиксированы записью выше.

- **2026-12-18 — audit remediation и финальный Verify operator workflow v2:**
  добавлены команды выбора состава из `Штат`, загрузки предыдущего месяца,
  удаления выбранных строк журнала и отмены preview; открытие журнала больше не
  перезаписывает несохранённые видимые правки. `frmAttractionJournalStaffPicker`
  создан через Excel Designer. Word-import получил preview до записи и ветку
  отмены без изменения `ДСО`.
  W14 сначала воспроизведён на backup `operator-workflow-v2-20261218-020007`
  (`LEGACY_W14_REPRO|BA=02.02.2026|BB=02.02.2026`), затем исправлен и покрыт
  `tools/Test-WordImportBoundsSafe.ps1`: `WORD_IMPORT_BOUNDS_OK`, формулы и
  данные `BA:BH` сохранены, область `E:AZ` не переполнена. Пакет дополнен
  route-specific именами, default/last folder и progress; реальный focused
  тест подтвердил 21 DOCX (`1+1+6+6+6+1`).
  Последний backup закрытой книги:
  `CreateOrderBackups/operator-workflow-v2-20261218-030847/`, SHA backup
  `21227BACAE6C452F449CD2272C0100D22983A800041B096713FA9F6654CFA135`,
  текущая книга `CBBDCAAB6152D6B392400FF8AD9A5E80C982A12F11955626A02804DE6773AB2B`.
  Полный Verify `Trash/release-gate-20261218-031116/report.md` завершён
  `exit=0`; все автоматические gates `PASS`, `manual-owner-gate=WARN` только
  из-за `-SkipManual`. В отчёте сохранён отдельный `word-import-bounds` gate.

- **2026-12-18 — operator workflow v2:** реализованы и импортированы шесть
  Ribbon-групп, две Designer UserForms, адаптер предпросмотра журнала и
  пакет документов ДСО. Safe importer проверил staging и рабочую книгу;
  backup сохранён в `CreateOrderBackups/operator-workflow-v2-20261218-005836/`.
  Зафиксированы `RIBBON_CLARITY_OK`, `OPERATOR_WORKFLOW_V2_TEST_OK`,
  `DSO_DOCUMENT_PACKAGE_OK|created=6|failed=0`, `JOURNAL_SAFETY_OK`,
  `COM_DEEP_VERIFY_ALL_OK` и `MAIN_DSO_DATE_FORMAT_TEST_OK`. Скрытая COM-проверка
  не заменяет видимую owner-приёмку ленты, форм и DPI; Unified Center не входит
  в этот этап. Полный Verify-gate `Trash/release-gate-20261218-010501` завершён
  с `exit=0`; `manual-owner-gate=WARN` оставлен как явная граница видимой
  приёмки. Исправлена реальная compile-регрессия: форматирующие вызовы
  пакета переведены с `t(...)` на `tf(...)`, а risk Word instance закрывается
  в package mode.

- **2026-12-17 — ручная приёмка pipeline журнала → ДСО → Word:** в видимом
  Excel выполнен операторский сценарий с шестью тестовыми строками. Preview и
  commit перенесли шесть сотрудников в `ДСО` (`добавлено=6`), повторный commit
  дал `без изменений=6` без дублей. Основной приказ с вариантом «Да — месяцы
  словами» открыт в Word и визуально проверен на двух страницах; словесные
  даты, расчёты, основания и однодневные периоды присутствуют. Команды
  `Справка ДСО` и `Рапорт → Рапорт на ДСО` создали по шесть DOCX и показали
  штатные сообщения об успехе. Книга закрыта без сохранения, SHA остался
  `8686CBB599D075015A211BD85C68A8090DC99A4045D4789628F35371C82B1670`.
  `HISTORICAL_MANUAL_OWNER_GATE=PASS` только для этой предыдущей сессии;
  текущий owner-gate после последнего импорта остаётся `BLOCKED_OWNER_GATE`.
  Ветки `Нет`/`Отмена`, приказ за риск и список привлечения оставлены `NOT_RUN`
  в рамках той ручной сессии.

- **2026-12-13 — предпросмотр журнала больше не пересчитывает книгу до подтверждения:**
  причиной регрессии был вызов `RestoreDeferredJournalCalculation True` внутри
  построения preview: он выполнял `Application.Calculate` ещё до команды
  «Подтвердить перенос». Дополнительно `WriteJournalPreviewRow` записывал
  объяснение действия в статус корректной строки, из-за чего вместо `Ок (N)`
  появлялся повторяющийся текст «Замена выбранные дни месяца». Теперь preview
  остаётся в отложенном режиме, штатный статус корректной строки сохраняется,
  а полный расчёт выполняется только после успешного commit. Для новой строки
  без дней выводится инструкция поставить отметку или выбрать «Пропустить».
  На disposable-копии прошли `ATTRACTION_JOURNAL_TEST_OK`,
  `BLOCKED_NEW_NO_DAYS`, `JOURNAL_SAFETY_OK` и полный операторский pipeline
  с экспортами `MainOrder`, `ReportDso`, `ReportRisk`, `Certificate`.
  Исправление импортировано в закрытую книгу с backup
  `CreateOrderBackups/attraction-journal-installed-20261213-042315`.
  Полный Verify `Trash/release-gate-20261213-042350/report.md` — `exit=0`;
  ручной owner-gate остаётся `WARN`, потому что Computer Use не запускался.

- **2026-12-13 — закрыта регрессия подтверждения заблокированного preview и повторно подтверждён silent gate:**
  регрессионный тест сначала воспроизвёл `INVALID|Сначала предпросмотр` после
  реально выполненного, но заблокированного preview. В
  `mdlAttractionJournal` добавлено отдельное состояние последней блокировки,
  которое сбрасывается при изменении данных, периода, отмене, ошибке и после
  успешного переноса. Подтверждение теперь не пишет в `ДСО`, возвращает
  «Перенос заблокирован. Есть изменения. Нажмите «Проверить перенос»» и очищает
  протокольный префикс в пользовательском окне. Повторный preview после
  заполнения основания и последующий commit прошли.
  Исправление импортировано в закрытую книгу с backup
  `CreateOrderBackups/attraction-journal-installed-20261213-030208`.
  `source-book-sync`, `journal-transfer-safety`, `journal-operator-pipeline`,
  silent `ДСО` recheck и полный Verify
  `Trash/release-gate-20261213-030250/report.md` — `PASS`, exit `0`.
  Текущий SHA книги:
  `753CC6028DA3903E95608A0EF43C22BDDDC1FC89FFB30BF809DA0B98A0FA14A1`.
  Ручной owner-gate остаётся `WARN` по прямому запрету Computer Use.

- **2026-12-11 — удалён лишний второй проход проверки периода:**
  `mdlMainExport` раньше вызывал `GetMainOrderPeriodValidationMessage` до
  legacy-gate и повторно после получения `wsMain`. Второй идентичный вызов
  удалён; silent validation теперь выполняется один раз на одно нажатие
  «Основной приказ». Disposable-кандидат прошёл compile и
  `journal-operator-pipeline`; основная книга импортирована с backup
  `CreateOrderBackups/main-order-pipeline-hardening-installed-20261211-213750`.
  Полный Verify `Trash/release-gate-20261211-213812/report.md` — `exit=0`;
  ручной owner-gate остаётся `WARN`.

- **2026-12-11 — завершён автоматический контур тихой перепроверки ДСО:**
  добавлены silent validation перед «Основным приказом», сохранение формул и
  настроек Excel, структурная блокировка ошибочных периодов, rollback snapshot
  журнала, stale-preview signature и проверки личности по ФИО/званию. В release
  gate добавлены `Test-JournalTransferSafety.ps1`,
  `Test-JournalOperatorPipeline.ps1` и
  `Test-OfficeExportFailureSafety.ps1`; для Windows PowerShell тесты сохранены
  с UTF-8 BOM. Полный Verify текущей `CreateOrder.xlsm` завершён с `exit=0`;
  отчёт `Trash/release-gate-20261211-211705/report.md`. Ручной owner-gate и
  сборка релиза остаются открытыми по согласованному плану.

- **2026-12-11 — расширена внутренняя проверка защиты Word-выходов:** на
  disposable-копии финальной книги `Test-MainDsoDateFormatSafe.ps1` подтвердил
  `MAIN_EXPORT_READONLY_OUTPUT_BLOCK_OK`,
  `MISSING_RAPORT_TEMPLATE_BLOCK_OK` и
  `MISSING_SPRAVKA_TEMPLATE_BLOCK_OK`; итоговый маркер
  `MAIN_DSO_DATE_FORMAT_TEST_OK`, `OFFICE_CLEAN_OK`, SHA рабочей книги
  `ABD3D47B60CABBAC2066616F5ED29DCF5F400AED905B3BFA56A6F869BC91AD6A`.
  Сценарий реально занятого Word-файла и rollback после частичной записи
  остаются отдельными непроведёнными проверками; видимый UI-gate не запускался.

- **2026-12-11 — уточнён остаточный риск красной заливки:** исходный
  `mdlMainExport` сначала вызывает `mdlHelper.hasCriticalErrors`, а затем новую
  структурную проверку дат. Поэтому тест `STALE_FILL` закономерно показывает
  блокировку даже при правильном периоде до запуска «Проверить лист». Это не
  ошибка компиляции, но незакрытое поведение относительно требования не
  зависеть от старой ложной заливки; изменение контракта отложено до решения.

- **2026-12-10 — закрыты риски операторского pipeline приказа:** создана
  `.spec/tasks/main-order-pipeline-hardening-2026-12-10.md`; добавлена
  структурная проверка периодов в `mdlMainExport` до Word, локализованы три
  вида ошибок, исправлена подпись кнопки кадровых действий, а тесты дополнены
  end-to-end сценарием журнала → ДСО → документы, отменой, повторным выбором,
  календарными краями и защитой от перезаписи DOCX. Первый полный gate выявил
  неосвобождённые COM-ссылки в тесте V2 E2E; исправлена только уборка теста
  (`Release-ComObject` и ожидание закрытия Office), после чего кандидат и
  итоговая рабочая книга прошли полный Verify с `exit=0`. Backup импорта:
  `CreateOrderBackups/main-order-pipeline-hardening-installed-20261210-234138`;
  SHA итоговой книги `ABD3D47B60CABBAC2066616F5ED29DCF5F400AED905B3BFA56A6F869BC91AD6A`.

- **2026-12-10 — реализован выбор словесных/цифровых дат для основного приказа:**
  создана спецификация `.spec/tasks/main-dso-order-date-format-2026-12-10.md`;
  в `mdlMainExport.bas` добавлены диалог «Да/Нет/Отмена» и безопасное
  форматирование русских месяцев, а в `ModuleLocalization.bas` — локализация
  пяти строк. `Test-MainDsoDateFormatSafe.ps1` подтвердил отмену без перезаписи,
  обе ветки дат и неизменность цифровых дат рапорта/справки. Рабочая книга
  импортирована с backup `CreateOrderBackups/main-dso-date-format-installed-20261210-213843`;
  итоговый SHA `5460B2DFCB0575BD6EA0FE87A5C6929FE202E9370E4C7E8D3D841E5C24AC182A`.
  `COM_DEEP_VERIFY_ALL_OK` и `ATTRACTION_JOURNAL_TEST_OK` повторены на финальной
  книге; визуальный Excel/UI gate остаётся `NOT_RUN`.

- **2026-12-10 — установлена причина блокировки старого экспорта:** на копии
  релиза 05.11.2026 подтверждено, что `mdlHelper.hasCriticalErrors` обращается
  к `Sheets("???")` и возвращает `True` при отсутствии листа. Нулевое число
  красных ячеек это не меняет. Дополнительно зафиксировано отсутствие журнала,
  модулей прямого экспорта и части Ribbon callbacks. Старый файл не изменён.

- **2026-12-10 — проверен сквозной сценарий журнала и экспорта:** вызваны
  обработчики ленты через COM, проверены основной приказ, оба рапорта и
  справка. Воспроизведена блокировка экспорта по заливке скрытой ячейки
  при корректных датах. Подробности в `docs/PROJECT_STATUS.md`.

- **2026-12-10 — patch preview/commit журнала проверен и импортирован:**
  создана `.spec/tasks/journal-preview-interruption-2026-12-10.md`, применены
  `tools/Apply-JournalPreviewGuardPatch.ps1` и
  `tools/Apply-JournalIdentityFallbackPatch.ps1` к CP1251-исходнику
  `mdlAttractionJournal.bas`. Убрано повторное применение `SetPrintSettings`
  из preview/commit/persist/load path; пустое звание при наличии личного номера
  берётся из `Штат`. На disposable-копии без основания preview вернул
  `Нужно основание для новой строки`, после заполнения основания точный
  перенос четырёх строк дал `preview=OK|4`, `добавлено=4`, номера появились в
  `ДСО` в строках 209–212, COM-тест компиляции прошёл без диалога. Рабочая
  после чего модуль импортирован в закрытую основную книгу. Создан backup
  `CreateOrderBackups/journal-preview-guard-installed-20261210-033846`, SHA
  после импорта `5E0760081A2036A73E195A29FDD139A1E9A86A92A2B3759C37961CF26DD3D8DB`;
  read-only сверка embedded-кода и VBE-компиляция прошли. Видимая ручная
  проверка не выполнялась по просьбе владельца.

- **2026-12-10 — guard открытия книги и безопасный импорт:** создана
  `.spec/tasks/workbook-open-infrastructure-guard-2026-12-10.md`; в CP1251
  `mdlEnrollmentWorkflow.bas` добавлена read-only проверка полной структуры,
  предотвращающая повторную запись 151 заголовка и ширины столбцов во время
  `Workbook_Open`. Изменение импортировано в закрытую рабочую книгу с backup
  `CreateOrderBackups/enrollment-open-guard-installed-20261210-030334`.
  `ENROLLMENT_OPEN_GUARD_OK`, `ENROLLMENT_RECOVERY_OK`,
  `EMBEDDED_SOURCE_SYNC_OK`, `RIBBON_CLARITY_OK` и
  `ATTRACTION_JOURNAL_TEST_OK` прошли на disposable-копиях. Полный legacy
  Word-smoke этого запуска оставлен `NOT_RUN`, чтобы не закрывать открытый
  пользовательский Word; visible owner retest также `NOT_RUN` по запросу.

- **2026-12-09 — подсчёт итогов журнала переведён на VBA:** создана
  `.spec/tasks/journal-macro-totals-2026-12-09.md`; в
  `CreateOrder.xlsm.modules/mdlAttractionJournal.bas` удалены присваивания
  формул из `AK`, добавлены макросный подсчёт, обновление при `Worksheet_Change`
  и одноразовая миграция существующих значений. Установщик вызывает миграцию
  только во время безопасного импорта, не на активации листа. На staging и в
  рабочей книге пройдены `Test-AttractionJournalSafe.ps1` с
  `macro-totals=PASS`, VBE-компиляция, четыре legacy export smoke,
  `COM_DEEP_VERIFY_ALL_OK` и `RIBBON_CLARITY_OK`; импорт основной книги выполнен
  с backup `CreateOrderBackups/attraction-journal-installed-20261209-001142` и
  SHA `94CF524A84226B10181E184EFA01DD1CEC6F877B462EE8D62D7C6FE18B749517`.
  Обновлено `docs/UserGuide.md` с командой preview/commit и пояснением, что
  колонка итогов журнала хранит значение, а не формулу.

- **2026-12-09 — отложенная проверка журнала и исправление подписи Ribbon:**
  создана `.spec/tasks/journal-deferred-calculation-and-ribbon-label-2026-12-09.md`.
  `Worksheet_Change` больше не вызывает нормализацию, подсчёт и сохранение при
  каждой правке; он только инвалидирует preview, помечает журнал как требующий
  проверки и переводит Excel в manual calculation. Команда `Проверить перенос`
  выполняет все тяжёлые действия и один явный `Application.Calculate`, затем
  восстанавливает исходный режим. Коммит требует актуальный preview, а
  `Workbook_BeforeClose` возвращает сохранённый режим без проверки журнала.
  Исправлены обе дублирующие локализации подписи. На staging и в рабочей книге
  пройдены `ATTRACTION_JOURNAL_TEST_OK` с `deferred-calc=PASS`, полная VBE-
  компиляция, четыре legacy export smoke, `COM_DEEP_VERIFY_ALL_OK` и
  `RIBBON_CLARITY_OK`; backup перед импортом
  `CreateOrderBackups/attraction-journal-installed-20261209-010546`, итоговый
  SHA `48EA7142EA4BBF248F0F123AA6A21C62A1EAC54A1BAD52A15C042BB12F227FC8`.
  Визуальная проверка владельцем и rollback injection не выполнялись.

- **2026-12-08 — исправлена регрессия `Worksheet_Activate` журнала:** установлен
  причинный дефект повторного `ConfigureJournalWorksheet` на каждом переходе
  во вкладку. На disposable-копии старый embedded-код воспроизвёл сброс
  `Excel copy-mode`; после адресного изменения `mdlAttractionJournal.bas` и
  расширения `tools/Test-AttractionJournalSafe.ps1` рабочая проверка прошла с
  `activation-copy=PASS`. Полная VBE-компиляция, четыре legacy export smoke,
  `COM_DEEP_VERIFY_ALL_OK` и `RIBBON_CLARITY_OK` прошли. Импорт выполнен поверх
  актуальной книги после backup
  `CreateOrderBackups/attraction-journal-installed-20261208-230129`; финальный
  SHA `430A09E48C9ECC421D0014D856B78D9ED3073C108A2F7A7294AE3B55BBD3B0F2`.
  Визуальная проверка владельцем и rollback injection не выполнялись.

- **2026-12-08 — компактная пользовательская лента, вариант 1:** обновлены
  `.spec/tasks/operator-surface-2026-12-08.md` и
  `.spec/tasks/operator-surface-variant1-plan-2026-12-08.md`; Ribbon XML
  перестроен на пять согласованных групп с явными DSO/Risk-рапортами,
  `Подготовка списка`, `Импорт и отчёты`, `Сервис`, `Кадровые операции` и
  `Пакеты выплат`. Добавлены локализованные callbacks и безопасный показ
  `Справочник_Типы_Выплат` через document events, сохранив скрытие при
  деактивации/Save/Close. В staging-копии и рабочей книге прошли
  `Test-RibbonClarity`, журнал, полная VBE-компиляция и четыре legacy export
  smoke-проверки; финальный рабочий SHA —
  `58603574E0C83BE427EB52192B789762AA807D71BCD26FBD5C492E66EEC54D0D`, backup
  перед импортом — `CreateOrderBackups/attraction-journal-installed-20261208-221613`.
  Автоматические статусы `SOURCE_VERIFIED`, `TEST_VERIFIED` и
  `MIGRATION_VERIFIED` — `PASS`; визуальный Excel gate и rollback injection не
  выполнялись, независимый архитектурный verdict ожидается. Обновлены
  `docs/PROJECT_STATUS.md` и `docs/UserGuide.md`.

- **2026-12-08 — операторская поверхность журнала:** подготовлена спецификация
  `.spec/tasks/operator-surface-2026-12-08.md`. Удалены sheet-shapes журнала из
  исходного VBA; вместо отдельных Ribbon-кнопок открытия и переноса добавлено
  компактное меню `Операции журнала` с четырьмя действиями. Без удаления данных
  подготовлено скрытие технических вкладок, включая `PaymentCaps`, и сохранение
  только шести рабочих вкладок. Импорт с backup выполнен; `RIBBON_CLARITY_OK`
  и `ATTRACTION_JOURNAL_TEST_OK` прошли, полный Verify завершён с `exit=0`.
  Ручная визуальная проверка владельцем и rollback injection остаются
  `NOT_RUN`.

- **2026-12-06 — электронный журнал и устранение конфликта встроенного имени:** создана спецификация `.spec/tasks/attraction-journal-2026-12-06.md`; добавлены стандартные модули `mdlAttractionJournal`/`mdlAttractionJournalRibbon`, document-модуль `workbook-modules/Лист30 (Журнал привлечения).bas`, локализационные ключи `openAttractionJournal`/`transferAttractionJournal`, видимый лист `Журнал привлечения` и скрытый store `ЖурналДанные`. Реализованы точный личный номер, месячная персистентность, маркеры `+`/`1`/`О`/`К`/`Б`/`Н`, адресная валидация, полный preview, двухфазный перенос в `ДСО`, сохранение интервалов за границами месяца, явная очистка, лимит 24 пар и rollback без Save. После первого импорта подтверждён источник окна: на листе журнала существовали одновременно `Print_Area` и `_xlnm.Print_Area`; дубликат удалён адресно, а `SetPrintSettings` защищён от повторного создания. Финальный импорт выполнен в закрытую книгу с backup `CreateOrderBackups/attraction-journal-installed-20261206-185125/CreateOrder.before-attraction-journal-install.xlsm`; итоговый SHA-256 `36D136605D0C12A9BAF454F1F76BE38F81D05B1B950D315A232C6575870A045F`. Полный Verify `Trash/release-gate-20261206-185209/report.md` завершён `exit=0`; `source-book-sync`, `openxml-probe`, `attraction-journal`, `ribbon-clarity`, `attraction-periods-word` и `full-acceptance` — `PASS`, `manual-owner-gate=WARN` из-за `-SkipManual`. Адресный rollback injection и ручная UI-приёмка остаются `NOT_RUN`. Обновлены `docs/PROJECT_STATUS.md`, `docs/UserGuide.md`, `.spec/PROJECT_CONTEXT.md`, `.spec/tasks/attraction-journal-2026-12-06.md`, `resources/customUI14.xml`, `ModuleLocalization.bas` и проверочные/установочные скрипты.

- **2026-11-28 — центрирование пользовательских форм по активному монитору и компактная компоновка мастеров:** в `mdlHelper.bas` реализовано DPI-aware центрирование `CenterUserFormOnMonitor` / `ResizeAndCenterUserForm` по `rcWork` активного монитора и подключено ко всем 12 UserForm (`Initialize` + одноразово первый `Activate`). Скриптом `tools/Compact-AndCenterUiFormsSafe.ps1` (backup `CreateOrderBackups/ui-center-compact-20261128-153336/CreateOrder.before.xlsm`, SHA-256 `CreateOrder.xlsm` — `B037A71CF2A0D117B73779EF8CEA2CE86C4F3DC1F05931841577431A9838190E`) убраны лишние пустые зоны и уменьшены габариты `frmEnrollmentWizardV2` (`Inside=813.75x597.75 pt`, 5 кнопок в одну строку) и `frmPersonnelActionWizardV2` (`Inside=758.25x588 pt`, меню `fraActionMenu` `492x326`). Пройдены `Test-UiCenteringAndCompactLayoutSafe.ps1`, `Test-EnrollmentWizardV2Designer.ps1`, `Test-EnrollmentWizardV2Logic.ps1`, `Test-ComCompileAndLegacyExportsSafe.ps1`, `Test-StageBUiSafe.ps1` и полный Verify `Trash/release-gate-20261128-153813/report.md` (`exit=0`, 25/25 `PASS`). Обновлены `docs/UserGuide.md`, `docs/PROJECT_STATUS.md`, `.spec/PROJECT_CONTEXT.md` и `.spec/tasks/ui-centering-and-compact-layout-2026-11-28.md`.

- **2026-11-28 — Stage B (Wave 1 + Wave 2): модернизация UI форм, подсказки Ribbon и человекочитаемые ошибки:** после верификации Wave 1 в рамках Wave 2 устранены дефекты COM-интеграции и скриптов (`Sync-LocalizationWorksheet` `NumberFormat='@'`, `Set-ControlTypography` через `.FontName`/`.FontSize`/`.FontBold`, проверка `.FontName` в `Test-StageBUiSafe.ps1` и `Test-*Designer.ps1`, `[convert]::ToSingle()`/`[float]()` для высоты формы, порядок освобождения COM-кнопок, дедупликация `Export-BaselineFormLayoutCsv` и `WriteValues` в `frmPersonnelActionWizardV2.frm`). Безопасный апгрейд `tools/Upgrade-StageBUiFormsSafe.ps1` выполнен с резервной копией `CreateOrderBackups/stage-b-ui-upgrade-20261128-150215/CreateOrder.before-stageb-ui.xlsm` (ранние Wave 2 backup: `20261128-134213`, `20261128-145311`), итоговый SHA-256 `CreateOrder.xlsm` — `6E994D4C49CCC06D28FE654640759C01553CFDCFD5635939ED960D041F3B36AD`. После финального импорта пройдены `Test-StageBUiSafe.ps1` (`STAGE_B_UI_TEST_OK|csvFiles=6;visibleControls=423|STAGE_B_PROBE_OK|tips=10`), `Test-RibbonClarity.ps1` (`RIBBON_CLARITY_OK|groups=5|ids=69|actions=44|primaryAttraction=first`), `Test-ComCompileAndLegacyExportsSafe.ps1` (`VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0`, `COM_DEEP_VERIFY_ALL_OK`), `Test-BugfixRemediationSafe.ps1` (`BUGFIX_REMEDIATION_OK`) и `Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` (`exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`, 25/25 автопроверок `PASS`, `manual-owner-gate = WARN`, отчёт `Trash/release-gate-20261128-150448/report.md`). Обновлены `docs/UserGuide.md`, `docs/PROJECT_STATUS.md`, `.spec/PROJECT_CONTEXT.md` и `.spec/tasks/stage-b-ui-improvements-2026-11-28.md`.

- **2026-11-28 — закрыты пробелы COM-компиляции и линт-аудита перед Этапом Б:** добавлен и пройден `tools/Test-ComCompileAndLegacyExportsSafe.ps1` с Win32 `ComDialogWatchdog` (автоматический перехват/закрытие модальных `MsgBox` только у тестовых процессов Excel/Word). Полная VBE-компиляция всего проекта (`CommandBars.FindControl(1, 578)`) прошла без ошибок и всплывающих окон (`VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0`); все 4 Word-экспорта (`mdlMainExport`, `mdlRaportExport`, `mdlRiskExport`, `mdlSpravkaExport`) создали валидные `.docx` с восстановленными склонениями без `???`, с сохранением `ScreenUpdating`/`EnableEvents=True` и чистым выходом всех процессов Office. Статический парсинг всех `.ps1` (`Parser::ParseFile`) и линт `59` VBA-файлов (`cp1251`, `Option Explicit`, кавычки, процедуры) завершились без ошибок.

- **2026-11-28 — ремедиация 7 дефектов и разметки `frmEnrollmentWizardV2`:** после disposable preflight-тестов (`Test-BugfixRemediationSafe.ps1`, `Test-PersonnelHistoryCenterSafe.ps1`, `Test-DataIntegrityCenterDesigner.ps1`) создана резервная копия `CreateOrderBackups/bugfix-remediation-20261128-124904/CreateOrder.before-bugfix.xlsm`. Скрипт `tools/Fix-EnrollmentWizardV2LayoutSafe.ps1` устранил наложения в Designer (`root`, `pgDocs/fraDocsDates`, `pgOneTime`), затем `tools/Export-EnrollmentWizardV2Designer.ps1` обновил `frmEnrollmentWizardV2.frm/.frx/.layout.csv` (backup `CreateOrderBackups/enrollment-designer-v2-bugfix-layout-20261128-125025/CreateOrder.owner-layout.xlsm`, `0` пересечений видимых соседних элементов, `300` строк, `58` изменений геометрии; из `.frm` удалены 7 автогенерированных строк `Attribute cbo*.VB_VarHelpID = -1` для точной синхронизации с `CodeModule`). В закрытую `CreateOrder.xlsm` (итоговый SHA-256 `B2C5F161FB55459646A5DF84C748A7F22D9E0B1B7B159A01F08B5A18136D389E`) импортированы 10 стандартных модулей Wave 1, `frmAbout`/`frmDataIntegrityCenter` (только `CodeModule` с сохранением `.frx`) и `workbook-modules/Лист1 (ДСО).bas` (`VBComponents("Лист1")`). После импорта пройдены `Test-EnrollmentWizardV2Designer.ps1`, `Test-EnrollmentWizardV2Logic.ps1`, `Test-BugfixRemediationSafe.ps1`, `Test-PersonnelHistoryCenterSafe.ps1` и полный `Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` (`exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`, все 24 автопроверки `PASS`, `manual-owner-gate = WARN`; отчёт `Trash/release-gate-20261128-125453/report.md`). `modActivation.GetPublicExpiryDate` (`31.12.2026`) оставлен без изменений как открытое решение владельца.

- **2026-11-05 — выпущен текущий локальный дистрибутив:** `Build-Release.ps1 -OutputDirectory .` делегировал полный `Release`-gate. Получен `CreateOrder_Release_20261105_000409.xlsm` в корне проекта, SHA-256 `17EF2C449CC73199847F9E410C5C7AD4CAD31BBAB50D9F314474C6125BED1A3D`; утверждённый `Список 2.docx` размещён рядом, его SHA-256 `AB978CAEE840A13961CDD7BCC06A87A3FFCCFF7C6B1DACEDE4589F4515D53364`. Отчёт `Trash/release-gate-20261104-235724/report.md`, backup `CreateOrderBackups/release-gate-20261104-235724`. Gate завершён `exit=0`; `manual-owner-gate` — WARN из-за `-SkipManual`, поэтому `UI_VISUAL_VERIFIED=partial`, `LIVE_DEPLOY_VERIFIED=false`.
- **2026-11-04 — добавлена обязательная календарная сортировка месяцев:** после уточнения владельца `ParseMonthSpec` дополнен явной сортировкой коллекции `months` по полю `start`. `tools/Test-AttractionPeriodsWordSafe.ps1` проверяет порядок в первой таблице DOCX для май → июнь, июнь → июль и декабрь → январь; post-import embedded export дал `февраль 2025 года → ноябрь 2025 года → январь 2026 года`. Последний Verify `Trash/release-gate-20261104-230702/report.md` завершён `exit=0`, backup — `CreateOrderBackups/attraction-periods-installed-20261104-230623`, Word render всех 9 страниц — `Trash/repro-embedded-order-20261104-231549/render-word/`.

- **2026-11-04 — исправлено переполнение реального утверждённого шаблона «Списка»:** на копии текущей книги воспроизведена ошибка `FAILED|-2147220185|В согласованном шаблоне изменилась структура таблицы.` Реальные 22 строки `ДСО` пересекали предел 21 demo-строки `Список 2.docx`; предыдущий focused-тест на двух людях этого не обнаружил. В `mdlAttractionPeriodsWordExport.bas` добавлено динамическое расширение через семиколонный insertion anchor, валидация прототипов и запрет разрыва строк людей. Добавлена регрессия `dynamic-template-capacity` в `tools/Test-AttractionPeriodsWordSafe.ps1`. После импорта в закрытую книгу: focused `Trash/attraction-periods-word-20261104-224050/`, embedded real export `Trash/repro-embedded-real-20261104-224011/`, Word render `Trash/repro-real-final2-20261104-223617/render-word/`, backup `CreateOrderBackups/attraction-periods-installed-20261104-223759`, Verify `Trash/release-gate-20261104-224137/report.md` (`exit=0`), SHA книги `9CAD2087AD2CF94F646A5B6F859C71218E9D569AA2A61D8974DC31CD31862B8C`. Native Excel button и Ribbon визуально владельцем ещё не приняты; Release не запускался.

- **2026-11-04 — устранён ложный `dso_bounds` и обновлён импорт Ribbon:** read-only COM-инспекция показала служебный блок `ДСО!ZY1:ZY8` за поддерживаемым диапазоном `AZ`; новый `LastExtraManualDateColumnInRow` учитывает только ручное значение, распознаваемое как дата, и игнорирует формулы/служебный текст. Focused COM-тест сохранил отрицательный сценарий с ручной датой в `BA`, а helper-сценарий завершился `ATTRACTION_PERIODS_WORD_OK`. После backup `CreateOrderBackups/attraction-periods-installed-20261104-204745` изменения импортированы в закрытую книгу; полный Verify `Trash/release-gate-20261104-204832/report.md` — `exit=0`.

- **2026-11-04 — финальная проверка понятности Ribbon:** верхний уровень сокращён до 5 групп, добавлены/исправлены русские подписи в исходном `ModuleLocalization.bas` и листе `Localization`, включая «Открыть кадровые действия». `RIBBON_CLARITY_OK|groups=5|ids=69|actions=44|primaryAttraction=first`, `Test-PersonnelRibbonSafe.ps1` и `POST_IMPORT_EMBEDDED_RIBBON_LOCALIZATION_OK` прошли. Нативный визуальный снимок Excel не получен: Orca вернул `runtime_unavailable`, CUA-сессия не предоставила окна native Excel; `UI_VISUAL_VERIFIED=partial`.

- **2026-11-04 — исправлен и импортирован пользовательский маршрут группового «Списка привлечения»:** удалены ручной выбор периода и ввод личных номеров из Ribbon-сценария; добавлен автоматический диапазон по заполненным строкам `ДСО`, прямой вызов существующего DOCX-экспортёра и проверки пустых/частичных/дублирующихся строк. До исправления регрессия воспроизвела открытие старого workflow; после исправления focused COM-тест завершился `ATTRACTION_PERIODS_WORD_OK`, а проверка встроенного кода и листа локализации — `POST_IMPORT_EMBEDDED_SOURCE_AND_LOCALIZATION_OK`. Полный Verify `Trash/release-gate-20261104-193249/report.md` завершён `exit=0`; manual-owner-gate остаётся отдельным.

- **2026-11-04 — реорганизация Ribbon по обратной связи владельца:** в исходной вкладке было слишком много равноправных кнопок, из-за чего «Список привлечения» терялся среди операций. `customUI14.xml` перестроен без изменения бизнес-обработчиков: основные документы оставлены видимыми, контекстные действия сгруппированы во вложенные меню, новые подписи добавлены через `ModuleLocalization.bas`. Новый контракт проверен статически и на disposable-копии Excel; затем XML и локализация импортированы в закрытую рабочую книгу с backup. Full Verify: `Trash/release-gate-20261104-182509/report.md`, `exit=0`.
- **2026-11-04 — реализация группового списка привлечения:** после staging добавлены модель `ДСО!E:AZ`, месячный preview, дедупликация календарных дат, отдельная форма `frmAttractionPeriodsWordWizard`, Ribbon/localization и Word-экспорт по `Список 2.docx`. Реальный `CreateOrder.xlsm` импортирован в закрытом Excel с backup; post-import focused test, полный Verify и формальный Release gate завершены `exit=0`. Release gate создал `CreateOrder_Release_20261104_162525.xlsm`, положил рядом точный Word-шаблон и сохранил backup `CreateOrderBackups/release-gate-20261104-161858`. Тест `Test-PersonnelEvents.ps1` дополнительно освобождает ссылки на листы, чтобы gate не оставлял Excel. Word PDF/PNG проверены визуально; ручная Excel UI-приёмка и live deployment не выполнялись.
- **2026-11-04:** Разобраны `ОбразцыДокументов/журнал привлечения 1.xlsx` и `Список 2.docx`: первый — пустой дневной бланк без формул, второй — групповой список с разрывными периодами и итогом суток по месяцам. Изучены `ДСО`, `mdlRaportExport` и `mdlHelper.CollectAllPersonPeriods`; создан план `.spec/tasks/attraction-periods-word-export-2026-11-04.md`. Владелец подтвердил первый формат, источник, шаблон, постоянную фразу задач, автоматическое изменение одной строки периода вне таблицы и правило целых суток за любую длительность привлечения в календарную дату. `CreateOrder.xlsm` не изменялась.

- **2026-09-06:** По явному разрешению владельца выполнена контролируемая очистка старых тестовых кадровых данных. Read-only манифест включил 85 строк в `Employees`, `EmployeeCurrentState`, `PersonnelEvents`, `PersonnelStateSnapshots`, `PaymentAssignments`, `DocumentRegistry` и `Зачисление`; сохранённое тестовое состояние `EnrollmentForm` очищено в колонках значений. После backup `CreateOrderBackups/data-cleanup-20260906-173500/CreateOrder.before-data-cleanup.xlsm` строки удалены снизу вверх, три существующих тестовых DOCX перемещены в `Trash/data-cleanup-20260906-173500/files`, а нормативные и справочные листы оставлены без изменений. `Invoke-RealPersonnelIntegritySafe.ps1` вернул 0 findings, повторный dry-run — 0 строк; финальный Verify `Trash/release-gate-20260906-173720/report.md` завершился `exit=0`. На момент выполнения очистки коммит/merge/push ещё не выполнялись.

- **2026-09-06:** После повторного integrity/grouped E2E и общего Verify (`exit=0`, ручной gate пропущен явно) изменения зафиксированы коммитом `9aed9b9` (`fix(createorder): clean test data and group order paragraphs`) на `main` и отправлены в `origin/main`. Локальный и удалённый SHA совпадают; посторонние `graphify/.ai-factory/state` изменения не включались.

- **2026-08-29:** P4.1–P4.4 завершены: создан контракт `.spec/tasks/p4-personnel-history-document-center.md`, read-model `mdlPersonnelHistoryCenter`, design-time `frmPersonnelHistoryCenter` (16 статических контролов), локализация и Ribbon-кнопка центра истории. Безопасная fixture-проверка подтвердила детерминированную хронологию, ошибки missing/ambiguous и отсутствие мутаций; designer/Ribbon-проверки зелёные. Установщик импортировал код в закрытую рабочую книгу после backup `CreateOrderBackups/personnel-history-center-installed-20260829-234654`. P5/P6 остаются на owner gate.

- **2026-08-30:** Выполнен post-P4 release-gate: финальный `Verify -SkipManual` завершился `exit=0` (`Trash/release-gate-20260830-002407`), после чего финальный `Release -SkipManual` завершился `exit=0` и создал `CreateOrderReleases/CreateOrder_Release_20260830_003625.xlsm`; backup — `CreateOrderBackups/release-gate-20260830-003028`. Первый Verify выявил нестабильное освобождение COM после preview-теста; `Test-PersonnelActionPreviewSafe.ps1` усилен явным освобождением COM и двойной сборкой мусора, повторные Verify/Release зелёные. Исходник `frmSelectEmployee.frm` приведён к CP1251/CRLF, source/book sync повторно зелёный. Следующий шаг — owner gate P5; визуальная приёмка и P5/P6 не считаются выполненными автоматически.

- **2026-08-30:** До owner gate подготовлены `.spec/tasks/p5-grouped-personnel-order.md` и `.spec/tasks/p6-legal-rule-lifecycle-simulation.md`. В P5 зафиксированы наблюдаемые источники образцов и кандидат-критерии совместимости без признания их утверждёнными; в P6 зафиксированы текущие схемы `LegalActs`/`PaymentRules`, обязательные решения по статусам, ролям, датам и симуляции. VBA, UserForm и книга не изменялись.
- **2026-08-30:** Для сбора обязательных решений создан `docs/OWNER_GATE_P5_P6_RESPONSE_TEMPLATE.md`; он содержит пустые поля P5-Q1…P5-Q8 и P6-Q1…P6-Q9 и не активирует никаких правил. Реализация P5/P6 по-прежнему остановлена до подтверждения владельца.
- **2026-08-30:** В P5-спецификацию добавлен read-only инвентарь кандидатных DOCX/PDF с размерами и SHA-256; файлы перечислены как кандидаты и не признаны утверждёнными образцами.
- **2026-08-30:** Владелец уточнил P5-Q1/Q2/Q3/Q4/Q5/Q6/Q7/Q8: весь `ОбразецПриказа_распознан.pdf` является эталоном отображения; события группируются отдельными `§` по аналогичным категориям, пустые категории не создают параграф; выплаты разных сотрудников не объединяются; выбранная выплата без основания подсвечивается и блокирует общий экспорт, невыбранная не проверяется; строки читаются в порядке ввода; сотрудники внутри `§` нумеруются 1, 2, 3…; событие сначала сохраняется в реестре, затем макрос собирает приказ; выбран `PERSONNEL_GROUPED_ORDER`/`EXPORTED` с первым `EventID` и полными `DocumentEventLinks`; готовый DOCX проверяет и печатает оператор. P5 owner gate закрыт, спецификация готова к реализации; P6 остаётся отдельным этапом. Код и книга не изменялись.

- **2026-08-30:** P5.1–P5.4 реализованы: добавлены `mdlGroupedPersonnelOrderExport`, design-time `frmGroupedPersonnelOrderWizard`, локализация/Ribbon-кнопка, выборка событий в порядке `PersonnelEvents`, отдельные параграфы по типу и отдельные выплаты по сотруднику. В `frmEnrollmentWizardV2` включён визуальный индикатор обязательного основания: выбранная выплата с пустым основанием подсвечивается, невыбранная не блокирует форму; ввод основания сразу снимает подсветку; экспорт группового пакета блокируется до исправления. `REQUIRES_DECISION` блокирует экспорт, водительское превышение 100% даёт warning; при ошибке частичный DOCX и записи реестров не остаются. `tools/Test-GroupedPersonnelOrderSafe.ps1` зелёный (`GROUPED_PERSONNEL_ORDER_OK`, `GROUPED_PERSONNEL_ORDER_DOCX_OK`), общий Verify `Trash/release-gate-20260830-025544` и финальный Release `Trash/release-gate-20260830-030504` завершены `exit=0`; релиз `CreateOrderReleases/CreateOrder_Release_20260830_031131.xlsm`, SHA-256 `6145731EE72A6456E4670470E4E5BACBBA05693E9A4DEDCD1F852E65D446F29C`. P6 не активируется без письменного owner gate по юридическим правилам.
- **2026-08-30:** После усиления grouped-теста повторный общий Verify завершился `exit=0` (`Trash/release-gate-20260830-025544`): дополнительно доказана блокировка правила `REQUIRES_DECISION`, затем успешный экспорт после восстановления корректного кода выплаты. Рабочая книга и релизный артефакт не изменялись; ручная визуальная проверка PDF/DOCX по-прежнему остаётся операторским gate.
- **2026-08-30:** В `frmEnrollmentWizardV2` добавлены `Change`-обработчики полей оснований: после ввода текста подсветка снимается немедленно. Код импортирован в закрытую книгу с backup `CreateOrderBackups/enrollment-v2-basis-change-handlers-20260830-030409`; V2 E2E и grouped E2E зелёные. Финальный Release `Trash/release-gate-20260830-030504` завершён `exit=0`, релиз `CreateOrderReleases/CreateOrder_Release_20260830_031131.xlsm`, SHA-256 `6145731EE72A6456E4670470E4E5BACBBA05693E9A4DEDCD1F852E65D446F29C`.

- **2026-09-06:** Визуальная проверка пяти перемешанных событий обнаружила повтор заголовков группового DOCX (`§1, §2, §1, §3, §2`). `mdlGroupedPersonnelOrderExport.ReadGroupedEvents` исправлен: коллекция перестраивается по номеру параграфа после чтения строк, поэтому категории непрерывны, а сотрудники внутри категории сохраняют порядок ввода. В `tools/Test-GroupedPersonnelOrderSafe.ps1` добавлена регрессия на заголовки, состав/порядок пяти сотрудников и сброс нумерации. До исправления тест падал на старом DOCX; после исправления полный `Release -SkipManual` завершён `exit=0` (`Trash/release-gate-20260906-164832`), создан релиз `CreateOrderReleases/CreateOrder_Release_20260906_165426.xlsm` и backup рабочей книги `CreateOrderBackups/release-gate-20260906-164832/CreateOrder.xlsm.before-release-gate.xlsm`. PDF-рендер нового DOCX визуально проверен без наложений/обрезаний; ручная сверка владельцем остаётся отдельным gate.

- **2026-08-29:** P3.2–P3.4 завершены: добавлен `tools/Invoke-CreateOrderReleaseGate.ps1`, `Build-Release.ps1` по умолчанию делегирует gate, а `-SkipGate` оставлен для внутренней упаковки. Verify и Release прошли source/book sync, Open XML, designer/E2E, Ribbon, справочники, FIO/ZP12 и полный acceptance; Release создал `CreateOrderReleases/CreateOrder_Release_20260829_231525.xlsm`, проверенный Open XML и read-only открытием Excel. Негативный source mismatch дал `exit=20`, отсутствующая книга/неверный режим — `exit=10`, частичный артефакт не создавался.
- **2026-08-29:** Для устранения source/book drift безопасно синхронизирован код `frmSelectEmployee` в закрытой рабочей книге; перед импортом создан backup `CreateOrderBackups/release-gate-sync-20260829-225131`. Источник и embedded component повторно совпали в release-gate.
- **2026-08-29:** P2.2–P2.4 завершены: добавлен `mdlPersonnelDataIntegrity.bas`, disposable-тест с clean/corrupt/schema fixtures и доказательством нулевой мутации, design-time `frmDataIntegrityCenter` с 11 статическими контролами, локализация и Ribbon handler/button. Тест integrity завершился `PERSONNEL_DATA_INTEGRITY_OK`; рабочий скан оставляет только диагностические 8 baseline findings (6 ошибок/2 предупреждения). После staging выполнен импорт в закрытую книгу с backup `CreateOrderBackups/data-integrity-center-installed-20260829-220800`; P2 regression и полный acceptance зелёные.
- **2026-08-29:** P3.1 завершён: создан `.spec/tasks/p3-unified-release-gate.md` с режимами Verify/Release, stop rules, кодами возврата, матрицей существующих тестов, Word/Open XML gates, JSON/Markdown отчётами и ручными границами. P3.2 — следующий конкретный шаг.
- **2026-08-29:** Закрыта P2.1: создана спецификация `.spec/tasks/p2-business-data-integrity.md` с контрактом шести полей Finding, 12 категориями проверок и ожидаемой severity для disposable fixtures. Зафиксирован read-only режим: сканер не вызывает `HealWorkbookStructure`, не пишет в книгу и не выводит PII; P2.2 — следующий конкретный шаг.

- **2026-08-29:** Закрыта автоматическая часть P1.6. На рабочей книге прошли `Test-PersonnelActionWizardV2Designer.ps1`, `Test-PersonnelActionPreviewSafe.ps1`, `Test-PersonnelActionWizardV2Safe.ps1` (`PERSONNEL_ACTION_V2_E2E_OK`), `Test-PersonnelActionWizardSafe.ps1`, `Test-PersonnelEvents.ps1`, `Test-PersonnelRibbonSafe.ps1` и полный `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`). Документация синхронизирована; P2 не начинается без отдельной команды.

- **2026-08-29:** Выполнена P1.5. `frmPersonnelActionWizardV2` подключила transient preview и двухфазное сохранение: cancel оставляет кадровые реестры неизменными, confirm создаёт одно событие, duplicate-confirm не создаёт второе, экспорт до `SAVED` запрещён, stale draft сбрасывается. Исправлен безопасный импорт существующей UserForm: служебные `Attribute`-строки удаляются перед `CodeModule.AddFromString`, поэтому ручная геометрия и `.frx` сохраняются. Staging и рабочий импорт прошли с backup `CreateOrderBackups/personnel-action-v2-installed-20260829-202814`; owner geometry экспортирована с `geometryChanges=5` и backup `CreateOrderBackups/personnel-action-v2-owner-layout-20260829-202943`. `Test-PersonnelActionWizardV2Designer.ps1`, `Test-PersonnelActionPreviewSafe.ps1` и `Test-PersonnelActionWizardV2Safe.ps1` завершились успешно. Следующий шаг — P1.6.

- **2026-08-29:** Выполнена P1.2: добавлен и импортирован `mdlPersonnelActionPreview.bas`, создан `tools/Test-PersonnelActionPreviewSafe.ps1` и безопасный установщик `tools/Install-PersonnelActionPreviewSafe.ps1`. Адресный COM-тест на одноразовой копии доказал два детерминированных preview TRANSFER, preview EXCLUSION и блокировку невалидного draft без изменения Employees, EmployeeCurrentState, PersonnelEvents, PersonnelStateSnapshots, PaymentAssignments и DocumentRegistry. Staging/рабочий импорт выполнены после backup; следующий шаг — P1.3. P1.4–P1.6, P2–P6 не начинались.

- **2026-08-29:** Выполнена P1.3: добавлен чистый `mdlPersonnelOrderText.bas`, общий text model подключён к preview и индивидуальному Word через model-based renderers, API экспорта сохранён. V2 E2E проверил preview до SaveAction и точное совпадение transfer core text с DOCX; staging/рабочий импорт выполнены после backup. Следующий шаг — owner gate P1.4; P1.5–P1.6, P2–P6 не начинались.

- **2026-08-29:** Выполнена P1.4: design-time форма экспортирована через штатный Designer с третьей страницей `pgPreview`, четырьмя read-only/multiline полями и кнопками подтверждения/отмены; локализация синхронизирована в `ModuleLocalization.bas` и листе `Localization`. `tools/Test-PersonnelActionWizardV2Designer.ps1` подтвердил 80 строк, 3 страницы, уникальные имена, read-only свойства, лог-маркеры и отсутствие runtime-геометрии; `tools/Export-PersonnelActionWizardV2Designer.ps1` зафиксировал `geometryChanges=0`. Остаётся необязательная ручная подгонка страницы владельцем; двухфазное сохранение P1.5 не начиналось.

- **2026-08-29:** Выполнена P1.1: создана `.spec/tasks/p1-personnel-action-confirmation.md` с контрактом transient preview для TRANSFER/EXCLUSION, правилами diff/выплат, мутабельными границами, Word-согласованностью и тестовой матрицей. Реализация и импорт не выполнялись.

- **2026-08-29:** Подготовлен детальный runbook `.spec/tasks/createorder-p1-p6-luna-implementation-runbook-2026-08-29.md` для последовательного исполнения P1–P6 младшей моделью. Он фиксирует точные модули/тесты, запреты на скрытые записи при preview/диагностике/симуляции, owner gate для P5/P6 и обязательный протокол безопасного импорта и документации. Реализация, книга и релиз не изменялись.

- **2026-08-29:** Завершён P0 ближайшего плана. Текущая геометрия `frmPersonnelActionWizardV2` экспортирована без структурных и координатных изменений; добавлен безопасный активатор с пробной книгой, резервной копией, структурированными логами и ожиданием Office. `mdlPersonnelEvents` переключён на V2, V1 сохранена. После внедрения пройдены V2/V1/ribbon и полный acceptance, затем рабочий маршрут визуально открыт read-only в режимах меню, перемещения и исключения без записи данных.

- **2026-08-29:** Выпущен проверенный файл `CreateOrder_Release_20260829_160203.xlsm`. Во время выпуска устранены несовместимость новых V2-скриптов с Windows PowerShell (UTF-8 BOM и вычисление путей после `param`), ложная ошибка ожидания завершения COM в кадровом V2 E2E и неправильные обратные слэши в ZIP, которые создавал `Build-Release.ps1`. Полный acceptance (`ACCEPTANCE_SMOKE_OK`), адресные V2/кадровые/справочные/ribbon тесты, проверка Open XML-контейнера и открытие release-файла Excel завершились успешно. Детали: `.spec/tasks/release-packaging-reliability-2026-08-29.md`.

- **2026-08-29:** Создан документационный план `.spec/tasks/createorder-improvement-priorities-2026-08-29.md`, который расставляет семь предложенных улучшений от завершения текущей дизайнерской V2 до управления жизненным циклом НПА. Зафиксированы зависимости, входные условия, критерии готовности, будущие проверки и отдельные коммит-точки. Код, формы и рабочая книга не изменялись; реализация начнётся только по отдельной команде владельца.

- **2026-08-29:** Создана `frmPersonnelActionWizardV2` для ручной компоновки перемещения и исключения в VBE. Форма содержит 68 design-time элементов и две страницы; логика V1 подключена без runtime-разметки. Добавлены генератор, структурная проверка, сквозной V2 E2E, безопасный установщик и экспортёр владельческой геометрии. V2 установлена рядом с V1 после резервной копии `CreateOrderBackups/personnel-action-designer-v2-20260829-042331/CreateOrder.before-personnel-action-designer-v2.xlsm`; рабочая маршрутизация оставлена на V1 до завершения ручной компоновки и повторной QA.

- **2026-08-28/29:** Закрыты два несоответствия расширенной QA. В `ApplyEnrollmentReferenceValues` справочный БИК применяется только при непустом результате, поэтому legacy-строка не теряет сохранённое значение. `mdlPersonnelEventOrderExport` переведён на фактическую шапку и подписной блок из общих настроек, выводит состояния до/после, три даты перемещения, ВУС, тариф, оклады и заполненные сведения исключения; добавлен безопасный cleanup Word и технический `[FIX:personnel-order-layout]`-лог. В `frmPersonnelActionWizard` оператору открыты поля материальной помощи и двух отпусков; локализация добавлена через `ModuleLocalization` и лист `Localization`. Установщик идемпотентно добавляет/сохраняет эти ключи, а `tools/Test-PersonnelActionWizardSafe.ps1` проверяет лист, текст DOCX и геометрию формы. Полный acceptance после финального импорта — `ACCEPTANCE_SMOKE_OK`; встроенные модули совпадают с исходниками; визуальный Word COM → PDF → PNG рендер обоих приказов одностраничный и без дефектов. Финальная копия: `CreateOrderBackups/personnel-order-legacy-bik-fixed-20260829-034731/CreateOrder.before-personnel-order-legacy-bik-fix.xlsm`.

- **2026-08-28:** Расширена самостоятельная QA: в `tools\Test-PersonnelActionWizardSafe.ps1` добавлены экспорт до сохранения и неоднозначный поиск; в `Test-PaymentsEnrollmentAcceptance.ps1` — полная сверка legacy-документов, персональных, паспортных и банковских полей после повторного сохранения. Отрицательные сценарии прошли, но обнаружена потеря БИК `044525225`; полный acceptance намеренно доходит до конца и падает только с этой причиной. Три Word-приказа отрендерены и сопоставлены с `ОбразецПриказа_распознан.pdf`: зачисление содержит принятую шапку и подпись, перемещение/исключение не соответствуют расширенной форме. Код книги не изменялся.

- **2026-08-28:** Проведена самостоятельная сквозная QA после подключения `frmEnrollmentWizardV2`. Одноразовая копия книги прошла `ENROLLMENT → TRANSFER → EXCLUSION` для `QA E2E Employee`; сформированы три непустых Word-приказа, их связи с событиями подтверждены по `DocumentRegistry`, а итоговый статус сотрудника — `IsActive = NO`. Все документы открыты и визуально просмотрены в Word при 100%; наложений и обрезаний не выявлено. Дополнительно пройдены `tools\Test-PersonnelActionWizardSafe.ps1` и `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`). Результаты зафиксированы в `.ai-factory\qa\main-0a768444\qa-check.md`; тестовые материалы изолированы в `Trash\qa-e2e-personnel-v2-20260828\run-20260828-203911\`.

- **2026-08-28 — активация вручную скомпонованной V2:** геометрия владельца экспортирована из рабочей книги с отдельной копией `CreateOrderBackups/enrollment-designer-v2-owner-layout-20260828-183612`; структура осталась 300/7, изменены 79 размеров/позиций. Из принятой V1 автоматически сняты и проверены 167 фактических связей контролов, в V2 подключены события, backend и 133 локализуемые подписи без runtime-разметки. Маршруты зачисления и полный acceptance переведены на V2; форма и два модуля установлены после копии `CreateOrderBackups/enrollment-designer-v2-installed-20260828-185918/CreateOrder.before-enrollment-designer-v2-activation.xlsm`. Два полных прогона дали `ACCEPTANCE_SMOKE_OK`; post-install проверки V2/V1/тарифа и live-вкладка ежемесячных выплат прошли, книга закрыта без сохранения live-состояния.

- **2026-08-28 — design-time макет мастера V2:** добавлен безопасный генератор статической UserForm из runtime-дерева V1, экспортирован манифест 300 элементов и пара `frmEnrollmentWizardV2.frm/.frx`. Первая визуальная проверка обнаружила стандартный размер UserForm `240×180`; генератор исправлен на явные свойства компонента, V2 пересоздана с размером `880×720`. Автотест и повторное живое открытие конструктора подтвердили полную редактируемую форму. V1 и Ribbon оставлены без изменений; работа приостановлена до ручной компоновки владельца.

- **2026-08-28 — закрытие визуальной приёмки:** реальная форма выявила незаменённый `{index}` в подписях иных выплат. `AddPageComboBoxT` получил индекс подписи, `ProbeLayoutSnapshot` теперь проверяет фактически созданные labels. После отдельной резервной копии форма импортирована в рабочую книгу; адресный post-import тест и полный acceptance зелёные, live-форма визуально подтверждает номера всех семи строк и отсутствие обрезания ключевых страниц.

- **2026-08-28 — завершение регрессии и импорт:** добавлено восстановление флажков документов, персональных и банковских реквизитов по заполненным legacy-данным; актуализирован контракт полного теста. Исходники импортированы в закрытую книгу после резервного копирования, post-import acceptance полностью зелёный.

- **2026-08-27 — согласование регрессии зачисления:** обновлены источник ФИЗО, локализация и проверки компоновки; устранены потеря банковского счёта в legacy-строке и недоступность последних дополнительных выплат.

- **2026-08-09 — Архивация временных песочниц:** 14 корневых каталогов `_tmp_*`, созданных проверками VBA, и пустой `old_form_modules` перемещены в `Trash\2026-08-09_test-sandboxes`. Добавлены манифест архива и `docs/WORKSPACE_LAYOUT.md`; `CreateOrderBackups`, релизы, исходники, шаблоны, текущая диагностика и внешний проект не затронуты. Перемещение проверено абсолютными путями внутри проекта; удалений отслеживаемых файлов нет.

- **2026-07-19 — Подгонка ширин по визуальной приёмке:** `CTRL_PERCENT_WIDTH` 52→28 (все поля `%` уже), `CTRL_PARAM_WIDTH` 136→96 (комбобоксы секретности/классности/ФИЗО), `CTRL_PARAM_ACHIEVEMENT_WIDTH` 174→120 (комбобокс медали), `FRA430_COL_RIGHT_AMOUNT_WIDTH` 70→36 (поле «% / сумма» медали), `CTRL_DOC_WIDTH` 192→160 (поле «Номер приказа»), `FRA727_ROW3_CHK_TOP` 114→126 (Премия опущена ниже секретности). Колонки (Left) не двигались. `Test-EnrollmentCompactUiSafe.ps1` (`0,477 с`) и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены; форма импортирована как UserForm Type 3 с резервной копией `CreateOrderBackups\enrollment-compact-ui-installed-20260719-221145\CreateOrder.before-enrollment-compact-ui.xlsm`. Подписи чекбоксов и расположение колонок не правились — отдельные раунды.

- **2026-07-19 — Вынос геометрии в константы:** в начале `frmEnrollmentWizard.frm` добавлен блок из 47 `Private Const` (`FRA727_LEFT`, `FRA727_TOP`, `FRA727_HEIGHT`, `FRA430_LEFT`, `CTRL_PERCENT_WIDTH`, `CTRL_PARAM_WIDTH`, `FRA430_COL_DATE`, …). Тело `CreateMonthlyPage` переписано так, что каждое магическое число в вызовах `AddPageFrame`/`AddPageCheckBoxT`/`AddPageTextBoxT`/`AddPageComboBoxT`/`AddLabelToPage` заменено на семантическую константу; логика и визуальная геометрия не изменились. Все 31 присваивание проверены скриптом `tools/verify_geometry.py` — побайтовое совпадение с исходными числами. `Test-EnrollmentCompactUiSafe.ps1` (`0,492 с`) и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены; форма импортирована как UserForm Type 3 с резервной копией `CreateOrderBackups\enrollment-compact-ui-installed-20260719-214443\CreateOrder.before-enrollment-compact-ui.xlsm`. Изменение поведенчески не видимо пользователю; `UserGuide.md` не правился.

- **2026-07-19 — Корректировка сетки выплат №430дсп и чистка рабочего дерева:** после визуальной приёмки оператора фрейм №727 уменьшен 184→168, фрейм №430дсп увеличен 152→174 и сдвинут 248→232. Контролы ФИЗО/«Особые достижения» подняты на 8 пунктов, поля «Дата приказа» и «Номер приказа» медали вынесены в отдельную строку фрейма №430дсп (126) и расширены для читаемой ширины. Все правки — только числовые координаты в `CreateMonthlyPage`; визуальное редактирование UserForm не используется. Тест `Test-EnrollmentCompactUiSafe.ps1` дополнен проверкой вложенных контролов фреймов №727 и №430дсп, чтобы зафиксировать отсутствие обрезаний. Из корня проекта удалены три устаревших `.bas` (`ModuleLocalization.bas`, `mdlPersonnelEvents.bas`, `mdlPersonnelEventOrderExport.bas`); их актуальные версии уже находятся в `CreateOrder.xlsm.modules/`, исторический снимок — в `tmp/old_form_modules/`. Папка `tmp/` добавлена в `.gitignore`. Установщик `Install-EnrollmentCompactUiSafe.ps1` создал резервную копию `CreateOrderBackups\enrollment-compact-ui-installed-20260719-174833\CreateOrder.before-enrollment-compact-ui.xlsm`, прошёл preflight (`Test-EnrollmentTariffReferenceSafe.ps1` и `Test-EnrollmentCompactUiSafe.ps1` — `0,559 с`), импортировал форму как UserForm Type 3 и сохранил книгу. После импорта оба теста повторно пройдены (`Test-EnrollmentCompactUiSafe.ps1` — `0,492 с`, `Test-EnrollmentTariffReferenceSafe.ps1` — оба режима). Excel/Word процессов после установки не осталось.

- **2026-07-18 — Компактная сетка выплат и классность №727:** вкладка ежемесячных выплат перестроена в компактную сетку: проценты расположены у соответствующих выплат, короткие списки сужены, а размеры рассчитаны для `100%`. Классность перенесена в фрейм №727, её Word-группа переведена из `MO_430` в `MO_727`; такое же распределение сделано на вкладке индивидуальных оснований. В №430дсп остались контракт, 1–4 тариф, ФИЗО и медали. Для страницы выплат включена штатная вертикальная прокрутка с высотой по содержимому; Windows API-хуки для колеса не используются из-за риска нестабильности Excel. Изолированные `Test-EnrollmentTariffReferenceSafe.ps1` и `Test-EnrollmentCompactUiSafe.ps1` пройдены (0,543 с), затем форма и workflow импортированы с резервной копией `CreateOrderBackups\enrollment-compact-ui-installed-20260718-130310\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **2026-07-18 — Нормативные разделы Word и предзапуск:** по визуально сверенной выписке приказа добавлена генерация самостоятельных преамбул и списков выплат №727 и №430дсп. Типовая выплата хранит в настройках нормативную группу и, при необходимости, пункт; индивидуальный подтверждающий документ остаётся в строке зачисления и печатается только при включённой выплате. Иные ежемесячные выплаты группируются по полю «Приказ / пункт». Исправлены две ошибки тестового пробника (неинициализированная объектная переменная и неверные кавычки VBA), а `L` экспортёра защищена резервным текстом при неготовой локализации. `Test-EnrollmentTariffReferenceSafe.ps1` и `Test-EnrollmentCompactUiSafe.ps1` пройдены; установщик сначала выполняет оба теста на копиях и лишь затем открывает рабочую книгу для импорта.

- **2026-07-16 — Автоматический 1–4 тариф и перестройка вкладок:** надбавка по должностям 1–4 тарифных разрядов теперь всегда выводится из выбранного на первой вкладке разряда, ручной флажок скрыт. Разряд 1–4 включает назначение, 5 и выше — отключает. Льготная выслуга вынесена отдельно над фреймом №727, остаётся включённой по умолчанию и формирует Word-абзац. Удалены поля и очищаются данные оснований для автоматических выплат: льготной выслуги, надбавки по должности, особых условий и 1–4 тарифа. Вкладки документов и выплат переразмечены компактнее. Пройдены `Test-EnrollmentCompactUiSafe.ps1` и `Test-EnrollmentTariffReferenceSafe.ps1`; обновление сразу импортировано. Резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-011503\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **2026-07-16 — Исправление обрезания вкладок и Word-оснований:** увеличены фреймы документов и оснований, чтобы строки предписания, рапорта, премии и особых достижений не попадали под границу. Экспортёр дополнен `AppendConfiguredPaymentBasis`: индивидуальное основание сохраняется в журнале, участвует в проверке и теперь дописывается к Word-абзацу включённой выплаты; у отключённой выплаты оно не выводится. Повторно пройдены `Test-EnrollmentCompactUiSafe.ps1` (0,475 с) и `Test-EnrollmentTariffReferenceSafe.ps1`, который проверяет основание ФИЗО в Word-предпросмотре. Обновление сразу импортировано; резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-004650\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **2026-07-16 — Управляемые документы и разметка выплат:** добавлены блоки/флажки «Прибытие и предписание» и «Рапорт и регистрация». При снятом флажке соответствующие данные не валидируются, очищаются и не выводятся в Word. Вкладка оснований объясняет и группирует тексты по приказам; ежемесячная вкладка переразмечена без обрезания реквизитов наградного приказа. По подтверждённой классификации 1–4 тариф переведён в группу №430дсп, секретность — в №727. Пройдены изолированные тесты формы, классификации и Word-предпросмотра; модули сразу импортированы в рабочую книгу. Резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-003558\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **2026-07-16 — Очистка справочника и условные реквизиты:** полностью удалён импорт из «Штата» в `EnrollmentReferenceData`; его прежние строки `POSITION`, `VUS`, `SECTION` и `MILITARY_UNIT` удаляются при инициализации. Из карточки зачисления исключено дублирующее поле воинской части. Добавлены флажки внесения персональных и банковских данных; отключённые пустые блоки не блокируют Word, включённые валидируются полностью. Проверки `Test-EnrollmentCompactUiSafe.ps1` и `Test-EnrollmentTariffReferenceSafe.ps1` пройдены, обновление сразу импортировано в рабочую книгу. Резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260716-000859\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **2026-07-15 — Справочник окладов по №464:** подтверждены значения на 01.10.2025 по действующему коэффициенту 1,076 и базовым приложениям №2/№3 приказа МО №727. `mdlEnrollmentWorkflow` заполняет только пустые суммы 50 тарифов и 15 общевойсковых званий до полковника; ручные значения не заменяются. После синхронизации добавлена повторная очистка дублей рангов. Исходники и форма безопасно импортированы в `CreateOrder.xlsm`; `Test-EnrollmentTariffReferenceSafe.ps1`, `Test-EnrollmentCompactUiSafe.ps1` и структурная проверка 50/50 тарифов, 15/15 рангов пройдены. Резервная копия: `CreateOrderBackups\enrollment-compact-ui-installed-20260715-234144\CreateOrder.before-enrollment-compact-ui.xlsm`.

- **2026-07-15 — Фреймы приказов и доступ к справочнику:** в ежемесячной вкладке добавлены независимые фреймы №727 и №430дсп, а контрактная надбавка перенесена в блок №430дсп. Иные выплаты несут реквизит приказа/основания, который выводится в Word. Мастер зачисления переведён на немодальное открытие; пользователь может менять справочник без закрытия карточки. После изолированной проверки форма, workflow и Word-экспорт импортированы в рабочую книгу с резервной копией.

- **2026-07-15 — Компактный мастер зачисления и задержки:** выявлен рост `EnrollmentReferenceData` до тысяч повторяющихся рангов из-за сравнения полного и краткого названия при синхронизации со `Штат`. Добавлены одноразовая подготовка инфраструктуры, очистка дублей и корректная регистрация обоих ключей справочника. Все вкладки мастера уложены в окно без ScrollBars, Word-путь отображается отдельно, а ожидание Word выводится только в момент экспорта. На копии книги пройдены `Test-EnrollmentCompactUiSafe.ps1` и `Test-EnrollmentTariffReferenceSafe.ps1`. Открытая пользователем книга не перезаписывалась.
- **2026-07-15 — Установка компактного мастера:** после явного разрешения владельца и проверки отсутствия пользовательского Excel создана резервная копия, затем `mdlEnrollmentWorkflow` и `frmEnrollmentWizard` импортированы в `CreateOrder.xlsm` скриптом `Install-EnrollmentCompactUiSafe.ps1`. Форма подтверждённо остаётся UserForm Type 3; повторный тест показал 0,531 секунды на подготовку инфраструктуры и загрузку формы.

- **2026-07-13 — Уточнение потолка пункта 2 и заглушки 158 000 ₽:** Если несколько оснований пункта 2 в сумме превышают 100%, назначение и Word-проект сохраняют каждое основание с исходным размером, но верхний абзац прямо фиксирует выплату в сумме не более 100% оклада по воинской должности. Тарифная надбавка пункта 3 и контрактная 60%-ная надбавка пункта 3.4 не входят в этот потолок. Для мобилизованных фиксированные 158 000 ₽ сохраняются как отдельная заглушка `PENDING_LEGAL_ACT`; реквизиты отдельного НПА пользователь намеренно отложил.
- **2026-07-13 — Защита неподтверждённых начислений:** Поле с предполагаемым `ActID` больше не может само по себе перевести 158 000 ₽ в `ACTIVE`; назначение остаётся `PENDING_LEGAL_ACT`. Убрано автоматическое начисление 15% для неподтверждённого уровня ФИЗО `SECOND`; изменения покрыты изолированной приёмкой.
- **2026-07-13 — Исправление служебных имён Excel:** В книге были дубли локальных имён `_FilterDatabase` и `_xlnm._FilterDatabase`, из-за которых Excel показывал диалог «Конфликт имен» при открытии. Дубли устранены с резервной копией, а `mdlPersonnelEvents` больше не создаёт программные фильтры на служебных реестрах. Для контролируемого повторного ремонта добавлен `tools/Repair-FilterDatabaseNames.ps1`.
- **2026-07-13 — Карточка истории:** В `CreateOrder.xlsm` штатно импортирован модуль `mdlPersonnelHistory`, создан лист `PersonnelHistory` и подтверждён сквозной тест. Экран строит только читательское представление карточки, состояния, событий, выплат и документов. Исправлена синтаксическая ошибка вызова `WriteEvents`, обнаруженная компилятором тестовой книги.
- **2026-07-13 — Связывание с Штат:** В `CreateOrder.xlsm` штатно импортирован `mdlStaffLinking`, создан лист `StaffLinkReview` и расширен сквозной тест. Кандидаты создаются только по точному личному номеру; подтверждение не может быть автоматическим и дополнительно проверяет актуальную строку Штат. Проверка подтверждает, что связывание не меняет кадровые события и назначения выплат.
- **2026-07-13 — Зачисление в кадровый журнал:** `mdlPersonnelEvents` расширен поддержкой `ENROLLMENT` в `PersonnelEventInput`. При пустом EmployeeID генерируется внутренний идентификатор; обязательны новое ФИО и личный номер. Поля зачисления добавлены в конец формы, чтобы не сдвигать существующие значения. Сквозной тест проверяет карточку, событие и состояние.
- **2026-07-13 — Статус Word-экспорта:** Добавлена публичная смена статуса кадрового события. После регистрации Word-файла `mdlPersonnelEventOrderExport` устанавливает `EXPORTED` у того же EventID. Сквозной тест подтверждает запись статуса и сохранение всех оснований пункта 2 в документе.
- **2026-07-13 — Корректировка кадровых событий:** В `PersonnelEventInput` добавлен `corrects_event_id`. Перед сохранением проверяется существование исходного EventID и его принадлежность тому же сотруднику; затем создаётся новое событие, а исходное помечается `CORRECTED`. Сквозной тест подтверждает оба звена связи.
- **2026-07-13 — Подготовка корректировки из истории:** Добавлена команда `PreparePersonnelHistoryCorrection`. Она использует только явно выделенный `EventID`, проверяет его связь с карточкой истории, подставляет сотрудника и `corrects_event_id` в форму, загружает текущее состояние и не меняет реестры до `SavePersonnelEventInput`. Изолированная приёмка подтверждает отсутствие новой записи при подготовке формы.
- **2026-07-13 — Сохранность условий надбавок:** В `EmployeeCurrentState` добавлены поля ФИЗО, спорта, медали, водительского и контрактного оснований. При пустом входном значении предыдущее подтверждённое состояние сохраняется; форма корректировки подставляет эти данные. Приёмка подтверждает хранение и предзаполнение без нового события.
- **2026-07-13 — Безопасный сброс кадровой формы:** Добавлен `ResetPersonnelEventInput`. Он очищает значения формы, в том числе условия выплат и ссылки на прежние события, возвращает тип `TRANSFER` и не меняет ни одну строку кадровых реестров; это подтверждено изолированной приёмкой.
- **2026-07-13 — Управляемая синхронизация со Штат:** Добавлен `SyncConfirmedStaffState` для явного действия `SYNC` у строки `LINKED`. После повторной проверки личного номера и ссылки синхронизируются только звание, должность и воинская часть текущего состояния; событие и назначения не создаются, результат фиксируется в `StaffStateSyncLog`. Изолированная приёмка покрывает синхронизацию и аудит.
- **2026-07-13 — История синхронизаций:** `PersonnelHistory` дополнен разделом `Staff state synchronization`. Он показывает по точному `EmployeeID` аудит `StaffStateSyncLog` (результат, поля, оператор, время), не создаёт кадровое событие и не меняет сохранённые данные. Изолированная приёмка покрывает вывод аудита в карточке истории.
- **2026-07-13 — Актуализация плана Word-приказов:** План по образцам перемещения и исключения приведён в соответствие с фактической книгой: базовый индивидуальный Word-экспорт уже реализован, а утверждённые шаблоны, дополнительные реквизиты и групповые параграфы остаются отдельными этапами после согласования.
- **2026-07-13 — Подтвержденные НПА и 158 000 ₽:** По уточнению владельца зафиксирован Указ Президента РФ от 02.11.2022 № 788 «О ежемесячной социальной выплате гражданам Российской Федерации, призванным на военную службу по мобилизации в Вооруженные Силы Российской Федерации». В `LegalActs` автоматически добавляются устойчивые записи № 727, № 430дсп, № 788 и порядка МО № 780. Для `MOBILIZED` создаётся активное фиксированное назначение 158 000 ₽ с началом не ранее 21.09.2022; изолированная приёмка проверяет его статус, `ActID` и Word-текст.
- **2026-07-13 — Расширенные реквизиты приказов:** `PersonnelEvents` и `PersonnelEventInput` дополнены датами сдачи/принятия/вступления, местом убытия, статусами материальной помощи и отпусков. Валидация проверяет хронологию, а Word-проект выводит непустые реквизиты из сохранённого события.
- **2026-07-13 — Ввод реестра НПА:** Добавлены `mdlLegalActs` и лист `LegalActInput`. Создание новой записи проверяет обязательные реквизиты и период действия, генерирует ActID при необходимости и запрещает дублирование существующей записи. Сквозной тест проверяет сохранение новой строки.
- **2026-07-13 — Связь Word-приказа зачисления:** Добавлен `mdlEnrollmentEventLink`. Он проверяет EventID и тип `ENROLLMENT`, существование указанного Word-файла, создаёт/обновляет запись `ENROLLMENT_ORDER` и устанавливает `EXPORTED`. Сквозной тест проверяет реестр и статус; сопоставление по ФИО, датам и номеру приказа намеренно не применяется.
- **2026-07-13 — Каталог правил выплат:** Добавлены `PaymentRules`, `PaymentRuleInput` и `mdlPaymentRuleCatalog`. Новое правило проверяет базовые реквизиты и период действия, сохраняется с новым RuleID и статусом `DRAFT`; сквозной тест подтверждает запись. Черновики намеренно не меняют расчёт надбавок.
- **2026-07-13 — Таблица ограничений выплат:** Добавлена `PaymentCaps` с подтверждённым максимумом 100% для `SPECIAL_ACHIEVEMENTS_P2`. `mdlPersonnelAllowanceRules` читает значение таблицы при проверке суммы оснований пункта 2; сквозной тест подтверждает таблицу и сохранение исходных оснований.
- **2026-07-13 — Аудит статуса:** Перепроверены реализованные кадровые сценарии и документация. В `PROJECT_STATUS.md` обновлены устаревшие следующие шаги и добавлено явное разделение работающего каркаса от нормативно неутверждённых черновиков.
- **2026-07-13 — Классификатор должностей:** Добавлены `PositionClassification`, форма ввода и `mdlPositionClassification`. Новая запись получает уникальный ID и статус `DRAFT`; сквозной тест подтверждает сохранение, а расчёт надбавок остаётся неизменным до утверждения критериев.
- **13.07.2026:**
  - **Документирование / преемственность:** Добавлены `AGENTS.md` и `docs/PROJECT_STATUS.md`. Каждый новый агент обязан читать статус и контекст в начале сессии, а после содержательных изменений обновлять статус, `Active State`, `Log` и при необходимости руководство пользователя.
  - **Планирование:** Добавлены спецификация и план `enrollment-allowance-rules` для кадровых событий, внутренней истории сотрудников, правил и ограничений выплат. Реализация данного направления ещё не начата; требуются согласования по НПА и группам ограничений.
  - **Анализ нормативного источника:** Разобрана переданная выписка приказа МО РФ №430дсп об особых достижениях. В отдельном документе сохранены извлечённые кандидаты правил, сроки, подтверждающие документы, условия лимита и вопросы согласования.
  - **Уточнение лимита:** Лимит 100% применяется только к сумме оснований пункта 2 Правил. Тарифная надбавка пункта 3 (1-4 тарифные разряды) и 60%-ная надбавка за контракт после 21.09.2022 пункта 3.4 начисляются сверх него; 100% по пункту 2, 50% по пункту 3 и 60% по пункту 3.4 дают 210%.
  - **Мобилизация:** Для категории `MOBILIZED` подтверждено локальное правило: все применимые рассматриваемые надбавки назначаются, кроме ФИЗО; дополнительно отдельным фиксированным назначением выплачивается 158 000 ₽ сверх остальных надбавок и процентных лимитов. Выплата 158 000 ₽ устанавливается по отдельному НПА, не по приказу №430дсп.
  - **Приказы о перемещении и исключении:** Структура переданных образцов разобрана и сохранена в `.spec/tasks/enrollment-allowance-rules/order-forms-move-exclusion.md`. Для реализации требуются типы событий `TRANSFER`/`EXCLUSION`, снимки состояния, реестр оснований и генерация Word из структурированных данных.
  - **Реализация кадровых событий:** В `CreateOrder.xlsm` добавлены `mdlPersonnelEvents` и `mdlPersonnelAllowanceRules`. Создаются служебные реестры `Employees`, `EmployeeCurrentState`, `PersonnelEvents`, `PersonnelStateSnapshots`, `PaymentAssignments`, `DocumentRegistry`, `LegalActs`; реализовано сохранение снимков до/после, обновление текущего состояния, прекращение активных назначений при исключении и базовая оценка ФИЗО, медалей, ВУС, водителя, тарифа, пункта 3.4 и категории `MOBILIZED`.
  - **Ввод кадровых событий:** Добавлен лист `PersonnelEventInput` и макросы `OpenPersonnelEventInput`, `LoadCurrentStateToPersonnelEventInput`, `SavePersonnelEventInput`. Лист сохраняет перемещение и исключение через журнал событий, а для перемещения рассчитывает назначения ФИЗО, медалей, ВУС, водительских, тарифных и контрактных выплат по введённым данным; изменение исторических строк не предусмотрено.
  - **Word-проекты кадровых приказов:** Добавлен `mdlPersonnelEventOrderExport`. Для сохранённых `TRANSFER`/`EXCLUSION` создаётся файл Word в папке `PersonnelOrders`, после чего он регистрируется в `DocumentRegistry`. Экспорт использует отдельный экземпляр Word и проверен в изолированной копии книги.
  - **Проверка:** `Test-PersonnelEvents.ps1` запускает изолированную копию книги, сохраняет перемещение и исключение, проверяет прекращение активной выплаты, правила `MOBILIZED`, предел 100% по пункту 2 и вывод всех исходных оснований в Word.
- **v.1.7.9 (12.06.2026):**
  - **Localization (ModuleLocalization / Localization sheet):** Добавлен локализационный сервис по образцу `CreateLetter`.
    - Новый модуль `ModuleLocalization.bas` с функциями `t(...)` и `tf(...)`.
    - В книгу `CreateOrder.xlsm` добавлен лист `Localization`, автоматически заполняемый из модуля скриптом `tools/ensure_localization_sheet.py`.
  - **UI (frmAbout / frmSearchFIO / frmSelectEmployee):** Русские подписи форм и сообщений переведены на ключи локализации, чтобы убрать кракозябры и убрать зависимость от ручного хардкода строк в формах.
  - **Licensing (modActivation):** Сообщения активации, статусы, рекомендации и сервис лицензии переведены на локализационный слой; данные о продукте для формы `О программе` теперь берутся через локализацию.
  - **Verification:** После импорта модулей в `CreateOrder.xlsm` выполнена компиляция VBA-проекта и smoke-проверка `GetLocalizationStats` / `GetLicenseStatusDetailsText`.
- **v.1.7.8 (12.06.2026):**
  - **Licensing (modActivation / frmAbout):** Добавлен файловый поток лицензирования.
    - `CreateOrder.xlsm` умеет сохранять файл-запрос на активацию с HWID, датой системы, версией и диагностикой лицензии.
    - `CreateOrder.xlsm` умеет загружать готовый файл-ответ и применять лицензию без ручного ввода ключа.
    - В `frmAbout` кнопка `Сервис лицензии` открывает сценарии: экспорт запроса, импорт ответа и просмотр подробного состояния лицензии.
    - Ошибки активации стали более явными: формат ключа, HWID/персональный ключ, корпоративный ключ, просрочка, блокировка по дате.
  - **Licensing (Generator):** `CreateOrderLicenseGenerator.xlsm` научен загружать файл-запрос активации и сохранять файл-ответ лицензии.
  - **Pipeline Fix (Generator):** `ЭтаКнига` в генераторе очищается как document-модуль, без вставки строк `VERSION 1.0 CLASS / BEGIN / MultiUse`, чтобы сборка не ломала компиляцию VBA.
- **v.1.7.7 (12.06.2026):**
  - **Pipeline Rule (Excel VBA):** Зафиксировано обязательное правило: `ThisWorkbook` / `ЭтаКнига` и worksheet document-модули нельзя импортировать как обычные `.bas` через `VBComponents.Import`. Для них допустима только запись кода в существующий document-компонент или специализированный `importDocumentModule`.
  - **Verification:** Если в окне кода document-модуля появляются строки `VERSION 1.0 CLASS`, `BEGIN`, `MultiUse = -1`, это признак неправильного импорта и дефектной сборки.
- **v.1.7.6 (12.03.2026):**
  - **Feature (mdlZP12Validation):** Добавлена отдельная проверка внешнего шаблона Д89.
    - Сверка табельного номера, личного номера, ФИО, воинского звания и даты рождения с листом `Штат`.
    - Нормализация лишних пробелов и пробельных артефактов в ФИО при сравнении.
    - Проверка ограничений по контракту (`по мобилизации`) и даты `Начало срока действия` при событии `Зачисление в списки части`.
    - Проверка корректности периода и межстрочных пересечений для одного и того же сотрудника.
    - Если сотрудник разрешается хотя бы по одному идентификатору, строка проверяется на все доступные ошибки, а не только на первую.
    - Подсветка текущих ошибок красным с примечаниями прямо в шаблоне.
    - Добавлен лист `История_проверок_Д89` с накопительной историей прогонов и статусами `NEW`, `OPEN`, `RESOLVED`.
    - Исправлены runtime-дефекты повторных прогонов: корректное хранение объектных ссылок в `Scripting.Dictionary` и безопасное форматирование листа истории.
    - Добавлен воспроизводимый smoke/regression script `Test-ZP12Validation.ps1` для двухпроходной проверки сценария `NEW -> OPEN/RESOLVED`.
  - **UX/UI (Ribbon):** На вкладку `СВО Макросы` добавлена кнопка `Проверить Д89`.
    - Callback `RunValidateZP12` синхронизирован в `CreateOrder.xlsm`, чтобы команда реально запускалась из ленты, а не только присутствовала в `customUI14.xml`.
- **v.1.7.5 (27.02.2026):**
  - **Feature (mdlUniversalPaymentExport):** Реализован списочный экспорт приказов.
    - **Добавлена поддержка тега `[СПИСОК_ВОЕННОСЛУЖАЩИХ]`**: Если этот тег присутствует в Word-шаблоне (например, `Шаблон_Водители.docx`), макрос переключается со страничной генерации на создание единого нумерованного списка в одном документе.
    - **Интеллектуальное форматирование (`FormatEmployeePaymentText`)**:
      - Автоматическая очистка данных (ФИО, должность, основание) от случайных невидимых переносов строк (`Alt+Enter`), пришедших из Excel.
      - Математическое преобразование долей в целые проценты (например, `0,3` конвертируется в `30`). Используется функция `Val()` для независимости от региональных настроек Windows (точки/запятые).
      - Бесшовное слияние текста (звание, ФИО, должность, размер выплаты) в единый читаемый абзац без разрывов строк, с переносом "Основания" на новую строку.
    - **Архитектура**: Позволяет добавлять новые типы выплат (ФИЗО, секретность и т.д.) без изменения кода макроса — достаточно создать Word-шаблон с нужной преамбулой и тегом `[СПИСОК_ВОЕННОСЛУЖАЩИХ]`.
- **v.1.7.4 (26.02.2026):**
  - **Logic (mdlHelper):** Усовершенствована логика функции `FindColumnNumbers`. Внедрен жесткий приоритет для поиска столбца со словом "штатная" (блокирует дальнейший поиск), чтобы избежать конфликтов с системными колонками вроде "Должность командира".
  - **Logic (mdlRaportExport):** Доработан рапорт за риск: внедрен математический расчет процентов (количество суток * 2, с жестким лимитом максимум 60%) вместо вывода количества дней, а также удален вывод итогового текстового расчета внизу шаблона.
- **v.1.7.3 (25.02.2026):**
  - **Fix:** Исправлена ошибка "Type mismatch" при генерации рапортов (исправлен тип массива `p()` в функции `GetFIOWithInitials`) и исправлено дублирование строки расчета в шаблоне рапорта.
  - **DevOps (Build-Release):** Скрипт сборки релиза доработан. Теперь итоговый файл автоматически получает динамическое имя с отметкой даты и времени (например, CreateOrder_Release_20260225_143000.xlsm) для удобного версионирования сборок.
- **v.1.7.2 (25.02.2026):**
  - **Security (Ghosting):** Расширен список скрываемых модулей в скрипте сборки релиза. Теперь "призраками" (Ghost Modules) становятся не только ядро лицензирования и лента, но и все модули генерации документов. Это закрывает уязвимость UI Bypass, исключая возможность ручного запуска макросов злоумышленником после снятия пароля проекта.
  - **Feature/Data (mdlDataValidation):** В `mdlDataValidation` (функция `ValidateRowLogic`) внедрен механизм авто-сортировки периодов (Chronological Bubble Sort) и сжатия пустых ячеек. Теперь при запуске массовой валидации скрипт сначала физически сортирует периоды на листе по возрастанию даты, сдвигает их влево (закрывая дырки) и только затем производит окраску и поиск пересечений.
  - **Feature/Data (mdlDataValidation):** Добавлена поддержка тихого режима валидации (`isSilent`) и усилена логика выявления пересекающихся дат (overlapping periods).
  - **Feature/UX (mdlWordImport):** В процедуру `ExecuteWordImport` добавлен автоматический вызов тихой валидации сразу после импорта рапорта. Это позволяет пользователю моментально визуально увидеть (красная заливка) ошибочные пересекающиеся периоды, которые могли содержаться в исходном документе Word.
  - **Fix (mdlWordImport):** В функции `ApplyDictToDSOSheet` добавлена проверка на существование периода непосредственно на листе ДСО перед его вставкой. Это предотвращает создание дубликатов при повторном импорте одного и того же файла Word или при импорте разных файлов с пересекающимися периодами.
  - **Feature (mdlWordImport):** Теперь при импорте новых сотрудников, отсутствующих в листе "Штат", макрос автоматически извлекает их ФИО напрямую из таблиц Word-рапорта, а не пишет заглушку. Желтая заливка сохранена для визуального контроля новых записей.
  - **Fix (mdlWordImport):** Исправлен баг с импортом строки нумерации столбцов и добавлено принудительное применение единого стиля форматирования (Times New Roman, 12, границы) к импортируемым данным.
  - **Refactor (modActivation):** Внедрен принцип Single Source of Truth для даты публичного ознакомительного периода. Жестко закодированные значения вынесены в отдельную функцию GetPublicExpiryDate() во избежание рассинхронизации логики блокировки и отображаемого статуса.

- **v.1.7.1 (23.02.2026):**
  - **UX (mdlWordImport):** Добавлена желтая заливка (`vbYellow`) для идентификации новых сотрудников, чьи ФИО не найдены в листе "Штат" при импорте из Word.
  - **Data/Logic (mdlWordImport):** Внедрена автоматическая алфавитная сортировка листа "ДСО" (по ФИО) по завершении импорта с пересчетом порядковых номеров. Это гарантирует 100% совпадение порядка следования военнослужащих в Основном приказе и Excel-выгрузке ФРП.

- **v.1.7.0 (23.02.2026):**
  - **Licensing (modActivation):** Улучшена логика администраторской активации (AdminSetGlobalDate). Теперь при установке корпоративной лицензии (пасхалки) система автоматически очищает старые/истекшие персональные HWID-ключи (LicData, LicSign), исключая конфликт приоритетов лицензий.
  - **UX/UI (frmAbout):** Элемент отображения HWID заменен на TextBox (txtHWID) для поддержки выделения текста. Реализован функционал автоматического копирования кода оборудования в буфер обмена по двойному клику (Double-Click) через Late Binding MSForms.DataObject.
  - **Feature/Architecture (Self-Healing):** Внедрена система Self-Healing Architecture. Макрос автоматически проверяет целостность листов (ДСО, Надбавки) при событии Workbook_Open и алгоритмически воссоздает их структуру (шапки, фильтры, Freeze Panes) в случае удаления пользователем.
  - **UX/UI (mdlHelper):** Улучшена информативность ошибок при поиске столбцов в листе "Штат". Теперь функция FindColumnNumbers выводит подробное диалоговое окно с указанием конкретных отсутствующих столбцов. Система стала "умнее": макрос распознает различные варианты заголовков ("ФИО", "Фамилия", "Табельный номер", "Звание", "Должность").
  - **Fix (Memory Leak):** Добавлено принудительное закрытие фоновых процессов Excel (wb.Close False) в модулях выгрузок Алушта (mdlFRPExport) и импорте рапортов (mdlWordImport). Теперь программа не плодит пустые файлы (призрачные окна) при генерации отчетов и корректно высвобождает память при перехвате ошибок.
  - **UX/UI (frmAbout):** Реализована возможность заблаговременной активации (Proactive Activation). Теперь поле для ввода персонального ключа отображается и во время действия бесплатного периода, позволяя пользователям активировать программу до ее блокировки.
  - **UX/UI (Ribbon):** Кнопка 'Диагностика' заменена на кнопку 'О программе' (иконка Info) в группе 'Проверка и Настройки' для быстрого доступа к информации о лицензии и HWID. Обновлены обработчики ленты (mdlRibbonHandlers).

  - **Fix (mdlDataImport):** Исправлен баг "Ошибка 0" при импорте данных штата. Удален вызов метода .Select неактивного листа, а в блоке ErrorHandler реализовано предварительное сохранение Err.Number и Err.Description до вызова On Error GoTo 0.
  - **Feature (mdlWordImport):** Внедрен надежный ETL-пайплайн для импорта периодов СВО из утвержденных рапортов (Word). Таблицы конвертируются в HTML и загружаются в словарь с группировкой по Личному номеру и автоматической хронологической сортировкой.
  - **UX/UI (Ribbon & mdlRibbonHandlers):** Проведен редизайн ленты. Внедрена «умная» кнопка валидации (RunSmartValidation), которая автоматически определяет активный лист (ДСО или Надбавки) и запускает нужную проверку. Исправлены системные иконки imageMso.
- **v.1.6.0 (17.02.2026):**
  - **Licensing (modActivation):** Внедрена функция `CheckLicenseAndPrompt`. Реализован механизм "Freemium" (базовые функции доступны, экспорт блокируется).
  - **UI (frmAbout):** Обновлен интерфейс окна активации. Добавлены понятные статусы ("Ограниченная версия", "Активировано") и инструкции.
  - **Ribbon (mdlRibbonHandlers):** Установлены "ловушки" проверки лицензии на кнопки экспорта (Word/Excel).
- **v.1.5.9 (17.02.2026):**
  - **Refactor (mdlHelper):** Внедрён «Умный парсер должностей» (Smart Position Parser) с логикой Head/Body/Tail на базе `VBScript.RegExp`.
  - **Feature:** Добавлена градация обрезки наименований подразделений. Процедура `GetSettingCutBattalion` читает лист «Настройки» (ячейка B2) для условной обрезки внутренних батальонов.
  - **Fix:** Исправлена синтаксическая ошибка в `ParseDateSafe` (разнесён однострочный If/ElseIf).
  - **Restoration:** Восстановлены утраченные функции поиска (`GetStaffData`, `InitStaffColumnIndexes`) и утилиты Word.
  - **Setup:** Добавлена процедура `SetupSettingsSheet` для автоматического создания листа конфигурации.
- **v.1.5.2 (UI & Security Update)**:
  - **UI Поиска (frmSearchFIO):** Внедрен многоколоночный список результатов (5 колонок: ID, ФИО, Звание, Должность, Часть). Реализован "живой поиск" и навигация с клавиатуры (стрелки, Enter).
  - **Лицензирование (modActivation.bas):** Исправлена ошибка Type Mismatch при генерации ключей (переход на DateSerial). Внедрена защита от отката системного времени.
  - **Рефакторинг:** Удалены лишние обращения к `vbTab` в поиске, переход на честные колонки ListBox.
- **v.1.5.1 (Alushta Update)**:
  - **Интерфейс (customUI14.xml):** Кнопка "Сводный отчет" переименована в "Выгрузка Алушта/ФРП".
  - **Экспорт (mdlFRPExport.bas):** В отчеты (ДСО и Риск) добавлен столбец "Табельный номер" (4-я колонка). Данные подтягиваются из столбца "Лицо" листа "Штат" (выбирается тот столбец, который содержит цифровые значения).
- **v.1.5.0 (Licensing Update)**:
  - **Рефакторинг ядра (mdlHelper.bas):** FIO Engine — новая логика склонения ФИО (`UDFs_FIO`) на основе словарей имён; старые `SklonitFamiliya` заменены на обёртку `FIO(name, "Case")`. Date Parsing — переписана `ParseDateSafe`, исправлена ошибка «1899 года» при 2-значных годах (напр. «25» → 2025). RegExp — добавлен движок через Late Binding (`RegExpExtract`, `RegExpMatch`).
  - **Лицензирование (modActivation.bas, frmAbout):** Полная замена модуля на оффлайн-валидацию с проверкой даты окончания. Формат ключа: `XXXX-XXXX-XXXX-XXXX` (Соль, Шифрованная Дата, Шум, Хэш). В `frmAbout` — авто-форматирование ввода (авто-тире), блокировка кириллицы и спецсимволов.
  - **Интерфейс (customUI14.xml):** Редизайн вкладки «СВО Макросы»; кнопки надбавок (Экспорт, Валидация, Справочники) сгруппированы в `<menu>`. Иконки заменены на Legacy-набор (`FileSaveAs`, `Spelling`, `FindDialog`) для Excel 2010+.
  - **Валидация и экспорт:** В `mdlPaymentValidation` — мягкая проверка для «Водителей СдЕ» (достаточно одного совпадения: ВАИ, ВУ, Приказ или Марка). В `mdlRibbonHandlers` — выбор типа рапорта (ДСО или Риск).
- **v.1.4.1**: Внедрен Spec Kit, настроен .gitignore, .cursorrules.
- **2025-01-02**: Исправлены ошибки компиляции: убраны лишние префиксы `mdlHelper`, введено использование `Dictionary` для хранения UDT в коллекциях, исправлены `ByVal` на `ByRef` для параметров типа `PaymentTypeConfig`.
- **2025-01-02 (upd)**: Реализована логика экспорта надбавок в единый документ и поддержка всех маркеров шаблона (`[ФИО]`, `[ЗВАНИЕ]` и т.д.).
- **2025-01-02 (upd)**: Добавлен массовый импорт сотрудников по личным и табельным номерам с автоматическим заполнением данных.

## Журнал проверки интерфейса

- **2026-11-28 (Stage B Wave 2):** После исправления `Set-ControlTypography` (`.FontName`/`.FontSize`/`.FontBold`), проверки `.FontName` в `Test-StageBUiSafe.ps1` и `Test-*Designer.ps1`, `NumberFormat='@'` в `Sync-LocalizationWorksheet`, дедупликации `Export-BaselineFormLayoutCsv` и `WriteValues` в `frmPersonnelActionWizardV2.frm` (`FindAndLoadEmployee`, `SelectSearchMatchAt`), выполнены безопасный апгрейд и экспорт `CreateOrder.xlsm` (SHA-256 `6E994D4C49CCC06D28FE654640759C01553CFDCFD5635939ED960D041F3B36AD`, финальный backup `CreateOrderBackups/stage-b-ui-upgrade-20261128-150215/CreateOrder.before-stageb-ui.xlsm`; ранние Wave 2 backup: `20261128-134213`, `20261128-145311`). Все проверки пройдены: `Upgrade-StageBUiFormsSafe.ps1` (`STAGE_B_UI_UPGRADE_OK|locKeys=935`), `Test-StageBUiSafe.ps1` (`STAGE_B_UI_TEST_OK|csvFiles=6;visibleControls=423|STAGE_B_PROBE_OK|tips=10`), `Test-RibbonClarity.ps1` (`RIBBON_CLARITY_OK|groups=5|ids=69|actions=44|primaryAttraction=first`), `Test-ComCompileAndLegacyExportsSafe.ps1` (`VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0`, `COM_DEEP_VERIFY_ALL_OK`), `Test-BugfixRemediationSafe.ps1` (`BUGFIX_REMEDIATION_OK`) и полный Release-Gate Verify `Trash/release-gate-20261128-150448/report.md` (`exit=0`, `source-book-sync = PASS`, `full-acceptance = PASS`). Все процессы Excel/Word закрыты; ручной визуальный осмотр форм и подсказок ленты в Excel остаётся на этапе ручной приёмки.

- **2026-07-15:** Исправлен дефект проверки Д89: `mdlZP12Validation` использовал порядковый номер листа `4`, который после развития книги перестал быть листом «Штат». Модуль переведён на явное имя `Штат`; отсутствие листа даёт понятную ошибку вместо проверки несвязанного служебного листа. В ходе регрессии обнаружено, что `Test-ZP12Validation.ps1` импортировал модули в исходную книгу. Тест переписан на временную копию и на запуск VBA по фактическому имени этой копии. После исправления кодировка VBA проверена как Windows-1251, сценарий `NEW → OPEN/RESOLVED` завершился `RESULT: PASS` (`7/4/3`), а обновлённый модуль безопасно импортирован в рабочую книгу. Одновременно пройдены `Test-PersonnelEvents.ps1`, все пять адресных проверок мастера/справочников/ленты, полная `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`) и `Test-FIODeclension.ps1` (`RESULT: PASS`).

- **2026-07-14:** Медали в мастере зачисления переведены на справочник `ACHIEVEMENT`: четыре позиции с кодами `COMBAT_DISTINCTION`, `DEMINING`, `MILITARY_VALOR_I`, `MILITARY_VALOR_II` и размерами 30/20/20/10%. Выбор автоматически подставляет размер; дата и реквизиты приказа о награждении обязательны. При сохранении зачисления код, дата и реквизиты передаются в `EmployeeCurrentState`, поэтому кадровый движок создаёт срочное назначение до дня перед первой годовщиной. Рабочая книга обновлена; копия до импорта: `CreateOrderBackups\enrollment-medals-20260714-232405\CreateOrder.before-enrollment-medals.xlsm`. Адресный тест создаёт изолированное событие зачисления и проверяет перенос факта в `EmployeeCurrentState`; также пройдена полная регрессия `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`). Визуальная проверка намеренно не выполнялась без отдельного разрешения пользователя.

- **2026-07-14:** Поле ФИЗО в мастере зачисления заменено справочным комбобоксом, а процент сделан только для чтения. `EnrollmentReferenceData` автоматически получает строку «2 уровень» с 15%; при выборе уровня процент подставляется в форму и в запись. Добавлен `tools\Test-EnrollmentFizoReferenceSafe.ps1`; он и полный `Test-PaymentsEnrollmentAcceptance.ps1` завершились успешно (`ACCEPTANCE_SMOKE_OK`). Рабочая книга импортирована с копией `CreateOrderBackups\enrollment-fizo-reference-20260714-231132\CreateOrder.before-fizo-reference.xlsm`. Визуальная проверка не выполнялась по запрету пользователя на Computer Use.

- **2026-07-14:** Исправлена подготовка режима пользовательского меню кадровых действий. Ранее флаг меню задавался после вызова `UserForm_Initialize`, из-за чего форма могла построить поля перемещения вместо выбора сценария. Теперь `mdlPersonnelEvents.PreparePersonnelActionMenu` выставляет одноразовый внутренний флаг до `Load/Show`, а форма потребляет его при инициализации. `tools\Test-PersonnelActionWizardSafe.ps1` дополнен проверкой `IsActionMenu` и завершился успешно. Обновлены исходник и рабочая книга; резервная копия: `CreateOrderBackups\personnel-actions-menu-init-20260714-230601\CreateOrder.before-menu-init-fix.xlsm`. Визуальная проверка не выполнялась по запрету пользователя на Computer Use.

- **2026-07-14:** По уточнению пользователя устранён операторский маршрут через список макросов Excel: в `customUI14.xml` группа «Кадровые действия» сведена к одной кнопке «Открыть кадровые действия». Она вызывает форму выбора с пунктами «Зачисление», «Перемещение», «Исключение» и «История сотрудника»; дальнейшие сохранение и экспорт выполняются только кнопками соответствующего мастера. В `frmPersonnelActionWizard` меню создаётся без отображения остаточных кнопок лицензирования, а подготовка перемещения/исключения больше не активирует технический лист. Импортированы `ModuleLocalization`, `mdlPersonnelEvents`, `mdlRibbonHandlers` и форма; XML встроен в рабочую книгу. Упаковщик `Build-Ribbon.ps1` исправлен: ZIP-записи теперь используют стандартные разделители `/`, а не обратные слеши Windows. Копия до изменения: `CreateOrderBackups\personnel-actions-menu-20260714-225829\CreateOrder.before-personnel-actions-menu.xlsm`. Пройдены `tools\Test-PersonnelActionWizardSafe.ps1` и `tools\Test-PersonnelRibbonSafe.ps1`. Computer Use после данного решения не применялся; визуальная проверка отложена до отдельного разрешения пользователя.

- **2026-07-14:** Полный E2E на рабочей книге завершён: зарегистрирован уже сформированный приказ зачисления `Приказ_о_зачислении_E2E-20260714_14.07.2026.docx`, затем сохранены и экспортированы перемещение `EVT-20260714-204518-8488` и исключение `EVT-20260714-204523-0689`. `DocumentRegistry` содержит три записи `EXPORTED`; все три `.docx` открываются как корректные Word-пакеты и содержат «Тестов Тест Тестович». После исключения `Employees.IsActive = NO`. Резервная копия создана до сценария: `CreateOrderBackups\actual-e2e-20260714-204516\CreateOrder.before-actual-e2e.xlsm`.

- **2026-07-14:** Закрыт разрыв между мастером зачисления и кадровыми реестрами. `SaveEnrollmentFormToSheet` создаёт идемпотентное событие `ENROLLMENT`; его `EventID` сохраняется на служебном экране формы и используется экспортом для автоматической регистрации `ENROLLMENT_ORDER`. В экспортном потоке убрано штатное модальное сообщение об успехе. Добавленная изолированная проверка подтвердила `EventID`, `DocumentRegistry` и статус `EXPORTED`. `Test-PersonnelEvents.ps1` также исправлен: теперь он ищет созданное событие по фактическому ID, а не предполагает пустой журнал. После этого пройдены `Test-PersonnelEvents.ps1`, `tools\Test-PersonnelActionWizardSafe.ps1`, `tools\Test-PersonnelRibbonSafe.ps1`, `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`) и `Test-FIODeclension.ps1` (`RESULT: PASS`). Рабочая книга обновлена; копии до импорта находятся в `CreateOrderBackups\enrollment-personnel-bridge-*`.

- **2026-07-14:** Расширенная проверка формы обнаружила и устранила дефект: событие `EXCLUSION` создавало снимок и прекращало выплаты, но карточка `Employees` сохраняла `IsActive = YES`. `EnsureEmployee` теперь берёт этот статус из состояния после события; обновлённый модуль импортирован в рабочую книгу. `Test-PersonnelEvents.ps1` и расширенный `tools\Test-PersonnelActionWizardSafe.ps1` прошли после импорта; второй тест покрывает `ENROLLMENT → TRANSFER → EXCLUSION`, экспорт приказов перемещения и исключения и `IsActive = NO`.

- **2026-07-14:** При закрытых Excel и Word повторно выполнены все автоматические проверки текущего МВП: `Test-PersonnelEvents.ps1`, `tools\Test-PersonnelActionWizardSafe.ps1`, `tools\Test-PersonnelRibbonSafe.ps1`, `Test-PaymentsEnrollmentAcceptance.ps1` (`ACCEPTANCE_SMOKE_OK`) и `Test-FIODeclension.ps1` (`RESULT: PASS`). Полный тест зачисления занимает около 120 секунд; ранняя остановка с кодом 124 была вызвана только лимитом времени запуска. После штатного завершения временных процессов Excel/Word не осталось.

- **2026-07-14:** Создана подробная передача `docs/SESSION_HANDOFF_2026-07-14.md` для продолжения после потери чата. В ней зафиксированы реализованный единый интерфейс кадровых действий, нормативные правила, результаты проверок, ошибки VBA/Excel, безопасные ограничения Office-тестов и обязательный следующий сквозной сценарий.

- **2026-07-14:** В рабочей книге через Excel проверены все входы кадровых сценариев: «Мастер зачисления», «Кадровое перемещение» и «Исключение из списков». Формы открываются и корректно закрываются без сохранения; в зачислении доступны предусмотренные вкладки и действия, а в перемещении и исключении до сохранения отключено формирование приказа. Это подтверждает безопасную навигацию; полная приёмка со вводом тестового сотрудника, сохранением и Word-приказом остаётся отдельной задачей, требующей согласованных тестовых данных.

- **2026-07-14:** Лента кадровых действий очищена от отдельных кнопок «Сохранить действие» и «Сформировать приказ»: они могли быть нажаты вне выбранного сотрудника. Теперь лента только открывает нужный сценарий, а сохранение и экспорт выполняются в `frmPersonnelActionWizard`. XML проверен в исходниках и внутри `CreateOrder.xlsm`; копия до обновления — `CreateOrderBackups\personnel-ribbon-cleanup-20260714-010821\CreateOrder.before-personnel-ribbon-cleanup.xlsm`.

- **2026-07-14:** В рабочую книгу импортирован `frmPersonnelActionWizard` для сценариев перемещения и исключения. Он не требует открытия `PersonnelEventInput`, строит поля кадрового действия при открытии, загружает текущее состояние, сохраняет `EventID` и формирует Word-приказ. Расширенная изолированная проверка `tools\Test-PersonnelActionWizardSafe.ps1` прошла полную цепочку «зачисление → загрузка формы → перемещение → обновлённое состояние → Word-приказ»; вместе с повторными `Test-PersonnelEvents.ps1` и `Test-PaymentsEnrollmentAcceptance.ps1` все автоматические проверки завершились успешно. Перед финальным импортом формы создана копия `CreateOrderBackups\personnel-wizard-e2e-20260714-010554\CreateOrder.before-wizard-e2e.xlsm`.

- **2026-07-14:** Единый вход в кадровые действия установлен в `CreateOrder.xlsm`: локализованная группа ленты открывает зачисление, подготовленные перемещение и исключение, сохранение, историю и экспорт сохранённого приказа. Перед импортом создана копия `CreateOrderBackups\personnel-ui-20260714-004907\CreateOrder.before-personnel-ui.xlsm`; после импорта проверены VBA и Ribbon XML. Автоматические тесты `Test-PersonnelEvents.ps1`, `tools\Test-PersonnelRibbonSafe.ps1` и полный `Test-PaymentsEnrollmentAcceptance.ps1` пройдены. Полный тест изменён: он не завершает пользовательские процессы Office и отказывается запускаться при открытом Excel/Word.

- **2026-07-14:** Подтверждённые владельцем правила внесены в исходный код и импортированы в рабочую книгу: квалификационный уровень ФИЗО `SECOND` — 15%; четыре медальные надбавки 10/20/30% действуют один год со дня приказа о награждении. В форму, текущее состояние и назначения добавлены дата и реквизиты приказа о награждении. Изолированная приёмка пройдена; резервная копия до импорта — `CreateOrderBackups\CreateOrder_before_fizo_medals_20260714_000611.xlsm`.
- **2026-07-14:** Безопасность `Test-FIODeclension.ps1` приведена к общему правилу: вместо принудительного `Stop-Process` тест проверяет, что Excel и Word не открыты, и при занятом Office завершает запуск с понятным сообщением. Проверено при открытой рабочей книге: пользовательский Excel не был закрыт.

- **2026-07-14:** Начата реализация операторского интерфейса мастера зачисления по замечаниям пользователя. Добавлены комбинируемые справочные поля и лист `EnrollmentReferenceData`, убран дублирующий «Признак контракта», оклады сделаны только для чтения с подстановкой из справочника, введены проверки дат и идентификаторов. Полный `Test-PaymentsEnrollmentAcceptance.ps1` прошёл (`ACCEPTANCE_SMOKE_OK`). Во время первого ручного импорта строка `Attribute VB_Name` ошибочно была передана в `CodeModule.AddFromString`, что дало `Syntax error` в VBE. Книга восстановлена из `CreateOrderBackups\operator-ui-20260714-213200\CreateOrder-before-operator-ui.xlsm`; повторный импорт исключил строку и успешно скомпилирован. Продолжить визуальную переработку вкладок выплат, реквизитов и предварительного просмотра по `.spec/tasks/enrollment-operator-ui/plan.md`.

- **2026-07-14:** Продолжена визуальная переработка мастера: ежемесячные выплаты размещены в блоках «МО № 727» и «МО № 430дсп»; классность и секретность стали списками со справочными процентами. Разовые выплаты отделены от персональных и банковских реквизитов, вкладка оснований получила пояснение и более ясные подписи. Ранний тест обнаружил выход заметки о реквизитах за край вкладки; блок уплотнён, после чего полный `Test-PaymentsEnrollmentAcceptance.ps1` завершился `ACCEPTANCE_SMOKE_OK`. Рабочая книга импортирована безопасным способом и скомпилирована; копия до импорта: `CreateOrderBackups\monthly-ui-20260714-214659\CreateOrder-before-monthly-ui.xlsm`.

- **2026-07-14:** Дополнительные ежемесячные и разовые выплаты получили выпадающие списки распространённых видов, сохраняя возможность напечатать собственный вид. Предпросмотр переименован в операторские блоки: статус, готовность Word, исправления, выплаты по МО № 727 и № 430дсп, текст пунктов 1 и 2. `frmEnrollmentWizard` с этими изменениями скомпилирован в изолированной копии и импортирован в рабочую книгу; резервная копия — `CreateOrderBackups\final-ui-20260714-215209\CreateOrder-before-final-ui.xlsm`. Следующий обязательный шаг — ручная визуальная проверка формы в Excel и согласование окончательного состава/процентов справочника `EnrollmentReferenceData`.

- **2026-07-14:** Справочник мастера дополнен синхронизацией со «Штатом»: при первом обращении за сеанс подхватываются уникальные звания, ВУС, должности, разделы и воинские части, без перезаписи уже отредактированных оператором строк. Первоначальная реализация синхронизировала данные при каждом чтении и превысила лимит регрессии; исправлено флагом `enrollmentReferencesSynced`, после чего полный `Test-PaymentsEnrollmentAcceptance.ps1` завершился за ~121 секунду (`ACCEPTANCE_SMOKE_OK`). Поле основания переименовано в «Основание службы / контракта». Рабочая книга скомпилирована и обновлена; резервная копия: `CreateOrderBackups\reference-sync-20260714-220058\CreateOrder-before-reference-sync.xlsm`.

- **2026-07-14:** Ручное открытие рабочей книги подтвердило, что прежняя версия синхронизации ВУС слишком долго работала на реальном объёме «Штат». Алгоритм заменён на линейный: единожды считывает заголовок ВУС, строит множество уже известных строк справочника и добавляет только отсутствующие значения. На рабочей книге создано 129 строк за 0,15 секунды. Колонки `EnrollmentReferenceData` зафиксированы на операторских ширинах 18/20/48/14/10/60, устраняя растяжение B и C до 255. Новый модуль скомпилирован и импортирован; резервная копия: `CreateOrderBackups\reference-format-20260714-221004\CreateOrder-before-reference-format.xlsm`.

- **2026-07-15:** Визуальная приёмка с разрешённым Computer Use выполнена в открытой пользователем книге `CreateOrder.xlsm` и не изменила данные: из ленты «СВО Макросы» открыта команда «Открыть кадровые действия», проверены пункты «Зачисление», «Перемещение» и «Исключение». Карточка зачисления оказалась чистой, с ожидаемыми вкладками и справочными полями; в пустых перемещении и исключении кнопка формирования приказа отключена. Тестовые записи и Word-файлы не создавались. Следующая отдельная приёмка — только после согласования тестовых данных для сквозной цепочки и трёх приказов.

- **2026-07-14:** При повторной ручной проверке VBE подтверждено, что текущий `mdlEnrollmentWorkflow` не содержит ошибочно импортированной строки `Attribute VB_Name` — код начинается с `Option Explicit`. В исходнике `frmEnrollmentWizard` исключён повторный вызов `EnsureEnrollmentInfrastructure` внутри `UserForm_Initialize`: инфраструктуру подготавливает публичная команда открытия, а вторичный запуск мог повторно обращаться к шаблону Word и задерживать форму. Форма импортирована в рабочую книгу из резервной копии `CreateOrderBackups\form-init-import-20260714-223035\CreateOrder-before-form-init-import.xlsm`; изолированная инициализация заняла 216 мс. После импорта полный `Test-PaymentsEnrollmentAcceptance.ps1` выдал `ACCEPTANCE_SMOKE_OK`; ручное открытие в Excel подтвердило отсутствие VBE и чистую карточку с ожидаемыми комбобоксами и вкладками.

- **2026-07-13:** Начата ручная проверка цепочки `ENROLLMENT → TRANSFER → EXCLUSION` в рабочей книге. Перед началом сохранена резервная копия `CreateOrder_before_manual_ui_e2e_20260713_224251.xlsm`. Книга и лист `PersonnelEventInput` открываются; до сохранения формы управление через Computer Use потеряло активное окно. Данных и документов не создано. Ручная проверка не имеет статуса `PASSED` и должна быть повторена с чистого состояния.

- **2026-07-15:** В `CreateOrder.xlsm` безопасно импортированы `ModuleLocalization`, мастер зачисления, модули зачисления/экспорта и правила надбавок после резервной копии `CreateOrderBackups\enrollment-clarity-20260715-212009`. Справочник нормализован до общевойсковых званий от рядового до полковника; выпадающий список исключает дубли. В книге подтверждены БИК, ФИЗО 80/90/100 и скрытие технических листов. После импорта повторно пройден `Test-PersonnelEvents.ps1`. Основной тест зачисления ранее дошёл до завершающих Word-сценариев, но внешняя команда была завершена по лимиту 120 секунд; повтор с лимитом 300 секунд завис в Office и был остановлен. Граф кода обновлён.

- **2026-07-15:** Реализована ревизия пользовательских форм перемещения и исключения: добавлены автоподсказки поиска по ФИО/личному/табельному/внутреннему номеру, компактные блоки полей, явные действия поиска/сохранения/Word и защита от закрытия несохранённой карточки. Для устранения задержек `EnsurePersonnelEventInfrastructure` кэшируется в рамках сеанса. В ходе проверки устранена критическая ошибка импорта: LF-окончания `.frm` заставляли Excel импортировать форму как компонент Type 1, отчего VBE показывал `VERSION`/`Begin` в обычном модуле и выдавал `Invalid outside procedure`; после нормализации CRLF импорт даёт Type 3. Резервная копия перед обновлением: `CreateOrderBackups\personnel-action-autosearch-installed-20260715-221426\CreateOrder.before-personnel-action-autosearch.xlsm`; изолированные тесты мастера и ленты пройдены. Визуальная проверка намеренно не запускалась — пользователь попросил не использовать Computer Use во время работы в Excel.

- **2026-12-22 (релиз):** Собрана защищённая релизная сборка `CreateOrder_Release_20261222_033832.xlsm` (`SHA: 5EBD2ED7A7AE853883063983779723307495AE545A4BFD96536621CF2B960F26`, `2 610 606` байт, `ghosted modules=10`) из текущего `CreateOrder.xlsm` (`SHA: C20165E0...`, сохранён владельцем с паролем VBA `DPB=` поверх проверенного среза `870B3906...`). Размещена в `CreateOrderReleases/CreateOrder_Release_20261222_033832.xlsm` (вместе со `Список 2.docx`) и скопирована в корень проекта рядом с `CreateOrder.xlsm`. Проверки: `RELEASE_OPENXML=OK|entries=55`, `RIBBON_CLARITY_OK|embeddedSync=ok`, `RELEASE_COM_OPEN=OK|sheets=31|calc=-4105`, `OFFICE_LEFT=0`.

- **2026-12-22 (VBE compile & lint):** Исправлена ошибка компиляции `frmAbout` (удалён несуществующий `btnClose.Cancel = True`), устранены runtime-кракозябры в `frmAttractionTransferPreview` и `New-OperatorWorkflowFormsDesigner.ps1`, очищены от mojibake и переведены в Windows-1251 `mdlDataValidation.bas`, `mdlFRPExport.bas`, `ModuleLocalization.bas` и `frmSearchFIO.frm` (`STATIC_LINT_ISSUES=0`, `PS_SYNTAX_ERRORS=0`). В `Invoke-CreateOrderReleaseGate.ps1` добавлен обязательный первый этап `com-compile-and-legacy-exports` (`Debug -> Compile VBAProject`). Импорт в `CreateOrder.xlsm` выполнен с backup `CreateOrderBackups/operator-workflow-v2-20261222-032552/CreateOrder.before-operator-workflow-v2.xlsm` (новый SHA: `870B3906FE1823335CBB80E113A5AC1D7FA427ABB33B51AEB23A0FC30D38934D`). Полный Verify `Trash/release-gate-20261222-032629/report.md`: `exit=0`, все автоматические gates `PASS`, `manual-owner-gate=WARN` (`-SkipManual`).

- **2026-12-22 (UI/UX):** Выполнена ремедиация ленты и форм: заменены 8 несуществующих в Excel `imageMso` и разделены иконки 6 документов (`ICON_VERIFY|total=39|broken=0`), добавлена регрессионная проверка в `Test-RibbonClarity.ps1`, кнопка «4. Перенести в ДСО» отделена от «3. Проверить журнал», в `CenterUserFormOnMonitor` добавлена DPI-автопрокрутка, в 8 активных формах настроен `Cancel = True` (`Esc`) и единый `Segoe UI` в `frmSelectEmployee`. Четыре боевые формы ДСО перегенерированы через Excel Designer (`tools/New-OperatorWorkflowFormsDesigner.ps1 -Overwrite`): `oob=0|overlaps=0|tight=0`, кэшированный поиск и `DblClick` в `frmAttractionJournalStaffPicker`. Импорт в `CreateOrder.xlsm` выполнен с backup `CreateOrderBackups/operator-workflow-v2-20261222-031029/CreateOrder.before-operator-workflow-v2.xlsm` (новый SHA: `A0F661A7736EF503DA5544C49FAD860A3200C67DFABB2CA5FBAB7D9EBC2D4AB3`). Защитная проверка не стала удалять непустые ячейки `ДСО!ZX:AAA` (строки 1 и 200–208). Полный Verify `Trash/release-gate-20261222-031127/report.md`: `exit=0`, `manual-owner-gate=WARN` (`-SkipManual`).

- **2026-12-22:** Проведён независимый read-only аудит и затем устранены подтверждённые дефекты `DEF-01..DEF-04` и архитектурные пробелы (`mdlRiskExport` `E:AZ` и буфер `lastRow * 24`, восстановление `Application.Calculation` при отмене/сохранении и `OpenAttractionJournal` при `mLoadedYear=0`, запрет усечённого сохранения при остановке пакета и честный проброс ошибок в package-режиме для `MAIN`/`RISK`/`DSO_REPORTS`/`RISK_REPORTS`/`CERTIFICATE`, `UserForm_QueryClose` и `CenterUserFormOnMonitor` для 4 новых форм, `hasCriticalErrors` для чётных столбцов, overflow-защита `ParseDateSafe`, `LoadOperatorWorkflowV2LocalizationSafe` на 170 ключей в `ModuleLocalization.bas`, CP1251 для `mdlPaymentTypes.bas`/`mdlReferenceData.bas`, допуск `Default xml` в `Test-RibbonClarity.ps1`/`Install-OperatorWorkflowV2Safe.ps1`, проверка `workbook-modules/` в `source-book-sync`). Импорт выполнен в закрытую `CreateOrder.xlsm` с backup `CreateOrderBackups/operator-workflow-v2-20261222-014032/CreateOrder.before-operator-workflow-v2.xlsm` (`DF559DC4...` → `7EA1C2787491C2AD01FE93AE55EFAE2FBE67BA37BE8C96B761893B242C1E2D56`). Подтверждены адресные пробы (`RIBBON_CLARITY_OK`, `LOC_CHECK|total=143|missing=0`, `CHECK_INIT_CALC=-4105`, `CHECK_CANCEL_CALC`, `CHECK_PARSE_DATE`, `CHECK_EVEN_RED`, `CHECK_RISK_BA`, `CHECK_RISK_22`, `PARTIAL_FAILURE_CHECKS_OK`) и полный Verify `Trash/release-gate-20261222-015540/report.md` (`exit=0`, `manual-owner-gate=WARN` из-за `-SkipManual`). `OWNER_ACCEPTANCE` и visible target-DPI остаются `NOT_RUN`.

- **2026-12-22 (журнал без «Основание» и `ДСО!E1:AZ1`):** По запросу владельца полностью удалена колонка «Основание» из `Журнал привлечения` (переход с 39 на 38 колонок `A:AL`: дни `E:AI`, «Итого дней» `AJ`, «Действие» `AK`, «Проверка» `AL`, `AM` очищена) и проверка `basis_required` из `mdlAttractionJournal.bas`; `mdlOperatorWorkflowV2.SkipJournalRowByPersonalNumber` переведён на `mdlAttractionJournal.JOURNAL_ACTION_COLUMN` (`37`). `ЖурналДанные` получил идемпотентную миграцию удаления `F=Basis` (5 строк декабря 2026 сохранены) и справочные списки `AO:AQ`. Выполнен редизайн журнала (`Segoe UI`, выравнивание, границы, выделение выходных/дней вне месяца, закрепление областей `E8`, чистые русские строки `JText` включая исправление `too_many_pairs`, отсутствие нулей в пустых строках). Через именованные диапазоны `JournalMonths`, `JournalYears`, `JournalActions` настроены выпадающие списки для `B4` (месяц: список + ручной ввод числа/названия/префикса), `D4` (опциональный год: список + ручной ввод + автоподстановка текущего года при пустом значении и отображение в ячейке из `OpenAttractionJournal`) и `AK8:AK300` (действие). В `Install-OperatorWorkflowV2Safe.ps1` добавлено восстановление всех 24 пар заголовков `ДСО!E1:AZ1` (`DSO_HEADERS_BAD=0|AA1=Начало12|AB1=Конец12|AY1=Начало24|AZ1=Конец24`). Запароленная книга (`C20165E0...`) сохранена в `CreateOrderBackups/before-journal-ui-dso-headers-20261222-210145/CreateOrder.password-protected.xlsm` (пароль нигде не хранился). Импорт выполнен в разблокированную базу `HEAD`; итоговый SHA `CreateOrder.xlsm` — `4A072C8E0B5DA731E204857B58265A8DC76577FA3EEE9C2C456E213D403651F9`. Обновлены 5 автотестов журнала/оператора; полный Verify `Trash/release-gate-20261222-210936/report.md`: `exit=0`, все 34 автоматических gates `PASS`, `manual-owner-gate=WARN` (`-SkipManual`), `VBA_UTF8_ISSUES=0`, `PS_SYNTAX_ERRORS=0`, `OFFICE_LEFT=0`. Спецификация: `.spec/tasks/journal-ui-and-dso-headers-2026-12-22.md`. Commit/push и пересборка релиза не выполнялись.

- **2026-12-22 (удаление legacy-листов):** Из `CreateOrder.xlsm` удалены неиспользуемые листы `Обновления` (`Лист2`) и `Мастер_Зачисления` (`Лист10`) (`TOTAL_SHEETS=29|HAS_UPDATES=False|HAS_MASTER=False`). В `tools/Install-OperatorWorkflowV2Safe.ps1` добавлено идемпотентное удаление с явным `DisplayAlerts = $false`/`EnableEvents = $false` и проверкой (поймано, что `Workbook_Open` сбрасывал `DisplayAlerts` в `True` и скрытое удаление молча игнорировалось). Обновлены `tools/Install-AttractionJournalSafe.ps1`, `tools/Cleanup-TestPersonnelData.ps1` и удалён fallback в `Test-PaymentsEnrollmentAcceptance.ps1`. Backup: `CreateOrderBackups/operator-workflow-v2-20261222-223320/CreateOrder.before-operator-workflow-v2.xlsm`; новый SHA `CreateOrder.xlsm` — `13F33BE7F1FD294BBA0FA95D5E725CF052C84950AF8075B02139B2A3BA110B89`. Полный Verify `Trash/release-gate-20261222-223403/report.md`: `exit=0`, все 34 автоматических gates `PASS`, `manual-owner-gate=WARN` (`-SkipManual`). Commit/push и пересборка релиза не выполнялись.

- **2026-12-23 (коммит и релиз):** Все изменения закоммичены в `main` (`b5c4ff0`), собрана релизная сборка `CreateOrder_Release_20261223_013541.xlsm` (`2 012 715` байт, `SHA: 694A7067FA0BE2B574E7AF2E7B6579A241CE2A99A11730E9F9337FBE5C759242`, `ghosted modules=10`), размещена в `CreateOrderReleases/` (вместе со `Список 2.docx`) и скопирована в корень рядом с `CreateOrder.xlsm` (`GIT_IGNORED=True`). Проверки: `RELEASE_OPENXML=OK|entries=53|sheets=29|obsoleteAbsent=True`, `RIBBON_CLARITY_OK|...|embeddedSync=ok`, `RELEASE_COM_OPEN=OK|sheets=29|calc=-4105`.

- **2026-12-25 (`frmSearchFIO` v2, PDF-инструкция и релиз):** Переработана форма `frmSearchFIO` (двойной щелчок `ДСО!B:C`) через `tools/New-SearchFioFormDesigner.ps1` (`Segoe UI 9pt`, `oob=0|overlaps=0`, 19 ключей `form.search_fio.*` в `ModuleLocalization.bas` и `Install-OperatorWorkflowV2Safe.ps1`, кэшированный поиск, карточка без `[поле]`, счётчик `(N из 24, всего M дн.)`, реальные `Date`/`dd.mm.yyyy`, необязательное «Основание», видимое `Удалить` со сдвигом строго в `E:AZ`, закрытие по `Esc`). Backup запароленной копии: `CreateOrderBackups/before-frmSearchFIO-redesign-20261225-023444/CreateOrder.password-protected.xlsm`; новый SHA `CreateOrder.xlsm`: `A2462C58C843E5870A3AA58CD245E78F44B03C68215CE8E07B0E4CB43898E05C`. Целевые пробы: `SEARCH_FIO_PROBE_OK`, `SEARCH_FIO_ACTIONS_OK` (`OFFICE_LEFT=0`). Переписан `docs/UserGuide.md` (схема v2, 6 групп), создан `tools/Build-UserGuidePdf.ps1` (headless Edge), собран и постранично проверен 6-страничный `docs/Инструкция_пользователя_CreateOrder.pdf` (`445 223` байт, SHA `8A1F57E144A0FFA6799751D4CD0785FD2BD6AA51F6F73D4FF400B412B355337D`). Собрана `CreateOrder_Release_20261225_024450.xlsm` (`2 023 215` байт, SHA `1DADC79CB5C94329469754C9FC6E9AD35E97A07A7556BCB916530BCABE8A4B08`, `ghosted modules=10`), скопирована в корень (`GIT_IGNORED=True`), PDF скопирован в `CreateOrderReleases/`. Проверки: `RELEASE_OPENXML=OK|entries=53|sheets=29`, `RIBBON_CLARITY_OK|...|embeddedSync=ok`, `RELEASE_COM_OPEN=OK|sheets=29|calc=-4105`, `VBA_UTF8_ISSUES=0`, `PS_SYNTAX_ERRORS=0`, `OFFICE_LEFT=0`. Полный 34-этапный Verify `Trash/release-gate-20261225-024850/report.md`: **`exit=0`**, все 34 автоматических проверки — **`PASS`**, `manual-owner-gate=WARN` (`-SkipManual`). Закоммичено в `main` и отправлено в `origin/main`.
