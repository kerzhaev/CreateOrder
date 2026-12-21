# План реализации компактной ленты CreateOrder: вариант 1 — 08.12.2026

Спецификация: [operator-surface-2026-12-08.md](operator-surface-2026-12-08.md).

## Baseline

- Рабочая база — фактическое грязное дерево ветки
  `piscine/attraction-journal-20261206`, а не чистый `HEAD` и не старая
  резервная копия.
- Перед изменением зафиксировать актуальный `HEAD`, status, SHA книги,
  исходный и встроенный Ribbon XML, список открытых Office-процессов и
  адресный diff.
- Посторонние изменения, включая журнал, граф, документацию и локализацию,
  сохраняются.

## Порядок работ

1. Обновить контракт и план варианта 1 до правок кода.
2. Перестроить только `resources/customUI14.xml`: пять групп в новом порядке,
   прямые команды и компактные меню; убрать `documentOtherMenu`.
3. В `mdlRibbonHandlers.bas` добавить общий приватный маршрут рапорта и два
   публичных Ribbon-callback с явным режимом; сохранить лицензию, обработку
   ошибок и `Application.ScreenUpdating`.
4. В `mdlAttractionJournalRibbon.bas` заменить прямые англоязычные ошибки на
   локализованные сообщения и оставить активный лист/двухфазность в
   `mdlAttractionJournal`.
5. Исправить `OnManageReferencesClick`, чтобы команда не пыталась активировать
   скрытый лист без безопасного возврата к скрытому состоянию.
6. Синхронизировать новые подписи, подсказки и сообщения в
   `ModuleLocalization.bas` и в листе `Localization`, не трогая остальные
   значения пользователя.
7. Обновить `Test-RibbonClarity.ps1`, installer и release gate по новому
   контракту. Проверки должны смотреть на порядок/подписи/вложенность и
   callback-ы, а не на старые имена контейнеров.
8. Собрать staging-кандидат из текущей `CreateOrder.xlsm`, импортировать
   изменённые VBA-компоненты только в копию, внедрить Ribbon XML и выполнить
   XML/source-book/COM-журнал/Word/regression/release-gate проверки.
9. Если Excel и Word закрыты, создать backup именно текущей рабочей книги и
   импортировать проверенный вариант штатным безопасным установщиком.
10. Повторить адресные проверки на установленной книге и обновить
    `docs/PROJECT_STATUS.md`, `.spec/PROJECT_CONTEXT.md` и `docs/UserGuide.md`.

## Проверки и evidence

- `tools/Test-RibbonClarity.ps1` — новый контракт варианта 1.
- `tools/Test-AttractionJournalSafe.ps1 -WorkbookPath <candidate>` — журнал,
  preview/commit/persistence, маркеры, видимость листов и отсутствие shapes.
- `tools/Test-ComCompileAndLegacyExportsSafe.ps1 -WorkbookPath <candidate>` —
  компиляция и старые Word-маршруты.
- `tools/Invoke-CreateOrderReleaseGate.ps1 -WorkbookPath <candidate>
  -Mode Verify -SkipManual` — полный автоматический gate.
- Open XML: embedded `customUI/customUI14.xml`, уникальные ID, отсутствие
  `Print_Area`-конфликтов.
- Ручная визуальная проверка в настольном Excel — отдельный
  `UI_VISUAL_VERIFIED`; COM/XML её не заменяют.

## Финальные статусы и evidence — 08.12.2026

- `SOURCE_VERIFIED=PASS`: исходный `resources/customUI14.xml` и embedded
  `customUI/customUI14.xml` совпадают; `Test-RibbonClarity.ps1` подтвердил
  `groups=5`, `ids=69`, `actions=49`, уникальные IDs, callbacks и порядок
  `mainExport,riskOrder`; исходники VBA прошли проверку Windows-1251/CRLF.
- `TEST_VERIFIED=PASS` для адресных автоматических проверок на кандидате и
  рабочей книге. Журнал вернул
  `ATTRACTION_JOURNAL_TEST_OK|preview=PASS|commit=PASS|persistence=PASS|markers=PASS|leap=PASS|explicit-clear=PASS|rollback=NOT_RUN`;
  COM вернул `VBE_FULL_COMPILE_OK|enabled_after=False|dialogs=0` и
  `COM_DEEP_VERIFY_ALL_OK`; `MainExport`, `RaportExport`, `RiskExport` и
  `SpravkaExport` прошли smoke-маршруты.
- `MIGRATION_VERIFIED=PASS`: кандидат
  `Trash/operator-surface-variant1-20261208-024116/CreateOrder.variant1-candidate.xlsm`
  имеет SHA `3F7506CA39949C157BCD60550876400BBBD67327E4D065CE9C1838957ED25019`;
  рабочая книга после импорта имеет SHA
  `58603574E0C83BE427EB52192B789762AA807D71BCD26FBD5C492E66EEC54D0D`.
  Backup непосредственно перед импортом:
  `CreateOrderBackups/attraction-journal-installed-20261208-221613/CreateOrder.before-attraction-journal-install.xlsm`, SHA
  `56A852CE619BBB984B7F2593D7ACD8020A1149C055DB9BDF39F77FA0F82B9082`.
- `UI_VISUAL_VERIFIED`: `NOT_RUN`, если владелец не выполнит видимый клик в
  Excel.
- `ARCHITECTURE_VERDICT=PENDING`: результат оставлен независимому проверяющему
  агенту; `rollback injection=NOT_RUN`.

Полный автоматический release-gate не заявляется как чистый итоговый отчёт:
первый запуск прошёл все выполненные проверки до ошибки чтения Windows
PowerShell-скрипта Ribbon без BOM; BOM исправлен, standalone-проверка Ribbon
прошла. Второй запуск был прерван до формирования отчёта. Этот план отражает
фактически проверенные адресные результаты и не маскирует пропущенные owner/
architect gates.
