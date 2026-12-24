# Спецификация: редизайн формы `frmSearchFIO` (двойной щелчок по `ДСО!B:C`), актуальная PDF-инструкция и релиз

Дата: `2026-12-25`
Статус: `AUTOMATED_PASS_WITH_OWNER_GATE`

## 1. Цель

1. Полностью переработать форму **`frmSearchFIO`**, открывающуюся по двойному щелчку в столбцах `B` («ФИО») или `C` («Личный номер») листа **`ДСО`**, приведя её к единому стилю приложения (`Segoe UI 9pt`, чёткая сетка, отсутствие заглушек `[поле]` и `Статус: ...`, видимая кнопка «Удалить», закрытие по `Esc`, автоцентровка и прокрутка на низком разрешении / высоком DPI).
2. Исправить подтверждённые дефекты текущей `frmSearchFIO`:
   - жёсткое ограничение зоны периодов **`ДСО!E:AZ`** (колонки `5..52`, до 24 пар) при чтении, добавлении, редактировании, удалении и уплотнении (запрет записи/затирания `BA:BH` и правее);
   - запись реальных значений `Date` с форматом `dd.mm.yyyy` вместо строковых дат;
   - необязательное поле «Основание» (`cmbReason`) без ломки `ДСО!D` разбиением по запятой на каждый период;
   - быстрый кэшированный поиск в памяти по листу `Штат` (`ФИО`, `Личный номер`, `Звание`, `Должность`, `Часть`) вместо построчного сканирования листа на каждый символ;
   - показ длительности каждого периода (дней), счётчика `N из 24, всего X дн.` и личного номера в карточке военнослужащего;
   - обработка ошибок с сохранением настроек Excel (`ScreenUpdating`).
3. Актуализировать руководство пользователя (`docs/UserGuide.md`) под реальную текущую ленту **`СВО Макросы`** (6 групп v2, без устаревших кнопок Variant 1) и сгенерировать актуальный **`docs/Инструкция_пользователя_CreateOrder.pdf`** через воспроизводимый скрипт `tools/Build-UserGuidePdf.ps1` (headless Edge/Chrome), визуально проверить страницы.
4. Выпустить и проверить новый релиз (`CreateOrder_Release_<stamp>.xlsm` + `Список 2.docx` + `Инструкция_пользователя_CreateOrder.pdf` в `CreateOrderReleases/` и копия `.xlsm` рядом с основной книгой).

## 2. Затрагиваемые файлы

- `CreateOrder.xlsm.modules/ModuleLocalization.bas` (Windows-1251)
- `tools/New-SearchFioFormDesigner.ps1` (UTF-8 BOM)
- `CreateOrder.xlsm.modules/frmSearchFIO.frm` + `frmSearchFIO.frx` (перегенерированы через Excel Designer)
- `tools/Install-OperatorWorkflowV2Safe.ps1` (UTF-8 BOM)
- `CreateOrder.xlsm` (резервная копия запароленной книги в `CreateOrderBackups/`, импорт в разблокированную базу `HEAD`)
- `docs/UserGuide.md` (UTF-8)
- `tools/Build-UserGuidePdf.ps1` (UTF-8 BOM)
- `docs/Инструкция_пользователя_CreateOrder.pdf`
- `docs/PROJECT_STATUS.md`, `.spec/PROJECT_CONTEXT.md`

## 3. Критерии приёмки

1. `frmSearchFIO` создаётся через Excel Designer без наложений/обрезок (`oob=0`, `overlaps=0`, `tight=0`), `btnDeletePeriod.Visible = True`, `btnClose.Cancel = True`, шрифт `Segoe UI`.
2. Целевая COM-проба `frmSearchFIO` на disposable-копии подтверждает: загрузку данных из `Штат`/`ДСО`, отсутствие `[поле]`, добавление с пустым `Основание`, запись настоящих `Date`, блокировку 25-й пары без порчи `BA:BB`, правку и удаление со сжатием строго в `E:AZ`.
3. `Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual` завершается `exit=0`, все 34 автоматических проверки — `PASS`.
4. `docs/Инструкция_пользователя_CreateOrder.pdf` визуально проверен по страницам (читаемая кириллица, актуальные кнопки ленты, без обрезки).
5. Новый релиз собран, прошёл OpenXML + `Test-RibbonClarity.ps1` + read-only COM-проверку (`sheets=29|calc=-4105`), рядом с основной книгой размещена копия релиза, `OFFICE_LEFT=0`.

## 4. Фактический статус выполнения (2026-12-25)

- `frmSearchFIO`: переработана и импортирована (`A2462C58...`), `oob=0|overlaps=0`, `SEARCH_FIO_PROBE_OK`, `SEARCH_FIO_ACTIONS_OK` (`OFFICE_LEFT=0`).
- `com-compile-and-legacy-exports` и `source-book-sync`: `PASS` (`Trash/release-gate-20261225-024231/report.md`).
- `docs/UserGuide.md` и 6-страничный `docs/Инструкция_пользователя_CreateOrder.pdf`: обновлены и визуально проверены постранично (`445 223` байт, SHA `8A1F57E1...`).
- `CreateOrder_Release_20261225_024450.xlsm`: собран (`ghosted modules=10`, `2 023 215` байт, SHA `1DADC79C...`), скопирован в корень (gitignored), PDF скопирован в `CreateOrderReleases/`, `RELEASE_OPENXML=OK`, `RIBBON_CLARITY_OK|embeddedSync=ok`, `RELEASE_COM_OPEN=OK|sheets=29|calc=-4105`, `VBA_UTF8_ISSUES=0`, `PS_SYNTAX_ERRORS=0`, `OFFICE_LEFT=0`.
- Полный 34-этапный Verify (`Trash/release-gate-20261225-024850/report.md`): **`exit=0`**, все **34 автоматических проверки — `PASS`**, `manual-owner-gate=WARN` (`-SkipManual`).
- Остаётся только ручной `owner-gate`: визуальная проверка `frmSearchFIO` и ленты на целевом DPI; при необходимости — штатный пароль VBA перед распространением.
