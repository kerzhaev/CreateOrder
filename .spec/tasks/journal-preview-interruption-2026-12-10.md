# Исправление остановки команды «Проверить перенос»

## Симптом

После нажатия `СВО Макросы → Рапорты и справки → Журнал → ДСО → Проверить
перенос` строки журнала успевают получить значения проверки (`Ок (N)`), но
preview не завершается, перенос в `ДСО` не становится доступным, а VBA
останавливается в режиме Break на `mdlAttractionJournal.SetPrintSettings`,
строка `.LeftMargin = Application.InchesToPoints(0.25)`.

## Причина

Маршрут preview вызывал `PersistVisibleJournalToKey(..., True)`. Флаг
`RefreshLayout=True` запускал `UpdateMonthDayStyles` и полную настройку
`PageSetup` прямо во время проверки/сохранения данных. После сброса флагов
модуля при открытии книги `EnsureAttractionJournalInfrastructure` также мог
вызвать `LoadJournalMonth`, который повторно вызывал `SetPrintSettings`.

## Исправление

1. Для уже настроенного листа инфраструктура определяется read-only и только
   считывает месяц/год; `LoadJournalMonth` не запускается на fast path.
2. `PersistVisibleJournalToKey` больше не принимает `RefreshLayout` и не меняет
   `PageSetup` во время добавления, preview или подтверждения.
3. `LoadJournalMonth` больше не вызывает `SetPrintSettings`.
4. `SetPrintSettings` остаётся только в одноразовом
   `ConfigureJournalWorksheet` для новой/восстанавливаемой структуры.

Дополнительно проверено на точных данных со скриншота: личный номер остаётся
каноническим ключом строки. Если в журнал вручную вставлены ФИО и личный номер,
но звание оставлено пустым, звание берётся из листа `Штат`; непустое
противоречащее звание или ФИО по-прежнему блокирует строку. Это устраняет
ложный `staff_identity_mismatch`, не записывая автоматически значения обратно
в журнал. Для новой строки, которой ещё нет в `ДСО`, существующее бизнес-правило
сохраняется: в колонке `Основание` должно быть непустое значение.

## Приёмка

- Компиляция VBE без ошибок.
- Exact-flow на копии с четырьмя сотрудниками и номерами `Ю-111131`…`Ю-111134`:
  `Проверить перенос` строит preview, затем `Подтвердить перенос` записывает
  периоды в `ДСО`.
- Никакого вызова `SetPrintSettings` из preview/commit/persist path.
- Существующие проверки журнала, Ribbon и COM не регрессируют.
- Рабочая книга импортируется только после проверки на disposable-копии и с
  backup; открытое пользовательское окно Excel через COM не изменяется.

Фактический exact-flow на disposable-копии с четырьмя строками пользователя:

- без основания preview корректно завершился и вернул четыре блокировки
  `Нужно основание для новой строки`, вместо остановки VBA;
- после заполнения основания тест дал
  `preview=OK|4`, `commit=OK|Результат: изменено=0; добавлено=4; пропущено=0;
  без изменений=0`, а номера `Ю-111131`…`Ю-111134` появились в `ДСО` в
  строках 209–212;
- VBE-компиляция кандидата завершилась без диалога ошибки:
  `compileBefore=True|compileAfter=False`;
- регрессионный тест сохранил
  `ATTRACTION_JOURNAL_TEST_OK|activation-copy=PASS|deferred-calc=PASS|macro-totals=PASS|preview=PASS|commit=PASS|persistence=PASS|markers=PASS|leap=PASS|explicit-clear=PASS|rollback=NOT_RUN`.

## Состояние

`IMPLEMENTED_AND_IMPORTED` — оба исходных патча проверены на disposable-копии и
импортированы в закрытый `CreateOrder.xlsm` скриптом
`tools/Install-JournalPreviewGuardSafe.ps1`. Создан backup
`CreateOrderBackups/journal-preview-guard-installed-20261210-033846/`;
SHA-256 до импорта
`6E46D9285220DA01D5A8FDFDEE47ADAC902B4B64D4C4884ED49BAC96130A897C`, после
импорта
`5E0760081A2036A73E195A29FDD139A1E9A86A92A2B3759C37961CF26DD3D8DB`.
После импорта повторены `ATTRACTION_JOURNAL_TEST_OK`, read-only сверка
embedded-модуля и VBE-компиляция. Видимая ручная проверка владельцем намеренно
не запускалась по его просьбе.
