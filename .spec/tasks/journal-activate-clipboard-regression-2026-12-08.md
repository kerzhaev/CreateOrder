# Регрессия активации «Журнал привлечения»: буфер обмена и зависание — 08.12.2026

## Симптом владельца

При копировании фамилии/текста и переходе на лист `Журнал привлечения` Excel
показывает длительное вращение индикатора занятости, а скопированный текст
исчезает из режима копирования/буфера. Пользователь не нажимает команду
переноса в `ДСО`; проблема возникает уже на простом переходе на вкладку.

## Подтверждённая причина

`workbook-modules/Лист30 (Журнал привлечения).bas` вызывает
`mdlAttractionJournal.HandleAttractionJournalActivate` из `Worksheet_Activate`.
До исправления этот обработчик на каждом переходе вызывал
`EnsureAttractionJournalInfrastructure`, а тот без проверки состояния повторно
выполнял `ConfigureJournalWorksheet`: форматировал строки 8–300, записывал
формулы итогов, стили, границы, ширины столбцов и настройки печати. Запись на
лист во время Excel copy-mode отменяет copy-mode и создаёт наблюдаемую потерю
скопированного текста; большой объём COM/VBA-записи создаёт «крутящийся» Excel.

## Контракт исправления

1. Простая активация вкладки `Журнал привлечения` не должна форматировать,
   очищать, перезаписывать ячейки, менять `CutCopyMode` или вызывать расчёт.
2. `Worksheet_Activate` должен только прочитать период и синхронизировать
   внутреннее состояние модуля.
3. Полная инфраструктурная подготовка и загрузка сохранённого месяца допускаются
   перед явными операциями Ribbon: добавление сотрудников, preview, confirm,
   cancel/open journal.
4. Существующая двухфазность переноса, активный-лист guard, локализация и
   безопасный импорт document-модуля сохраняются.
5. Регрессия должна проверять: активация не вызывает тяжёлой инфраструктурной
   процедуры, `Application.CutCopyMode` не сбрасывается, а COM-проход на
   disposable-копии завершается без зависшего Excel.

## План и evidence

- Обновить `mdlAttractionJournal.bas` с лёгким activation-path и одноразовой
  проверкой инфраструктуры перед командами.
- Расширить `tools/Test-AttractionJournalSafe.ps1` статическим и COM-тестом
  активации/clipboard-preservation.
- Собрать staging-копию из текущей рабочей книги, выполнить журнал,
  компиляцию и legacy export smoke.
- После закрытия Office создать backup текущей книги и импортировать исправление
  штатным `tools/Install-AttractionJournalSafe.ps1`.
- Обновить `docs/PROJECT_STATUS.md`, `.spec/PROJECT_CONTEXT.md` и
  `docs/UserGuide.md` только по фактическому результату.

## Фактический результат — 08.12.2026

- `SOURCE_VERIFIED=PASS`: `HandleAttractionJournalActivate` теперь только
  читает `B4`/`D4` и синхронизирует состояние модуля. Он не вызывает
  `EnsureAttractionJournalInfrastructure`, `ConfigureJournalWorksheet`,
  `LoadJournalMonth`, `Calculate`, `CutCopyMode` или запись ячеек.
- `TEST_VERIFIED=PASS`: сначала старый embedded-код воспроизвёл дефект как
  `ATTRACTION_JOURNAL_TEST_FAIL|line=10|Activating Журнал привлечения cancelled Excel copy-mode`; после исправления disposable-кандидат и рабочая книга вернули
  `ATTRACTION_JOURNAL_TEST_OK|activation-copy=PASS|preview=PASS|commit=PASS|persistence=PASS|markers=PASS|leap=PASS|explicit-clear=PASS|rollback=NOT_RUN`.
  Дополнительно прошли `VBE_FULL_COMPILE_OK`, четыре legacy export smoke и
  `COM_DEEP_VERIFY_ALL_OK`.
- `MIGRATION_VERIFIED=PASS`: новый backup актуального состояния до импорта —
  `CreateOrderBackups/attraction-journal-installed-20261208-230129/CreateOrder.before-attraction-journal-install.xlsm`, SHA
  `1B5483A208D56526B4DFF266FE3185AC3EAD5482D4726FC76B08B0CD8AD3365D`;
  рабочая книга после исправления имеет SHA
  `430A09E48C9ECC421D0014D856B78D9ED3073C108A2F7A7294AE3B55BBD3B0F2`.
- `UI_VISUAL_VERIFIED=NOT_RUN`: повторный видимый клик владельца в Excel ещё
  не выполнен; автоматический copy-mode regression покрывает reported path,
  но не заменяет визуальный осмотр.

Инфраструктура листа по-прежнему готовится один раз для реально
неинициализированного листа перед явной операцией. Уже настроенный лист при
переходах и обычной вставке не переформатируется.
