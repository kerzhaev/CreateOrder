<#
.SYNOPSIS
    Генерация PDF-руководства пользователя CreateOrder (актуальная схема v2).
.DESCRIPTION
    Формирует стилизованный A4 HTML с визуальной схемой 6-группной ленты «СВО Макросы»,
    пошаговым маршрутом оператора 1 -> 5 и макетом обновлённой формы «Поиск и периоды СВО»,
    затем рендерит PDF через headless Microsoft Edge.
#>
param(
    [string]$OutputPath = (Join-Path (Split-Path -Parent $PSScriptRoot) 'docs\Инструкция_пользователя_CreateOrder.pdf'),
    [string]$VersionLabel = 'Версия интерфейса v2 · декабрь 2026'
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$edgeCandidates = @(
    'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
    'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
    'C:\Program Files\Google\Chrome\Application\chrome.exe'
)
$browser = $edgeCandidates | Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
if (-not $browser) {
    throw 'Не найден Microsoft Edge или Google Chrome для генерации PDF.'
}

$outFull = [System.IO.Path]::GetFullPath($OutputPath)
$outDir = Split-Path -Parent $outFull
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$html = @"
<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8" />
<title>Инструкция пользователя CreateOrder</title>
<style>
  @page {
    size: A4;
    margin: 13mm 13mm 15mm 13mm;
    @bottom-left {
      content: "CreateOrder — Руководство пользователя (v2)";
      font-family: "Segoe UI", Arial, sans-serif;
      font-size: 7.5pt;
      color: #64748B;
    }
    @bottom-right {
      content: "Стр. " counter(page) " из " counter(pages);
      font-family: "Segoe UI", Arial, sans-serif;
      font-size: 7.5pt;
      color: #64748B;
    }
  }
  @page :first {
    margin-top: 0;
    @bottom-left { content: none; }
    @bottom-right { content: none; }
  }

  * { box-sizing: border-box; }
  html, body {
    margin: 0;
    padding: 0;
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 9.2pt;
    line-height: 1.42;
    color: #1E293B;
    background: #FFFFFF;
  }

  /* Cover page */
  .cover {
    background: linear-gradient(155deg, #0F2544 0%, #1B365D 55%, #2B579A 100%);
    color: #FFFFFF;
    padding: 26mm 18mm 20mm 18mm;
    margin: 0 -13mm 0 -13mm;
    min-height: 138mm;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
  }
  .cover-badge {
    display: inline-block;
    background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.32);
    border-radius: 999px;
    padding: 4px 12px;
    font-size: 8.5pt;
    letter-spacing: 0.4px;
    text-transform: uppercase;
    font-weight: 600;
    width: fit-content;
  }
  .cover h1 {
    font-size: 27pt;
    line-height: 1.15;
    margin: 14px 0 10px 0;
    font-weight: 700;
    letter-spacing: -0.3px;
  }
  .cover-sub {
    font-size: 12pt;
    color: #DBEAFE;
    max-width: 145mm;
    margin: 0 0 18px 0;
    line-height: 1.45;
  }
  .cover-meta {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 10px;
    margin-top: 14px;
  }
  .cover-meta-card {
    background: rgba(255,255,255,0.1);
    border: 1px solid rgba(255,255,255,0.2);
    border-radius: 6px;
    padding: 9px 11px;
  }
  .cover-meta-label { font-size: 7.2pt; text-transform: uppercase; color: #BFDBFE; letter-spacing: 0.4px; }
  .cover-meta-val { font-size: 10pt; font-weight: 600; margin-top: 2px; color: #FFFFFF; }

  .toc-wrap {
    padding: 9mm 0 4mm 0;
  }
  .toc-title {
    font-size: 11pt;
    font-weight: 700;
    color: #1B365D;
    border-bottom: 2px solid #2B579A;
    padding-bottom: 4px;
    margin-bottom: 9px;
    text-transform: uppercase;
    letter-spacing: 0.5px;
  }
  .toc-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 7px 12px;
  }
  .toc-item {
    display: flex;
    align-items: flex-start;
    gap: 8px;
    background: #F4F7FA;
    border-left: 3px solid #2B579A;
    border-radius: 4px;
    padding: 6px 9px;
  }
  .toc-num {
    background: #1B365D;
    color: #FFFFFF;
    font-weight: 700;
    font-size: 8pt;
    width: 19px;
    height: 19px;
    border-radius: 50%;
    text-align: center;
    line-height: 19px;
    flex-shrink: 0;
    margin-top: 1px;
  }
  .toc-item strong { color: #0F2544; font-size: 8.8pt; display: block; }
  .toc-item span { color: #475569; font-size: 7.8pt; }

  .cover-note {
    margin-top: 10mm;
    background: #EFF6FF;
    border: 1px solid #BFDBFE;
    border-left: 4px solid #2B579A;
    border-radius: 5px;
    padding: 9px 12px;
    font-size: 8.6pt;
    color: #1E3A5F;
  }

  .page-break { page-break-before: always; break-before: page; }

  h2 {
    font-size: 13.5pt;
    color: #1B365D;
    margin: 14px 0 7px 0;
    padding-bottom: 4px;
    border-bottom: 2px solid #2B579A;
    break-after: avoid;
    page-break-after: avoid;
  }
  h2:first-child { margin-top: 2px; }
  h2 .sec-num {
    display: inline-block;
    background: #1B365D;
    color: #FFFFFF;
    font-size: 9pt;
    padding: 1px 7px;
    border-radius: 4px;
    margin-right: 7px;
    vertical-align: 1px;
  }
  h3 {
    font-size: 10.2pt;
    color: #1E3A5F;
    margin: 11px 0 4px 0;
    break-after: avoid;
    page-break-after: avoid;
  }
  p { margin: 4px 0 6px 0; }
  ul, ol { margin: 4px 0 7px 0; padding-left: 18px; }
  li { margin-bottom: 2.5px; }

  code {
    font-family: Consolas, "Courier New", monospace;
    font-size: 8.2pt;
    background: #F1F5F9;
    border: 1px solid #E2E8F0;
    border-radius: 3px;
    padding: 0 3px;
    color: #0F2544;
  }

  .callout {
    background: #F4F7FA;
    border: 1px solid #CBD5E1;
    border-left: 4px solid #2B579A;
    border-radius: 5px;
    padding: 7px 11px;
    margin: 7px 0;
    font-size: 8.6pt;
    break-inside: avoid;
  }
  .callout-warn {
    background: #FFFBEB;
    border-color: #FCD34D;
    border-left-color: #D97706;
    color: #78350F;
  }
  .callout-ok {
    background: #F0FDF4;
    border-color: #BBF7D0;
    border-left-color: #16A34A;
    color: #14532D;
  }

  /* Tables */
  table {
    width: 100%;
    border-collapse: collapse;
    margin: 6px 0 9px 0;
    font-size: 8.3pt;
    break-inside: avoid;
  }
  thead { display: table-header-group; }
  tr { break-inside: avoid; page-break-inside: avoid; }
  th {
    background: #1B365D;
    color: #FFFFFF;
    text-align: left;
    padding: 5px 7px;
    font-weight: 600;
    border: 1px solid #1B365D;
  }
  td {
    padding: 4.5px 7px;
    border: 1px solid #CBD5E1;
    vertical-align: top;
  }
  tbody tr:nth-child(even) td { background: #F8FAFC; }

  /* Visual Ribbon map */
  .ribbon-shell {
    border: 1px solid #94A3B8;
    border-radius: 6px;
    overflow: hidden;
    margin: 7px 0 10px 0;
    break-inside: avoid;
  }
  .ribbon-tabbar {
    background: #1B365D;
    color: #FFFFFF;
    padding: 4px 10px;
    font-size: 8.2pt;
    display: flex;
    gap: 14px;
    align-items: center;
  }
  .ribbon-tab { color: #CBD5E1; }
  .ribbon-tab-active {
    background: #FFFFFF;
    color: #1B365D;
    font-weight: 700;
    padding: 2px 10px;
    border-radius: 3px 3px 0 0;
    margin-bottom: -4px;
  }
  .ribbon-groups {
    display: grid;
    grid-template-columns: 1.2fr 0.95fr 1.05fr 0.9fr 0.95fr 0.85fr;
    background: #F1F5F9;
    border-top: 1px solid #CBD5E1;
  }
  .ribbon-group {
    border-right: 1px solid #CBD5E1;
    padding: 6px 5px 4px 5px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    min-height: 76px;
  }
  .ribbon-group:last-child { border-right: none; }
  .rg-btns { display: flex; flex-direction: column; gap: 3px; }
  .rbtn {
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 3px;
    padding: 2px 4px;
    font-size: 6.7pt;
    line-height: 1.2;
    color: #0F172A;
    font-weight: 600;
  }
  .rbtn-primary {
    background: #EFF6FF;
    border-color: #2B579A;
    color: #1B365D;
  }
  .rbtn-menu::after { content: " ▾"; color: #475569; }
  .rg-title {
    margin-top: 5px;
    padding-top: 3px;
    border-top: 1px solid #E2E8F0;
    text-align: center;
    font-size: 6.5pt;
    color: #475569;
    font-weight: 600;
  }

  /* 5-step cards */
  .steps-row {
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 6px;
    margin: 7px 0 9px 0;
    break-inside: avoid;
  }
  .step-card {
    background: #F4F7FA;
    border: 1px solid #CBD5E1;
    border-top: 3px solid #2B579A;
    border-radius: 5px;
    padding: 6px 7px;
  }
  .step-num {
    display: inline-block;
    background: #1B365D;
    color: #FFFFFF;
    font-size: 7.5pt;
    font-weight: 700;
    padding: 1px 6px;
    border-radius: 999px;
    margin-bottom: 3px;
  }
  .step-title { font-size: 8.1pt; font-weight: 700; color: #0F2544; line-height: 1.25; }
  .step-desc { font-size: 7.2pt; color: #475569; margin-top: 3px; line-height: 1.3; }

  /* Two-column layout */
  .cols-2 {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 9px;
    margin: 5px 0;
    break-inside: avoid;
  }
  .mini-card {
    background: #F8FAFC;
    border: 1px solid #CBD5E1;
    border-radius: 5px;
    padding: 7px 9px;
    font-size: 8.3pt;
  }
  .mini-card h4 {
    margin: 0 0 4px 0;
    font-size: 8.9pt;
    color: #1B365D;
    border-bottom: 1px solid #E2E8F0;
    padding-bottom: 2px;
  }
  .mini-card ul { margin: 2px 0 0 0; padding-left: 15px; }
  .mini-card li { margin-bottom: 2px; }

  /* Mockup of redesigned frmSearchFIO */
  .form-mock {
    border: 1.5px solid #1B365D;
    border-radius: 6px;
    overflow: hidden;
    margin: 7px 0 9px 0;
    background: #F4F6F9;
    break-inside: avoid;
  }
  .form-mock-titlebar {
    background: #1B365D;
    color: #FFFFFF;
    padding: 4px 10px;
    font-size: 8.4pt;
    font-weight: 600;
    display: flex;
    justify-content: space-between;
  }
  .form-mock-body { padding: 8px; }
  .fm-row-top {
    display: grid;
    grid-template-columns: 1fr auto;
    gap: 6px;
    align-items: end;
    margin-bottom: 6px;
  }
  .fm-label { font-size: 6.9pt; color: #334155; font-weight: 600; margin-bottom: 2px; }
  .fm-input {
    background: #FFFFFF;
    border: 1px solid #94A3B8;
    border-radius: 3px;
    padding: 3px 6px;
    font-size: 7.4pt;
    color: #475569;
  }
  .fm-btn {
    background: #FFFFFF;
    border: 1px solid #64748B;
    border-radius: 3px;
    padding: 3px 9px;
    font-size: 7.2pt;
    font-weight: 600;
    color: #0F172A;
    text-align: center;
    white-space: nowrap;
  }
  .fm-btn-blue { background: #2B579A; border-color: #1B365D; color: #FFFFFF; }
  .fm-btn-red { background: #FEF2F2; border-color: #DC2626; color: #991B1B; }
  .fm-mid {
    display: grid;
    grid-template-columns: 1.45fr 1fr;
    gap: 7px;
    margin-bottom: 6px;
  }
  .fm-box {
    background: #FFFFFF;
    border: 1px solid #94A3B8;
    border-radius: 4px;
    padding: 5px 6px;
    font-size: 7.1pt;
  }
  .fm-frame {
    border: 1px solid #94A3B8;
    border-radius: 4px;
    padding: 6px 7px;
    background: #F8FAFC;
    font-size: 7.1pt;
  }
  .fm-frame-title {
    font-weight: 700;
    color: #1B365D;
    font-size: 7.2pt;
    margin-bottom: 3px;
  }
  .fm-list-hdr {
    background: #E2E8F0;
    font-weight: 600;
    color: #1E293B;
    padding: 2px 4px;
    border-radius: 2px;
    font-size: 6.7pt;
    margin-bottom: 3px;
  }
  .fm-list-row {
    padding: 2px 4px;
    border-bottom: 1px solid #F1F5F9;
    font-size: 6.8pt;
    color: #334155;
  }
  .fm-list-sel { background: #DBEAFE; color: #1E3A8A; font-weight: 600; }
  .fm-dates { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; margin-bottom: 4px; }
  .fm-btns-row { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 5px; margin-top: 5px; }
  .fm-footer {
    display: flex;
    justify-content: space-between;
    align-items: center;
    padding-top: 4px;
    border-top: 1px solid #CBD5E1;
    font-size: 6.9pt;
    color: #475569;
  }

  .tag {
    display: inline-block;
    background: #E2E8F0;
    color: #0F2544;
    font-size: 7.4pt;
    font-weight: 600;
    padding: 1px 5px;
    border-radius: 3px;
  }
  .tag-blue { background: #DBEAFE; color: #1E40AF; }
  .tag-green { background: #DCFCE7; color: #166534; }
  .tag-amber { background: #FEF3C7; color: #92400E; }

  .doc-foot {
    margin-top: 10px;
    padding-top: 6px;
    border-top: 1px solid #CBD5E1;
    font-size: 7.8pt;
    color: #64748B;
    display: flex;
    justify-content: space-between;
  }
</style>
</head>
<body>

<!-- ==================== СТРАНИЦА 1: ОБЛОЖКА И ОГЛАВЛЕНИЕ ==================== -->
<div class="cover">
  <div>
    <div class="cover-badge">Руководство оператора · Excel / VBA</div>
    <h1>CreateOrder<br/>Формирователь приказов</h1>
    <p class="cover-sub">Практическая инструкция по работе с актуальной лентой «СВО Макросы» (6 групп v2), электронным журналом привлечения, листом ДСО, обновлённым окном «Поиск и периоды СВО» и пакетным формированием документов Word.</p>
  </div>
  <div class="cover-meta">
    <div class="cover-meta-card">
      <div class="cover-meta-label">Редакция</div>
      <div class="cover-meta-val">$VersionLabel</div>
    </div>
    <div class="cover-meta-card">
      <div class="cover-meta-label">Основная книга</div>
      <div class="cover-meta-val">CreateOrder.xlsm (29 листов)</div>
    </div>
    <div class="cover-meta-card">
      <div class="cover-meta-label">Интерфейс ленты</div>
      <div class="cover-meta-val">«СВО Макросы» · 6 групп</div>
    </div>
  </div>
</div>

<div class="toc-wrap">
  <div class="toc-title">Содержание</div>
  <div class="toc-grid">
    <div class="toc-item"><div class="toc-num">1</div><div><strong>Первый запуск и вкладки книги</strong><span>Подготовка рабочей папки, 6 видимых листов</span></div></div>
    <div class="toc-item"><div class="toc-num">2</div><div><strong>Лента «СВО Макросы» (6 групп)</strong><span>Визуальная карта всех актуальных кнопок и меню</span></div></div>
    <div class="toc-item"><div class="toc-num">3</div><div><strong>Маршрут оператора: Шаги 1 → 5</strong><span>Журнал привлечения → проверка → перенос в ДСО</span></div></div>
    <div class="toc-item"><div class="toc-num">4</div><div><strong>Лист ДСО и «Поиск и периоды СВО»</strong><span>24 пары E:AZ и обновлённая форма по двойному клику</span></div></div>
    <div class="toc-item"><div class="toc-num">5</div><div><strong>Пакет документов по ДСО</strong><span>6 маршрутов Word, формат дат, остановка и повтор</span></div></div>
    <div class="toc-item"><div class="toc-num">6</div><div><strong>Отдельные надбавки и шаблоны</strong><span>«Выплаты_Без_Периодов» и тег [СПИСОК_ВОЕННОСЛУЖАЩИХ]</span></div></div>
    <div class="toc-item"><div class="toc-num">7</div><div><strong>Данные, проверки и лицензия</strong><span>Алушта, Д89, справочники, HWID и файлы лицензии</span></div></div>
    <div class="toc-item"><div class="toc-num">8</div><div><strong>«На испытании» и частые ошибки</strong><span>Кадровые операции, пакеты выплат, решение проблем</span></div></div>
  </div>

  <div class="cover-note">
    <strong>Важно:</strong> книга не сохраняется автоматически после переноса данных или правок в формах. Проверьте результат на листе <code>ДСО</code> или в сформированных документах Word, затем сохраните <code>CreateOrder.xlsm</code> обычной командой Excel (<code>Ctrl+S</code>).
  </div>
</div>

<!-- ==================== СТРАНИЦА 2: ЗАПУСК И ЛЕНТА ==================== -->
<div class="page-break"></div>

<h2><span class="sec-num">1</span>Первый запуск и структура книги</h2>
<ol>
  <li>Поместите <code>CreateOrder.xlsm</code> в рабочую папку рядом с утверждёнными шаблонами Word (<code>Шаблон_Справка.docx</code>, <code>Шаблон_Рапорт.docx</code>, <code>Список 2.docx</code>; в рабочей папке проекта шаблон списка лежит в <code>ОбразцыДокументов\Список 2.docx</code>).</li>
  <li>Откройте книгу в Microsoft Excel и нажмите <strong>«Включить содержимое»</strong> в жёлтой полосе предупреждения безопасности, чтобы разрешить макросы.</li>
  <li>Перейдите на вкладку ленты <strong>«СВО Макросы»</strong>. При открытии уже подготовленной книги выполняется только быстрая проверка структуры — обычный режим копирования/вставки Excel не сбрасывается.</li>
</ol>

<p>В книге <strong>29 листов</strong>. Оператору доступны <strong>6 видимых рабочих вкладок</strong> (остальные 23 листа — служебные реестры, <code>ЖурналДанные</code>, локализация и справочники — скрыты от случайного редактирования):</p>
<table>
  <thead>
    <tr><th style="width:27%;">Вкладка</th><th>Назначение</th><th style="width:23%;">Ключевые зоны</th></tr>
  </thead>
  <tbody>
    <tr><td><code>ДСО</code></td><td>Основная таблица периодов привлечения (до 24 пар на сотрудника)</td><td><code>B:C</code> двойной клик · <code>E:AZ</code> периоды</td></tr>
    <tr><td><code>Журнал привлечения</code></td><td>Месячный календарный журнал отметок по дням <code>1..31</code> (38 колонок)</td><td><code>B4/D4</code> период · <code>E:AI</code> дни · <code>AK</code> действие</td></tr>
    <tr><td><code>Выплаты_Без_Периодов</code></td><td>Список для приказов по надбавкам без привязки к датам</td><td>Тип, личный номер, размер, основание</td></tr>
    <tr><td><code>Штат</code></td><td>Справочник военнослужащих для поиска и автоподстановки</td><td>Личный номер, ФИО, звание, должность</td></tr>
    <tr><td><code>Настройки</code></td><td>Служебные параметры и пути программы</td><td>Не изменять без необходимости</td></tr>
    <tr><td><code>Зачисление</code></td><td>Рабочий журнал черновиков мастера зачисления</td><td>Группа «На испытании»</td></tr>
  </tbody>
</table>

<h2><span class="sec-num">2</span>Вкладка ленты «СВО Макросы» (актуальная схема v2)</h2>
<p>Команды распределены по <strong>6 группам слева направо</strong> в естественном порядке работы оператора:</p>

<div class="ribbon-shell">
  <div class="ribbon-tabbar">
    <span class="ribbon-tab">Главная</span>
    <span class="ribbon-tab">Вставка</span>
    <span class="ribbon-tab">Данные</span>
    <span class="ribbon-tab-active">СВО Макросы</span>
    <span class="ribbon-tab">Вид</span>
  </div>
  <div class="ribbon-groups">
    <div class="ribbon-group">
      <div class="rg-btns">
        <div class="rbtn rbtn-primary">1. Открыть журнал</div>
        <div class="rbtn rbtn-primary rbtn-menu">2. Заполнить журнал</div>
        <div class="rbtn rbtn-primary">3. Проверить журнал</div>
        <div class="rbtn rbtn-primary">4. Перенести в ДСО</div>
      </div>
      <div class="rg-title">Журнал привлечения</div>
    </div>
    <div class="ribbon-group">
      <div class="rg-btns">
        <div class="rbtn">Открыть ДСО</div>
        <div class="rbtn">Импорт из Word</div>
        <div class="rbtn">Проверить ДСО</div>
      </div>
      <div class="rg-title">Подготовка ДСО</div>
    </div>
    <div class="ribbon-group">
      <div class="rg-btns">
        <div class="rbtn rbtn-primary rbtn-menu">5. Сформировать<br/>документы</div>
        <div class="rbtn">Открыть папку</div>
      </div>
      <div class="rg-title">Документы по ДСО</div>
    </div>
    <div class="ribbon-group">
      <div class="rg-btns">
        <div class="rbtn rbtn-menu">Подготовить<br/>список</div>
        <div class="rbtn">Сформировать<br/>приказ</div>
      </div>
      <div class="rg-title">Отдельные надбавки</div>
    </div>
    <div class="ribbon-group">
      <div class="rg-btns">
        <div class="rbtn rbtn-menu">Данные и отчёты</div>
        <div class="rbtn rbtn-menu">Проверки</div>
        <div class="rbtn rbtn-menu">Сервис</div>
      </div>
      <div class="rg-title">Данные и сервис</div>
    </div>
    <div class="ribbon-group">
      <div class="rg-btns">
        <div class="rbtn rbtn-menu">Кадровые<br/>операции</div>
        <div class="rbtn rbtn-menu">Пакеты выплат</div>
      </div>
      <div class="rg-title">На испытании</div>
    </div>
  </div>
</div>

<div class="cols-2">
  <div class="mini-card">
    <h4>Меню «2. Заполнить журнал»</h4>
    <ul>
      <li><strong>Добавить по номерам / вставить список</strong></li>
      <li><strong>Выбрать из Штата</strong></li>
      <li><strong>Загрузить последний месяц</strong></li>
      <li><strong>Удалить выбранных из журнала</strong></li>
      <li><strong>Отменить предпросмотр</strong></li>
    </ul>
  </div>
  <div class="mini-card">
    <h4>Стрелка «5. Сформировать документы»</h4>
    <ul>
      <li><strong>Основной приказ ДСО</strong> · <strong>Приказ за риск</strong></li>
      <li><strong>Рапорты ДСО</strong> · <strong>Рапорты за риск</strong></li>
      <li><strong>Справка ДСО</strong> · <strong>Список привлечения</strong></li>
      <li>Кнопка <strong>Открыть папку</strong> открывает папку последнего успешного пакета.</li>
    </ul>
  </div>
  <div class="mini-card">
    <h4>Группа «Отдельные надбавки»</h4>
    <ul>
      <li><strong>Подготовить список:</strong> Открыть лист выплат, Массовое добавление, Найти сотрудника.</li>
      <li><strong>Сформировать приказ:</strong> экспорт приказов по видам надбавок.</li>
    </ul>
  </div>
  <div class="mini-card">
    <h4>Группа «Данные и сервис»</h4>
    <ul>
      <li><strong>Данные и отчёты:</strong> Обновить штат, Выгрузка Алушта, Проверить Д89.</li>
      <li><strong>Проверки:</strong> Проверить лист.</li>
      <li><strong>Сервис:</strong> Справочники, Настройки, О программе.</li>
    </ul>
  </div>
</div>

<div class="callout">
  <strong>Три независимых способа подготовки листа «ДСО»:</strong> электронный <strong>Журнал привлечения</strong> (шаги 1–4), <strong>Импорт из Word</strong> (группа «Подготовка ДСО») или ручное редактирование (в том числе через двойной клик по <code>ДСО!B:C</code>). Формирование документов в шаге 5 работает одинаково независимо от выбранного способа.
</div>

<!-- ==================== СТРАНИЦА 3: МАРШРУТ 1-5 ==================== -->
<div class="page-break"></div>

<h2><span class="sec-num">3</span>Пошаговый маршрут оператора: Журнал → ДСО → Документы</h2>

<div class="steps-row">
  <div class="step-card">
    <div class="step-num">Шаг 1</div>
    <div class="step-title">Открыть журнал</div>
    <div class="step-desc">Выберите месяц в <code>B4</code> и год в <code>D4</code> (списком или вручную).</div>
  </div>
  <div class="step-card">
    <div class="step-num">Шаг 2</div>
    <div class="step-title">Заполнить журнал</div>
    <div class="step-desc">Добавьте людей, проставьте отметки в <code>E:AI</code> и действие в <code>AK</code>.</div>
  </div>
  <div class="step-card">
    <div class="step-num">Шаг 3</div>
    <div class="step-title">Проверить журнал</div>
    <div class="step-desc">Изучите предпросмотр, фильтры и периоды «до/после».</div>
  </div>
  <div class="step-card">
    <div class="step-num">Шаг 4</div>
    <div class="step-title">Перенести в ДСО</div>
    <div class="step-desc">Подтвердите запись. Обновится только выбранный месяц.</div>
  </div>
  <div class="step-card">
    <div class="step-num">Шаг 5</div>
    <div class="step-title">Сформировать документы</div>
    <div class="step-desc">Выберите нужные маршруты Word и папку вывода.</div>
  </div>
</div>

<h3>Особенности обновлённого листа «Журнал привлечения» (A:AL, 38 колонок)</h3>
<table>
  <thead>
    <tr><th style="width:18%;">Зона / ячейка</th><th style="width:24%;">Назначение</th><th>Как заполнять</th></tr>
  </thead>
  <tbody>
    <tr><td><code>B4</code></td><td>Месяц</td><td>Выберите из выпадающего списка (<code>Январь..Декабрь</code>) либо введите вручную числом <code>1..12</code>, полным названием или сокращением (<code>янв..дек</code>).</td></tr>
    <tr><td><code>D4</code></td><td>Год</td><td>Выберите из списка или введите вручную. Если оставить пустым — автоматически подставится текущий год.</td></tr>
    <tr><td><code>A:D</code> (стр. 8–300)</td><td>Данные сотрудника</td><td>Заполняются через меню <strong>«2. Заполнить журнал»</strong> (точные совпадения по листу <code>Штат</code>). Колонки «Основание» в журнале больше нет — она не мешает переносу.</td></tr>
    <tr><td><code>E:AI</code></td><td>Дни месяца <code>1..31</code></td><td><code>+</code>, <code>1</code> или <code>'1'</code> — 1 день привлечения. <code>О</code>, <code>К</code>, <code>Б</code>, <code>Н</code> — служебные отметки (не дают день). Даты, формулы и неизвестные знаки блокируют перенос.</td></tr>
    <tr><td><code>AJ</code></td><td>Итого дней</td><td>Рассчитывается макросом при проверке и хранится как значение.</td></tr>
    <tr><td><code>AK</code></td><td>Действие (список)</td><td><strong>Обновить</strong> (перенести отмеченные дни), <strong>Пропустить</strong> (не менять строку в ДСО) или <strong>Очистить месяц</strong> (явно убрать отметки этого месяца из ДСО).</td></tr>
    <tr><td><code>AL</code></td><td>Статус проверки</td><td>Заполняется автоматически при выполнении команды <strong>«3. Проверить журнал»</strong>.</td></tr>
  </tbody>
</table>

<h3>Добавление сотрудников и проверка предпросмотра</h3>
<ul>
  <li><strong>Вставка списка личных номеров:</strong> откройте <em>2. Заполнить журнал → Добавить по номерам / вставить список</em>. Разделители: пробел, запятая, точка с запятой, перенос строки или столбец из Excel. Сначала нажмите <strong>«Проверить список»</strong> (покажет найдено, повторы, неизвестные, неоднозначные, свободные строки), затем <strong>«Добавить в журнал»</strong>.</li>
  <li><strong>Удаление из журнала:</strong> команда <strong>«Удалить выбранных из журнала»</strong> удаляет только выделенные строки текущего месяца журнала; лист <code>Штат</code> и ранее перенесённые периоды <code>ДСО</code> не затрагиваются.</li>
  <li><strong>Окно предпросмотра (Шаг 3):</strong> технические строки 305+ скрыты. Оператор видит сводку (всего, добавить, изменить, без изменений, пропустить, ошибки), периоды «до/после», быстрые фильтры (<span class="tag">Все</span> <span class="tag tag-amber">Только ошибки</span> <span class="tag tag-blue">Изменения</span> <span class="tag">Без изменений</span>), поиск, кнопку <strong>«К ошибке»</strong> и <strong>«Пропустить строку»</strong>.</li>
  <li><strong>Безопасность данных (Шаг 4):</strong> при наличии ошибок перенос заблокирован. Все месяцы хранятся раздельно на скрытом листе <code>ЖурналДанные</code> по ключу <code>год + месяц + личный номер</code>. При переносе меняются только даты выбранного месяца в <code>ДСО!E:AZ</code>; формулы правее <code>AZ</code> не затрагиваются.</li>
</ul>

<div class="callout callout-ok">
  <strong>Поведение при повторном переносе:</strong> если сотрудник уже есть на листе <code>ДСО</code> и в текущем месяце журнала нет отметок (действие «Обновить»), предпросмотр покажет <em>«Без изменений»</em> — существующие периоды других месяцев сохраняются. Для полного удаления отметок текущего месяца явно выберите <strong>«Очистить месяц»</strong> в колонке <code>AK</code>.
</div>

<h3>Альтернатива: группа «Подготовка ДСО»</h3>
<ul>
  <li><strong>«Открыть ДСО»</strong> — переход на рабочий лист <code>ДСО</code>.</li>
  <li><strong>«Импорт из Word»</strong> — выбор файла Word-рапорта. До записи показывается количество найденных сотрудников и периодов; нажатие <strong>«Нет» / «Отмена»</strong> оставляет <code>ДСО</code> без изменений.</li>
  <li><strong>«Проверить ДСО»</strong> — тихая перепроверка дат, неполных пар, обратных интервалов и пересечений на листе <code>ДСО</code>.</li>
</ul>

<!-- ==================== СТРАНИЦА 4: ДСО И ФОРМА ПОИСКА ==================== -->
<div class="page-break"></div>

<h2><span class="sec-num">4</span>Лист «ДСО» и обновлённое окно «Поиск и периоды СВО»</h2>

<p>На листе <strong>«ДСО»</strong> хранятся до <strong>24 пар дат</strong> на каждого военнослужащего:</p>
<table>
  <thead>
    <tr><th style="width:14%;">Столбцы</th><th style="width:27%;">Содержимое</th><th>Важное правило</th></tr>
  </thead>
  <tbody>
    <tr><td><code>A</code></td><td>№ п/п</td><td>Автоматическая нумерация строк</td></tr>
    <tr><td><code>B</code>, <code>C</code></td><td>ФИО, Личный номер</td><td><strong>Двойной щелчок</strong> открывает окно «Поиск и периоды СВО»</td></tr>
    <tr><td><code>D</code></td><td>Основание</td><td>Реквизиты приказа; в форме редактирования — необязательное поле</td></tr>
    <tr><td><code>E:AZ</code></td><td><code>Начало1..Конец24</code> (24 пары)</td><td>Заголовки исправлены, включая <code>Начало12 / Конец12</code> в <code>AA1:AB1</code></td></tr>
    <tr><td><code>BA</code> и правее</td><td>Служебные формулы</td><td>Не перезаписываются программой; ручные даты правее <code>AZ</code> запрещены</td></tr>
  </tbody>
</table>

<h3>Как выглядит обновлённая форма «Поиск и периоды СВО»</h3>

<div class="form-mock">
  <div class="form-mock-titlebar">
    <span>Поиск и периоды СВО</span>
    <span>✕</span>
  </div>
  <div class="form-mock-body">
    <div class="fm-row-top">
      <div>
        <div class="fm-label">Поиск по листу «Штат» (ФИО, личный номер, звание)</div>
        <div class="fm-input">Например: Иванов или Ю-123456</div>
      </div>
      <div class="fm-btn fm-btn-blue">Добавить в ДСО</div>
    </div>

    <div class="fm-mid">
      <div class="fm-box">
        <div class="fm-list-hdr">Личный номер &nbsp;|&nbsp; ФИО &nbsp;|&nbsp; Звание &nbsp;|&nbsp; Должность &nbsp;|&nbsp; Часть</div>
        <div class="fm-list-row fm-list-sel">Ю-111121 &nbsp;|&nbsp; Иванов Иван Иванович &nbsp;|&nbsp; сержант &nbsp;|&nbsp; … &nbsp;|&nbsp; в/ч …</div>
        <div class="fm-list-row">Ю-111122 &nbsp;|&nbsp; Петров Пётр Петрович &nbsp;|&nbsp; рядовой &nbsp;|&nbsp; … &nbsp;|&nbsp; в/ч …</div>
        <div class="fm-list-row" style="border-bottom:none;">… (поиск по кэшу листа «Штат»)</div>
      </div>
      <div class="fm-frame">
        <div class="fm-frame-title">Карточка военнослужащего</div>
        <div><strong>Иванов Иван Иванович</strong></div>
        <div style="color:#475569; margin-top:2px;">Личный номер: Ю-111121</div>
        <div style="color:#475569;">Звание: сержант</div>
        <div style="color:#475569;">Должность: водитель</div>
        <div style="color:#475569;">Часть: в/ч 00000</div>
      </div>
    </div>

    <div class="fm-mid" style="margin-bottom:5px;">
      <div class="fm-frame">
        <div class="fm-frame-title">Текущие периоды в ДСО (2 из 24, всего 11 дн.)</div>
        <div class="fm-list-hdr">№ &nbsp;|&nbsp; Начало &nbsp;|&nbsp; Конец &nbsp;|&nbsp; Дней</div>
        <div class="fm-list-row fm-list-sel">1 &nbsp;|&nbsp; 01.12.2026 &nbsp;|&nbsp; 05.12.2026 &nbsp;|&nbsp; 5</div>
        <div class="fm-list-row" style="border-bottom:none;">2 &nbsp;|&nbsp; 10.12.2026 &nbsp;|&nbsp; 15.12.2026 &nbsp;|&nbsp; 6</div>
      </div>
      <div class="fm-frame">
        <div class="fm-frame-title">Управление периодом (E:AZ, до 24 пар)</div>
        <div class="fm-dates">
          <div>
            <div class="fm-label">Начало</div>
            <div class="fm-input">10.12.2026</div>
          </div>
          <div>
            <div class="fm-label">Конец</div>
            <div class="fm-input">15.12.2026</div>
          </div>
        </div>
        <div class="fm-label">Основание для листа ДСО (необязательно)</div>
        <div class="fm-input">Приказ № … ▾</div>
        <div style="font-size:6.6pt; color:#64748B; margin-top:2px;">Выберите период слева для правки или удаления.</div>
        <div class="fm-btns-row">
          <div class="fm-btn fm-btn-blue">Добавить</div>
          <div class="fm-btn">Изменить</div>
          <div class="fm-btn fm-btn-red">Удалить</div>
        </div>
      </div>
    </div>

    <div class="fm-footer">
      <span>Введите ФИО или личный номер для поиска либо выберите период.</span>
      <span class="fm-btn">Закрыть (Esc)</span>
    </div>
  </div>
</div>

<h3>Что изменилось и как пользоваться</h3>
<div class="cols-2">
  <div class="mini-card">
    <h4>Основные операции</h4>
    <ul>
      <li><strong>Поиск:</strong> введите часть ФИО, личного номера или звания. Таблица показывает 5 колонок из <code>Штат</code>.</li>
      <li><strong>Добавить в ДСО:</strong> переносит выбранного человека в первую свободную строку листа <code>ДСО</code> (либо открывает существующую).</li>
      <li><strong>Добавить период:</strong> записывает даты в формате <code>dd.mm.yyyy</code> в первую свободную пару зоны <code>E:AZ</code> (до 24 пар).</li>
      <li><strong>Изменить / Удалить:</strong> выделите период слева, отредактируйте даты и нажмите <strong>«Изменить»</strong> либо удалите с подтверждением <em>Да/Нет</em> (оставшиеся пары сдвигаются влево).</li>
    </ul>
  </div>
  <div class="mini-card">
    <h4>Защита от ошибок</h4>
    <ul>
      <li>Убраны устаревшие подписи вида <code>[поле]</code> — карточка показывает реальные значения или статус «Военнослужащий не выбран».</li>
      <li>Поле <strong>«Основание»</strong> необязательное: пустое значение при добавлении периода <strong>сохраняет</strong> текущее основание в <code>ДСО!D</code>.</li>
      <li>Операции чтения, добавления, правки и удаления строго ограничены зоной <code>E:AZ</code> (столбцы <code>BA+</code> никогда не затрагиваются).</li>
      <li>Блокируются некорректные и обратные даты (<code>Конец &lt; Начало</code>); форма закрывается клавишей <code>Esc</code>.</li>
    </ul>
  </div>
</div>

<div class="callout">
  <strong>Полезно знать:</strong> чтобы быстро переключиться между сотрудниками на листе <code>ДСО</code>, достаточно закрыть форму (<code>Esc</code>), дважды щёлкнуть по следующей строке в столбце <code>B</code> или <code>C</code> — форма загрузит карточку и периоды выбранного военнослужащего мгновенно из кэша.
</div>

<!-- ==================== СТРАНИЦА 5: ПАКЕТ ДОКУМЕНТОВ, НАДБАВКИ, ШАБЛОНЫ ==================== -->
<div class="page-break"></div>

<h2><span class="sec-num">5</span>Пакет документов по ДСО (Шаг 5)</h2>
<p>Кнопка <strong>«5. Сформировать документы»</strong> открывает окно пакетного формирования с <strong>6 независимыми маршрутами</strong>:</p>
<table>
  <thead>
    <tr><th style="width:27%;">Маршрут</th><th>Что формируется</th><th style="width:26%;">Особенности</th></tr>
  </thead>
  <tbody>
    <tr><td><strong>Основной приказ ДСО</strong></td><td>Сводный проект приказа Word по <code>ДСО</code></td><td>Отдельный выбор формата дат: <em>цифровые</em> или <em>месяцы словами</em></td></tr>
    <tr><td><strong>Приказ за риск</strong></td><td>Приказ о выплате надбавки за риск</td><td>Не зависит от выбора формата основного приказа</td></tr>
    <tr><td><strong>Рапорты ДСО</strong></td><td>Индивидуальные рапорты Word</td><td>Один DOCX на военнослужащего</td></tr>
    <tr><td><strong>Рапорты за риск</strong></td><td>Индивидуальные рапорты за риск</td><td>Один DOCX на военнослужащего</td></tr>
    <tr><td><strong>Справка ДСО</strong></td><td>Индивидуальные справки по <code>Шаблон_Справка.docx</code></td><td>Подставляются периоды из <code>ДСО!E:AZ</code></td></tr>
    <tr><td><strong>Список привлечения</strong></td><td>Групповой DOCX по <code>Список 2.docx</code></td><td>Календарный порядок месяцев от самого раннего до позднего</td></tr>
  </tbody>
</table>
<ul>
  <li><strong>Папка вывода:</strong> по умолчанию <code>Документы\ДСО\&lt;год&gt;\&lt;месяц&gt;</code> рядом с книгой (не создаётся при отмене).</li>
  <li><strong>Контроль выполнения:</strong> <strong>«Остановить после текущего»</strong> завершает текущую контрольную точку и останавливает остальные маршруты; <strong>«Повторить ошибки»</strong> перезапускает только неуспешные маршруты. Учитываются только реальные DOCX (временные файлы Word <code>~$...</code> игнорируются).</li>
  <li><strong>Быстрый одиночный запуск:</strong> раскройте стрелку на кнопке <strong>«5. Сформировать документы»</strong>, чтобы запустить один конкретный документ без открытия окна пакета.</li>
</ul>

<div class="callout callout-ok">
  <strong>Совет по пакетному выпуску:</strong> при выборе всех шести маршрутов программа создаёт документы в одной общей папке <code>Документы\ДСО\&lt;год&gt;\&lt;месяц&gt;</code> без дублирования имён. После завершения нажмите <strong>«Открыть папку»</strong> на ленте, чтобы сразу проверить созданные файлы.
</div>

<h2><span class="sec-num">6</span>Отдельные надбавки и настройка шаблонов Word</h2>
<div class="cols-2">
  <div class="mini-card">
    <h4>Отдельные надбавки («Выплаты_Без_Периодов»)</h4>
    <ul>
      <li>Для выплат без привязки к датам (водители, ФИЗО, секретность и др.).</li>
      <li>Откройте <strong>Подготовить список → Открыть лист выплат</strong>.</li>
      <li>Добавьте сотрудников через <strong>Массовое добавление</strong>, <strong>Найти сотрудника</strong> или вручную.</li>
      <li>Укажите тип выплаты, размер (<code>30%</code> или <code>0,3</code>) и основание.</li>
      <li>Нажмите <strong>Сформировать приказ</strong> в группе «Отдельные надбавки».</li>
    </ul>
  </div>
  <div class="mini-card">
    <h4>Добавление нового шаблона Word</h4>
    <ul>
      <li>Создайте файл <code>Шаблон_&lt;Название&gt;.docx</code> рядом с книгой.</li>
      <li>Оформите шапку приказа со шрифтами и отступами.</li>
      <li>В месте списка вставьте тег строго заглавными буквами:<br/><code>[СПИСОК_ВОЕННОСЛУЖАЩИХ]</code></li>
      <li>Откройте <strong>Сервис → Справочники</strong>, добавьте вид выплаты и путь к шаблону.</li>
    </ul>
  </div>
</div>

<!-- ==================== СТРАНИЦА 6: ДАННЫЕ, ЛИЦЕНЗИЯ, ИСПЫТАНИЕ, ОШИБКИ ==================== -->
<div class="page-break"></div>

<h2><span class="sec-num">7</span>Данные, проверки, сервис и лицензирование</h2>
<table>
  <thead>
    <tr><th style="width:24%;">Меню / команда</th><th>Назначение</th></tr>
  </thead>
  <tbody>
    <tr><td><strong>Данные и отчёты → Обновить штат</strong></td><td>Импорт актуального списка военнослужащих на лист <code>Штат</code>.</td></tr>
    <tr><td><strong>Данные и отчёты → Выгрузка Алушта</strong></td><td>Формирование электронных таблиц для ПУ Алушта / ФРП.</td></tr>
    <tr><td><strong>Данные и отчёты → Проверить Д89</strong></td><td>Проверка корректности данных по форме Д89.</td></tr>
    <tr><td><strong>Проверки → Проверить лист</strong></td><td>Контекстная проверка активного листа (<code>ДСО</code> или <code>Выплаты_Без_Периодов</code>).</td></tr>
    <tr><td><strong>Сервис → Справочники</strong></td><td>Временный показ справочника типов выплат (автоматически скрывается после ухода с листа).</td></tr>
    <tr><td><strong>Сервис → Настройки</strong></td><td>Текущая рабочая папка, проверка наличия обязательных шаблонов Word и версия программы.</td></tr>
    <tr><td><strong>Сервис → О программе</strong></td><td>Статус активации, срок действия и код оборудования <code>HWID</code> (двойной клик копирует его).</td></tr>
  </tbody>
</table>

<p><strong>Активация и лицензия:</strong> поддерживаются <strong>персональный</strong> (привязан к <code>HWID</code>) и <strong>корпоративный</strong> ключи. В окне <strong>«О программе»</strong> нажмите <strong>«Подготовить запрос»</strong> (сохранит файл для администратора), затем примените ответ через <strong>«Загрузить лицензию»</strong>. Подробная диагностика доступна по кнопке <strong>«Состояние лицензии»</strong>.</p>

<h2><span class="sec-num">8</span>Раздел «На испытании»</h2>
<p>Крайняя правая группа ленты содержит дополнительные кадровые и пакетные инструменты:</p>
<ul>
  <li><strong>«Кадровые операции»:</strong> <em>Мастер зачисления</em> (оклады по званию и тарифному разряду из <code>EnrollmentReferenceData</code>), <em>Открыть кадровые действия</em> (зачисление, перемещение, исключение, история), <em>История сотрудника</em> (просмотр в режиме только чтения), <em>Общий приказ</em> (групповой кадровый приказ), <em>Проверка данных</em> (центр целостности — read-only сканер реестров с фильтрами и рекомендациями).</li>
  <li><strong>«Пакеты выплат»:</strong> создание пакета, подбор сотрудников, вставка списка номеров, заполнение общих полей, пересчёт строк, предпросмотр, экспорт в Word и открытие папки книги.</li>
</ul>

<h2><span class="sec-num">9</span>Частые ошибки и способы решения</h2>
<table>
  <thead>
    <tr><th style="width:27%;">Ситуация / сообщение</th><th style="width:31%;">Причина</th><th>Что делать</th></tr>
  </thead>
  <tbody>
    <tr><td><code>Code execution has been interrupted</code></td><td>Открыта старая или аварийно остановленная копия книги</td><td>Закройте её без сохранения и откройте актуальный <code>CreateOrder.xlsm</code></td></tr>
    <tr><td>Строка журнала отмечена ошибкой</td><td>Нет личного номера, нет дней у новой строки, неверный символ или ФИО не совпадает со <code>Штат</code></td><td>Нажмите <strong>«К ошибке»</strong>, исправьте (или выберите <code>Пропустить</code> в <code>AK</code>) и нажмите <strong>«3. Проверить журнал»</strong></td></tr>
    <tr><td>«Достигнут лимит 24 периодов (E:AZ)»</td><td>В строке <code>ДСО</code> заняты все 24 пары дат</td><td>Объедините смежные или удалите лишний период в «Поиск и периоды СВО»</td></tr>
    <tr><td>«Неполная пара» / «Конец раньше начала»</td><td>Заполнена одна дата пары или перепутаны границы</td><td>Исправьте интервал на <code>ДСО</code> или через форму и запустите <strong>«Проверить ДСО»</strong></td></tr>
    <tr><td>«Ручная дата правее AZ»</td><td>В служебной зоне <code>BA+</code> обнаружена дата</td><td>Удалите дату правее <code>AZ</code>; периоды хранятся только в <code>E:AZ</code></td></tr>
    <tr><td>DOCX не создан / ошибка записи</td><td>Файл открыт в Word, нет прав на папку или нет шаблона</td><td>Закройте занятый DOCX, проверьте папку и шаблон, нажмите <strong>«Повторить ошибки»</strong></td></tr>
    <tr><td>Нет сотрудника в поиске формы</td><td>Военнослужащего нет на листе <code>Штат</code></td><td>Выполните <strong>Данные и отчёты → Обновить штат</strong> и повторите поиск</td></tr>
  </tbody>
</table>

<div class="callout callout-warn">
  <strong>Перед распространением релиза:</strong> проверьте, чтобы рядом с <code>CreateOrder_Release_*.xlsm</code> находились актуальные шаблоны Word (включая <code>Список 2.docx</code>). При необходимости защиты кода VBA установите штатный пароль на проект перед передачей пользователям.
</div>

<div class="doc-foot">
  <span>CreateOrder · Формирователь приказов</span>
  <span>$VersionLabel</span>
</div>

</body>
</html>
"@

$tempHtml = Join-Path $env:TEMP ("CreateOrder_UserGuide_" + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.html')
try {
    [System.IO.File]::WriteAllText($tempHtml, $html, (New-Object System.Text.UTF8Encoding($true)))
    if (Test-Path -LiteralPath $outFull) {
        Remove-Item -LiteralPath $outFull -Force
    }
    $uri = [System.Uri]::new($tempHtml).AbsoluteUri
    $argsList = @(
        '--headless=new',
        '--disable-gpu',
        '--no-pdf-header-footer',
        '--disable-extensions',
        '--print-to-pdf-no-header',
        "--print-to-pdf=$outFull",
        $uri
    )
    $proc = Start-Process -FilePath $browser -ArgumentList $argsList -Wait -PassThru -WindowStyle Hidden
    if ($proc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $outFull -PathType Leaf)) {
        throw "Не удалось создать PDF (exit=$($proc.ExitCode))."
    }
    $size = (Get-Item -LiteralPath $outFull).Length
    if ($size -lt 20000) {
        throw "Созданный PDF подозрительно мал: $size байт."
    }
    Write-Host "USER_GUIDE_PDF_OK|path=$outFull|bytes=$size|browser=$browser"
}
finally {
    Remove-Item -LiteralPath $tempHtml -Force -ErrorAction SilentlyContinue
}
