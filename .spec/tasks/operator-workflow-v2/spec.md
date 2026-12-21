# CreateOrder operator workflow v2 — specification

Status: AUTOMATED_AND_AGENT_VISIBLE_E2E_VERIFIED_WITH_VISIBLE_MASS_LIST_AND_OWNER_TARGET_DPI_GATE

## Goal

Make the main operator path visible in the Excel Ribbon and in focused dialogs
without changing the existing calculation, import, Word-template, or
personnel business rules. The target path is:

`Журнал привлечения → Подготовка ДСО → Документы по ДСО`.

The main workbook remains `CreateOrder.xlsm`. The old release workbook is not a
source of truth and must not be used as a base.

## Baseline discovered before implementation

- The current Ribbon has five groups from the previous Variant 1 contract:
  `docsGroup`, `paymentsGroup`, `staffGroup`, `dataGroup`, `systemGroup`.
- The journal already has the required calendar area (`B4`, `D4`, rows 8:300,
  `F:AJ`, `AK`, `AL`, `AM`) and a single transfer-planning algorithm in
  `mdlAttractionJournal`.
- The journal preview is currently rendered in technical worksheet rows 305+
  and the existing tests depend on that representation.
- The existing Word exports are separate public routes in
  `mdlMainExport`, `mdlRiskExport`, `mdlRaportExport`, `mdlSpravkaExport`, and
  `mdlAttractionPeriodsWordExport`.
- No new package/preview UserForms are present in the source inventory.

## Target Ribbon

The custom tab has exactly six groups in this order:

1. `journalGroup` — `Журнал привлечения`: open journal; fill journal menu;
   check journal; transfer to DSO.
2. `dsoPreparationGroup` — `Подготовка ДСО`: open DSO; import from Word; check
   DSO.
3. `dsoDocumentsGroup` — `Документы по ДСО`: form documents menu; open folder.
4. `allowancesGroup` — `Отдельные надбавки`: prepare list menu; form order.
5. `dataGroup` — `Данные и сервис`: data/reports, checks, and service menus.
6. `systemGroup` — `На испытании`: personnel operations and payment packages,
   kept at the right edge.

All visible labels use localization callbacks. The Ribbon contains no duplicate
IDs and every `onAction` has a VBA handler. The old duplicate Word-raport entry
is not present in the data/service menu. The `.xlsm` package must declare the
`customUI/customUI14.xml` override as ordinary `application/xml` in
`[Content_Types].xml` and the corresponding `office/2007` extensibility
relationship in `_rels/.rels`; a vendor content type can make Excel silently
ignore an otherwise correct embedded Ribbon XML.

The `dsoDocumentPackageSplit` control keeps only split-button structural
attributes. Its primary button owns the localized label and tips; the
splitButton itself must not define inherited primary-button attributes such as
`getLabel`, `getScreentip`, or `getSupertip`.

## Journal behavior

- Keep the current calendar table and macro totals; do not restore formulas or
  volatile recalculation.
- Opening the journal activates the existing sheet and does not create or
  reformat another sheet.
- Month/year changes remain explicit, preserve clipboard mode, and use the
  existing load/store safeguards.
- The preview form is a presentation layer over the existing transfer planner;
  it must not introduce a second transfer algorithm.
- Transfer is commit-only after a visible preview. Errors stay actionable and
  cannot be silently transferred. A selected row may be skipped only through an
  explicit user action.
- The journal itself is the only place from which selected employees are
  removed. DSO cleanup is a separate, explicit command.
- The fill menu exposes add-by-personal-number/paste-list, staff-picker,
  previous-month load, selected-row removal, and preview cancellation as
  distinct operator actions. Removal confirms the selected rows and explicitly
  states that existing DSO data is not deleted.
- The normal add-by-number/paste-list route uses a designer-created multiline
  form, not the native `Application.InputBox`. It accepts one number, common
  separators, line breaks and a pasted Excel column. A read-only preflight must
  show total input values, found-in-staff, addable, already-in-journal,
  repeated-input, unknown, ambiguous, full-journal and free-row counts before
  the operator can add anything. The add action requires an explicit button
  press, and editing the input invalidates the previous preflight.
- Opening the journal preserves unsaved visible edits for the currently tracked
  month. Loading the previous month calculates the previous calendar month,
  including January to December of the preceding year.

## DSO document package

`frmDsoDocumentPackage` is a focused DSO document dialog, not a global
application center. It presents the six existing routes as independent choices:

1. main DSO order — `mdlMainExport.ExportToWordFromStaffByLichniyNomer`;
2. risk order — `mdlRiskExport.ExportRiskAllowanceOrder`;
3. DSO reports — `mdlRaportExport.ExportToWordRaportFromTemplateByLichniyNomer("DSO")`;
4. risk reports — the same route with `"Risk"`;
5. certificate — `mdlSpravkaExport.ExportToWordSpravkaFromTemplate`;
6. attraction list — `mdlAttractionPeriodsWordExport.ExportAttractionListFromTableToFolder`.

The form keeps the main-order date-format choice separate from the other
routes, shows the selected folder, reports progress and per-route results, and
offers cancel/retry for failed routes. Existing individual routes remain
available and no global mutable package state is introduced.

The DSO preparation Word-import command remains a separate route. It shows a
pre-write employee/period summary and leaves the DSO sheet unchanged when the
operator cancels. Its period search, duplicate scan, period sort, and result
formatting are bounded to `ДСО!E:AZ`; service values and formulas in `BA:BH`
are preserved. A full 24-pair row reports a skipped period instead of writing
past `AZ`. `ApplyDictToDSOSheet` snapshots `A:AZ` and restores it on a write
failure, clears only rows added during the failed attempt, returns `FAIL|...`,
and restores the caller's `EnableEvents` state.

The package form uses a default suggestion
`Документы\ДСО\<год>\<месяц>` without creating the directory merely by opening
the form. It records the last successful output folder and validates each
route's expected DOCX name/prefix and non-empty `word/document.xml`.

## UI principles applied

- Use task-oriented groups and explicit command labels.
- Show current state, validation results, and progress in the same interaction.
- Keep one dialog focused on one task, with a clear cancel/close path.
- Use ordinary operator language and avoid technical identifiers in labels.
- Size controls and list columns for readable content; record visual/DPI checks
  separately from hidden COM verification.

The principles are based on the Microsoft Ribbon, Wizards, desktop UX checklist,
and UI-text guidance, plus Nielsen's visibility, control, consistency, error
prevention, and recovery heuristics. The linked Microsoft material is legacy
Windows guidance, so only applicable interaction principles are used.

## Deferred scope

The future Unified Center is recorded in the plan only. It is not added to the
Ribbon or implemented as a global navigation surface in this change.

## Implementation evidence — 18.12.2026

- `resources/customUI14.xml` and the embedded workbook XML contain the same
  six-group contract; `tools/Test-RibbonClarity.ps1` reported
  `groups=6`, `ids=82`, `actions=57`, and `embeddedSync=ok`.
- `frmAttractionTransferPreview`, `frmDsoDocumentPackage`, and
  `frmAttractionJournalStaffPicker` were exported by
  `tools/New-OperatorWorkflowFormsDesigner.ps1`, imported by
  `tools/Install-OperatorWorkflowV2Safe.ps1`, and instantiated on a disposable
  copy by `tools/Test-OperatorWorkflowV2Safe.ps1`.
- `tools/Test-DsoDocumentPackageSafe.ps1` exercised all six routes on a nested
  output folder and verified 21 non-empty DOCX packages with route matrix
  `1+1+6+6+6+1`.
- W14 was first reproduced on the pre-remediation backup: the old dynamic free
  pair search wrote the new period to `BA:BB` (`LEGACY_W14_REPRO`). The bounded
  implementation passed `tools/Test-WordImportBoundsSafe.ps1` with
  `WORD_IMPORT_BOUNDS_OK`, preserving `BA:BH` and reporting the capacity skip.
- A visible Excel check of the previous workbook SHA found that only standard
  tabs were shown. The disposable group probes localized the failure to
  `dsoDocumentPackageSplit`: Excel ignored the whole custom UI when the
  splitButton carried `getLabel/getScreentip/getSupertip`, which are inherited
  from its primary button and prohibited on the splitButton itself. The source
  and `tools/Test-RibbonClarity.ps1` now enforce that contract. A fixed
  disposable candidate (SHA
  `429DE62E4F923C01E42948F07EC5AC2915B9452CDF7E3CF491A4BE7302337F0F`) showed
  `СВО Макросы` in real Excel, and the same visible result was confirmed on the
  imported main book.
- The safe importer normalizes and asserts `application/xml` plus the
  `office/2007` package relationship. The closed main workbook was backed up
  before the final corrective import at
  `CreateOrderBackups/operator-workflow-v2-20261218-225449/`; the backup SHA-256
  is `6F653F79BAF6984580970A4069E66986BF6121041D8B66921A577597ABC5D9A3` and
  the final workbook SHA-256 is
  `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`.
- `tools/Test-RibbonClarity.ps1 -WorkbookPath CreateOrder.xlsm` checks the same
  ZIP invariants and the splitButton restriction and reported
  `RIBBON_CLARITY_OK|groups=6|ids=82|actions=57|embeddedSync=ok`.
- Full Verify command:
  `tools/Invoke-CreateOrderReleaseGate.ps1 -Mode Verify -SkipManual`.
  Report `Trash/release-gate-20261219-005623/report.md` finished with
  `exit=0`; every automated gate, including `word-import-bounds`, passed on the
  final workbook SHA. `manual-owner-gate=WARN` is expected because the command
  explicitly skips the owner form/DPI checkpoint.
- Opening the final `CreateOrder.xlsm` in ordinary Excel showed the real
  `СВО Макросы` tab in AX (`RIBBON_VISUAL_VERIFIED=PASS`). A same-SHA disposable
  copy was then opened once at Excel zoom 100%: the journal menu/sheet and the
  DSO package form were visible without clipping, including six routes, date
  options, output folder, status and action buttons. The copy was closed without
  saving test data. On 19.12.2026 a separate disposable copy of the release
  artifact was opened at the same 100% zoom, all six routes were selected, and
  `Сформировать выбранное` was pressed. The form returned `Готово` for
  `1+1+6+6+6+1=21` route outputs. Twenty-one files named by that final status and
  one stale risk-order file from the earlier missing-template diagnostic were
  all valid DOCX ZIP packages with non-empty `word/document.xml`. The copy was
  closed with `Не сохранять`; the main workbook SHA stayed unchanged. The
  package UI e2e checkpoint is `PASS`; owner-visible target-DPI and journal
  transfer acceptance remains `PARTIAL / OWNER_GATE`.

- On 19.12.2026 one continuous visible Excel run was completed on
  `Trash/owner-e2e-20261219/CreateOrder.owner-e2e.xlsm`: journal validation
  showed `period=2026-12`, six rows, six additions and zero errors; the visible
  transfer confirmation returned `добавлено=6`. The package form then ran the
  main order, DSO reports, and certificates with word-month dates and returned
  `1+6+6=13` completed outputs. Independent post-run validation found 13 valid
  DOCX packages, non-empty `word/document.xml`, no duplicate output names, and
  month-word text in seven documents. The copy was closed without saving and
  the main workbook hash stayed unchanged. The fixture used six already-valid
  rows; the exact visible four-valid-plus-two-no-days repair scenario is not
  claimed here and remains an owner checkpoint, while its blocking/repair logic
  is covered by the automated journal safety tests.
- A two-run baseline/current performance comparison on the same synthetic
  data is recorded in `Trash/performance-20261219/comparison.json`. Twelve
  stages were measured; no current mean regressed against baseline, including
  `package_export_all_routes` at `12942.5 -> 12690 ms (-2.0%)`. The larger
  variance in individual Word exports is recorded as Word startup variance,
  not hidden as a code-performance claim.
- The exact automated J05 fixture is now explicit in
  `tools/Test-JournalTransferSafety.ps1`: four synthetic rows with marks plus
  two rows without marks produce `J05_BLOCKED|...|errors=2`; confirmation does
  not write DSO; after adding marks, `J05_FOUR_PLUS_TWO_OK` confirms six writes
  and a repeat with six unchanged rows. This proves the logic in a disposable
  workbook, but does not turn the separate owner-visible target-DPI checkpoint
  into a PASS.

- A final visible attempt on `Trash/owner-e2e-20261219-j05/CreateOrder.j05-visible.xlsm`
  confirmed the Ribbon path through `Журнал привлечения → 2. Заполнить журнал →
  Добавить по номерам / вставить список`, but the native `Application.InputBox`
  was not exposed to CUA. Excel remained in `Ввод/Укажите`, no rows or documents
  were produced, and the disposable copy was closed without saving. The exact
  visible checkpoint therefore remains `NOT_RUN / BLOCKED_NATIVE_MODAL`; this
  does not downgrade the automated J05 PASS or claim a product defect.

## Gap remediation — mass employee-list input

The journal command `Добавить по номерам / вставить список` must not depend on
the standard native `Application.InputBox` for the normal operator path. It
now requires a designer-created UserForm with a multiline input field that
accepts one number, separators, line breaks, and a pasted Excel column. Before
writing rows it must show a readable preflight summary: total tokens, found in
`Штат`, rows that can be added, already-present numbers, repeated input tokens,
unknown or ambiguous staff matches, and available journal capacity. The user
must explicitly press the add button after reviewing the summary; changing the
text invalidates the preflight. The existing direct `AddAttractionJournalEmployeesFromList`
API and the staff-picker route remain available for experienced operators and
regression tests.

Implementation evidence for the gap remediation: `tools/Test-AttractionJournalNumberListSafe.ps1`
reported `ATTRACTION_JOURNAL_NUMBER_LIST_OK` with `no-write=PASS` and
`native-input=REMOVED`; `tools/Test-OperatorWorkflowV2Safe.ps1` reported
`forms=4`; and one visible disposable run showed the six-number preflight
(`6` input / `6` found / `6` addable / `293` free rows) followed by explicit
addition. The latest closed-book import is backed up at
`CreateOrderBackups/operator-workflow-v2-20261219-015523/` and the current
workbook SHA is `CC00C0D2DE85EF571CB4371FC7EA25C66091CCDBF30144429C4309985AC70FCC`.
The visible candidate used pre-existing DSO rows, so its two blank-day rows were
correctly reported as `Без изменений`; the exact new-row `errors=2` negative
case remains covered by the automated J05 fixture and is still an owner/DPI
checkpoint.

- After this test change, the focused current-SHA rechecks also passed:
  `MAIN_DSO_DATE_FORMAT_TEST_OK`, `MAIN_ORDER_PIPELINE_HARDENING_TEST_OK`,
  `COM_DEEP_VERIFY_ALL_OK` (MainOrder, DSO report, risk report, certificate),
  and `UI_CENTER_COMPACT_OK`. These are disposable/hidden Office checks and
  remain separate from visible target-DPI acceptance.

## Current final verification — 19.12.2026 03:49

The final closed-book import is the authoritative implementation state for this
specification:

- workbook: `CreateOrder.xlsm`;
- backup: `CreateOrderBackups/operator-workflow-v2-20261219-034817/`;
- backup SHA-256:
  `06E7C5395C2C916C9624714A7F90E4F4CEA498E016B6141B1A61C2556E622C21`;
- current workbook SHA-256:
  `16BEF97D78931C9B1262A8CBB2CFBCAC049B949B5BBF5CD111E8332DA57FDA24`;
- fresh Verify report:
  `Trash/release-gate-20261219-034946/report.md`, `exit=0`.

The final source adds Excel-setting restoration to Word import cleanup and
safe event-yield/stop checkpoints to the package legacy loops. The final
package test created 21 valid DOCX files and reported `stop-wiring=PASS`.
The automatic gate is therefore complete, but the specification's visual and
owner-operation requirements remain separate: target-DPI layout, exact visible
4+2 repair, and a visible mid-route stop click were not run in this turn.
They remain `PARTIAL`/`NOT_RUN`, not implicit `PASS`.

