# CreateOrder operator workflow v2 — implementation plan

Status: AUTOMATED_PASS_WITH_OWNER_GATE_CURRENT_SHA_16BEF97D

## Work stages

| Stage | Scope | Exit evidence | Status |
|---|---|---|---|
| 0 | Baseline, source/book hashes, Office preflight, requirements | captured pre-change hash and dirty-tree list | PASS |
| 1 | Specification and acceptance contract | this folder plus status/context entries | PASS |
| 2 | Six-group Ribbon, localized labels, command routing | XML structural test, handler test, embedded XML equality | PASS |
| 3 | Journal navigation and preview form | designer export/import, transfer regression, form instantiation and hidden-row probe | PASS |
| 4 | DSO document package form and independent route results | all-six-route matrix, nested output, DOCX ZIP verification | PASS |
| 5 | Documentation and user guide | status/context/user guide describe actual state | PASS |
| 6 | Safe candidate import and current-main verification | backup hash, candidate tests, main hash, no Office residue | PASS |
| 7 | Audit remediation and regression closure | W14 reproduction/fix, Word preview cancel, staff picker, route matrix, full Verify | PASS; owner UI gate remains |

## Implementation order

1. Add this contract before code changes.
2. Replace the old Ribbon source only after mapping each existing callback to a
   new command or submenu. Keep the personnel/payment group at the far right.
3. Add new UserForms using the existing disposable-workbook designer pattern;
   do not edit `.frx` files by hand.
4. Keep `mdlAttractionJournal.BuildTransferPlans` as the only planner. Add a
   thin preview-form adapter and explicit row actions around it.
5. Add package orchestration as a stateless route runner that catches failures
   per route and leaves the existing public exporters intact.
6. Extend safe tests and the release gate. Run source-only checks first, then
   hidden COM checks against a disposable workbook copy.
7. Create a timestamped backup of the closed main workbook, import only after
   candidate verification, and re-run synchronization and Open XML checks.
8. Update the status, project context, and user guide with PASS/FAIL/PARTIAL,
   NOT_RUN, or BLOCKED classifications. Do not claim manual visual acceptance
   without an owner-visible Excel run.

## Safety and rollback

- Preserve all pre-existing dirty changes; do not reset, clean, or mass-stage.
- Never use the old release workbook as a base.
- Do not touch an open Excel or Word instance.
- Before main-book import, copy `CreateOrder.xlsm` to
  `CreateOrderBackups/operator-workflow-v2-<timestamp>` and record SHA-256.
- If candidate verification fails, stop at the candidate and leave the main
  workbook unchanged. If main import fails after backup, restore only with an
  explicit owner decision using the recorded backup.

## Completed implementation checkpoints

- The package compile error found during hidden VBE verification was fixed after
  the first candidate run: formatting calls with replacement arguments use
  `tf(...)`, not `t(...)`; the risk-order Word instance is closed in package
  mode. The corrected candidate passed the six-route package test.
- The current working tree remains dirty by design. No commit, push, release
  artifact, or deployment was performed.

- The pre-remediation visible exact-J05 attempt is retained as a baseline:
  the Ribbon command was reached on a disposable copy, but the native
  `Application.InputBox` remained unavailable to CUA and Excel stayed in
  `Ввод/Укажите`. The later multiline-form implementation removes this
  dependency; the old result is not the state of the current workbook.

- The native-modal gap is implemented: the designer-created
  `frmAttractionJournalNumberList` replaces `Application.InputBox`, accepts
  multiline/Excel-column input, shows preflight counts, requires explicit
  confirmation, invalidates stale review after edits, and preserves the direct
  module API and staff-picker route. `Test-AttractionJournalNumberListSafe.ps1`
  and `Test-OperatorWorkflowV2Safe.ps1` pass; the latest closed-book import is
  backed up at `CreateOrderBackups/operator-workflow-v2-20261219-015523/` and
  current SHA is `CC00C0D2DE85EF571CB4371FC7EA25C66091CCDBF30144429C4309985AC70FCC`.

- One continuous visible disposable run opened the new form, displayed
  `6/6/6` plus `293` free rows and added six employees, then completed a
  positive journal transfer. The candidate had pre-existing DSO rows, so two
  blank-day rows were `Без изменений`; the exact new-row 4+2 negative variant
  remains an owner/DPI checkpoint, while automated J05 proves `errors=2` and
  the corrected six-row transfer.

## Final current-book checkpoint — 19.12.2026 03:49

- `tools/Install-OperatorWorkflowV2Safe.ps1` imported the final sources into
  the closed main book after backup
  `CreateOrderBackups/operator-workflow-v2-20261219-034817/`.
- Backup SHA-256 is
  `06E7C5395C2C916C9624714A7F90E4F4CEA498E016B6141B1A61C2556E622C21`;
  current `CreateOrder.xlsm` SHA-256 is
  `16BEF97D78931C9B1262A8CBB2CFBCAC049B949B5BBF5CD111E8332DA57FDA24`.
- `mdlWordImport` restores the caller's Excel settings in cleanup. Package
  stop checkpoints now yield in the main order, DSO/risk reports, certificate,
  and risk-order loops. The package test reports
  `created=21|stop-wiring=PASS`.
- Fresh Verify
  `Trash/release-gate-20261219-034946/report.md` finished `exit=0`; every
  automatic gate and `full-acceptance` is `PASS`, while `manual-owner-gate` is
  `WARN` because `-SkipManual` was explicit.
- Independent read-only audit and findings are recorded in
  `independent-audit-2026-12-19.md`. Overall completion remains gated by
  owner-visible target-DPI, exact visible J05 4+2, and real-operation
  acceptance. No release artifact is created in Verify mode.

## Audit remediation checkpoint — 18.12.2026

- Journal fill actions now distinguish staff-picker, previous-month load,
  selected-row removal, and preview cancellation. Opening the current month does
  not overwrite unsaved visible edits; January's previous month is December of
  the prior year.
- Word import shows its employee/period preview before `ApplyDictToDSOSheet`.
  Cancel exits through cleanup before any DSO write. The focused COM test
  `tools/Test-WordImportBoundsSafe.ps1` first documented the old W14 behavior
  (`LEGACY_W14_REPRO` wrote `BA:BB`) and then proved the bounded implementation
  (`WORD_IMPORT_BOUNDS_OK`, `BA:BH` preserved, E:AZ full handling reported).
  `ApplyDictToDSOSheet` snapshots `A:AZ`, rolls back partial writes on failure,
  returns `FAIL|...`, and restores the caller's event state.
- The package form now has progress text, last-successful-folder opening,
  default-folder explanation, route-specific output validation, and a six-route
  21-DOCX test matrix.
- The Ribbon diagnosis localized the prior visible failure to
  `dsoDocumentPackageSplit`: `getLabel/getScreentip/getSupertip` were attached
  to the splitButton even though those properties belong to its primary child
  button. The source and `tools/Test-RibbonClarity.ps1` now enforce the
  splitButton restriction. A fixed disposable candidate and then the main book
  both showed `СВО Макросы` in ordinary Excel.
- Final closed-book import backup is
  `CreateOrderBackups/operator-workflow-v2-20261218-225449/`; backup SHA is
  `6F653F79BAF6984580970A4069E66986BF6121041D8B66921A577597ABC5D9A3` and
  current workbook SHA is
  `776631AAD4C207EB000CF64EEFEBC5CA6389FA35B9036B945BC9B120FFA573BD`.
- Full Verify report:
  `Trash/release-gate-20261219-005623/report.md`, `exit=0`. All automated gates
  and `full-acceptance` are `PASS`; `manual-owner-gate` is deliberately `WARN`
  because the command uses `-SkipManual`. The remaining checkpoint is the
  owner-visible form/DPI and business-button e2e review, not Ribbon loading.
- On 19.12.2026 the release artifact was opened once on a disposable copy in
  ordinary Excel at 100% and the package form was run with all six routes
  selected. The visible result was `Готово` for `1+1+6+6+6+1=21` outputs;
  21 final-status DOCX plus one stale file from the preceding diagnostic run
  passed ZIP/Open XML validation. The copy closed without saving and the main
  workbook SHA remained unchanged. This closes the agent package-UI checkpoint,
  while owner target-DPI and journal-transfer acceptance remain open.

- On 19.12.2026 the final agent-visible disposable e2e ran continuously through
  journal preview, confirmed transfer, and the DSO package form. It produced
  `1+6+6=13` valid DOCX outputs with word-month dates and no duplicate names;
  the candidate was closed without saving and the main SHA remained unchanged.
  The same day two baseline and two current performance runs were recorded in
  `Trash/performance-20261219/comparison.json`; all 12 stage means were equal or
  better on current, with Word startup variance explicitly reported. The
  remaining gate is owner target-DPI/manual acceptance, including the exact
  four-valid-plus-two-no-days repair scenario.

- The post-remediation focused recheck wave also passed on the current SHA:
  date-format edge/cancel checks, main-order pipeline hardening, COM compile and
  all four legacy Word exports, and compact/centered UI. The latest full Verify
  includes the new exact J05 safety fixture; no source-book hash changed during
  these disposable runs.

## Deferred Unified Center

Possible future work: one read-only status center that links to the journal,
DSO preparation, documents, allowances, personnel, and service areas. This is
not part of the current implementation or Ribbon target.

