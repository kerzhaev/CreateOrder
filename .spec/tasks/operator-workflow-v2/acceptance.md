# CreateOrder operator workflow v2 — acceptance matrix

The status values are deliberately evidence-based: `PASS`, `FAIL`, `PARTIAL`,
`NOT_RUN`, and `BLOCKED`.

| Area | Acceptance condition | Evidence to collect | Status |
|---|---|---|---|
| Ribbon order | Six groups are ordered journal, DSO preparation, DSO documents, allowances, data/service, test | `RIBBON_CLARITY_OK|groups=6|ids=82|actions=57|...|embeddedSync=ok` | PASS |
| Ribbon labels | Labels are localized, operator-facing, and technical IDs are not shown | operator mapping + workbook Localization probe | PASS |
| Split button schema | Primary label/tips are on the inner button; the splitButton has no inherited primary-button attributes | `Test-RibbonClarity.ps1` forbidden-attribute assertion; fixed candidate visible in Excel | PASS |
| Ribbon routing | Every action resolves to a handler and old duplicated import command is absent | 48-action handler inventory, `importWordRaport` absent | PASS |
| Journal open | Existing journal sheet is activated without recreation or heavy reformat | hidden COM probe and `ATTRACTION_JOURNAL_TEST_OK` | PASS |
| Journal preview | One planner produces the preview; errors are visible and actionable | `OPERATOR_WORKFLOW_V2_TEST_OK`, transfer regression, `SourceRow` compatibility column | PASS |
| Journal fill/remove | Staff-picker, previous-month load, selected-row removal, and preview cancellation are distinct; removal does not touch DSO or other months | operator source mapping, `ATTRACTION_JOURNAL_TEST_OK`, focused operator COM probe | PASS |
| Mass employee-list input | Multiline form accepts one/list/Excel-column input, displays preflight counts, requires review before adding, and invalidates the review after edits | `ATTRACTION_JOURNAL_NUMBER_LIST_OK\|preview=READY\|...\|no-write=PASS\|native-input=REMOVED`; `OPERATOR_WORKFLOW_V2_TEST_OK` with `forms=4`; visible form run showed `6/6/6` and `293` free rows | PASS |
| Journal safety | No formulas return to totals, clipboard is preserved, no duplicate transfer | `JOURNAL_SAFETY_OK`, `ATTRACTION_JOURNAL_TEST_OK`, exact `J05_FOUR_PLUS_TWO_OK` fixture in the fresh gate logs (`2` blocked errors, `6` corrected writes, repeat `6` unchanged) | PASS |
| DSO preparation | Open/import/check commands call the existing DSO routes; Word import previews before write, can cancel without changing DSO, and rolls back a write failure | source mapping, `WORD_IMPORT_BOUNDS_OK`, snapshot/`FAIL|...` source contract | PASS |
| DSO bounds | Full 24-pair row never writes past `AZ`; formulas/data in `BA:BH` survive; capacity is reported | `LEGACY_W14_REPRO` followed by `WORD_IMPORT_BOUNDS_OK|service=preserved|zone=E:AZ` | PASS |
| DSO package | Six independent routes, date option only for main order, folder/progress/result/cancel/retry and route-specific output validation | `DSO_DOCUMENT_PACKAGE_OK|result=OK|created=21|failed=0|cancelled=0|routes=1+1+6+6+6+1` | PASS |
| Existing functionality | Personnel and payment packages remain in the rightmost test group | `systemGroup` children preserved and XML test | PASS |
| VBA integrity | Source and embedded components are synchronized and compile in a disposable copy | safe importer, form instantiation, `COM_DEEP_VERIFY_ALL_OK` | PASS |
| Documentation | Status, context, and user guide state actual implementation and gaps | current files updated 19.12.2026 with the visible package run and remaining owner gates | PASS |
| Main workbook | Closed-book backup exists before import; actual `CreateOrder.xlsm` was checked again | backup `operator-workflow-v2-20261219-034817`, backup SHA `06E7C5395C2C916C9624714A7F90E4F4CEA498E016B6141B1A61C2556E622C21`, final SHA `16BEF97D78931C9B1262A8CBB2CFBCAC049B949B5BBF5CD111E8332DA57FDA24`; fresh Verify `Trash/release-gate-20261219-034946/report.md` exit 0 | PASS |
| Architecture review | A separate read-only review or an explicitly documented self-review covers boundaries, callbacks, rollback and legacy preservation | [independent audit](independent-audit-2026-12-19.md) records findings; Word cleanup and package stop-wiring were remediated and rechecked | PASS |
| Manual UI layout | Ribbon and package-form layout visible without clipping at the current Excel 100% view | historical 100% check was positive, but current final import target-DPI/owner-visible layout was not run | PARTIAL / OWNER_GATE |
| Visible package UI run | The release artifact copy can form all six selected routes and leave valid Word outputs | historical disposable UI run returned `Готово` for `1+1+6+6+6+1=21`; fresh hidden gate proves the same route matrix, but no final visible run was performed | PARTIAL / OWNER_GATE |
| Performance baseline/final | Comparable baseline and current runs cover open, journal operations, transfer, package preparation and exports | `Trash/performance-20261219/comparison.json` proves 12 non-regressing stages before the last stop-wiring import; final post-import benchmark remains open | PARTIAL |
| Agent-visible journal → DSO → package e2e | Current disposable copy completes visible preview, transfer, package routes and leaves valid outputs | `Trash/owner-e2e-20261219`: preview 6 rows/6 additions/0 errors, transfer `добавлено=6`, package `1+6+6=13`, `OWNER_E2E_DOCX_OPENXML=True`, no duplicate names, main SHA unchanged | PASS (AGENT DISPOSABLE E2E) |
| Exact visible 4+2 error-repair scenario | Four period rows plus two no-days rows visibly block, are corrected, then transfer/package succeeds | Automated disposable fixture proves `J05_BLOCKED` with two errors and `J05_FOUR_PLUS_TWO_OK`; the visible candidate used pre-existing DSO rows, so its blank-day rows were `Без изменений` rather than the exact new-row `errors=2` case | PARTIAL / OWNER_GATE |
| Owner e2e / target DPI | Owner-visible transfer, generation, Word result and target-DPI acceptance | Agent-visible transfer and generation are proven on an isolated copy, but target-DPI review, exact 4+2 owner scenario and owner acceptance remain open; user requested no Computer Use during this turn | PARTIAL / OWNER_GATE |

