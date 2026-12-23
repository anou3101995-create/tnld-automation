# TNLD Auto — Acceptance Test Matrix (AUTO-1 / L6)

## Scope and safety

Run replay, rollover, failure-injection, and template tests only against synthetic fixtures or verified copies on the Owner PC. Never use live workbooks as test targets, never commit customer/company rows, and never point tests at production. Capture before/after hashes and retain the pre-edit backups. A cloud check of source code or fixture structure is not evidence that Excel COM, Power Query, n8n scheduling, or Owner-PC file locking passed.

For T1, use copies of the verified pre-edit workbooks backed up at **11:47 (Delivery)** and **11:51 (Transit), 23.12.2026**. Before editing, make and record an additional timestamped backup of every target that will be written, including sync copies. Record each backup path and SHA-256. Use synthetic fixtures for cloud tests; the Owner must replay the authorized 21–23.12.2026 data locally, not upload those workbooks to this repository or cloud CI.

## T1 — Replay 21–23.12.2026 against verified copies

**Preconditions:** Owner-PC Excel 2021 and Worker prerequisites are available; all source and destination workbooks are closed and saved; the 11:47/11:51 backups and pre-edit hashes are recorded; validated final reference files are available read-only for comparison. The replay source is authorized locally and is not committed. Record the exact four source tab names from the verified Delivery copy in the run log before starting. The checked-in PLAN specifies four sheets across 21–23.12.2026 but does not state their exact tab names; do not guess them. If the Owner's verified copy cannot establish all four names, stop and resolve the source manifest before calling T1.

**Steps:** On disposable copies, record the four exact source tabs, then run `python worker/tnld_auto.py precheck --json`; inspect that there are no blocking flags. Run `python worker/tnld_auto.py run --json`, followed by `python worker/tnld_auto.py verify --json`. Reopen the saved outputs read-only in a fresh Excel instance and compare cell values and formatting with the verified final references. Check row boundaries, fills, merges, borders, formulas, and untouched areas; compare pre/post hashes or saved cell snapshots for old rows.

**Evidence:** CLI JSON for precheck/run/verify; workbook and sheet names; row maps; before/after hashes; screenshots or exported comparison records showing the changed rows, fills, merges and borders; backup paths; evidence that PTT-LAO/`SUMMERY PTTLAO` was not changed. Do not attach real workbook/customer data to the PR.

**Pass:** Exactly 19 rows from the four recorded source tabs are added to Delivery `SUMMERY` rows **146–164**, Transit `Operation` rows **149–167**, and `Transit operation to TNLD` rows **148–166**. Values, fills/colours, merges, borders, and relevant formulas match the verified final files. Delivery `SUMMERY` rows **1–145**, Operation rows **7–148**, and Transit rows **7–147** remain unchanged. PTT-LAO remains untouched because this replay has no new PTT-LAO input. Every target had a pre-edit backup. No extra or duplicate row is written.

**Verifiable:** Cloud can check synthetic-fixture test logic and expected ranges only. **Owner-PC only:** actual replay, Excel rendering/COM, reference equality, backup integrity on the PC, and unchanged legacy rows/sheets.

## T2 — Idempotency on second run

**Preconditions:** T1 (or an equivalent synthetic replay) passed, output is saved, and the same source fingerprints are in the ledger.

**Steps:** Run `python worker/tnld_auto.py run --json` again with the exact same input and same test copies. Compare target file hashes and row counts immediately before and after.

**Evidence:** Second-run JSON, ledger query/export, and before/after SHA-256 for every workbook/copy.

**Pass:** Reports **0 new rows**; adds no row, does not edit any workbook or sync copy (hashes unchanged), and records no false new success.

**Verifiable:** Cloud can test fingerprint/schema contract where present. **Owner-PC only:** full Excel file no-op and actual workbook hashes.

## T3 — Blocking anomaly flags; never guess

**Preconditions:** Disposable daily-sheet fixtures exist; no production workbook is targeted.

**Steps:** Run precheck on fixtures containing (a) Lrt30 **71,713** against Quantity **42,000**, (b) invoice `880437035` (nine digits), and (c) duplicate serial, invoice, and/or delivery values. Also include a whitespace-padded numeric cell to verify normalization is reported as a warning, not treated as a blocking flag. Inspect each emitted flag and then invoke `run` to confirm the write gate remains closed.

**Evidence:** Fixture row identifiers; JSON flags with `source_sheet`, `source_row`, `code`, `field`, `value`, and `message`; unchanged target hashes; alert/log output.

**Pass:** The mismatch is flagged as `LRT30_QTY_MISMATCH`; the nine-digit invoice as `INVOICE_LENGTH`; repeated serial as `DUPLICATE_SERIAL`; repeated invoice/delivery as `DUPLICATE_INVOICE` / `DUPLICATE_DELIVERY` as applicable. Whitespace/number normalization is reported as non-blocking `TEXT_NUMBER_NORMALISED`. Blocking flags prevent the batch from writing, no Excel target changes, and no value is corrected, inferred, or guessed.

For completeness, the documented validation-code set is `MISSING_REQUIRED`, `INVALID_PRODUCT`, `INVALID_DATE`, `LRT30_QTY_MISMATCH`, `INVOICE_LENGTH`, `DENSITY_OUTLIER`, `DUPLICATE_SERIAL`, `DUPLICATE_INVOICE`, `DUPLICATE_DELIVERY`, and `TEXT_NUMBER_NORMALISED`; the last is warning-only. Other listed validation codes block writes pending Owner confirmation.

**Verifiable:** Yes, with synthetic fixtures and cloud tests; Owner-PC alert delivery also needs local confirmation.

## T4 — Workbook open with unsaved edits

**Preconditions:** On Owner PC, use a disposable workbook copy and ensure Excel has it open with an unsaved edit. Record its disk hash and visible unsaved state.

**Steps:** Trigger precheck/run against that copy. Do not close or save the workbook to help the worker.

**Evidence:** Screenshot of Excel unsaved state; worker JSON/status and alert; disk hash and workbook contents before/after.

**Pass:** Worker reports locked/not saved, refuses to overwrite or write behind Excel, alerts the operator to save/close and retry, and the disk file remains unchanged.

**Verifiable:** Cloud can test a mocked lock branch if implemented. **Owner-PC only:** Excel COM/process lock behaviour and actual no-overwrite guarantee.

## T5 — Rollback and truthful ledger state

**Preconditions:** Disposable copies of all targets and verified backups with recorded hashes; a supported failure-injection point after a write has begun (e.g. force verification failure or simulate a COM/save failure). Never inject failure into live files.

**Steps:** Start a run on the copies, trigger the chosen failure, wait for rollback, then reopen copies read-only and inspect ledger/batch status and log. Recompute hashes.

**Evidence:** Injected failure description; backup paths/hashes; rollback log; post-rollback file hashes and statuses.

**Pass:** All affected Delivery/Transit/sync files are restored from their pre-edit backups and match their recorded hashes. Batch and rows are `failed` (not `verified`/successful); `verify_ok` is false; alert identifies the failure. No success notification or success ledger state is emitted.

**Verifiable:** Cloud can test rollback with synthetic files/mocks. **Owner-PC only:** real Excel COM recovery, target file restoration, and sync-copy state.

## T6 — Power Query report refresh and anomaly detection

**Preconditions:** `TNLD_Auto_Report.xlsx`, required queries, and synthetic/authorized local source data are available. Use local sources only for real workbook validation.

**Steps:** Open the report and use **Refresh All**. Record elapsed time. Inspect DailyPreview, Register, Checks, DailySummary, and Reconcile outputs for 21–23 December test data, including the mismatch, nine-digit invoice, and duplicates.

**Evidence:** Refresh duration; query refresh status; output row counts and redacted/synthetic rows showing each expected flag; report version and source fixture IDs.

**Pass:** Refresh completes in **under 30 seconds**, includes all expected 21–23.12 data, and catches the 71,713/42,000 mismatch, nine-digit invoice, and duplicate(s). Query/report refresh remains read-only with respect to the official workbooks.

**Verifiable:** Cloud can lint `.m` query text and test equivalent logic on synthetic data. **Owner-PC only:** Excel Power Query connector compatibility, actual report refresh timing, and workbook UI results.

## T7 — n8n schedule, manual webhook, retries and error workflow

**Preconditions:** n8n is installed in the local test environment; `TNLD_WEBHOOK_TOKEN` is set out-of-band; no real token is placed in a command history, repository, or evidence. Worker is configured for disposable fixtures.

**Steps:** Import the workflow. Verify daily Schedule Trigger is **17:40, Asia/Vientiane**. Run a test/manual execution. POST to `/webhook/tnld-run` with the token supplied through a protected environment/header mechanism; repeat with a missing/incorrect token and confirm rejection. Inject a controlled Worker error and inspect retry/error-workflow branches.

**Evidence:** Redacted workflow settings and execution IDs; success/rejection statuses; retry count; error log and notification. Redact headers and environment values.

**Pass:** Schedule fires at the configured time; authenticated manual webhook reaches precheck; absent/invalid token is rejected; success, flag/locked, retry, and error branches produce the documented result/alert. No token appears in workflow JSON, logs, or evidence.

**Verifiable:** Cloud can validate JSON structure and secret-free fixtures. **Owner-PC only:** local n8n import, actual scheduling/timezone, protected environment configuration, webhook reachability, and notifications.

## T8 — Three-day shadow run

**Preconditions:** T1 replay and required local components have passed. Shadow mode must not write to official workbook targets; the existing routine remains the comparison reference until the Owner authorizes cutover.

**Shadow definition and exact command:** Shadow is strictly a read-only precheck followed by comparison with the verified final workbooks; it is not a write-mode `run --dry-run` (no such flag is defined in `docs/INTERFACES.md`). On each of three consecutive operating days, invoke only `python worker/tnld_auto.py precheck --json`. Do not invoke the `run` command. Compare the precheck's discovered source rows, `rows_new`/`rows_known`, and flags with the corresponding daily input and approved final workbook rows using read-only inspection. If precheck cannot expose enough row-level detail to perform that comparison, record the limitation and do not claim a match or pass.

**Steps:** Repeat the read-only command and comparison for three consecutive operating days alongside the existing process. Count duplicate fingerprints from the source/ledger evidence and record AI-token usage for the new path.

**Evidence:** Three dated, redacted `precheck --json` outputs; source-tab/row manifest; read-only comparisons to the corresponding approved final workbook rows; per-day match result; duplicate count; token-usage evidence. No workbook hash may change as a result of shadow. Do not disable the old routine as part of this test.

**Pass:** **3/3** days match, **zero duplicates**, and **zero AI tokens** used by the new runtime. Cutover/turning off the existing routine is a separately authorized operational step after acceptance.

**Verifiable:** Cloud can compare synthetic results. **Owner-PC only:** three real operating days, legacy output comparison, and actual token accounting.

## T9 — Security and data handling

**Preconditions:** Test n8n/Worker installation and synthetic fixtures only.

**Steps:** Inspect n8n bind address and listener, webhook auth configuration, repository/workflow/config samples, logs and CSV exports. Search for credential-like values, and verify that no production/Cloudflare/D1 integration or live workbook path is used by this test lane.

**Evidence:** Redacted listener/configuration output; secret scan result; sanitized log/CSV inspection; test target inventory.

**Pass:** n8n listens on **localhost/127.0.0.1** only; token/secret values are not hardcoded or logged; CSV/logs contain no secrets; no production, Cloudflare/D1, live workbook, or customer data was accessed or modified.

**Verifiable:** Cloud can scan this repository and synthetic logs. **Owner-PC only:** actual listener/firewall, local ACLs, and machine logs/configuration.

## T10 — 31.12.2026 → 01.01.2027 rollover

**Preconditions:** Copies of December and January templates/config; synthetic rows whose received/S dates are 31.12.2026 and 01.01.2027. Preserve the original copies and hashes.

**Steps:** Run rollover/precheck with both period entries present. Confirm routing by `date_s`/received date, not machine date or sheet name. Repeat in a disposable setup with the `2027-01` file absent. Separately exercise the PLAN 9.4 month-end workflow: `new-month --check` for the upcoming period and `close-month --check` after the cutoff; verify that close-month reports the archive location and file hashes without changing source files. These `--check` switches are in PLAN 9.4 but are not defined in the current INTERFACES CLI contract; until that contract is reconciled, mark these command checks **blocked/unverified**, do not assume the flags exist, and do not substitute a mutating command for a check.

**Evidence:** Input rows, period routing result, config keys, both period file hashes before/after, missing-period alert, plus redacted monthly check outputs/archive manifest when the interface is reconciled. For close_month archive, retain the archive directory and each reported path/SHA-256.

**Pass:** 31 December goes to **2026-12** and 1 January to **2027-01**; the old-period file is not altered by the January row. If the new-period file/template is missing, processing is blocked with a clear alert and does not append to the December file.

**Verifiable:** Cloud can test routing with synthetic dates/config. **Owner-PC only:** real template compatibility and Excel writes/alerts on the PC.

## T11 — Reject incomplete month template

**Preconditions:** Disposable synthetic month template deliberately missing required sheet/header and/or `Operation` column V formula(s); no real workbook is used.

**Steps:** Run `python worker/tnld_auto.py new-month --period 2027-01 --template <incomplete-copy>` as specified by INTERFACES and inspect output/config before and after. PLAN 9.4 also names `new-month --check`; verify that preflight separately only after its CLI semantics are added to INTERFACES. Do not attempt `close-month --check` against a real period until that flag is contracted; exercise `close_month` archive behavior on disposable files and confirm returned `archive_dir`, `files`, and SHA-256 values per INTERFACES section 3.

**Evidence:** Command/output JSON; enumerated missing pieces; config diff; template hash.

**Pass:** Template is rejected (`ok: false`), every missing required point is listed clearly, no usable period entry is committed and no workbook/template is modified.

**Verifiable:** Cloud can test checks using synthetic templates where module support exists. **Owner-PC only:** COM-specific validation of `.xls` templates and Excel calculation mode.

## PR review checklist — six lane deliverables

Review against `docs/INTERFACES.md` section 2; acceptance artifacts are not evidence that a lane's implementation passed.

- [ ] **L1 n8n:** `n8n/tnld-daily-workflow.json`, `n8n/tnld-error-workflow.json`, `n8n/README.md` — schedule/timezone, token from environment, retry/error/alert branches, no embedded secret.
- [ ] **L2 store/rollover:** `config.example.json`, `worker/tnld_lib/schema.sql`, `store.py`, `rollover.py`, `tests/test_store.py`, `tests/test_rollover.py` — both periods, unique fingerprint, batch/row schema, safe rollover.
- [ ] **L3 parser/delivery:** `worker/tnld_lib/daily.py`, `delivery.py`, `tests/test_daily.py`, `tests/test_delivery.py` — header mapping, validation gates, correct summary append and no unintended PTT-LAO edits.
- [ ] **L4 Excel/transit/verify:** `worker/tnld_lib/excel.py`, `transit.py`, `verify.py`, `tests/test_transit.py`, `tests/test_verify.py` — Linux-safe imports, guarded COM, backups/locks, formulas, layout and rollback checks.
- [ ] **L5 Power Query/operator docs:** `reports/queries/qDailyPreview.m`, `qRegister.m`, `qChecks.m`, `qDailySummary.m`, `qReconcile.m`, `reports/BUILD-REPORT.md`, `docs/SOP-1page.md` — valid query bodies, documented build/refresh, no secrets.
- [ ] **L6 acceptance:** `docs/ACCEPTANCE-TESTS.md`, `tests/test_contract.py` — test matrix maps T1–T11 to evidence and marks local-only checks honestly.
- [ ] **Monthly workflow contract reconciliation (PLAN 9.2 R5 / 9.4 vs INTERFACES 9):** INTERFACES defines `new-month --period ... --template ...` and `close-month --period ...`, and `close_month(...)` returns archive metadata, but does not define either command's `--check` flag or PLAN 9.4's scheduled month-end/first-day n8n workflow. Confirm whether to add/document those CLI/workflow contracts or revise PLAN before treating the monthly check and scheduling path as accepted. Until resolved, `new-month --check` / `close-month --check` are unverified and the two contracted commands are not evidence of an n8n monthly schedule.
- [ ] Cross-lane interfaces, CLI JSON shapes, flag codes, and row dictionary match `docs/INTERFACES.md`; no lane-owned files are changed outside their ownership.
- [ ] All tests pass; any skip names the absent lane/module and explains that it has not yet merged. Attach only synthetic/redacted evidence.
- [ ] PR targets `main` from `auto/acceptance`; no merge/deploy/live workbook/production change is included.

## Cloud verification status for this lane

At authoring time this branch is a contract/documentation lane. Cloud checks can validate these files and synthetic structural contracts. Real workbook replay and formatting, COM lock/save/rollback, Power Query refresh, n8n runtime/scheduler/webhook, three-day shadow evidence, Owner-PC network/security posture, and real month-template compatibility remain unverified until executed on the Owner PC with authorized copies and captured evidence.
