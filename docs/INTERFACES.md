# TNLD Auto - module contract (round AUTO-1)

Source of truth for behaviour: `docs/PLAN.md` (approved plan 2026-12-23).
This file fixes file names, function names and JSON shapes so six lanes can build in parallel
without touching the same files. Do NOT rename public functions or JSON keys.

## 0. Rules for every lane

- Repo: `anou3101995-create/tnld-automation`, branch from `main` as `auto/<your-part>`, ONE PR into `main`.
- Never merge, never push to `main`, never deploy. Never read or modify the live workbooks on the Owner PC.
- No real customer data, company rows, secrets or tokens in the repo. Use synthetic fixtures only
  (fake truck `TEST-0001`, fake invoice `TEST0000001`).
- Python 3.14, standard library + `openpyxl` + `pywin32` only. `pywin32` code must never run at import time
  (guard with `try: import win32com ... except ImportError`), so unit tests run on Linux/cloud.
- Every module must be importable off-Windows: Excel COM work raises `ExcelUnavailableError` with a clear message.
- All text UTF-8 (Lao/Thai sheet names). No hardcoded month/day/year/paths: read from config dict.
- Reply in the PR body: what you changed, files, how to run tests, what could not be checked in cloud.

## 1. Row dictionary (`TxRow`)

Produced by daily parser, consumed by delivery/transit/store. Plain `dict`:

| key | type | notes |
|---|---|---|
| truck, refinery, delivery_no, invoice_no, product, remark, po, im4 | str | trimmed text as written in source; product one of `Gasoil`, `REGULAR`, `REGULAR91` (case-insensitive compare) |
| quantity_l, lrt30_l, temp_orig, den_orig, temp_recv, den_recv | float or None | numeric value; text numbers normalised (strip tabs/spaces); None if blank/text |
| loaded_date, received_date, date_s | str(ISO) or None | `YYYY-MM-DD`; `date_s` from SUMMERY date column S (received date) |
| source_sheet, source_row | str, int | provenance |
| source_fingerprint | str | sha256 hex of canonical fields (see store) |
| raw | dict | original cell strings (debug only, not persisted) |

`source_fingerprint` = `hashlib.sha256("|".join([source_sheet.strip(), str(source_row), truck, invoice_no, delivery_no, product.upper(), fmt(quantity_l), fmt(lrt30_l), loaded_date, received_date, date_s]).encode()).hexdigest()` where `fmt(n)` is `""` for None else `format(float(n), ".6f")`.

## 2. Files and owners

| Owner | Files |
|---|---|
| L2 | `config.example.json`, `worker/tnld_lib/schema.sql`, `worker/tnld_lib/store.py`, `worker/tnld_lib/rollover.py`, `tests/test_store.py`, `tests/test_rollover.py` |
| L3 | `worker/tnld_lib/daily.py`, `worker/tnld_lib/delivery.py`, `tests/test_daily.py`, `tests/test_delivery.py` |
| L4 | `worker/tnld_lib/excel.py`, `worker/tnld_lib/transit.py`, `worker/tnld_lib/verify.py`, `tests/test_transit.py`, `tests/test_verify.py` |
| L5 | `reports/queries/qDailyPreview.m`, `qRegister.m`, `qChecks.m`, `qDailySummary.m`, `qReconcile.m`, `reports/BUILD-REPORT.md`, `docs/SOP-1page.md` |
| L1 | `n8n/tnld-daily-workflow.json`, `n8n/tnld-error-workflow.json`, `n8n/README.md` |
| L6 | `docs/ACCEPTANCE-TESTS.md`, `tests/test_contract.py` |
| yo | `worker/tnld_auto.py` CLI, `worker/tnld_lib/__init__.py`, `docs/INTERFACES.md`, local integration, real replay |

Do not edit files owned by another lane. Read them if already on main, but code against this contract.

## 3. `store.py` (L2)

```python
class Store:
    def __init__(self, db_path: str): ...
    def init_schema(self) -> None            # executes schema.sql (idempotent)
    def known_fingerprints(self, period: str) -> set[str]
    def begin_batch(self, trigger: str, period: str) -> str          # returns batch_id (e.g. YYYYMMDD-HHMMSS-xxxx)
    def finish_batch(self, batch_id: str, status: str, rows_in: int, rows_added: int,
                     backup_paths: list[str], verify_ok: bool, message: str) -> None
    def put_rows(self, batch_id: str, period: str, rows: list[dict], status: str = "pending") -> list[dict]
        # insert or update by source_fingerprint; returns rows enriched with id
    def set_status(self, fingerprint: str, status: str, flags_json: str | None = None, **lineage) -> None
        # lineage keys: summary_row, operation_row, transit_row (ints or None)
    def get_rows(self, period: str | None = None, status: str | None = None) -> list[dict]
    def get_batch(self, batch_id: str) -> dict | None
    def export_csv(self, csv_path: str, period: str | None = None) -> int   # returns row count
```

`schema.sql`: tables `batches`, `daily_rows` at minimum with columns from PLAN 6.2; `daily_rows.source_fingerprint TEXT UNIQUE NOT NULL`; statuses `pending|written|verified|flagged|failed`; store dates as ISO text, numbers as REAL, `flags_json` as JSON text (default `'[]'`). Add indexes on period/status. `period` column on both tables (`YYYY-MM`).

`rollover.py`:

```python
def period_for_date(d: date | str) -> str                  # ISO or date -> "YYYY-MM"
def resolve_period(config: dict, received_date) -> str     # row routing key from S, NOT system date
def split_rows_by_period(rows: list[dict]) -> dict[str, list[dict]]   # by date_s; missing/invalid date -> raise PeriodError
def check_template(template_path: str, period: str) -> dict
    # {"ok": bool, "period": str, "errors": [str,...], "warnings": [str,...]}
def new_month(config: dict, period: str, template_path: str) -> dict
    # validate template; build period entry (delivery/transit/sync paths derived from template/config);
    # returns {"ok":bool,"period":str,"config":dict,"created":[...],"errors":[...]}; pure (caller writes config)
def close_month(config: dict, period: str) -> dict
    # {"ok":bool,"period":str,"archive_dir":str,"files":[{"path","sha256"}],"errors":[]} ; needs Excel COM only to verify, copy via shutil
class PeriodError(ValueError): ...
```

`check_template` for `.xlsx`/`.xls`: with COM or openpyxl check required sheets exist (a sheet starting `SUMMERY`, optional `SUMMERY PTTLAO`), `Operation` V column formulas present, `Transit operation to TNLD` headers row 5/6 present and date rows template rows 7.. present, Calculation automatic. Missing pieces -> ok False with exact messages. Off-Windows raise ExcelUnavailableError.

## 4. `daily.py` (L3)

```python
class StructureError(ValueError): ...          # unknown/missing header or column layout
def norm_product(v) -> str | None             # "regular 91"/"REGULAR91" -> "REGULAR91"; "gasoil"->"Gasoil"; "regular"->"REGULAR"
def to_number(v) -> float | None               # strips whitespace/tabs, comma thousands; None for blank/non-numeric
def to_date(v) -> date | None                  # datetime/date, Excel serial, "21.12.2026", "21/12/2026"
def parse_sheet_name(name: str) -> dict        # {"is_daily": bool, "station": str, "sheet_date": date|None}
    # daily = sheet name (trimmed) starts with "TNLD " and contains a date DD.MM.YYYY and NOT starting with "SUMMERY"
def parse_daily_sheet(name: str, grid: list[list]) -> list[dict]
    # grid = cell values rows 1..N (0-based row index 0 = Excel row 1). Header is row 5 (index 4).
    # Map columns by header text, not fixed letters: No., Truck no., Refinery, Delivery no., Invoice No., Product,
    # Quantity (ltrs), Lrt 30°C (also "Lrt 30C"), Temp.Orig., Den.obs (origin), Loaded date, Received date,
    # Temp. (receive), Den.obs (receive, second occurrence), REMARK, PO, IM4 no., Date. Extra columns (e.g. tank) ignored.
    # Merged/blank group cells: refinery/po/im4/date_s carry forward from the previous row (same daily sheet).
    # Stop at first completely blank row after data starts OR at TOTAL/SUMMY text in col A.
    # Returns TxRow dicts (source_sheet=name, source_row=Excel row number) with source_fingerprint filled.
def read_delivery_rows(delivery_path: str, period: str, summary_existing_invoices: set[str] | None = None) -> dict
    # {"rows": [TxRow...], "sheets": [{"name","date","rows"}], "errors": [str]} ; reads daily sheets from the
    # Delivery workbook; only rows whose date_s (Received/Date col) falls in `period` are returned; other-period
    # rows are reported in errors/warnings, never silently appended to wrong month. Uses openpyxl data_only=True.
def validate_row(row: dict) -> list[dict]      # [{"code","field","value","message"}], codes below

def fingerprint(row: dict) -> str              # same algorithm as section 1
```

Validation codes (all are blocking flags; Owner confirms before write):
- `MISSING_REQUIRED`: blank truck/refinery/delivery_no/invoice_no/product/quantity_l/lrt30_l/den_orig/loaded_date/received_date/date_s/remark.
- `INVALID_PRODUCT`, `INVALID_DATE` (unparseable or date_s != received_date month or outside period).
- `LRT30_QTY_MISMATCH`: `abs(lrt30 - quantity) / quantity > 0.03` (example 71,713 vs 42,000).
- `INVOICE_LENGTH`: invoice not exactly 10 digits (example `880437035` 9 digits).
- `DENSITY_OUTLIER`: origin density outside 0.70..0.90 OR deviates > 0.005 from same-sheet peer median (example 0.8321 vs 0.8231).
- `DUPLICATE_SERIAL`: same No. repeated in one daily sheet.
- `DUPLICATE_INVOICE` / `DUPLICATE_DELIVERY`: repeated within new rows, or invoice already in summary_existing_invoices.
- `TEXT_NUMBER_NORMALISED`: warning only (non-blocking), e.g. `"\t0.8227"`.

`parse_delivery_sheet(name, grid)`? no. Keep above.

## 5. `delivery.py` (L3)

```python
def find_summary_sheet(wb_sheetnames: list[str], prefix: str = "SUMMERY") -> str
    # sheet whose trimmed name starts with prefix; for "SUMMERY" must NOT pick "SUMMERY PTTLAO"; exactly one else error
def append_summary_rows(delivery_path: str, period: str, rows: list[dict], config: dict, backup_path: str | None = None) -> dict
    # Excel COM, .xlsx. Appends rows after last used data row of summary sheet (never overwrite template rows),
    # copying the format of an existing plain data row; values col A..T as PLAN 7.2 (A serial No continuing from last,
    # B loss/gain, C truck, D refinery, E delivery no, F invoice, G product, H qty, I lrt30, J temp orig, K den orig,
    # L loaded date, M received date, N temp recv, O den recv, P remark, Q mark/PO, R im4, S date).
    # G solid fill: REGULAR/REGULAR91 -> FFFF0000 red; Gasoil -> A6A6A6 grey (RGB(255,0,0)/(166,166,166) in COM).
    # Merge D/Q/R/S per contiguous same-value group within the new block AND with the immediately preceding row when
    # same value (do not merge across different values); unmerge stale blank template merges that the new rows occupy;
    # restore blank template merges below. Save through Excel. Automatic calculation kept.
    # Returns {"ok":bool,"sheet":name,"first_row":int,"last_row":int,"rows_added":int,"row_map":[{"fingerprint","summary_row"}],
    #          "warnings":[...],"errors":[...]}
def preview_summary_rows(summary_path_or_grid...)  # not required
```

Excel is touched ONLY through `excel.py` helpers if available on main; otherwise write minimal private COM helper inside `delivery.py` with the same guards. Never write the disk file behind an open Excel workbook.

## 6. `excel.py` (L4)

```python
class ExcelUnavailableError(RuntimeError): ...
class WorkbookLockedError(RuntimeError): ...      # open in Excel with unsaved edits / locked
def sha256_file(path: str) -> str
def backup_file(src: str, backup_dir: str) -> dict        # {"src","dst","sha256"}; copy2; verify hash equal
def sync_copy(src: str, dst: str, backup_dir: str) -> dict # backup old dst (if exists) then copy src -> dst, verify sha256 equal
def is_open_in_excel(path: str) -> bool                   # best effort (lock file / COM workbooks); False if unknown
def excel_usable() -> bool
@contextmanager
def excel_app(visible: bool = False): ...               # DispatchEx("Excel.Application"), DisplayAlerts=False, ScreenUpdating False, closes Quit
def open_saved_workbook(app, path: str, read_only: bool = False): ...
    # If path is open in a running Excel: use that workbook only when Saved == True; if unsaved edits -> raise WorkbookLockedError
    # (never overwrite the disk file behind an open workbook). Else open from disk. Caller saves and closes if it opened it.
def ensure_automatic_calculation(app) -> None            # xlCalculationAutomatic = -4105
```

## 7. `transit.py` (L4)

```python
def append_operation_and_transit(transit_path: str, period: str, rows: list[dict], config: dict, backup_dir: str) -> dict
    # 1) Operation sheet: append to prepared rows after last used data row before Summary. Inputs per PLAN 7.2:
    #    A truck, B product display ("REGULAR91" or "Gasoil" exactly as existing rows; fill B red RGB(255,0,0) for Regular,
    #    grey RGB(166,166,166) for Gasoil), C quantity_l, D lrt30_l, F temp_orig, G den_orig, L loss/gain, N temp_recv,
    #    O den_recv, H..K = "OK" as existing rows. NEVER type into computed columns E,M,P,Q,R,S,T,U,V,W,X; keep existing
    #    formulas incl. V nested IF, set Calculation Automatic (-4105), CalculateFull, read computed A..X.
    #    (loss/gain input L is supplied by Owner/daily; it is the loss/gain column "loss/again" in daily/SUMMERY col B.)
    # 2) Sheet "Transit operation to TNLD": append rows after last data row: cols B..Y = computed Operation A..X
    #    (1..24 -> 2..25); A = date shown as in SUMMERY S top-left value; Z = canonical supply point mapping
    #    {"Thailoil":"Thai Oil","PTTGC":"PTTGC","IRPC":"IRPC","Thai Oil":"Thai Oil"} (config supply_map, unknown -> error).
    #    Row height 27pt; copy style from last existing data row. Merges: A one merge per date group (only new rows;
    #    extend an existing last date merge only if contiguous new rows share the same resolved date? NO - keep old
    #    merges untouched, new A block per date within new rows); Z one merge per contiguous same-supply run inside
    #    that date only, never across date boundary. Borders: medium box per date block A..Z, medium left/right edges,
    #    thin inner grid B..Y, thin horizontal separator between different Z runs in same date.
    # 3) Never touch PTT-LAO/other sheets or old rows. Save through Excel COM.
    # Returns {"ok":bool,"operation_first":int,"operation_last":int,"transit_first":int,"transit_last":int,
    #          "row_map":[{"fingerprint","operation_row","transit_row"}],"values":[{"operation_row","a".."x"}],
    #          "errors":[...],"warnings":[...]}
```

## 8. `verify.py` (L4)

```python
def verify_after_write(delivery_path: str, transit_path: str, period: str, expected_rows: int,
                       row_map: list[dict], pre_hashes: dict | None = None) -> dict
    # Reopen saved files read-only via a fresh hidden Excel instance. Checks list with names:
    #   delivery_rows_added, operation_rows_complete, operation_v_formulas_intact, calculation_automatic,
    #   transit_values_match_operation, transit_layout (27pt rows, date merges, supply merges inside date, borders),
    #   old_rows_unchanged (compare against backup hashes/values when provided), pttlao_untouched, sync_copies_sha256.
    # Returns {"ok": bool, "checks":[{"name","ok","detail"}], "errors":[str], "hashes":{path:sha256}}
def verify_static(...) helpers as needed.
```

`verify_after_write` may accept optional `sync_copies: list[str] | None = None`. If a check cannot run, mark ok False with detail "unverified" (never fake pass).

## 9. CLI JSON contract (`worker/tnld_auto.py`, wired by yo)

Every command supports `--json` and prints ONE JSON object:
- `status`: `{"ok":true,"command":"status","period":"YYYY-MM","delivery_exists":bool,"transit_exists":bool,"rows_total":int,"rows_pending":int}`
- `precheck`: `{"ok":bool,"command":"precheck","status":"ok|no_new|flag|locked|error","period":"YYYY-MM","rows_new":int,"rows_known":int,"flags":[...],"message":"..."}`
- `run`: `{"ok":bool,"command":"run","status":"ok|no_new|flag|locked|error","batch_id":"...","rows_in":int,"rows_added":int,"flags":[...],"backup_paths":[...],"verify_ok":bool,"message":"..."}`
- `verify`: `{"ok":bool,"command":"verify","checks":[...],"errors":[...]}`
- `export`: `{"ok":bool,"command":"export","csv":path,"rows":int}`
- `new-month --period YYYY-MM --template path`: `{"ok":bool,"command":"new-month","period":"...","created":[...],"errors":[...]}`
- `close-month --period YYYY-MM`: `{"ok":bool,"command":"close-month","period":"...","archive_dir":"...","files":[...],"errors":[...]}`
`ok=false` processes exit code 1 (still print JSON). Flags always include `source_sheet`, `source_row`, `code`, `field`, `value`, `message`.

## 10. n8n (L1)

`n8n/tnld-daily-workflow.json`: importable n8n workflow (nodes + connections + settings) named `TNLD Daily Auto`:
Schedule Trigger 17:40 daily (timezone Asia/Vientiane) + catch-up note; Manual Trigger; Webhook POST `/webhook/tnld-run` with header token check in an IF node (token from env `TNLD_WEBHOOK_TOKEN`, never hardcoded); Execute Command `python "{{$env.TNLD_AUTO_DIR}}/worker/tnld_auto.py" precheck --json`; Switch/IF on parsed status ok/no_new/flag/locked; Execute Command `run --json` on ok; Execute Command `verify --json`; Notify nodes (log append via Execute Command or Code node; Telegram optional disabled/placeholder); branches for flag/locked/error producing clear messages. Set `onError: continueErrorOutput`/retryOnFail where useful. Error workflow `tnld-error-workflow.json` with Error Trigger -> log -> notify. `n8n/README.md`: install/import steps, env vars (`TNLD_AUTO_DIR`, `TNLD_WEBHOOK_TOKEN`, `TNLD_TELEGRAM_BOT_TOKEN` optional, `TNLD_TELEGRAM_CHAT_ID` optional), curl test including token. No real secrets.

## 11. Power Query (L5)

M scripts under `reports/queries/` written as standalone query bodies (start with `let ... in`). Use parameters `Period` and `RootPath` (documented constants at top; user can replace with Excel named ranges). `qRegister`: `Csv.Document(File.Contents(RootPath & "data\register.csv"),[Delimiter=",",Encoding=65001])` typed columns. `qDailyPreview`: read Delivery workbook from config path in `BUILD-REPORT.md` (Folder.Files / Excel.Workbook), filter sheets whose trimmed name starts with `TNLD ` and not `SUMMERY`, promote row 5 headers (skip first 4 rows), fill down Refinery/PO/IM4/Date/S, add period filter on Date. `qChecks`: flags for blank required, duplicates invoice/delivery, Lrt30 vs Quantity ratio >3%, invoice length !=10, density outlier; reads qDailyPreview/qRegister. `qRegister` etc. `qDailySummary`: group by date/refinery/product count trucks, sum Quantity, Lrt30, loss/gain, flags. `qReconcile`: Daily vs Ledger vs Summary row counts and totals. `BUILD-REPORT.md`: exact steps for yo to create `reports/TNLD_Auto_Report.xlsx` via Excel COM/Power Query (add queries, load to worksheets DailyPreview/Register/Checks/DailySummary/Reconcile as Excel tables, Refresh on Open), plus expected results on 21–23.12 data (19 rows, flags 71,713; 9-digit invoice; duplicate invoices). `docs/SOP-1page.md`: one-page Lao/English operator SOP for Owner after go-live (fill daily sheet -> Save -> 17:40 automatic or manual webhook -> handle alert), no secrets.

## 12. Acceptance (L6)

`docs/ACCEPTANCE-TESTS.md`: T1–T11 from PLAN section 11 mapped to concrete checks, expected workbook rows (Delivery 146–164, Operation 149–167, Transit 148–166), pre-edit backups names, rollback expectations, and what must be verified on the Owner PC vs cloud. `tests/test_contract.py`: pytest (or unittest) contract tests that assert the JSON keys/flag codes/schema in this document and import modules when present (skip with clear reason if module not yet merged). Read-only lane: never edits other lanes' files. Report any contradiction you find in docs/PLAN.md vs this contract in the PR body.
