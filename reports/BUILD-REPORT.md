# Build `TNLD_Auto_Report.xlsx` with Excel 2021 Power Query

This guide is for **yo** on the Owner PC. It builds `reports/TNLD_Auto_Report.xlsx` as a read-only report layer. It does not edit the Delivery or Transit workbooks.

## 1. Create the report workbook

1. Open Excel 2021 on the Owner PC.
2. Create a blank workbook and save it as `TNLD_Auto_Report.xlsx` in the report folder under the configured `RootPath`.
3. In a worksheet named `Config`, create two named single cells. Do not convert them to Excel tables. The M scripts read the named-cell value through `[Column1]`:
   - `Period`: format the cell as **Text before entering the value**, then enter `2026-12` for the first build. Excel can coerce `2026-12` into a date and `Text.From` would then produce a localized date.
   - `RootPath`: the full path to the `Shared\TNLD-Automation\` folder, with or without the final backslash.
4. Select the `Period` cell, use **Formulas > Define Name**, and set the name to `Period`. Confirm the cell's number format is **Text**.
5. Select the `RootPath` cell, use **Formulas > Define Name**, and set the name to `RootPath`.
6. Confirm that `RootPath\config.json` exists and that its `periods` object contains an entry for the selected period. The entry's `delivery` value is the Delivery `.xlsx` path.

The query bodies read the named cells through `Excel.CurrentWorkbook(){[Name="Period"]}` and `Excel.CurrentWorkbook(){[Name="RootPath"]}`. Keep those names unchanged.

## 2. Add the five queries

For each query, use **Data > Get Data > From Other Sources > Blank Query**, open **Advanced Editor**, paste the matching file from `reports/queries/`, and select **Done**. Query names must match these names exactly:

| Query | Source and purpose | Output columns |
|---|---|---|
| `qRegister` | UTF-8 `data\register.csv`, typed ledger rows filtered to `Period` | `batch_id`, `run_at`, `source_workbook`, `source_sheet`, `source_row`, `source_fingerprint`, `truck`, `refinery`, `delivery_no`, `invoice_no`, `product`, `quantity_l`, `lrt30_l`, `temp_orig`, `den_orig`, `loaded_date`, `received_date`, `temp_recv`, `den_recv`, `remark`, `po`, `im4`, `date_s`, `status`, `flags_json`, `summary_row`, `operation_row`, `transit_row`, `period` |
| `qDailyPreview` | Delivery workbook configured for `Period`; daily sheets only | `period`, `source_sheet`, `source_row`, `truck`, `refinery`, `delivery_no`, `invoice_no`, `product`, `quantity_l`, `lrt30_l`, `temp_orig`, `den_orig`, `loaded_date`, `received_date`, `temp_recv`, `den_recv`, `remark`, `po`, `im4`, `date_s`, `date_error` |
| `qChecks` | Checks `qDailyPreview` and `qRegister` | `CheckCode`, `Severity`, `Sheet`, `Row`, `Truck`, `Invoice`, `Delivery`, `Value`, `Message` |
| `qDailySummary` | Groups the daily preview | `Date`, `Refinery`, `Product`, `TruckCount`, `RowCount`, `QuantityL`, `Lrt30L`, `LossGainL`, `FlagCount` |
| `qReconcile` | Compares daily preview, ledger, and summary by date | `Date`, `DailyRowCount`, `LedgerRowCount`, `SummaryRowCount`, `DailyQuantityL`, `LedgerQuantityL`, `SummaryQuantityL`, `DailyLedgerRowDiff`, `DailyLedgerQuantityDiffL`, `DailySummaryRowDiff`, `DailySummaryQuantityDiffL`, `Status` |

`qDailyPreview` skips the first four rows of each selected sheet, promotes row 5 to headers, maps headers by name, ignores an extra tank column, and fills down merged `Refinery`, `PO`, `IM4 no.`, and `Date` values. It keeps sheets whose trimmed name starts with `TNLD ` and excludes names starting with `SUMMERY`.

When adding the queries, select **Close & Load To... > Only Create Connection** first. This avoids loading intermediate objects to unintended sheets.

## 3. Load the report tables

Use **Data > Queries & Connections**, right-click each query, and select **Load To... > Table > New worksheet**. Rename the worksheets and Excel tables as follows:

| Query | Worksheet | Excel table name |
|---|---|---|
| `qRegister` | `Register` | `tblRegister` |
| `qChecks` | `Checks` | `tblChecks` |
| `qDailySummary` | `DailySummary` | `tblDailySummary` |
| `qReconcile` | `Reconcile` | `tblReconcile` |
| `qDailyPreview` | `DailyPreview` | `tblDailyPreview` |

Keep the `Config` worksheet in the workbook. It is a parameter sheet, not a report output.

## 4. Set refresh behaviour

1. Open **Data > Queries & Connections**.
2. For each loaded query, open **Properties**.
3. Select **Refresh data when opening the file**.
4. Leave **Enable background refresh** off if the Owner needs the workbook to finish refreshing before inspecting flags.
5. Save the workbook.
6. Test **Data > Refresh All**. Confirm that the five output tables refresh without editing the source workbooks.

No macro is required. Power Query reads the CSV and workbook files. The Worker and n8n layers remain responsible for writing the official workbooks.

## 5. Change the report to `2027-01`

1. Confirm that yo has created and validated the `2027-01` entry in `config.json`.
2. On the `Config` worksheet, replace the `Period` value with `2027-01`.
3. Do not edit any query body and do not change `RootPath`.
4. Save the report workbook and select **Data > Refresh All**.
5. Check `Reconcile[Status]` and `Checks[Severity]` before using the report.
6. If the new-month template or config entry is missing, stop and call yo. Do not point the report at the previous period's workbook.

## 6. Expected results for the 21–23 December 2026 replay

With the approved replay files and `Period = 2026-12`, `qDailyPreview` is expected to contain **19 rows**. The ledger and summary should reconcile to the same 19-row period after the Worker has exported `register.csv`.

`qChecks` must surface the known data-quality examples instead of silently changing them:

- A `LRT30_QTY_MISMATCH` for **71,713** versus **42,000**.
- An `INVOICE_LENGTH` check for invoice **880437035**, which has 9 digits.
- A `DUPLICATE_INVOICE` for the repeated invoice.
- A `DUPLICATE_DELIVERY` where the repeated delivery number is present.
- A density outlier when the source row is more than `0.005` from same-sheet peers or outside `0.70`–`0.90`.

The exact counts can change after yo corrects source rows. A changed count is a review result, not a reason to alter the query rules.

## 7. What remains unverified in the cloud

Power Query M is not executable in this cloud environment because it requires Excel 2021's Power Query engine, local file paths, the Owner PC's `config.json`, the Delivery workbook, and the generated `register.csv`. The workbook build and `Refresh All` run therefore remain to be performed locally by yo.

Static checks completed in this repository are source review, contract alignment against `docs/PLAN.md` and `docs/INTERFACES.md`, M-body structure review, and checks that the seven requested files are the only files changed. These checks do not claim that Excel refresh, COM writes, workbook formatting, or the 19-row replay passed in the cloud.
