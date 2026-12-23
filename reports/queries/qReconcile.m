let
    Period = Text.From(Excel.CurrentWorkbook(){[Name="Period"]}[Content]{0}[Column1]),
    Daily = qDailyPreview,
    Ledger = qRegister,
    Summary = qDailySummary,
    DailyGrouped = Table.Group(Daily, {"date_s"}, {{"DailyRowCount", Table.RowCount, Int64.Type}, {"DailyQuantityL", each List.Sum(List.RemoveNulls([quantity_l])), type number}}),
    DailyNamed = Table.RenameColumns(DailyGrouped, {{"date_s", "Date"}}),
    LedgerGrouped = Table.Group(Ledger, {"date_s"}, {{"LedgerRowCount", Table.RowCount, Int64.Type}, {"LedgerQuantityL", each List.Sum(List.RemoveNulls([quantity_l])), type number}}),
    LedgerNamed = Table.RenameColumns(LedgerGrouped, {{"date_s", "Date"}}),
    SummaryGrouped = Table.Group(Summary, {"Date"}, {{"SummaryRowCount", each List.Sum([TruckCount]), Int64.Type}, {"SummaryQuantityL", each List.Sum(List.RemoveNulls([QuantityL])), type number}}),
    JoinLedger = Table.NestedJoin(DailyNamed, {"Date"}, LedgerNamed, {"Date"}, "Ledger", JoinKind.FullOuter),
    ExpandLedger = Table.ExpandTableColumn(JoinLedger, "Ledger", {"Date", "LedgerRowCount", "LedgerQuantityL"}, {"LedgerDate", "LedgerRowCount", "LedgerQuantityL"}),
    WithDate1 = Table.AddColumn(ExpandLedger, "ReconcileDate", each if [Date] <> null then [Date] else [LedgerDate], type date),
    JoinSummary = Table.NestedJoin(WithDate1, {"ReconcileDate"}, SummaryGrouped, {"Date"}, "Summary", JoinKind.FullOuter),
    ExpandSummary = Table.ExpandTableColumn(JoinSummary, "Summary", {"Date", "SummaryRowCount", "SummaryQuantityL"}, {"SummaryDate", "SummaryRowCount", "SummaryQuantityL"}),
    WithDate2 = Table.AddColumn(ExpandSummary, "DateFinal", each if [ReconcileDate] <> null then [ReconcileDate] else [SummaryDate], type date),
    Defaults = Table.TransformColumns(
        WithDate2,
        {
            {"DailyRowCount", each if _ = null then 0 else _, Int64.Type},
            {"LedgerRowCount", each if _ = null then 0 else _, Int64.Type},
            {"SummaryRowCount", each if _ = null then 0 else _, Int64.Type},
            {"DailyQuantityL", each if _ = null then 0 else _, type number},
            {"LedgerQuantityL", each if _ = null then 0 else _, type number},
            {"SummaryQuantityL", each if _ = null then 0 else _, type number}
        }
    ),
    WithDailyLedgerRowDiff = Table.AddColumn(Defaults, "DailyLedgerRowDiff", each [DailyRowCount] - [LedgerRowCount], Int64.Type),
    WithDailyLedgerQtyDiff = Table.AddColumn(WithDailyLedgerRowDiff, "DailyLedgerQuantityDiffL", each [DailyQuantityL] - [LedgerQuantityL], type number),
    WithDailySummaryRowDiff = Table.AddColumn(WithDailyLedgerQtyDiff, "DailySummaryRowDiff", each [DailyRowCount] - [SummaryRowCount], Int64.Type),
    WithDailySummaryQtyDiff = Table.AddColumn(WithDailySummaryRowDiff, "DailySummaryQuantityDiffL", each [DailyQuantityL] - [SummaryQuantityL], type number),
    WithStatus = Table.AddColumn(
        WithDailySummaryQtyDiff,
        "Status",
        each if [DailyLedgerRowDiff] = 0 and Number.Abs([DailyLedgerQuantityDiffL]) < 0.01 and [DailySummaryRowDiff] = 0 and Number.Abs([DailySummaryQuantityDiffL]) < 0.01 then "OK" else "DIFF",
        type text
    ),
    Selected = Table.SelectColumns(WithStatus, {"DateFinal", "DailyRowCount", "LedgerRowCount", "SummaryRowCount", "DailyQuantityL", "LedgerQuantityL", "SummaryQuantityL", "DailyLedgerRowDiff", "DailyLedgerQuantityDiffL", "DailySummaryRowDiff", "DailySummaryQuantityDiffL", "Status"}),
    Renamed = Table.RenameColumns(Selected, {{"DateFinal", "Date"}}),
    PeriodFiltered = if Period = "All" then Table.SelectRows(Renamed, each [Date] <> null) else Table.SelectRows(Renamed, each [Date] <> null and Date.ToText([Date], "yyyy-MM") = Period),
    Typed = Table.TransformColumnTypes(PeriodFiltered, {{"Date", type date}, {"DailyRowCount", Int64.Type}, {"LedgerRowCount", Int64.Type}, {"SummaryRowCount", Int64.Type}, {"DailyQuantityL", type number}, {"LedgerQuantityL", type number}, {"SummaryQuantityL", type number}, {"DailyLedgerRowDiff", Int64.Type}, {"DailyLedgerQuantityDiffL", type number}, {"DailySummaryRowDiff", Int64.Type}, {"DailySummaryQuantityDiffL", type number}, {"Status", type text}})
in
    Typed
