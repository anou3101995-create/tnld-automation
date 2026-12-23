let
    Period = Text.From(Excel.CurrentWorkbook(){[Name="Period"]}[Content]{0}[Column1]),
    Preview = qDailyPreview,
    Checks = qChecks,
    AddLossGain = Table.AddColumn(
        Preview,
        "loss_gain_l",
        each if [lrt30_l] = null or [quantity_l] = null then null else [lrt30_l] - [quantity_l],
        type number
    ),
    Grouped = Table.Group(
        AddLossGain,
        {"date_s", "refinery", "product"},
        {
            {"TruckCount", each List.Count(List.Distinct(List.RemoveNulls([truck]))), Int64.Type},
            {"RowCount", each Table.RowCount(_), Int64.Type},
            {"QuantityL", each List.Sum(List.RemoveNulls([quantity_l])), type number},
            {"Lrt30L", each List.Sum(List.RemoveNulls([lrt30_l])), type number},
            {"LossGainL", each List.Sum(List.RemoveNulls([loss_gain_l])), type number},
            {"SourceRows", each Table.ToRecords(Table.SelectColumns(_, {"source_sheet", "source_row"})), type list}
        }
    ),
    AddFlagCount = Table.AddColumn(
        Grouped,
        "FlagCount",
        each
            let
                refs = [SourceRows],
                count = List.Sum(List.Transform(refs, (r) => Table.RowCount(Table.SelectRows(Checks, each [Sheet] = r[source_sheet] and [Row] = r[source_row]))))
            in count,
        Int64.Type
    ),
    RemovedHelper = Table.RemoveColumns(AddFlagCount, {"SourceRows"}),
    Renamed = Table.RenameColumns(RemovedHelper, {{"date_s", "Date"}, {"refinery", "Refinery"}, {"product", "Product"}}),
    Typed = Table.TransformColumnTypes(Renamed, {{"Date", type date}, {"Refinery", type text}, {"Product", type text}, {"TruckCount", Int64.Type}, {"RowCount", Int64.Type}, {"QuantityL", type number}, {"Lrt30L", type number}, {"LossGainL", type number}, {"FlagCount", Int64.Type}})
in
    Typed
