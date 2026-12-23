let
    // Replace these two expressions with Excel named cells/parameters if not already named.
    Period = Text.From(Excel.CurrentWorkbook(){[Name="Period"]}[Content]{0}[Column1]),
    RootPathRaw = Text.From(Excel.CurrentWorkbook(){[Name="RootPath"]}[Content]{0}[Column1]),
    RootPath = if Text.EndsWith(RootPathRaw, "\") then RootPathRaw else RootPathRaw & "\",
    RequiredColumns = {
        "batch_id", "run_at", "source_workbook", "source_sheet", "source_row",
        "source_fingerprint", "truck", "refinery", "delivery_no", "invoice_no", "product",
        "quantity_l", "lrt30_l", "temp_orig", "den_orig", "loaded_date", "received_date",
        "temp_recv", "den_recv", "remark", "po", "im4", "date_s", "status", "flags_json",
        "summary_row", "operation_row", "transit_row", "period"
    },
    Source = Csv.Document(
        File.Contents(RootPath & "data\register.csv"),
        [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
    Existing = Table.ColumnNames(Promoted),
    WithAllColumns = List.Accumulate(
        List.Difference(RequiredColumns, Existing),
        Promoted,
        (state, column) => Table.AddColumn(state, column, each null)
    ),
    Selected = Table.SelectColumns(WithAllColumns, RequiredColumns, MissingField.UseNull),
    WithRunAt = Table.TransformColumns(
        Selected,
        {{"run_at", each try DateTimeZone.RemoveZone(DateTimeZone.From(_)) otherwise try DateTime.From(_) otherwise null, type datetime}}
    ),
    Typed = Table.TransformColumnTypes(
        WithRunAt,
        {
            {"batch_id", type text}, {"run_at", type datetime}, {"source_workbook", type text},
            {"source_sheet", type text}, {"source_row", Int64.Type}, {"source_fingerprint", type text},
            {"truck", type text}, {"refinery", type text}, {"delivery_no", type text},
            {"invoice_no", type text}, {"product", type text}, {"quantity_l", type number},
            {"lrt30_l", type number}, {"temp_orig", type number}, {"den_orig", type number},
            {"loaded_date", type date}, {"received_date", type date}, {"temp_recv", type number},
            {"den_recv", type number}, {"remark", type text}, {"po", type text}, {"im4", type text},
            {"date_s", type date}, {"status", type text}, {"flags_json", type text},
            {"summary_row", Int64.Type}, {"operation_row", Int64.Type}, {"transit_row", Int64.Type},
            {"period", type text}
        },
        "en-US"
    ),
    WithPeriod = if List.Contains(Table.ColumnNames(Typed), "period") then Typed else Table.AddColumn(Typed, "period", each null, type text),
    PeriodValues = List.Transform(Table.Column(WithPeriod, "period"), each if _ = null then "" else Text.Trim(Text.From(_))),
    PeriodIsBlank = List.Count(List.Select(PeriodValues, each _ <> "")) = 0,
    PeriodFiltered = if Period = "All" or PeriodIsBlank then WithPeriod else Table.SelectRows(WithPeriod, each Text.Trim(Text.From([period])) = Period)
in
    PeriodFiltered
