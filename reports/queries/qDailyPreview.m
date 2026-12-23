let
    Period = Text.From(Excel.CurrentWorkbook(){[Name="Period"]}[Content]{0}[Column1]),
    RootPathRaw = Text.From(Excel.CurrentWorkbook(){[Name="RootPath"]}[Content]{0}[Column1]),
    RootPath = if Text.EndsWith(RootPathRaw, "\") then RootPathRaw else RootPathRaw & "\",
    Config = Json.Document(File.Contents(RootPath & "config.json")),
    PeriodConfig = try Record.Field(Config[periods], Period) otherwise error "No config entry exists for Period " & Period,
    DeliveryPathRaw = Text.From(PeriodConfig[delivery]),
    DeliveryPath = Text.Replace(DeliveryPathRaw, "/", "\"),
    Workbook = Excel.Workbook(File.Contents(DeliveryPath), null, true),
    SheetRows = Table.SelectRows(
        Workbook,
        each [Kind] = "Sheet"
            and Text.StartsWith(Text.Trim(Text.From([Item])), "TNLD ", Comparer.OrdinalIgnoreCase)
            and not Text.StartsWith(Text.Trim(Text.From([Item])), "SUMMERY", Comparer.OrdinalIgnoreCase)
    ),
    CanonicalHeaders = {
        "No.", "Truck no.", "Refinery", "Delivery no.", "Invoice No.", "Product",
        "Quantity (ltrs)", "Lrt 30°C", "Temp.Orig.", "Den.obs (origin)", "Loaded date",
        "Received date", "Temp. (receive)", "Den.obs (receive)", "REMARK", "PO", "IM4 no.", "Date"
    },
    HeaderKey = (value as any) as text =>
        let
            s = Text.Lower(Text.Trim(Text.From(value))),
            k = Text.Replace(Text.Replace(Text.Replace(Text.Replace(Text.Replace(s, "°", ""), ".", ""), " ", ""), "(", ""), ")", "")
        in k,
    HeaderAliases = [
        no = "No.",
        truckno = "Truck no.", truck = "Truck no.",
        refinery = "Refinery",
        deliveryno = "Delivery no.", deliverynumber = "Delivery no.",
        invoiceno = "Invoice No.", invoicenumber = "Invoice No.",
        product = "Product",
        quantityltrs = "Quantity (ltrs)", quantity = "Quantity (ltrs)",
        lrt30c = "Lrt 30°C", lrt30 = "Lrt 30°C", lrt30l = "Lrt 30°C",
        temporig = "Temp.Orig.", temperatureorig = "Temp.Orig.",
        denobsorigin = "Den.obs (origin)", denorigin = "Den.obs (origin)",
        loadeddate = "Loaded date", receiveddate = "Received date",
        tempreceive = "Temp. (receive)", temprecv = "Temp. (receive)",
        denobsreceive = "Den.obs (receive)", denreceive = "Den.obs (receive)", denrecv = "Den.obs (receive)",
        remark = "REMARK", po = "PO", im4no = "IM4 no.", im4 = "IM4 no.", date = "Date", dates = "Date"
    ],
    ParseDate = (value as any) as nullable date =>
        let
            raw = if value = null then null else Text.Trim(Text.From(value)),
            parsed = if value = null or raw = "" then null else try Date.From(value) otherwise null,
            rawSlash = if raw = null then null else Text.Replace(raw, ".", "/"),
            parsedText = if parsed <> null or raw = "" then parsed else try Date.FromText(raw, "en-GB") otherwise try Date.FromText(rawSlash, "en-GB") otherwise null
        in parsedText,
    IsBlank = (value as any) as logical => value = null or Text.Trim(Text.From(value)) = "",
    ParseNumber = (value as any) as nullable number =>
        let
            raw = if value = null then null else Text.Trim(Text.Replace(Text.From(value), ",", "")),
            result = if raw = null or raw = "" then null else try Number.FromText(raw, "en-US") otherwise null
        in result,
    ReadSheet = (sheetName as text, sheetData as table) as table =>
        let
            DataRowsRaw = Table.Skip(sheetData, 4),
            FirstColumn = Table.ColumnNames(DataRowsRaw){0},
            DataRecords = Table.ToRecords(DataRowsRaw),
            IsBoundary = (row as record) as logical =>
                let
                    values = Record.FieldValues(row),
                    firstValue = Record.FieldOrDefault(row, FirstColumn, null),
                    firstText = if IsBlank(firstValue) then "" else Text.Upper(Text.Trim(Text.From(firstValue))),
                    blankRow = List.AllTrue(List.Transform(values, each IsBlank(_))),
                    footerRow = List.Contains({"TOTAL", "SUMMY"}, firstText)
                in blankRow or footerRow,
            BoundaryPosition = List.PositionOf(List.Transform(DataRecords, each IsBoundary(_)), true),
            DataRowCount = if BoundaryPosition < 0 then Table.RowCount(DataRowsRaw) else BoundaryPosition,
            DataRows = Table.FirstN(DataRowsRaw, DataRowCount),
            Headers = Table.PromoteHeaders(DataRows, [PromoteAllScalars = true]),
            OriginalNames = Table.ColumnNames(Headers),
            MappedNames = List.Transform(OriginalNames, each Record.FieldOrDefault(HeaderAliases, HeaderKey(_), _)),
            Renamed = Table.RenameColumns(Headers, List.Zip({OriginalNames, MappedNames}), MissingField.Ignore),
            WithRequired = List.Accumulate(
                List.Difference(CanonicalHeaders, Table.ColumnNames(Renamed)),
                Renamed,
                (state, column) => Table.AddColumn(state, column, each null)
            ),
            Selected = Table.SelectColumns(WithRequired, CanonicalHeaders, MissingField.UseNull),
            Filled = Table.FillDown(Selected, {"Refinery", "PO", "IM4 no.", "Date"}),
            WithSheet = Table.AddColumn(Filled, "source_sheet", each sheetName, type text),
            WithRow = Table.AddIndexColumn(WithSheet, "source_row", 6, 1, Int64.Type),
            WithPeriod = Table.AddColumn(WithRow, "period", each Period, type text),
            WithDate = Table.AddColumn(WithPeriod, "date_s", each ParseDate([Date]), type date),
            WithReceived = Table.AddColumn(WithDate, "received_date", each ParseDate([Received date]), type date),
            WithLoaded = Table.AddColumn(WithReceived, "loaded_date", each ParseDate([Loaded date]), type date),
            WithQty = Table.AddColumn(WithLoaded, "quantity_l", each ParseNumber([#"Quantity (ltrs)"]), type number),
            WithLrt = Table.AddColumn(WithQty, "lrt30_l", each ParseNumber([#"Lrt 30°C"]), type number),
            WithTempOrig = Table.AddColumn(WithLrt, "temp_orig", each ParseNumber([#"Temp.Orig."]), type number),
            WithDenOrig = Table.AddColumn(WithTempOrig, "den_orig", each ParseNumber([#"Den.obs (origin)"]), type number),
            WithTempRecv = Table.AddColumn(WithDenOrig, "temp_recv", each ParseNumber([#"Temp. (receive)"]), type number),
            WithDenRecv = Table.AddColumn(WithTempRecv, "den_recv", each ParseNumber([#"Den.obs (receive)"]), type number),
            WithTruck = Table.AddColumn(WithDenRecv, "truck", each if [#"Truck no."] = null then null else Text.Trim(Text.From([#"Truck no."])), type text),
            WithRefinery = Table.AddColumn(WithTruck, "refinery", each if [Refinery] = null then null else Text.Trim(Text.From([Refinery])), type text),
            WithDelivery = Table.AddColumn(WithRefinery, "delivery_no", each if [#"Delivery no."] = null then null else Text.Trim(Text.From([#"Delivery no."])), type text),
            WithInvoice = Table.AddColumn(WithDelivery, "invoice_no", each if [#"Invoice No."] = null then null else Text.Trim(Text.From([#"Invoice No."])), type text),
            WithProduct = Table.AddColumn(WithInvoice, "product", each if [Product] = null then null else Text.Trim(Text.From([Product])), type text),
            WithRemark = Table.AddColumn(WithProduct, "remark", each if [REMARK] = null then null else Text.Trim(Text.From([REMARK])), type text),
            WithPO = Table.AddColumn(WithRemark, "po", each if [PO] = null then null else Text.Trim(Text.From([PO])), type text),
            WithIM4 = Table.AddColumn(WithPO, "im4", each if [#"IM4 no."] = null then null else Text.Trim(Text.From([#"IM4 no."])), type text),
            DataOnly = Table.SelectRows(WithIM4, each not (IsBlank([truck]) and IsBlank([delivery_no]) and IsBlank([invoice_no]) and IsBlank([quantity_l]) and IsBlank([lrt30_l]))),
            WithDateError = Table.AddColumn(DataOnly, "date_error", each if [date_s] = null then "INVALID_DATE" else null, type text),
            Output = Table.SelectColumns(
                WithDateError,
                {"period", "source_sheet", "source_row", "truck", "refinery", "delivery_no", "invoice_no", "product", "quantity_l", "lrt30_l", "temp_orig", "den_orig", "loaded_date", "received_date", "temp_recv", "den_recv", "remark", "po", "im4", "date_s", "date_error"},
                MissingField.UseNull
            )
        in Output,
    PerSheet = List.Transform(Table.ToRecords(SheetRows), each ReadSheet(Text.From([Item]), [Data])),
    Combined = if List.Count(PerSheet) = 0 then #table({"period", "source_sheet", "source_row", "truck", "refinery", "delivery_no", "invoice_no", "product", "quantity_l", "lrt30_l", "temp_orig", "den_orig", "loaded_date", "received_date", "temp_recv", "den_recv", "remark", "po", "im4", "date_s", "date_error"}, {}) else Table.Combine(PerSheet),
    PeriodFiltered = if Period = "All" then Combined else Table.SelectRows(Combined, each [date_s] = null or Date.ToText([date_s], "yyyy-MM") = Period),
    Typed = Table.TransformColumnTypes(PeriodFiltered, {{"source_row", Int64.Type}, {"quantity_l", type number}, {"lrt30_l", type number}, {"temp_orig", type number}, {"den_orig", type number}, {"temp_recv", type number}, {"den_recv", type number}, {"loaded_date", type date}, {"received_date", type date}, {"date_s", type date}})
in
    Typed
