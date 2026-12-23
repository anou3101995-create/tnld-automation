let
    Period = Text.From(Excel.CurrentWorkbook(){[Name="Period"]}[Content]{0}[Column1]),
    Preview = qDailyPreview,
    Ledger = qRegister,
    PreviewForChecks = Table.AddColumn(Preview, "CheckSource", each "DailyPreview", type text),
    LedgerForChecks = Table.AddColumn(Ledger, "CheckSource", each "Register", type text),
    AllRows = Table.Combine({PreviewForChecks, LedgerForChecks}),
    RequiredFields = {"truck", "refinery", "delivery_no", "invoice_no", "product", "quantity_l", "lrt30_l", "den_orig", "loaded_date", "received_date", "date_s", "remark"},
    AsText = (value as any) as text => if value = null then "" else Text.Trim(Text.From(value)),
    IsBlank = (value as any) as logical => value = null or AsText(value) = "",
    ValueText = (value as any) as nullable text => if value = null then null else Text.From(value),
    MakeCheck = (row as record, code as text, severity as text, value as any, message as text) as record => [
        CheckCode = code,
        Severity = severity,
        Sheet = ValueText(Record.FieldOrDefault(row, "source_sheet", null)),
        Row = try Int64.From(Record.FieldOrDefault(row, "source_row", null)) otherwise null,
        Truck = ValueText(Record.FieldOrDefault(row, "truck", null)),
        Invoice = ValueText(Record.FieldOrDefault(row, "invoice_no", null)),
        Delivery = ValueText(Record.FieldOrDefault(row, "delivery_no", null)),
        Value = ValueText(value),
        Message = message
    ],
    RowChecks = (row as record, sourceRows as table) as list =>
        let
            Missing = List.Transform(
                List.Select(RequiredFields, each IsBlank(Record.FieldOrDefault(row, _, null))),
                each MakeCheck(row, "MISSING_REQUIRED", "Blocking", Record.FieldOrDefault(row, _, null), "Required field is blank: " & _)
            ),
            Invoice = AsText(Record.FieldOrDefault(row, "invoice_no", null)),
            Delivery = AsText(Record.FieldOrDefault(row, "delivery_no", null)),
            InvoiceCount = if Invoice = "" then 0 else List.Count(List.Select(Table.Column(sourceRows, "invoice_no"), each AsText(_) = Invoice)),
            DeliveryCount = if Delivery = "" then 0 else List.Count(List.Select(Table.Column(sourceRows, "delivery_no"), each AsText(_) = Delivery)),
            DuplicateInvoice = if InvoiceCount > 1 then {MakeCheck(row, "DUPLICATE_INVOICE", "Blocking", Invoice, "Invoice number appears more than once in the selected period.")} else {},
            DuplicateDelivery = if DeliveryCount > 1 then {MakeCheck(row, "DUPLICATE_DELIVERY", "Blocking", Delivery, "Delivery number appears more than once in the selected period.")} else {},
            Quantity = try Number.From(Record.FieldOrDefault(row, "quantity_l", null)) otherwise null,
            Lrt30 = try Number.From(Record.FieldOrDefault(row, "lrt30_l", null)) otherwise null,
            Ratio = if Quantity = null or Quantity = 0 or Lrt30 = null then null else Number.Abs(Lrt30 - Quantity) / Number.Abs(Quantity),
            QuantityMismatch = if Ratio <> null and Ratio > 0.03 then {MakeCheck(row, "LRT30_QTY_MISMATCH", "Blocking", Text.From(Lrt30) & " vs " & Text.From(Quantity), "Lrt30 differs from Quantity by more than 3%; review values such as 71,713 vs 42,000.")} else {},
            InvoiceLength = if Invoice <> "" and (Text.Length(Invoice) <> 10 or Text.Select(Invoice, {"0".."9"}) <> Invoice) then {MakeCheck(row, "INVOICE_LENGTH", "Blocking", Invoice, "Invoice number must contain exactly 10 digits; example 880437035 has 9 digits.")} else {},
            Product = Text.Upper(AsText(Record.FieldOrDefault(row, "product", null))),
            ValidProduct = {"GASOIL", "REGULAR", "REGULAR91"},
            InvalidProduct = if Product <> "" and not List.Contains(ValidProduct, Product) then {MakeCheck(row, "INVALID_PRODUCT", "Blocking", Product, "Product must be Gasoil, REGULAR, or REGULAR91.")} else {},
            DateS = try Date.From(Record.FieldOrDefault(row, "date_s", null)) otherwise null,
            ReceivedDate = try Date.From(Record.FieldOrDefault(row, "received_date", null)) otherwise null,
            DatePeriodMismatch = DateS <> null and ReceivedDate <> null and Date.ToText(DateS, "yyyy-MM") <> Date.ToText(ReceivedDate, "yyyy-MM"),
            DateOutsidePeriod = Period <> "All" and DateS <> null and Date.ToText(DateS, "yyyy-MM") <> Period,
            InvalidDate = if DateS = null or ReceivedDate = null or DatePeriodMismatch or DateOutsidePeriod then {MakeCheck(row, "INVALID_DATE", "Blocking", if DateS = null then Record.FieldOrDefault(row, "date_s", null) else DateS, "Date is blank/unparseable, received-date month differs, or date is outside the selected Period.")} else {},
            Density = try Number.From(Record.FieldOrDefault(row, "den_orig", null)) otherwise null,
            PeerRows = Table.SelectRows(sourceRows, each AsText(Record.FieldOrDefault(_, "source_sheet", null)) = AsText(Record.FieldOrDefault(row, "source_sheet", null)) and Text.Upper(AsText(Record.FieldOrDefault(_, "product", null))) = Product and Record.FieldOrDefault(_, "den_orig", null) <> null),
            PeerDensities = List.RemoveNulls(List.Transform(Table.Column(PeerRows, "den_orig"), each try Number.From(_) otherwise null)),
            PeerMedian = if List.Count(PeerDensities) = 0 then null else List.Median(PeerDensities),
            DensityOutlier = if Density <> null and (Density < 0.70 or Density > 0.90 or (PeerMedian <> null and Number.Abs(Density - PeerMedian) > 0.005)) then {MakeCheck(row, "DENSITY_OUTLIER", "Blocking", Density, "Origin density is outside 0.70-0.90 or differs from same-sheet peers by more than 0.005.")} else {},
            ExistingFlags = try Json.Document(Text.ToBinary(AsText(Record.FieldOrDefault(row, "flags_json", "[]")))) otherwise {},
            FlagText = if Value.Is(ExistingFlags, type list) then ExistingFlags else {},
            RegisteredFlags = List.Transform(FlagText, each MakeCheck(row, "REGISTER_FLAG", "Warning", _, "Register contains an existing flag."))
        in
            List.Combine({Missing, DuplicateInvoice, DuplicateDelivery, QuantityMismatch, InvoiceLength, InvalidProduct, InvalidDate, DensityOutlier, RegisteredFlags}),
    RowsWithChecks = List.Transform(Table.ToRecords(AllRows), each RowChecks(_, if [CheckSource] = "DailyPreview" then PreviewForChecks else LedgerForChecks)),
    Flattened = List.Combine(RowsWithChecks),
    Output = if List.Count(Flattened) = 0 then #table({"CheckCode", "Severity", "Sheet", "Row", "Truck", "Invoice", "Delivery", "Value", "Message"}, {}) else Table.FromRecords(Flattened),
    Typed = Table.TransformColumnTypes(Output, {{"CheckCode", type text}, {"Severity", type text}, {"Sheet", type text}, {"Row", Int64.Type}, {"Truck", type text}, {"Invoice", type text}, {"Delivery", type text}, {"Value", type text}, {"Message", type text}})
in
    Typed
