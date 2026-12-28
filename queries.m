// Power Query of "Online Retail Cancellations.xlsx". AllLines and Clean are steps, the four tables at the end go into the Data Model.
section Khaled;

shared FolderPath = "C:\PROJECT\raw" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true];

// Codes that name no product: postage, manual entries, discounts, samples, bad debt, fees, tests. Gift vouchers start with GIFT.
shared NoProduct = {"POST", "DOT", "C2", "C3", "M", "D", "S", "B", "ADJUST", "ADJUST2", "BANK CHARGES", "AMAZONFEE", "CRUK", "TEST001", "TEST002"};

// Every line of both sheets with the first rule that takes it out, or "Kept".
shared AllLines =
    let
        Source = Excel.Workbook(File.Contents(FolderPath & "\online_retail_II.xlsx"), true, true),
        First = Source{[Item = "Year 2009-2010", Kind = "Sheet"]}[Data],
        Second = Source{[Item = "Year 2010-2011", Kind = "Sheet"]}[Data],
        // The first sheet runs until 9 December 2010 and the second one starts on the 1st, so these days are in both.
        Start = Second{0}[InvoiceDate],
        Both = Table.Combine({
            Table.AddColumn(First, "Twice", each [InvoiceDate] >= Start),
            Table.AddColumn(Second, "Twice", each false)}),
        Tidy = Table.TransformColumns(Both, {
            {"Invoice", Text.From, type text},
            {"StockCode", each Text.Upper(Text.Trim(Text.From(_))), type text},
            {"InvoiceDate", DateTime.From, type datetime},
            {"Customer ID", each if _ = null then "No id" else Text.From(_), type text}}),
        Value = Table.AddColumn(Tidy, "Value", each [Quantity] * [Price], Currency.Type),
        Rule = Table.AddColumn(Value, "Rule", each
            if [Twice] then "In both sheets"
            else if List.Contains(NoProduct, [StockCode]) or Text.StartsWith([StockCode], "GIFT") then "Not a product"
            else if [Price] <= 0 then "Price zero or below"
            else "Kept", type text)
    in
        Table.RemoveColumns(Rule, {"Twice"});

// The kept lines, each one once.
shared Clean = Table.Distinct(Table.RemoveColumns(Table.SelectRows(AllLines, each [Rule] = "Kept"), {"Rule"}));

// Fact table: one row is one product on one invoice, or on one cancellation (negative value, as in the file).
shared Lines =
    let
        Sales = Table.SelectRows(Clean, each not Text.StartsWith([Invoice], "C")),
        Cancellations = Table.Buffer(Table.AddIndexColumn(Table.SelectRows(Clean, each Text.StartsWith([Invoice], "C")), "No")),
        // The file does not say which order a cancellation takes back. Taken here: the last order before it by the same customer for the
        // same product with the same quantity, and if there is none, the last one with a larger quantity.
        Orders = Table.SelectRows(Sales, each [Customer ID] <> "No id"),
        Merged = Table.NestedJoin(Cancellations, {"Customer ID", "StockCode"}, Orders, {"Customer ID", "StockCode"}, "Orders", JoinKind.Inner),
        Pairs = Table.ExpandTableColumn(Merged, "Orders", {"Quantity", "InvoiceDate"}, {"Ordered", "Order date"}),
        Before = Table.SelectRows(Pairs, each [Order date] <= [InvoiceDate] and [Ordered] >= -[Quantity]),
        Same = Table.AddColumn(Before, "Same quantity", each if [Ordered] = -[Quantity] then [Order date] else null),
        Last = Table.Group(Same, {"No"}, {{"Order date", each List.Max([Same quantity]) ?? List.Max([Order date])}}),
        Found = Table.ExpandTableColumn(Table.NestedJoin(Cancellations, {"No"}, Last, {"No"}, "Last", JoinKind.LeftOuter), "Last", {"Order date"}),
        Timed = Table.AddColumn(Found, "Taken back", each
            let Days = Duration.TotalDays([InvoiceDate] - [Order date]) in
                if Days = null then "No order found"
                else if Days <= 1 then "Within 24 hours"
                else if Days <= 7 then "2 to 7 days"
                else if Days <= 30 then "8 to 30 days"
                else if Days <= 90 then "31 to 90 days"
                else "Over 90 days", type text),
        All = Table.Combine({
            Table.AddColumn(Sales, "Type", each "Sale", type text),
            Table.AddColumn(Timed, "Type", each "Cancellation", type text)}),
        Size = Table.AddColumn(All, "Line size", each if Number.Abs([Value]) >= 50000 then "£50,000 or more" else "Under £50,000", type text),
        Key = Table.AddColumn(Size, "Customer Key", each [Customer ID] & " " & [Country], type text),
        Date = Table.AddColumn(Key, "Date", each DateTime.Date([InvoiceDate]), type date)
    in
        Table.SelectColumns(Date, {"Date", "Invoice", "StockCode", "Customer Key", "Type", "Taken back", "Line size", "Value"});

// One row for each code, with the name used most.
shared DimProduct =
    let
        Names = Table.Group(Table.SelectRows(AllLines, each [Rule] = "Kept"), {"StockCode", "Description"}, {{"Times", Table.RowCount, Int64.Type}}),
        Most = Table.Group(Names, {"StockCode"}, {{"Product", each
            Table.Sort(_, {{"Times", Order.Descending}, {"Description", Order.Ascending}}){0}[Description], type text}})
    in
        Table.TransformColumns(Most, {{"Product", each Text.Proper(Text.Combine(List.Select(Text.Split(_, " "), each _ <> ""), " ")), type text}});

// One row for each customer and country: 12 customers bought from two countries, and a line without a customer id still has a country.
shared DimCustomer =
    let
        Pairs = Table.Distinct(Table.SelectColumns(Table.SelectRows(AllLines, each [Rule] = "Kept"), {"Customer ID", "Country"})),
        Key = Table.AddColumn(Pairs, "Customer Key", each [Customer ID] & " " & [Country], type text)
    in
        Table.RenameColumns(Table.TransformColumnTypes(Key, {{"Country", type text}}), {{"Customer ID", "Customer"}});

// shortcut: fixed years, because the file is closed. Read the first and last date from AllLines when new files come in.
shared DimDate =
    let
        Start = #date(2009, 1, 1),
        Days = Table.FromList(List.Dates(Start, Duration.Days(#date(2011, 12, 31) - Start) + 1, #duration(1, 0, 0, 0)), Splitter.SplitByNothing(), type table [Date = date]),
        Year = Table.AddColumn(Days, "Year", each Date.Year([Date]), Int64.Type)
    in
        Table.AddColumn(Year, "Month", each Date.ToText([Date], [Format = "yyyy-MM"]), type text);

// What each rule took out, for the sheet Cleaning.
shared CleaningLog = Table.Group(AllLines, {"Rule"}, {{"Lines", Table.RowCount, Int64.Type}, {"Value", each List.Sum([Value]), Currency.Type}});
