"""Write the semantic model (TMDL) of the Group finance report.

Run it only while Power BI Desktop is closed. After the first refresh in Desktop, change the model there.
"""
import json
import re
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
NAME = "Group finance"
MODEL = ROOT / "model" / f"{NAME}.SemanticModel"
DEFINITION = MODEL / "definition"
DATA = str(ROOT / "data")


def tag(text):
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "tarnfell/" + text))


def quote(name):
    return name if re.fullmatch(r"\w+", name) else f"'{name}'"


def indent(text, tabs):
    return "\n".join("\t" * tabs + line if line else "" for line in text.strip("\n").split("\n"))


# ------------------------------------------------------------------ Power Query
GROUPS = ["1 Parameters", "2 Functions", "3 Sources", "3 Sources\\BigQuery", "3 Sources\\Airtable", "3 Sources\\SharePoint",
          "3 Sources\\Google Sheets", "4 Fact tables", "5 Dimension tables", "6 Report settings"]

EXPRESSIONS = [
    ("DataFolder", "1 Parameters", "Folder with the sample data. Change it after you copy the project.",
     f'"{DATA}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'),
    ("LastClosedMonth", "1 Parameters", "First day of the last month that accounting closed.",
     '#date(2026, 11, 1) meta [IsParameterQuery=true, Type="Date", IsParameterQueryRequired=true]'),
    ("RangeStart", "1 Parameters", "First month of order lines to load. Incremental refresh sets it for each partition.",
     '#datetime(2024, 1, 1, 0, 0, 0) meta [IsParameterQuery=true, Type="DateTime", IsParameterQueryRequired=true]'),
    ("RangeEnd", "1 Parameters", "First day after the last month of order lines to load. Incremental refresh sets it for each partition.",
     '#datetime(2027, 1, 1, 0, 0, 0) meta [IsParameterQuery=true, Type="DateTime", IsParameterQueryRequired=true]'),
    ("AirtableTable", "2 Functions",
     "Reads all pages of one Airtable table. Collects the field names first, because Airtable leaves out empty fields.",
     '''
(TableName as text) as table =>
let
    // 1. All pages of the table, 100 records each
    Pages = Table.SelectRows(Folder.Files(DataFolder & "\\airtable\\" & TableName), each [Extension] = ".json"),
    Records = List.Combine(List.Transform(Pages[Content], each Json.Document(_)[records])),
    Fields = List.Transform(Records, each [fields]),

    // 2. One column for each field name that occurs in any record
    FieldNames = List.Union(List.Transform(Fields, Record.FieldNames)),
    Result = Table.FromRecords(Fields, FieldNames, MissingField.UseNull)
in
    Result'''),
    ("Checked invoices", "3 Sources\\Airtable",
     "Supplier invoices with their statement line and the reason why an invoice cannot be used. Not loaded.",
     '''
let
    // 1. Source and types
    Source = AirtableTable("supplier_invoices"),
    Typed = Table.TransformColumnTypes(Source, {
        {"Invoice No", type text}, {"Supplier", type text}, {"Company", type text}, {"Category", type text},
        {"Invoice Date", type date}, {"Amount", type number}, {"Currency", type text}}, "en-US"),

    // 2. Statement line of each cost category; no category = Unassigned costs
    Categories = AirtableTable("cost_categories"),
    Joined = Table.NestedJoin(Typed, {"Category"}, Categories, {"Category"}, "Map", JoinKind.LeftOuter),
    Mapped = Table.ExpandTableColumn(Joined, "Map", {"Statement Line"}),
    WithLine = Table.ReplaceValue(Mapped, null, "Unassigned costs", Replacer.ReplaceValue, {"Statement Line"}),

    // 3. Copies: the same supplier and invoice number more than once
    Grouped = Table.Group(WithLine, {"Supplier", "Invoice No"}, {
        {"Rows", each Table.AddIndexColumn(_, "Copy", 1, 1, Int64.Type), type table}}),
    Numbered = Table.Combine(Grouped[Rows]),

    // 4. Reason to leave the invoice out
    Checked = Table.AddColumn(Numbered, "Reason", each
        if [Copy] > 1 then "Duplicate invoice"
        else if [Invoice Date] < #date(2024, 1, 1) or [Invoice Date] > Date.EndOfMonth(LastClosedMonth)
            then "Invoice date outside the calendar"
        else null, type text),
    Renamed = Table.RenameColumns(Checked, {{"Company", "Company Code"}, {"Currency", "Currency Code"}}),
    Result = Table.TransformColumnTypes(Renamed, {
        {"Invoice No", type text}, {"Supplier", type text}, {"Company Code", type text}, {"Category", type text},
        {"Statement Line", type text}, {"Invoice Date", type date}, {"Amount", type number},
        {"Currency Code", type text}})
in
    Result'''),
    ("Product list", "3 Sources\\Airtable",
     "The product list as it is in Airtable. Not loaded.",
     '''
let
    Source = AirtableTable("products")
in
    Source'''),
    ("Order lines", "3 Sources\\BigQuery",
     "Order lines from the monthly BigQuery exports, for the months from FirstMonth to the month before EndMonth. The other files are not opened.",
     '''
(FirstMonth as datetime, EndMonth as datetime) as table =>
let
    // One gzip file per month, as BigQuery exports them
    Files = Table.SelectRows(Folder.Files(DataFolder & "\\bigquery"), each Text.EndsWith([Name], ".csv.gz")),

    // Only the months to load, from the file name. The other files are never opened
    InRange = Table.SelectRows(Files, each
        let Month = DateTime.FromText(Text.Middle([Name], 12, 7) & "-01", [Format = "yyyy-MM-dd"])
        in Month >= FirstMonth and Month < EndMonth),
    ReadFile = (content as binary) as table => Table.PromoteHeaders(
        Csv.Document(Binary.Decompress(content, Compression.GZip), [Delimiter = ",", Encoding = 65001]),
        [PromoteAllScalars = true]),

    // The column names keep the table valid when a month has no file yet
    Columns = {"order_date", "company_code", "channel_code", "country_code", "product_code", "currency_code",
        "quantity", "gross_amount", "discount_amount", "return_amount", "product_cost"},
    Combined = Table.Combine(List.Transform(InRange[Content], ReadFile), Columns)
in
    Combined'''),
    ("Month-end files", "3 Sources\\SharePoint",
     "Rows of all month-end workbooks, with the company and month from the file name. Not loaded.",
     '''
let
    // One workbook per company and month, for example Close_RTL_2026-03.xlsx
    Files = Table.SelectRows(Folder.Files(DataFolder & "\\sharepoint"), each Text.StartsWith([Name], "Close_")),
    ReadFile = (name as text, content as binary) as table =>
        let
            Sheet = Excel.Workbook(content, null, true){[Item = "Close", Kind = "Sheet"]}[Data],
            Rows = Table.PromoteHeaders(Table.Skip(Sheet, each [Column1] <> "Position"), [PromoteAllScalars = true]),
            WithCompany = Table.AddColumn(Rows, "Company Code", each Text.BetweenDelimiters(name, "_", "_")),
            WithMonth = Table.AddColumn(WithCompany, "Month", each Date.FromText(Text.Middle(name, 10, 7) & "-01", [Format = "yyyy-MM-dd"]))
        in
            WithMonth,
    Combined = Table.Combine(List.Transform(Table.ToRecords(Files), each ReadFile([Name], [Content])))
in
    Combined'''),
    ("Budget sheet", "3 Sources\\Google Sheets",
     "The budget as it is in the sheet: months in columns. Not loaded.",
     '''
let
    // Months are columns in the sheet
    Source = Csv.Document(File.Contents(DataFolder & "\\google-sheets\\budget_2026.csv"), [Delimiter = ",", Encoding = 65001]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true])
in
    Headers'''),
    ("Rate sheet", "3 Sources\\Google Sheets",
     "The exchange rates as they are in the sheet. Not loaded.",
     '''
let
    // EUR value of one unit
    Source = Csv.Document(File.Contents(DataFolder & "\\google-sheets\\exchange_rates.csv"), [Delimiter = ",", Encoding = 65001]),
    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true])
in
    Headers'''),
]

INVOICE_COLUMNS = '{"Invoice No", "Supplier", "Company Code", "Category", "Statement Line", "Invoice Date", "Amount", "Currency Code"%s}'

STATEMENT = [  # section, kind, lines
    ("Net sales", "Detail", ["Gross sales", "Discounts", "Returns"]),
    ("Cost of sales", "Detail", ["Product cost", "Shipping and packaging", "Payment fees"]),
    ("Gross margin", "Subtotal", ["Gross margin"]),
    ("Store costs", "Detail", ["Rent", "Utilities"]),
    ("Marketing", "Detail", ["Online ads", "Events"]),
    ("People", "Detail", ["Salaries", "Social charges"]),
    ("Administration", "Detail", ["Software", "Professional services", "Insurance", "Travel", "Unassigned costs"]),
    ("EBITDA", "Subtotal", ["EBITDA"]),
    ("Depreciation", "Detail", ["Depreciation"]),
    ("Operating profit", "Subtotal", ["Operating profit"]),
    ("Interest and tax", "Detail", ["Interest", "Income tax"]),
    ("Net profit", "Subtotal", ["Net profit"]),
    ("EBITDA margin", "Ratio", ["EBITDA margin"]),
]


def statement_rows():
    rows, order = [], 0
    for number, (section, kind, lines) in enumerate(STATEMENT, 1):
        for line in lines:
            order += 10
            rows.append(f'        {{"{section}", {number}, "{line}", {order}, "{kind}"}}')
    return ",\n".join(rows)


# ------------------------------------------------------------------ tables
# column: (name, type, options); options: folder, key, hidden, fmt, sort, desc
S, D, N, I, B = "string", "dateTime", "double", "int64", "boolean"
MONEY = "#,0.00"
DATE = "yyyy-mm-dd"
MONTH = "mmm yyyy"

TABLES = {
    "Calendar": dict(group="5 Dimension tables", desc="One row per day, 2024 to 2026. Filters every fact table.", columns=[
        ("Date", D, dict(key=True, fmt=DATE, folder="Day", desc="Key. One row per day.")),
        ("Year", I, dict(fmt="0", folder="Year", desc="Calendar year.")),
        ("Month", D, dict(fmt=MONTH, folder="Month", desc="First day of the month.")),
        ("Month Name", S, dict(sort="Month Number", folder="Month", desc="Short month name, sorted January to December.")),
        ("Month Number", I, dict(fmt="0", hidden=True, folder="Technical", desc="1 to 12. Sorts the month name.")),
        ("Month Index", I, dict(fmt="0", hidden=True, folder="Technical", desc="Running month number. The prior year is 12 less.")),
        ("Is Closed", B, dict(hidden=True, folder="Technical", desc="True up to the last month that accounting closed.")),
    ], m='''
let
    Dates = List.Dates(#date(2024, 1, 1), Duration.Days(#date(2026, 12, 31) - #date(2024, 1, 1)) + 1, #duration(1, 0, 0, 0)),
    Source = Table.FromColumns({Dates}, type table [Date = date]),
    Year = Table.AddColumn(Source, "Year", each Date.Year([Date]), Int64.Type),
    Month = Table.AddColumn(Year, "Month", each Date.StartOfMonth([Date]), type date),
    MonthName = Table.AddColumn(Month, "Month Name", each Date.ToText([Date], "MMM", "en-US"), type text),
    MonthNumber = Table.AddColumn(MonthName, "Month Number", each Date.Month([Date]), Int64.Type),
    MonthIndex = Table.AddColumn(MonthNumber, "Month Index", each Date.Year([Date]) * 12 + Date.Month([Date]), Int64.Type),
    IsClosed = Table.AddColumn(MonthIndex, "Is Closed", each [Month] <= LastClosedMonth, type logical)
in
    IsClosed'''),
    "Company": dict(group="5 Dimension tables", desc="The three companies of the group.", columns=[
        ("Company Code", S, dict(key=True, hidden=True, desc="Key. Used by every source system.")),
        ("Company", S, dict(desc="Company name for reports.")),
        ("Home Currency", S, dict(desc="Currency of the company's own books.")),
    ], m='''
#table(type table [Company Code = text, Company = text, Home Currency = text], {
    {"RTL", "Tarnfell Retail", "EUR"},
    {"ONL", "Tarnfell Online", "EUR"},
    {"UKI", "Tarnfell UK", "GBP"}})'''),
    "Channel": dict(group="5 Dimension tables", desc="Where the customer bought.", columns=[
        ("Channel Code", S, dict(key=True, hidden=True, desc="Key.")),
        ("Channel", S, dict(desc="Store, web shop or marketplace.")),
    ], m='''
#table(type table [Channel Code = text, Channel = text], {
    {"STORE", "Stores"}, {"WEB", "Web shop"}, {"MARKET", "Marketplace"}})'''),
    "Product": dict(group="5 Dimension tables", desc="Product list from Airtable.", columns=[
        ("Product Code", S, dict(key=True, hidden=True, desc="Key.")),
        ("Product", S, dict(desc="Product name.")),
        ("Category", S, dict(desc="Product category.")),
    ], m='''
let
    Source = #"Product list",
    Result = Table.TransformColumnTypes(Source, {{"Product Code", type text}, {"Product", type text}, {"Category", type text}})
in
    Result'''),
    "Income Statement": dict(group="5 Dimension tables", desc="Layout of the income statement: sections, lines, their order and how each one is calculated.", columns=[
        ("Section", S, dict(sort="Section Order", desc="Main row of the statement.")),
        ("Section Order", I, dict(fmt="0", hidden=True, folder="Technical", desc="Sorts the sections.")),
        ("Line", S, dict(key=True, sort="Line Order", desc="Detail row of the statement. Key.")),
        ("Line Order", I, dict(fmt="0", hidden=True, folder="Technical", desc="Sorts the lines. A subtotal adds all lines above it.")),
        ("Kind", S, dict(hidden=True, folder="Technical", desc="Detail, Subtotal or Ratio. Tells the measures how to calculate the row.")),
    ], m=f'''
#table(type table [Section = text, Section Order = Int64.Type, Line = text, Line Order = Int64.Type, Kind = text], {{
{statement_rows()}}})'''),
    "Reporting Currency": dict(group="6 Report settings", desc="Currency that the reader picks for the whole report.", columns=[
        ("Currency", S, dict(key=True, desc="EUR, GBP or USD.")),
    ], m='''
#table(type table [Currency = text], {{"EUR"}, {"GBP"}, {"USD"}})'''),
    "Statement Columns": dict(group="6 Report settings", desc="Columns of the page Income statement: twelve months, then AC (actual), PY (prior year) and the change.", columns=[
        ("Column", S, dict(key=True, sort="Column Order", desc="Header of the column.")),
        ("Column Order", I, dict(fmt="0", hidden=True, folder="Technical", desc="Sorts the columns.")),
        ("Month Number", I, dict(fmt="0", hidden=True, folder="Technical", desc="1 to 12 for a month, empty for the other columns.")),
        ("Kind", S, dict(hidden=True, folder="Technical", desc="Month, AC, PY, Change or Change %. Tells the measure what to show.")),
    ], m='''
let
    Months = List.Transform({1..12}, each {Date.ToText(#date(2026, _, 1), "MMM", "en-US"), _, _, "Month"}),
    Others = {{"AC", 13, null, "AC"}, {"PY", 14, null, "PY"}, {"ΔPY", 15, null, "Change"}, {"ΔPY %", 16, null, "Change %"}},
    Result = #table(type table [Column = text, Column Order = Int64.Type, Month Number = Int64.Type, Kind = text], Months & Others)
in
    Result'''),
    "Sales": dict(group="4 Fact tables", desc="Order lines from BigQuery, in the currency of the order. One row per order line. Incremental refresh: keeps 3 full years and the current one, and loads again the current month and the three before it.", columns=[
        ("Order Date", D, dict(fmt=DATE, hidden=True, folder="Keys", desc="Key to Calendar.")),
        ("Company Code", S, dict(hidden=True, folder="Keys", desc="Key to Company.")),
        ("Channel Code", S, dict(hidden=True, folder="Keys", desc="Key to Channel.")),
        ("Product Code", S, dict(hidden=True, folder="Keys", desc="Key to Product.")),
        ("Currency Code", S, dict(hidden=True, folder="Keys", desc="Currency of the order.")),
        ("Quantity", I, dict(fmt="#,0", hidden=True, folder="Amounts", desc="Units.")),
        ("Gross Amount", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Price before discounts and returns.")),
        ("Discount Amount", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Discount, as a positive amount.")),
        ("Return Amount", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Money paid back, as a positive amount.")),
        ("Product Cost", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Purchase cost, as a positive amount.")),
    ], m='''
let
    // 1. Source
    Combined = #"Order lines"(RangeStart, RangeEnd),

    // 2. Only the columns that the reports use
    Selected = Table.SelectColumns(Combined, {"order_date", "company_code", "channel_code", "product_code",
        "currency_code", "quantity", "gross_amount", "discount_amount", "return_amount", "product_cost"}),
    Renamed = Table.RenameColumns(Selected, {
        {"order_date", "Order Date"}, {"company_code", "Company Code"}, {"channel_code", "Channel Code"},
        {"product_code", "Product Code"}, {"currency_code", "Currency Code"}, {"quantity", "Quantity"},
        {"gross_amount", "Gross Amount"}, {"discount_amount", "Discount Amount"},
        {"return_amount", "Return Amount"}, {"product_cost", "Product Cost"}}),
    Result = Table.TransformColumnTypes(Renamed, {
        {"Order Date", type date}, {"Company Code", type text}, {"Channel Code", type text},
        {"Product Code", type text}, {"Currency Code", type text}, {"Quantity", Int64.Type},
        {"Gross Amount", type number}, {"Discount Amount", type number},
        {"Return Amount", type number}, {"Product Cost", type number}}, "en-US")
in
    Result'''),
    "Supplier Invoices": dict(group="4 Fact tables", desc="Supplier invoices from Airtable that passed the checks. One row per invoice.", columns=[
        ("Invoice No", S, dict(desc="Number from the supplier.")),
        ("Supplier", S, dict(desc="Supplier name.")),
        ("Company Code", S, dict(hidden=True, folder="Keys", desc="Key to Company.")),
        ("Category", S, dict(desc="Cost category typed in Airtable. Can be empty.")),
        ("Statement Line", S, dict(hidden=True, folder="Keys", desc="Key to Income Statement. Unassigned costs when the category is empty.")),
        ("Invoice Date", D, dict(fmt=DATE, folder="Dates", desc="Key to Calendar.")),
        ("Amount", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Net amount in the currency of the invoice.")),
        ("Currency Code", S, dict(hidden=True, folder="Keys", desc="Currency of the invoice.")),
    ], m='''
let
    Source = #"Checked invoices",
    Accepted = Table.SelectRows(Source, each [Reason] = null),
    Result = Table.SelectColumns(Accepted, %s)
in
    Result''' % (INVOICE_COLUMNS % "")),
    "Rejected Invoices": dict(group="4 Fact tables", hidden=True, desc="Supplier invoices that the statement leaves out: copies and wrong dates. Feeds Data Checks.", columns=[
        ("Invoice No", S, {}), ("Supplier", S, {}), ("Company Code", S, {}), ("Category", S, {}), ("Statement Line", S, {}),
        ("Invoice Date", D, dict(fmt=DATE)), ("Amount", N, dict(fmt=MONEY)), ("Currency Code", S, {}), ("Reason", S, {}),
    ], m='''
let
    Source = #"Checked invoices",
    Rejected = Table.SelectRows(Source, each [Reason] <> null),
    Result = Table.SelectColumns(Rejected, %s)
in
    Result''' % (INVOICE_COLUMNS % ', "Reason"')),
    "Month-End Close": dict(group="4 Fact tables", desc="Rent, salaries, depreciation, interest and tax from the month-end workbooks on SharePoint. One row per company, month and line.", columns=[
        ("Company Code", S, dict(hidden=True, folder="Keys", desc="Key to Company.")),
        ("Month", D, dict(fmt=MONTH, hidden=True, folder="Keys", desc="Key to Calendar.")),
        ("Statement Line", S, dict(hidden=True, folder="Keys", desc="Key to Income Statement.")),
        ("Amount", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Cost in the currency of the company.")),
        ("Currency Code", S, dict(hidden=True, folder="Keys", desc="Currency of the workbook.")),
    ], m='''
let
    // 1. Source
    Combined = #"Month-end files",

    // 2. Names and types
    Renamed = Table.RenameColumns(Combined, {{"Position", "Statement Line"}, {"Currency", "Currency Code"}}),
    Result = Table.TransformColumnTypes(
        Table.SelectColumns(Renamed, {"Company Code", "Month", "Statement Line", "Amount", "Currency Code"}), {
        {"Company Code", type text}, {"Month", type date}, {"Statement Line", type text},
        {"Amount", type number}, {"Currency Code", type text}})
in
    Result'''),
    "Budget": dict(group="4 Fact tables", desc="Budget 2026 from Google Sheets, in EUR. One row per company, month and line.", columns=[
        ("Company Code", S, dict(hidden=True, folder="Keys", desc="Key to Company.")),
        ("Statement Line", S, dict(hidden=True, folder="Keys", desc="Key to Income Statement.")),
        ("Month", D, dict(fmt=MONTH, hidden=True, folder="Keys", desc="Key to Calendar.")),
        ("Amount", N, dict(fmt=MONEY, hidden=True, folder="Amounts", desc="Planned amount in EUR. Costs are negative.")),
    ], m='''
let
    // 1. Source
    Headers = #"Budget sheet",

    // 2. One row per month
    Unpivoted = Table.UnpivotOtherColumns(Headers, {"Company", "Line"}, "Month Name", "Amount"),
    WithMonth = Table.AddColumn(Unpivoted, "Month", each Date.FromText("1 " & [Month Name] & " 2026", [Format = "d MMM yyyy", Culture = "en-US"])),
    Renamed = Table.RenameColumns(WithMonth, {{"Company", "Company Code"}, {"Line", "Statement Line"}}),
    Result = Table.TransformColumnTypes(
        Table.SelectColumns(Renamed, {"Company Code", "Statement Line", "Month", "Amount"}), {
        {"Company Code", type text}, {"Statement Line", type text}, {"Month", type date}, {"Amount", type number}}, "en-US")
in
    Result'''),
    "Exchange Rates": dict(group="4 Fact tables", hidden=True, desc="Monthly rates from Google Sheets. One row per month, currency and reporting currency.", columns=[
        ("Month", D, dict(fmt=MONTH, desc="First day of the month.")),
        ("Currency Code", S, dict(desc="Currency of the source amount.")),
        ("Reporting Currency", S, dict(desc="Currency that the reader picks.")),
        ("Rate", N, dict(fmt="0.000000", desc="Reporting currency for one unit of the source currency.")),
    ], m='''
let
    // 1. Source
    Headers = #"Rate sheet",
    Typed = Table.TransformColumnTypes(Headers, {{"currency", type text}, {"eur_rate", type number}}, "en-US"),
    Rates = Table.Buffer(Table.TransformColumns(Typed, {{"month", each Date.FromText(_ & "-01", [Format = "yyyy-MM-dd"]), type date}})),

    // 2. The same rate for each reporting currency
    Reporting = Table.RenameColumns(
        Table.SelectRows(Rates, each List.Contains({"EUR", "GBP", "USD"}, [currency])),
        {{"month", "rate_month"}, {"currency", "Reporting Currency"}, {"eur_rate", "reporting_rate"}}),
    Joined = Table.Join(Rates, {"month"}, Reporting, {"rate_month"}),
    WithRate = Table.AddColumn(Joined, "Rate", each [eur_rate] / [reporting_rate], type number),
    Renamed = Table.RenameColumns(WithRate, {{"month", "Month"}, {"currency", "Currency Code"}}),
    Result = Table.SelectColumns(Renamed, {"Month", "Currency Code", "Reporting Currency", "Rate"})
in
    Result'''),
    "Statement Totals": dict(group="4 Fact tables", hidden=True, desc="Prepared totals of the income statement by scenario, month, company, line and reporting currency. Calculated once, during refresh.", columns=[
        ("Scenario", S, dict(desc="Actual or Budget.")),
        ("Month", D, dict(fmt=MONTH, desc="Key to Calendar.")),
        ("Company Code", S, dict(desc="Key to Company.")),
        ("Statement Line", S, dict(desc="Key to Income Statement.")),
        ("Reporting Currency", S, dict(desc="Key to Reporting Currency.")),
        ("Amount", N, dict(fmt=MONEY, desc="Amount in the reporting currency. Costs are negative.")),
    ], dax='''
VAR _lastRateMonth = MAX( 'Exchange Rates'[Month] )
VAR _sales =
    ADDCOLUMNS(
        SUMMARIZE( Sales, 'Calendar'[Month], Sales[Company Code], Sales[Currency Code] ),
        "@gross", CALCULATE( SUM( Sales[Gross Amount] ) ),
        "@discount", CALCULATE( SUM( Sales[Discount Amount] ) ),
        "@return", CALCULATE( SUM( Sales[Return Amount] ) ),
        "@cost", CALCULATE( SUM( Sales[Product Cost] ) )
    )
VAR _source =
    UNION(
        SELECTCOLUMNS( _sales, "Scenario", "Actual", "Month", 'Calendar'[Month], "Company Code", Sales[Company Code], "Statement Line", "Gross sales", "Currency Code", Sales[Currency Code], "@local", [@gross] ),
        SELECTCOLUMNS( _sales, "Scenario", "Actual", "Month", 'Calendar'[Month], "Company Code", Sales[Company Code], "Statement Line", "Discounts", "Currency Code", Sales[Currency Code], "@local", -[@discount] ),
        SELECTCOLUMNS( _sales, "Scenario", "Actual", "Month", 'Calendar'[Month], "Company Code", Sales[Company Code], "Statement Line", "Returns", "Currency Code", Sales[Currency Code], "@local", -[@return] ),
        SELECTCOLUMNS( _sales, "Scenario", "Actual", "Month", 'Calendar'[Month], "Company Code", Sales[Company Code], "Statement Line", "Product cost", "Currency Code", Sales[Currency Code], "@local", -[@cost] ),
        SELECTCOLUMNS( 'Supplier Invoices', "Scenario", "Actual", "Month", RELATED( 'Calendar'[Month] ), "Company Code", 'Supplier Invoices'[Company Code], "Statement Line", 'Supplier Invoices'[Statement Line], "Currency Code", 'Supplier Invoices'[Currency Code], "@local", -'Supplier Invoices'[Amount] ),
        SELECTCOLUMNS( 'Month-End Close', "Scenario", "Actual", "Month", 'Month-End Close'[Month], "Company Code", 'Month-End Close'[Company Code], "Statement Line", 'Month-End Close'[Statement Line], "Currency Code", 'Month-End Close'[Currency Code], "@local", -'Month-End Close'[Amount] ),
        SELECTCOLUMNS( Budget, "Scenario", "Budget", "Month", Budget[Month], "Company Code", Budget[Company Code], "Statement Line", Budget[Statement Line], "Currency Code", "EUR", "@local", Budget[Amount] )
    )
VAR _converted =
    ADDCOLUMNS(
        CROSSJOIN( _source, SELECTCOLUMNS( 'Reporting Currency', "Reporting Currency", 'Reporting Currency'[Currency] ) ),
        "@amount",
            [@local]
                * LOOKUPVALUE(
                    'Exchange Rates'[Rate],
                    'Exchange Rates'[Month], MIN( [Month], _lastRateMonth ),
                    'Exchange Rates'[Currency Code], [Currency Code],
                    'Exchange Rates'[Reporting Currency], [Reporting Currency]
                )
    )

RETURN
    GROUPBY(
        _converted,
        [Scenario],
        [Month],
        [Company Code],
        [Statement Line],
        [Reporting Currency],
        "Amount", SUMX( CURRENTGROUP(), [@amount] )
    )

// Budget months without a rate yet use the last known rate.'''),
    "Data Checks": dict(group="4 Fact tables", desc="Records in the source systems that somebody should correct. Calculated during refresh.", columns=[
        ("Check", S, dict(desc="What is wrong.")),
        ("Record", S, dict(desc="Invoice number, or month and line of the workbook.")),
        ("Source", S, dict(desc="System where the record must be corrected.")),
        ("Company Code", S, dict(hidden=True, desc="Key to Company.")),
        ("Record Date", D, dict(fmt=DATE, desc="Date in the source system.")),
        ("Amount", N, dict(fmt="#,0", desc="Amount in the currency of the record.")),
        ("Currency Code", S, dict(desc="Currency of the record.")),
        ("In the Statement", S, dict(desc="How the statement treats the record until it is corrected.")),
        ("What to Do", S, dict(desc="Next step for the owner of the record.")),
    ], dax='''
VAR _knownCurrencies = DISTINCT( 'Exchange Rates'[Currency Code] )
VAR _expectedLines =
    CROSSJOIN(
        SELECTCOLUMNS( Company, "@company", Company[Company Code], "@currency", Company[Home Currency] ),
        DISTINCT( SELECTCOLUMNS( FILTER( 'Calendar', 'Calendar'[Is Closed] ), "@month", 'Calendar'[Month] ) ),
        SELECTCOLUMNS( DISTINCT( 'Month-End Close'[Statement Line] ), "@line", 'Month-End Close'[Statement Line] )
    )
VAR _missingLines =
    FILTER(
        _expectedLines,
        ISBLANK(
            LOOKUPVALUE(
                'Month-End Close'[Statement Line],
                'Month-End Close'[Company Code], [@company],
                'Month-End Close'[Month], [@month],
                'Month-End Close'[Statement Line], [@line]
            )
        )
    )

RETURN
    UNION(
        SELECTCOLUMNS(
            FILTER( 'Supplier Invoices', 'Supplier Invoices'[Statement Line] = "Unassigned costs" ),
            "Check", "Invoice without a category",
            "Record", 'Supplier Invoices'[Invoice No],
            "Source", "Airtable",
            "Company Code", 'Supplier Invoices'[Company Code],
            "Record Date", 'Supplier Invoices'[Invoice Date],
            "Amount", 'Supplier Invoices'[Amount],
            "Currency Code", 'Supplier Invoices'[Currency Code],
            "In the Statement", "In Unassigned costs",
            "What to Do", "Choose a cost category"
        ),
        SELECTCOLUMNS(
            FILTER( 'Supplier Invoices', NOT 'Supplier Invoices'[Currency Code] IN _knownCurrencies ),
            "Check", "Currency without a rate",
            "Record", 'Supplier Invoices'[Invoice No],
            "Source", "Airtable",
            "Company Code", 'Supplier Invoices'[Company Code],
            "Record Date", 'Supplier Invoices'[Invoice Date],
            "Amount", 'Supplier Invoices'[Amount],
            "Currency Code", 'Supplier Invoices'[Currency Code],
            "In the Statement", "Left out",
            "What to Do", "Correct the currency or add a rate"
        ),
        SELECTCOLUMNS(
            'Rejected Invoices',
            "Check", 'Rejected Invoices'[Reason],
            "Record", 'Rejected Invoices'[Invoice No],
            "Source", "Airtable",
            "Company Code", 'Rejected Invoices'[Company Code],
            "Record Date", 'Rejected Invoices'[Invoice Date],
            "Amount", 'Rejected Invoices'[Amount],
            "Currency Code", 'Rejected Invoices'[Currency Code],
            "In the Statement", "Left out",
            "What to Do", IF( 'Rejected Invoices'[Reason] = "Duplicate invoice", "Delete the second record", "Correct the invoice date" )
        ),
        SELECTCOLUMNS(
            _missingLines,
            "Check", "Missing line in a workbook",
            "Record", FORMAT( [@month], "yyyy-mm" ) & " " & [@line],
            "Source", "SharePoint",
            "Company Code", [@company],
            "Record Date", [@month],
            "Amount", BLANK(),
            "Currency Code", [@currency],
            "In the Statement", "Missing",
            "What to Do", "Add the line to the workbook"
        )
    )'''),
}

RELATIONSHIPS = [
    ("Sales", "Order Date", "Calendar", "Date"), ("Sales", "Company Code", "Company", "Company Code"),
    ("Sales", "Channel Code", "Channel", "Channel Code"), ("Sales", "Product Code", "Product", "Product Code"),
    ("Supplier Invoices", "Invoice Date", "Calendar", "Date"), ("Supplier Invoices", "Company Code", "Company", "Company Code"),
    ("Supplier Invoices", "Statement Line", "Income Statement", "Line"),
    ("Month-End Close", "Month", "Calendar", "Date"), ("Month-End Close", "Company Code", "Company", "Company Code"),
    ("Month-End Close", "Statement Line", "Income Statement", "Line"),
    ("Budget", "Month", "Calendar", "Date"), ("Budget", "Company Code", "Company", "Company Code"),
    ("Budget", "Statement Line", "Income Statement", "Line"),
    ("Statement Totals", "Month", "Calendar", "Date"), ("Statement Totals", "Company Code", "Company", "Company Code"),
    ("Statement Totals", "Statement Line", "Income Statement", "Line"),
    ("Statement Totals", "Reporting Currency", "Reporting Currency", "Currency"),
    ("Data Checks", "Company Code", "Company", "Company Code"),
]

# ------------------------------------------------------------------ measures
AMOUNT = "#,0;-#,0;0"
PERCENT = "0.0%;-0.0%;0.0%"
SIGNED = "+0.0%;-0.0%;0.0%"
GOOD, BAD, NEUTRAL = "#27834A", "#CF3F3A", "#51606F"  # IBCS: green is better, red is worse, only for variances
MEASURES = []  # name, folder, format, description, expression, hidden


def measure(name, folder, fmt, desc, dax, hidden=False):
    MEASURES.append((name, folder, fmt, desc, dax.strip("\n"), hidden))


STMT = "1 Income statement"
measure("Actual", f"{STMT}\\1 Actual", AMOUNT, "Actual amount of the statement row in the reporting currency.", '''
CALCULATE( [_Statement Amount], 'Statement Totals'[Scenario] = "Actual" )''')
measure("Prior Year", f"{STMT}\\2 Prior year", AMOUNT, "Actual amount of the same closed months one year earlier.", '''
VAR _priorMonths =
    SELECTCOLUMNS(
        CALCULATETABLE( VALUES( 'Calendar'[Month Index] ), 'Calendar'[Is Closed] ),
        "@index", 'Calendar'[Month Index] - 12
    )

RETURN
    CALCULATE(
        [Actual],
        REMOVEFILTERS( 'Calendar' ),
        TREATAS( _priorMonths, 'Calendar'[Month Index] )
    )''')
measure("Change", f"{STMT}\\2 Prior year", "+#,0;-#,0;0", "Actual minus prior year, in percentage points for the ratio row; blank without a prior year. A positive number is a better result.", '''
VAR _scale = IF( SELECTEDVALUE( 'Income Statement'[Kind] ) = "Ratio", 100, 1 )

RETURN
    IF( NOT ISBLANK( [Prior Year] ), ( [Actual] - [Prior Year] ) * _scale )''')
measure("Change %", f"{STMT}\\2 Prior year", SIGNED, "Change as a share of the prior year; blank in the ratio row.", '''
IF( SELECTEDVALUE( 'Income Statement'[Kind] ) <> "Ratio", DIVIDE( [Change], ABS( [Prior Year] ) ) )''')
measure("Budget Amount", f"{STMT}\\3 Budget", AMOUNT, "Budget of the statement row for all selected months.", '''
CALCULATE( [_Statement Amount], 'Statement Totals'[Scenario] = "Budget" )''')
measure("Budget to Date", f"{STMT}\\3 Budget", AMOUNT, "Budget of the closed months, so it compares with the actual amount.", '''
CALCULATE( [Budget Amount], KEEPFILTERS( 'Calendar'[Is Closed] ) )''')
measure("Variance", f"{STMT}\\3 Budget", "+#,0;-#,0;0", "Actual minus budget of the closed months, in percentage points for the ratio row; blank without a budget. A positive number is a better result.", '''
VAR _scale = IF( SELECTEDVALUE( 'Income Statement'[Kind] ) = "Ratio", 100, 1 )

RETURN
    IF( NOT ISBLANK( [Budget to Date] ), ( [Actual] - [Budget to Date] ) * _scale )''')
measure("Variance %", f"{STMT}\\3 Budget", SIGNED, "Variance as a share of the budget; blank in the ratio row.", '''
IF( SELECTEDVALUE( 'Income Statement'[Kind] ) <> "Ratio", DIVIDE( [Variance], ABS( [Budget to Date] ) ) )''')
measure("Statement Cell", f"{STMT}\\4 Page columns", AMOUNT, "Value of the month, AC, PY, ΔPY or ΔPY % column on the page Income statement.", '''
VAR _month = SELECTEDVALUE( 'Statement Columns'[Month Number] )

RETURN
    SWITCH(
        SELECTEDVALUE( 'Statement Columns'[Kind], "AC" ),
        "Month", CALCULATE( [Actual], KEEPFILTERS( 'Calendar'[Month Number] = _month ) ),
        "AC", [Actual],
        "PY", [Prior Year],
        "Change", [Change],
        "Change %", [Change %]
    )''')
measure("_Statement Amount", f"{STMT}\\9 Building blocks", AMOUNT, "Amount of a detail row, a subtotal or a ratio, for both scenarios.", '''
VAR _lastLine = MAX( 'Income Statement'[Line Order] )

RETURN
    SWITCH(
        SELECTEDVALUE( 'Income Statement'[Kind], "Detail" ),
        "Detail", [_Prepared Amount],
        "Subtotal", CALCULATE( [_Prepared Amount], REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Line Order] <= _lastLine ),
        "Ratio",
            DIVIDE(
                CALCULATE( [_Prepared Amount], REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Section Order] <= 8 ),
                CALCULATE( [_Prepared Amount], REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Section Order] = 1 )
            )
    )

// Section 8 is EBITDA and section 1 is net sales, so the ratio is the EBITDA margin.''', True)
measure("_Prepared Amount", f"{STMT}\\9 Building blocks", AMOUNT, "Sum of the prepared totals in the reporting currency; EUR when no currency is selected.", '''
VAR _currency = SELECTEDVALUE( 'Reporting Currency'[Currency], "EUR" )

RETURN
    CALCULATE( SUM( 'Statement Totals'[Amount] ), 'Reporting Currency'[Currency] = _currency )''', True)

KEYS = [("Net Sales", "Net sales"), ("Gross Margin", "Gross margin"), ("EBITDA", "EBITDA"), ("Net Profit", "Net profit")]
for title, section in KEYS:
    row = f"REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Section] = \"{section}\""
    measure(title, "2 Key figures\\1 Amounts", AMOUNT, f"{section} of the selected months.", f"CALCULATE( [Actual], {row} )")
    measure(f"{title} Change %", "2 Key figures\\2 Prior year", SIGNED, f"{section} against the same months of the prior year.", f"CALCULATE( [Change %], {row} )")
    measure(f"{title} Variance %", "2 Key figures\\3 Budget", SIGNED, f"{section} against the budget of the closed months.", f"CALCULATE( [Variance %], {row} )")
measure("EBITDA Prior Year", "2 Key figures\\2 Prior year", AMOUNT, "EBITDA of the same months one year earlier.", '''CALCULATE( [Prior Year], REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Section] = "EBITDA" )''')
measure("EBITDA Budget", "2 Key figures\\3 Budget", AMOUNT, "EBITDA budget for all selected months.", '''CALCULATE( [Budget Amount], REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Section] = "EBITDA" )''')

measure("Product Net Sales", "3 Sales", AMOUNT, "Net sales by product, category or channel in the reporting currency.", '''
VAR _currency = SELECTEDVALUE( 'Reporting Currency'[Currency], "EUR" )

RETURN
    SUMX(
        SUMMARIZE( Sales, 'Calendar'[Month], Sales[Currency Code] ),
        VAR _rate =
            LOOKUPVALUE(
                'Exchange Rates'[Rate],
                'Exchange Rates'[Month], 'Calendar'[Month],
                'Exchange Rates'[Currency Code], Sales[Currency Code],
                'Exchange Rates'[Reporting Currency], _currency
            )

        RETURN
            _rate * CALCULATE( SUM( Sales[Gross Amount] ) - SUM( Sales[Discount Amount] ) - SUM( Sales[Return Amount] ) )
    )

// The rate is looked up once per month and currency, not once per order line.''')
measure("Product Net Sales Prior Year", "3 Sales", AMOUNT, "Net sales by product of the same closed months one year earlier.", '''
VAR _priorMonths =
    SELECTCOLUMNS(
        CALCULATETABLE( VALUES( 'Calendar'[Month Index] ), 'Calendar'[Is Closed] ),
        "@index", 'Calendar'[Month Index] - 12
    )

RETURN
    CALCULATE(
        [Product Net Sales],
        REMOVEFILTERS( 'Calendar' ),
        TREATAS( _priorMonths, 'Calendar'[Month Index] )
    )''')

measure("Product Net Sales Change", "3 Sales", "+#,0;-#,0;0", "Net sales by product minus the prior year; blank without a prior year.", '''
VAR _prior = [Product Net Sales Prior Year]

RETURN
    IF( NOT ISBLANK( _prior ), [Product Net Sales] - _prior )''')

measure("Records to Correct", "4 Data checks", "#,0", "Number of records that somebody should correct; zero when all are correct.", "COUNTROWS( 'Data Checks' ) + 0")
measure("Records Left Out", "4 Data checks", "#,0", "Number of records that are not in the statement until they are corrected.", '''
CALCULATE( [Records to Correct], KEEPFILTERS( 'Data Checks'[In the Statement] <> "In Unassigned costs" ) )''')
measure("Checked Invoices", "4 Data checks", "#,0", "Number of supplier invoices that went through the checks.", "COUNTROWS( 'Supplier Invoices' ) + COUNTROWS( 'Rejected Invoices' )")

measure("_Row Background", "5 Report format\\1 Colors", None, "Background of subtotal and ratio rows.", '''
SWITCH( SELECTEDVALUE( 'Income Statement'[Kind] ), "Subtotal", "#EEF4FB", "Ratio", "#F8FAFC" )''')
measure("_Change Color", "5 Report format\\1 Colors", None, "Font color of the change against the prior year.", f'''
VAR _change = [Change]

RETURN
    SWITCH( TRUE(), _change > 0, "{GOOD}", _change < 0, "{BAD}", "{NEUTRAL}" )''')
measure("_Product Change Color", "5 Report format\\1 Colors", None, "Bar color of the change in net sales by product.", f'''
IF( [Product Net Sales Change] < 0, "{BAD}", "{GOOD}" )''')
measure("_Variance Color", "5 Report format\\1 Colors", None, "Font color of the variance against the budget.", f'''
VAR _variance = [Variance]

RETURN
    SWITCH( TRUE(), _variance > 0, "{GOOD}", _variance < 0, "{BAD}", "{NEUTRAL}" )''')
measure("_Statement Cell Background", "5 Report format\\1 Colors", None, "Background of subtotal rows and of the columns after the months.", '''
VAR _kind = SELECTEDVALUE( 'Statement Columns'[Kind], "AC" )

RETURN
    SWITCH( TRUE(), SELECTEDVALUE( 'Income Statement'[Kind] ) = "Subtotal", "#EEF4FB", _kind <> "Month", "#F8FAFC" )''')
measure("_Statement Cell Color", "5 Report format\\1 Colors", None, "Font color of the two change columns; other columns keep the color of the theme.", '''
IF( SELECTEDVALUE( 'Statement Columns'[Kind] ) IN { "Change", "Change %" }, [_Change Color] )''')
for title, section in KEYS:
    for kind in ("Change", "Variance"):
        measure(f"_{title} {kind} Color", "5 Report format\\1 Colors", None, f"Font color of the {section if section == 'EBITDA' else section.lower()} {kind.lower()} on the card.",
                f'''CALCULATE( [_{kind} Color], REMOVEFILTERS( 'Income Statement' ), 'Income Statement'[Section] = "{section}" )''')
measure("Page Subtitle", "5 Report format\\2 Titles", None, "Currency, companies and period of the page.", '''
VAR _months = CALCULATETABLE( VALUES( 'Calendar'[Month] ), 'Calendar'[Is Closed] )
VAR _first = MINX( _months, 'Calendar'[Month] )
VAR _last = MAXX( _months, 'Calendar'[Month] )
VAR _company = IF( ISFILTERED( Company[Company] ), CONCATENATEX( VALUES( Company[Company] ), Company[Company], ", " ), "All companies" )
VAR _period = IF( _first = _last, FORMAT( _last, "mmm yyyy", "en-US" ), FORMAT( _first, "mmm", "en-US" ) & " to " & FORMAT( _last, "mmm yyyy", "en-US" ) )

RETURN
    SELECTEDVALUE( 'Reporting Currency'[Currency], "EUR" ) & "  |  " & _company & "  |  " & _period''')
measure("Data As Of", "5 Report format\\2 Titles", None, "Last closed month, for the top bar.", '''
VAR _last = CALCULATE( MAX( 'Calendar'[Month] ), REMOVEFILTERS( 'Calendar' ), 'Calendar'[Is Closed] )

RETURN
    "Closed months: up to " & FORMAT( _last, "mmm yyyy", "en-US" )''')

for title, other, sign, missing in [("Change Note", "EBITDA Prior Year", "ΔPY", "No data for the prior year"), ("Variance Note", "EBITDA Budget", "ΔBU", "No budget for this period")]:
    measure(title, "5 Report format\\2 Titles", None, f"Subtitle of the {sign} chart; says when there is nothing to compare with.", f'''
IF( ISBLANK( [{other}] ), "{missing}", "{sign} by section" )''')
measure("Data Checks Button", "5 Report format\\2 Titles", None, "Text of the button that opens the data checks.", '''
"Data checks: " & [Records to Correct]''')

# The first version of the statement: one measure per row, each one goes through the source rows again.
OLD = "9 Performance test\\First version"
RATE = '''LOOKUPVALUE(
                'Exchange Rates'[Rate],
                'Exchange Rates'[Month], RELATED( 'Calendar'[Month] ),
                'Exchange Rates'[Currency Code], {table}[Currency Code],
                'Exchange Rates'[Reporting Currency], _currency
            )'''
CURRENCY = 'VAR _currency = SELECTEDVALUE( \'Reporting Currency\'[Currency], "EUR" )'
DETAIL = [line for _, kind, lines in STATEMENT if kind == "Detail" for line in lines]
SALES_COLUMNS = {"Gross sales": ("", "Gross Amount"), "Discounts": ("-", "Discount Amount"),
                 "Returns": ("-", "Return Amount"), "Product cost": ("-", "Product Cost")}
CLOSE_LINES = {"Rent", "Salaries", "Social charges", "Depreciation", "Interest", "Income tax"}
for line in DETAIL:
    if line in SALES_COLUMNS:
        sign, column = SALES_COLUMNS[line]
        body = f'''
{CURRENCY}

RETURN
    SUMX(
        Sales,
        {sign}Sales[{column}]
            * {RATE.format(table="Sales")}
    )'''
    else:
        table = "'Month-End Close'" if line in CLOSE_LINES else "'Supplier Invoices'"
        body = f'''
{CURRENCY}

RETURN
    CALCULATE(
        SUMX(
            {table},
            -{table}[Amount]
                * {RATE.format(table=table).replace(chr(10), chr(10) + "    ")}
        ),
        REMOVEFILTERS( 'Income Statement' ),
        'Income Statement'[Line] = "{line}"
    )'''
    measure(f"First | {line}", OLD, AMOUNT, f"{line}, converted row by row.", body, True)
done, subtotals = [], {}
for section, kind, lines in STATEMENT:
    if kind == "Detail":
        parts = [f"[First | {line}]" for line in lines]
        if len(lines) > 1:
            measure(f"First | {section}", OLD, AMOUNT, f"{section}, sum of its rows.", "\n    + ".join(parts), True)
        done.append(f"[First | {section}]")
    elif kind == "Subtotal":
        measure(f"First | {section}", OLD, AMOUNT, f"{section}, sum of the sections above it.", "\n    + ".join(done), True)
        done = [f"[First | {section}]"]
measure("First | EBITDA margin", OLD, PERCENT, "EBITDA as a share of net sales.", "DIVIDE( [First | EBITDA], [First | Net sales] )", True)
branches = [f'''        SELECTEDVALUE( 'Income Statement'[Line] ) = "{line}", [First | {line}]''' for _, _, lines in STATEMENT for line in lines]
branches += [f'''        SELECTEDVALUE( 'Income Statement'[Section] ) = "{section}", [First | {section}]''' for section, _, _ in STATEMENT]
measure("First | Actual", OLD, AMOUNT, "Statement amount in the first version: one branch for every row.",
        "SWITCH(\n        TRUE(),\n" .replace("        TRUE", "    TRUE") + ",\n".join(b[4:] for b in branches) + ",\n    [First | Net profit]\n)", True)


def role(name):
    users = [m[0] for m in MEASURES if f"[{name}]" in m[4] and m[0] != name]
    if not users:
        return "Standalone measure."
    if len(users) == 1:
        return f"Building block of [{users[0]}]."
    if len(users) == 2:
        return f"Building block of [{users[0]}] and [{users[1]}]."
    more = len(users) - 2
    return f"Building block of [{users[0]}], [{users[1]}] and {more} other measure{'s' if more > 1 else ''}."


# ------------------------------------------------------------------ TMDL
def column_tmdl(table, name, kind, o, calculated):
    out = [f"\t/// {o['desc']}"] if o.get("desc") else []
    out += [f"\tcolumn {quote(name)}", f"\t\tdataType: {kind}"]
    if o.get("hidden"):
        out.append("\t\tisHidden")
    if o.get("key"):
        out.append("\t\tisKey")
    if o.get("fmt"):
        out.append(f"\t\tformatString: {o['fmt']}")
    out += [f"\t\tlineageTag: {tag(table + name)}", "\t\tsummarizeBy: none",
            f"\t\tsourceColumn: {'[' + name + ']' if calculated else name}"]
    if o.get("folder"):
        out.append(f"\t\tdisplayFolder: {o['folder']}")
    if o.get("sort"):
        out.append(f"\t\tsortByColumn: {quote(o['sort'])}")
    return "\n".join(out) + "\n\n\t\tannotation SummarizationSetBy = User\n"


def table_tmdl(name, t):
    out = [f"/// {t['desc']}", f"table {quote(name)}"]
    if t.get("hidden"):
        out.append("\tisHidden")
    out.append(f"\tlineageTag: {tag(name)}\n")
    if name == "Calendar":
        out.insert(-1, "\tdataCategory: Time")
    if name == "Sales":  # Power BI creates the partitions after the first refresh in the service
        out.append("\trefreshPolicy\n\t\tpolicyType: basic\n\t\trollingWindowGranularity: year\n\t\trollingWindowPeriods: 3\n"
                   "\t\tincrementalGranularity: month\n\t\tincrementalPeriods: 3\n"
                   f"\t\tsourceExpression = ```\n{indent(t['m'], 4)}\n\t\t\t\t```\n")
    out += [column_tmdl(name, *c, "dax" in t) for c in t["columns"]]
    if name == "Income Statement":
        out.append(f"\t/// Section, then line. Used in the rows of the income statement.\n\thierarchy 'Statement Rows'\n\t\tlineageTag: {tag('h')}\n\n"
                   f"\t\tlevel Section\n\t\t\tlineageTag: {tag('h1')}\n\t\t\tcolumn: Section\n\n"
                   f"\t\tlevel Line\n\t\t\tlineageTag: {tag('h2')}\n\t\t\tcolumn: Line\n")
    group = t["group"]
    if "dax" in t:
        out.append(f"\tpartition {quote(name)} = calculated\n\t\tmode: import\n\t\tsource = ```\n{indent(t['dax'], 4)}\n\t\t\t\t```\n")
    else:
        out.append(f"\tpartition {quote(name)} = m\n\t\tmode: import\n\t\tqueryGroup: '{group}'\n\t\tsource = ```\n{indent(t['m'], 4)}\n\t\t\t\t```\n")
        out.append("\tannotation PBI_ResultType = Table\n")
    return "\n".join(out)


POINTS = '"+0.0"" pp"";-0.0"" pp"";0.0"" pp"""'
CELL_FORMAT = f'''VAR _isRatio = SELECTEDVALUE( 'Income Statement'[Kind] ) = "Ratio"

RETURN
    SWITCH(
        SELECTEDVALUE( 'Statement Columns'[Kind], "AC" ),
        "Change %", "+0.0%;-0.0%;0.0%",
        "Change", IF( _isRatio, {POINTS}, "+#,0;-#,0;0" ),
        IF( _isRatio, "0.0%", "#,0;-#,0;0" )
    )'''


def measures_tmdl():
    out = ["/// All measures. Folders 1 to 4 are for report authors, 5 formats the report, 9 keeps the first version for the performance test.",
           "table _Measures", f"\tlineageTag: {tag('_Measures')}\n"]
    for name, folder, fmt, desc, dax, hidden in MEASURES:
        out += [f"\t/// {desc} {role(name)}", f"\tmeasure {quote(name)} = ```", "\t\t\t", indent(dax, 3), "\t\t\t```"]
        dynamic = None  # the ratio row needs a percentage in the same column
        if name in ("Actual", "Prior Year", "Budget Amount", "Budget to Date"):
            dynamic = '"0.0%", "#,0;-#,0;0"'
        elif name in ("Change", "Variance"):
            dynamic = f'{POINTS}, "+#,0;-#,0;0"'
        elif fmt and name != "Statement Cell":
            out.append(f"\t\tformatString: {fmt}")
        if hidden or name.startswith("_"):
            out.append("\t\tisHidden")
        out += [f"\t\tdisplayFolder: {folder}", f"\t\tlineageTag: {tag('m' + name)}\n"]
        if dynamic:
            out.append(f"\t\tformatStringDefinition = IF( SELECTEDVALUE( 'Income Statement'[Kind] ) = \"Ratio\", {dynamic} )\n")
        if name == "Statement Cell":
            out.append(f"\t\tformatStringDefinition = ```\n{indent(CELL_FORMAT, 4)}\n\t\t\t\t```\n")
    out.append(f"\tcolumn Value\n\t\tdataType: string\n\t\tisHidden\n\t\tlineageTag: {tag('mv')}\n\t\tsummarizeBy: none\n\t\tsourceColumn: Value\n")
    out.append("\tpartition _Measures = m\n\t\tmode: import\n\t\tqueryGroup: '6 Report settings'\n\t\tsource = #table(type table [Value = text], {})\n")
    return "\n".join(out)


def diagrams():
    """Dimensions in the top row, facts below them."""
    def diagram(ordinal, name, rows):
        nodes = []
        for y, row in rows:
            for i, table in enumerate(row):
                nodes.append({"location": {"x": i * 290, "y": y}, "nodeIndex": table, "nodeLineageTag": tag(table),
                              "size": {"height": 300, "width": 234}, "zIndex": len(nodes)})
        return {"ordinal": ordinal, "scrollPosition": {"x": 0, "y": 0}, "nodes": nodes, "name": name, "zoomValue": 80,
                "pinKeyFieldsToTop": False, "showExtraHeaderInfo": False, "hideKeyFieldsWhenCollapsed": False,
                "tablesLocked": False}
    views = [
        diagram(0, "All tables", [(0, ["Calendar", "Company", "Channel", "Product", "Income Statement", "Reporting Currency"]),
                                  (380, ["Sales", "Supplier Invoices", "Month-End Close", "Budget", "Statement Totals"]),
                                  (760, ["Data Checks", "Rejected Invoices", "Exchange Rates", "Statement Columns", "_Measures"])]),
        diagram(1, "Sales model", [(0, ["Calendar", "Company", "Channel", "Product"]), (380, ["Sales"])]),
        diagram(2, "Statement model", [(0, ["Calendar", "Company", "Income Statement", "Reporting Currency"]), (380, ["Statement Totals"])]),
    ]
    return {"version": "1.1.0", "diagrams": views, "selectedDiagram": "All tables", "defaultDiagram": "All tables"}


def write(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text if isinstance(text, str) else json.dumps(text, indent=2), encoding="utf-8", newline="\n")


def platform(kind):
    return {"$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
            "metadata": {"type": kind, "displayName": NAME}, "config": {"version": "2.0", "logicalId": tag(kind)}}


if __name__ == "__main__":
    for name, t in TABLES.items():
        write(DEFINITION / "tables" / f"{name}.tmdl", table_tmdl(name, t))
    write(DEFINITION / "tables" / "_Measures.tmdl", measures_tmdl())
    order = [e[0] for e in EXPRESSIONS] + [n for n, t in TABLES.items() if "m" in t] + ["_Measures"]
    write(DEFINITION / "model.tmdl", "\n".join([
        "model Model", "\tculture: en-US", "\tdefaultPowerBIDataSourceVersion: powerBI_V3", "\tsourceQueryCulture: en-US",
        "\tdataAccessOptions", "\t\tlegacyRedirects", "\t\treturnErrorValuesAsNull\n"]
        + [f"queryGroup '{g}'\n\n\tannotation PBI_QueryGroupOrder = {i}\n" for i, g in enumerate(GROUPS)]
        + ["annotation __PBI_TimeIntelligenceEnabled = 0\n", f"annotation PBI_QueryOrder = {json.dumps(order)}\n"]
        + [f"ref table {quote(n)}" for n in [*TABLES, "_Measures"]]) + "\n")
    write(DEFINITION / "expressions.tmdl", "\n".join(
        f"/// {desc}\nexpression {quote(name)} =" + (f" {m}" if group == "1 Parameters" else f" ```\n{indent(m, 3)}\n\t\t\t```")
        + f"\n\tlineageTag: {tag('e' + name)}\n\tqueryGroup: '{group}'\n\n\tannotation PBI_NavigationStepName = Navigation\n"
        for name, group, desc, m in EXPRESSIONS))
    write(DEFINITION / "relationships.tmdl", "\n".join(
        f"relationship {tag(''.join(r))}\n\tfromColumn: {quote(r[0])}.{quote(r[1])}\n\ttoColumn: {quote(r[2])}.{quote(r[3])}\n"
        for r in RELATIONSHIPS))
    write(DEFINITION / "database.tmdl", "database\n\tcompatibilityLevel: 1606\n")
    write(MODEL / "definition.pbism", {"version": "4.2", "settings": {}})
    write(MODEL / "diagramLayout.json", diagrams())
    write(MODEL / ".platform", platform("SemanticModel"))
    write(ROOT / "model" / f"{NAME}.Report" / ".platform", platform("Report"))
    write(ROOT / "model" / f"{NAME}.pbip", {"version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
                                            "settings": {"enableAutoRecovery": True}})
    print(f"{len(TABLES) + 1} tables, {len(MEASURES)} measures, {len(RELATIONSHIPS)} relationships")
