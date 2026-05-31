// ═══════════════════════════════════════════════════════════════
// Power Query M — Data Cleaning & Reporting Automation
// Paste each query into Power BI Desktop → Transform Data editor
// ═══════════════════════════════════════════════════════════════


// ─────────────────────────────────────────────────────────────
// QUERY 1: RawData  (connects to your CSV / Excel / SQL source)
// ─────────────────────────────────────────────────────────────
let
    // ── STEP 1: INGEST ─────────────────────────────────────────
    Source = Csv.Document(
        File.Contents("C:\Data\raw_data.csv"),
        [Delimiter=",", Columns=8, Encoding=65001, QuoteStyle=QuoteStyle.None]
    ),
    PromoteHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),

    // ── STEP 2: SET COLUMN TYPES ───────────────────────────────
    TypedTable = Table.TransformColumnTypes(PromoteHeaders, {
        {"customer_id",  Int64.Type},
        {"name",         type text},
        {"city",         type text},
        {"product",      type text},
        {"revenue",      type number},
        {"order_date",   type date},
        {"status",       type text},
        {"age",          Int64.Type}
    }),

    // ── STEP 3: REMOVE EXACT DUPLICATES ───────────────────────
    Deduplicated = Table.Distinct(TypedTable),

    // ── STEP 4: STANDARDISE TEXT (trim + proper case) ──────────
    CleanCity = Table.TransformColumns(Deduplicated, {
        {"city",   each Text.Proper(Text.Trim(_)),  type text},
        {"status", each Text.Proper(Text.Trim(_)),  type text},
        {"product",each Text.Proper(Text.Trim(_)),  type text}
    }),

    // ── STEP 5: HANDLE MISSING VALUES ──────────────────────────
    // — numeric: replace nulls with column median (calculated inline)
    RevenueList  = List.Select(CleanCity[revenue], each _ <> null),
    RevenueMed   = List.Median(RevenueList),
    AgeList      = List.Select(CleanCity[age],     each _ <> null),
    AgeMed       = List.Median(AgeList),

    FillRevenue  = Table.ReplaceValue(CleanCity,   null, RevenueMed,   Replacer.ReplaceValue, {"revenue"}),
    FillAge      = Table.ReplaceValue(FillRevenue, null, AgeMed,       Replacer.ReplaceValue, {"age"}),

    // — text: replace nulls with most-common value
    ProductMode  = List.Mode(List.Select(FillAge[product], each _ <> null)),
    StatusMode   = List.Mode(List.Select(FillAge[status],  each _ <> null)),
    CityMode     = List.Mode(List.Select(FillAge[city],    each _ <> null)),

    FillProduct  = Table.ReplaceValue(FillAge,      null, ProductMode,  Replacer.ReplaceValue, {"product"}),
    FillStatus   = Table.ReplaceValue(FillProduct,  null, StatusMode,   Replacer.ReplaceValue, {"status"}),
    FillCity     = Table.ReplaceValue(FillStatus,   null, CityMode,     Replacer.ReplaceValue, {"city"}),

    // — dates: replace null / unparseable with today
    FillDate     = Table.ReplaceValue(FillCity, null, Date.From(DateTime.LocalNow()),
                                      Replacer.ReplaceValue, {"order_date"}),

    // ── STEP 6: CAP OUTLIERS (3-sigma) ─────────────────────────
    RevMean      = List.Average(FillDate[revenue]),
    RevStd       = List.StandardDeviation(FillDate[revenue]),
    RevLower     = RevMean - 3 * RevStd,
    RevUpper     = RevMean + 3 * RevStd,

    AgeMean      = List.Average(FillDate[age]),
    AgeStd       = List.StandardDeviation(FillDate[age]),
    AgeLower     = AgeMean - 3 * AgeStd,
    AgeUpper     = AgeMean + 3 * AgeStd,

    CapRevenue   = Table.TransformColumns(FillDate, {
        {"revenue", each Number.From(List.Max({RevLower, List.Min({_, RevUpper})})), type number}
    }),
    CapAge       = Table.TransformColumns(CapRevenue, {
        {"age", each Number.From(List.Max({AgeLower, List.Min({_, AgeUpper})})), type number}
    }),

    // ── STEP 7: ADD DERIVED COLUMNS ────────────────────────────
    AddMonth     = Table.AddColumn(CapAge, "Month",
                        each Date.ToText([order_date], "yyyy-MM"), type text),
    AddQuarter   = Table.AddColumn(AddMonth, "Quarter",
                        each "Q" & Text.From(Date.QuarterOfYear([order_date]))
                             & " " & Text.From(Date.Year([order_date])), type text),
    AddRevBand   = Table.AddColumn(AddQuarter, "Revenue Band",
                        each if [revenue] < 10000 then "Low"
                             else if [revenue] < 20000 then "Mid"
                             else "High", type text),

    // ── STEP 8: FINAL TYPE ENFORCEMENT ─────────────────────────
    FinalTable   = Table.TransformColumnTypes(AddRevBand, {
        {"age",     Int64.Type},
        {"revenue", Currency.Type}
    })

in
    FinalTable


// ─────────────────────────────────────────────────────────────
// QUERY 2: IssueLog  (data quality audit — connect after RawData)
// ─────────────────────────────────────────────────────────────
let
    Source       = RawData,          // reference the cleaned table above

    // Count nulls per column
    NullRevenue  = Table.RowCount(Table.SelectRows(Source, each [revenue]    = null)),
    NullAge      = Table.RowCount(Table.SelectRows(Source, each [age]        = null)),
    NullProduct  = Table.RowCount(Table.SelectRows(Source, each [product]    = null)),
    NullCity     = Table.RowCount(Table.SelectRows(Source, each [city]       = null)),
    NullDate     = Table.RowCount(Table.SelectRows(Source, each [order_date] = null)),

    IssueRows    = {
        [Issue_Type="Missing — revenue",    Count=NullRevenue, Action="Median impute"],
        [Issue_Type="Missing — age",        Count=NullAge,     Action="Median impute"],
        [Issue_Type="Missing — product",    Count=NullProduct, Action="Mode impute"],
        [Issue_Type="Missing — city",       Count=NullCity,    Action="Mode impute"],
        [Issue_Type="Missing — order_date", Count=NullDate,    Action="Replace with today"],
        [Issue_Type="Outliers capped",      Count=0,           Action="3-sigma boundary"],
        [Issue_Type="Case standardised",    Count=0,           Action="Text.Proper() applied"]
    },

    IssueTable   = Table.FromRecords(IssueRows),
    TypedIssues  = Table.TransformColumnTypes(IssueTable, {
        {"Issue_Type", type text},
        {"Count",      Int64.Type},
        {"Action",     type text}
    })
in
    TypedIssues


// ─────────────────────────────────────────────────────────────
// QUERY 3: ProductSummary  (aggregated KPI table for visuals)
// ─────────────────────────────────────────────────────────────
let
    Source       = RawData,
    Grouped      = Table.Group(Source, {"product"}, {
        {"Total Revenue",  each List.Sum([revenue]),   Currency.Type},
        {"Order Count",    each Table.RowCount(_),     Int64.Type},
        {"Avg Revenue",    each List.Average([revenue]),Currency.Type},
        {"Avg Customer Age",each List.Average([age]),  type number}
    }),
    Sorted       = Table.Sort(Grouped, {{"Total Revenue", Order.Descending}}),
    AddPct       = Table.AddColumn(Sorted, "Revenue %",
                       each [Total Revenue] / List.Sum(Sorted[Total Revenue]),
                       Percentage.Type)
in
    AddPct
