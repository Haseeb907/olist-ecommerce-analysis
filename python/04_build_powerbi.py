"""Step 5 - Write the Power BI project (PBIP: TMDL model + PBIR report).

Warning: running this again overwrites changes made in Power BI Desktop.
"""
import json
import shutil
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PBI = ROOT / "powerbi"
NAME = "Olist"
MEASURE_TABLE = "Key Measures"  # never "Measures": Power BI reserves that name and refuses to open the file
MODEL, REPORT = PBI / f"{NAME}.SemanticModel", PBI / f"{NAME}.Report"
SCHEMA = "https://developer.microsoft.com/json-schemas/fabric"
DEFAULT_FOLDER = "C:\\olist-ecommerce-analysis\\"

NAVY, BLUE, ORANGE = "#0E3D7E", "#257DE0", "#F47230"     # orange always means "late / bad review"
INK, MUTED, GRID, PAGE, WHITE = "#1B2430", "#5B6675", "#E6EAF0", "#F3F5F9", "#FFFFFF"
SOFT, PALE, RUST = "#C9DAF3", "#CFE1FA", "#B5470B"         # sidebar text, data bars, orange that is readable as text


def uid(text):
    """Same text -> same id, so rebuilding does not create noisy Git changes."""
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "olist/" + text))


def write(path, content):
    path.parent.mkdir(parents=True, exist_ok=True)
    if not isinstance(content, str):
        content = json.dumps(content, indent=2, ensure_ascii=False)
    path.write_text(content, encoding="utf-8", newline="\n")


# =====================================================================
# 1. SEMANTIC MODEL (TMDL)
# =====================================================================
INT, TXT, DATE, MONEY = "int64", "string", "dateTime", "decimal"
M_TYPE = {INT: "Int64.Type", TXT: "type text", DATE: "type date", MONEY: "Currency.Type"}
# table -> (csv file, [(csv column, display name, type, options)])
TABLES = {
    "Orders": ("fact_orders", [
        ("order_key", "Order Key", INT, {"hidden": True}), ("customer_key", "Customer Key", INT, {"hidden": True}),
        ("customer_state", "State Code", TXT, {"hidden": True}), ("order_date", "Order Date", DATE, {"hidden": True}),
        ("order_status", "Order Status", TXT, {}), ("is_delivered", "Is Delivered", INT, {"hidden": True}),
        ("items", "Items", INT, {"hidden": True}), ("sellers", "Sellers", INT, {"hidden": True}),
        ("item_revenue", "Item Revenue", MONEY, {"hidden": True}), ("freight", "Freight", MONEY, {"hidden": True}),
        ("paid", "Amount Paid", MONEY, {"hidden": True}), ("review_score", "Review Score", INT, {}),
        ("delivery_days", "Delivery Days", INT, {"hidden": True}), ("delay_days", "Delay Days", INT, {"hidden": True}),
        ("delay_bucket", "Delivery Timing", TXT, {"sort": "Delivery Timing Order"}),
        ("bucket_order", "Delivery Timing Order", INT, {"hidden": True}),
        ("delivery_status", "Delivery Status", TXT, {}), ("seller_group", "Sellers in Order", TXT, {})]),
    "Order Items": ("fact_items", [
        ("order_key", "Order Key", INT, {"hidden": True}), ("order_item_id", "Item Number", INT, {"hidden": True}),
        ("customer_key", "Customer Key", INT, {"hidden": True}), ("customer_state", "State Code", TXT, {"hidden": True}),
        ("order_date", "Order Date", DATE, {"hidden": True}), ("category_key", "Category Key", INT, {"hidden": True}),
        ("is_delivered", "Is Delivered", INT, {"hidden": True}), ("price", "Price", MONEY, {"hidden": True}),
        ("freight_value", "Freight", MONEY, {"hidden": True})]),
    # never call this table "Date": Power Query then reports a cyclic reference
    "Calendar": ("dim_date", [
        ("date", "Date", DATE, {"key": True}), ("year", "Year", INT, {}), ("month_no", "Month Number", INT, {"hidden": True}),
        ("month", "Month", TXT, {"sort": "Month Number"}), ("quarter", "Quarter", TXT, {}), ("month_start", "Month Start", DATE, {"format": "mmm yyyy"}),
        ("year_month", "Year Month", TXT, {}), ("complete_month", "Complete Month", INT, {"hidden": True})]),
    "State": ("dim_state", [("state", "State Code", TXT, {"key": True}), ("state_name", "State", TXT, {}), ("region", "Region", TXT, {})]),
    "Category": ("dim_category", [("category_key", "Category Key", INT, {"key": True, "hidden": True}),
                                  ("category", "Category", TXT, {})]),
    "Customer": ("dim_customer", [
        ("customer_key", "Customer Key", INT, {"key": True, "hidden": True}), ("segment", "Segment", TXT, {}),
        ("orders_group", "Orders per Customer", TXT, {}), ("frequency", "Lifetime Orders", INT, {"hidden": True}),
        ("recency", "Days Since Last Order", INT, {"hidden": True}), ("monetary", "Lifetime Spend", MONEY, {"hidden": True}),
        ("r_score", "R Score", INT, {}), ("f_score", "F Score", INT, {}), ("m_score", "M Score", INT, {})]),
}
RELATIONSHIPS = [(f, c, t, k) for f in ("Orders", "Order Items") for c, t, k in
                 (("Order Date", "Calendar", "Date"), ("State Code", "State", "State Code"),
                  ("Customer Key", "Customer", "Customer Key"))] + [("Order Items", "Category Key", "Category", "Category Key")]

BRL, BRL2, WHOLE, PCT, DEC1, DEC2 = '"R$ "#,##0', '"R$ "#,##0.00', "#,##0", "0.0%", "0.0", "0.00"


def growth_text(measure, decimals="0"):
    return (f'IF (\n    ISBLANK ( {measure} ),\n    "No 2017 data to compare",\n'
            f'    FORMAT ( {measure}, "+{decimals}%;-{decimals}%;{decimals}%" ) & " vs Jan-Aug 2017"\n)')


MEASURES = [  # (name, folder, format, description, DAX)
    ("Revenue", "Sales", BRL, "Item prices on delivered orders, without freight.",
     "CALCULATE ( SUM ( 'Order Items'[Price] ), 'Order Items'[Is Delivered] = 1 )"),
    ("Freight Charged", "Sales", BRL, "Freight on delivered orders.",
     "CALCULATE ( SUM ( 'Order Items'[Freight] ), 'Order Items'[Is Delivered] = 1 )"),
    ("Freight % of Revenue", "Sales", PCT, "Freight compared with item revenue.", "DIVIDE ( [Freight Charged], [Revenue] )"),
    ("Delivered Orders", "Sales", WHOLE, "Number of different delivered orders.",
     "CALCULATE ( DISTINCTCOUNT ( 'Order Items'[Order Key] ), 'Order Items'[Is Delivered] = 1 )"),
    ("Average Order Value", "Sales", BRL2, "Revenue per delivered order.", "DIVIDE ( [Revenue], [Delivered Orders] )"),
    ("Revenue Last Year", "Sales", BRL, "Same dates one year earlier, complete months only.",
     "VAR CurrentDates =\n    CALCULATETABLE ( VALUES ( 'Calendar'[Date] ), 'Calendar'[Complete Month] = 1 )\nRETURN\n"
     "    CALCULATE ( [Revenue], SAMEPERIODLASTYEAR ( CurrentDates ), 'Calendar'[Complete Month] = 1 )"),
    ("Revenue YoY %", "Sales", PCT, "Growth against the same month last year. Use it by month.",
     "VAR LastYear = [Revenue Last Year]\nRETURN\n    IF ( NOT ISBLANK ( LastYear ), DIVIDE ( [Revenue] - LastYear, LastYear ) )"),
    ("Growth Jan-Aug 2018 vs 2017", "Sales", PCT, "Fair comparison: January to August in both years. Ignores the year slicer.",
     "VAR Rev2017 =\n    CALCULATE ( [Revenue], REMOVEFILTERS ( 'Calendar' ), 'Calendar'[Year] = 2017, 'Calendar'[Month Number] <= 8 )\n"
     "VAR Rev2018 =\n    CALCULATE ( [Revenue], REMOVEFILTERS ( 'Calendar' ), 'Calendar'[Year] = 2018, 'Calendar'[Month Number] <= 8 )\n"
     "RETURN\n    DIVIDE ( Rev2018 - Rev2017, Rev2017 )"),
    ("Deliveries", "Delivery", WHOLE, "Delivered orders with a known delivery date.",
     "CALCULATE ( COUNTROWS ( Orders ), NOT ISBLANK ( Orders[Delay Days] ) )"),
    ("Late Deliveries", "Delivery", WHOLE, "Delivered after the promised calendar day.",
     "CALCULATE ( COUNTROWS ( Orders ), Orders[Delay Days] > 0 )"),
    ("Late Delivery %", "Delivery", PCT, "Share of deliveries that arrived late.", 
     "IF ( [Deliveries] > 0, DIVIDE ( [Late Deliveries] + 0, [Deliveries] ) )"),
    ("Average Delivery Days", "Delivery", DEC1, "Calendar days from order to delivery.", "AVERAGE ( Orders[Delivery Days] )"),
    ("Reviews", "Reviews", WHOLE, "Reviewed delivered orders (latest review per order).",
     "CALCULATE ( COUNT ( Orders[Review Score] ), Orders[Is Delivered] = 1 )"),
    ("Bad Reviews", "Reviews", WHOLE, "Delivered orders with 1 or 2 stars.",
     "CALCULATE ( [Reviews], NOT ISBLANK ( Orders[Review Score] ) && Orders[Review Score] <= 2 )"),
    ("Bad Review %", "Reviews", PCT, "Share of reviews with 1 or 2 stars.", "DIVIDE ( [Bad Reviews], [Reviews] )"),
    ("Average Review Score", "Reviews", DEC2, "Average stars (1 to 5) on delivered orders.",
     "CALCULATE ( AVERAGE ( Orders[Review Score] ), Orders[Is Delivered] = 1 )"),
    ("Bad Reviews from Late Orders %", "Reviews", PCT, "How much of the bad-review problem comes with late delivery.",
     "DIVIDE ( CALCULATE ( [Bad Reviews], Orders[Delay Days] > 0 ), [Bad Reviews] )"),
    ("Customers", "Customers", WHOLE, "Different people with a delivered order (customer_unique_id).",
     "CALCULATE ( DISTINCTCOUNT ( Orders[Customer Key] ), Orders[Is Delivered] = 1 )"),
    ("Repeat Customers", "Customers", WHOLE, "Customers with two or more delivered orders in the full dataset.",
     "CALCULATE ( [Customers], Customer[Lifetime Orders] > 1 )"),
    ("Repeat Customer %", "Customers", PCT, "Share of customers who bought again.", "DIVIDE ( [Repeat Customers], [Customers] )"),
    ("Revenue per Customer", "Customers", BRL2, "Revenue divided by customers.", "DIVIDE ( [Revenue], [Customers] )"),
    ("Repeat Customer Revenue %", "Customers", PCT, "Share of revenue from customers who bought again.",
     "DIVIDE ( CALCULATE ( [Revenue], Customer[Lifetime Orders] > 1 ), [Revenue] )"),
    ("Average Days Since Last Order", "Customers", WHOLE, "Average recency, counted at the end of the dataset.",
     "CALCULATE (\n    AVERAGE ( Customer[Days Since Last Order] ),\n"
     "    CROSSFILTER ( Orders[Customer Key], Customer[Customer Key], BOTH )\n)"),
    ("Orders Growth Jan-Aug", "Sales", PCT, "Delivered orders, January to August 2018 against 2017.",
     "VAR Orders2017 =\n    CALCULATE ( [Delivered Orders], REMOVEFILTERS ( 'Calendar' ), 'Calendar'[Year] = 2017, 'Calendar'[Month Number] <= 8 )\n"
     "VAR Orders2018 =\n    CALCULATE ( [Delivered Orders], REMOVEFILTERS ( 'Calendar' ), 'Calendar'[Year] = 2018, 'Calendar'[Month Number] <= 8 )\n"
     "RETURN\n    DIVIDE ( Orders2018 - Orders2017, Orders2017 )"),
    ("Order Value Growth Jan-Aug", "Sales", PCT, "Average order value, January to August 2018 against 2017.",
     "DIVIDE ( 1 + [Growth Jan-Aug 2018 vs 2017], 1 + [Orders Growth Jan-Aug] ) - 1"),
    ("Bad Review % Late", "Reviews", PCT, "Bad reviews on late orders.", "CALCULATE ( [Bad Review %], Orders[Delivery Status] = \"Late\" )"),
    ("Bad Review % On Time", "Reviews", PCT, "Bad reviews on on-time orders.", "CALCULATE ( [Bad Review %], Orders[Delivery Status] = \"On time\" )"),
] + [(f"Axis {n}", "Axis", "0", "Chart scale: longest bar plus 18%, so its label fits beside it.", f"MAXX ( VALUES ( {c} ), {x} ) * 1.18") for n, c, x in [
    ("Category", "Category[Category]", "[Revenue]"), ("State", "State[State]", "[Revenue]"),
    ("Segment", "Customer[Segment]", "[Revenue]"), ("Order Count", "Customer[Orders per Customer]", "[Customers]"),
]] + [(n, "Card text", None, d, x) for n, d, x in [
    ("Text Revenue", "Line under the revenue card.", growth_text("[Growth Jan-Aug 2018 vs 2017]")),
    ("Text Orders", "Line under the orders card.", growth_text("[Orders Growth Jan-Aug]")),
    ("Text Order Value", "Line under the order value card.", growth_text("[Order Value Growth Jan-Aug]", "0.0")),
    ("Text Freight", "Line under the freight card.", '"R$ " & FORMAT ( [Freight Charged], "#,##0" ) & " freight charged"'),
    ("Text Late", "Line under the late delivery card.", 'FORMAT ( [Late Deliveries] + 0, "#,##0" ) & " of " & FORMAT ( [Deliveries] + 0, "#,##0" ) & " deliveries"'),
    ("Text Days", "Line under the delivery time card.",
     '"Late orders: " & FORMAT ( CALCULATE ( [Average Delivery Days], Orders[Delivery Status] = "Late" ), "0.0" ) & " days"'),
    ("Text Score", "Line under the review score card.",
     '"Late " & FORMAT ( CALCULATE ( [Average Review Score], Orders[Delivery Status] = "Late" ), "0.00" ) & "  |  On time " '
     '& FORMAT ( CALCULATE ( [Average Review Score], Orders[Delivery Status] = "On time" ), "0.00" )'),
    ("Text Bad", "Line under the bad review card.", 'FORMAT ( [Bad Reviews] + 0, "#,##0" ) & " of " & FORMAT ( [Reviews] + 0, "#,##0" ) & " reviews"'),
    ("Text Late Share", "Line under the late share card.",
     '"from " & FORMAT ( DIVIDE ( CALCULATE ( [Reviews], Orders[Delivery Status] = "Late" ), [Reviews] ), "0.0%" ) & " of reviews"'),
    ("Text Customers", "Line under the customers card.", 'FORMAT ( [Delivered Orders] + 0, "#,##0" ) & " delivered orders"'),
    ("Text Repeat", "Line under the repeat customers card.", '"with 2 or more orders"'),
    ("Text Repeat Rate", "Line under the repeat rate card.", 'FORMAT ( 1 - [Repeat Customer %], "0.0%" ) & " bought only once"'),
    ("Text Customer Value", "Line under the revenue per customer card.",
     '"Repeat customers: R$ " & FORMAT ( CALCULATE ( [Revenue per Customer], Customer[Lifetime Orders] > 1 ), "#,##0" )'),
    ("Text Repeat Revenue", "Line under the repeat revenue card.",
     '"R$ " & FORMAT ( CALCULATE ( [Revenue], Customer[Lifetime Orders] > 1 ) + 0, "#,##0" )'),
    ("Insight Sales", "Headline on the main sales chart. Changes with the slicers.",
     "VAR RevenueGrowth = [Growth Jan-Aug 2018 vs 2017]\nVAR OrderGrowth = [Orders Growth Jan-Aug]\nVAR ValueGrowth = [Order Value Growth Jan-Aug]\nRETURN\n"
     "    IF (\n        ISBLANK ( RevenueGrowth ),\n        \"Not enough data to compare 2017 and 2018\",\n"
     "        \"Revenue \" & FORMAT ( RevenueGrowth, \"+0%;-0%;0%\" ) & \", orders \" & FORMAT ( OrderGrowth, \"+0%;-0%;0%\" )\n"
     "            & \", average order value \" & FORMAT ( ValueGrowth, \"+0.0%;-0.0%;0.0%\" )\n    )"),
    ("Insight Delivery", "Headline on the main review chart. Changes with the slicers.",
     "VAR LateBad = [Bad Review % Late]\nVAR OnTimeBad = [Bad Review % On Time]\nRETURN\n"
     "    IF (\n        ISBLANK ( LateBad ) || ISBLANK ( OnTimeBad ),\n        \"Not enough reviews to compare late and on-time orders\",\n"
     "        FORMAT ( LateBad, \"0%\" ) & \" of late orders get a bad review, against \" & FORMAT ( OnTimeBad, \"0%\" ) & \" on time\"\n    )"),
    ("Insight Customers", "Headline on the main customer chart. Changes with the slicers.",
     'FORMAT ( [Repeat Customer %] + 0, "0.0%" ) & " of customers bought again and brought " & FORMAT ( [Repeat Customer Revenue %] + 0, "0.0%" ) & " of revenue"'),
    ("Late Color", "Orange text when 10% or more of deliveries are late.", f'IF ( [Late Delivery %] >= 0.1, "{RUST}", "{INK}" )'),
]]


def q(name):
    return name if name.isalnum() else f"'{name}'"


def tmdl_table(name, csv, cols):
    out = [f"table {q(name)}", f"\tlineageTag: {uid(name)}"]
    if name == "Calendar":
        out.append("\tdataCategory: Time")
    for _, col, typ, opt in cols:
        out += ["", f"\tcolumn {q(col)}", f"\t\tdataType: {typ}"]
        if opt.get("key") and name == "Calendar":  # only the date table needs a marked key
            out.append("\t\tisKey")
        if opt.get("hidden"):
            out.append("\t\tisHidden")
        if typ == DATE:
            out.append(f"\t\tformatString: {opt.get('format', 'yyyy-mm-dd')}")
        elif typ == MONEY:
            out.append("\t\tformatString: #,##0.00")
        elif typ == INT:
            out.append("\t\tformatString: 0")
        out += [f"\t\tlineageTag: {uid(name + col)}", "\t\tsummarizeBy: none", f"\t\tsourceColumn: {col}"]
        if opt.get("sort"):
            out.append(f"\t\tsortByColumn: {q(opt['sort'])}")
        out += ["", "\t\tannotation SummarizationSetBy = User"]
        if typ == DATE:
            out += ["", "\t\tannotation UnderlyingDateTimeDataType = Date"]
    ren = ", ".join(f'{{"{a}", "{b}"}}' for a, b, *_ in cols)
    types = ", ".join(f'{{"{b}", {M_TYPE[t]}}}' for _, b, t, _ in cols)
    out += ["", f"\tpartition {q(name)} = m", "\t\tmode: import", "\t\tsource =", "\t\t\t\tlet",
            f'\t\t\t\t    Source = Csv.Document(File.Contents(ProjectFolder & "data\\processed\\{csv}.csv"), '
            "[Delimiter = \",\", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),",
            "\t\t\t\t    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),",
            f"\t\t\t\t    Renamed = Table.RenameColumns(Headers, {{{ren}}}),",
            '\t\t\t\t    EmptyToNull = Table.ReplaceValue(Renamed, "", null, Replacer.ReplaceValue, Table.ColumnNames(Renamed)),',
            f'\t\t\t\t    Typed = Table.TransformColumnTypes(EmptyToNull, {{{types}}}, "en-US")',
            "\t\t\t\tin", "\t\t\t\t    Typed", "", "\tannotation PBI_ResultType = Table", ""]
    return "\n".join(out)


def tmdl_measures():
    out = [f"table {q(MEASURE_TABLE)}", f"\tlineageTag: {uid(MEASURE_TABLE)}"]
    for name, folder, fmt, desc, dax in MEASURES:
        out += ["", f"\t/// {desc}"]
        if "\n" in dax:
            out += [f"\tmeasure {q(name)} ="] + ["\t\t\t" + line for line in dax.split("\n")]
        else:
            out.append(f"\tmeasure {q(name)} = {dax}")
        out += ([f"\t\tformatString: {fmt}"] if fmt else []) + [f"\t\tdisplayFolder: {folder}", f"\t\tlineageTag: {uid('m' + name)}"]
    out += ["", "\tcolumn Placeholder", "\t\tdataType: int64", "\t\tisHidden", f"\t\tlineageTag: {uid('Placeholder')}",
            "\t\tsummarizeBy: none", "\t\tsourceColumn: Placeholder", "",
            f"\tpartition {q(MEASURE_TABLE)} = m", "\t\tmode: import", "\t\tsource =", "\t\t\t\tlet",
            "\t\t\t\t    Source = #table(type table [Placeholder = Int64.Type], {{1}})", "\t\t\t\tin", "\t\t\t\t    Source", "",
            "\tannotation PBI_ResultType = Table", ""]
    return "\n".join(out)


def build_model():
    shutil.rmtree(MODEL, ignore_errors=True)
    d = MODEL / "definition"
    write(d / "database.tmdl", "database\n\tcompatibilityLevel: 1601\n")
    order = list(TABLES) + [MEASURE_TABLE]
    write(d / "model.tmdl", "\n".join([
        "model Model", "\tculture: en-US", "\tdefaultPowerBIDataSourceVersion: powerBI_V3", "\tdiscourageImplicitMeasures",
        "\tsourceQueryCulture: en-US", "\tdataAccessOptions", "\t\tlegacyRedirects", "\t\treturnErrorValuesAsNull", "",
        "annotation __PBI_TimeIntelligenceEnabled = 0", "",
        "annotation PBI_QueryOrder = " + json.dumps(["ProjectFolder"] + order), ""] + [f"ref table {q(t)}" for t in order] + [""]))
    write(d / "expressions.tmdl",
          "/// Folder that contains this project. Must end with a backslash.\n"
          f'expression ProjectFolder = "{DEFAULT_FOLDER}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
          f"\tlineageTag: {uid('ProjectFolder')}\n\n\tannotation PBI_ResultType = Text\n")
    write(d / "relationships.tmdl", "\n".join(
        f"relationship {uid(f + c + t)}\n\tfromColumn: {q(f)}.{q(c)}\n\ttoColumn: {q(t)}.{q(k)}\n" for f, c, t, k in RELATIONSHIPS))
    for name, (csv, cols) in TABLES.items():
        write(d / "tables" / f"{name}.tmdl", tmdl_table(name, csv, cols))
    write(d / "tables" / f"{MEASURE_TABLE}.tmdl", tmdl_measures())
    write(MODEL / "definition.pbism", {"$schema": f"{SCHEMA}/item/semanticModel/definitionProperties/1.0.0/schema.json",
                                       "version": "4.0", "settings": {}})
    write(MODEL / ".pbi/editorSettings.json", {"$schema": f"{SCHEMA}/item/semanticModel/editorSettings/1.0.0/schema.json"})
    platform(MODEL, "SemanticModel")


def platform(folder, kind):
    write(folder / ".platform", {"$schema": f"{SCHEMA}/gitIntegration/platformProperties/2.0.0/schema.json",
                                 "metadata": {"type": kind, "displayName": NAME},
                                 "config": {"version": "2.0", "logicalId": uid(kind)}})


# =====================================================================
# 2. REPORT (PBIR)
# =====================================================================
MEASURE_NAMES = {m[0] for m in MEASURES}


def lit(v):
    if isinstance(v, bool):
        v = "true" if v else "false"
    elif isinstance(v, (int, float)):
        v = f"{v}D"
    else:
        v = "'" + v.replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": v}}}


def color(hex_):
    return {"solid": {"color": lit(hex_)}}


def props(selector=None, **kw):
    e = {"properties": {k: (v if isinstance(v, dict) else lit(v)) for k, v in kw.items()}}
    if selector:
        e["selector"] = selector
    return e


def ref(field, source=None):
    """'Revenue' = a measure; 'Table.Column' = a column."""
    src = {"Source": source} if source else None
    if field in MEASURE_NAMES:
        return {"Measure": {"Expression": {"SourceRef": src or {"Entity": MEASURE_TABLE}}, "Property": field}}
    table, col = field.split(".")
    return {"Column": {"Expression": {"SourceRef": src or {"Entity": table}}, "Property": col}}


def proj(field, label=None, active=False):
    entity = f"{MEASURE_TABLE}.{field}" if field in MEASURE_NAMES else field
    p = {"field": ref(field), "queryRef": entity, "nativeQueryRef": field.split(".")[-1]}
    if active:
        p["active"] = True
    if label:
        p["displayName"] = label
    return p


def value_filter(key, field, op, value):
    """op: 0 equals, 4 less than or equal."""
    return {"name": uid(key + field)[:20].replace("-", ""), "field": ref(field), "type": "Advanced",
            "filter": {"Version": 2, "From": [{"Name": "t", "Entity": field.split(".")[0], "Type": 0}],
                       "Where": [{"Condition": {"Comparison": {"ComparisonKind": op, "Left": ref(field, "t"),
                                                               "Right": {"Literal": {"Value": f"{value}L"}}}}}]},
            "howCreated": "User"}


def top_filter(key, field, measure, n):
    table = field.split(".")[0]
    return {"name": uid(key + "top")[:20].replace("-", ""), "field": ref(field), "type": "TopN",
            "filter": {"Version": 2, "From": [
                {"Name": "subquery", "Type": 2, "Expression": {"Subquery": {"Query": {
                    "Version": 2, "From": [{"Name": "c", "Entity": table, "Type": 0}, {"Name": "m", "Entity": MEASURE_TABLE, "Type": 0}],
                    "Select": [{**ref(field, "c"), "Name": "field"}],
                    "OrderBy": [{"Direction": 2, "Expression": ref(measure, "m")}], "Top": n}}}},
                {"Name": "c", "Entity": table, "Type": 0}],
                "Where": [{"Condition": {"In": {"Expressions": [ref(field, "c")], "Table": {"SourceRef": {"Source": "subquery"}}}}}]},
            "howCreated": "User"}


def is_value(field, value):
    return {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": ref(field),
                                                 "Right": {"Literal": {"Value": f"'{value}'"}}}}}]}


def page_id(key):
    return uid(key).replace("-", "")[:20]


def show(on):
    return [props(show=on)]


PLAIN = {"background": show(False), "border": show(False), "dropShadow": show(False)}
PANEL = {"background": [props(show=True, color=color(WHITE), transparency=0)],
         "border": [props(show=True, color=color(GRID), radius=8)],
         "dropShadow": [props(show=True, preset="Custom", position="Outer", color=color("#1B2430"), transparency=90,
                              shadowSpread=1, shadowBlur=8, angle=90, shadowDistance=2)]}
MENU = [("overview", "Overview"), ("sales", "Sales"), ("delivery", "Delivery"), ("customers", "Customers")]
X0, WIDTH = 216, 1048                      # content area to the right of the sidebar
ROW1, ROW2, ROW_H = 196, 456, 248          # two rows of charts


class Page:
    def __init__(self, key, title, subtitle, slicers):
        self.key, self.title, self.visuals = key, title, []
        self.block("sidebar", 0, 0, 200, 720, NAVY)
        self.text("brand", 8, 8, 184, 68, [("Olist", 18, True, WHITE), ("E-commerce Analysis", 10, False, SOFT)])
        for n, (k, label) in enumerate(MENU):
            self.button(k, label, 12, 84 + n * 36, 176, 32, k == key)
        self.text("filters", 8, 230, 184, 30, [("FILTERS", 9, True, SOFT)])
        for n, (label, field, sync, limit) in enumerate(slicers):
            self.add("slicer", "slicer" + field, 12, 262 + n * 66, 176, 60, roles={"Values": [proj(field, active=True)]}, title=label, sync=sync, filters=limit,
                     alt=f"Filter by {label}", container={**PLAIN, "background": PANEL["background"], "border": [props(show=True, color=color(WHITE), radius=6)]},
                     objects={"data": [props(mode="Dropdown")], "header": [props(show=False)],
                              "general": [props(selfFilterEnabled=label in ("Customer state", "Product category"))],  # search box in long lists
                              "selection": [props(selectAllCheckboxEnabled=True, singleSelect=False)]})
        self.clear(12, 262 + len(slicers) * 66 + 4)
        self.text("source", 8, 646, 184, 66, [("Delivered orders, 2016-2018", 8, False, SOFT), ("Amounts in Brazilian reais (R$)", 8, False, SOFT)])
        self.text("header", X0 - 6, 6, WIDTH + 12, 74, [(title, 18, True, INK), (subtitle, 10, False, MUTED)])

    def add(self, kind, key, x, y, w, h, roles=None, sort=None, objects=None, container=None, title=None, subtitle=None,
            filters=None, sync=None, alt=None, extra=None):
        z = (len(self.visuals) + 1) * 1000
        v = {"visualType": kind}
        if roles:
            v["query"] = {"queryState": {r: {"projections": p} for r, p in roles.items()}}
            if sort:
                v["query"]["sortDefinition"] = {"sort": [{"field": ref(sort[0]), "direction": sort[1]}], "isDefaultSort": False}
        if objects:
            v["objects"] = objects
        box = dict(container or PLAIN)
        live = bool(title) and title.startswith("Insight ")  # headline measure that changes with the slicers
        box["title"] = [props(show=True, text={"expr": ref(title)} if live else title, titleWrap=True,
                              **({"fontSize": 12} if live else {}))] if title else show(False)
        if subtitle:
            box["subTitle"] = [props(show=True, text={"expr": ref(subtitle)} if subtitle.startswith("Text ") else subtitle, fontSize=9, fontColor=color(MUTED), titleWrap=True)]
        box["general"] = [props(altText=alt or subtitle or title or key)]
        v["visualContainerObjects"] = box
        if sync:
            v["syncGroup"] = {"groupName": sync, "fieldChanges": True, "filterChanges": True}
        v["drillFilterOtherVisuals"] = True
        out = {"$schema": f"{SCHEMA}/item/report/definition/visualContainer/2.1.0/schema.json", "name": uid(self.key + key).replace("-", "")[:20],
               "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}, "visual": v, **(extra or {})}
        if filters:
            out["filterConfig"] = {"filters": filters}
        self.visuals.append(out)

    # ---- building blocks ----
    def text(self, key, x, y, w, h, lines, container=None):
        self.add("textbox", key, x, y, w, h, container=container, alt=" ".join(t[0] for t in lines), objects={"general": [{"properties": {"paragraphs": [
            {"textRuns": [{"value": t, "textStyle": {"fontSize": f"{size}pt", "color": c, **({"fontWeight": "bold"} if b else {})}}]} for t, size, b, c in lines]}}]})

    def block(self, key, x, y, w, h, fill):
        self.text(key, x, y, w, h, [("", 8, False, WHITE)], {**PLAIN, "background": [props(show=True, color=color(fill), transparency=0)]})

    def button(self, target, label, x, y, w, h, current):
        d = {"id": "default"}
        self.add("actionButton", "menu" + target, x, y, w, h, alt=f"Go to {label}", extra={"howCreated": "InsertVisualButton"},
                 container={**PLAIN, "visualLink": [props(show=True, type="PageNavigation", navigationSection=page_id(target), tooltip=f"Go to {label}")]},
                 objects={"icon": [props(d, shapeType="blank"), props(show=False)],
                          "text": [props(show=True), props(d, text=label, fontColor=color(WHITE if current else SOFT), fontSize=11, bold=current)],
                          "outline": [props(show=False)],
                          "fill": [props(show=True), props(d, fillColor=color(BLUE if current else NAVY), transparency=0)],
                          "shape": [props(d, roundEdge={"expr": {"Literal": {"Value": "8L"}}})]})

    def clear(self, x, y):
        """One click removes every slicer choice on the page."""
        d = {"id": "default"}
        self.add("actionButton", "clear", x, y, 176, 30, alt="Clear all filters", extra={"howCreated": "InsertVisualButton"},
                 container={**PLAIN, "visualLink": [props(show=True, type="ClearAllSlicers", tooltip="Clear all filters on this page")]},
                 objects={"icon": [props(d, shapeType="blank"), props(show=False)],
                          "text": [props(show=True), props(d, text="Clear all filters", fontColor=color(WHITE), fontSize=10)],
                          "outline": [props(show=True), props(d, lineColor=color(SOFT), weight=1)],
                          "fill": [props(show=True), props(d, fillColor=color(NAVY), transparency=0)],
                          "shape": [props(d, roundEdge={"expr": {"Literal": {"Value": "8L"}}})]})

    def cards(self, items):
        """Each number is ONE visual (label, detail, value), so its parts cannot be dragged apart."""
        gap = 12
        w = round((WIDTH - gap * (len(items) - 1)) / len(items))
        for n, (label, measure, units, precision, small, tone) in enumerate(items):
            labels = dict(color=color(tone), fontSize=22, labelDisplayUnits=units, labelPrecision={"expr": {"Literal": {"Value": f"{precision}L"}}})
            self.add("card", "card" + measure, min(X0 + n * (w + gap), X0 + WIDTH - w), 84, w, 100, roles={"Values": [proj(measure)]},
                     title=label, subtitle=small, alt=label, container=PANEL, objects={"labels": [props(**labels)], "categoryLabels": show(False)})
            box = self.visuals[-1]["visual"]["visualContainerObjects"]
            box["title"][0]["properties"].update(alignment=lit("center"), fontSize=lit(11), fontColor=color(INK))
            box["subTitle"][0]["properties"].update(alignment=lit("center"))

    def chart(self, kind, key, box, title, category, values, sort, subtitle=None, series=None, tone=BLUE, labels=True, tips=(),
              filters=None, points=None, precision=None, units=0, top=None):
        roles = {"Category": [proj(category, active=True)]}
        if series:
            roles["Series"] = [proj(series)]
        roles["Y"] = [proj(v) for v in values]
        if tips:
            roles["Tooltips"] = [proj(t) for t in tips]
        lab = dict(show=labels, fontSize=9, color=color(INK), labelDisplayUnits=units, labelPosition="OutsideEnd")
        if precision is not None:
            lab["labelPrecision"] = {"expr": {"Literal": {"Value": f"{precision}L"}}}
        cat = dict(showAxisTitle=False, fontSize=9, labelColor=color(MUTED), gridlineShow=False)
        if kind == "clusteredBarChart":
            cat["maxMarginFactor"] = {"expr": {"Literal": {"Value": "40L"}}}
        val = dict(show=not labels, showAxisTitle=False, gridlineShow=not labels, gridlineColor=color(GRID), fontSize=9, labelColor=color(MUTED), start=0)
        if top:  # a fixed maximum, or a measure that follows the slicers
            val["end"] = {"expr": ref(top)} if top in MEASURE_NAMES else top
        # a white background keeps a label readable if it still lands on a bar
        lab.update(enableBackground=True, backgroundColor=color(WHITE), backgroundTransparency=15)
        # one color per measure: line charts only take it with the measure named
        named = [] if series else [props({"metadata": f"{MEASURE_TABLE}.{values[0]}"}, fill=color(tone))]
        obj = {"categoryAxis": [props(**cat)],
               "valueAxis": [props(**val)],
               "labels": [props(**lab)], "legend": [props(show=bool(series), position="Top", showTitle=False, fontSize=9, labelColor=color(MUTED))],
               "dataPoint": ([] if series else [props(fill=color(tone))]) + (named if kind in ("lineChart", "areaChart") else []) + (points or [])}
        if kind in ("lineChart", "areaChart"):
            obj["lineStyles"] = [props(strokeWidth=3 if kind == "areaChart" else 2, showMarker=False)]
        self.add(kind, key, *box, roles=roles, sort=sort, objects=obj, title=title, subtitle=subtitle, filters=filters, container=PANEL)

    def table(self, key, box, title, columns, sort, widths, subtitle=None, bars=(), flags=(), filters=None):
        """bars: measures shown with data bars. flags: measures whose text color comes from 'Late Color'."""
        name = lambda m: f"{MEASURE_TABLE}.{m}"
        obj = {"grid": [props(gridHorizontal=True, gridHorizontalColor=color(GRID), gridVertical=False, rowPadding=3)],
               "columnHeaders": [props(bold=True, fontColor=color(MUTED), backColor=color(WHITE), fontSize=9, autoSizeColumnWidth=False)],
               "columnWidth": [props({"metadata": name(f) if f in MEASURE_NAMES else f}, value=w) for (f, _), w in zip(columns, widths)],
               "values": [props(fontSize=9, fontColorPrimary=color(INK), fontColorSecondary=color(INK), backColorPrimary=color(WHITE), backColorSecondary=color("#F8FAFC"))] +
                         [{"properties": {"fontColor": {"solid": {"color": {"expr": ref("Late Color")}}}},
                           "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": name(m)}} for m in flags],
               "total": [props(totals=True, fontColor=color(INK), backColor=color(PAGE))]}
        if bars:
            obj["columnFormatting"] = [{"properties": {"dataBars": {
                "positiveColor": color(PALE), "negativeColor": color(ORANGE), "axisColor": color(GRID),
                "reverseDirection": lit(False), "hideText": lit(False)}}, "selector": {"metadata": name(m)}} for m in bars]
        self.add("tableEx", key, *box, roles={"Values": [proj(f, label) for f, label in columns]}, sort=sort, title=title, subtitle=subtitle,
                 filters=filters, objects=obj, container=PANEL)

    def advice(self, key, x, w, number, heading, body, measure):
        self.text(key, x, 510, w, 194, [(f"{number}", 20, True, BLUE), (heading, 12, True, INK), (body, 10, False, MUTED), ("", 6, False, MUTED), (measure, 9, True, INK)], PANEL)


def pages():
    full = [value_filter("x", "Calendar.Complete Month", 0, 1)]
    asc = ("Calendar.Month Start", "Ascending")
    dated = [value_filter("b", "Orders.Delivery Timing Order", 4, 6)]
    common = [("Year", "Calendar.Year", "Year", None), ("Quarter", "Calendar.Quarter", "Quarter", None),
              ("Region", "State.Region", "Region", None), ("Customer state", "State.State", "State", None)]
    wide, narrow, half = 690, 346, 518
    xn, xh = X0 + wide + 12, X0 + half + 12
    late_pts = [props(is_value("Orders.Delivery Timing", b), fill=color(ORANGE)) for b in ("1-3 days late", "4-7 days late", "8+ days late")]
    status_pts = [props(is_value("Orders.Delivery Status", "On time"), fill=color(BLUE)),
                  props(is_value("Orders.Delivery Status", "Late"), fill=color(ORANGE))]
    revenue = ("Revenue", "Revenue", 0, 2, "Text Revenue", NAVY)
    orders = ("Delivered orders", "Delivered Orders", 1, 0, "Text Orders", NAVY)
    late = ("Late deliveries", "Late Delivery %", 1, 1, "Text Late", RUST)
    score = ("Average review (1 to 5)", "Average Review Score", 1, 2, "Text Score", NAVY)
    repeat = ("Repeat customer rate", "Repeat Customer %", 1, 1, "Text Repeat Rate", NAVY)
    order_tips = ["Delivered Orders", "Average Order Value", "Late Delivery %", "Average Review Score"]

    def revenue_chart(p, box):
        p.chart("areaChart", "rev", box, "Insight Sales", "Calendar.Month Start", ["Revenue"], asc, labels=False, filters=full,
                subtitle="Monthly revenue (R$). Growth compares Jan-Aug 2018 with Jan-Aug 2017", tips=["Revenue Last Year", "Revenue YoY %", "Delivered Orders", "Average Order Value"])

    def timing_chart(p, box):
        p.chart("clusteredColumnChart", "bucket", box, "Insight Delivery", "Orders.Delivery Timing", ["Bad Review %"], ("Orders.Delivery Timing", "Ascending"),
                subtitle="Bad reviews (1-2 stars) by delivery timing. Orange = late", precision=0, units=1, points=late_pts, top=1, tips=["Reviews", "Average Review Score"], filters=dated)

    v = Page("overview", "What drives revenue, and why do customers leave bad reviews?", "Key results from about 96,000 delivered orders", common)
    v.cards([revenue, orders, late, score, repeat])
    revenue_chart(v, (X0, ROW1, half, 272))
    timing_chart(v, (xh, ROW1, half, 272))
    v.text("advicehead", X0 - 6, 471, WIDTH, 38, [("Recommendations (based on all data)", 13, True, INK)])
    v.advice("a1", X0, 341, 1, "Cut late deliveries where most happen", "Rio de Janeiro and Sao Paulo have 51% of all late orders. Then work on Alagoas and Maranhao, which have the highest late rates.",
             "Measure: late delivery %")
    v.advice("a2", X0 + 353, 342, 2, "Ask for the review after delivery", "For 74.5% of late orders with a review, the survey was sent before the parcel arrived. Warn customers early when an order is delayed.",
             "Measure: bad review % on late orders")
    v.advice("a3", X0 + 707, 341, 3, "Test a second-order offer", "14,483 recent high-value customers spent R$ 267 on average. Send them an offer and compare with a group that gets none.",
             "Measure: repeat customer rate")

    s = Page("sales", "Sales", "Revenue = item prices on delivered orders, without freight", common + [("Product category", "Category.Category", None, None)])
    s.cards([revenue, orders, ("Average order value", "Average Order Value", 1, 2, "Text Order Value", NAVY),
             ("Freight as % of revenue", "Freight % of Revenue", 1, 1, "Text Freight", NAVY)])
    upper, y2, lower = 212, 420, 284  # taller bottom row, so all ten bars fit
    revenue_chart(s, (X0, ROW1, wide, upper))
    s.chart("clusteredColumnChart", "ord", (xn, ROW1, narrow, 100), "Delivered orders per month", "Calendar.Month Start", ["Delivered Orders"], asc, labels=False, filters=full,
            tips=["Revenue", "Average Order Value"])
    s.chart("lineChart", "aov", (xn, ROW1 + 112, narrow, 100), "Average order value per month (R$)", "Calendar.Month Start", ["Average Order Value"], asc, labels=False, filters=full,
            tips=["Revenue", "Delivered Orders"])
    s.chart("clusteredBarChart", "cat", (X0, y2, half, lower), "Top 10 categories by revenue", "Category.Category", ["Revenue"], ("Revenue", "Descending"),
            precision=0, units=1000, top="Axis Category", tips=order_tips[:2], filters=[top_filter("cat", "Category.Category", "Revenue", 10)])
    s.chart("clusteredBarChart", "st", (xh, y2, half, lower), "Top 10 states by revenue", "State.State", ["Revenue"], ("Revenue", "Descending"),
            precision=0, units=1000, top="Axis State", tips=order_tips, filters=[top_filter("st", "State.State", "Revenue", 10)])

    d = Page("delivery", "Delivery and reviews", "Late = delivered after the promised day. Bad review = 1 or 2 stars",
             common + [("Delivery status", "Orders.Delivery Status", None, dated)])
    d.cards([late, ("Average delivery days", "Average Delivery Days", 1, 1, "Text Days", NAVY), score,
             ("Bad reviews", "Bad Review %", 1, 1, "Text Bad", RUST), ("Late share of bad reviews", "Bad Reviews from Late Orders %", 1, 1, "Text Late Share", RUST)])
    timing_chart(d, (X0, ROW1, wide, ROW_H))
    d.chart("clusteredColumnChart", "sellers", (xn, ROW1, narrow, ROW_H), "Bad reviews by number of sellers", "Orders.Sellers in Order", ["Bad Review %"],
            ("Orders.Sellers in Order", "Ascending"), subtitle="Share of 1-2 star reviews. Orange = late", series="Orders.Delivery Status", precision=0, units=1, points=status_pts, top=1,
            tips=["Reviews"], filters=dated)
    d.table("states", (X0, ROW2, wide, ROW_H), "Delivery and reviews by state",
            [("State.State", "State"), ("Deliveries", "Deliveries"), ("Late Deliveries", "Late"), ("Late Delivery %", "Late %"),
             ("Average Delivery Days", "Avg days"), ("Average Review Score", "Avg review"), ("Bad Review %", "Bad reviews")],
            ("Late Delivery %", "Descending"), (135, 90, 60, 65, 80, 85, 95), subtitle="Highest late % first. Orange = 10% or more late", bars=["Deliveries"], flags=["Late Delivery %"])
    d.chart("lineChart", "late", (xn, ROW2, narrow, ROW_H), "Late delivery % by month", "Calendar.Month Start", ["Late Delivery %"], asc, tone=ORANGE, labels=False,
            subtitle="By the month the order was placed", tips=["Deliveries", "Late Deliveries", "Average Review Score"], filters=full)

    c = Page("customers", "Customers", "One customer = one real person. Segments use Recency, Frequency and Monetary value (RFM) from the full dataset",
             common + [("Customer segment", "Customer.Segment", None, None)])
    c.cards([("Customers", "Customers", 1, 0, "Text Customers", NAVY), ("Repeat customers", "Repeat Customers", 1, 0, "Text Repeat", NAVY), repeat,
             ("Revenue per customer", "Revenue per Customer", 1, 2, "Text Customer Value", NAVY),
             ("Repeat customer revenue", "Repeat Customer Revenue %", 1, 1, "Text Repeat Revenue", NAVY)])
    c.chart("clusteredBarChart", "segr", (X0, ROW1, wide, ROW_H), "Insight Customers", "Customer.Segment", ["Revenue"], ("Revenue", "Descending"),
            subtitle="Revenue by customer segment (R$)", precision=0, units=1000, top="Axis Segment", tips=["Customers", "Revenue per Customer"])
    c.chart("clusteredColumnChart", "freq", (xn, ROW1, narrow, ROW_H), "Customers by number of orders", "Customer.Orders per Customer", ["Customers"],
            ("Customer.Orders per Customer", "Ascending"), precision=0, units=1, top="Axis Order Count", tips=["Revenue", "Revenue per Customer"])
    c.table("segt", (X0, ROW2, wide, ROW_H), "Segment detail",
            [("Customer.Segment", "Segment"), ("Customers", "Customers"), ("Revenue", "Revenue"), ("Revenue per Customer", "Per customer"),
             ("Average Days Since Last Order", "Days since order"), ("Average Review Score", "Avg review")], ("Revenue", "Descending"), (160, 100, 120, 100, 105, 80), bars=["Customers", "Revenue"])
    c.text("guide", xn, ROW2, narrow, ROW_H, [("How to read the segments", 12, True, INK), ("", 6, False, MUTED),
           ("Recent: bought in the last months, top 40% by date.", 10, False, MUTED), ("Lapsed: has not bought for longer.", 10, False, MUTED),
           ("High value: top 40% by spend.", 10, False, MUTED), ("Repeat: 2 or more delivered orders.", 10, False, MUTED), ("", 6, False, MUTED),
           ("Best next step: turn recent high-value customers into repeat customers.", 10, True, INK)], PANEL)
    return [v, s, d, c]


THEME = {"name": "Olist", "dataColors": [BLUE, ORANGE, "#00B894", "#F2A600", "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647"],
         "background": WHITE, "foreground": INK, "tableAccent": BLUE,
         "textClasses": {"title": {"fontFace": "Segoe UI Semibold", "fontSize": 11, "color": INK},
                         "label": {"fontFace": "Segoe UI", "fontSize": 9, "color": INK},
                         "callout": {"fontFace": "Segoe UI Semibold", "fontSize": 22, "color": INK}},
         "visualStyles": {"*": {"*": {
             "background": [{"show": False}],
             "border": [{"show": False}],
             "dropShadow": [{"show": False}],
             "title": [{"show": True, "fontSize": 11, "fontColor": {"solid": {"color": INK}}, "alignment": "left"}]}}}}


def build_report():
    shutil.rmtree(REPORT, ignore_errors=True)
    d = REPORT / "definition"
    ps = pages()
    version = {"visual": "1.8.95", "report": "2.0.95", "page": "1.3.95"}
    write(PBI / f"{NAME}.pbip", {"$schema": f"{SCHEMA}/pbip/pbipProperties/1.0.0/schema.json", "version": "1.0",
                                 "artifacts": [{"report": {"path": f"{NAME}.Report"}}], "settings": {"enableAutoRecovery": True}})
    write(REPORT / "definition.pbir", {"$schema": f"{SCHEMA}/item/report/definitionProperties/2.0.0/schema.json", "version": "4.0",
                                       "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    platform(REPORT, "Report")
    write(d / "version.json", {"$schema": f"{SCHEMA}/item/report/definition/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
    write(d / "report.json", {
        "$schema": f"{SCHEMA}/item/report/definition/report/3.0.0/schema.json",
        "themeCollection": {"baseTheme": {"name": "CY24SU10", "reportVersionAtImport": version, "type": "SharedResources"},
                            "customTheme": {"name": "OlistTheme.json", "reportVersionAtImport": version, "type": "RegisteredResources"}},
        "resourcePackages": [
            {"name": "SharedResources", "type": "SharedResources", "items": [{"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]},
            {"name": "RegisteredResources", "type": "RegisteredResources", "items": [{"name": "OlistTheme.json", "path": "OlistTheme.json", "type": "CustomTheme"}]}],
        "settings": {"useStylableVisualContainerHeader": True, "defaultDrillFilterOtherVisuals": True, "useEnhancedTooltips": True}})
    res = REPORT / "StaticResources"
    write(res / "RegisteredResources/OlistTheme.json", THEME)
    write(res / "SharedResources/BaseThemes/CY24SU10.json", (PBI / "theme/CY24SU10.json").read_text(encoding="utf-8-sig"))
    ids = [page_id(p.key) for p in ps]
    write(d / "pages/pages.json", {"$schema": f"{SCHEMA}/item/report/definition/pagesMetadata/1.0.0/schema.json",
                                   "pageOrder": ids, "activePageName": ids[0]})
    for p, i in zip(ps, ids):
        write(d / f"pages/{i}/page.json", {
            "$schema": f"{SCHEMA}/item/report/definition/page/2.0.0/schema.json", "name": i, "displayName": p.key.title(),
            "displayOption": "FitToPage", "height": 720, "width": 1280,
            "objects": {"background": [props(color=color(PAGE), transparency=0)]}})
        for v in p.visuals:
            write(d / f"pages/{i}/visuals/{v['name']}/visual.json", v)
    print("Report:", {p.key: len(p.visuals) for p in ps})


if __name__ == "__main__":
    build_model()
    build_report()
