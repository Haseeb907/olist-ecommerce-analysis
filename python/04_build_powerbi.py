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
INK, MUTED, GRID, PAGE, WHITE = "#191919", "#666666", "#E4E7EB", "#F4F6F9", "#FFFFFF"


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
        ("month", "Month", TXT, {"sort": "Month Number"}), ("month_start", "Month Start", DATE, {"format": "mmm yyyy"}),
        ("year_month", "Year Month", TXT, {}), ("complete_month", "Complete Month", INT, {"hidden": True})]),
    "State": ("dim_state", [("state", "State Code", TXT, {"key": True}), ("state_name", "State", TXT, {})]),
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
]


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
        out += [f"\t\tformatString: {fmt}", f"\t\tdisplayFolder: {folder}", f"\t\tlineageTag: {uid('m' + name)}"]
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


class Page:
    def __init__(self, key, title, subtitle):
        self.key, self.title, self.visuals = key, title, []
        self.add("textbox", "banner", 0, 0, 1280, 64, objects={"general": [{"properties": {"paragraphs": [
            {"textRuns": [{"value": title, "textStyle": {"fontSize": "18pt", "fontWeight": "bold", "color": WHITE}}]},
            {"textRuns": [{"value": subtitle, "textStyle": {"fontSize": "10pt", "color": WHITE}}]}]}}]},
            container={"background": [props(show=True, color=color(NAVY), transparency=0)], "border": [props(show=False)]})

    def add(self, kind, key, x, y, w, h, roles=None, sort=None, objects=None, container=None, title=None,
            filters=None, sync=None, alt=None):
        z = (len(self.visuals) + 1) * 1000
        v = {"visualType": kind}
        if roles:
            v["query"] = {"queryState": {r: {"projections": p} for r, p in roles.items()}}
            if sort:
                v["query"]["sortDefinition"] = {"sort": [{"field": ref(sort[0]), "direction": sort[1]}], "isDefaultSort": False}
        if objects:
            v["objects"] = objects
        box = dict(container or {})
        if title:
            box["title"] = [props(show=True, text=title)]
        if alt or title:
            box["general"] = [props(altText=alt or title)]
        if box:
            v["visualContainerObjects"] = box
        if sync:
            v["syncGroup"] = {"groupName": sync, "fieldChanges": True, "filterChanges": True}
        v["drillFilterOtherVisuals"] = True
        name = uid(self.key + key).replace("-", "")[:20]
        out = {"$schema": f"{SCHEMA}/item/report/definition/visualContainer/2.1.0/schema.json", "name": name,
               "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}, "visual": v}
        if filters:
            out["filterConfig"] = {"filters": filters}
        self.visuals.append(out)

    def slicers(self, fields):
        w = (1280 - 32 - 12 * (len(fields) - 1)) / len(fields)
        for i, (label, field, sync) in enumerate(fields):
            self.add("slicer", "slicer" + field, round(16 + i * (w + 12)), 74, round(w), 62,
                     roles={"Values": [proj(field, active=True)]}, title=label, sync=sync, alt=f"Filter by {label}",
                     objects={"data": [props(mode="Dropdown")], "header": [props(show=False)],
                              "selection": [props(selectAllCheckboxEnabled=True, singleSelect=False)]})

    def cards(self, items):
        w = (1280 - 32 - 12 * (len(items) - 1)) / len(items)
        for i, (label, measure, units, precision, tone) in enumerate(items):
            labels = dict(color=color(tone), fontSize=22, labelDisplayUnits=units)
            if precision is not None:
                labels["labelPrecision"] = {"expr": {"Literal": {"Value": f"{precision}L"}}}
            self.add("card", "card" + measure, round(16 + i * (w + 12)), 146, round(w), 82,
                     roles={"Values": [proj(measure)]}, title=label,
                     objects={"labels": [props(**labels)], "categoryLabels": [props(show=False)]})

    def chart(self, kind, key, box, title, category, values, sort, series=None, tone=BLUE, labels=True, tips=(),
              filters=None, points=None, precision=None, units=0, percent=False):
        horizontal = kind == "clusteredBarChart"
        roles = {"Category": [proj(category, active=True)]}
        if series:
            roles["Series"] = [proj(series)]
        roles["Y"] = [proj(v) for v in values]
        if tips:
            roles["Tooltips"] = [proj(t) for t in tips]
        lab = dict(show=labels, fontSize=9, color=color(INK), labelDisplayUnits=units)
        if precision is not None:
            lab["labelPrecision"] = {"expr": {"Literal": {"Value": f"{precision}L"}}}
        val_axis = dict(show=not labels, showAxisTitle=False, gridlineShow=not labels, start=0)
        obj = {"categoryAxis": [props(showAxisTitle=False, fontSize=9)], "valueAxis": [props(**val_axis)],
               "labels": [props(**lab)], "legend": [props(show=bool(series), position="Top", showTitle=False)],
               "dataPoint": ([] if series else [props(fill=color(tone))]) + (points or [])}
        if not obj["dataPoint"]:
            del obj["dataPoint"]
        if kind == "lineChart":
            obj["lineStyles"] = [props(strokeWidth=2, showMarker=True, markerSize=5)]
        if horizontal:
            obj["categoryAxis"] = [props(showAxisTitle=False, fontSize=9, maxMarginFactor={"expr": {"Literal": {"Value": "40L"}}})]
        self.add(kind, key, *box, roles=roles, sort=sort, objects=obj, title=title, filters=filters)

    def table(self, key, box, title, columns, sort, filters=None):
        self.add("tableEx", key, *box, roles={"Values": [proj(f, label) for f, label in columns]}, sort=sort, title=title,
                 filters=filters, objects={
                     "grid": [props(gridHorizontal=True, gridHorizontalColor=color(GRID), gridVertical=False, rowPadding=2)],
                     "columnHeaders": [props(bold=True, fontColor=color(WHITE), backColor=color(NAVY), fontSize=9)],
                     "values": [props(fontSize=9, backColorPrimary=color(WHITE), backColorSecondary=color(WHITE))],
                     "total": [props(totals=True)]})


def pages():
    full = [value_filter("x", "Calendar.Complete Month", 0, 1)]
    left, right, top, low, w, h = 16, 646, 238, 476, 618, 228
    late_pts = lambda f: [props(is_value(f, b), fill=color(ORANGE)) for b in ("1-3 days late", "4-7 days late", "8+ days late")]
    status_pts = [props(is_value("Orders.Delivery Status", "On time"), fill=color(BLUE)),
                  props(is_value("Orders.Delivery Status", "Late"), fill=color(ORANGE))]

    s = Page("sales", "Sales: what drives revenue?", "Olist, Brazil. Revenue = item prices on delivered orders, without freight. Amounts in Brazilian reais (R$). Growth ignores the Year filter.")
    s.slicers([("Year", "Calendar.Year", "Year"), ("Customer state", "State.State", "State"), ("Product category", "Category.Category", None)])
    s.cards([("Revenue", "Revenue", 0, 2, INK), ("Delivered orders", "Delivered Orders", 1, 0, INK),
             ("Average order value", "Average Order Value", 1, 2, INK), ("Freight as % of revenue", "Freight % of Revenue", 1, 1, INK),
             ("Growth, Jan-Aug 2018 vs 2017", "Growth Jan-Aug 2018 vs 2017", 1, 1, INK)])
    asc = ("Calendar.Month Start", "Ascending")
    s.chart("lineChart", "rev", (left, top, w, h), "Monthly revenue (complete months, R$)", "Calendar.Month Start", ["Revenue"], asc,
            labels=False, tips=["Revenue Last Year", "Revenue YoY %"], filters=full)
    s.chart("clusteredColumnChart", "ord", (right, top, 303, h), "Delivered orders per month", "Calendar.Month Start", ["Delivered Orders"], asc,
            labels=False, filters=full)
    s.chart("lineChart", "aov", (right + 315, top, 303, h), "Average order value per month (R$)", "Calendar.Month Start", ["Average Order Value"], asc,
            labels=False, filters=full)
    s.chart("clusteredBarChart", "cat", (left, low, w, h), "Top 10 categories by revenue (R$)", "Category.Category", ["Revenue"],
            ("Revenue", "Descending"), precision=0, units=1000, tips=["Delivered Orders", "Average Order Value"],
            filters=[top_filter("cat", "Category.Category", "Revenue", 10)])
    s.chart("clusteredBarChart", "st", (right, low, w, h), "Top 10 states by revenue (R$)", "State.State", ["Revenue"],
            ("Revenue", "Descending"), precision=0, units=1000, tips=["Delivered Orders", "Average Order Value"],
            filters=[top_filter("st", "State.State", "Revenue", 10)])

    d = Page("delivery", "Delivery: why do customers leave bad reviews?", "Late = delivered after the promised calendar day. Bad review = 1 or 2 stars. Delivered orders only.")
    d.slicers([("Year", "Calendar.Year", "Year"), ("Customer state", "State.State", "State"), ("Sellers in the order", "Orders.Sellers in Order", None)])
    d.cards([("Late deliveries", "Late Delivery %", 1, 1, INK), ("Average delivery time (days)", "Average Delivery Days", 1, 1, INK),
             ("Average review score (1 to 5)", "Average Review Score", 1, 2, INK), ("Bad reviews", "Bad Review %", 1, 1, INK),
             ("Bad reviews from late orders", "Bad Reviews from Late Orders %", 1, 1, INK)])
    d.chart("clusteredColumnChart", "bucket", (left, top, w, h), "Bad review % by delivery timing (orange = late)", "Orders.Delivery Timing",
            ["Bad Review %"], ("Orders.Delivery Timing", "Ascending"), precision=0, units=1, points=late_pts("Orders.Delivery Timing"),
            tips=["Reviews", "Average Review Score"], filters=[value_filter("b", "Orders.Delivery Timing Order", 4, 6)])
    d.chart("lineChart", "late", (left, low, 303, h), "Late delivery % by order month", "Calendar.Month Start", ["Late Delivery %"], asc,
            tone=ORANGE, labels=False, tips=["Deliveries", "Late Deliveries"], filters=full)
    d.chart("clusteredColumnChart", "sellers", (left + 315, low, 303, h), "Bad review % by sellers in the order", "Orders.Sellers in Order",
            ["Bad Review %"], ("Orders.Sellers in Order", "Ascending"), series="Orders.Delivery Status", precision=0, units=1,
            points=status_pts, tips=["Reviews"], filters=[value_filter("s", "Orders.Delivery Timing Order", 4, 6)])
    d.table("states", (right, top, w, 466), "Delivery and reviews by state (highest late % first)",
            [("State.State", "State"), ("Deliveries", "Deliveries"), ("Late Deliveries", "Late"), ("Late Delivery %", "Late %"),
             ("Average Delivery Days", "Avg days"), ("Average Review Score", "Avg score"), ("Bad Review %", "Bad reviews")],
            ("Late Delivery %", "Descending"))

    c = Page("customers", "Customers: who buys, and who comes back?", "A customer is a real person (customer_unique_id). Segments use the full dataset: Recency, Frequency and Monetary value (RFM).")
    c.slicers([("Year", "Calendar.Year", "Year"), ("Customer state", "State.State", "State"), ("Customer segment", "Customer.Segment", None)])
    c.cards([("Customers", "Customers", 1, 0, INK), ("Repeat customers", "Repeat Customers", 1, 0, INK),
             ("Repeat customer rate", "Repeat Customer %", 1, 1, INK), ("Revenue per customer", "Revenue per Customer", 1, 2, INK),
             ("Revenue from repeat customers", "Repeat Customer Revenue %", 1, 1, INK)])
    c.chart("clusteredBarChart", "segc", (left, top, w, h), "Customers by segment", "Customer.Segment", ["Customers"], ("Customers", "Descending"),
            precision=0, units=1)
    c.chart("clusteredBarChart", "segr", (right, top, w, h), "Revenue by segment (R$)", "Customer.Segment", ["Revenue"], ("Revenue", "Descending"),
            precision=0, units=1000)
    c.chart("clusteredColumnChart", "freq", (left, low, 303, h), "Customers by number of orders", "Customer.Orders per Customer", ["Customers"],
            ("Customer.Orders per Customer", "Ascending"), precision=0, units=1)
    c.table("segt", (left + 315, low, 933, h), "Segment detail",
            [("Customer.Segment", "Segment"), ("Customers", "Customers"), ("Revenue", "Revenue"), ("Revenue per Customer", "Revenue per customer"),
             ("Average Days Since Last Order", "Days since last order"), ("Average Review Score", "Avg review score")],
            ("Revenue", "Descending"))
    return [s, d, c]


THEME = {"name": "Olist", "dataColors": [BLUE, ORANGE, "#00B894", "#F2A600", "#EE7FAC", "#008A17", "#6A4CE2", "#EC4647"],
         "background": WHITE, "foreground": INK, "tableAccent": BLUE,
         "textClasses": {"title": {"fontFace": "Segoe UI Semibold", "fontSize": 11, "color": INK},
                         "label": {"fontFace": "Segoe UI", "fontSize": 9, "color": INK},
                         "callout": {"fontFace": "Segoe UI Semibold", "fontSize": 22, "color": INK}},
         "visualStyles": {"*": {"*": {
             "background": [{"show": True, "color": {"solid": {"color": WHITE}}, "transparency": 0}],
             "border": [{"show": True, "color": {"solid": {"color": GRID}}, "radius": 6}],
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
    ids = [uid(p.key).replace("-", "")[:20] for p in ps]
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
