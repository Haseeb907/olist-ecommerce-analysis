"""Step 4 - Build the Excel manager summary (formulas, XLOOKUP, pivots, charts).

XlsxWriter writes the sheets and charts. It cannot create pivot tables, so the
last part adds two native Excel pivot tables to the file.
"""
import json
import zipfile
from pathlib import Path
from xml.sax.saxutils import quoteattr

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

ROOT = Path(__file__).resolve().parents[1]
P, OUT = ROOT / "data/processed", ROOT / "outputs"
FILE = ROOT / "excel/Olist_Manager_Summary.xlsx"
FILE.parent.mkdir(exist_ok=True)
NAVY, BLUE, ORANGE, GRID = "#0E3D7E", "#257DE0", "#F47230", "#D9DEE5"

# ---------- Data ----------
o = pd.read_csv(P / "fact_orders.csv", parse_dates=["order_date"])
i = pd.read_csv(P / "fact_items.csv", parse_dates=["order_date"])
names = pd.read_csv(P / "dim_state.csv", keep_default_na=False)
i = i.merge(pd.read_csv(P / "dim_category.csv"), on="category_key")
m = json.loads((OUT / "python_metrics.json").read_text())
for t in (o, i):
    t["Month"], t["Year"] = t["order_date"].dt.strftime("%Y-%m"), t["order_date"].dt.year
o, i = o[o["is_delivered"] == 1].copy(), i[i["is_delivered"] == 1]
o["late"], o["dated"] = (o["delay_days"] > 0).astype(int), o["delay_days"].notna().astype(int)
o["rated"], o["bad"] = o["review_score"].notna().astype(int), (o["review_score"] <= 2).astype(int)

sales = i.groupby(["Year", "Month", "customer_state", "category"], as_index=False)["price"].sum().round(2)
sales.columns = ["Year", "Month", "State", "Category", "Revenue"]
deliv = o.groupby(["Year", "Month", "customer_state"], as_index=False).agg(
    a=("order_key", "size"), r=("item_revenue", "sum"), b=("dated", "sum"), c=("late", "sum"), d=("rated", "sum"), e=("bad", "sum"),
    f=("review_score", "sum")).round(2)
deliv.columns = ["Year", "Month", "State", "Orders", "Revenue", "Deliveries", "Late orders", "Reviews", "Bad reviews", "Review stars"]

wb = xlsxwriter.Workbook(FILE, {"use_future_functions": True})
wb.set_calc_mode("auto")
F = lambda **k: wb.add_format({"font_name": "Arial", "font_size": 10, "valign": "vcenter", **k})
wb.formats[0].set_font_name("Arial"); wb.formats[0].set_font_size(10)
base, bold, note = F(), F(bold=True), F(font_color="#666666", text_wrap=True, valign="top")
title, sub = F(bold=True, font_size=18, font_color="white", bg_color=NAVY), F(font_color="white", bg_color=NAVY)
head = F(bold=True, font_color="white", bg_color=NAVY, border=1, border_color=GRID, text_wrap=True, align="center")
sec = F(bold=True, font_size=12, font_color=NAVY, bottom=2, bottom_color=BLUE)
cell = {k: F(num_format=v, border=1, border_color=GRID) for k, v in
        {"txt": "@", "int": "#,##0", "brl": '"R$" #,##0', "brl2": '"R$" #,##0.00', "pct": "0.0%", "dec": "0.00"}.items()}
kl = F(font_color="#666666", bg_color="#F4F6F9", align="center", text_wrap=True, top=2, top_color=BLUE)
kv = {k: F(bold=True, font_size=16, bg_color="#F4F6F9", align="center", num_format=v) for k, v in
      {"brl": '"R$" #,##0', "int": "#,##0", "brl2": '"R$" #,##0.00', "pct": "0.0%", "dec": "0.00"}.items()}
inp = F(bold=True, font_size=12, font_color="#0000FF", bg_color="#FFF9D6", border=1, align="center")
wrap = F(text_wrap=True)

S, L, PS, PD, T, C, DS, DD = [wb.add_worksheet(n) for n in
    ("Summary", "State Lookup", "Pivot Sales", "Pivot Delivery", "Tables", "Checks", "Data Sales", "Data Delivery")]
for w in (S, L, PS, PD, T, C):
    w.hide_gridlines(2)


def banner(ws, text, small, last):
    ws.set_row(0, 30); ws.set_row(1, 18)
    for c in range(last + 1):
        ws.write_blank(0, c, None, title); ws.write_blank(1, c, None, sub)
    ws.write(0, 0, "  " + text, title); ws.write(1, 0, "   " + small, sub)


# ---------- Data sheets (source of every formula and both pivots) ----------
for ws, df in ((DS, sales), (DD, deliv)):
    for c, h in enumerate(df.columns):
        ws.write(0, c, h, head)
        ws.write_column(1, c, df[h].tolist(), F(num_format="#,##0.00") if h == "Revenue" else base)
    ws.set_column(0, len(df.columns) - 1, 13); ws.freeze_panes(1, 0); ws.autofilter(0, 0, len(df), len(df.columns) - 1)
DS.set_column(3, 3, 36)
ns, nd = len(sales) + 1, len(deliv) + 1
sc = lambda col: f"'Data Sales'!${col}$2:${col}${ns}"
dc = lambda col: f"'Data Delivery'!${col}$2:${col}${nd}"

# ---------- Tables ----------
banner(T, "Calculation tables", "Every number is a formula on the two Data sheets.", 24)
T.set_row(3, 32); T.freeze_panes(4, 0)
mon = deliv.groupby("Month")[["Revenue", "Orders"]].sum().loc["2017-01":"2018-08"]
for c, h in enumerate(["Month", "Revenue", "Orders", "Avg order value"]):
    T.write(3, c, h, head)
for r, (k, x) in enumerate(mon.iterrows(), 4):
    T.write(r, 0, k, cell["txt"])
    T.write_formula(r, 1, f"=SUMIFS({dc('E')},{dc('B')},A{r+1})", cell["brl"], round(x.Revenue, 2))
    T.write_formula(r, 2, f"=SUMIFS({dc('D')},{dc('B')},A{r+1})", cell["int"], x.Orders)
    T.write_formula(r, 3, f"=B{r+1}/C{r+1}", cell["brl2"], x.Revenue / x.Orders)
st = deliv.groupby("State").sum(numeric_only=True).sort_values("Revenue", ascending=False)
heads = ["State", "State name", "Revenue", "Orders", "Avg order value", "Deliveries", "Late orders", "Late %", "Avg review score", "Bad review %"]
for c, h in enumerate(heads, 5):
    T.write(3, c, h, head)
nm = dict(zip(names["state"], names["state_name"]))
for r, (k, x) in enumerate(st.iterrows(), 4):
    e = r + 1
    T.write(r, 5, k, cell["txt"]); T.write(r, 6, nm[k], cell["txt"])
    for c, col, key, fmt in ((7, "E", "Revenue", "brl"), (8, "D", "Orders", "int"), (10, "F", "Deliveries", "int"), (11, "G", "Late orders", "int")):
        T.write_formula(r, c, f"=SUMIFS({dc(col)},{dc('C')},F{e})", cell[fmt], round(x[key], 2))
    T.write_formula(r, 9, f"=H{e}/I{e}", cell["brl2"], x.Revenue / x.Orders)
    T.write_formula(r, 12, f"=L{e}/K{e}", cell["pct"], x["Late orders"] / x.Deliveries)
    T.write_formula(r, 13, f"=SUMIFS({dc('J')},{dc('C')},F{e})/SUMIFS({dc('H')},{dc('C')},F{e})", cell["dec"], x["Review stars"] / x.Reviews)
    T.write_formula(r, 14, f"=SUMIFS({dc('I')},{dc('C')},F{e})/SUMIFS({dc('H')},{dc('C')},F{e})", cell["pct"], x["Bad reviews"] / x.Reviews)
ct = sales.groupby("Category")["Revenue"].sum().sort_values(ascending=False)
for c, h in enumerate(["Category", "Revenue", "Share"], 16):
    T.write(3, c, h, head)
for r, (k, v) in enumerate(ct.items(), 4):
    T.write(r, 16, k, cell["txt"])
    T.write_formula(r, 17, f"=SUMIFS({sc('E')},{sc('D')},Q{r+1})", cell["brl"], round(v, 2))
    T.write_formula(r, 18, f"=R{r+1}/SUM({sc('E')})", cell["pct"], v / ct.sum())
bk, sg = pd.read_csv(OUT / "reviews_by_delay.csv"), pd.read_csv(OUT / "rfm_segments.csv")
for c, h in enumerate(["Delivery timing", "Reviews", "Bad review %"], 20):
    T.write(3, c, h, head)
for r, x in enumerate(bk.itertuples(index=False), 4):
    T.write(r, 20, x.delay_bucket, cell["txt"]); T.write(r, 21, x.reviews, cell["int"]); T.write(r, 22, x.bad_pct / 100, cell["pct"])
for c, h in enumerate(["Customer segment (RFM)", "Customers", "Revenue"], 20):
    T.write(12, c, h, head)
for r, x in enumerate(sg.itertuples(index=False), 13):
    T.write(r, 20, x.segment, cell["txt"]); T.write(r, 21, x.customers, cell["int"]); T.write(r, 22, x.revenue, cell["brl"])
T.merge_range(20, 20, 23, 22, "Delivery timing and customer segments are results from python/02_clean_and_analyze.py, because they need row-level data.", note)
for a, b, w in ((0, 0, 10), (1, 3, 13), (4, 4, 3), (5, 5, 8), (6, 6, 20), (7, 14, 12), (15, 15, 3), (16, 16, 34), (17, 18, 12), (19, 19, 3), (20, 20, 24), (21, 22, 13)):
    T.set_column(a, b, w)

# ---------- Summary ----------
banner(S, "E-commerce Sales and Customer Experience", "Olist, Brazil. Delivered orders, Sep 2016 to Aug 2018. Revenue = item prices without freight, in Brazilian reais (R$).", 11)
tot = deliv.sum(numeric_only=True)
kpis = [("Revenue", f"=SUM({dc('E')})", round(tot.Revenue, 2), "brl"), ("Delivered orders", f"=SUM({dc('D')})", tot.Orders, "int"),
        ("Average order value", "=A5/C5", tot.Revenue / tot.Orders, "brl2"),
        ("Late deliveries", f"=SUM({dc('G')})/SUM({dc('F')})", tot["Late orders"] / tot.Deliveries, "pct"),
        ("Average review score", f"=SUM({dc('J')})/SUM({dc('H')})", tot["Review stars"] / tot.Reviews, "dec"),
        ("Bad reviews (1-2 stars)", f"=SUM({dc('I')})/SUM({dc('H')})", tot["Bad reviews"] / tot.Reviews, "pct")]
S.set_row(3, 20); S.set_row(4, 32); S.set_column(0, 11, 13)
for n, (lab, fx, val, fmt) in enumerate(kpis):
    c = n * 2
    S.merge_range(3, c, 3, c + 1, lab, kl); S.merge_range(4, c, 4, c + 1, "", kv[fmt]); S.write_formula(4, c, fx, kv[fmt], val)
S.merge_range(6, 0, 6, 11, "Main findings", sec)
y17, y18 = (deliv[deliv["Month"].between(f"{y}-01", f"{y}-08")] for y in (2017, 2018))
g = lambda c: y18[c].sum() / y17[c].sum() - 1
aov = lambda d_: d_["Revenue"].sum() / d_["Orders"].sum()
sp3 = st["Revenue"].head(3).sum() / st["Revenue"].sum()
finds = [
    f"More orders drove growth, not bigger orders. Jan-Aug revenue grew {g('Revenue'):.0%} from 2017 to 2018; orders grew {g('Orders'):.0%} and average order value stayed near R$ {aov(y18):.0f}.",
    f"Revenue is concentrated: {', '.join(nm[s] for s in st.index[:3])} bring {sp3:.0%} of revenue, and the top 10 of {len(ct)} categories bring {ct.head(10).sum()/ct.sum():.0%}.",
    f"Late delivery goes with bad reviews: {m['late_bad_pct']}% of late orders got 1-2 stars, against {m['on_time_bad_pct']}% of on-time orders. Late orders are {m['late_share_of_rated_orders_pct']}% of rated orders but {m['late_share_of_bad_reviews_pct']}% of bad reviews.",
    f"Customers rarely come back: only {m['repeat_customers']/m['customers']:.1%} of {m['customers']:,} customers have a second delivered order."]
for r, t_ in enumerate(finds, 7):
    S.set_row(r, 30); S.merge_range(r, 0, r, 11, f"{r-6}. {t_}", wrap)


def chart(kind, name, cat, val, colr, fmt, big=False, points=None, labels=True, reverse=False):
    ch = wb.add_chart({"type": kind})
    s = {"name": name, "categories": cat, "values": val, "gap": 60}
    if kind == "line":
        s["line"] = {"color": colr, "width": 2.25}
    else:
        s["fill"] = {"color": colr}
    if points:
        s["points"] = points
    if labels:
        s["data_labels"] = {"value": True, "num_format": fmt, "font": {"name": "Arial", "size": 9}}
    ch.add_series(s)
    ch.set_title({"name": name, "name_font": {"name": "Arial", "size": 11, "bold": True}, "overlay": False})
    ch.set_legend({"none": True})
    fx = {"name": "Arial", "size": 9}
    x = {"num_font": dict(fx, rotation=-45) if kind == "line" else fx, "line": {"color": GRID}, "reverse": reverse}
    y = {"num_font": fx, "num_format": fmt, "min": 0, "major_gridlines": {"visible": not labels, "line": {"color": GRID}}, "visible": not labels, "line": {"none": True}}
    if kind == "bar":  # XlsxWriter: on a bar chart the category axis is the y axis
        x, y = y, x
    ch.set_x_axis(x); ch.set_y_axis(y); ch.set_size({"width": 572, "height": 290}); ch.set_chartarea({"border": {"color": GRID}})
    return ch


S.merge_range(12, 0, 12, 11, "Charts", sec)
S.insert_chart(13, 0, chart("line", "Monthly revenue (R$ thousand)", "=Tables!$A$5:$A$24", "=Tables!$B$5:$B$24", BLUE, '#,##0,', labels=False), {"x_offset": 2, "y_offset": 6})
S.insert_chart(13, 6, chart("bar", "Top 10 categories by revenue (R$ thousand)", "=Tables!$Q$5:$Q$14", "=Tables!$R$5:$R$14", BLUE, '#,##0,', reverse=True), {"x_offset": 6, "y_offset": 6})
S.insert_chart(29, 0, chart("column", "Bad review % by delivery timing (orange = late)", "=Tables!$U$5:$U$10", "=Tables!$W$5:$W$10", BLUE, "0%",
                            points=[None] * 3 + [{"fill": {"color": ORANGE}}] * 3), {"x_offset": 2, "y_offset": 6})
S.insert_chart(29, 6, chart("bar", "Revenue by customer segment (R$ thousand)", "=Tables!$U$14:$U$19", "=Tables!$W$14:$W$19", BLUE, '#,##0,', reverse=True), {"x_offset": 6, "y_offset": 6})
S.merge_range(45, 0, 45, 11, "Recommendations", sec)
recs = ["Fix late deliveries where most of them happen: start with Rio de Janeiro and Sao Paulo, then the high-rate states Alagoas and Maranhao.",
        "Warn customers before a parcel is late, and send the review request only after it arrives. "
        f"For {m['late_surveys_sent_before_arrival_pct']}% of late rated orders, the review survey was sent before the parcel arrived.",
        "Test a second-order offer for recent high-value customers, and measure it against a control group."]
for r, t_ in enumerate(recs, 46):
    S.set_row(r, 30); S.merge_range(r, 0, r, 11, f"{r-45}. {t_}", wrap)
S.merge_range(50, 0, 51, 11, "Note: the data shows what happens together. It does not prove that late delivery alone causes a bad review.", note)
for w in (S, L, PS, PD, T, C):
    w.set_paper(9); w.fit_to_pages(1, 1 if w is S else 0); w.set_margins(.4, .4, .4, .4)

# ---------- State Lookup (XLOOKUP) ----------
banner(L, "State lookup", "Choose a state in the yellow cell. XLOOKUP needs Microsoft 365 or Excel 2021 or later.", 4)
L.set_column(0, 0, 3); L.set_column(1, 1, 28); L.set_column(2, 3, 20); L.set_column(4, 4, 24)
L.write(3, 1, "State code", bold); L.write(3, 2, "RJ", inp)
L.data_validation(3, 2, 3, 2, {"validate": "list", "source": f"=Tables!$F$5:$F${4+len(st)}"})
for c, h in enumerate(["Measure", "Selected state", "All states"], 1):
    L.write(5, c, h, head)
x, end = st.loc["RJ"], 4 + len(st)
for r, (lab, col, val, allf, allv, fmt) in enumerate([
        ("State name", "G", nm["RJ"], None, "Brazil", "txt"), ("Revenue", "H", round(x.Revenue, 2), "=Summary!A5", tot.Revenue, "brl"),
        ("Delivered orders", "I", x.Orders, "=Summary!C5", tot.Orders, "int"), ("Average order value", "J", x.Revenue / x.Orders, "=Summary!E5", tot.Revenue / tot.Orders, "brl2"),
        ("Late %", "M", x["Late orders"] / x.Deliveries, "=Summary!G5", tot["Late orders"] / tot.Deliveries, "pct"),
        ("Average review score", "N", x["Review stars"] / x.Reviews, "=Summary!I5", tot["Review stars"] / tot.Reviews, "dec"),
        ("Bad review %", "O", x["Bad reviews"] / x.Reviews, "=Summary!K5", tot["Bad reviews"] / tot.Reviews, "pct")], 6):
    L.write(r, 1, lab, cell["txt"])
    L.write_formula(r, 2, f'=XLOOKUP($C$4,Tables!$F$5:$F${end},Tables!${col}$5:${col}${end},"Not found")', cell[fmt], val)
    L.write_formula(r, 3, allf, cell[fmt], round(allv, 6)) if allf else L.write(r, 3, allv, cell["txt"])

# ---------- Checks ----------
banner(C, "Do the totals agree?", "Difference must be zero. SQL figures come from outputs/sql_metrics.json, Python figures from outputs/python_metrics.json.", 5)
q = json.loads((OUT / "sql_metrics.json").read_text())
for c, h in enumerate(["Measure", "SQL", "Python", "Excel (Data Delivery)", "Excel (Data Sales)", "Result"]):
    C.write(3, c, h, head)
rows = [("Revenue", "revenue", f"=SUM({dc('E')})", tot.Revenue, f"=SUM({sc('E')})", "brl2"),
        ("Delivered orders", "delivered_orders", f"=SUM({dc('D')})", tot.Orders, None, "int"),
        ("Late orders", "late_orders", f"=SUM({dc('G')})", tot["Late orders"], None, "int"),
        ("Reviews", "reviews_delivered", f"=SUM({dc('H')})", tot.Reviews, None, "int"),
        ("Bad reviews", "bad_reviews_delivered", f"=SUM({dc('I')})", tot["Bad reviews"], None, "int")]
for r, (lab, key, fx, val, fx2, fmt) in enumerate(rows, 4):
    e = r + 1
    C.write(r, 0, lab, cell["txt"]); C.write(r, 1, q[key], cell[fmt]); C.write(r, 2, m[key], cell[fmt])
    C.write_formula(r, 3, fx, cell[fmt], round(val, 2))
    if fx2:
        C.write_formula(r, 4, fx2, cell[fmt], round(ct.sum(), 2))
    else:
        C.write(r, 4, "Not in this sheet", cell["txt"])
    extra = f",ABS(E{e}-B{e})<0.005" if fx2 else ""
    ok = abs(q[key] - m[key]) < .005 and abs(val - q[key]) < .005 and (not fx2 or abs(ct.sum() - q[key]) < .005)
    C.write_formula(r, 5, f'=IF(AND(ABS(C{e}-B{e})<0.005,ABS(D{e}-B{e})<0.005{extra}),"OK","CHECK")', cell["txt"], "OK" if ok else "CHECK")
C.set_column(0, 5, 22)

# ---------- Pivot sheets: titles and first view (Excel refreshes them on opening) ----------
years = sorted(sales["Year"].unique().tolist())
cats, states = ct.index.tolist(), sorted(deliv["State"].unique())
grid = sales.pivot_table(index="Category", columns="Year", values="Revenue", aggfunc="sum").loc[cats]
ph, pt = F(bold=True, bg_color="#DCE9FA"), F(bold=True, bg_color="#DCE9FA", num_format="#,##0")
num = F(num_format="#,##0")
banner(PS, "Pivot: revenue by category and year (R$)", "Use the State filter, or drag fields in the PivotTable pane.", 6)
PS.set_column(0, 0, 36); PS.set_column(1, 6, 15)
PS.write(3, 0, "State", base); PS.write(3, 1, "(All)", base)
PS.write(5, 0, "Total revenue", ph); PS.write(5, 1, "Year", ph)
for c in range(2, 5):
    PS.write_blank(5, c, None, ph)
PS.write(6, 0, "Category", ph)
for c, y in enumerate(years, 1):
    PS.write(6, c, y, ph)
PS.write(6, 4, "Grand Total", ph)
for r, k in enumerate(cats, 7):
    PS.write(r, 0, k, base)
    for c, y in enumerate(years, 1):
        if pd.notna(grid.at[k, y]):
            PS.write(r, c, round(grid.at[k, y], 2), num)
    PS.write(r, 4, round(ct[k], 2), num)
r = 7 + len(cats)
PS.write(r, 0, "Grand Total", ph)
for c, y in enumerate(years, 1):
    PS.write(r, c, round(grid[y].sum(), 2), pt)
PS.write(r, 4, round(ct.sum(), 2), pt)
banner(PD, "Pivot: deliveries and reviews by state", "Use the Year filter, or drag fields in the PivotTable pane.", 6)
PD.set_column(0, 6, 18)
PD.write(3, 0, "Year", base); PD.write(3, 1, "(All)", base)
dvals = ["Deliveries", "Late orders", "Reviews", "Bad reviews"]
PD.write(5, 0, "State", ph)
for c, h in enumerate(dvals, 1):
    PD.write(5, c, "Total " + h.lower(), ph)
bs = deliv.groupby("State")[dvals].sum()
for r, k in enumerate(states, 6):
    PD.write(r, 0, k, base)
    for c, h in enumerate(dvals, 1):
        PD.write(r, c, int(bs.at[k, h]), num)
r = 6 + len(states)
PD.write(r, 0, "Grand Total", ph)
for c, h in enumerate(dvals, 1):
    PD.write(r, c, int(bs[h].sum()), pt)
S.activate()
wb.close()

# =====================================================================
# Add the two native pivot tables to the finished file
# =====================================================================
NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def cache(df, sheet, shared):
    """Pivot cache: a copy of the source rows, with a value list for each axis field."""
    fields, idx = "", {}
    for col in df.columns:
        if col in shared:
            vals = shared[col]
            idx[col] = {v: n for n, v in enumerate(vals)}
            if isinstance(vals[0], int):
                fields += (f'<cacheField name={quoteattr(col)} numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" '
                           f'containsInteger="1" minValue="{min(vals)}" maxValue="{max(vals)}" count="{len(vals)}">' + "".join(f'<n v="{v}"/>' for v in vals) + "</sharedItems></cacheField>")
            else:
                fields += f'<cacheField name={quoteattr(col)} numFmtId="0"><sharedItems count="{len(vals)}">' + "".join(f"<s v={quoteattr(v)}/>" for v in vals) + "</sharedItems></cacheField>"
        else:
            whole = pd.api.types.is_integer_dtype(df[col]) or (df[col] % 1 == 0).all()
            fields += (f'<cacheField name={quoteattr(col)} numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" '
                       + ('containsInteger="1" ' if whole else "") + f'minValue="{df[col].min():g}" maxValue="{df[col].max():.2f}"/></cacheField>')
    recs = "".join("<r>" + "".join(f'<x v="{idx[c][v]}"/>' if c in idx else f'<n v="{v}"/>' for c, v in zip(df.columns, row)) + "</r>"
                   for row in df.astype(object).itertuples(index=False))
    last = f"{xl_col_to_name(len(df.columns) - 1)}{len(df) + 1}"
    d = (f'{HEAD}<pivotCacheDefinition {NS} r:id="rId1" refreshOnLoad="1" refreshedBy="Olist project" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(df)}">'
         f'<cacheSource type="worksheet"><worksheetSource ref="A1:{last}" sheet={quoteattr(sheet)}/></cacheSource><cacheFields count="{len(df.columns)}">{fields}</cacheFields></pivotCacheDefinition>')
    return d, f'{HEAD}<pivotCacheRecords {NS} count="{len(df)}">{recs}</pivotCacheRecords>'


def pivot(name, cid, cols, axes, counts, row, colf, page, data, ref, first_data_row):
    pf = ""
    for c in cols:
        if c in axes:
            n = counts[c]
            pf += (f'<pivotField axis="{axes[c]}" compact="0" outline="0" showAll="0"><items count="{n+1}">' +
                   "".join(f'<item x="{k}"/>' for k in range(n)) + '<item t="default"/></items></pivotField>')
        else:
            pf += f'<pivotField {"dataField=" + chr(34) + "1" + chr(34) + " " if c in data else ""}compact="0" outline="0" showAll="0"/>'
    ix = cols.index
    items = lambda n: "".join("<i><x/></i>" if k == 0 else f'<i><x v="{k}"/></i>' for k in range(n)) + '<i t="grand"><x/></i>'
    if colf:
        colx = f'<colFields count="1"><field x="{ix(colf)}"/></colFields><colItems count="{counts[colf]+1}">{items(counts[colf])}</colItems>'
    else:
        colx = (f'<colFields count="1"><field x="-2"/></colFields><colItems count="{len(data)}">' +
                "".join("<i><x/></i>" if k == 0 else f'<i i="{k}"><x v="{k}"/></i>' for k in range(len(data))) + "</colItems>")
    df = "".join(f'<dataField name={quoteattr("Total " + h.lower())} fld="{ix(h)}" baseField="0" baseItem="0" numFmtId="3"/>' for h in data)
    return (f'{HEAD}<pivotTableDefinition {NS.split(" xmlns:r")[0]} name="{name}" cacheId="{cid}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" '
            f'applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" '
            f'itemPrintTitles="1" createdVersion="6" indent="0" compact="0" compactData="0" gridDropZones="0">'
            f'<location ref="{ref}" firstHeaderRow="{1 if colf else 0}" firstDataRow="{first_data_row}" firstDataCol="1" rowPageCount="1" colPageCount="1"/>'
            f'<pivotFields count="{len(cols)}">{pf}</pivotFields><rowFields count="1"><field x="{ix(row)}"/></rowFields>'
            f'<rowItems count="{counts[row]+1}">{items(counts[row])}</rowItems>{colx}'
            f'<pageFields count="1"><pageField fld="{ix(page)}" hier="-1"/></pageFields><dataFields count="{len(data)}">{df}</dataFields>'
            f'<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>')


sheets = {n: k for k, n in enumerate(("Summary", "State Lookup", "Pivot Sales", "Pivot Delivery"), 1)}
all_states, months = sorted(sales["State"].unique()), sorted(sales["Month"].unique())
defs = [("Pivot Sales", *cache(sales, "Data Sales", {"Year": years, "Month": months, "State": all_states, "Category": cats}),
         pivot("PivotSales", 101, list(sales.columns), {"Year": "axisCol", "State": "axisPage", "Category": "axisRow"},
               {"Year": len(years), "State": len(all_states), "Category": len(cats)}, "Category", "Year", "State", ["Revenue"], f"A6:E{8+len(cats)}", 2)),
        ("Pivot Delivery", *cache(deliv, "Data Delivery", {"Year": years, "Month": sorted(deliv["Month"].unique()), "State": states}),
         pivot("PivotDelivery", 102, list(deliv.columns), {"Year": "axisPage", "State": "axisRow"},
               {"Year": len(years), "State": len(states)}, "State", None, "Year", dvals, f"A6:E{7+len(states)}", 1))]
tmp = FILE.with_suffix(".tmp")
with zipfile.ZipFile(FILE) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
    parts = {n: zi.read(n) for n in zi.namelist()}
    ctype, wbx, wrel = "", "", ""
    for k, (sheet, cdef, crec, ptab) in enumerate(defs, 1):
        parts[f"xl/pivotCache/pivotCacheDefinition{k}.xml"], parts[f"xl/pivotCache/pivotCacheRecords{k}.xml"] = cdef, crec
        parts[f"xl/pivotTables/pivotTable{k}.xml"] = ptab
        rels = lambda t, target: f'{HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/{t}" Target="{target}"/></Relationships>'
        parts[f"xl/pivotCache/_rels/pivotCacheDefinition{k}.xml.rels"] = rels("pivotCacheRecords", f"pivotCacheRecords{k}.xml")
        parts[f"xl/pivotTables/_rels/pivotTable{k}.xml.rels"] = rels("pivotCacheDefinition", f"../pivotCache/pivotCacheDefinition{k}.xml")
        srel = f"xl/worksheets/_rels/sheet{sheets[sheet]}.xml.rels"
        assert srel not in parts
        parts[srel] = rels("pivotTable", f"../pivotTables/pivotTable{k}.xml")
        mt = "application/vnd.openxmlformats-officedocument.spreadsheetml."
        ctype += (f'<Override PartName="/xl/pivotCache/pivotCacheDefinition{k}.xml" ContentType="{mt}pivotCacheDefinition+xml"/>'
                  f'<Override PartName="/xl/pivotCache/pivotCacheRecords{k}.xml" ContentType="{mt}pivotCacheRecords+xml"/>'
                  f'<Override PartName="/xl/pivotTables/pivotTable{k}.xml" ContentType="{mt}pivotTable+xml"/>')
        wbx += f'<pivotCache cacheId="{100+k}" r:id="rIdP{k}"/>'
        wrel += f'<Relationship Id="rIdP{k}" Type="{REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition{k}.xml"/>'
    for n, a, b in (("[Content_Types].xml", "</Types>", ctype + "</Types>"), ("xl/_rels/workbook.xml.rels", "</Relationships>", wrel + "</Relationships>"),
                    ("xl/workbook.xml", "</workbook>", f"<pivotCaches>{wbx}</pivotCaches></workbook>")):
        text = parts[n].decode()
        assert a in text
        parts[n] = text.replace(a, b)
    for n, data in parts.items():
        zo.writestr(n, data)
tmp.replace(FILE)
print(f"Wrote {FILE.name}: {FILE.stat().st_size/1e6:.1f} MB, {len(sales):,} + {len(deliv):,} data rows")
