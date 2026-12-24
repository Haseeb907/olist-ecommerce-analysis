"""Step 6 - Prove that the numbers agree and that the Power BI files are sound.

    python python/05_validate.py [folder with a clone of github.com/microsoft/json-schemas]

What this can NOT do: run DAX or draw the visuals. That needs Power BI Desktop.
"""
import json
import re
import sys
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
OUT, P = ROOT / "outputs", ROOT / "data/processed"
MODEL, REPORT = ROOT / "powerbi/Olist.SemanticModel/definition", ROOT / "powerbi/Olist.Report"
problems = []


def check(ok, text):
    print(("  OK    " if ok else "  FAIL  ") + text)
    if not ok:
        problems.append(text)


# ---------- 1. Totals ----------
print("1. Totals across tools")
sql, py = (json.loads((OUT / f"{n}_metrics.json").read_text()) for n in ("sql", "python"))
o, i = pd.read_csv(P / "fact_orders.csv"), pd.read_csv(P / "fact_items.csv")
od, id_ = o[o["is_delivered"] == 1], i[i["is_delivered"] == 1]
# The same logic as the DAX measures, on the exact files Power BI loads
pbi = {"revenue": id_["price"].sum(), "freight": id_["freight_value"].sum(), "delivered_orders": id_["order_key"].nunique(),
       "customers": od["customer_key"].nunique(), "deliveries_with_date": o["delay_days"].notna().sum(), "late_orders": (o["delay_days"] > 0).sum(),
       "reviews_delivered": od["review_score"].count(), "bad_reviews_delivered": (od["review_score"] <= 2).sum(), "paid": od["paid"].sum()}
wb = openpyxl.load_workbook(ROOT / "excel/Olist_Manager_Summary.xlsx", data_only=True)
dd = pd.DataFrame(list(wb["Data Delivery"].values)[1:], columns=[c.value for c in wb["Data Delivery"][1]])
ds = pd.DataFrame(list(wb["Data Sales"].values)[1:], columns=[c.value for c in wb["Data Sales"][1]])
xl = {"revenue": dd["Revenue"].sum(), "delivered_orders": dd["Orders"].sum(), "deliveries_with_date": dd["Deliveries"].sum(),
      "late_orders": dd["Late orders"].sum(), "reviews_delivered": dd["Reviews"].sum(), "bad_reviews_delivered": dd["Bad reviews"].sum()}
rows = []
for k, v in sql.items():
    vals = [v, py[k], pbi[k]] + ([xl[k]] if k in xl else [])
    rows.append({"measure": k, "SQL": v, "Python": py[k], "Excel": round(float(xl[k]), 2) if k in xl else "not in workbook", "Power BI data": round(float(pbi[k]), 2)})
    check(max(vals) - min(vals) < 0.005, f"{k}: {v:,}")
check(abs(ds["Revenue"].sum() - sql["revenue"]) < 0.005, "Excel sales sheet revenue")
pd.DataFrame(rows).to_csv(OUT / "reconciliation.csv", index=False)

# ---------- 2. Data model rules ----------
print("2. Power BI data rules")
for f, key in (("dim_date", "date"), ("dim_state", "state"), ("dim_category", "category_key"), ("dim_customer", "customer_key")):
    dim = pd.read_csv(P / f"{f}.csv", keep_default_na=False)
    check(dim[key].is_unique, f"{f}.{key} is unique")
    fk = {"date": "order_date", "state": "customer_state"}.get(key, key)
    for fn, t in (("fact_orders", o), ("fact_items", i)):
        if fk in t:
            check(set(t[fk].astype(str)) <= set(dim[key].astype(str)), f"every {fn}.{fk} exists in {f}")

# ---------- 3. Every field used by a measure or visual exists ----------
print("3. Field references")
fields, measures, dax = {}, set(), []
for f in (MODEL / "tables").glob("*.tmdl"):
    text = f.read_text(encoding="utf-8")
    fields[f.stem] = {c.strip("'") for c in re.findall(r"^\tcolumn ('[^']+'|\w+)", text, re.M)}
    measures |= {x.strip("'") for x in re.findall(r"^\tmeasure ('[^']+'|\w+)", text, re.M)}
    dax += re.findall(r"^\tmeasure .*?(?=^\t\t(?:formatString|displayFolder))", text, re.M | re.S)
reserved = [t for t in fields if t.strip().lower() in ("measures", "date")]
check(not reserved, "no table is called Measures or Date (Power BI problems)")
bad = []
for body in dax:
    expr = body.split("=", 1)[1]
    for t, c in re.findall(r"('[^']+'|\w+)\[([^\]]+)\]", expr):
        if c not in fields.get(t.strip("'"), ()):
            bad.append(f"{t}[{c}]")
    bad += [x for x in re.findall(r"(?<![\w'])\[([^\]]+)\]", expr) if x not in measures]
    if expr.count("(") != expr.count(")"):
        bad.append("brackets: " + body[:40])
check(not bad, f"{len(dax)} DAX measures use existing fields {bad or ''}")


def walk(x, alias):
    if isinstance(x, dict):
        if "From" in x:
            alias = {**alias, **{f["Name"]: f.get("Entity") for f in x["From"]}}
        for kind in ("Column", "Measure"):
            if kind in x and "Property" in x[kind]:
                src = x[kind]["Expression"]["SourceRef"]
                yield kind, src.get("Entity") or alias.get(src.get("Source")), x[kind]["Property"]
        for v in x.values():
            yield from walk(v, alias)
    elif isinstance(x, list):
        for v in x:
            yield from walk(v, alias)


used, visuals = set(), sorted(REPORT.glob("definition/pages/*/visuals/*/visual.json"))
for f in visuals:
    used |= set(walk(json.loads(f.read_text(encoding="utf-8")), {}))
bad = [u for u in used if (u[2] not in measures if u[0] == "Measure" else u[2] not in fields.get(u[1], ()))]
check(not bad, f"{len(visuals)} visuals use {len(used)} existing fields {bad or ''}")
print("   Measures without a visual:", sorted(measures - {u[2] for u in used}) or "none")

# ---------- 4. Layout ----------
print("4. Page layout")
for page in REPORT.glob("definition/pages/*/page.json"):
    pos = [{"x": -1, "y": -1, "width": 0, "height": 0, **json.loads(v.read_text())["position"]} for v in page.parent.glob("visuals/*/visual.json")]
    inside = all(p["x"] >= 0 and p["y"] >= 0 and p["x"] + p["width"] <= 1280 and p["y"] + p["height"] <= 720 for p in pos)
    def clash(a, b):
        """Visuals may sit fully on top of a panel, but must not partly cover each other."""
        apart = a["x"] >= b["x"] + b["width"] or b["x"] >= a["x"] + a["width"] or a["y"] >= b["y"] + b["height"] or b["y"] >= a["y"] + a["height"]
        within = lambda p, q: (p["x"] >= q["x"] and p["y"] >= q["y"] and p["x"] + p["width"] <= q["x"] + q["width"] and p["y"] + p["height"] <= q["y"] + q["height"]
                               and p["z"] > q["z"])
        return not (apart or within(a, b) or within(b, a))

    hit = [(a, b) for n, a in enumerate(pos) for b in pos[n + 1:] if clash(a, b)]
    check(inside and not hit, f"{json.loads(page.read_text())['displayName']}: {len(pos)} visuals fit the page and none cut into each other {hit[:2] or ''}")

# ---------- 5. Microsoft JSON schemas ----------
if len(sys.argv) > 1:
    print("5. Microsoft JSON schemas")
    from jsonschema import Draft7Validator
    from referencing import Registry, Resource
    from referencing.jsonschema import DRAFT7
    base, prefix = Path(sys.argv[1]), "https://developer.microsoft.com/json-schemas/"
    load = lambda uri: Resource.from_contents(json.loads((base / uri.removeprefix(prefix)).read_text(encoding="utf-8-sig")), default_specification=DRAFT7)
    reg, errors, n = Registry(retrieve=load), [], 0
    for f in [p for p in (ROOT / "powerbi").rglob("*") if p.is_file() and p.suffix in ("", ".json", ".pbip", ".pbir", ".pbism")]:
        doc = json.loads(f.read_text(encoding="utf-8-sig"))
        if isinstance(doc, dict) and str(doc.get("$schema", "")).startswith(prefix) and "BaseThemes" not in str(f) and f.parent.name != "theme":
            n += 1
            errors += [f"{f.relative_to(ROOT)} {list(e.absolute_path)}: {e.message[:200]}"
                       for e in Draft7Validator(reg.get_or_retrieve(doc["$schema"]).value.contents, registry=reg).iter_errors(doc)]
    check(not errors, f"{n} files match their official schema")
    print("\n".join(errors[:15]))

print("\nALL CHECKS PASSED" if not problems else f"\n{len(problems)} PROBLEM(S)")
sys.exit(bool(problems))
