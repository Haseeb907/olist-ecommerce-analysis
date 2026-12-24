"""Check the single Power BI file: unpack its data, recompute the totals, check every field on every page."""
import base64
import io
import json
import re
import sys
import zipfile
import zlib
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
z = zipfile.ZipFile(ROOT / "powerbi/Olist_Dashboard.pbit")
schema = json.loads(z.read("DataModelSchema").decode("utf-16-le"))["model"]
layout = json.loads(z.read("Report/Layout").decode("utf-16-le"))
sql = json.loads((ROOT / "outputs/sql_metrics.json").read_text())
bad = []


def check(ok, text):
    print(("  OK    " if ok else "  FAIL  ") + text)
    bad.extend([] if ok else [text])


data, cols, measures = {}, {}, set()
for t in schema["tables"]:
    cols[t["name"]] = {c["name"] for c in t["columns"]}
    measures |= {m["name"] for m in t.get("measures", [])}
    text = "\n".join(t["partitions"][0]["source"]["expression"])
    if "Packed" in text:
        packed = "".join(re.findall(r'^        "([A-Za-z0-9+/=]+)",?$', text, re.M))
        data[t["name"]] = pd.read_csv(io.BytesIO(zlib.decompress(base64.b64decode(packed), -15)), keep_default_na=False, na_values=[""])
        check(set(data[t["name"]].columns) == cols[t["name"]], f"{t['name']}: {len(data[t['name']]):,} rows, columns match")
# A query must not mention its own name, or the name of another query, outside quoted text
names, refs = [t["name"] for t in schema["tables"]], []
library = {"Text", "Binary", "Table", "Csv", "Compression", "BinaryEncoding", "QuoteStyle", "Replacer", "Int64", "Currency", "Date", "Number", "List", "Record", "Type"}
for t in schema["tables"]:
    words = set(re.findall(r"[A-Za-z_]\w*", re.sub(r'"[^"]*"', "", "\n".join(t["partitions"][0]["source"]["expression"]))))
    refs += [f"{t['name']} -> {n}" for n in names if n.lower() in {w.lower() for w in words}]
check(not refs and not set(names) & library, f"no query refers to itself or shares a name with Power Query {refs or ''}")
o, i = data["Orders"], data["Order Items"]
od, idl = o[o["Is Delivered"] == 1], i[i["Is Delivered"] == 1]
got = {"revenue": idl["Price"].sum(), "freight": idl["Freight"].sum(), "delivered_orders": idl["Order Key"].nunique(), "customers": od["Customer Key"].nunique(),
       "deliveries_with_date": o["Delay Days"].notna().sum(), "late_orders": (o["Delay Days"] > 0).sum(), "reviews_delivered": od["Review Score"].count(),
       "bad_reviews_delivered": (od["Review Score"] <= 2).sum()}
for k, v in got.items():
    check(abs(v - sql[k]) < 0.005, f"{k} matches SQL: {sql[k]:,}")
wrong = []
for t in schema["tables"]:
    for m in t.get("measures", []):
        x = m["expression"] if isinstance(m["expression"], str) else "\n".join(m["expression"])
        wrong += [f"{a}[{b}]" for a, b in re.findall(r"('[^']+'|\w+)\[([^\]]+)\]", x) if b not in cols.get(a.strip("'"), ())]
        wrong += [b for b in re.findall(r"(?<![\w'])\[([^\]]+)\]", x) if b not in measures]
check(not wrong, f"{len(measures)} measures use existing fields {wrong or ''}")


def fields(x, alias):
    if isinstance(x, dict):
        if "From" in x:
            alias = {**alias, **{f["Name"]: f.get("Entity") for f in x["From"]}}
        for k in ("Column", "Measure"):
            if k in x and "Property" in x[k]:
                s = x[k]["Expression"]["SourceRef"]
                yield k, s.get("Entity") or alias.get(s.get("Source")), x[k]["Property"]
        for v in x.values():
            yield from fields(v, alias)
    elif isinstance(x, list):
        for v in x:
            yield from fields(v, alias)


for s in layout["sections"]:
    miss, n = [], 0
    for v in s["visualContainers"]:
        c, f = json.loads(v["config"]), json.loads(v["filters"])
        sv, n = c["singleVisual"], n + 1
        names = {q["Name"] for q in sv.get("prototypeQuery", {}).get("Select", [])}
        miss += [p["queryRef"] for r in sv.get("projections", {}).values() for p in r if p["queryRef"] not in names]
        miss += [u for u in fields([c, f], {}) if (u[2] not in measures or u[1] != "Key Measures" if u[0] == "Measure" else u[2] not in cols.get(u[1], ()))]
    check(not miss, f"page {s['displayName']}: {n} visuals use existing fields {miss or ''}")
print("ALL CHECKS PASSED" if not bad else f"{len(bad)} PROBLEM(S)")
sys.exit(bool(bad))
