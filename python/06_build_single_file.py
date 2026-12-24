"""Build ONE Power BI file (.pbit) with the data inside.

    python python/06_build_single_file.py path/to/pbi-tools.core

It has the same tables, measures and pages as the PBIP project, but uses the
older report format, so no preview feature, folder path or CSV file is needed.
Packaging is done by the open-source tool pbi-tools (https://pbi.tools).
"""
import base64
import csv
import importlib.util
import io
import json
import shutil
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("pbi", ROOT / "python/04_build_powerbi.py")
pbi = importlib.util.module_from_spec(spec)
spec.loader.exec_module(pbi)
TARGET = ROOT / "powerbi/Olist_Dashboard.pbit"
BASE = "CY23SU04"
# Columns that no measure or visual uses are left out to keep the file small
SKIP = {"Orders": {"items", "sellers", "item_revenue", "freight", "paid"}}
CHUNK = 20000


def dumps(x):
    return json.dumps(x, ensure_ascii=False, separators=(",", ":"))


# ---------- Model ----------
def packed_source(csv_name, cols):
    """The rows as compressed text inside the query, like Power BI's own 'Enter data'."""
    with open(ROOT / f"data/processed/{csv_name}.csv", encoding="utf-8", newline="") as f:
        rows = list(csv.DictReader(f))
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow([c[1] for c in cols])
    w.writerows([[r[c[0]] for c in cols] for r in rows])
    z = zlib.compressobj(9, zlib.DEFLATED, -15)
    text = base64.b64encode(z.compress(buf.getvalue().encode("utf-8")) + z.flush()).decode()
    parts = [text[i:i + CHUNK] for i in range(0, len(text), CHUNK)]
    types = ", ".join(f'{{"{b}", {pbi.M_TYPE[t]}}}' for _, b, t, _ in cols)
    return (["let", "    Packed = Text.Combine({"] + [f'        "{p}"{"," if n < len(parts) - 1 else ""}' for n, p in enumerate(parts)] +
            ["    }),",
             "    Unpacked = Binary.Decompress(Binary.FromText(Packed, BinaryEncoding.Base64), Compression.Deflate),",
             f'    Source = Csv.Document(Unpacked, [Delimiter = ",", Columns = {len(cols)}, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),',
             "    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),",
             '    EmptyToNull = Table.ReplaceValue(Headers, "", null, Replacer.ReplaceValue, Table.ColumnNames(Headers)),',
             f'    Typed = Table.TransformColumnTypes(EmptyToNull, {{{types}}}, "en-US")', "in", "    Typed"])


def model():
    tables = []
    for name, (file, cols) in pbi.TABLES.items():
        cols = [c for c in cols if c[0] not in SKIP.get(name, ())]
        t = {"name": name, "lineageTag": pbi.uid(name)}
        if name == "Calendar":
            t["dataCategory"] = "Time"
        t["columns"] = []
        for _, col, typ, opt in cols:
            c = {"name": col, "dataType": typ, "sourceColumn": col, "summarizeBy": "none", "lineageTag": pbi.uid(name + col),
                 "formatString": opt.get("format", "yyyy-mm-dd") if typ == pbi.DATE else "#,##0.00" if typ == pbi.MONEY else "0"}
            if typ == pbi.TXT:
                del c["formatString"]
            if opt.get("hidden"):
                c["isHidden"] = True
            if opt.get("key") and name == "Calendar":
                c["isKey"] = True
            if opt.get("sort"):
                c["sortByColumn"] = opt["sort"]
            c["annotations"] = [{"name": "SummarizationSetBy", "value": "User"}]
            if typ == pbi.DATE:
                c["annotations"].append({"name": "UnderlyingDateTimeDataType", "value": "Date"})
            t["columns"].append(c)
        t["partitions"] = [{"name": name, "mode": "import", "source": {"type": "m", "expression": packed_source(file, cols)}}]
        t["annotations"] = [{"name": "PBI_ResultType", "value": "Table"}]
        tables.append(t)
    tables.append({
        "name": pbi.MEASURE_TABLE, "lineageTag": pbi.uid(pbi.MEASURE_TABLE),
        "columns": [{"name": "Placeholder", "dataType": "int64", "isHidden": True, "sourceColumn": "Placeholder", "summarizeBy": "none",
                     "lineageTag": pbi.uid("Placeholder")}],
        "measures": [{"name": n, "description": d, "expression": x.split("\n") if "\n" in x else x, **({"formatString": f} if f else {}),
                      "displayFolder": g, "lineageTag": pbi.uid("m" + n)} for n, g, f, d, x in pbi.MEASURES],
        "partitions": [{"name": pbi.MEASURE_TABLE, "mode": "import", "source": {"type": "m", "expression": [
            "let", "    Source = #table(type table [Placeholder = Int64.Type], {{1}})", "in", "    Source"]}}],
        "annotations": [{"name": "PBI_ResultType", "value": "Table"}]})
    return {"name": "Olist", "compatibilityLevel": 1550, "model": {
        "culture": "en-US", "sourceQueryCulture": "en-US", "defaultPowerBIDataSourceVersion": "powerBI_V3", "discourageImplicitMeasures": True,
        "dataAccessOptions": {"legacyRedirects": True, "returnErrorValuesAsNull": True}, "tables": tables,
        "relationships": [{"name": pbi.uid(f + c + t), "fromTable": f, "fromColumn": c, "toTable": t, "toColumn": k} for f, c, t, k in pbi.RELATIONSHIPS],
        "annotations": [{"name": "__PBI_TimeIntelligenceEnabled", "value": "0"},
                        {"name": "PBI_QueryOrder", "value": json.dumps([t["name"] for t in tables])}]}}


# ---------- Report: translate the PBIR visuals into the older format ----------
def old_visual(v):
    p, vis = v["position"], v["visual"]
    single = {"visualType": vis["visualType"]}
    if "query" in vis:
        alias, select, names = {}, [], {}

        def local(field):
            kind = next(iter(field))
            entity = field[kind]["Expression"]["SourceRef"]["Entity"]
            alias.setdefault(entity, f"t{len(alias)}")
            return {kind: {"Expression": {"SourceRef": {"Source": alias[entity]}}, "Property": field[kind]["Property"]}}

        single["projections"] = {}
        for role, data in vis["query"]["queryState"].items():
            single["projections"][role] = [{"queryRef": x["queryRef"], **({"active": True} if x.get("active") else {})} for x in data["projections"]]
            for x in data["projections"]:
                if x["queryRef"] not in [s["Name"] for s in select]:
                    select.append({**local(x["field"]), "Name": x["queryRef"], "NativeReferenceName": x["nativeQueryRef"]})
                if x.get("displayName"):
                    names[x["queryRef"]] = {"displayName": x["displayName"]}
        order = [{"Direction": 1 if s["direction"] == "Ascending" else 2, "Expression": local(s["field"])}
                 for s in vis["query"].get("sortDefinition", {}).get("sort", [])]
        single["prototypeQuery"] = {"Version": 2, "From": [{"Name": a, "Entity": e, "Type": 0} for e, a in alias.items()], "Select": select}
        if order:
            single["prototypeQuery"]["OrderBy"] = order
        if names:
            single["columnProperties"] = names
    single["drillFilterOtherVisuals"] = True
    if "syncGroup" in vis:
        single["syncGroup"] = vis["syncGroup"]
    single["objects"], single["vcObjects"] = vis.get("objects", {}), json.loads(dumps(vis.get("visualContainerObjects", {})))
    for link in single["vcObjects"].get("visualLink", []):  # page names have a prefix in the older format
        if "navigationSection" not in link["properties"]:
            continue
        target = link["properties"]["navigationSection"]["expr"]["Literal"]
        target["Value"] = "'ReportSection" + target["Value"][1:]
    pos = {k: p[k] for k in ("x", "y", "z", "width", "height", "tabOrder")}
    filters = [{"name": f["name"], "expression": f["field"], "filter": f["filter"], "type": f["type"], "howCreated": 1, "objects": {}}
               for f in v.get("filterConfig", {}).get("filters", [])]
    return ({k: float(p[k]) for k in ("x", "y", "z", "width", "height")},
            {"name": v["name"], "layouts": [{"id": 0, "position": pos}], "singleVisual": single,
             **({"howCreated": v["howCreated"]} if "howCreated" in v else {})}, filters)


def build(tool):
    TARGET.unlink(missing_ok=True)  # never leave an old file behind if the build fails
    with tempfile.TemporaryDirectory() as tmp:
        d = Path(tmp) / "Olist"
        w = pbi.write
        w(d / ".pbixproj.json", {"version": "1.0", "settings": {"model": {"serializationMode": "Raw"}}})
        w(d / "Version.txt", "1.20")
        w(d / "ReportMetadata.json", {"Version": 5, "AutoCreatedRelationships": [], "CreatedFrom": "Cloud", "CreatedFromRelease": "2020.07"})
        w(d / "ReportSettings.json", {
            "Version": 1, "ReportSettings": {"ShowHiddenFields": False, "IsRelationshipAutodetectionEnabled": False, "IsParallelQueryLoadingEnabled": True,
                                             "IsAutoRecoveryEnabledForThisFile": True, "IsQnaEnabledForThisFile": False,
                                             "UserConsentsToCompositeModels": False, "UserConsentsToQnaForLiveConnect": False},
            "QueriesSettings": {"TypeDetectionEnabled": False, "RelationshipImportEnabled": False, "RelationshipRefreshEnabled": False,
                                "RunBackgroundAnalysis": False, "Version": "2.70.5494.701"}})
        w(d / "Model/database.json", model())
        r = d / "Report"
        w(r / "report.json", {"id": 0, "layoutOptimization": 0, "resourcePackages": [
            {"resourcePackage": {"disabled": False, "name": "SharedResources", "type": 2, "items": [{"name": BASE, "path": f"BaseThemes/{BASE}.json", "type": 202}]}},
            {"resourcePackage": {"disabled": False, "name": "RegisteredResources", "type": 1, "items": [{"name": "OlistTheme.json", "path": "OlistTheme.json", "type": 201}]}}]})
        w(r / "config.json", {"version": "5.43", "themeCollection": {"baseTheme": {"name": BASE, "version": "5.43", "type": 2},
                                                                     "customTheme": {"name": "OlistTheme.json", "version": "5.43", "type": 1}},
                              "activeSectionIndex": 0, "defaultDrillFilterOtherVisuals": True,
                              "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": 1, "useNewFilterPaneExperience": True, "allowChangeFilterTypes": True},
                              "objects": {"outspacePane": [{"properties": {"expanded": {"expr": {"Literal": {"Value": "false"}}}}}]}})
        w(r / "filters.json", "[]")
        w(d / "StaticResources/RegisteredResources/OlistTheme.json", pbi.THEME)
        w(d / f"StaticResources/SharedResources/BaseThemes/{BASE}.json", (ROOT / f"powerbi/theme/{BASE}.json").read_text(encoding="utf-8-sig"))
        for n, page in enumerate(pbi.pages()):
            s = r / f"sections/{n:03d}_{page.key.title()}"
            w(s / "section.json", {"name": "ReportSection" + pbi.page_id(page.key), "displayName": page.key.title(),
                                   "ordinal": n, "displayOption": 1, "width": 1280, "height": 720})
            w(s / "config.json", {"objects": {"background": [pbi.props(color=pbi.color(pbi.PAGE), transparency=0)]}})
            w(s / "filters.json", "[]")
            for k, v in enumerate(page.visuals):
                box, config, filters = old_visual(v)
                f = s / f"visualContainers/{k:05d}_{v['visual']['visualType']} ({v['name'][:5]})"
                w(f / "visualContainer.json", box); w(f / "config.json", config); w(f / "filters.json", filters)
        out = Path(tmp) / "out.pbit"
        subprocess.run([tool, "compile", "-folder", str(d), "-outPath", str(out), "-format", "PBIT", "-overwrite"], check=True, timeout=100, stdin=subprocess.DEVNULL)
        shutil.copy(out, TARGET)
    print(f"Wrote {TARGET.name}: {TARGET.stat().st_size / 1e6:.1f} MB")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    build(sys.argv[1])
