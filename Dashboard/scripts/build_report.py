"""Generate the Power BI project (PBIP: TMDL model + PBIR report), theme and designed page backgrounds.

Usage: python -I build_report.py <Dashboard folder>
Re-run any time; it rewrites the generated files.
"""
import json
import shutil
import subprocess
import sys
import uuid
from pathlib import Path

ROOT = Path(sys.argv[1]).resolve()
NAME = "Superstore Sales"
DATA = ROOT / "Data"
DESIGN = ROOT / "design"
REPORT = ROOT / f"{NAME}.Report"
MODEL = ROOT / f"{NAME}.SemanticModel"
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
W, H = 1280, 720

# ---------------------------------------------------------------- palette
BG0, PANEL, PANEL2, LINE = "#0F131D", "#141A28", "#171E2E", "#232B3E"
TEXT, MUTED, FAINT = "#E8ECF4", "#8A93A8", "#5B6478"
CYAN, VIOLET, ORANGE, RED, SLATE = "#19E3D3", "#6C5CFF", "#FF8A3D", "#FF4D5E", "#3A4359"
FONT, FONT_SB = "Segoe UI", "Segoe UI Semibold"

SCHEMA = "https://developer.microsoft.com/json-schemas/fabric"
V_SCHEMA = f"{SCHEMA}/item/report/definition/visualContainer/2.4.0/schema.json"


def wjson(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False), encoding="utf-8")


def wtext(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


# ======================================================================= SEMANTIC MODEL (TMDL)
M_TYPES = {"string": "type text", "int64": "Int64.Type", "double": "type number", "dateTime": "type date"}

TABLES = {
    "Sales": ("fact_sales.csv", [
        ("Line ID", "int64", "0", "hidden"), ("Order ID", "string", None, None), ("Order Date", "dateTime", "dd mmm yyyy", None),
        ("Ship Date", "dateTime", "dd mmm yyyy", None), ("Ship Days", "int64", "0", None),
        ("Ship Mode", "string", None, None), ("Order Priority", "string", None, None),
        ("ProductKey", "int64", "0", "hidden"), ("CustomerKey", "int64", "0", "hidden"), ("GeoKey", "int64", "0", "hidden"),
        ("Sales", "double", "\\$#,0.00", "sum"), ("Quantity", "int64", "#,0", "sum"), ("Discount", "double", "0%", None),
        ("Gross Sales", "double", "\\$#,0.00", "sum"), ("Shipping Cost", "double", "\\$#,0.00", "sum"),
        ("Profit", "double", "\\$#,0.00", "sum"), ("Returned", "int64", "0", None)]),
    "Product": ("dim_product.csv", [
        ("ProductKey", "int64", "0", "hidden"), ("Product ID", "string", None, None), ("Product Name", "string", None, None),
        ("Category", "string", None, None), ("Sub-Category", "string", None, None)]),
    "Customer": ("dim_customer.csv", [
        ("CustomerKey", "int64", "0", "hidden"), ("Customer ID", "string", None, None),
        ("Customer Name", "string", None, None), ("Segment", "string", None, None)]),
    "Geography": ("dim_geography.csv", [
        ("GeoKey", "int64", "0", "hidden"), ("City", "string", None, "City"), ("State", "string", None, "StateOrProvince"),
        ("Country", "string", None, "Country"), ("Market", "string", None, None), ("Region", "string", None, None),
        ("Manager", "string", None, None)]),
    # search: one row per term ("Chairs · Sub-category"); the bridge links every order line to its terms
    "Search": ("search_terms.csv", [
        ("Search", "string", None, "sortBy:Sort"), ("Term", "string", None, None), ("Kind", "string", None, None),
        ("Sort", "int64", "0", "hidden")]),
    "SearchBridge": ("search_bridge.csv", [
        ("Line ID", "int64", "0", "hidden"), ("Search", "string", None, "hidden")]),
}


def q(name):
    return f"'{name}'" if any(c in name for c in " -%Δ()/") or name in ("Date",) else name


CALC_COLS = {
    "Customer": [
    "\tcolumn 'First Order Date' = CALCULATE(MIN(Sales[Order Date]))",
    "\t\tdataType: dateTime", "\t\tformatString: dd mmm yyyy", "\t\tsummarizeBy: none", "",
    "\tcolumn 'First Order Year' = YEAR(Customer[First Order Date])",
    "\t\tdataType: int64", "\t\tformatString: 0", "\t\tsummarizeBy: none", ""]}


def tmdl_import_table(tname, csv, cols):
    out = [f"table {q(tname)}", ""]
    for cname, dtype, fmt, extra in cols:
        out.append(f"\tcolumn {q(cname)}")
        out.append(f"\t\tdataType: {dtype}")
        if fmt:
            out.append(f"\t\tformatString: {fmt}")
        if extra == "hidden":
            out.append("\t\tisHidden")
        if extra in ("City", "StateOrProvince", "Country"):
            out.append(f"\t\tdataCategory: {extra}")
        out.append(f"\t\tsummarizeBy: {'sum' if extra == 'sum' else 'none'}")
        out.append(f"\t\tsourceColumn: {cname}")
        if extra and extra.startswith("sortBy:"):
            out.append(f"\t\tsortByColumn: {q(extra.split(':', 1)[1])}")
        out.append("")
    types = ", ".join(f'{{"{c}", {M_TYPES[d]}}}' for c, d, _, _ in cols)
    m = [
        "let",
        f'    Source = Csv.Document(File.Contents(DataFolder & "{csv}"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),',
        "    Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),",
        f'    Typed = Table.TransformColumnTypes(Promoted, {{{types}}}, "en-US")',
        "in",
        "    Typed",
    ]
    out += CALC_COLS.get(tname, [])
    out += [f"\tpartition {q(tname)} = m", "\t\tmode: import", "\t\tsource ="]
    out += ["\t\t\t\t" + line for line in m]
    return "\n".join(out) + "\n"


DATE_TABLE = """table Date
\tdataCategory: Time

\tcolumn Date
\t\tdataType: dateTime
\t\tisKey
\t\tformatString: dd mmm yyyy
\t\tsummarizeBy: none
\t\tisNameInferred
\t\tsourceColumn: [Date]

\tcolumn Year
\t\tdataType: int64
\t\tformatString: 0
\t\tsummarizeBy: none
\t\tisNameInferred
\t\tsourceColumn: [Year]

\tcolumn 'Month Num'
\t\tdataType: int64
\t\tformatString: 0
\t\tisHidden
\t\tsummarizeBy: none
\t\tisNameInferred
\t\tsourceColumn: [Month Num]

\tcolumn Month
\t\tdataType: string
\t\tsummarizeBy: none
\t\tisNameInferred
\t\tsourceColumn: [Month]
\t\tsortByColumn: 'Month Num'

\tcolumn Quarter
\t\tdataType: string
\t\tsummarizeBy: none
\t\tisNameInferred
\t\tsourceColumn: [Quarter]

\tpartition Date = calculated
\t\tmode: import
\t\tsource =
\t\t\t\tADDCOLUMNS(
\t\t\t\t    CALENDAR(DATE(YEAR(MIN(Sales[Order Date])), 1, 1), DATE(YEAR(MAX(Sales[Order Date])), 12, 31)),
\t\t\t\t    "Year", YEAR([Date]),
\t\t\t\t    "Month Num", MONTH([Date]),
\t\t\t\t    "Month", FORMAT([Date], "MMM"),
\t\t\t\t    "Quarter", "Q" & QUARTER([Date])
\t\t\t\t)
"""

# ---- measures: (name, dax, format, folder)
MEASURES = []


def m(name, dax, fmt=None, folder=None):
    MEASURES.append((name, dax.strip(), fmt, folder))


CUR, PCT, INT = "\\$#,0;(\\$#,0);\\$#,0", "0.0%;-0.0%;0.0%", "#,0"
ARROW = "▲ 0.0%;▼ 0.0%;0.0%"

m("Sales", "SUM(Sales[Sales])", CUR, "Base")
m("Profit", "SUM(Sales[Profit])", CUR, "Base")
m("Units", "SUM(Sales[Quantity])", INT, "Base")
m("Orders", "DISTINCTCOUNT(Sales[Order ID])", INT, "Base")
m("Customers", "DISTINCTCOUNT(Sales[CustomerKey])", INT, "Base")
m("Products Sold", "DISTINCTCOUNT(Sales[ProductKey])", INT, "Base")
m("Gross Sales Amount", "SUM(Sales[Gross Sales])", CUR, "Base")
m("Returned Orders", "CALCULATE(DISTINCTCOUNT(Sales[Order ID]), Sales[Returned] = 1)", INT, "Base")
m("Latest Year", "YEAR(CALCULATE(MAX(Sales[Order Date]), REMOVEFILTERS()))", "0", "Time")
m("Selected Year", "IF(ISFILTERED('Date'[Year]), MAX('Date'[Year]), [Latest Year])", "0", "Time")

for base, fmt in [("Sales", CUR), ("Profit", CUR), ("Units", INT), ("Orders", INT), ("Customers", INT),
                  ("Products Sold", INT), ("Gross Sales Amount", CUR)]:
    m(f"{base} CY", f"VAR y = [Selected Year]\nRETURN CALCULATE([{base}], 'Date'[Year] = y)", fmt, base)
    m(f"{base} PY", f"VAR y = [Selected Year]\nRETURN CALCULATE([{base}], 'Date'[Year] = y - 1)", fmt, base)
    m(f"{base} Δ PY", f"IF(NOT ISBLANK([{base} PY]), [{base} CY] - [{base} PY])", fmt, base)
    m(f"{base} Δ PY %", f"DIVIDE([{base} CY] - [{base} PY], [{base} PY])", ARROW, base)
    m(f"{base} Δ PY Color", f'IF([{base} CY] - [{base} PY] < 0, "{RED}", "{CYAN}")', None, base)
    m(f"{base} Δ PY Label",
      f'VAR p = [{base} Δ PY %]\nRETURN IF(ISBLANK([{base} PY]), "no prior year", FORMAT(p, "▲ 0.0%;▼ 0.0%;0.0%") & " vs PY")',
      None, base)

# ---- product analysis
m("ASP CY", "DIVIDE([Sales CY], [Units CY])", "\\$#,0.00", "Products")
m("ASP PY", "DIVIDE([Sales PY], [Units PY])", "\\$#,0.00", "Products")
m("ASP Δ PY Label", 'VAR p = DIVIDE([ASP CY] - [ASP PY], [ASP PY])\nRETURN IF(ISBLANK([ASP PY]), "no prior year", FORMAT(p, "▲ 0.0%;▼ 0.0%;0.0%") & " vs PY")', None, "Products")
m("ASP Δ PY Color", f'IF([ASP CY] < [ASP PY], "{RED}", "{CYAN}")', None, "Products")
m("Discount Cost CY", "[Gross Sales Amount CY] - [Sales CY]", CUR, "Products")
m("Discount Label", """VAR d = [Discount Cost CY]
RETURN
    SWITCH(TRUE(),
        d >= 1000000, "$" & FORMAT(d / 1000000, "0.00") & "M",
        d >= 1000, "$" & FORMAT(d / 1000, "0.0") & "K",
        "$" & FORMAT(d, "0")
    ) & " given away in discounts\"""", None, "Products")
m("Loss-making Products CY", """VAR y = [Selected Year]
RETURN
    CALCULATE(
        COUNTROWS(FILTER(VALUES(Sales[ProductKey]), CALCULATE(SUM(Sales[Profit])) < 0)),
        'Date'[Year] = y
    ) + 0""", INT, "Products")
m("Loss-making Label", 'FORMAT(DIVIDE([Loss-making Products CY], [Products Sold CY]), "0.0%") & " of products sold"', None, "Products")
m("Margin CY", "DIVIDE([Profit CY], [Sales CY])", "0.0%", "Margin")
m("Margin PY", "DIVIDE([Profit PY], [Sales PY])", "0.0%", "Margin")
m("Margin Δ PY Label",
  'VAR d = ([Margin CY] - [Margin PY]) * 100\nRETURN IF(ISBLANK([Margin PY]), "no prior year", FORMAT(d, "▲ 0.0;▼ 0.0;0.0") & " pts vs PY")',
  None, "Margin")
m("Margin Δ PY Color", f'IF([Margin CY] < [Margin PY], "{RED}", "{CYAN}")', None, "Margin")
m("Margin Gauge Max", "0.2", "0%", "Margin")
m("AOV CY", "DIVIDE([Sales CY], [Orders CY])", CUR, "Operations")
m("Return Rate CY", "VAR y = [Selected Year]\nRETURN DIVIDE(CALCULATE([Returned Orders], 'Date'[Year] = y), [Orders CY])", "0.0%", "Operations")
m("Return Rate PY", "VAR y = [Selected Year]\nRETURN DIVIDE(CALCULATE([Returned Orders], 'Date'[Year] = y - 1), [Orders PY])", "0.0%", "Operations")
m("Return Rate Δ PY Label",
  'VAR d = ([Return Rate CY] - [Return Rate PY]) * 100\nRETURN IF(ISBLANK([Return Rate PY]), "no prior year", FORMAT(d, "▲ 0.0;▼ 0.0;0.0") & " pts vs PY")',
  None, "Operations")
m("Return Rate Δ PY Color", f'IF([Return Rate CY] > [Return Rate PY], "{RED}", "{CYAN}")', None, "Operations")
m("Avg Ship Days CY", "VAR y = [Selected Year]\nRETURN CALCULATE(AVERAGE(Sales[Ship Days]), 'Date'[Year] = y)", "0.0", "Operations")
m("Avg Discount CY", "VAR y = [Selected Year]\nRETURN CALCULATE(AVERAGE(Sales[Discount]), 'Date'[Year] = y)", "0.0%", "Operations")
m("Annual Bar Color", f'IF(MAX(\'Date\'[Year]) = [Latest Year], "{CYAN}", "{SLATE}")', None, "Formatting")
m("Profit Color", f'IF([Profit CY] < 0, "{RED}", "{VIOLET}")', None, "Formatting")

# ---- customer analysis
m("New Customers CY", """VAR y = [Selected Year]
RETURN
    CALCULATE(
        VAR lo = MIN('Date'[Date])
        VAR hi = MAX('Date'[Date])
        RETURN COUNTROWS(FILTER(Customer, Customer[First Order Date] >= lo && Customer[First Order Date] <= hi)),
        'Date'[Year] = y
    ) + 0""", INT, "Customers")
m("Returning Customers CY", "[Customers CY] - [New Customers CY]", INT, "Customers")
m("New Customers Label", 'FORMAT(DIVIDE([New Customers CY], [Customers CY]), "0.0%") & " of active customers"', None, "Customers")
m("Retention Rate CY", """VAR y = [Selected Year]
VAR pyC = CALCULATETABLE(VALUES(Sales[CustomerKey]), 'Date'[Year] = y - 1)
VAR cyC = CALCULATETABLE(VALUES(Sales[CustomerKey]), 'Date'[Year] = y)
RETURN DIVIDE(COUNTROWS(INTERSECT(pyC, cyC)), COUNTROWS(pyC))""", "0.0%", "Customers")
m("Retention Display", 'IF(ISBLANK([Retention Rate CY]), "–", FORMAT([Retention Rate CY], "0.0%"))', None, "Customers")
m("Retention Label", 'IF(ISBLANK([Customers PY]), "no prior year", "of " & FORMAT([Customers PY], "#,0") & " PY customers bought again")', None, "Customers")
for nm, num_, fmt_ in [("Sales per Customer", "Sales", CUR), ("Orders per Customer", "Orders", "0.00")]:
    m(f"{nm} CY", f"DIVIDE([{num_} CY], [Customers CY])", fmt_, "Customers")
    m(f"{nm} PY", f"DIVIDE([{num_} PY], [Customers PY])", fmt_, "Customers")
    m(f"{nm} Δ PY %", f"DIVIDE([{nm} CY] - [{nm} PY], [{nm} PY])", ARROW, "Customers")
    m(f"{nm} Δ PY Label", f'VAR p = [{nm} Δ PY %]\nRETURN IF(ISBLANK([{nm} PY]), "no prior year", FORMAT(p, "▲ 0.0%;▼ 0.0%;0.0%") & " vs PY")', None, "Customers")
    m(f"{nm} Δ PY Color", f'IF([{nm} CY] < [{nm} PY], "{RED}", "{CYAN}")', None, "Customers")


def tmdl_measures():
    out = ["table _Measures", ""]
    for name, dax, fmt, folder in MEASURES:
        lines = dax.split("\n")
        if len(lines) == 1:
            out.append(f"\tmeasure {q(name)} = {lines[0]}")
        else:
            out.append(f"\tmeasure {q(name)} =")
            out += ["\t\t\t" + ln for ln in lines]
        if fmt:
            out.append(f"\t\tformatString: {fmt}")
        if folder:
            out.append(f"\t\tdisplayFolder: {folder}")
        out.append("")
    out += ["\tcolumn Column", "\t\tdataType: int64", "\t\tisHidden", "\t\tformatString: 0", "\t\tsummarizeBy: none",
            "\t\tisNameInferred", "\t\tsourceColumn: [Column]", "",
            "\tpartition _Measures = calculated", "\t\tmode: import", '\t\tsource = ROW("Column", 0)', ""]
    return "\n".join(out)


def build_model():
    if MODEL.exists():
        shutil.rmtree(MODEL / "definition", ignore_errors=True)
    d = MODEL / "definition"
    wjson(MODEL / "definition.pbism", {"$schema": f"{SCHEMA}/item/semanticModel/definitionProperties/1.0.0/schema.json",
                                       "version": "4.2", "settings": {}})
    wtext(d / "database.tmdl", "database\n\tcompatibilityLevel: 1600\n")
    order = ["Sales", "Product", "Customer", "Geography", "Date", "Search", "SearchBridge", "_Measures"]
    wtext(d / "model.tmdl", "model Model\n\tculture: en-US\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n"
          "\tsourceQueryCulture: en-US\n\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n\n"
          + "".join(f"ref table {q(t)}\n" for t in order))
    folder = str(DATA) + "\\"
    wtext(d / "expressions.tmdl",
          f'expression DataFolder = "{folder}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
          "\tannotation PBI_ResultType = Text\n")
    for t, (csv, cols) in TABLES.items():
        wtext(d / "tables" / f"{t}.tmdl", tmdl_import_table(t, csv, cols))
    wtext(d / "tables" / "Date.tmdl", DATE_TABLE)
    wtext(d / "tables" / "_Measures.tmdl", tmdl_measures())
    rels = [("Sales", "ProductKey", "Product", "ProductKey"), ("Sales", "CustomerKey", "Customer", "CustomerKey"),
            ("Sales", "GeoKey", "Geography", "GeoKey"), ("Sales", "Order Date", "Date", "Date"),
            ("SearchBridge", "Search", "Search", "Search"),
            # bridge -> fact must filter both ways so a picked term filters the order lines
            ("SearchBridge", "Line ID", "Sales", "Line ID", "both")]
    txt = ""
    for ft, fc, tt, tc, *both in rels:
        txt += (f"relationship {uuid.uuid5(uuid.NAMESPACE_DNS, ft + fc + tt)}\n"
                + ("\tcrossFilteringBehavior: bothDirections\n" if both else "")
                + f"\tfromColumn: {q(ft)}.{q(fc)}\n\ttoColumn: {q(tt)}.{q(tc)}\n\n")
    wtext(d / "relationships.tmdl", txt)


# ======================================================================= REPORT (PBIR) helpers
def lit(v):
    return {"expr": {"Literal": {"Value": v}}}


def S(s): return lit(f"'{s}'")
def D(n): return lit(f"{n}D")
def B(b): return lit("true" if b else "false")
def C(hexcolor): return {"solid": {"color": S(hexcolor)}}
def CM(measure): return {"solid": {"color": {"expr": MEAS(measure)}}}


def COL(entity, prop): return {"Column": {"Expression": {"SourceRef": {"Entity": entity}}, "Property": prop}}
def MEAS(prop): return {"Measure": {"Expression": {"SourceRef": {"Entity": "_Measures"}}, "Property": prop}}


def P(field, display=None, active=None):
    kind = "Column" if "Column" in field else "Measure"
    ent = field[kind]["Expression"]["SourceRef"]["Entity"]
    prop = field[kind]["Property"]
    p = {"field": field, "queryRef": f"{ent}.{prop}", "nativeQueryRef": prop}
    if display:
        p["displayName"] = display
    if active is not None:
        p["active"] = active
    return p


def qref(field):
    kind = "Column" if "Column" in field else "Measure"
    return f'{field[kind]["Expression"]["SourceRef"]["Entity"]}.{field[kind]["Property"]}'


ALL = {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}


def props(**kw):
    return [{"properties": kw}]


CONTAINER = {
    "background": props(show=B(False)),
    "title": props(show=B(False)),
    "border": props(show=B(False)),
    "dropShadow": props(show=B(False)),
    "visualHeader": props(show=B(False)),
    "padding": props(top=D(0), bottom=D(0), left=D(0), right=D(0)),
}

_counter = [0]


def vname(tag):
    _counter[0] += 1
    return f"{tag}{_counter[0]:03d}"[:50]


def visual(vtype, x, y, w, h, query=None, objects=None, sort=None, filters=None, name=None, sync=None, z=None):
    name = name or vname(vtype)
    vis = {"visualType": vtype, "objects": objects or {}, "visualContainerObjects": CONTAINER,
           "drillFilterOtherVisuals": True}
    if query:
        vis["query"] = {"queryState": query}
        if sort:
            vis["query"]["sortDefinition"] = {"sort": sort, "isDefaultSort": False}
    if sync:
        vis["syncGroup"] = sync
    v = {"$schema": V_SCHEMA, "name": name,
         "position": {"x": x, "y": y, "z": z if z is not None else _counter[0] * 100, "height": h, "width": w,
                      "tabOrder": _counter[0] * 100},
         "visual": vis}
    if filters:
        v["filterConfig"] = {"filters": filters}
    return v


# ---------------------------------------------------------------- visual builders
def card(x, y, w, h, measure, label=None, size=20, color=TEXT, color_measure=None, font=FONT_SB, units=None, precision=None):
    labels = dict(color=CM(color_measure) if color_measure else C(color), fontSize=D(size), fontFamily=S(font))
    if units is not None:
        labels["labelDisplayUnits"] = D(units)
    if precision is not None:
        labels["labelPrecision"] = lit(f"{precision}L")
    objects = {"labels": props(**labels),
               "categoryLabels": props(show=B(bool(label)), color=C(MUTED), fontSize=D(9), fontFamily=S(FONT))}
    return visual("card", x, y, w, h, {"Values": {"projections": [P(MEAS(measure), label)]}}, objects)


def axis_common(show=True):
    return dict(show=B(show), labelColor=C(MUTED), fontSize=D(9), fontFamily=S(FONT), showAxisTitle=B(False))


def line_chart(x, y, w, h, cy, py, color):
    cat = COL("Date", "Month")
    objects = {
        "legend": props(show=B(False)),
        "categoryAxis": props(**axis_common(), gridlineShow=B(False)),
        "valueAxis": props(**axis_common(), gridlineShow=B(True), gridlineColor=C(LINE), gridlineStyle=S("dotted"),
                           labelDisplayUnits=D(0)),
        "dataPoint": [{"properties": {"fill": C(color)}, "selector": {"metadata": qref(MEAS(cy))}},
                      {"properties": {"fill": C(FAINT)}, "selector": {"metadata": qref(MEAS(py))}}],
        "lineStyles": [{"properties": {"strokeWidth": D(3), "lineChartType": S("smooth"), "showMarker": B(False)}},
                       {"properties": {"strokeWidth": D(3)}, "selector": {"metadata": qref(MEAS(cy))}},
                       {"properties": {"strokeWidth": D(2), "lineStyle": S("dashed")},
                        "selector": {"metadata": qref(MEAS(py))}}],
        "labels": props(show=B(False)),
    }
    q_ = {"Category": {"projections": [P(cat, active=True)]},
          "Y": {"projections": [P(MEAS(cy), "Actual"), P(MEAS(py), "Prior year")]}}
    return visual("lineChart", x, y, w, h, q_, objects, sort=[{"field": cat, "direction": "Ascending"}])


def bar_chart(x, y, w, h, cat, measure, color=None, color_measure=None, show_cat=True, units=0, precision=None,
              vtype="clusteredBarChart", sort_field=None, sort_dir="Ascending", label_fmt=None, padding=40):
    fill = {"properties": {"fill": CM(color_measure)}, "selector": ALL} if color_measure else \
        {"properties": {"fill": C(color)}}
    lab = dict(show=B(True), color=C(TEXT), fontSize=D(9), fontFamily=S(FONT), labelDisplayUnits=D(units))
    if precision is not None:
        lab["labelPrecision"] = lit(f"{precision}L")
    objects = {
        "legend": props(show=B(False)),
        "categoryAxis": props(**axis_common(show_cat), innerPadding=D(padding), axisType=S("Categorical"), maxMarginFactor=D(45)),
        "valueAxis": props(show=B(False), gridlineShow=B(False)),
        "dataPoint": [fill],
        "labels": props(**lab),
    }
    q_ = {"Category": {"projections": [P(cat, active=True)]}, "Y": {"projections": [P(MEAS(measure))]}}
    return visual(vtype, x, y, w, h, q_, objects,
                  sort=[{"field": sort_field or cat, "direction": sort_dir}])


def table(x, y, w, h, name_col, cols, sort_measure, sort_dir, topn_measure, topn_dir, name_width, delta_cols=(), n=10):
    values = [P(name_col)] + [P(MEAS(mm), disp) for mm, disp in cols]
    objects = {
        "columnHeaders": props(fontColor=C(MUTED), backColor=C(PANEL), fontSize=D(9), fontFamily=S(FONT_SB),
                               outline=S("None"), wordWrap=B(False)),
        "values": [{"properties": {"fontColorPrimary": C(TEXT), "backColorPrimary": C(PANEL),
                                   "fontColorSecondary": C(TEXT), "backColorSecondary": C(PANEL2),
                                   "fontSize": D(9), "fontFamily": S(FONT), "outline": S("None"),
                                   "wordWrap": B(False)}}]
                  + [{"properties": {"fontColor": CM(colm)}, "selector": {**ALL, "metadata": qref(MEAS(mm))}}
                     for mm, colm in delta_cols],
        "grid": props(gridHorizontal=B(True), gridHorizontalColor=C(LINE), gridHorizontalWeight=D(1),
                      gridVertical=B(False), outlineColor=C(PANEL), outlineWeight=D(0), rowPadding=D(1)),
        "total": props(totals=B(False)),
        "columnWidth": [{"properties": {"value": D(name_width)}, "selector": {"metadata": qref(name_col)}}],
    }
    ent = name_col["Column"]["Expression"]["SourceRef"]["Entity"]
    prop = name_col["Column"]["Property"]
    topn = {
        "name": vname("topn"), "field": name_col, "type": "TopN",
        "filter": {"Version": 2, "From": [
            {"Name": "subquery", "Expression": {"Subquery": {"Query": {
                "Version": 2,
                "From": [{"Name": "t", "Entity": ent, "Type": 0}, {"Name": "m", "Entity": "_Measures", "Type": 0}],
                "Select": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": prop}, "Name": "field"}],
                "OrderBy": [{"Direction": 2 if topn_dir == "top" else 1,
                             "Expression": {"Measure": {"Expression": {"SourceRef": {"Source": "m"}}, "Property": topn_measure}}}],
                "Top": n}}}, "Type": 2},
            {"Name": "t", "Entity": ent, "Type": 0}],
            "Where": [{"Condition": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": prop}}],
                "Table": {"SourceRef": {"Source": "subquery"}}}}}]}}
    return visual("tableEx", x, y, w, h, {"Values": {"projections": values}}, objects,
                  sort=[{"field": MEAS(sort_measure), "direction": sort_dir}], filters=[topn])


def year_slicer(x, y, w, h):
    yr = COL("Date", "Year")
    sel = {"filter": {"Version": 2, "From": [{"Name": "d", "Entity": "Date", "Type": 0}],
                      "Where": [{"Condition": {"In": {
                          "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": "Year"}}],
                          "Values": [[{"Literal": {"Value": "2014L"}}]]}}}]}}
    objects = {
        "data": props(mode=S("Dropdown")),
        "selection": props(singleSelect=B(True), strictSingleSelect=B(True), selectAllCheckboxEnabled=B(False)),
        "header": props(show=B(False)),
        "items": props(fontColor=C(TEXT), background=C(PANEL), textSize=D(11), fontFamily=S(FONT_SB),
                       outline=S("None")),
        "general": props(filter=sel, outlineColor=C(PANEL), outlineWeight=D(0)),
    }
    return visual("slicer", x, y, w, h, {"Values": {"projections": [P(yr, active=True)]}}, objects,
                  sync={"groupName": "Year", "fieldChanges": True, "filterChanges": True})


def navigator(x, y, w, h):
    objects = {
        "shape": props(tileShape=S("rectangleRounded"), roundEdge=D(8)),
        "fill": [{"properties": {"show": B(True), "fillColor": C(PANEL), "transparency": D(100)}, "selector": {"id": "default"}},
                 {"properties": {"fillColor": C("#222B45"), "transparency": D(0)}, "selector": {"id": "selected"}},
                 {"properties": {"fillColor": C("#1B2236"), "transparency": D(0)}, "selector": {"id": "hover"}}],
        "text": [{"properties": {"fontColor": C(MUTED), "fontSize": D(10), "fontFamily": S(FONT)}, "selector": {"id": "default"}},
                 {"properties": {"fontColor": C(TEXT), "fontFamily": S(FONT_SB)}, "selector": {"id": "selected"}},
                 {"properties": {"fontColor": C(TEXT)}, "selector": {"id": "hover"}}],
        "outline": props(show=B(False)),
        "glow": props(show=B(False)),
        "shadow": props(show=B(False)),
    }
    return visual("pageNavigator", x, y, w, h, None, objects)


PREC = {"Sales CY": dict(units=0, precision=2), "Profit CY": dict(units=0, precision=1),
        "Units CY": dict(units=1000, precision=1), "Orders CY": dict(units=1, precision=0)}

# ======================================================================= PAGE LAYOUTS
# Each page: panels drawn into the background image + visuals placed on the same grid.
G = 14  # gap


def search_box(x, y, w, h):
    """Dropdown slicer over the Search table with its search box on: typing lists matching terms as suggestions."""
    objects = {
        "data": props(mode=S("Dropdown")),
        "selection": props(singleSelect=B(False), selectAllCheckboxEnabled=B(False)),
        "header": props(show=B(False)),
        "items": props(fontColor=C(TEXT), background=C(PANEL), textSize=D(10), fontFamily=S(FONT), outline=S("None")),
        "general": props(selfFilterEnabled=B(True), outlineColor=C(PANEL), outlineWeight=D(0)),
    }
    return visual("slicer", x, y, w, h, {"Values": {"projections": [P(COL("Search", "Search"), active=True)]}}, objects,
                  sync={"groupName": "Search", "fieldChanges": True, "filterChanges": True})


def header_visuals():
    return [year_slicer(356, 24, 112, 28), search_box(574, 24, 278, 28), navigator(876, 22, 376, 32)]


def page_overview():
    panels, texts, vis = [], [], header_visuals()
    tiles = [("Total Sales", "Sales CY", "Sales Δ PY Label", "Sales Δ PY Color", CYAN),
             ("Total Profit", "Profit CY", "Profit Δ PY Label", "Profit Δ PY Color", VIOLET),
             ("Profit Margin", "Margin CY", "Margin Δ PY Label", "Margin Δ PY Color", VIOLET),
             ("Orders", "Orders CY", "Orders Δ PY Label", "Orders Δ PY Color", ORANGE),
             ("Return Rate", "Return Rate CY", "Return Rate Δ PY Label", "Return Rate Δ PY Color", RED)]
    tw = (1232 - 4 * G) / 5
    for i, (label, val, dl, dc, accent) in enumerate(tiles):
        x = 24 + i * (tw + G)
        panels.append(dict(x=x, y=72, w=tw, h=98, kpi=label, accent=accent))
        vis.append(card(x + 10, 98, tw - 20, 40, val, size=22, **PREC.get(val, {})))
        vis.append(card(x + 10, 140, tw - 20, 20, dl, size=10, color_measure=dc, font=FONT))
    # row 2
    panels.append(dict(x=24, y=184, w=760, h=256, title="Sales trend", sub="Monthly sales, selected year vs prior year",
                       legend=[("Actual", CYAN, False), ("Prior year", FAINT, True)]))
    vis.append(line_chart(32, 232, 744, 200, "Sales CY", "Sales PY", CYAN))
    panels.append(dict(x=798, y=184, w=458, h=256, title="Sales by market", sub="Selected year, colour = change vs PY"))
    vis.append(bar_chart(806, 232, 442, 200, COL("Geography", "Market"), "Sales CY", color_measure="Sales Δ PY Color",
                         units=0, precision=2, sort_field=MEAS("Sales CY"), sort_dir="Descending", padding=45))
    # row 3
    panels.append(dict(x=24, y=454, w=373, h=242, title="Annual sales", sub="All years, latest highlighted"))
    annual = bar_chart(32, 502, 357, 186, COL("Date", "Year"), "Sales", color_measure="Annual Bar Color",
                       units=0, precision=2, vtype="clusteredColumnChart", padding=35)
    vis.append(annual)
    panels.append(dict(x=411, y=454, w=373, h=242, title="Profit by category", sub="Selected year"))
    vis.append(bar_chart(419, 502, 357, 186, COL("Product", "Category"), "Profit CY", color_measure="Profit Color",
                         units=1000, precision=0, sort_field=MEAS("Profit CY"), sort_dir="Descending", padding=45))
    panels.append(dict(x=798, y=454, w=458, h=242, title="Orders by segment", sub="Share of orders, selected year"))
    donut = visual("donutChart", 806, 502, 442, 186,
                   {"Category": {"projections": [P(COL("Customer", "Segment"), active=True)]},
                    "Y": {"projections": [P(MEAS("Orders CY"), "Orders")]}},
                   {"legend": props(show=B(True), position=S("Right"), labelColor=C(TEXT), fontSize=D(10), fontFamily=S(FONT)),
                    "labels": props(show=B(True), labelStyle=S("Percent of total"), color=C(TEXT), fontSize=D(10)),
                    "slices": props(innerRadiusRatio=D(68)),
                    "dataPoint": props()})
    vis.append(donut)
    interactions = [{"source": vis[0]["name"], "target": annual["name"], "type": "NoFilter"}]
    return dict(name="overview", display="Overview", title="Overview", panels=panels, vis=vis, interactions=interactions)


def callouts(x, y, cy, py, dpct, dcolor, color):
    return [card(x, y, 96, 46, cy, "Actual", size=15, color=color, **PREC.get(cy, {})),
            card(x + 100, y, 96, 46, py, "Prior year", size=15, color=MUTED, **PREC.get(cy, {})),
            card(x + 200, y, 86, 46, dpct, "Δ vs PY", size=15, color_measure=dcolor)]


def page_sales():
    panels, vis = [], header_visuals()
    # left column: trends
    panels.append(dict(x=24, y=72, w=520, h=308, title="Sales trend", sub="Monthly, selected year vs prior year",
                       legend=[("Actual", CYAN, False), ("Prior year", FAINT, True)], legend_below=True))
    vis += callouts(250, 80, "Sales CY", "Sales PY", "Sales Δ PY %", "Sales Δ PY Color", CYAN)
    vis.append(line_chart(32, 136, 504, 236, "Sales CY", "Sales PY", CYAN))
    panels.append(dict(x=24, y=394, w=520, h=302, title="Units sold", sub="Monthly, selected year vs prior year",
                       legend=[("Actual", ORANGE, False), ("Prior year", FAINT, True)], legend_below=True))
    vis += callouts(250, 402, "Units CY", "Units PY", "Units Δ PY %", "Units Δ PY Color", ORANGE)
    vis.append(line_chart(32, 458, 504, 230, "Units CY", "Units PY", ORANGE))
    # middle column: actual + variance
    for (y, h, title, cat, meas, dmeas, dcol, color, units, prec) in [
        (72, 308, "Sales by category", COL("Product", "Category"), "Sales CY", "Sales Δ PY %", "Sales Δ PY Color", CYAN, 1000000, 2),
        (394, 302, "Units by market", COL("Geography", "Market"), "Units CY", "Units Δ PY %", "Units Δ PY Color", ORANGE, 1, 0)]:
        panels.append(dict(x=558, y=y, w=330, h=h, title=title, sub="Selected year", cols=[(566 + 96, "Actual"), (566 + 222, "Δ PY")]))
        vis.append(bar_chart(566, y + 70, 200, h - 78, cat, meas, color=color, units=units, precision=prec, padding=55))
        vis.append(bar_chart(770, y + 70, 110, h - 78, cat, dmeas, color_measure=dcol, show_cat=False, padding=55))
    # right column: top / bottom tables
    prod = COL("Product", "Product Name")
    panels.append(dict(x=902, y=72, w=354, h=308, title="Top 10 products", sub="By sales, selected year"))
    vis.append(table(910, 120, 338, 252, prod, [("Sales CY", "Sales"), ("Sales Δ PY %", "Δ PY"), ("Units CY", "Units")],
                     "Sales CY", "Descending", "Sales CY", "top", 160, delta_cols=[("Sales Δ PY %", "Sales Δ PY Color")]))
    panels.append(dict(x=902, y=394, w=354, h=302, title="Bottom 10 products", sub="Biggest losses, selected year"))
    vis.append(table(910, 442, 338, 246, prod, [("Profit CY", "Profit"), ("Sales CY", "Sales"), ("Margin CY", "Margin")],
                     "Profit CY", "Ascending", "Profit CY", "bottom", 160))
    return dict(name="sales", display="Sales", title="Sales", panels=panels, vis=vis, interactions=[])


def page_profit():
    panels, vis = [], header_visuals()
    panels.append(dict(x=24, y=72, w=300, h=624, title="Profit margin", sub="Selected year vs 20% scale, target = PY"))
    gauge = visual("gauge", 32, 118, 284, 210,
                   {"Y": {"projections": [P(MEAS("Margin CY"), "Margin")]},
                    "MaxValue": {"projections": [P(MEAS("Margin Gauge Max"))]},
                    "TargetValue": {"projections": [P(MEAS("Margin PY"), "Prior year")]}},
                   {"dataPoint": props(fill=C(VIOLET), target=C(CYAN)),
                    "calloutValue": props(color=C(TEXT), fontSize=D(24), fontFamily=S(FONT_SB), labelPrecision=lit("1L")),
                    "labels": props(color=C(MUTED), fontSize=D(9)),
                    "target": props(color=C(CYAN), fontSize=D(9))})
    vis.append(gauge)
    vis.append(card(32, 330, 284, 22, "Margin Δ PY Label", size=11, color_measure="Margin Δ PY Color", font=FONT))
    minis = [("Profit", "Profit CY", VIOLET), ("Avg order value", "AOV CY", CYAN), ("Avg discount", "Avg Discount CY", ORANGE),
             ("Return rate", "Return Rate CY", RED), ("Avg ship days", "Avg Ship Days CY", CYAN), ("Customers", "Customers CY", VIOLET)]
    mw = (300 - 32 - 10) / 2
    for i, (label, meas, accent) in enumerate(minis):
        x = 40 + (i % 2) * (mw + 10)
        y = 372 + (i // 2) * 104
        panels.append(dict(x=x, y=y, w=mw, h=94, mini=label, accent=accent))
        vis.append(card(x + 6, y + 34, mw - 12, 44, meas, size=18))
    panels.append(dict(x=338, y=72, w=540, h=384, title="Profit by country", sub="Selected year, violet = profit, red = loss"))
    vis.append(visual("filledMap", 346, 118, 524, 330,
                      {"Category": {"projections": [P(COL("Geography", "Country"), active=True)]},
                       "Tooltips": {"projections": [P(MEAS("Profit CY"), "Profit"), P(MEAS("Margin CY"), "Margin")]}},
                      {"mapStyles": props(mapTheme=S("canvasDark")),
                       "dataPoint": [{"properties": {"fill": {"solid": {"color": {"expr": {"FillRule": {
                           "Input": MEAS("Profit CY"),
                           "FillRule": {"linearGradient3": {
                               "min": {"color": {"Literal": {"Value": f"'{RED}'"}}},
                               "mid": {"color": {"Literal": {"Value": "'#2B2F4A'"}}, "value": {"Literal": {"Value": "0D"}}},
                               "max": {"color": {"Literal": {"Value": "'#8F82FF'"}}},
                               "nullColoringStrategy": {"strategy": {"Literal": {"Value": "'noColor'"}}}}}}}}}}},
                           "selector": ALL}],
                       "mapControls": props(autoZoom=B(True), zoomButtonsVisible=B(False)),
                       "legend": props(show=B(False))}))
    panels.append(dict(x=338, y=470, w=540, h=226, title="Profit by sub-category", sub="Selected year, red = loss"))
    vis.append(bar_chart(346, 516, 524, 172, COL("Product", "Sub-Category"), "Profit CY", color_measure="Profit Color",
                         units=1000, precision=0, vtype="clusteredColumnChart", sort_field=MEAS("Profit CY"),
                         sort_dir="Descending", padding=30))
    ctry = COL("Geography", "Country")
    panels.append(dict(x=892, y=72, w=364, h=308, title="Top 10 countries", sub="By profit, selected year"))
    vis.append(table(900, 120, 348, 252, ctry, [("Profit CY", "Profit"), ("Margin CY", "Margin"), ("Profit Δ PY %", "Δ PY")],
                     "Profit CY", "Descending", "Profit CY", "top", 130, delta_cols=[("Profit Δ PY %", "Profit Δ PY Color")]))
    panels.append(dict(x=892, y=394, w=364, h=302, title="Bottom 10 countries", sub="By profit, selected year"))
    vis.append(table(900, 442, 348, 246, ctry, [("Profit CY", "Profit"), ("Margin CY", "Margin"), ("Avg Discount CY", "Discount")],
                     "Profit CY", "Ascending", "Profit CY", "bottom", 130))
    return dict(name="profit", display="Profit", title="Profit", panels=panels, vis=vis, interactions=[])


def page_products():
    panels, vis = [], header_visuals()
    tiles = [("Products sold", "Products Sold CY", "Products Sold Δ PY Label", "Products Sold Δ PY Color", CYAN, {}),
             ("Avg selling price", "ASP CY", "ASP Δ PY Label", "ASP Δ PY Color", CYAN, dict(units=1, precision=2)),
             ("Avg discount", "Avg Discount CY", "Discount Label", None, ORANGE, {}),
             ("Loss-making products", "Loss-making Products CY", "Loss-making Label", None, RED, {}),
             ("Profit margin", "Margin CY", "Margin Δ PY Label", "Margin Δ PY Color", VIOLET, {})]
    tw = (1232 - 4 * G) / 5
    for i, (label, val, dl, dc, accent, prec) in enumerate(tiles):
        x = 24 + i * (tw + G)
        panels.append(dict(x=x, y=72, w=tw, h=98, kpi=label, accent=accent))
        vis.append(card(x + 10, 98, tw - 20, 40, val, size=22, **prec))
        vis.append(card(x + 10, 140, tw - 20, 20, dl, size=10, color_measure=dc, color=MUTED, font=FONT))

    sub = COL("Product", "Sub-Category")
    # combo: sales columns + margin line per sub-category
    panels.append(dict(x=24, y=184, w=760, h=256, title="Sales and margin by sub-category",
                       sub="Selected year, sorted by sales",
                       legend=[("Sales", CYAN, False), ("Margin %", ORANGE, False)]))
    vis.append(visual("lineClusteredColumnComboChart", 32, 232, 744, 200,
                      {"Category": {"projections": [P(sub, active=True)]},
                       "Y": {"projections": [P(MEAS("Sales CY"), "Sales")]},
                       "Y2": {"projections": [P(MEAS("Margin CY"), "Margin")]}},
                      {"legend": props(show=B(False)),
                       "categoryAxis": props(**axis_common(), innerPadding=D(30)),
                       "valueAxis": props(**axis_common(), gridlineShow=B(True), gridlineColor=C(LINE), gridlineStyle=S("dotted"),
                                          labelDisplayUnits=D(1000), secShow=B(True), secLabelColor=C(ORANGE),
                                          secFontSize=D(9)),
                       "dataPoint": [{"properties": {"fill": C(CYAN)}, "selector": {"metadata": qref(MEAS("Sales CY"))}},
                                     {"properties": {"fill": C(ORANGE)}, "selector": {"metadata": qref(MEAS("Margin CY"))}}],
                       "lineStyles": props(strokeWidth=D(3), showMarker=B(True), markerSize=D(4)),
                       "labels": props(show=B(False))},
                      sort=[{"field": MEAS("Sales CY"), "direction": "Descending"}]))

    panels.append(dict(x=798, y=184, w=458, h=256, title="Category mix", sub="Share of sales by category and sub-category"))
    vis.append(visual("treemap", 806, 232, 442, 200,
                      {"Group": {"projections": [P(COL("Product", "Category"), active=True)]},
                       "Details": {"projections": [P(sub, active=True)]},
                       "Values": {"projections": [P(MEAS("Sales CY"), "Sales")]}},
                      {"legend": props(show=B(False)),
                       "labels": props(show=B(True), color=C(BG0), fontSize=D(9), labelDisplayUnits=D(0), labelPrecision=lit("2L")),
                       "categoryLabels": props(show=B(True), color=C(BG0), fontSize=D(9))}))

    panels.append(dict(x=24, y=454, w=600, h=242, title="Discount vs margin",
                       sub="Each bubble is a sub-category: deeper discounts erode margin (size = sales)"))
    vis.append(visual("scatterChart", 32, 500, 584, 188,
                      {"Category": {"projections": [P(sub, active=True)]},
                       "X": {"projections": [P(MEAS("Avg Discount CY"), "Avg discount")]},
                       "Y": {"projections": [P(MEAS("Margin CY"), "Margin")]},
                       "Size": {"projections": [P(MEAS("Sales CY"), "Sales")]}},
                      {"legend": props(show=B(False)),
                       "categoryAxis": props(**axis_common(), gridlineShow=B(False)),
                       "valueAxis": props(**axis_common(), gridlineShow=B(True), gridlineColor=C(LINE), gridlineStyle=S("dotted")),
                       "dataPoint": [{"properties": {"fill": CM("Profit Color")}, "selector": ALL}],
                       "categoryLabels": props(show=B(True), color=C(MUTED), fontSize=D(8)),
                       "markers": props(transparency=D(20))}))

    prod = COL("Product", "Product Name")
    panels.append(dict(x=638, y=454, w=618, h=242, title="Top 8 products by profit", sub="Selected year"))
    vis.append(table(646, 500, 602, 188, prod,
                     [("Profit CY", "Profit"), ("Profit Δ PY %", "Δ PY"), ("Sales CY", "Sales"), ("Units CY", "Units"),
                      ("Margin CY", "Margin")],
                     "Profit CY", "Descending", "Profit CY", "top", 210, delta_cols=[("Profit Δ PY %", "Profit Δ PY Color")], n=8))
    return dict(name="products", display="Products", title="Products", panels=panels, vis=vis, interactions=[])


N_CUST = 8


def page_customers():
    panels, vis = [], header_visuals()
    tiles = [("Active customers", "Customers CY", "Customers Δ PY Label", "Customers Δ PY Color", CYAN, {}),
             ("New customers", "New Customers CY", "New Customers Label", None, ORANGE, {}),
             ("Retention rate", "Retention Display", "Retention Label", None, VIOLET, {}),
             ("Sales per customer", "Sales per Customer CY", "Sales per Customer Δ PY Label", "Sales per Customer Δ PY Color", CYAN,
              dict(units=1, precision=0)),
             ("Orders per customer", "Orders per Customer CY", "Orders per Customer Δ PY Label", "Orders per Customer Δ PY Color", ORANGE, {})]
    tw = (1232 - 4 * G) / 5
    for i, (label, val, dl, dc, accent, prec) in enumerate(tiles):
        x = 24 + i * (tw + G)
        panels.append(dict(x=x, y=72, w=tw, h=98, kpi=label, accent=accent))
        vis.append(card(x + 10, 98, tw - 20, 40, val, size=22, **prec))
        vis.append(card(x + 10, 140, tw - 20, 20, dl, size=10, color_measure=dc, color=MUTED, font=FONT))

    month = COL("Date", "Month")
    panels.append(dict(x=24, y=184, w=760, h=256, title="Active customers by month",
                       sub="Customers with at least one order that month, new vs returning",
                       legend=[("Returning", VIOLET, False), ("New", ORANGE, False)]))
    vis.append(visual("columnChart", 32, 232, 744, 200,
                      {"Category": {"projections": [P(month, active=True)]},
                       "Y": {"projections": [P(MEAS("Returning Customers CY"), "Returning"), P(MEAS("New Customers CY"), "New")]}},
                      {"legend": props(show=B(False)),
                       "categoryAxis": props(**axis_common(), innerPadding=D(35)),
                       "valueAxis": props(**axis_common(), gridlineShow=B(True), gridlineColor=C(LINE), gridlineStyle=S("dotted")),
                       "dataPoint": [{"properties": {"fill": C(VIOLET)}, "selector": {"metadata": qref(MEAS("Returning Customers CY"))}},
                                     {"properties": {"fill": C(ORANGE)}, "selector": {"metadata": qref(MEAS("New Customers CY"))}}],
                       "labels": props(show=B(False)),
                       "totals": props(show=B(True), fontColor=C(TEXT), fontSize=D(9))},
                      sort=[{"field": month, "direction": "Ascending"}]))

    seg = COL("Customer", "Segment")
    panels.append(dict(x=798, y=184, w=458, h=256, title="Sales per customer by segment", sub="Selected year",
                       cols=[(806 + 145, "Actual"), (806 + 370, "Δ PY")]))
    vis.append(bar_chart(806, 254, 290, 178, seg, "Sales per Customer CY", color=CYAN, units=1, precision=0, padding=50))
    vis.append(bar_chart(1100, 254, 148, 178, seg, "Sales per Customer Δ PY %", color_measure="Sales per Customer Δ PY Color",
                         show_cat=False, padding=50))

    cust = COL("Customer", "Customer Name")
    panels.append(dict(x=24, y=454, w=600, h=242, title="Customer value map",
                       sub="Each dot is a customer: sales vs profit, selected year (red = loss-making)"))
    vis.append(visual("scatterChart", 32, 500, 584, 188,
                      {"Category": {"projections": [P(cust, active=True)]},
                       "X": {"projections": [P(MEAS("Sales CY"), "Sales")]},
                       "Y": {"projections": [P(MEAS("Profit CY"), "Profit")]}},
                      {"legend": props(show=B(False)),
                       "categoryAxis": props(**axis_common(), gridlineShow=B(False), labelDisplayUnits=D(1000)),
                       "valueAxis": props(**axis_common(), gridlineShow=B(True), gridlineColor=C(LINE), gridlineStyle=S("dotted"),
                                          labelDisplayUnits=D(1000)),
                       "dataPoint": [{"properties": {"fill": CM("Profit Color")}, "selector": ALL}],
                       "bubbles": props(bubbleSize=D(-8)),
                       "markers": props(transparency=D(25))}))

    panels.append(dict(x=638, y=454, w=618, h=242, title="Top 8 customers", sub="By sales, selected year"))
    vis.append(table(646, 500, 602, 188, cust,
                     [("Sales CY", "Sales"), ("Sales Δ PY %", "Δ PY"), ("Orders CY", "Orders"), ("Profit CY", "Profit"),
                      ("Margin CY", "Margin")],
                     "Sales CY", "Descending", "Sales CY", "top", 170, delta_cols=[("Sales Δ PY %", "Sales Δ PY Color")], n=N_CUST))
    return dict(name="customers", display="Customers", title="Customers", panels=panels, vis=vis, interactions=[])


# ======================================================================= BACKGROUND DESIGN (HTML -> PNG)
CSS = f"""
*{{margin:0;padding:0;box-sizing:border-box}}
html,body{{width:{W}px;height:{H}px;overflow:hidden}}
body{{font-family:'Segoe UI',sans-serif;color:{TEXT};position:relative;
 background:
  radial-gradient(900px 620px at 104% 108%, rgba(132,24,44,.55), transparent 62%),
  radial-gradient(760px 520px at -6% -10%, rgba(52,70,112,.55), transparent 60%),
  linear-gradient(135deg,#1A2132 0%,#131827 48%,#1C1219 100%);}}
.noise{{position:absolute;inset:0;opacity:.05;mix-blend-mode:overlay}}
.eyebrow{{position:absolute;left:28px;top:16px;font-size:9.5px;letter-spacing:.22em;color:{MUTED};font-weight:600}}
.title{{position:absolute;left:26px;top:28px;font-size:24px;font-weight:300;letter-spacing:.01em}}
.title b{{font-weight:600}}
.title span{{color:{FAINT};margin:0 8px;font-weight:200}}
.pill{{position:absolute;background:rgba(20,26,40,.92);border:1px solid rgba(255,255,255,.07);border-radius:10px}}
.pill .lbl{{position:absolute;left:12px;top:8px;font-size:10px;letter-spacing:.14em;color:{MUTED};font-weight:600}}
.panel{{position:absolute;background:{PANEL};border:1px solid rgba(255,255,255,.06);border-radius:14px;
 box-shadow:0 14px 34px rgba(0,0,0,.38), inset 0 1px 0 rgba(255,255,255,.045)}}
.panel h3{{position:absolute;left:16px;top:12px;font-size:13px;font-weight:600}}
.panel p{{position:absolute;left:16px;top:30px;font-size:10px;color:{MUTED}}}
.legend{{position:absolute;right:16px;top:15px;}}
.legend.below{{right:auto;left:16px;top:50px;}}
.legend{{display:flex;gap:14px;font-size:10px;color:{MUTED}}}
.legend i{{display:inline-block;width:16px;height:0;border-top:3px solid;vertical-align:middle;margin-right:6px;border-radius:2px}}
.colhdr{{position:absolute;font-size:9.5px;color:{MUTED};font-weight:600;letter-spacing:.06em;transform:translateX(-50%)}}
.kpi .lbl{{position:absolute;left:0;right:0;top:12px;text-align:center;font-size:10px;letter-spacing:.16em;color:{MUTED};font-weight:600;text-transform:uppercase}}
.kpi .bar{{position:absolute;left:50%;transform:translateX(-50%);bottom:0;height:3px;width:44px;border-radius:3px 3px 0 0}}
.mini{{position:absolute;background:{PANEL2};border:1px solid rgba(255,255,255,.05);border-radius:10px}}
.mini .lbl{{position:absolute;left:0;right:0;top:12px;text-align:center;font-size:9.5px;letter-spacing:.12em;color:{MUTED};font-weight:600;text-transform:uppercase}}
.mini .bar{{position:absolute;left:12px;top:14px;width:6px;height:6px;border-radius:50%}}
.foot{{position:absolute;left:28px;bottom:6px;font-size:8.5px;color:{FAINT};letter-spacing:.04em}}
"""

NOISE = ('<svg class="noise" width="100%" height="100%"><filter id="n"><feTurbulence type="fractalNoise" '
         'baseFrequency=".85" numOctaves="3" stitchTiles="stitch"/></filter><rect width="100%" height="100%" filter="url(#n)"/></svg>')


def bg_html(page):
    h = [f"<!doctype html><html><head><meta charset='utf-8'><style>{CSS}</style></head><body>", NOISE,
         "<div class='eyebrow'>GLOBAL SUPERSTORE &nbsp;·&nbsp; SALES REPORT</div>",
         f"<div class='title'><b>{page['title']}</b><span>|</span>Performance</div>",
         "<div class='pill' style='left:318px;top:22px;width:156px;height:32px'><div class='lbl'>FY</div></div>",
         "<div class='pill' style='left:488px;top:22px;width:372px;height:32px'>"
         "<svg style='position:absolute;left:12px;top:8px' width='16' height='16' viewBox='0 0 24 24' fill='none' "
         f"stroke='{CYAN}' stroke-width='2.2' stroke-linecap='round'><circle cx='11' cy='11' r='7'/><path d='M20 20l-3.5-3.5'/></svg>"
         "<div class='lbl' style='left:34px'>SEARCH</div></div>",
         "<div class='pill' style='left:872px;top:20px;width:384px;height:36px'></div>"]
    # pull the title width in a bit so the FY pill never collides
    for p in page["panels"]:
        style = f"left:{p['x']}px;top:{p['y']}px;width:{p['w']}px;height:{p['h']}px"
        if "kpi" in p:
            h.append(f"<div class='panel kpi' style='{style}'><div class='lbl'>{p['kpi']}</div>"
                     f"<div class='bar' style='background:{p['accent']};box-shadow:0 0 14px {p['accent']}'></div></div>")
        elif "mini" in p:
            h.append(f"<div class='mini' style='{style}'><div class='lbl'>{p['mini']}</div>"
                     f"<div class='bar' style='background:{p['accent']};box-shadow:0 0 8px {p['accent']}'></div></div>")
        else:
            legend = ""
            if p.get("legend"):
                legend = f"<div class='legend{' below' if p.get('legend_below') else ''}'>" + "".join(
                    f"<span><i style='border-top:3px {'dashed' if dash else 'solid'} {c}'></i>{t}</span>"
                    for t, c, dash in p["legend"]) + "</div>"
            h.append(f"<div class='panel' style='{style}'><h3>{p['title']}</h3><p>{p['sub']}</p>{legend}</div>")
            for cx, t in p.get("cols", []):
                h.append(f"<div class='colhdr' style='left:{cx}px;top:{p['y'] + 52}px'>{t}</div>")
    h.append("<div class='foot'>Source: Global Superstore orders, 2011–2014 &nbsp;·&nbsp; 51,290 order lines "
             "&nbsp;·&nbsp; Δ PY = change vs prior year</div></body></html>")
    return "\n".join(h)


def render_png(html_path, png_path):
    profile = DESIGN / ".edge-profile"
    cmd = [EDGE, "--headless=new", "--disable-gpu", "--hide-scrollbars", "--force-device-scale-factor=2",
           f"--window-size={W},{H}", f"--user-data-dir={profile}", f"--screenshot={png_path}",
           html_path.as_uri()]
    subprocess.run(cmd, check=True, capture_output=True, timeout=120)


# ======================================================================= THEME
def theme():
    sc = lambda c: {"solid": {"color": c}}
    return {
        "name": "Superstore Dark",
        "dataColors": [CYAN, VIOLET, ORANGE, "#3DA5FF", "#B07CFF", "#FFD166", RED, "#2ED47A"],
        "foreground": TEXT, "foregroundNeutralSecondary": MUTED, "foregroundNeutralTertiary": FAINT,
        "background": PANEL, "backgroundLight": PANEL2, "backgroundNeutral": "#2A3247",
        "tableAccent": CYAN, "good": CYAN, "neutral": "#FFD166", "bad": RED,
        "maximum": "#7B6CFF", "center": "#4B3FFF", "minimum": "#211C55",
        "hyperlink": CYAN, "visitedHyperlink": VIOLET,
        "textClasses": {
            "callout": {"fontSize": 22, "fontFace": FONT_SB, "color": TEXT},
            "title": {"fontSize": 12, "fontFace": FONT_SB, "color": TEXT},
            "header": {"fontSize": 11, "fontFace": FONT_SB, "color": TEXT},
            "label": {"fontSize": 9, "fontFace": FONT, "color": MUTED},
        },
        "visualStyles": {
            "*": {"*": {
                "background": [{"show": False, "transparency": 100}],
                "border": [{"show": False}],
                "dropShadow": [{"show": False}],
                "visualHeader": [{"show": False}],
                "title": [{"show": False, "fontColor": sc(TEXT)}],
                "outspacePane": [{"backgroundColor": sc(PANEL), "foregroundColor": sc(TEXT), "transparency": 0,
                                  "border": True, "borderColor": sc(LINE), "titleSize": 12, "headerSize": 10,
                                  "searchTextSize": 10, "inputBoxColor": sc(PANEL2)}],
                "filterCard": [{"$id": "Applied", "transparency": 0, "backgroundColor": sc(PANEL2), "foregroundColor": sc(TEXT),
                                "border": True, "borderColor": sc(LINE), "inputBoxColor": sc(PANEL)},
                               {"$id": "Available", "transparency": 0, "backgroundColor": sc(PANEL), "foregroundColor": sc(TEXT),
                                "border": True, "borderColor": sc(LINE), "inputBoxColor": sc(PANEL2)}],
            }},
            "page": {"*": {"outspace": [{"color": sc(BG0)}], "background": [{"transparency": 0}]}},
            "tableEx": {"*": {"grid": [{"gridVertical": False, "gridHorizontalColor": sc(LINE), "outlineColor": sc(PANEL)}],
                              "columnHeaders": [{"fontColor": sc(MUTED), "backColor": sc(PANEL)}],
                              "values": [{"fontColorPrimary": sc(TEXT), "backColorPrimary": sc(PANEL),
                                          "fontColorSecondary": sc(TEXT), "backColorSecondary": sc(PANEL2)}]}},
            "slicer": {"*": {"items": [{"fontColor": sc(TEXT), "background": sc(PANEL)}],
                             "header": [{"fontColor": sc(TEXT)}]}},
            "tooltip": {"*": {}},
        },
    }


# ======================================================================= WRITE REPORT
def build_report(pages):
    defn = REPORT / "definition"
    shutil.rmtree(defn, ignore_errors=True)
    res = REPORT / "StaticResources" / "RegisteredResources"
    shutil.rmtree(res, ignore_errors=True)
    res.mkdir(parents=True, exist_ok=True)
    DESIGN.mkdir(exist_ok=True)

    theme_file = "SuperstoreDark.json"
    wjson(res / theme_file, theme())
    wjson(DESIGN / theme_file, theme())
    items = [{"name": theme_file, "path": theme_file, "type": "CustomTheme"}]

    for pg in pages:
        html = DESIGN / f"bg_{pg['name']}.html"
        wtext(html, bg_html(pg))
        png = res / f"bg_{pg['name']}.png"
        render_png(html, png)
        shutil.copy(png, DESIGN / png.name)
        items.append({"name": png.name, "path": png.name, "type": "Image"})

    wjson(REPORT / "definition.pbir", {"$schema": f"{SCHEMA}/item/report/definitionProperties/2.0.0/schema.json",
                                       "version": "4.0",
                                       "datasetReference": {"byPath": {"path": f"../{NAME}.SemanticModel"}}})
    wjson(defn / "version.json", {"$schema": f"{SCHEMA}/item/report/definition/versionMetadata/1.0.0/schema.json",
                                  "version": "2.0.0"})
    wjson(defn / "report.json", {
        "$schema": f"{SCHEMA}/item/report/definition/report/3.0.0/schema.json",
        "themeCollection": {"customTheme": {"name": theme_file, "type": "RegisteredResources",
                                            "reportVersionAtImport": {"visual": "2.4.0", "page": "2.0.0", "report": "3.0.0"}}},
        "objects": {"outspacePane": props(expanded=B(False), visible=B(True))},
        "resourcePackages": [{"name": "RegisteredResources", "type": "RegisteredResources", "items": items}],
        "settings": {"useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
                     "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True,
                     "useEnhancedTooltips": True, "useDefaultAggregateDisplayName": True},
    })
    wjson(defn / "pages" / "pages.json", {"$schema": f"{SCHEMA}/item/report/definition/pagesMetadata/1.0.0/schema.json",
                                          "pageOrder": [p["name"] for p in pages], "activePageName": pages[0]["name"]})
    for pg in pages:
        pdir = defn / "pages" / pg["name"]
        page = {"$schema": f"{SCHEMA}/item/report/definition/page/2.0.0/schema.json",
                "name": pg["name"], "displayName": pg["display"], "displayOption": "FitToPage",
                "height": H, "width": W,
                "objects": {
                    "background": props(image={"image": {
                        "name": S(f"bg_{pg['name']}.png"),
                        "url": {"expr": {"ResourcePackageItem": {"PackageName": "RegisteredResources", "PackageType": 1,
                                                                 "ItemName": f"bg_{pg['name']}.png"}}},
                        "scaling": S("Fit")}}, transparency=D(0)),
                    "outspace": props(color=C(BG0)),
                }}
        if pg["interactions"]:
            page["visualInteractions"] = pg["interactions"]
        wjson(pdir / "page.json", page)
        for v in pg["vis"]:
            wjson(pdir / "visuals" / v["name"] / "visual.json", v)

    wjson(ROOT / f"{NAME}.pbip", {"$schema": f"{SCHEMA}/pbip/pbipProperties/1.0.0/schema.json", "version": "1.0",
                                  "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
                                  "settings": {"enableAutoRecovery": True}})
    wtext(ROOT / ".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\ndesign/.edge-profile/\n")


if __name__ == "__main__":
    build_model()
    pages = [page_overview(), page_sales(), page_products(), page_profit(), page_customers()]
    build_report(pages)
    print(f"Built {NAME}: {len(MEASURES)} measures, " + ", ".join(f"{p['display']} ({len(p['vis'])} visuals)" for p in pages))
