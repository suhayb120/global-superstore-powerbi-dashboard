"""Clean the raw Global Superstore workbook (ECOMM DATA.xlsx) into a star schema.

Usage: python -I prepare_data.py <path to ECOMM DATA.xlsx> <output folder>

Outputs (UTF-8 CSV):
  fact_sales.csv     one row per order line, keyed to the dimensions
  dim_product.csv    ProductKey, Product ID, Product Name, Category, Sub-Category
  dim_customer.csv   CustomerKey, Customer ID, Customer Name, Segment
  dim_geography.csv  GeoKey, City, State, Country, Market, Region, Manager
  data_quality.txt   what was found and fixed
"""
import csv
import datetime as dt
import re
import sys
import zipfile
from collections import Counter, OrderedDict
from pathlib import Path

SRC, OUT = Path(sys.argv[1]), Path(sys.argv[2])
OUT.mkdir(parents=True, exist_ok=True)
EXCEL_EPOCH = dt.date(1899, 12, 30)


def col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_sheets(path):
    z = zipfile.ZipFile(path)
    wb = z.read("xl/workbook.xml").decode("utf8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    relmap = dict(re.findall(r'<Relationship [^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
    relmap.update({b: a for a, b in re.findall(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in re.findall(r"<si>(.*?)</si>", z.read("xl/sharedStrings.xml").decode("utf8"), re.S):
            text = "".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))
            shared.append(unescape(text))
    sheets = {}
    for name, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wb):
        target = relmap[rid].lstrip("/")
        target = target if target.startswith("xl/") else "xl/" + target
        xml = z.read(target).decode("utf8")
        rows = []
        for row in re.findall(r"<row[ >].*?</row>", xml, re.S):
            cells = {}
            for attrs, body in re.findall(r"<c ([^>]*?)(?:/>|>(.*?)</c>)", row, re.S):
                ref = re.search(r'r="([A-Z]+\d+)"', attrs).group(1)
                ctype = re.search(r't="(\w+)"', attrs)
                ctype = ctype.group(1) if ctype else "n"
                v = re.search(r"<v>(.*?)</v>", body or "", re.S)
                if ctype == "inlineStr":
                    val = unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", body, re.S)))
                elif not v:
                    continue
                elif ctype == "s":
                    val = shared[int(v.group(1))]
                else:
                    val = unescape(v.group(1))
                cells[col_index(ref)] = val
            if cells:
                width = max(cells) + 1
                rows.append([cells.get(i, "") for i in range(width)])
        sheets[name] = rows
    return sheets


def unescape(s):
    return (s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
             .replace("&apos;", "'").replace("&amp;", "&"))


def to_table(rows):
    header = [h.strip() for h in rows[0]]
    return [dict(zip(header, r + [""] * (len(header) - len(r)))) for r in rows[1:]]


def xl_date(v):
    return (EXCEL_EPOCH + dt.timedelta(days=int(float(v)))).isoformat()


def num(v, default=0.0):
    try:
        return float(v)
    except ValueError:
        return default


def clean(s):
    return re.sub(r"\s+", " ", str(s)).strip()


log = []
sheets = read_sheets(SRC)
log.append(f"Sheets: {list(sheets)}")
orders = to_table(sheets["Orders"])
returns = to_table(sheets["Returns"])
people = [p for p in to_table(sheets["People"]) if clean(p.get("Person", ""))]
log.append(f"Orders rows read: {len(orders)} | Returns rows: {len(returns)} | People rows (non-blank): {len(people)}")

# --- returns: (Order ID, Market) pairs flagged Yes
returned = {(clean(r["Order ID"]), clean(r["Market"])) for r in returns if clean(r.get("Returned", "")).lower() == "yes"}
returned_ids = {k[0] for k in returned}

# --- managers by region
managers = OrderedDict()
for p in people:
    managers.setdefault(clean(p["Region"]), clean(p["Person"]))
log.append(f"Managers by region: {dict(managers)}")

# --- dedupe exact duplicate lines
seen, dupes, bad = set(), 0, 0
products, customers, geos = OrderedDict(), OrderedDict(), OrderedDict()
fact = []
term_kinds, line_terms = {}, []  # search: term -> kinds it appears as; (line, term) pairs
for o in orders:
    o = {k: clean(v) for k, v in o.items()}
    if not o.get("Order ID") or not o.get("Order Date"):
        bad += 1
        continue
    sig = tuple(v for k, v in o.items() if k != "ROW ID")
    if sig in seen:
        dupes += 1
        continue
    seen.add(sig)

    pk = (o["Product ID"], o["Product Name"])
    if pk not in products:
        products[pk] = dict(ProductKey=len(products) + 1, **{"Product ID": o["Product ID"], "Product Name": o["Product Name"],
                            "Category": o["Category"], "Sub-Category": o["Sub-Category"]})
    ck = (o["Customer ID"], o["Customer Name"], o["Segment"])
    if ck not in customers:
        customers[ck] = {"CustomerKey": len(customers) + 1, "Customer ID": o["Customer ID"],
                         "Customer Name": o["Customer Name"], "Segment": o["Segment"]}
    market = o["Market"]
    # the source splits Canada into its own 'Canada' market, everything else uses the 7 regional markets
    gk = (o["City"], o["State"], o["Country"], market, o["Region"])
    if gk not in geos:
        geos[gk] = {"GeoKey": len(geos) + 1, "City": o["City"], "State": o["State"], "Country": o["Country"],
                    "Market": market, "Region": o["Region"], "Manager": managers.get(o["Region"], "Unassigned")}

    order_date, ship_date = xl_date(o["Order Date"]), xl_date(o["Ship Date"])
    sales, qty, disc = num(o["Sales"]), int(num(o["Quantity"])), num(o["Discount"])
    line_id = len(fact) + 1
    for kind, term in (("Product", o["Product Name"]), ("Sub-category", o["Sub-Category"]), ("Category", o["Category"]),
                       ("Customer", o["Customer Name"]), ("Segment", o["Segment"]), ("City", o["City"]),
                       ("State", o["State"]), ("Country", o["Country"]), ("Market", market), ("Order", o["Order ID"])):
        if term:
            term_kinds.setdefault(term, set()).add(kind)
            line_terms.append((line_id, term))
    fact.append({
        "Line ID": line_id,
        "Order ID": o["Order ID"],
        "Order Date": order_date,
        "Ship Date": ship_date,
        "Ship Days": (dt.date.fromisoformat(ship_date) - dt.date.fromisoformat(order_date)).days,
        "Ship Mode": o["Ship Mode"],
        "Order Priority": o["Order Priority"],
        "ProductKey": products[pk]["ProductKey"],
        "CustomerKey": customers[ck]["CustomerKey"],
        "GeoKey": geos[gk]["GeoKey"],
        "Sales": round(sales, 4),
        "Quantity": qty,
        "Discount": round(disc, 4),
        "Gross Sales": round(sales / (1 - disc), 4) if disc < 1 else round(sales, 4),
        "Shipping Cost": round(num(o["Shipping Cost"]), 4),
        "Profit": round(num(o["Profit"]), 4),
        "Returned": 1 if (o["Order ID"], market) in returned or o["Order ID"] in returned_ids else 0,
    })

log.append(f"Removed exact duplicate lines: {dupes} | Dropped rows missing Order ID/Date: {bad}")
log.append(f"Fact rows written: {len(fact)}")
log.append(f"Products: {len(products)} (distinct Product ID: {len({k[0] for k in products})} - IDs reused across names, so ProductKey = ID+Name)")
log.append(f"Customers: {len(customers)} | Geographies: {len(geos)}")
dates = sorted(f["Order Date"] for f in fact)
log.append(f"Order dates: {dates[0]} -> {dates[-1]}")
log.append(f"Years: {dict(sorted(Counter(d[:4] for d in dates).items()))}")
neg_ship = sum(1 for f in fact if f["Ship Days"] < 0)
log.append(f"Lines shipped before ordered (data error): {neg_ship}")
log.append(f"Returned lines: {sum(f['Returned'] for f in fact)} across {len({f['Order ID'] for f in fact if f['Returned']})} orders")
log.append(f"Markets: {dict(Counter(g['Market'] for g in geos.values()))}")
log.append(f"Total sales: {sum(f['Sales'] for f in fact):,.2f} | Total profit: {sum(f['Profit'] for f in fact):,.2f}")


def write(name, rows):
    with open(OUT / name, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)


write("fact_sales.csv", fact)
write("dim_product.csv", list(products.values()))
write("dim_customer.csv", list(customers.values()))
write("dim_geography.csv", list(geos.values()))

# --- search: one row per searchable term, labelled with what it is ("Chairs · Sub-category"),
# plus a bridge from each order line to every term it matches
KIND_ORDER = ["Product", "Sub-category", "Category", "Customer", "Segment", "City", "State", "Country", "Market", "Order"]
labels = {t: f"{t} · {' / '.join(k for k in KIND_ORDER if k in kinds)}" for t, kinds in term_kinds.items()}
# suggestion order: broad terms first (category, sub-category, segment, market, country...), then A-Z within each kind
RANK = ["Category", "Sub-category", "Segment", "Market", "Country", "State", "City", "Customer", "Product", "Order"]
primary = {t: min(kinds, key=RANK.index) for t, kinds in term_kinds.items()}
ordered = sorted(term_kinds, key=lambda t: (RANK.index(primary[t]), t.lower()))
write("search_terms.csv", [{"Search": labels[t], "Term": t, "Kind": primary[t], "Sort": i + 1}
                           for i, t in enumerate(ordered)])
write("search_bridge.csv", [{"Line ID": lid, "Search": labels[t]} for lid, t in sorted(set(line_terms))])
log.append(f"Search terms: {len(term_kinds)} | Search bridge rows: {len(set(line_terms))}")
(OUT / "data_quality.txt").write_text("\n".join(log), encoding="utf-8")
(OUT / "data_quality.txt").write_text("\n".join(log), encoding="utf-8")
print("\n".join(log))
