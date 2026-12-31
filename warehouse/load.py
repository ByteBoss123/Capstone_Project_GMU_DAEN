"""Load the winery workbook into PostgreSQL. No Excel needed.

    export DATABASE_URL=postgresql://user:password@localhost:5432/winery
    python warehouse/load.py

The load is one transaction and can be repeated: it replaces the fact tables, so a second
run gives the same rows, and a failed run leaves the previous load untouched.
"""
import csv
import hashlib
import io
import os
import re
import sys
import time
from datetime import date
from pathlib import Path

import openpyxl
import psycopg2

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from wine_names import standardize_name_final  # noqa: E402

MONTHS = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
LEAD = {1: 12, 2: 18, 3: 24, 4: 36}
# Sheet "2011" is an unfinished early copy of sheet "2013" (same lots, January-April only, and it
# lists 2012-vintage wine on sale). Loading it would count those months twice. 2011 and 2012 are
# therefore missing from the source.
SKIP_SHEETS = {"2011"}
# Spellings found in older sheets that the shared rules do not cover.
ALIASES = {
    "mabec": "Malbec", "sparlking wine": "Sparkling", "sparlking wine - no tax": "Sparkling",
    "sparkling wine": "Sparkling", "vin de sol": "Vin de Sol (88 cs/pallet)",
    "petite verdot rsv": "Petite Verdot Reserve", "late harvet tannat": "Late Harvest Tannat",
    "lh tannat": "Late Harvest Tannat", "pv reserve": "Petite Verdot Reserve",
    "cabernet sauvingnon": "Cabernet Sauvignon", "sauvignon blanc": "Sauvignon Blanc",
}


def wine_name(raw):
    text = str(raw).replace("\xa0", " ").split("***")[0].strip()
    if "BLACK OPS" in text.upper():
        return "Black Ops"
    text = re.sub(r"\b(19|20)\d{2}\b", "", text).strip()
    name = standardize_name_final(text)
    return ALIASES.get(name.lower(), name)


def number(value):
    return float(value) if isinstance(value, (int, float)) and not isinstance(value, bool) else None


def text(value):
    value = "" if value is None else str(value).strip()
    return value or None


def columns(header):
    cells = [re.sub(r"\s+", " ", str(c)).strip().upper() if c is not None else "" for c in header]

    def first(test):
        return next((i for i, c in enumerate(cells) if test(c)), None)

    return {
        "wine": first(lambda c: c == "WINE"), "vintage": first(lambda c: c == "YEAR"),
        "abc": first(lambda c: c == "ABC #"), "opening": first(lambda c: "BOY INVENTORY" in c),
        "bottled": first(lambda c: "VINTAGE BOTTLING" in c), "total": first(lambda c: c == "TOTALS"),
        "remaining": first(lambda c: c in ("REMAINING INVENTORY", "INVEN TO DATE")),
        "months": {m: first(lambda c, k=k: c == k) for m, k in enumerate(MONTHS, 1)},
    }


def read_sheet(ws, year):
    """Return (lots, issues, total_row) for the Pearmund section of one yearly sheet."""
    lots, issues, total_row, col = [], [], None, None
    for row_no, row in enumerate(ws.iter_rows(values_only=True), 1):
        if col is None:
            found = columns(row)
            if found["wine"] is not None and found["months"][1] is not None:
                col = found
            continue

        def get(key):
            return row[col[key]] if col[key] is not None else None

        name, vintage = text(get("wine")), text(get("vintage"))
        months = {m: number(row[i]) for m, i in col["months"].items()}
        if "TOTAL" in (vintage or "").upper() or (name or "").upper().startswith("TOTAL"):
            total_row = {"months": months, "total": number(get("total"))}
            break  # everything below is Effingham, bulk wine or bond transfers
        if name is None or name == "0":
            continue
        sold = {m: v for m, v in months.items() if v is not None}
        reported = number(get("total"))
        lot = {"year": year, "row": row_no, "wine": wine_name(name), "vintage": vintage,
               "abc": text(get("abc")), "opening": number(get("opening")), "bottled": number(get("bottled")),
               "months": sold, "sold": round(sum(sold.values()), 2), "reported": reported,
               "remaining": number(get("remaining"))}
        if not sold and lot["opening"] is None and lot["bottled"] is None and not lot["remaining"]:
            continue  # a label, not a wine lot
        lots.append(lot)
        if abs(lot["sold"] - (reported or 0)) > 0.01:
            issues.append((year, row_no, "months_do_not_match_total",
                           f"{lot['wine']}: months add to {lot['sold']:g}, sheet says {reported}"))
        for m, v in sold.items():
            if v < 0:
                issues.append((year, row_no, "negative_month", f"{lot['wine']}: {v:g} in month {m}"))
        if lot["remaining"] is not None and lot["opening"] is not None:
            left = lot["opening"] + (lot["bottled"] or 0) - lot["sold"]
            if abs(left - lot["remaining"]) > 0.01:
                issues.append((year, row_no, "stock_does_not_balance",
                               f"{lot['wine']}: opening + bottled - sold = {left:g}, sheet says {lot['remaining']:g}"))
    if col is None:
        raise ValueError(f"No header row found on sheet {year}")
    if total_row is None:
        issues.append((year, None, "no_total_row", "Section has no TOTAL row to check against"))
    else:
        for m, want in total_row["months"].items():
            got = sum(l["months"].get(m, 0) for l in lots)
            if want is not None and abs(got - want) > 0.01:
                issues.append((year, None, "month_differs_from_total_row",
                               f"Month {m}: lots add to {got:g}, TOTAL row says {want:g}"))
    return lots, issues, total_row


def extract(workbook):
    wb = openpyxl.load_workbook(workbook, data_only=True, read_only=False)
    lots, issues, totals = [], [], {}
    for name in sorted(s for s in wb.sheetnames if re.fullmatch(r"\d{4}", s) and s not in SKIP_SHEETS):
        a, b, totals[int(name)] = read_sheet(wb[name], int(name))
        lots += a
        issues += b
    # The newest sheet carries zeros for months that have not happened yet. Drop trailing all-zero months.
    last = max(l["year"] for l in lots)
    live = max((m for l in lots if l["year"] == last for m, v in l["months"].items() if v), default=0)
    for lot in lots:
        if lot["year"] == last:
            lot["months"] = {m: v for m, v in lot["months"].items() if m <= live}
    return lots, issues, totals


def copy(cur, table, cols, rows):
    buf = io.StringIO()
    csv.writer(buf).writerows([["" if v is None else v for v in r] for r in rows])
    buf.seek(0)
    cur.copy_expert(f"COPY winery.{table} ({cols}) FROM STDIN WITH (FORMAT csv)", buf)


def load(dsn, folder=ROOT):
    started, folder = time.perf_counter(), Path(folder)
    workbook = folder / "winery_forecast_1.xlsx"
    lots, issues, _ = extract(workbook)
    classes = {wine_name(r[0]): int(r[1]) for r in
               openpyxl.load_workbook(folder / "class_mapping.xlsx").active.iter_rows(min_row=2, values_only=True)
               if r[0] and r[1]}
    plan = [(r[1], int(r[0]), wine_name(r[2]), r[2], r[3])
            for ws in openpyxl.load_workbook(folder / "case_planning.xlsx", data_only=True)
            for r in ws.iter_rows(min_row=2, values_only=True) if r[0] and r[2]]
    wines = sorted({l["wine"] for l in lots} | set(classes) | {p[2] for p in plan})
    months = sorted({date(l["year"], m, 1) for l in lots for m in l["months"]})

    conn = psycopg2.connect(dsn)
    try:
        with conn, conn.cursor() as cur:
            cur.execute((ROOT / "warehouse/schema.sql").read_text())
            cur.execute("TRUNCATE fact_monthly_sales, fact_lot_inventory, fact_case_plan, data_quality_issue, "
                        "dim_wine, dim_month RESTART IDENTITY")
            copy(cur, "dim_wine", "wine_name, lead_time_class, lead_time_months",
                 [(w, classes.get(w), LEAD.get(classes.get(w))) for w in wines])
            copy(cur, "dim_month", "month_start, year, month, quarter",
                 [(d, d.year, d.month, (d.month + 2) // 3) for d in months])
            cur.execute("SELECT wine_name, wine_id FROM dim_wine")
            ids = dict(cur.fetchall())
            sales = [(l["year"], l["row"], date(l["year"], m, 1), ids[l["wine"]], l["vintage"], l["abc"], v)
                     for l in lots for m, v in l["months"].items()]
            copy(cur, "fact_monthly_sales", "source_year, source_row, month_start, wine_id, vintage, abc_code, cases", sales)
            copy(cur, "fact_lot_inventory", "source_year, source_row, wine_id, vintage, opening_cases, bottled_cases, "
                 "sold_cases, reported_sold, remaining_cases",
                 [(l["year"], l["row"], ids[l["wine"]], l["vintage"], l["opening"], l["bottled"], l["sold"],
                   l["reported"], l["remaining"]) for l in lots])
            copy(cur, "fact_case_plan", "winery, vintage, wine_id, source_name, planned_cases",
                 [(w, v, ids[n], raw, c) for w, v, n, raw, c in plan])
            copy(cur, "data_quality_issue", "source_year, source_row, rule, detail", issues)
            cur.execute((ROOT / "warehouse/views.sql").read_text())
            stats = {"lots": len(lots), "sales_rows": len(sales), "wines": len(wines), "issues": len(issues),
                     "seconds": round(time.perf_counter() - started, 3)}
            cur.execute("INSERT INTO etl_run (source_sha256, lots_loaded, sales_rows, issues, seconds) "
                        "VALUES (%s, %s, %s, %s, %s)",
                        (hashlib.sha256(workbook.read_bytes()).hexdigest(), stats["lots"], stats["sales_rows"],
                         stats["issues"], stats["seconds"]))
    finally:
        conn.close()
    return stats


if __name__ == "__main__":
    if not os.environ.get("DATABASE_URL"):
        sys.exit("Set DATABASE_URL first, e.g. postgresql://user:password@localhost:5432/winery")
    print(load(os.environ["DATABASE_URL"]))
