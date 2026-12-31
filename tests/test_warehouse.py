"""Run against a real PostgreSQL: set DATABASE_URL, then `pytest tests/`."""
import os
import sys
from pathlib import Path

import openpyxl
import psycopg2
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT), str(ROOT / "warehouse")]
import load as loader  # noqa: E402

DSN = os.environ.get("DATABASE_URL")
needs_db = pytest.mark.skipif(not DSN, reason="DATABASE_URL is not set")


@pytest.fixture(scope="module")
def query():
    loader.load(DSN)
    conn = psycopg2.connect(DSN)
    conn.autocommit = True
    cur = conn.cursor()

    def run(sql):
        cur.execute(sql)
        return cur.fetchall()

    yield run
    conn.close()


@pytest.mark.parametrize("raw, clean", [
    ("Cab Franc Res", "Cabernet Franc Reserve"), ("Petit Verdot Rsv", "Petite Verdot Reserve"),
    ("9th Black Ops", "Black Ops"), ("Ameritage ***Orig bottling was 904 cases", "Ameritage"),
    ("2000 Brut", "Brut"), ("AMR", "Ameritage Reserve"),
])
def test_wine_names(raw, clean):
    assert loader.wine_name(raw) == clean


@needs_db
def test_loading_twice_gives_the_same_rows(query):
    count = "SELECT count(*), sum(cases) FROM winery.fact_monthly_sales"
    before = query(count)
    loader.load(DSN)
    assert query(count) == before


@needs_db
def test_every_year_matches_the_sheet_totals_except_one_known_lot(query):
    differ = query("SELECT year, lots_that_differ, reported_cases - loaded_cases "
                   "FROM winery.v_reconciliation WHERE lots_that_differ > 0")
    # 2010 row 37 has a typed total of 60 and no monthly cells.
    assert [(y, n, float(d)) for y, n, d in differ] == [(2010, 1, 60.0)]


@needs_db
def test_a_failed_load_keeps_the_previous_data(query, monkeypatch):
    before = query("SELECT count(*) FROM winery.fact_monthly_sales")
    real = loader.copy

    def broken(cur, table, cols, rows):
        if table == "fact_case_plan":
            raise RuntimeError("stop half way")
        real(cur, table, cols, rows)

    monkeypatch.setattr(loader, "copy", broken)
    with pytest.raises(RuntimeError):
        loader.load(DSN)
    assert query("SELECT count(*) FROM winery.fact_monthly_sales") == before


@needs_db
def test_matches_the_excel_pipeline(query):
    """Same wine, month by month, as the Data_Audit sheet written by data_extractor.py."""
    rows = list(openpyxl.load_workbook(ROOT / "winery_forecast_1.xlsx", data_only=True)["Data_Audit"].values)
    months = [(i, h.date()) for i, h in enumerate(rows[0]) if hasattr(h, "date")]
    db = {(w, m): float(c) for w, m, c in query("SELECT wine_name, month_start, cases FROM winery.v_monthly_demand")}
    wines = {r[0] for r in rows[1:]} & {w for w, _ in db}
    wrong = [(r[0], str(m), r[i], db.get((r[0], m), 0)) for r in rows[1:] if r[0] in wines
             for i, m in months if abs((r[i] or 0) - db.get((r[0], m), 0)) > 0.01]
    assert len(wines) >= 25
    assert not wrong, wrong[:10]
