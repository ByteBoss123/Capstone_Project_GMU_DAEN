# Winery Demand Forecasting and Bottling Planning

GMU Data Analytics Engineering (DAEN) capstone, built with industry partner Pearmund Cellars.

**The problem.** A winery has to decide how many cases of each wine to make long before it can sell them. Depending on the wine, the gap between crush and release is 12 to 36 months. Make too little and a wine sells out; make too much and stock sits in the cellar. This project turns the winery's monthly sales history into a per-wine production target and flags wines that will run short before the next vintage is ready.

## How it works

Three scripts run in order against the forecasting workbook while it is open in Excel (`run_all.py` runs all three).

| Step | Script | What it does |
|---|---|---|
| 1 | `data_extractor.py` | Reads the last three yearly sales sheets, standardizes wine names (abbreviations, vintages, aliases), drops non-wine rows (kegs, bulk, barrel, tank), maps each wine to a lead-time class from `class_mapping.xlsx`, and takes remaining inventory from the latest year. Months not yet complete in the current year are excluded. Writes the cleaned monthly series and a trailing 12-month average to `Data_Audit`. |
| 2 | `demand_predictor.py` | Forecasts 60 months of demand per wine with a seasonal SARIMA model, (1,1,0)(0,1,0,12). Spikes above mean + 2.5 SD are clipped before fitting, and any forecast month more than 50% away from the moving average is blended halfway back to it. The model falls back to the moving average if fitting fails. For each wine it computes demand burned during the class lead time, inventory left at release, the next 12 months of demand, the stockout month, and a case goal, under both the SARIMA and the moving-average forecast. Results go to `Class1_MRP` through `Class4_MRP`. |
| 3 | `crush.py` | Copies each wine's moving-average case goal into the `Crush_Calculator` sheet (whites and reds sections) and recalculates, so the sheet's tonnage formulas show how much fruit to crush. |

**Lead-time classes:** class 1 = 12 months, class 2 = 18, class 3 = 24, class 4 = 36.

**Status flag:** a wine is `URGENT` when the inventory projected at release (moving-average model) is below 15% of the following 12 months of demand; otherwise `STABLE`.

## PostgreSQL warehouse

`warehouse/load.py` reads the workbook directly (no Excel needed) and loads 16 yearly sheets, 2009 to 2026, into PostgreSQL. It was added in December 2026, after the capstone, and is not part of what was delivered to Pearmund Cellars.

| | |
|---|---|
| Loaded | 800 wine lots, 4,654 monthly sales values, 83 wine names, 36 planned bottlings |
| Tables | `dim_wine`, `dim_month`, `fact_monthly_sales`, `fact_lot_inventory`, `fact_case_plan`, plus `etl_run` and `data_quality_issue` |
| Views | `v_monthly_demand`, `v_yearly_kpis`, `v_seasonality`, `v_stock_cover`, `v_reconciliation`, ready to connect to Tableau or Power BI |
| Checked against the workbook | Lot totals match in 15 of 16 years. In 2010 one lot has a typed total of 60 cases and no monthly figures |
| Checked against the Excel pipeline | Every shared wine matches `Data_Audit` in every month |
| Data problems logged | 92, including 33 lots whose stock does not balance and 50 months where a sheet's TOTAL row leaves out some lots |

2011 and 2012 are missing: the sheet named `2011` is an unfinished copy of `2013`, so it is skipped to avoid counting those months twice.

```bash
docker compose up -d
pip install -r requirements.txt
export DATABASE_URL=postgresql://winery:winery@localhost:5432/winery
python warehouse/load.py
pytest tests/
```

The load is a single transaction and can be repeated safely.

## Files

| File | Contents |
|---|---|
| `winery_forecast_1.xlsx` | Main workbook: yearly sales sheets, `Data_Audit`, the four `ClassN_MRP` output sheets and `Crush_Calculator` |
| `class_mapping.xlsx` | Wine name → lead-time class |
| `case_planning.xlsx` | Case counts by vintage, winery and wine |
| `data_extractor.py`, `demand_predictor.py`, `crush.py` | Pipeline steps 1–3 |
| `run_all.py` | Runs the three steps in order |
| `wine_names.py` | Wine-name rules shared by the Excel scripts and the loader |
| `warehouse/` | PostgreSQL schema, views and loader |
| `tests/` | Warehouse tests, run on every push against PostgreSQL 16 |

## Running the Excel pipeline

Requires Windows with Excel, Python 3, and `pip install xlwings numpy statsmodels`.

1. Open `winery_forecast_1.xlsx` in Excel and keep it as the active workbook. `class_mapping.xlsx` must be in the same folder.
2. From that folder, run `py run_all.py`.

The scripts write to the active workbook through xlwings, so they do not run without Excel.

## Limitations

- There is no backtest in this repo, so forecast accuracy is not measured or claimed.
- The SARIMA model is fit per wine on at most 36 months of history; the clipping and blending rules are heuristics to keep it stable, not tuned values.
- The stockout month assumes a 30.44-day month starting from the run date.
