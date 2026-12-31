-- Reporting views. Each can be used directly as a Tableau or Power BI data source.
SET search_path = winery;
DROP VIEW IF EXISTS v_stock_cover, v_yearly_kpis, v_seasonality, v_reconciliation, v_monthly_demand CASCADE;

CREATE VIEW v_monthly_demand AS
SELECT w.wine_name, w.lead_time_class, d.month_start, d.year, d.month, sum(s.cases) AS cases
FROM fact_monthly_sales s JOIN dim_wine w USING (wine_id) JOIN dim_month d USING (month_start)
GROUP BY w.wine_name, w.lead_time_class, d.month_start, d.year, d.month;

CREATE VIEW v_yearly_kpis AS
SELECT source_year AS year,
       count(*)                       AS lots,
       count(DISTINCT wine_id)        AS wines,
       sum(sold_cases)                AS cases_sold,
       sum(bottled_cases)             AS cases_bottled,
       sum(remaining_cases)           AS cases_remaining
FROM fact_lot_inventory GROUP BY source_year;

-- Average share of a full year's cases sold in each calendar month.
CREATE VIEW v_seasonality AS
WITH m AS (SELECT year, month, sum(cases) AS cases FROM v_monthly_demand GROUP BY year, month),
     y AS (SELECT year, sum(cases) AS total FROM m GROUP BY year HAVING count(*) = 12)
SELECT m.month, count(*) AS years, round(100 * avg(m.cases / y.total), 2) AS avg_pct_of_year
FROM m JOIN y USING (year) GROUP BY m.month;

-- Stock now, trailing 12-month demand, and whether stock lasts the wine's lead time.
CREATE VIEW v_stock_cover AS
WITH last_month AS (SELECT max(month_start) AS m FROM fact_monthly_sales),
     stock AS (SELECT wine_id, sum(remaining_cases) AS stock_cases FROM fact_lot_inventory
               WHERE source_year = (SELECT max(source_year) FROM fact_lot_inventory) GROUP BY wine_id),
     demand AS (SELECT wine_id, sum(cases) AS cases_12m FROM fact_monthly_sales, last_month
                WHERE month_start > last_month.m - interval '12 months' GROUP BY wine_id)
SELECT w.wine_name, w.lead_time_class, w.lead_time_months, s.stock_cases,
       coalesce(d.cases_12m, 0) AS cases_12m,
       round(12 * s.stock_cases / nullif(d.cases_12m, 0), 1) AS months_of_cover,
       CASE WHEN w.lead_time_months IS NULL OR coalesce(d.cases_12m, 0) <= 0 THEN 'NOT RATED'
            WHEN 12 * s.stock_cases / d.cases_12m < w.lead_time_months THEN 'SHORT'
            ELSE 'COVERED' END AS cover_status
FROM stock s JOIN dim_wine w USING (wine_id) LEFT JOIN demand d USING (wine_id);

-- Loaded months against the sheet's own Totals cell, lot by lot.
CREATE VIEW v_reconciliation AS
SELECT source_year AS year, sum(sold_cases) AS loaded_cases, sum(reported_sold) AS reported_cases,
       count(*) FILTER (WHERE abs(sold_cases - coalesce(reported_sold, 0)) > 0.01) AS lots_that_differ
FROM fact_lot_inventory GROUP BY source_year;
