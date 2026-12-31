-- Pearmund Cellars sales warehouse (PostgreSQL 14+).
CREATE SCHEMA IF NOT EXISTS winery;
SET search_path = winery;

CREATE TABLE IF NOT EXISTS dim_wine (
    wine_id          integer GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    wine_name        text NOT NULL UNIQUE,
    lead_time_class  smallint,
    lead_time_months smallint          -- class 1-4 = 12/18/24/36; NULL when unmapped or class 5
);

CREATE TABLE IF NOT EXISTS dim_month (
    month_start date PRIMARY KEY,
    year        smallint NOT NULL,
    month       smallint NOT NULL CHECK (month BETWEEN 1 AND 12),
    quarter     smallint NOT NULL,
    CHECK (month_start = make_date(year, month, 1))
);

-- One row per wine lot (a row of a yearly sheet) per month with a number in the cell.
-- Negative cases are kept: the winery uses them for returns and corrections.
CREATE TABLE IF NOT EXISTS fact_monthly_sales (
    source_year smallint NOT NULL,
    source_row  smallint NOT NULL,
    month_start date     NOT NULL REFERENCES dim_month,
    wine_id     integer  NOT NULL REFERENCES dim_wine,
    vintage     text,
    abc_code    text,
    cases       numeric(10,2) NOT NULL,
    PRIMARY KEY (source_year, source_row, month_start)
);
CREATE INDEX IF NOT EXISTS ix_sales_wine_month ON fact_monthly_sales (wine_id, month_start);

CREATE TABLE IF NOT EXISTS fact_lot_inventory (
    source_year     smallint NOT NULL,
    source_row      smallint NOT NULL,
    wine_id         integer  NOT NULL REFERENCES dim_wine,
    vintage         text,
    opening_cases   numeric(10,2),
    bottled_cases   numeric(10,2),
    sold_cases      numeric(10,2) NOT NULL,   -- sum of the loaded months
    reported_sold   numeric(10,2),            -- the sheet's own Totals cell
    remaining_cases numeric(10,2),            -- the sheet's own Remaining Inventory cell
    PRIMARY KEY (source_year, source_row)
);

CREATE TABLE IF NOT EXISTS fact_case_plan (
    winery  text     NOT NULL,
    vintage smallint NOT NULL,
    wine_id integer  NOT NULL REFERENCES dim_wine,
    source_name   text NOT NULL,
    planned_cases numeric(10,2) NOT NULL,
    PRIMARY KEY (winery, vintage, source_name)
);

CREATE TABLE IF NOT EXISTS etl_run (
    run_id       integer GENERATED ALWAYS AS IDENTITY PRIMARY KEY,
    finished_at  timestamptz NOT NULL DEFAULT now(),
    source_sha256 text NOT NULL,
    lots_loaded  integer NOT NULL,
    sales_rows   integer NOT NULL,
    issues       integer NOT NULL,
    seconds      numeric(8,3) NOT NULL
);

-- Problems found in the workbook. Rebuilt on every load; nothing is silently corrected.
CREATE TABLE IF NOT EXISTS data_quality_issue (
    source_year smallint NOT NULL,
    source_row  smallint,
    rule        text NOT NULL,
    detail      text NOT NULL
);
