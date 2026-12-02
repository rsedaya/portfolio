-- Case study 01: Production KPI and plan attainment
-- Robin Sedaya | SQLite | simulated data

-- ============ STEP 3: CLEANING ============
-- Step 3: build the clean table from the raw export. Every fix is a rule, so it can run again next month.
DROP TABLE IF EXISTS production;
CREATE TABLE production AS
WITH standardized AS (
  SELECT
    rowid AS raw_row,
    -- 1. dates: 20 rows came in as MM/DD/YYYY, convert to ISO YYYY-MM-DD
    CASE WHEN date LIKE '__/__/____'
         THEN substr(date, 7, 4) || '-' || substr(date, 1, 2) || '-' || substr(date, 4, 2)
         ELSE date END AS date,
    -- 2. line names typed 4 different ways, map on the line number
    CASE WHEN line LIKE '%1%' THEN 'Line 1 - Assembly'
         WHEN line LIKE '%2%' THEN 'Line 2 - Winding'
         WHEN line LIKE '%3%' THEN 'Line 3 - Molding'
         WHEN line LIKE '%4%' THEN 'Line 4 - Packing' END AS line,
    -- 3. shift labels with mixed case and trailing spaces
    CASE UPPER(TRIM(shift)) WHEN 'DAY' THEN 'Day' WHEN 'NIGHT' THEN 'Night' END AS shift,
    TRIM(product) AS product,
    planned_qty,
    -- 4. missing actual output: rebuild it from good + reject (both are counted at the line)
    COALESCE(actual_qty, good_qty + reject_qty) AS actual_qty,
    good_qty, reject_qty, downtime_min,
    dt_breakdown, dt_shortage, dt_changeover, dt_quality, dt_manpower
  FROM production_raw
  -- 5. Sunday maintenance entries with no plan are not production shifts
  WHERE planned_qty > 0
),
deduped AS (
  -- 6. shift reports entered twice: keep the first copy of each date + line + shift
  SELECT *, ROW_NUMBER() OVER (PARTITION BY date, line, shift ORDER BY raw_row) AS copy_no
  FROM standardized
)
SELECT date, strftime('%Y-%m', date) AS month, line, shift, product,
       planned_qty, actual_qty, good_qty, reject_qty, downtime_min,
       dt_breakdown, dt_shortage, dt_changeover, dt_quality, dt_manpower
FROM deduped
WHERE copy_no = 1
ORDER BY date, line, shift DESC;

-- ============ HEADLINE KPIS ============
-- Headline KPIs for the whole period (Jun-Nov 2026)
SELECT
  SUM(good_qty)                                                         AS good_units,
  ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1)                  AS plan_attainment_pct,
  ROUND(100.0 * SUM(good_qty)   / SUM(actual_qty), 2)                   AS yield_pct,
  ROUND(100.0 * SUM(downtime_min) / (COUNT(*) * 480), 1)                AS downtime_pct,
  ROUND(100.0 * AVG(actual_qty >= 0.95 * planned_qty), 1)              AS schedule_adherence_pct
FROM production;

-- ============ ATTAINMENT AND YIELD BY LINE AND MONTH ============
-- Plan attainment by line and month (the trend chart)
SELECT line, month,
       SUM(planned_qty) AS planned,
       SUM(actual_qty)  AS actual,
       ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1) AS attainment_pct,
       ROUND(100.0 * SUM(good_qty) / SUM(actual_qty), 2)    AS yield_pct
FROM production
GROUP BY line, month
ORDER BY line, month;

-- ============ DOWNTIME HOURS BY REASON ============
-- Where did the downtime go? Hours lost by reason code
SELECT 'Changeover' AS reason, ROUND(SUM(dt_changeover) / 60.0, 1) AS hours FROM production
UNION ALL SELECT 'Machine breakdown', ROUND(SUM(dt_breakdown) / 60.0, 1) FROM production
UNION ALL SELECT 'Material shortage', ROUND(SUM(dt_shortage) / 60.0, 1) FROM production
UNION ALL SELECT 'Quality hold',      ROUND(SUM(dt_quality) / 60.0, 1) FROM production
UNION ALL SELECT 'Manpower',          ROUND(SUM(dt_manpower) / 60.0, 1) FROM production
ORDER BY hours DESC;

-- ============ H1: JULY MATERIAL SHORTAGES ============
-- H1: was July's drop a material-shortage problem?
SELECT CASE WHEN month = '2026-07' THEN 'July' ELSE 'Other months' END AS period,
       COUNT(*) AS shifts,
       ROUND(AVG(dt_shortage), 1)  AS shortage_min_per_shift,
       ROUND(AVG(dt_breakdown), 1) AS breakdown_min_per_shift,
       ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1) AS attainment_pct
FROM production
GROUP BY period;

-- ============ H2: LINE 3 BEFORE VS AFTER OVERHAUL ============
-- H2: Line 3 before vs after the October mold overhaul
SELECT CASE WHEN month IN ('2026-08', '2026-09') THEN '1. Aug-Sep (before)'
            WHEN month IN ('2026-10', '2026-11') THEN '2. Oct-Nov (after)' END AS period,
       COUNT(*) AS shifts,
       ROUND(AVG(dt_breakdown), 1) AS breakdown_min_per_shift,
       ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1) AS attainment_pct
FROM production
WHERE line = 'Line 3 - Molding' AND month >= '2026-08'
GROUP BY period;

-- ============ H3 + H4: DAY VS NIGHT SHIFT ============
-- H3 and H4: day vs night shift output and quality
SELECT shift,
       COUNT(*) AS shifts,
       ROUND(100.0 * AVG(1.0 * actual_qty / planned_qty), 2) AS avg_attainment_pct,
       ROUND(100.0 * AVG(1.0 * good_qty / actual_qty), 2)    AS avg_yield_pct
FROM production
GROUP BY shift;

-- ============ H5: LINE 2 YIELD BEFORE VS AFTER ============
-- H5: Line 2 yield before vs after the September process change
SELECT CASE WHEN month < '2026-09' THEN '1. Jun-Aug (before)' ELSE '2. Sep-Nov (after)' END AS period,
       COUNT(*) AS shifts,
       ROUND(100.0 * SUM(good_qty) / SUM(actual_qty), 2) AS yield_pct,
       SUM(reject_qty) AS rejects
FROM production
WHERE line = 'Line 2 - Winding'
GROUP BY period;

-- ============ VALIDATION: RAW VS CLEAN ROWS ============
-- Validation: reconcile raw rows to clean rows
SELECT (SELECT COUNT(*) FROM production_raw)                         AS raw_rows,
       (SELECT COUNT(*) FROM production_raw WHERE planned_qty = 0)   AS no_plan_rows_removed,
       (SELECT COUNT(*) FROM production_raw) - (SELECT COUNT(*) FROM production_raw WHERE planned_qty = 0)
         - (SELECT COUNT(*) FROM production)                         AS duplicate_rows_removed,
       (SELECT COUNT(*) FROM production)                             AS clean_rows,
       (SELECT COUNT(*) FROM (SELECT 1 FROM production GROUP BY date, line, shift HAVING COUNT(*) > 1)) AS duplicate_keys_left;

-- ============ RAW DATA PROBLEMS (BEFORE CLEANING) ============
-- Peek at the messy raw export (look at the line and shift columns)
SELECT * FROM production_raw
WHERE line NOT LIKE 'Line _ - %' OR shift NOT IN ('Day', 'Night') OR actual_qty IS NULL OR date LIKE '%/%'
LIMIT 50;

