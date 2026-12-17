-- Case study 02: Inventory and materials KPI
-- Robin Sedaya | SQLite | simulated data

-- ============ STEP 3: CLEANING ============
-- Step 3a: material master. Fix text costs and category spelling.
DROP TABLE IF EXISTS materials;
CREATE TABLE materials AS
SELECT UPPER(TRIM(material_code)) AS material_code,
       TRIM(description) AS description,
       CASE UPPER(TRIM(category))
         WHEN 'RAW MATERIAL' THEN 'Raw material'
         WHEN 'PACKAGING'    THEN 'Packaging'
         WHEN 'CONSUMABLES'  THEN 'Consumables'
         WHEN 'SPARE PARTS'  THEN 'Spare parts' END AS category,
       -- '₱1,850.00' stored as text -> 1850.0
       CAST(REPLACE(REPLACE(unit_cost, '₱', ''), ',', '') AS REAL) AS unit_cost,
       lead_time_days, on_hand_qty, on_order_qty
FROM materials_raw;

-- Step 3b: monthly consumption. Fix codes and months, drop duplicate
-- transactions, then net returns against issues.
DROP TABLE IF EXISTS consumption;
CREATE TABLE consumption AS
WITH fixed AS (
  SELECT txn_id,
         UPPER(TRIM(material_code)) AS material_code,
         CASE WHEN month LIKE '___-____'          -- 'Mar-2025' -> '2025-03'
              THEN substr(month, 5, 4) || '-' ||
                   printf('%02d', (instr('JanFebMarAprMayJunJulAugSepOctNovDec', substr(month, 1, 3)) + 2) / 3)
              ELSE month END AS month,
         qty,
         ROW_NUMBER() OVER (PARTITION BY txn_id ORDER BY rowid) AS copy_no
  FROM consumption_raw
)
SELECT material_code, month, SUM(qty) AS qty     -- RETURN rows are negative, so SUM = net use
FROM fixed
WHERE copy_no = 1
GROUP BY material_code, month
ORDER BY material_code, month;

-- ============ STEP 4: STOCK POLICY ============
-- Step 4: stock policy per material, as of month-end 2026-11
DROP TABLE IF EXISTS stock_status;
CREATE TABLE stock_status AS
WITH last3 AS (                       -- average daily use, last 3 months
  SELECT material_code, AVG(qty) / 30.0 AS daily_use
  FROM consumption WHERE month BETWEEN '2026-09' AND '2026-11'
  GROUP BY material_code),
last12 AS (                           -- 12-month volume and month-to-month variation
  SELECT material_code, SUM(qty) AS qty_12m,
         sqrt((SUM(qty * qty) - 1.0 * SUM(qty) * SUM(qty) / COUNT(*)) / (COUNT(*) - 1)) AS sd_month
  FROM consumption WHERE month BETWEEN '2025-12' AND '2026-11'
  GROUP BY material_code),
policy AS (
  SELECT m.*, l3.daily_use, l12.qty_12m,
         m.unit_cost * l12.qty_12m                              AS value_12m,
         l3.daily_use * m.lead_time_days                        AS lead_time_demand,
         1.65 * (l12.sd_month / sqrt(30)) * sqrt(m.lead_time_days) AS safety_stock   -- 95% service level
  FROM materials m JOIN last3 l3 USING (material_code) JOIN last12 l12 USING (material_code))
SELECT *,
       lead_time_demand + safety_stock                          AS reorder_point,
       lead_time_demand + safety_stock + 60 * daily_use         AS max_level,
       on_hand_qty / daily_use                                  AS days_of_supply,
       on_hand_qty * unit_cost                                  AS stock_value,
       CASE WHEN on_hand_qty + on_order_qty < lead_time_demand                      THEN 'Stockout risk'
            WHEN on_hand_qty + on_order_qty < lead_time_demand + safety_stock       THEN 'Reorder'
            WHEN on_hand_qty > lead_time_demand + safety_stock + 60 * daily_use     THEN 'Overstock'
            ELSE 'OK' END                                       AS status
FROM policy;

-- ============ HEADLINE INVENTORY KPIS ============
-- Headline inventory KPIs (as of 30 Nov 2026)
SELECT ROUND(SUM(stock_value))                               AS stock_value_php,
       ROUND(SUM(value_12m) / SUM(stock_value), 2)            AS inventory_turns,
       ROUND(SUM(stock_value) / (SUM(value_12m) / 365.0), 1)  AS days_of_supply,
       SUM(status = 'Stockout risk')                          AS items_stockout_risk,
       SUM(status = 'Reorder')                                AS items_to_reorder,
       SUM(status = 'Overstock')                              AS items_overstock
FROM stock_status;

-- ============ STOCK STATUS AND ORDER QUANTITIES ============
-- Stock status per material (as of 30 Nov 2026), worst first
SELECT material_code, description, category,
       ROUND(days_of_supply)  AS days_of_supply,
       lead_time_days,
       ROUND(reorder_point)   AS reorder_point,
       on_hand_qty, on_order_qty, status,
       CASE WHEN status IN ('Stockout risk', 'Reorder')
            THEN CAST(ceil(reorder_point + 30 * daily_use - on_hand_qty - on_order_qty) AS INTEGER) ELSE 0 END AS order_qty
FROM stock_status
ORDER BY CASE status WHEN 'Stockout risk' THEN 1 WHEN 'Reorder' THEN 2 WHEN 'Overstock' THEN 3 ELSE 4 END, days_of_supply;

-- ============ ABC CLASSIFICATION ============
-- ABC classification: A = first 80% of 12-month value, B = next 15%, C = last 5%
WITH ranked AS (
  SELECT material_code, description, value_12m,
         SUM(value_12m) OVER (ORDER BY value_12m DESC ROWS UNBOUNDED PRECEDING) - value_12m AS value_before,
         SUM(value_12m) OVER () AS total_value
  FROM stock_status)
SELECT material_code, description, ROUND(value_12m) AS value_12m_php,
       ROUND(100.0 * (value_before + value_12m) / total_value, 1) AS cumulative_pct,
       CASE WHEN value_before < 0.80 * total_value THEN 'A'
            WHEN value_before < 0.95 * total_value THEN 'B' ELSE 'C' END AS abc_class
FROM ranked
ORDER BY value_12m DESC;

-- ============ H1: FORECAST ACCURACY BY CATEGORY ============
-- Forecast accuracy of a 3-month moving average, last 6 months, by category
WITH f AS (
  SELECT c.material_code, c.month, c.qty,
         AVG(c.qty) OVER w AS forecast, COUNT(*) OVER w AS n_hist
  FROM consumption c
  WINDOW w AS (PARTITION BY c.material_code ORDER BY c.month ROWS BETWEEN 3 PRECEDING AND 1 PRECEDING))
SELECT m.category,
       ROUND(100 * (1 - SUM(ABS(f.qty - f.forecast) * m.unit_cost) / SUM(f.qty * m.unit_cost)), 1) AS forecast_accuracy_pct
FROM f JOIN materials m USING (material_code)
WHERE f.month BETWEEN '2026-06' AND '2026-11' AND f.n_hist = 3
GROUP BY m.category
ORDER BY forecast_accuracy_pct DESC;

-- ============ H3: CASH TIED UP IN OVERSTOCK ============
-- H3: cash tied up above the maximum stock level
SELECT material_code, description,
       ROUND(on_hand_qty - max_level)               AS excess_qty,
       ROUND((on_hand_qty - max_level) * unit_cost) AS excess_value_php,
       ROUND(days_of_supply)                        AS days_of_supply
FROM stock_status
WHERE status = 'Overstock'
ORDER BY excess_value_php DESC;

-- ============ H4: YEAR-OVER-YEAR GROWTH ============
-- H4: year-over-year growth per material (Jun-Nov 2026 vs Jun-Nov 2025)
SELECT material_code,
       SUM(CASE WHEN month BETWEEN '2025-06' AND '2025-11' THEN qty END) AS qty_2025,
       SUM(CASE WHEN month BETWEEN '2026-06' AND '2026-11' THEN qty END) AS qty_2026,
       ROUND(100.0 * SUM(CASE WHEN month BETWEEN '2026-06' AND '2026-11' THEN qty END)
                   / SUM(CASE WHEN month BETWEEN '2025-06' AND '2025-11' THEN qty END) - 100, 1) AS growth_pct
FROM consumption
GROUP BY material_code
ORDER BY growth_pct DESC;

-- ============ VALIDATION: RAW VS CLEAN ============
-- Validation: reconcile raw transactions to clean monthly rows
SELECT (SELECT COUNT(*) FROM consumption_raw)                          AS raw_rows,
       (SELECT COUNT(*) - COUNT(DISTINCT txn_id) FROM consumption_raw) AS duplicate_rows,
       (SELECT COUNT(*) FROM consumption_raw WHERE txn_type = 'RETURN') AS return_rows,
       (SELECT COUNT(*) FROM consumption)                              AS clean_rows,
       (SELECT COUNT(*) FROM consumption c LEFT JOIN materials m USING (material_code)
         WHERE m.material_code IS NULL)                                AS orphan_codes,
       (SELECT COUNT(*) FROM consumption WHERE qty < 0)                AS negative_months;

-- ============ RAW DATA PROBLEMS (BEFORE CLEANING) ============
-- Peek at the messy raw transactions
SELECT * FROM consumption_raw
WHERE material_code <> UPPER(TRIM(material_code)) OR month LIKE '___-____' OR txn_type = 'RETURN'
   OR txn_id IN (SELECT txn_id FROM consumption_raw GROUP BY txn_id HAVING COUNT(*) > 1)
LIMIT 60;

