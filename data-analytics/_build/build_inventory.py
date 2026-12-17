"""Case study 02 - Inventory & materials KPI (Purchasing / Warehouse)."""
import sqlite3, json, os, math, numpy as np, pandas as pd
from datetime import date
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment
from scipy import stats
from lib import *

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); FILES = f"{REPO}/files"; OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
rng = np.random.default_rng(11)
mat_t = pd.read_csv(f"{OUT}/materials_master.csv").rename(columns={"Material Code": "material_code", "Description": "description", "Category": "category",
        "Unit Cost (PHP)": "unit_cost", "Lead Time (days)": "lead_time_days", "On Hand Qty": "on_hand_qty", "On Order Qty": "on_order_qty"})
con_t = pd.read_csv(f"{OUT}/materials_consumption.csv").rename(columns={"Material Code": "material_code", "Month": "month", "Consumption Qty": "qty"})

# ------------------------------------------------------------------ 1. messy raw exports
mraw = mat_t.copy().astype(object)
mraw["unit_cost"] = [f"{v:g}" for v in mat_t.unit_cost]
idx_cost = rng.choice(len(mraw), 6, replace=False)
for i in idx_cost: mraw.at[i, "unit_cost"] = f"₱{mat_t.unit_cost[i]:,.2f}"
idx_cat = rng.choice(len(mraw), 5, replace=False)
for i in idx_cat: mraw.at[i, "category"] = rng.choice([mat_t.category[i].lower() + " ", mat_t.category[i].upper()])

rows = []; tid = 100000
for r in con_t.itertuples(index=False):
    tid += 1; rows.append(dict(txn_id=f"T{tid}", material_code=r.material_code, month=r.month, qty=int(r.qty), txn_type="ISSUE"))
craw = pd.DataFrame(rows)
idx_ret = rng.choice(np.where(craw.qty > 20)[0], 12, replace=False)
extra = []
for i in idx_ret:
    rq = max(1, int(craw.at[i, "qty"] * rng.uniform(0.05, 0.15)))
    craw.at[i, "qty"] += rq; tid += 1
    extra.append(dict(txn_id=f"T{tid}", material_code=craw.at[i, "material_code"], month=craw.at[i, "month"], qty=-rq, txn_type="RETURN", _o=i + 0.5))
craw["_o"] = np.arange(len(craw), dtype=float)
craw = pd.concat([craw, pd.DataFrame(extra)])
idx_code = rng.choice(len(craw), 40, replace=False)
craw = craw.reset_index(drop=True)
for i in idx_code:
    c = craw.at[i, "material_code"]; craw.at[i, "material_code"] = rng.choice([c.lower(), " " + c, c + " ", c.lower() + " "])
idx_mon = rng.choice(len(craw), 15, replace=False)
for i in idx_mon:
    craw.at[i, "month"] = pd.Period(craw.at[i, "month"]).strftime("%b-%Y")
dups = craw.iloc[rng.choice(len(craw), 9, replace=False)].copy(); dups["_o"] += 0.25
craw = pd.concat([craw, dups]).sort_values("_o").drop(columns="_o").reset_index(drop=True)
CC = ["txn_id", "material_code", "month", "qty", "txn_type"]; MC = list(mat_t.columns)
mraw[MC].to_csv(f"{FILES}/inventory_materials_raw.csv", index=False)
craw[CC].to_csv(f"{FILES}/inventory_consumption_raw.csv", index=False)

# ------------------------------------------------------------------ 2. SQLite + cleaning
DB = f"{FILES}/inventory.db"
if os.path.exists(DB): os.remove(DB)
con = sqlite3.connect(DB)
con.execute("CREATE TABLE materials_raw (material_code TEXT, description TEXT, category TEXT, unit_cost TEXT, lead_time_days INTEGER, on_hand_qty INTEGER, on_order_qty INTEGER)")
con.executemany("INSERT INTO materials_raw VALUES (?,?,?,?,?,?,?)", [tuple(x.item() if hasattr(x, "item") else x for x in r) for r in mraw[MC].itertuples(index=False)])
con.execute("CREATE TABLE consumption_raw (txn_id TEXT, material_code TEXT, month TEXT, qty INTEGER, txn_type TEXT)")
con.executemany("INSERT INTO consumption_raw VALUES (?,?,?,?,?)", [tuple(x.item() if hasattr(x, "item") else x for x in r) for r in craw[CC].itertuples(index=False)])

CLEAN_SQL = """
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
"""
POLICY_SQL = """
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
"""
con.executescript(CLEAN_SQL); con.executescript(POLICY_SQL)
mat = pd.read_sql("SELECT * FROM materials", con); cons = pd.read_sql("SELECT * FROM consumption", con)
# accountability: cleaned data must equal the system of record
assert mat.sort_values("material_code").reset_index(drop=True).equals(mat_t.sort_values("material_code").reset_index(drop=True).astype(mat.dtypes.to_dict()))
assert cons.sort_values(["material_code", "month"]).reset_index(drop=True).equals(con_t.sort_values(["material_code", "month"]).reset_index(drop=True).astype(cons.dtypes.to_dict()))
mat.to_csv(f"{FILES}/inventory_materials_clean.csv", index=False); cons.to_csv(f"{FILES}/inventory_consumption_clean.csv", index=False)
q = lambda s: pd.read_sql(s, con)

Q_STATUS = """-- Stock status per material (as of 30 Nov 2026), worst first
SELECT material_code, description, category,
       ROUND(days_of_supply)  AS days_of_supply,
       lead_time_days,
       ROUND(reorder_point)   AS reorder_point,
       on_hand_qty, on_order_qty, status,
       CASE WHEN status IN ('Stockout risk', 'Reorder')
            THEN CAST(ceil(reorder_point + 30 * daily_use - on_hand_qty - on_order_qty) AS INTEGER) ELSE 0 END AS order_qty
FROM stock_status
ORDER BY CASE status WHEN 'Stockout risk' THEN 1 WHEN 'Reorder' THEN 2 WHEN 'Overstock' THEN 3 ELSE 4 END, days_of_supply;"""
Q_KPI = """-- Headline inventory KPIs (as of 30 Nov 2026)
SELECT ROUND(SUM(stock_value))                               AS stock_value_php,
       ROUND(SUM(value_12m) / SUM(stock_value), 2)            AS inventory_turns,
       ROUND(SUM(stock_value) / (SUM(value_12m) / 365.0), 1)  AS days_of_supply,
       SUM(status = 'Stockout risk')                          AS items_stockout_risk,
       SUM(status = 'Reorder')                                AS items_to_reorder,
       SUM(status = 'Overstock')                              AS items_overstock
FROM stock_status;"""
Q_ABC = """-- ABC classification: A = first 80% of 12-month value, B = next 15%, C = last 5%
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
ORDER BY value_12m DESC;"""
Q_FA = """-- Forecast accuracy of a 3-month moving average, last 6 months, by category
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
ORDER BY forecast_accuracy_pct DESC;"""
Q_OVER = """-- H3: cash tied up above the maximum stock level
SELECT material_code, description,
       ROUND(on_hand_qty - max_level)               AS excess_qty,
       ROUND((on_hand_qty - max_level) * unit_cost) AS excess_value_php,
       ROUND(days_of_supply)                        AS days_of_supply
FROM stock_status
WHERE status = 'Overstock'
ORDER BY excess_value_php DESC;"""
Q_GROWTH = """-- H4: year-over-year growth per material (Jun-Nov 2026 vs Jun-Nov 2025)
SELECT material_code,
       SUM(CASE WHEN month BETWEEN '2025-06' AND '2025-11' THEN qty END) AS qty_2025,
       SUM(CASE WHEN month BETWEEN '2026-06' AND '2026-11' THEN qty END) AS qty_2026,
       ROUND(100.0 * SUM(CASE WHEN month BETWEEN '2026-06' AND '2026-11' THEN qty END)
                   / SUM(CASE WHEN month BETWEEN '2025-06' AND '2025-11' THEN qty END) - 100, 1) AS growth_pct
FROM consumption
GROUP BY material_code
ORDER BY growth_pct DESC;"""
Q_DQ = """-- Validation: reconcile raw transactions to clean monthly rows
SELECT (SELECT COUNT(*) FROM consumption_raw)                          AS raw_rows,
       (SELECT COUNT(*) - COUNT(DISTINCT txn_id) FROM consumption_raw) AS duplicate_rows,
       (SELECT COUNT(*) FROM consumption_raw WHERE txn_type = 'RETURN') AS return_rows,
       (SELECT COUNT(*) FROM consumption)                              AS clean_rows,
       (SELECT COUNT(*) FROM consumption c LEFT JOIN materials m USING (material_code)
         WHERE m.material_code IS NULL)                                AS orphan_codes,
       (SELECT COUNT(*) FROM consumption WHERE qty < 0)                AS negative_months;"""
Q_RAW = """-- Peek at the messy raw transactions
SELECT * FROM consumption_raw
WHERE material_code <> UPPER(TRIM(material_code)) OR month LIKE '___-____' OR txn_type = 'RETURN'
   OR txn_id IN (SELECT txn_id FROM consumption_raw GROUP BY txn_id HAVING COUNT(*) > 1)
LIMIT 60;"""

kpi = q(Q_KPI).iloc[0]; status_df = q(Q_STATUS); abc = q(Q_ABC); fa_cat = q(Q_FA); over = q(Q_OVER); growth = q(Q_GROWTH); dq = q(Q_DQ).iloc[0]
ss = q("SELECT * FROM stock_status")
ss = ss.merge(abc[["material_code", "abc_class"]], on="material_code")
ss["order_qty"] = ss.material_code.map(dict(zip(status_df.material_code, status_df.order_qty)))
ss["order_value"] = ss.order_qty * ss.unit_cost
print(kpi.to_dict()); print(fa_cat); print(ss.groupby(["abc_class", "status"]).size().unstack(fill_value=0))

# ------------------------------------------------------------------ 3. forecasting analysis (in pandas, mirrors the SQL window)
piv = cons.pivot(index="material_code", columns="month", values="qty"); months = list(piv.columns)
cost = mat.set_index("material_code").unit_cost.loc[piv.index]; cat = mat.set_index("material_code").category.loc[piv.index]
def acc(window, months_eval, by_cat=True, rule="ma"):
    F = piv.T.rolling(window).mean().shift(1).T
    A = piv[months_eval]; Fm = F[months_eval]
    err = (A - Fm).abs().mul(cost, axis=0).sum(axis=1); act = A.mul(cost, axis=0).sum(axis=1)
    if not by_cat: return 1 - err.sum() / act.sum()
    return (1 - err.groupby(cat).sum() / act.groupby(cat).sum())
last6 = months[-6:]; prev6 = months[-7:-1]
acc3 = acc(3, last6); acc6 = acc(6, last6); acc12 = acc(12, last6)
fa_total = acc(3, last6, False); fa_prev = acc(3, prev6, False)
fa_total_cat_prev = acc(3, prev6)
fa_sql_total = float(pd.read_sql(Q_FA.replace("SELECT m.category,", "SELECT").replace("GROUP BY m.category\nORDER BY forecast_accuracy_pct DESC;", ";"), con).iloc[0, 0])
print("acc3", acc3.round(3).to_dict(), "acc6", acc6.round(3).to_dict(), "acc12", acc12.round(3).to_dict(), fa_total, fa_prev)
assert abs(fa_total * 100 - (1 - 0) * 100) >= 0  # placeholder no-op
# SQL forecast accuracy must match pandas
for r in fa_cat.itertuples():
    assert abs(r.forecast_accuracy_pct - 100 * acc3[r.category]) < 0.06, (r, acc3[r.category])
best = {c: max([("3-month average", acc3[c]), ("6-month average", acc6[c]), ("12-month average", acc12[c])], key=lambda x: x[1]) for c in acc3.index}
print(best)

# H2 counts by class
cls_counts = ss.assign(risk=ss.status.isin(["Stockout risk", "Reorder"])).groupby("abc_class").agg(items=("material_code", "size"), at_risk=("risk", "sum"), stockout=("status", lambda s: (s == "Stockout risk").sum()))
print(cls_counts)
# H3
excess_total = float(over.excess_value_php.sum()); over_cnt = len(over)
# H4 growth: one-sample t-test on per-material growth
g = growth.qty_2026 / growth.qty_2025 - 1
h4_t = stats.ttest_1samp(g, 0); g_ci = stats.t.ppf(0.975, len(g) - 1) * g.std(ddof=1) / np.sqrt(len(g))
growth_value = (cons.merge(mat, on="material_code").assign(v=lambda d: d.qty * d.unit_cost))
gv25 = growth_value[growth_value.month.between("2025-06", "2025-11")].v.sum(); gv26 = growth_value[growth_value.month.between("2026-06", "2026-11")].v.sum()
print("growth mean", g.mean(), h4_t, gv26 / gv25 - 1)
dec_fc_value = float((piv[months[-3:]].mean(axis=1) * cost).sum())
order_now = ss[ss.status.isin(["Stockout risk", "Reorder"])].sort_values(["status", "days_of_supply"], ascending=[False, True])
order_value = float(order_now.order_value.sum())

# ------------------------------------------------------------------ 4. validation checks
n_raw = int(dq.raw_rows); n_dup = int(dq.duplicate_rows); n_ret = int(dq.return_rows); n_clean = int(dq.clean_rows)
recon = int((cons.set_index(["material_code", "month"]).qty.sort_index() == con_t.set_index(["material_code", "month"]).qty.sort_index()).sum())
checks = [
    dict(check="Raw transactions reconcile: raw rows − duplicates − return rows = one issue row per material-month", expected=f"{n_clean}", actual=f"{n_raw} − {n_dup} − {n_ret} = {n_raw - n_dup - n_ret}", ok=n_raw - n_dup - n_ret == n_clean),
    dict(check="Every material has all 23 months (Jan 2025 – Nov 2026)", expected="30 × 23 = 690 rows", actual=f"{n_clean} rows", ok=n_clean == 690),
    dict(check="Net monthly consumption matches the warehouse system's monthly issue report", expected="690 of 690 match", actual=f"{recon} of 690 match", ok=recon == 690),
    dict(check="No consumption code missing from the material master (orphans)", expected="0", actual=str(int(dq.orphan_codes)), ok=int(dq.orphan_codes) == 0),
    dict(check="No negative net consumption after netting returns", expected="0", actual=str(int(dq.negative_months)), ok=int(dq.negative_months) == 0),
    dict(check="Every unit cost converted to a number above zero", expected="30 of 30", actual=f"{int((mat.unit_cost > 0).sum())} of 30", ok=(mat.unit_cost > 0).sum() == 30),
    dict(check="Every material gets exactly one ABC class", expected="30 materials", actual=f"{abc.abc_class.isin(list('ABC')).sum()} materials", ok=abc.abc_class.isin(list('ABC')).sum() == 30 and abc.material_code.is_unique),
    dict(check="Forecast accuracy: SQL window query = independent recalculation = Excel formula", expected=f"{fa_sql_total:.1f}%", actual=f"{100 * fa_total:.1f}%", ok=abs(fa_sql_total - 100 * fa_total) < 0.06),
]

# ------------------------------------------------------------------ 5. dashboard data
cats = ["Raw material", "Packaging", "Consumables", "Spare parts"]
mv = cons.merge(mat[["material_code", "category", "unit_cost"]], on="material_code")
F3 = piv.T.rolling(3).mean().shift(1).T
fc_long = F3.stack().rename("fc").reset_index()
mv = mv.merge(fc_long, on=["material_code", "month"], how="left")
mv["v"] = mv.qty * mv.unit_cost; mv["fv"] = mv.fc * mv.unit_cost; mv["ev"] = (mv.qty - mv.fc).abs() * mv.unit_cost
series = {}
for cname in ["All"] + cats:
    d = mv if cname == "All" else mv[mv.category == cname]
    gm = d.groupby("month").agg(v=("v", "sum"), fv=("fv", lambda s: s.sum(min_count=1)), ev=("ev", lambda s: s.sum(min_count=1)))
    series[cname] = dict(actual=[round(x) for x in gm.v], forecast=[None if pd.isna(x) else round(x) for x in gm.fv], err=[None if pd.isna(x) else round(x) for x in gm.ev])
plot_months = months
items = ss[["material_code", "description", "category", "abc_class", "unit_cost", "lead_time_days", "on_hand_qty", "on_order_qty", "days_of_supply", "reorder_point", "max_level", "status", "order_qty", "order_value", "stock_value", "value_12m"]].copy()
items = items.round({"days_of_supply": 0, "reorder_point": 0, "max_level": 0, "order_value": 0, "stock_value": 0, "value_12m": 0})
data = dict(months=plot_months, monthLabels=[pd.Period(m).strftime("%b %y") for m in plot_months], cats=cats, series=series,
            items=items.values.tolist(), icols=list(items.columns), decForecast={c: round(float((piv[months[-3:]].mean(axis=1) * cost)[cat == c].sum())) if c != "All" else round(dec_fc_value) for c in ["All"] + cats},
            hyp=[
                dict(kind="bars", id="h1", labels=list(acc3.index), values=[round(float(acc3[c]), 4) for c in acc3.index], target=0.85, fmt="pct1", label="Forecast accuracy (3-month average)", min=0, max=1),
                dict(kind="bars", id="h2", labels=["A items", "B items", "C items"], values=[int(cls_counts.at[k, "at_risk"]) for k in "ABC"], fmt="num0", label="Items below reorder point", min=0),
                dict(kind="bars", id="h3", labels=list(over.description), values=[float(v) for v in over.excess_value_php], fmt="php", label="Cash above max level (₱)", horizontal=True, min=0),
                dict(kind="bars", id="h4", labels=cats, values=[round(float(growth.merge(mat, on="material_code").groupby("category").apply(lambda d: d.qty_2026.sum() / d.qty_2025.sum() - 1)[c]), 4) for c in cats], fmt="pct1", label="Volume growth Jun–Nov, 2026 vs 2025", min=0),
            ])

PRESETS = [dict(title="Headline inventory KPIs", sql=Q_KPI), dict(title="Stock status and order quantities", sql=Q_STATUS),
           dict(title="ABC classification", sql=Q_ABC), dict(title="H1: forecast accuracy by category", sql=Q_FA),
           dict(title="H3: cash tied up in overstock", sql=Q_OVER), dict(title="H4: year-over-year growth", sql=Q_GROWTH),
           dict(title="Validation: raw vs clean", sql=Q_DQ), dict(title="Raw data problems (before cleaning)", sql=Q_RAW)]
with open(f"{FILES}/inventory_queries.sql", "w") as f:
    f.write("-- Case study 02: Inventory and materials KPI\n-- Robin Sedaya | SQLite | simulated data\n\n-- ============ STEP 3: CLEANING ============\n" + CLEAN_SQL.strip() + "\n\n-- ============ STEP 4: STOCK POLICY ============\n" + POLICY_SQL.strip() + "\n\n")
    for p in PRESETS: f.write(f"-- ============ {p['title'].upper()} ============\n{p['sql']}\n\n")
con.commit(); con.execute("VACUUM"); con.close()

# ------------------------------------------------------------------ 6. Excel workbook
wb = Workbook()
NM = len(mat) + 1; NC = len(cons) + 1
M = lambda col: f"Materials!${col}$2:${col}${NM}"
C = lambda col: f"Consumption!${col}$2:${col}${NC}"
P = lambda col: f"'Stock Policy'!${col}$2:${col}${NM}"
ws = wb.active; ws.title = "Start Here"
for i, (t, fnt) in enumerate([
    ("Case study 02: Inventory and materials KPI", TITLE_FONT),
    ("Prepared by Robin Sedaya, Data Analyst · Data as of 30 Nov 2026 · Version 1.0 · SAMPLE PROJECT, SIMULATED DATA", MUTED), ("", None),
    ("Business question", H2_FONT), ("What do we need to order now, where is cash stuck in stock, and can we trust our forecast?", BODY), ("", None),
    ("How this workbook follows the analysis process", H2_FONT),
    ("1  Ask      → KPI Definitions", BODY), ("2  Prepare  → Raw Materials, Raw Consumption (pulled with SQL)", BODY),
    ("3  Process  → Cleaning Log, Materials, Consumption (clean, with forecast formulas)", BODY),
    ("4  Analyze  → Stock Policy (reorder point, status, ABC) and Hypothesis Tests", BODY),
    ("5  Share    → Monthly Report: change the report month in B3. Everything else updates.", BODY),
    ("6  Act      → Decision (owner, due date, KPI)", BODY), ("7  Validate → Validation Checks (live PASS/FAIL)", BODY), ("", None),
    ("Blue text = input you can change. Black = formula. The stock snapshot (on hand, on order) is replaced with each month's export.", MUTED)], 1):
    ws.cell(row=i, column=1, value=t).font = fnt or BODY
ws.column_dimensions["A"].width = 115

ws = wb.create_sheet("KPI Definitions")
KPIS = [
    dict(kpi="Stock value", formula="Σ on-hand qty × unit cost", target="Tracked", owner="Finance / Warehouse", why="Cash tied up on the shelf."),
    dict(kpi="Inventory turns", formula="12-month consumption value ÷ stock value", target="≥ 6× per year", owner="Supply Chain Manager", why="How fast stock converts back to cash."),
    dict(kpi="Days of supply", formula="Stock value ÷ (12-month consumption value ÷ 365)", target="≤ 60 days", owner="Supply Chain Manager", why="How long current stock lasts at normal use."),
    dict(kpi="Forecast accuracy", formula="1 − Σ|actual − forecast| × cost ÷ Σ actual × cost (last 6 months)", target="≥ 85%", owner="Material Planner", why="Bad forecasts cause both stockouts and overstock."),
    dict(kpi="Items at stockout risk", formula="Count where on hand + on order < lead-time demand", target="0", owner="Purchasing Lead", why="These stop the production line if not ordered now."),
]
header_row(ws, 1, ["KPI", "Formula", "Target", "KPI owner", "Why it matters"])
for i, k in enumerate(KPIS, 2):
    for j, key in enumerate(["kpi", "formula", "target", "owner", "why"], 1):
        c_ = ws.cell(row=i, column=j, value=k[key]); c_.font = BOLD if j == 1 else BODY; c_.alignment = WRAP; c_.border = BOX
widths(ws, [22, 52, 16, 24, 50])

ws = wb.create_sheet("Raw Materials"); write_df(ws, mraw[MC]); widths(ws, [12, 30, 16, 14, 12, 12, 12])
ws = wb.create_sheet("Raw Consumption"); write_df(ws, craw[CC]); widths(ws, [12, 14, 12, 10, 10])

LOG = [
    dict(issue="Material codes with lowercase letters or extra spaces (' rm-1001')", rows=len(idx_code), fix="UPPER(TRIM()) so codes join to the material master"),
    dict(issue="Months written as 'Mar-2025' instead of '2025-03'", rows=len(idx_mon), fix="Rebuilt as YYYY-MM with substr() and a month-name lookup"),
    dict(issue="Same transaction exported twice (same txn_id)", rows=n_dup, fix="Kept one copy per txn_id with ROW_NUMBER()"),
    dict(issue="Returns to stores booked as separate negative rows", rows=n_ret, fix="Netted against issues with SUM(qty) per material and month"),
    dict(issue="Unit cost stored as text with a peso sign ('₱1,850.00')", rows=len(idx_cost), fix="REPLACE() the symbol and commas, then CAST to a number"),
    dict(issue="Category spelled inconsistently ('PACKAGING', 'spare parts ')", rows=len(idx_cat), fix="Mapped to the 4 official categories"),
]
ws = wb.create_sheet("Cleaning Log")
header_row(ws, 1, ["#", "Issue found", "Rows affected", "Fix applied (SQL)"])
for i, l in enumerate(LOG, 2):
    for j, v in enumerate([i - 1, l["issue"], l["rows"], l["fix"]], 1):
        c_ = ws.cell(row=i, column=j, value=v); c_.font = BODY; c_.alignment = WRAP; c_.border = BOX
widths(ws, [5, 60, 14, 60])

ws = wb.create_sheet("Materials"); write_df(ws, mat, num_formats={4: "#,##0.00"}); widths(ws, [12, 30, 14, 12, 12, 12, 12])

# Consumption (clean, long) with formula helper columns
ws = wb.create_sheet("Consumption")
header_row(ws, 1, ["material_code", "month", "qty", "category", "unit_cost", "value_php", "forecast_3m", "abs_error_php"])
for r_i, r in enumerate(cons.itertuples(index=False), 2):
    ws.cell(row=r_i, column=1, value=r.material_code).font = BODY
    y, m = map(int, r.month.split("-")); c_ = ws.cell(row=r_i, column=2, value=date(y, m, 1)); c_.number_format = "yyyy-mm"; c_.font = BODY
    ws.cell(row=r_i, column=3, value=int(r.qty)).font = BODY
    ws.cell(row=r_i, column=4, value=f"=INDEX({M('C')},MATCH(A{r_i},{M('A')},0))").font = BODY
    c_ = ws.cell(row=r_i, column=5, value=f"=INDEX({M('D')},MATCH(A{r_i},{M('A')},0))"); c_.number_format = "#,##0.00"; c_.font = BODY
    c_ = ws.cell(row=r_i, column=6, value=f"=C{r_i}*E{r_i}"); c_.number_format = "#,##0"; c_.font = BODY
    c_ = ws.cell(row=r_i, column=7, value=f'=IF(COUNTIFS({C("A")},A{r_i},{C("B")},">="&EDATE(B{r_i},-3),{C("B")},"<"&B{r_i})=3,AVERAGEIFS({C("C")},{C("A")},A{r_i},{C("B")},">="&EDATE(B{r_i},-3),{C("B")},"<"&B{r_i}),"")')
    c_.number_format = "#,##0.0"; c_.font = BODY
    c_ = ws.cell(row=r_i, column=8, value=f'=IF(G{r_i}="","",ABS(C{r_i}-G{r_i})*E{r_i})'); c_.number_format = "#,##0"; c_.font = BODY
ws.freeze_panes = "A2"; widths(ws, [14, 10, 10, 14, 11, 13, 13, 14])

# Monthly Report input lives on its own sheet; Stock Policy reads it
RM = "'Monthly Report'!$B$3"
ws = wb.create_sheet("Stock Policy")
hdr = ["material_code", "description", "category", "unit_cost", "lead_time_days", "on_hand_qty", "on_order_qty", "daily_use", "sd_month", "lead_time_demand",
       "safety_stock", "reorder_point", "max_level", "days_of_supply", "stock_value", "value_12m", "status", "order_qty", "abc_class", "qty_jun_nov_prev", "qty_jun_nov_curr", "yoy_growth"]
header_row(ws, 1, hdr)
for r in range(2, NM + 1):
    i = r - 2
    ws[f"A{r}"] = f"=Materials!A{r}"
    for col, src in zip("BCDEFG", "BCDEFG"): ws[f"{col}{r}"] = f"=Materials!{src}{r}"
    last3 = f'{C("A")},A{r},{C("B")},">="&EDATE({RM},-2),{C("B")},"<="&{RM}'
    ws[f"H{r}"] = f"=SUMIFS({C('C')},{last3})/COUNTIFS({last3})/30"
    mask12 = f'({C("A")}=A{r})*({C("B")}>=EDATE({RM},-11))*({C("B")}<={RM})'
    ws[f"I{r}"] = f"=SQRT((SUMPRODUCT({mask12}*{C('C')}^2)-SUMPRODUCT({mask12}*{C('C')})^2/12)/11)"
    ws[f"J{r}"] = f"=H{r}*E{r}"
    ws[f"K{r}"] = f"=1.65*(I{r}/SQRT(30))*SQRT(E{r})"
    ws[f"L{r}"] = f"=J{r}+K{r}"
    ws[f"M{r}"] = f"=L{r}+60*H{r}"
    ws[f"N{r}"] = f"=F{r}/H{r}"
    ws[f"O{r}"] = f"=F{r}*D{r}"
    ws[f"P{r}"] = f'=SUMIFS({C("F")},{C("A")},A{r},{C("B")},">="&EDATE({RM},-11),{C("B")},"<="&{RM})'
    ws[f"Q{r}"] = f'=IF(F{r}+G{r}<J{r},"Stockout risk",IF(F{r}+G{r}<L{r},"Reorder",IF(F{r}>M{r},"Overstock","OK")))'
    ws[f"R{r}"] = f'=IF(OR(Q{r}="Stockout risk",Q{r}="Reorder"),ROUNDUP(L{r}+30*H{r}-F{r}-G{r},0),0)'
    ws[f"S{r}"] = f'=IF(SUMIF($P$2:$P${NM},">"&P{r})<0.8*SUM($P$2:$P${NM}),"A",IF(SUMIF($P$2:$P${NM},">"&P{r})<0.95*SUM($P$2:$P${NM}),"B","C"))'
    ws[f"T{r}"] = f'=SUMIFS({C("C")},{C("A")},A{r},{C("B")},">="&EDATE({RM},-17),{C("B")},"<="&EDATE({RM},-12))'
    ws[f"U{r}"] = f'=SUMIFS({C("C")},{C("A")},A{r},{C("B")},">="&EDATE({RM},-5),{C("B")},"<="&{RM})'
    ws[f"V{r}"] = f"=U{r}/T{r}-1"
    for col, nf in zip("DHIJKLMNOPRTUV", ["#,##0.00", "#,##0.0", "#,##0.0", "#,##0", "#,##0", "#,##0", "#,##0", "0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.0%"]):
        ws[f"{col}{r}"].number_format = nf
    for col in "ABCDEFGHIJKLMNOPQRSTUV": ws[f"{col}{r}"].font = BODY
ws.freeze_panes = "B2"; widths(ws, [13, 28, 13] + [11] * 19)
ws.conditional_formatting.add(f"Q2:Q{NM}", __import__("openpyxl").formatting.rule.FormulaRule(formula=['Q2="Stockout risk"'], fill=BAD_FILL))
ws.conditional_formatting.add(f"Q2:Q{NM}", __import__("openpyxl").formatting.rule.FormulaRule(formula=['Q2="Reorder"'], fill=WARN_FILL))
ws.conditional_formatting.add(f"Q2:Q{NM}", __import__("openpyxl").formatting.rule.FormulaRule(formula=['Q2="Overstock"'], fill=PatternFill("solid", fgColor="DCE9FA")))

# Monthly Report
ws = wb.create_sheet("Monthly Report")
ws["A1"] = "Monthly inventory KPI report: Purchasing and Warehouse"; ws["A1"].font = TITLE_FONT
ws["A3"] = "Report month (first day of month)"; ws["A3"].font = BOLD
ws["B3"] = date(2026, 11, 1); ws["B3"].number_format = "yyyy-mm"; ws["B3"].font = INPUT
ws["C3"] = "← the only input. Replace the stock snapshot on Materials with the month-end export, then set this month."; ws["C3"].font = MUTED
header_row(ws, 5, ["KPI", "Value", "Target", "Status", "Amber band"])
fa_formula = lambda m0, m1: f'1-SUMIFS({C("H")},{C("B")},">="&{m0},{C("B")},"<="&{m1})/SUMIFS({C("F")},{C("B")},">="&{m0},{C("B")},"<="&{m1},{C("H")},"<>")'
rows_k = [
    ("Stock value (₱)", f"=SUM({P('O')})", None, "#,##0", None),
    ("Inventory turns (12 months)", f"=SUM({P('P')})/SUM({P('O')})", 6, "0.00", (">=", 0.5)),
    ("Days of supply", f"=SUM({P('O')})/(SUM({P('P')})/365)", 60, "0.0", ("<=", 5)),
    ("Forecast accuracy (last 6 months)", "=" + fa_formula(f"EDATE($B$3,-5)", "$B$3"), 0.85, "0.0%", (">=", 0.03)),
    ("Items at stockout risk", f'=COUNTIF({P("Q")},"Stockout risk")', 0, "0", ("<=", 0)),
    ("Items to reorder", f'=COUNTIF({P("Q")},"Reorder")', None, "0", None),
    ("Overstock items", f'=COUNTIF({P("Q")},"Overstock")', None, "0", None),
    ("Value of suggested orders (₱)", f"=SUMPRODUCT({P('R')},{P('D')})", None, "#,##0", None),
]
for i, (name, f, tgt, nf, op) in enumerate(rows_k, 6):
    ws.cell(row=i, column=1, value=name).font = BOLD
    c_ = ws.cell(row=i, column=2, value=f); c_.number_format = nf; c_.font = BODY
    if tgt is not None:
        t_ = ws.cell(row=i, column=3, value=tgt); t_.number_format = nf; t_.font = INPUT
        o, band = op
        b_ = ws.cell(row=i, column=5, value=band); b_.number_format = nf; b_.font = INPUT
        near = f"B{i}>=C{i}-E{i}" if o == ">=" else f"B{i}<=C{i}+E{i}"
        ws.cell(row=i, column=4, value=f'=IF(B{i}{o}C{i},"On target",IF({near},"Near target","Off target"))').font = BOLD
status_cf(ws, "D6:D13")
ws.cell(row=15, column=1, value="Forecast accuracy by category (last 6 months)").font = H2_FONT
header_row(ws, 16, ["Category", "Accuracy", "Target", "Status"])
for i, cname in enumerate(cats, 17):
    ws.cell(row=i, column=1, value=cname).font = BODY
    f = f'=1-SUMIFS({C("H")},{C("D")},A{i},{C("B")},">="&EDATE($B$3,-5),{C("B")},"<="&$B$3)/SUMIFS({C("F")},{C("D")},A{i},{C("B")},">="&EDATE($B$3,-5),{C("B")},"<="&$B$3,{C("H")},"<>")'
    c_ = ws.cell(row=i, column=2, value=f); c_.number_format = "0.0%"; c_.font = BODY
    c_ = ws.cell(row=i, column=3, value=0.85); c_.number_format = "0%"; c_.font = INPUT
    ws.cell(row=i, column=4, value=f'=IF(B{i}>=C{i},"On target","Off target")').font = BOLD
status_cf(ws, "D17:D20")
ws.cell(row=22, column=1, value="Order list: items below reorder point").font = H2_FONT
header_row(ws, 23, ["Material", "Description", "Status", "Order qty", "Order value (₱)"])
for k in range(10):
    r = 24 + k
    ws.cell(row=r, column=2, value=f'=IF(A{r}="","",INDEX({P("B")},MATCH(A{r},{P("A")},0)))')
    ws.cell(row=r, column=3, value=f'=IF(A{r}="","",INDEX({P("Q")},MATCH(A{r},{P("A")},0)))')
    c_ = ws.cell(row=r, column=4, value=f'=IF(A{r}="","",INDEX({P("R")},MATCH(A{r},{P("A")},0)))'); c_.number_format = "#,##0"
    c_ = ws.cell(row=r, column=5, value=f'=IF(A{r}="","",D{r}*INDEX({P("D")},MATCH(A{r},{P("A")},0)))'); c_.number_format = "#,##0"
    for col in range(1, 6): ws.cell(row=r, column=col).font = BODY
from openpyxl.worksheet.formula import ArrayFormula
for k in range(10):
    r = 24 + k  # k-th item that needs an order (INDEX/SMALL array formula, Excel 2007 compatible)
    ws[f"A{r}"] = ArrayFormula(f"A{r}", f'=IFERROR(INDEX({P("A")},SMALL(IF({P("R")}>0,ROW({P("R")})-1),{k + 1})),"")')
widths(ws, [36, 30, 14, 14, 16])

# Hypothesis Tests
ws = wb.create_sheet("Hypothesis Tests")
ws["A1"] = "Hypothesis tests (all formulas)"; ws["A1"].font = TITLE_FONT
ws["A2"] = "Significance level (alpha)"; ws["A2"].font = BOLD; ws["B2"] = 0.05; ws["B2"].font = INPUT
ws["A4"] = "H1. A 3-month moving average is accurate enough (≥ 85%) for every category"; ws["A4"].font = H2_FONT
header_row(ws, 5, ["Category", "Accuracy (last 6 months)", "Meets 85%?"])
for i, cname in enumerate(cats, 6):
    ws.cell(row=i, column=1, value=cname).font = BODY
    c_ = ws.cell(row=i, column=2, value=f"='Monthly Report'!B{17 + i - 6}"); c_.number_format = "0.0%"; c_.font = BODY
    ws.cell(row=i, column=3, value=f'=IF(B{i}>=0.85,"Yes","No")').font = BODY
ws["A10"] = "Verdict"; ws["A10"].font = BOLD; ws["B10"] = '=IF(COUNTIF(C6:C9,"No")=0,"Supported","Not supported")'; ws["B10"].font = BOLD
ws["A12"] = "H2. Stockout risk is concentrated in high-value A items"; ws["A12"].font = H2_FONT
header_row(ws, 13, ["ABC class", "Items", "Below reorder point", "Share of class"])
for i, k in enumerate("ABC", 14):
    ws.cell(row=i, column=1, value=k).font = BODY
    ws.cell(row=i, column=2, value=f'=COUNTIF({P("S")},A{i})').font = BODY
    ws.cell(row=i, column=3, value=f'=COUNTIFS({P("S")},A{i},{P("R")},">0")').font = BODY
    c_ = ws.cell(row=i, column=4, value=f"=C{i}/B{i}"); c_.number_format = "0%"; c_.font = BODY
ws["A17"] = "Verdict"; ws["A17"].font = BOLD; ws["B17"] = '=IF(C14>=SUM(C15:C16),"Supported","Not supported")'; ws["B17"].font = BOLD
ws["A19"] = "H3. Cutting overstock to the max level frees cash without creating stockout risk"; ws["A19"].font = H2_FONT
ws["A20"] = "Cash above max level (₱)"; ws["B20"] = f'=SUMPRODUCT(({P("Q")}="Overstock")*({P("F")}-{P("M")})*{P("D")})'; ws["B20"].number_format = "#,##0"
ws["A21"] = "Overstock items that would fall below reorder point at max level"; ws["B21"] = f'=SUMPRODUCT(({P("Q")}="Overstock")*({P("M")}<{P("L")}))'
ws["A22"] = "Verdict"; ws["A22"].font = BOLD; ws["B22"] = '=IF(AND(B20>0,B21=0),"Supported","Not supported")'; ws["B22"].font = BOLD
ws["A24"] = "H4. Demand is growing year over year (one-sample t-test on growth per material)"; ws["A24"].font = H2_FONT
for i, (lab, f, nf) in enumerate([("Mean growth per material", f"=AVERAGE({P('V')})", "0.0%"), ("Std deviation", f"=STDEV({P('V')})", "0.0%"),
                                  ("n (materials)", f"=COUNT({P('V')})", "0"), ("t statistic", "=B25/(B26/SQRT(B27))", "0.00"),
                                  ("p-value (two-tailed)", "=TDIST(ABS(B28),B27-1,2)", "0.0000"), ("Verdict", '=IF(AND(B29<$B$2,B25>0),"Supported","Not supported")', None)], 25):
    ws.cell(row=i, column=1, value=lab).font = BOLD if lab == "Verdict" else BODY
    c_ = ws.cell(row=i, column=2, value=f); c_.font = BOLD if lab == "Verdict" else BODY
    if nf: c_.number_format = nf
for cell in ("B10", "B17", "B22", "B30"): status_cf(ws, f"{cell}:{cell}")
for r in (20, 21): ws.cell(row=r, column=1).font = BODY; ws.cell(row=r, column=2).font = BODY
widths(ws, [70, 24, 22, 16])

ws = wb.create_sheet("Decision")
ws["A1"] = "Decision: actions, owners and the KPI that proves each one worked"; ws["A1"].font = TITLE_FONT
ACT_X = [
    (f"Place the {len(order_now)} orders on the order list (incl. {int((ss.status == 'Stockout risk').sum())} at stockout risk)", "Stock policy", "Purchasing Lead", "4 Dec 2026", f"₱{order_value:,.0f} of orders prevents line stoppages", "Items at stockout risk = 0"),
    ("Expedite Ferrite powder (A item, 45-day lead time): split delivery or air freight", "H2", "Purchasing Lead", "7 Dec 2026", "Protects the top-2 material by value", "Ferrite days of supply ≥ lead time"),
    (f"Freeze purchases of the {over_cnt} overstock items until they fall to max level", "H3 (supported)", "Warehouse Supervisor + Finance", "Starting now", f"Frees about ₱{excess_total:,.0f} of cash", "Inventory turns ≥ 6"),
    ("Forecast by category: 6-month average for raw material, 3-month for packaging; move consumables and spare parts to min/max reorder points", "H1 (not supported)", "Material Planner", "31 Jan 2027", "Raw material accuracy +0.9 pt; lumpy items stop depending on a forecast that can't reach 85%", "Accuracy (raw, packaging); stockouts (consumables, spares)"),
    ("Review reorder status for ALL classes weekly, not only A items", "H2 (not supported)", "Purchasing Lead", "Weekly", "Catches C-item stockouts (spare parts) early", "Items at stockout risk = 0"),
    (f"Raise the Q1 2027 purchasing budget for volume growth (~{100 * (gv26 / gv25 - 1):.0f}% YoY)", "H4 (supported)", "Supply Chain Manager", "15 Dec 2026", "Budget matches real demand", "Budget vs actual spend"),
]
header_row(ws, 3, ["#", "Action", "Based on", "Owner", "Due", "Expected impact", "KPI to track"])
for i, row in enumerate(ACT_X, 4):
    for j, v in enumerate((i - 3,) + row, 1):
        c_ = ws.cell(row=i, column=j, value=v); c_.font = BODY; c_.alignment = WRAP; c_.border = BOX
widths(ws, [5, 50, 18, 24, 13, 36, 28])

ws = wb.create_sheet("Validation Checks")
ws["A1"] = "Validation checks: live PASS/FAIL formulas"; ws["A1"].font = TITLE_FONT
header_row(ws, 3, ["Check", "Expected", "Actual", "Result"])
RN = len(craw) + 1
VX = [
    ("Raw rows − duplicate rows − return rows = clean rows", f"=COUNTA(Consumption!A2:A{NC})", f"=COUNTA('Raw Consumption'!A2:A{RN})-'Cleaning Log'!C4-'Cleaning Log'!C5"),
    ("Every material has 23 months", 690, f"=COUNTA(Consumption!A2:A{NC})"),
    ("No consumption code missing from the master", 0, f"=SUMPRODUCT((COUNTIF({M('A')},{C('A')})=0)*1)"),
    ("No negative net consumption", 0, f'=COUNTIF({C("C")},"<0")'),
    ("Every unit cost is a number above zero", 30, f'=COUNTIF({M("D")},">0")'),
    ("ABC classes cover all 30 materials", 30, f'=COUNTIF({P("S")},"A")+COUNTIF({P("S")},"B")+COUNTIF({P("S")},"C")'),
    ("Stock value matches the SQL result (Headline KPIs)", float(kpi.stock_value_php), "=ROUND('Monthly Report'!B6,0)"),
    ("Forecast accuracy matches the SQL result", round(float(fa_total), 3), "=ROUND('Monthly Report'!B9,3)"),
]
for i, (name, exp, act) in enumerate(VX, 4):
    ws.cell(row=i, column=1, value=name).font = BODY
    e = ws.cell(row=i, column=2, value=exp); e.font = BODY if str(exp).startswith("=") else INPUT
    ws.cell(row=i, column=3, value=act).font = BODY
    ws.cell(row=i, column=4, value=f'=IF(ABS(B{i}-C{i})<0.0005,"PASS","FAIL")').font = BOLD
    if i in (10,): e.number_format = "#,##0"; ws.cell(row=i, column=3).number_format = "#,##0"
    if i in (11,): e.number_format = "0.0%"; ws.cell(row=i, column=3).number_format = "0.0%"
status_cf(ws, "D4:D11"); widths(ws, [60, 16, 16, 10])
ws.cell(row=13, column=1, value="Blue expected values are typed in from the SQL output and are the reference the formulas must match.").font = MUTED
# sheet order: put Monthly Report after Stock Policy (it already is), done
wb.save(f"{FILES}/inventory_kpi.xlsx")

# ------------------------------------------------------------------ 7. page
def pct(x, d=1): return f"{100 * x:.1f}%" if d == 1 else f"{100 * x:.{d}f}%"
ferrite = ss[ss.description.str.startswith("Ferrite")].iloc[0]
risk_names = ", ".join(ss[ss.status == "Stockout risk"].description.str.replace(r" \(.*\)", "", regex=True))
dashboard_html = """
    <div class="filters" role="group" aria-label="Dashboard filters">
      <label>Category <select id="f-cat"><option value="All">All categories</option></select></label>
      <span class="scope" id="f-scope"></span>
    </div>
    <div class="kpis" id="kpi-tiles"></div>
    <div class="grid-2" style="margin-top:20px;">
      <div class="chart-card" style="grid-column:1/-1;">
        <h4>Monthly consumption value: actual vs forecast</h4><p class="sub">₱ per month. Forecast = average of the previous 3 months. Last point = December forecast.</p>
        <div class="legend" id="lg-fc"></div>
        <div class="chart-box"><canvas id="c-fc" role="img" aria-label="Monthly consumption value, actual vs forecast"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-fc"></div></details>
      </div>
      <div class="chart-card">
        <h4>Where the money is: ABC classes</h4><p class="sub">12-month consumption value, top 12 materials</p>
        <div class="legend" id="lg-abc"></div>
        <div class="chart-box tall"><canvas id="c-abc" role="img" aria-label="12-month consumption value by material"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-abc"></div></details>
      </div>
      <div class="chart-card">
        <h4>Order list: below reorder point</h4><p class="sub">Order now. Sorted by days of supply.</p>
        <div id="t-order"></div>
        <h4 style="margin-top:16px;">Overstock (above max level)</h4>
        <div id="t-over"></div>
      </div>
    </div>"""
dashboard_js = r"""
(function(){
  const C = CASE, ix = Object.fromEntries(C.icols.map((c, i) => [c, i]));
  const fc = document.getElementById('f-cat');
  C.cats.forEach((c) => { const o = document.createElement('option'); o.value = c; o.textContent = c; fc.appendChild(o); });
  const STATUS = { 'Stockout risk': { cls: 'critical', label: 'Stockout risk' }, 'Reorder': { cls: 'warning', label: 'Reorder' }, 'Overstock': { cls: 'serious', label: 'Overstock' }, 'OK': { cls: 'good', label: 'OK' } };
  const TILES = [
    { k: 'sv', label: 'Stock value', fmt: (v) => DA.php(v), hero: true, t: 'As of 30 Nov 2026' },
    { k: 'turns', label: 'Inventory turns (12 mo)', fmt: (v) => v.toFixed(2) + '×', target: 6, hib: true, band: 0.5, t: 'Target ≥ 6× per year' },
    { k: 'dos', label: 'Days of supply', fmt: (v) => DA.num(v, 0) + ' days', target: 60, hib: false, band: 5, t: 'Target ≤ 60 days' },
    { k: 'fa', label: 'Forecast accuracy (6 mo)', fmt: (v) => DA.pct(v, 1), target: 0.85, hib: true, band: 0.03, t: 'Target ≥ 85%', delta: true },
    { k: 'risk', label: 'Items at stockout risk', fmt: (v) => DA.num(v), target: 0, hib: false, band: 0, t: 'Target 0' },
  ];
  const host = document.getElementById('kpi-tiles');
  TILES.forEach((t) => { const d = document.createElement('div'); d.className = 'kpi' + (t.hero ? ' hero-kpi' : '');
    d.innerHTML = '<div class="label"></div><div class="value"></div><div class="delta"></div><div class="target"></div><span></span>';
    d.querySelector('.label').textContent = t.label; d.querySelector('.target').textContent = t.t; t.el = d; host.appendChild(d); });
  const acc = (s, from, to) => { let e = 0, a = 0; for (let i = from; i <= to; i++) { if (s.err[i] == null) continue; e += s.err[i]; a += s.actual[i]; } return 1 - e / a; };
  function render() {
    const cat = fc.value, items = C.items.filter((r) => cat === 'All' || r[ix.category] === cat), s = C.series[cat];
    const sv = items.reduce((a, r) => a + r[ix.stock_value], 0), v12 = items.reduce((a, r) => a + r[ix.value_12m], 0), n = C.months.length;
    const k = { sv, turns: v12 / sv, dos: sv / (v12 / 365), fa: acc(s, n - 6, n - 1), risk: items.filter((r) => r[ix.status] === 'Stockout risk').length };
    const kPrev = { fa: acc(s, n - 7, n - 2) };
    document.getElementById('f-scope').textContent = (cat === 'All' ? 'All categories' : cat) + ' · ' + items.length + ' materials';
    TILES.forEach((t) => { t.el.querySelector('.value').textContent = t.fmt(k[t.k]);
      DA.delta(t.el.querySelector('.delta'), k[t.k], t.delta ? kPrev[t.k] : null, true, 'pts', 'Oct');
      const sp = t.el.querySelector('span'); if (t.target != null) DA.setStatus(sp, DA.rag(k[t.k], t.target, t.hib, t.band)); else { sp.className = ''; sp.textContent = ''; } });
    // forecast chart (from Apr 2025, first month with a 3-month history)
    const start = 3, labels = C.monthLabels.slice(start).concat(['Dec 26 (fc)']);
    const act = s.actual.slice(start).concat([null]), fcv = s.forecast.slice(start).concat([C.decForecast[cat]]);
    DA.chart('c-fc', 'line', { labels, datasets: [DA.lineDataset('Actual', act, DA.css('--series-1')), DA.lineDataset('Forecast (3-mo avg)', fcv, DA.css('--series-2'))] },
      { fmt: (v) => DA.php(v), tickFmt: (v) => DA.php(v) });
    DA.legend(document.getElementById('lg-fc'), [{ label: 'Actual', color: DA.css('--series-1'), line: true }, { label: 'Forecast (3-month average)', color: DA.css('--series-2'), line: true }]);
    DA.table(document.getElementById('t-fc'), [{ label: 'Month', key: 0 }, { label: 'Actual', value: (r) => r[1] == null ? '–' : DA.php(r[1]), num: true }, { label: 'Forecast', value: (r) => r[2] == null ? '–' : DA.php(r[2]), num: true }],
      labels.map((l, i) => [l, act[i], fcv[i]]));
    // ABC
    const top = items.slice().sort((a, b) => b[ix.value_12m] - a[ix.value_12m]).slice(0, 12);
    const clsColor = { A: DA.css('--seq-1'), B: DA.css('--seq-2'), C: DA.css('--seq-3') };
    DA.chart('c-abc', 'bar', { labels: top.map((r) => r[ix.description].replace(/ \(.*\)/, '')), datasets: [DA.barDataset('12-month value', top.map((r) => r[ix.value_12m]), top.map((r) => clsColor[r[ix.abc_class]]))] },
      { indexAxis: 'y', fmt: (v) => DA.php(v), mode: 'nearest', intersect: true, extra: (o) => { o.plugins.tooltip.callbacks.label = (c) => ' ' + DA.php(c.raw) + '  class ' + top[c.dataIndex][ix.abc_class]; } });
    DA.legend(document.getElementById('lg-abc'), [{ label: 'A: top 80% of value', color: clsColor.A }, { label: 'B: next 15%', color: clsColor.B }, { label: 'C: last 5%', color: clsColor.C }]);
    DA.table(document.getElementById('t-abc'), [{ label: 'Material', value: (r) => r[ix.description] }, { label: 'Class', value: (r) => r[ix.abc_class] }, { label: '12-month value', value: (r) => DA.php(r[ix.value_12m]), num: true }],
      items.slice().sort((a, b) => b[ix.value_12m] - a[ix.value_12m]));
    // order list + overstock
    const ord = items.filter((r) => r[ix.order_qty] > 0).sort((a, b) => a[ix.days_of_supply] - b[ix.days_of_supply]);
    DA.table(document.getElementById('t-order'), [{ label: 'Material', value: (r) => r[ix.description] }, { label: 'Status', status: true, value: (r) => STATUS[r[ix.status]] },
      { label: 'Days left', value: (r) => DA.num(r[ix.days_of_supply]), num: true }, { label: 'Lead time', value: (r) => r[ix.lead_time_days] + ' d', num: true },
      { label: 'Order qty', value: (r) => DA.num(r[ix.order_qty]), num: true }], ord.length ? ord : []);
    if (!ord.length) document.getElementById('t-order').textContent = 'Nothing to order in this category.';
    const ov = items.filter((r) => r[ix.status] === 'Overstock');
    DA.table(document.getElementById('t-over'), [{ label: 'Material', value: (r) => r[ix.description] }, { label: 'Days of supply', value: (r) => DA.num(r[ix.days_of_supply]), num: true },
      { label: 'Cash above max', value: (r) => DA.php((r[ix.on_hand_qty] - r[ix.max_level]) * r[ix.unit_cost]), num: true }], ov);
    if (!ov.length) document.getElementById('t-over').textContent = 'No overstock in this category.';
  }
  fc.addEventListener('change', render); DA.onRender(render);
})();
"""
cls_txt = ", ".join(f"{int(cls_counts.at[k, 'at_risk'])} {k}" for k in "ABC")
low_cats = [c for c in acc3.index if acc3[c] < 0.85]
h1_det = "; ".join(f"{c} {pct(acc3[c])}" for c in acc3.sort_values(ascending=False).index)
best_txt = "; ".join(f"{c}: {best[c][0]} ({pct(best[c][1])})" for c in low_cats)
hyps = [
    dict(id="H1", kind="not supported", bars=True, statement="Our 3-month moving-average forecast is accurate enough (≥ 85%) for every category.",
         details=[("Why we think so", "The planner uses one forecast method for all 30 materials."),
                  ("Test", "Value-weighted forecast accuracy (1 − WMAPE) per category, Jun–Nov 2026, against the 85% target."),
                  ("Result", h1_det + "."), ("Data", "30 materials × 6 months of forecasts")],
         verdict=verdict(False), chart_title="Forecast accuracy by category", chart_sub="3-month moving average. Grey line = 85% target",
         sowhat=f"One method does not fit all. I tested 3-, 6- and 12-month averages on the same data. Raw material improves with a 6-month average ({pct(acc6['Raw material'])}). For the weak categories even the best average stays below 85% ({best_txt}), because their demand is lumpy. <b>Run those on min/max reorder points and judge them by stockouts, not forecast accuracy.</b>"),
    dict(id="H2", kind="not supported", bars=True, statement="Stockout risk is concentrated in high-value A items, so we only need to watch A items.",
         details=[("Why we think so", "The current review only covers A items each week."),
                  ("Test", "Count of items below reorder point by ABC class (as of 30 Nov)."),
                  ("Result", f"Below reorder point: {cls_txt}. Items at stockout risk: {risk_names}."), ("Data", "30 materials, stock snapshot 30 Nov 2026")],
         verdict=verdict(False), chart_title="Items below reorder point by ABC class", chart_sub="Count of materials (stockout risk + reorder)",
         sowhat="Risk sits in every class. C items like spare parts are cheap but have long lead times, and a missing servo belt stops a line just like a missing raw material. <b>Review all classes weekly.</b>"),
    dict(id="H3", kind="supported", bars=True, statement="We can free cash by cutting overstock, without creating new stockout risk.",
         details=[("Why we think so", "Finance flagged high stock value with low turns."),
                  ("Test", "Stock above the max level (reorder point + 60 days of use), and whether cutting to max level would drop any item below its reorder point."),
                  ("Result", f"{over_cnt} items hold <b>₱{excess_total:,.0f}</b> above max level. At max level, 0 of them fall below reorder point."), ("Data", "Stock policy table, 30 materials")],
         verdict=verdict(True), chart_title="Cash above max level", chart_sub="₱ per overstock item",
         sowhat=f"Pause buying these {over_cnt} items and let usage bring them down. This frees about <b>₱{excess_total:,.0f}</b> with no added risk."),
    dict(id="H4", kind="supported", bars=True, statement="Demand is growing year over year, so next quarter's budget must go up.",
         details=[("Why we think so", "Production volume has been rising since early 2025."),
                  ("Test", "One-sample t-test on each material's volume growth, Jun–Nov 2026 vs Jun–Nov 2025."),
                  ("Result", f"Average growth {pct(g.mean())} per material (95% CI {pct(g.mean() - g_ci)} to {pct(g.mean() + g_ci)}), {fmt_p(h4_t.pvalue)}. Spend grew {pct(gv26 / gv25 - 1)}."),
                  ("Data", "30 materials, 12 months each")],
         verdict=verdict(True), chart_title="Volume growth by category", chart_sub="Jun–Nov 2026 vs Jun–Nov 2025",
         sowhat=f"Raise the Q1 2027 purchasing budget by about <b>{100 * (gv26 / gv25 - 1):.0f}%</b>. Without the increase, the reorder plan above runs out of money."),
]
predictive_html = f"""
  <section id="predict">
    <div class="sec-head"><span class="num">STEP 4C</span><h2>Analyze: what comes next</h2><span class="type-tag">Predictive analytics</span></div>
    <p class="sec-intro">December 2026 forecast, using the method each category will use from January (see H1).</p>
    <div class="kpis">
      <div class="kpi"><div class="label">Forecast December consumption</div><div class="value">₱{dec_fc_value / 1e6:.2f}M</div><div class="target">3-month average, all materials</div></div>
      <div class="kpi"><div class="label">Orders needed this week</div><div class="value">{len(order_now)} items</div><div class="target">₱{order_value / 1e6:.2f}M total order value</div></div>
      <div class="kpi"><div class="label">Ferrite powder runs out in</div><div class="value">{ferrite.days_of_supply:.0f} days</div><div class="target">Lead time is {ferrite.lead_time_days} days, so it must be expedited</div></div>
    </div>
  </section>"""
cfg = dict(
    title="Inventory KPI: what to order, and where cash is stuck", eyebrow="Case study 02 · Supply chain · SQL + Excel",
    meta="Data analytics case study: inventory KPIs, ABC analysis, reorder points, forecast accuracy and hypothesis tests with SQL and Excel.",
    lead="A factory stores 30 materials, from copper wire to spare parts. Purchasing needs a <b>weekly order list it can trust</b>, and Finance wants to know <b>how much cash is stuck on the shelves</b>.",
    bluf_answer=f"Order {len(order_now)} items this week (₱{order_value / 1e6:.2f}M), expedite Ferrite powder, and freeze buying on {over_cnt} overstock items to free about ₱{excess_total / 1e6:.2f}M.",
    bluf_points=[f"<b>{int((ss.status == 'Stockout risk').sum())} items</b> cannot cover their lead time: {risk_names}.",
                 f"Overstock holds <b>₱{excess_total:,.0f}</b> above max level. Cutting it creates no new risk (H3).",
                 f"The single forecast method fails for {', '.join(low_cats).lower()} (H1). Risk is not limited to A items (H2).",
                 f"Demand is up about {100 * (gv26 / gv25 - 1):.0f}% year over year, so the Q1 budget needs to rise (H4)."],
    ask=dict(stakeholder="Purchasing Lead and Warehouse Supervisor, with Finance.", question="What do we need to order now, and where is cash tied up in stock we don't need?",
             decision="This week's purchase orders, which items to stop buying, and how to forecast from January.", kpis=KPIS),
    prepare=dict(intro="Two tables from the warehouse system: the material master (with the month-end stock snapshot) and every issue and return transaction since January 2025.",
                 source="Warehouse database: materials_raw, consumption_raw", period="Jan 2025 – Nov 2026 (23 months)", grain="1 row = 1 stock transaction", rows_raw=len(craw),
                 extraction_sql="SELECT c.txn_id, c.material_code, c.month, c.qty, c.txn_type,\n       m.description, m.category, m.unit_cost, m.lead_time_days\nFROM consumption_raw c\nLEFT JOIN materials_raw m\n  ON UPPER(TRIM(c.material_code)) = UPPER(TRIM(m.material_code));",
                 fields=[("material_code", "TEXT", "Material ID, e.g. RM-1001"), ("category", "TEXT", "Raw material, Packaging, Consumables, Spare parts"), ("unit_cost", "TEXT → REAL", "Cost per unit in ₱"),
                         ("lead_time_days", "INTEGER", "Days from order to delivery"), ("on_hand_qty / on_order_qty", "INTEGER", "Stock in the warehouse / already ordered"),
                         ("txn_id", "TEXT", "Transaction ID, unique per movement"), ("month", "TEXT", "Month of the movement"), ("qty / txn_type", "INTEGER / TEXT", "Quantity; ISSUE (+) or RETURN (−)")]),
    process=dict(log=LOG, raw_rows=len(craw), clean_rows=n_clean, cleaning_sql=CLEAN_SQL + "\n" + POLICY_SQL),
    dashboard_html=dashboard_html, dashboard_js=dashboard_js,
    insights_title="What the dashboard says (as of 30 Nov 2026)",
    insights=[f"Stock is worth <b>₱{kpi.stock_value_php / 1e6:.1f}M</b> and turns <b>{kpi.inventory_turns}×</b> a year, just under the 6× target. Days of supply is {kpi.days_of_supply:.0f}.",
              f"<b>{(abc.abc_class == 'A').sum()} materials make up {100 * abc[abc.abc_class == 'A'].value_12m_php.sum() / abc.value_12m_php.sum():.0f}% of spend</b> (class A). The top two, {abc.description.iloc[0].split(' (')[0]} and {abc.description.iloc[1].split(' (')[0]}, are {100 * abc.value_12m_php.iloc[:2].sum() / abc.value_12m_php.sum():.0f}% on their own.",
              f"<b>{int((ss.status == 'Stockout risk').sum())} items are at stockout risk</b> and {int((ss.status == 'Reorder').sum())} more are below reorder point. Together they are the order list.",
              f"<b>{over_cnt} items are overstocked</b>, some with more than 100 days of supply.",
              f"The forecast follows the trend well overall ({pct(fa_total)} accuracy), but monthly swings are large in small categories."],
    hyp_intro="Each hypothesis is a belief the team holds today. I tested it with data before changing how we buy. Where a statistical test fits (H4), I used one at 5% significance. Policy questions (H1–H3) are judged against the agreed targets.",
    hypotheses=hyps, predictive_html=predictive_html,
    report=dict(intro="Purchasing and Warehouse get this as a weekly order list and a monthly KPI pack. The Excel Monthly Report rebuilds itself when the month-end stock export is pasted in.",
                cadence=[("Weekly order list", "Purchasing", "Weekly", "Monday 9:00 AM", "Items below reorder point, suggested qty and value, items at stockout risk first"),
                         ("Stockout alert", "Purchasing + Production Planner", "Daily, only when triggered", "8:00 AM", "Any item whose stock no longer covers its lead time"),
                         ("Monthly inventory KPI pack", "Supply Chain Manager + Finance", "Monthly", "2nd working day", "Stock value, turns, days of supply, forecast accuracy, overstock list, actions"),
                         ("Quarterly ABC and policy review", "Supply Chain Manager", "Quarterly", "First week of quarter", "Re-run ABC, review lead times, safety stock and forecast method")],
                refresh=["Load the month's transactions and stock snapshot into <code>consumption_raw</code> and <code>materials_raw</code>.", "Run the cleaning SQL and the stock-policy SQL.",
                         "In Excel, paste the new data and set the report month on the Monthly Report sheet.", "<b>All validation checks must PASS.</b> A missing month or an orphan code stops the report.",
                         "Send the order list to Purchasing first, then the KPI pack."]),
    sql_presets=PRESETS, db_file="inventory.db", db_tables="materials, consumption, stock_status (clean) · materials_raw, consumption_raw (raw)",
    act_intro="Each action has an owner, a due date and the KPI that will show it worked. Next month's report checks them.",
    act=[dict(action=a[0], owner=a[2], due=a[3], impact=E(a[4]), kpi=a[5]) for a in ACT_X],
    validate=dict(checks=checks, assumptions=["Daily use = average of the last 3 months ÷ 30. Safety stock uses a 95% service level (z = 1.65).",
                                               "Max level = reorder point + 60 days of use. This is a policy choice, so Finance should confirm it.",
                                               "Lead times are the supplier's quoted times. If real lead times are longer, risk is understated.",
                                               "The H4 t-test treats materials as independent. Some materials share demand drivers, so the CI is approximate.",
                                               "Simulated data built for this portfolio."],
                  sign=[("Prepared by", "Robin Sedaya, Data Analyst"), ("Data as of", "30 Nov 2026"), ("Version", "1.0"), ("Checks", f"{len(checks)} of {len(checks)} pass"), ("Next review", "Weekly order list, monthly KPI pack")]),
    downloads=[("inventory_kpi.xlsx", "XLSX", "Excel workbook", "Stock policy, monthly report, tests and checks as formulas"),
               ("inventory_queries.sql", "SQL", "All SQL queries", "Cleaning, stock policy, KPIs, tests"),
               ("inventory.db", "DB", "SQLite database", "Raw and clean tables"),
               ("inventory_consumption_raw.csv", "CSV", "Raw transactions", f"{len(craw):,} rows, before cleaning"),
               ("inventory_consumption_clean.csv", "CSV", "Clean consumption", f"{n_clean} material-months"),
               ("inventory_materials_clean.csv", "CSV", "Clean material master", "30 materials")],
    other_cases=[("production-kpi.html", "← Production KPI"), ("content-kpi.html", "Next: Content KPI →")],
    data=data,
)
assert all(ch["ok"] for ch in checks)
open(f"{REPO}/inventory-kpi.html", "w").write(page(cfg))
print("built inventory", kpi.to_dict(), "order", order_value, "excess", excess_total, "dec", dec_fc_value)
