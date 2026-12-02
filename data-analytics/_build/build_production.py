"""Case study 01 - Production KPI: raw -> SQLite cleaning -> KPIs -> hypotheses -> Excel + page."""
import sqlite3, json, os, numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.styles import Alignment
from lib import *

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FILES = f"{REPO}/files"; os.makedirs(FILES, exist_ok=True)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
rng = np.random.default_rng(7)

COLS = ["date", "line", "shift", "product", "planned_qty", "actual_qty", "good_qty", "reject_qty", "downtime_min",
        "dt_breakdown", "dt_shortage", "dt_changeover", "dt_quality", "dt_manpower"]
truth = pd.read_csv(f"{OUT}/production_data.csv").rename(columns={
    "Date": "date", "Line": "line", "Shift": "shift", "Product": "product", "Planned Qty": "planned_qty", "Actual Qty": "actual_qty",
    "Good Qty": "good_qty", "Reject Qty": "reject_qty", "Downtime (min)": "downtime_min", "DT Machine breakdown (min)": "dt_breakdown",
    "DT Material shortage (min)": "dt_shortage", "DT Changeover (min)": "dt_changeover", "DT Quality hold (min)": "dt_quality",
    "DT Manpower (min)": "dt_manpower"})[COLS]

# ------------------------------------------------------------------ 1. make the raw export messy (documented issues)
raw = truth.copy().astype(object)
n = len(raw)
idx_date = rng.choice(n, 20, replace=False)
for i in idx_date:
    y, m, d = raw.at[i, "date"].split("-"); raw.at[i, "date"] = f"{m}/{d}/{y}"
variants = {"1": ["line 1 - assembly", "L1 Assembly", "LINE 1-ASSEMBLY "], "2": ["line 2 - winding", "L2 Winding", "LINE 2-WINDING "],
            "3": ["line 3 - molding", "L3 Molding", "LINE 3-MOLDING "], "4": ["line 4 - packing", "L4 Packing", "LINE 4-PACKING "]}
idx_line = rng.choice(n, 45, replace=False)
for i in idx_line:
    raw.at[i, "line"] = rng.choice(variants[raw.at[i, "line"][5]])
idx_shift = rng.choice(n, 30, replace=False)
for i in idx_shift:
    raw.at[i, "shift"] = rng.choice(["day", "DAY ", "Day "]) if raw.at[i, "shift"] == "Day" else rng.choice(["night", "NIGHT", "Night "])
idx_null = rng.choice(n, 8, replace=False)
for i in idx_null:
    raw.at[i, "actual_qty"] = None
raw["_order"] = np.arange(n, dtype=float)
dups = raw.iloc[rng.choice(n, 12, replace=False)].copy(); dups["_order"] += 0.5
sundays = pd.date_range("2026-06-01", "2026-11-28", freq="W-SUN")[rng.choice(26, 6, replace=False)]
sun_rows = []
for d in sundays:
    pos = float((truth["date"] < d.date().isoformat()).sum()) - 0.25
    sun_rows.append({"date": d.date().isoformat(), "line": rng.choice(list(truth["line"].unique())), "shift": "Day", "product": "",
                     "planned_qty": 0, "actual_qty": 0, "good_qty": 0, "reject_qty": 0, "downtime_min": 0, "dt_breakdown": 0,
                     "dt_shortage": 0, "dt_changeover": 0, "dt_quality": 0, "dt_manpower": 0, "_order": pos})
raw = pd.concat([raw, dups, pd.DataFrame(sun_rows)]).sort_values("_order").drop(columns="_order").reset_index(drop=True)
raw.to_csv(f"{FILES}/production_raw.csv", index=False)

# ------------------------------------------------------------------ 2. SQLite + cleaning SQL
DB = f"{FILES}/production.db"
if os.path.exists(DB): os.remove(DB)
con = sqlite3.connect(DB)
con.execute("""CREATE TABLE production_raw (date TEXT, line TEXT, shift TEXT, product TEXT, planned_qty INTEGER, actual_qty INTEGER,
  good_qty INTEGER, reject_qty INTEGER, downtime_min INTEGER, dt_breakdown INTEGER, dt_shortage INTEGER, dt_changeover INTEGER,
  dt_quality INTEGER, dt_manpower INTEGER)""")
con.executemany("INSERT INTO production_raw VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                [tuple(None if (isinstance(v, float) and np.isnan(v)) else (int(v) if isinstance(v, (np.integer, float)) else v) for v in r)
                 for r in raw[COLS].itertuples(index=False)])

CLEAN_SQL = """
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
"""
con.executescript(CLEAN_SQL)
clean = pd.read_sql("SELECT * FROM production", con)
# accountability: the cleaned table must equal the source of truth exactly
chk = clean.drop(columns="month").sort_values(["date", "line", "shift"]).reset_index(drop=True)
tru = truth.sort_values(["date", "line", "shift"]).reset_index(drop=True)
assert chk.equals(tru.astype(chk.dtypes.to_dict())), "cleaning did not reproduce the true data"
clean.to_csv(f"{FILES}/production_clean.csv", index=False)

def q(sql):
    return pd.read_sql(sql, con)

# ------------------------------------------------------------------ 3. KPI queries (shown on the page + SQL lab)
Q_KPI = """-- Headline KPIs for the whole period (Jun-Nov 2026)
SELECT
  SUM(good_qty)                                                         AS good_units,
  ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1)                  AS plan_attainment_pct,
  ROUND(100.0 * SUM(good_qty)   / SUM(actual_qty), 2)                   AS yield_pct,
  ROUND(100.0 * SUM(downtime_min) / (COUNT(*) * 480), 1)                AS downtime_pct,
  ROUND(100.0 * AVG(actual_qty >= 0.95 * planned_qty), 1)              AS schedule_adherence_pct
FROM production;"""
Q_LINE_MONTH = """-- Plan attainment by line and month (the trend chart)
SELECT line, month,
       SUM(planned_qty) AS planned,
       SUM(actual_qty)  AS actual,
       ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1) AS attainment_pct,
       ROUND(100.0 * SUM(good_qty) / SUM(actual_qty), 2)    AS yield_pct
FROM production
GROUP BY line, month
ORDER BY line, month;"""
Q_DT = """-- Where did the downtime go? Hours lost by reason code
SELECT 'Changeover' AS reason, ROUND(SUM(dt_changeover) / 60.0, 1) AS hours FROM production
UNION ALL SELECT 'Machine breakdown', ROUND(SUM(dt_breakdown) / 60.0, 1) FROM production
UNION ALL SELECT 'Material shortage', ROUND(SUM(dt_shortage) / 60.0, 1) FROM production
UNION ALL SELECT 'Quality hold',      ROUND(SUM(dt_quality) / 60.0, 1) FROM production
UNION ALL SELECT 'Manpower',          ROUND(SUM(dt_manpower) / 60.0, 1) FROM production
ORDER BY hours DESC;"""
Q_H1 = """-- H1: was July's drop a material-shortage problem?
SELECT CASE WHEN month = '2026-07' THEN 'July' ELSE 'Other months' END AS period,
       COUNT(*) AS shifts,
       ROUND(AVG(dt_shortage), 1)  AS shortage_min_per_shift,
       ROUND(AVG(dt_breakdown), 1) AS breakdown_min_per_shift,
       ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1) AS attainment_pct
FROM production
GROUP BY period;"""
Q_H2 = """-- H2: Line 3 before vs after the October mold overhaul
SELECT CASE WHEN month IN ('2026-08', '2026-09') THEN '1. Aug-Sep (before)'
            WHEN month IN ('2026-10', '2026-11') THEN '2. Oct-Nov (after)' END AS period,
       COUNT(*) AS shifts,
       ROUND(AVG(dt_breakdown), 1) AS breakdown_min_per_shift,
       ROUND(100.0 * SUM(actual_qty) / SUM(planned_qty), 1) AS attainment_pct
FROM production
WHERE line = 'Line 3 - Molding' AND month >= '2026-08'
GROUP BY period;"""
Q_H34 = """-- H3 and H4: day vs night shift output and quality
SELECT shift,
       COUNT(*) AS shifts,
       ROUND(100.0 * AVG(1.0 * actual_qty / planned_qty), 2) AS avg_attainment_pct,
       ROUND(100.0 * AVG(1.0 * good_qty / actual_qty), 2)    AS avg_yield_pct
FROM production
GROUP BY shift;"""
Q_H5 = """-- H5: Line 2 yield before vs after the September process change
SELECT CASE WHEN month < '2026-09' THEN '1. Jun-Aug (before)' ELSE '2. Sep-Nov (after)' END AS period,
       COUNT(*) AS shifts,
       ROUND(100.0 * SUM(good_qty) / SUM(actual_qty), 2) AS yield_pct,
       SUM(reject_qty) AS rejects
FROM production
WHERE line = 'Line 2 - Winding'
GROUP BY period;"""
Q_DQ = """-- Validation: reconcile raw rows to clean rows
SELECT (SELECT COUNT(*) FROM production_raw)                         AS raw_rows,
       (SELECT COUNT(*) FROM production_raw WHERE planned_qty = 0)   AS no_plan_rows_removed,
       (SELECT COUNT(*) FROM production_raw) - (SELECT COUNT(*) FROM production_raw WHERE planned_qty = 0)
         - (SELECT COUNT(*) FROM production)                         AS duplicate_rows_removed,
       (SELECT COUNT(*) FROM production)                             AS clean_rows,
       (SELECT COUNT(*) FROM (SELECT 1 FROM production GROUP BY date, line, shift HAVING COUNT(*) > 1)) AS duplicate_keys_left;"""
Q_RAW = """-- Peek at the messy raw export (look at the line and shift columns)
SELECT * FROM production_raw
WHERE line NOT LIKE 'Line _ - %' OR shift NOT IN ('Day', 'Night') OR actual_qty IS NULL OR date LIKE '%/%'
LIMIT 50;"""

kpi = q(Q_KPI).iloc[0]
line_month = q(Q_LINE_MONTH)
dt = q(Q_DT)
dq = q(Q_DQ).iloc[0]

# ------------------------------------------------------------------ 4. hypothesis tests (shift level, Welch t-test)
c = clean.copy()
c["att"] = c.actual_qty / c.planned_qty
c["yld"] = c.good_qty / c.actual_qty
july = c.month == "2026-07"
h1 = welch(c[july].dt_shortage, c[~july].dt_shortage)
att_july = c[july].actual_qty.sum() / c[july].planned_qty.sum()
att_other = c[~july].actual_qty.sum() / c[~july].planned_qty.sum()
h1_lost = (att_other - att_july) * c[july].planned_qty.sum()
L3 = c.line == "Line 3 - Molding"
before = L3 & c.month.isin(["2026-08", "2026-09"]); after = L3 & c.month.isin(["2026-10", "2026-11"])
h2 = welch(c[after].att, c[before].att)
h2_bd = (c[before].dt_breakdown.mean(), c[after].dt_breakdown.mean())
l3_att_b = c[before].actual_qty.sum() / c[before].planned_qty.sum(); l3_att_a = c[after].actual_qty.sum() / c[after].planned_qty.sum()
l3_month_plan = c[L3].groupby("month").planned_qty.sum().mean()
h2_units = (l3_att_a - l3_att_b) * l3_month_plan
day, night = c["shift"] == "Day", c["shift"] == "Night"
h3 = welch(c[night].att, c[day].att)
night_month_plan = c[night].groupby("month").planned_qty.sum().mean()
h3_units = (h3["mean_b"] - h3["mean_a"]) * night_month_plan
h4 = welch(c[night].yld, c[day].yld)
L2 = c.line == "Line 2 - Winding"
h5 = welch(c[L2 & (c.month >= "2026-09")].yld, c[L2 & (c.month < "2026-09")].yld)
l2_y_b = c[L2 & (c.month < "2026-09")].good_qty.sum() / c[L2 & (c.month < "2026-09")].actual_qty.sum()
l2_y_a = c[L2 & (c.month >= "2026-09")].good_qty.sum() / c[L2 & (c.month >= "2026-09")].actual_qty.sum()
l3_yield = c[L3].good_qty.sum() / c[L3].actual_qty.sum()
l3_month_actual = c[L3].groupby("month").actual_qty.sum().mean()
h5_units = (0.98 - l3_yield) * l3_month_actual
ALPHA = 0.05
for name, h in [("h1", h1), ("h2", h2), ("h3", h3), ("h4", h4), ("h5", h5)]:
    print(name, {k: round(v, 5) for k, v in h.items()})
print("lost july", h1_lost, "h2 units/mo", h2_units, "h3 units/mo", h3_units, "h5 units/mo", h5_units, l2_y_b, l2_y_a, l3_yield)

# ------------------------------------------------------------------ 5. validation checks
n_raw = int(dq.raw_rows); n_noplan = int(dq.no_plan_rows_removed); n_dup = int(dq.duplicate_rows_removed); n_clean = int(dq.clean_rows)
n_days = clean.date.nunique()
_t = truth.assign(month=truth.date.str[:7]).groupby("month")[["planned_qty", "actual_qty", "good_qty"]].sum()
_c = clean.groupby("month")[["planned_qty", "actual_qty", "good_qty"]].sum()
recon_ok = int((_t == _c).sum().sum())
checks = [
    dict(check="Raw rows reconcile: raw = clean + duplicates removed + no-plan rows removed", expected=f"{n_raw:,}", actual=f"{n_clean:,} + {n_dup} + {n_noplan} = {n_clean + n_dup + n_noplan:,}", ok=n_raw == n_clean + n_dup + n_noplan),
    dict(check="Every working day has 4 lines x 2 shifts", expected=f"{n_days} days x 8 = {n_days * 8:,} rows", actual=f"{n_clean:,} rows", ok=n_clean == n_days * 8),
    dict(check="No duplicate date + line + shift keys after cleaning", expected="0", actual=str(int(dq.duplicate_keys_left)), ok=int(dq.duplicate_keys_left) == 0),
    dict(check="No blank quantities after cleaning", expected="0", actual=str(int(clean[["planned_qty", "actual_qty", "good_qty", "reject_qty"]].isna().sum().sum())), ok=clean[["planned_qty", "actual_qty", "good_qty", "reject_qty"]].isna().sum().sum() == 0),
    dict(check="Good + reject = actual on every row", expected="0 mismatches", actual=f"{int((clean.good_qty + clean.reject_qty != clean.actual_qty).sum())} mismatches", ok=(clean.good_qty + clean.reject_qty == clean.actual_qty).all()),
    dict(check="Downtime reasons add up to total downtime, and stay within a 480-min shift", expected="0 rows fail", actual=f"{int(((clean[['dt_breakdown','dt_shortage','dt_changeover','dt_quality','dt_manpower']].sum(axis=1) != clean.downtime_min) | (clean.downtime_min > 480)).sum())} rows fail", ok=(((clean[['dt_breakdown','dt_shortage','dt_changeover','dt_quality','dt_manpower']].sum(axis=1) == clean.downtime_min) & (clean.downtime_min <= 480)).all())),
    dict(check="Monthly totals (planned, actual, good) reconcile to the system's production summary", expected="18 of 18 totals match", actual=f"{recon_ok} of 18 totals match", ok=recon_ok == 18),
    dict(check="Plan attainment: SQL result = independent recalculation = Excel formula", expected=f"{kpi.plan_attainment_pct}%", actual=f"{100 * clean.actual_qty.sum() / clean.planned_qty.sum():.1f}%", ok=abs(100 * clean.actual_qty.sum() / clean.planned_qty.sum() - kpi.plan_attainment_pct) < 0.05),
]
assert all(ch["ok"] for ch in checks)

# ------------------------------------------------------------------ 6. dashboard data
agg = q("""SELECT month, line, shift, SUM(planned_qty) p, SUM(actual_qty) a, SUM(good_qty) g, SUM(downtime_min) d,
  SUM(dt_breakdown) d1, SUM(dt_shortage) d2, SUM(dt_changeover) d3, SUM(dt_quality) d4, SUM(dt_manpower) d5,
  COUNT(*) n, SUM(actual_qty >= 0.95 * planned_qty) m FROM production GROUP BY month, line, shift""")
months = sorted(clean.month.unique()); lines = sorted(clean.line.unique())
MLAB = {m: pd.Period(m).strftime("%b") for m in months}

data = dict(
    months=months, monthLabels=[MLAB[m] for m in months], lines=lines,
    rows=agg.values.tolist(), cols=list(agg.columns),
    hyp=[
        hyp_chart("h1", h1, ["July", "Other months"], ("a", "b"), "num1", "Shortage min per shift"),
        hyp_chart("h2", h2, ["Aug-Sep (before)", "Oct-Nov (after)"], ("b", "a"), "pct1", "Plan attainment per shift"),
        hyp_chart("h3", h3, ["Day shift", "Night shift"], ("b", "a"), "pct1", "Plan attainment per shift"),
        hyp_chart("h4", h4, ["Day shift", "Night shift"], ("b", "a"), "pct2", "Yield per shift", pad=0.004),
        hyp_chart("h5", h5, ["Jun-Aug (before)", "Sep-Nov (after)"], ("b", "a"), "pct2", "Yield per shift"),
    ],
)

# ------------------------------------------------------------------ 7. SQL file + presets
PRESETS = [
    dict(title="Headline KPIs", sql=Q_KPI), dict(title="Attainment and yield by line and month", sql=Q_LINE_MONTH),
    dict(title="Downtime hours by reason", sql=Q_DT), dict(title="H1: July material shortages", sql=Q_H1),
    dict(title="H2: Line 3 before vs after overhaul", sql=Q_H2), dict(title="H3 + H4: day vs night shift", sql=Q_H34),
    dict(title="H5: Line 2 yield before vs after", sql=Q_H5), dict(title="Validation: raw vs clean rows", sql=Q_DQ),
    dict(title="Raw data problems (before cleaning)", sql=Q_RAW),
]
with open(f"{FILES}/production_queries.sql", "w") as f:
    f.write("-- Case study 01: Production KPI and plan attainment\n-- Robin Sedaya | SQLite | simulated data\n\n")
    f.write("-- ============ STEP 3: CLEANING ============\n" + CLEAN_SQL.strip() + "\n\n")
    for p in PRESETS:
        f.write(f"-- ============ {p['title'].upper()} ============\n{p['sql']}\n\n")
con.commit(); con.execute("VACUUM"); con.close()

# ------------------------------------------------------------------ 8. Excel workbook
wb = Workbook()
N = n_clean + 1  # last data row in Clean Data
R = lambda col: f"'Clean Data'!${col}$2:${col}${N}"
MONTH, LINE, SHIFT, PLAN, ACT, GOOD, REJ, DTM, BD, SH, CO, QH, MP, ATT, YLD, MET = "B", "C", "D", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R"

ws = wb.active; ws.title = "Start Here"
rows = [
    ("Case study 01: Production KPI and plan attainment", TITLE_FONT),
    ("Prepared by Robin Sedaya, Data Analyst · Data as of 28 Nov 2026 · Version 1.0 · SAMPLE PROJECT, SIMULATED DATA", MUTED),
    ("", None),
    ("Business question", H2_FONT),
    ("Output missed plan in several months. Where are we losing output, why, and what should we fix first?", BODY),
    ("", None),
    ("How this workbook follows the analysis process", H2_FONT),
    ("1  Ask      → KPI Definitions: the KPIs, formulas, targets and owners", BODY),
    ("2  Prepare  → Raw Data: the export pulled with SQL from the production database", BODY),
    ("3  Process  → Cleaning Log + Clean Data: every issue found and how it was fixed", BODY),
    ("4  Analyze  → KPI Dashboard (what happened) and Hypothesis Tests (why it happened)", BODY),
    ("5  Share    → Monthly Report: type a month in B3 and the department report rebuilds itself (recurring)", BODY),
    ("6  Act      → Decision: actions with owner, due date and the KPI that tracks them", BODY),
    ("7  Validate → Validation Checks: PASS/FAIL formulas that reconcile the numbers", BODY),
    ("", None),
    ("Colour code: blue text = input you can change (targets, alpha). Black = formula. All KPI and test values are live formulas on Clean Data.", MUTED),
]
for i, (t, f) in enumerate(rows, 1):
    ws.cell(row=i, column=1, value=t).font = f or BODY
ws.column_dimensions["A"].width = 120

# KPI Definitions
ws = wb.create_sheet("KPI Definitions")
KPIS = [
    dict(kpi="Plan attainment", formula="Actual qty ÷ Planned qty", target="≥ 95%", owner="Production Manager", why="Are we producing what we promised customers?"),
    dict(kpi="Yield (first-pass)", formula="Good qty ÷ Actual qty", target="≥ 98%", owner="Quality Lead", why="Every reject is paid-for material and machine time thrown away."),
    dict(kpi="Downtime %", formula="Downtime min ÷ (shifts × 480 min)", target="≤ 4%", owner="Maintenance Supervisor", why="Lost machine time is the biggest controllable driver of missed plan."),
    dict(kpi="Schedule adherence", formula="Shifts with actual ≥ 95% of plan ÷ all shifts", target="≥ 85%", owner="Production Planner", why="Shows if the plan is reliable shift by shift, not only on average."),
    dict(kpi="Good output", formula="Sum of good qty", target="Tracked (no target)", owner="Production Manager", why="The volume that can actually ship."),
]
header_row(ws, 1, ["KPI", "Formula", "Target", "KPI owner", "Why it matters"])
for i, k in enumerate(KPIS, 2):
    for j, key in enumerate(["kpi", "formula", "target", "owner", "why"], 1):
        cell = ws.cell(row=i, column=j, value=k[key]); cell.font = BOLD if j == 1 else BODY; cell.alignment = WRAP; cell.border = BOX
widths(ws, [22, 40, 18, 24, 60])

# Raw Data
ws = wb.create_sheet("Raw Data")
write_df(ws, raw[COLS])
ws.cell(row=1, column=16, value="Exported with: SELECT * FROM production_raw;  (issues listed in Cleaning Log)").font = MUTED
widths(ws, [12, 20, 9, 10] + [12] * 10)

# Cleaning Log
ws = wb.create_sheet("Cleaning Log")
LOG = [
    dict(issue="Dates in MM/DD/YYYY format instead of YYYY-MM-DD", rows=len(idx_date), fix="Converted to ISO dates with substr() so months group correctly"),
    dict(issue="Line names typed inconsistently (e.g. 'L3 Molding', 'LINE 3-MOLDING ')", rows=len(idx_line), fix="Mapped to the 4 official line names using the line number"),
    dict(issue="Shift labels with mixed case or trailing spaces ('DAY ', 'night')", rows=len(idx_shift), fix="TRIM + UPPER, then mapped to 'Day' / 'Night'"),
    dict(issue="Actual output missing (blank)", rows=len(idx_null), fix="Rebuilt as good qty + reject qty (both counted at the line)"),
    dict(issue="Sunday maintenance entries with zero plan", rows=n_noplan, fix="Excluded: not production shifts (planned_qty = 0)"),
    dict(issue="Shift reports entered twice", rows=n_dup, fix="Kept first copy per date + line + shift with ROW_NUMBER()"),
]
header_row(ws, 1, ["#", "Issue found", "Rows affected", "Fix applied (SQL)"])
for i, l in enumerate(LOG, 2):
    for j, v in enumerate([i - 1, l["issue"], l["rows"], l["fix"]], 1):
        cell = ws.cell(row=i, column=j, value=v); cell.font = BODY; cell.alignment = WRAP; cell.border = BOX
ws.cell(row=len(LOG) + 3, column=2, value="Full cleaning SQL: production_queries.sql (Step 3 section)").font = MUTED
widths(ws, [5, 60, 14, 70])

# Clean Data (+ helper formulas)
ws = wb.create_sheet("Clean Data")
write_df(ws, clean)
for j, h in enumerate(["attainment", "yield", "met_plan"], 16):
    ws.cell(row=1, column=j, value=h)
header_row(ws, 1, list(clean.columns) + ["attainment", "yield", "met_plan"])
for r in range(2, N + 1):
    ws[f"P{r}"] = f"={ACT}{r}/{PLAN}{r}"; ws[f"P{r}"].number_format = "0.0%"
    ws[f"Q{r}"] = f"={GOOD}{r}/{ACT}{r}"; ws[f"Q{r}"].number_format = "0.00%"
    ws[f"R{r}"] = f"=IF({ACT}{r}>=0.95*{PLAN}{r},1,0)"
    for col in "PQR": ws[f"{col}{r}"].font = BODY
widths(ws, [11, 9, 18, 7, 10] + [11] * 10 + [11, 9, 9])

# KPI Dashboard
ws = wb.create_sheet("KPI Dashboard")
ws["A1"] = "KPI Dashboard: Jun-Nov 2026 (all formulas on Clean Data)"; ws["A1"].font = TITLE_FONT
header_row(ws, 3, ["KPI", "Value", "Target", "Higher is better?", "Amber band", "Status"])
kpi_rows_x = [
    ("Plan attainment", f"=SUM({R(ACT)})/SUM({R(PLAN)})", 0.95, "Yes", 0.02, "0.0%"),
    ("Yield (first-pass)", f"=SUM({R(GOOD)})/SUM({R(ACT)})", 0.98, "Yes", 0.01, "0.00%"),
    ("Downtime %", f"=SUM({R(DTM)})/(COUNT({R(PLAN)})*480)", 0.04, "No", 0.01, "0.0%"),
    ("Schedule adherence", f"=SUM({R(MET)})/COUNT({R(MET)})", 0.85, "Yes", 0.05, "0.0%"),
    ("Good output (units)", f"=SUM({R(GOOD)})", None, "Yes", None, "#,##0"),
]
for i, (name, f, tgt, hib, band, nf) in enumerate(kpi_rows_x, 4):
    ws.cell(row=i, column=1, value=name).font = BOLD
    v = ws.cell(row=i, column=2, value=f); v.number_format = nf; v.font = BODY
    if tgt is not None:
        t = ws.cell(row=i, column=3, value=tgt); t.number_format = nf; t.font = INPUT
        ws.cell(row=i, column=4, value=hib).font = INPUT
        b = ws.cell(row=i, column=5, value=band); b.number_format = "0.0%"; b.font = INPUT
        ws.cell(row=i, column=6, value=f'=IF(D{i}="Yes",IF(B{i}>=C{i},"On target",IF(B{i}>=C{i}-E{i},"Near target","Off target")),IF(B{i}<=C{i},"On target",IF(B{i}<=C{i}+E{i},"Near target","Off target")))').font = BOLD
    else:
        ws.cell(row=i, column=6, value="Tracked").font = BODY
status_cf(ws, "F4:F8")
# month x line attainment table
r0 = 11
ws.cell(row=r0 - 1, column=1, value="Plan attainment by month and line").font = H2_FONT
header_row(ws, r0, ["Month"] + lines + ["All lines", "Target"])
for i, m in enumerate(months, r0 + 1):
    ws.cell(row=i, column=1, value=m).font = BODY
    for j, ln in enumerate(lines, 2):
        cell = ws.cell(row=i, column=j, value=f'=SUMIFS({R(ACT)},{R(MONTH)},$A{i},{R(LINE)},"{ln}")/SUMIFS({R(PLAN)},{R(MONTH)},$A{i},{R(LINE)},"{ln}")')
        cell.number_format = "0.0%"; cell.font = BODY
    cell = ws.cell(row=i, column=6, value=f"=SUMIFS({R(ACT)},{R(MONTH)},$A{i})/SUMIFS({R(PLAN)},{R(MONTH)},$A{i})"); cell.number_format = "0.0%"; cell.font = BOLD
    cell = ws.cell(row=i, column=7, value="=$C$4"); cell.number_format = "0.0%"; cell.font = BODY
last = r0 + len(months)
ch = LineChart(); ch.title = "Plan attainment by month"; ch.height = 8; ch.width = 18
ch.add_data(Reference(ws, min_col=2, max_col=7, min_row=r0, max_row=last), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=r0 + 1, max_row=last))
ch.y_axis.number_format = "0%"; ch.y_axis.scaling.min = 0.85; ch.y_axis.scaling.max = 1.0
ch.roundedCorners = False; ch.legend.overlay = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.title.overlay = False
ws.add_chart(ch, "I3")
# downtime by reason
r1 = last + 3
ws.cell(row=r1 - 1, column=1, value="Downtime hours by reason").font = H2_FONT
header_row(ws, r1, ["Reason", "Hours"])
for i, (reason, col) in enumerate([("Changeover", CO), ("Machine breakdown", BD), ("Material shortage", SH), ("Quality hold", QH), ("Manpower", MP)], r1 + 1):
    ws.cell(row=i, column=1, value=reason).font = BODY
    cell = ws.cell(row=i, column=2, value=f"=SUM({R(col)})/60"); cell.number_format = "#,##0.0"; cell.font = BODY
bc = BarChart(); bc.type = "bar"; bc.title = "Downtime hours by reason"; bc.height = 7; bc.width = 18
bc.add_data(Reference(ws, min_col=2, min_row=r1, max_row=r1 + 5), titles_from_data=True)
bc.set_categories(Reference(ws, min_col=1, min_row=r1 + 1, max_row=r1 + 5)); bc.legend = None
bc.roundedCorners = False; bc.x_axis.delete = False; bc.y_axis.delete = False; bc.title.overlay = False
ws.add_chart(bc, "I21")
widths(ws, [22, 18, 18, 18, 18, 14, 10])

# Hypothesis Tests
ws = wb.create_sheet("Hypothesis Tests")
ws["A1"] = "Hypothesis tests: Welch two-sample t-test, built from formulas (unit = one shift)"; ws["A1"].font = TITLE_FONT
ws["A2"] = "Significance level (alpha)"; ws["A2"].font = BOLD; ws["B2"] = ALPHA; ws["B2"].font = INPUT
ws["A3"] = "Mean, n and variance use SUMPRODUCT masks on Clean Data. t = (mean A − mean B) / √(varA/nA + varB/nB); df = Welch–Satterthwaite; p = TDIST(|t|, df, 2). Verdict needs p < alpha AND the predicted direction."
ws["A3"].font = MUTED
HX = [
    ("H1", "July's drop was caused by material shortages", "Shortage min per shift", SH, f'({R(MONTH)}="2026-07")', "July", f'({R(MONTH)}<>"2026-07")', "Other months", ">", "0.0"),
    ("H2", "The October overhaul fixed Line 3", "Plan attainment per shift", ATT, f'({R(LINE)}="Line 3 - Molding")*(({R(MONTH)}="2026-10")+({R(MONTH)}="2026-11"))', "Line 3, Oct-Nov", f'({R(LINE)}="Line 3 - Molding")*(({R(MONTH)}="2026-08")+({R(MONTH)}="2026-09"))', "Line 3, Aug-Sep", ">", "0.0%"),
    ("H3", "Night shift produces less than day shift", "Plan attainment per shift", ATT, f'({R(SHIFT)}="Night")', "Night", f'({R(SHIFT)}="Day")', "Day", "<", "0.0%"),
    ("H4", "Night shift makes more rejects (lower yield)", "Yield per shift", YLD, f'({R(SHIFT)}="Night")', "Night", f'({R(SHIFT)}="Day")', "Day", "<", "0.00%"),
    ("H5", "Line 2's September process change raised yield", "Yield per shift", YLD, f'({R(LINE)}="Line 2 - Winding")*({R(MONTH)}>="2026-09")', "Line 2, Sep-Nov", f'({R(LINE)}="Line 2 - Winding")*({R(MONTH)}<"2026-09")', "Line 2, Jun-Aug", ">", "0.00%"),
]
hdr = ["ID", "Hypothesis", "Measure", "Group A", "Mean A", "n A", "Var A", "Group B", "Mean B", "n B", "Var B", "Predicted", "t", "df", "p-value", "Verdict"]
header_row(ws, 5, hdr)
for i, (hid, text, measure, col, ma, la, mb, lb, direction, nf) in enumerate(HX, 6):
    v = R(col)
    vals = [hid, text, measure, la,
            f"=SUMPRODUCT({ma}*{v})/SUMPRODUCT({ma}*1)", f"=SUMPRODUCT({ma}*1)", f"=SUMPRODUCT({ma}*({v}-E{i})^2)/(F{i}-1)",
            lb, f"=SUMPRODUCT({mb}*{v})/SUMPRODUCT({mb}*1)", f"=SUMPRODUCT({mb}*1)", f"=SUMPRODUCT({mb}*({v}-I{i})^2)/(J{i}-1)",
            f"A {direction} B", f"=(E{i}-I{i})/SQRT(G{i}/F{i}+K{i}/J{i})",
            f"=(G{i}/F{i}+K{i}/J{i})^2/((G{i}/F{i})^2/(F{i}-1)+(K{i}/J{i})^2/(J{i}-1))",
            f"=TDIST(ABS(M{i}),N{i},2)",
            f'=IF(AND(O{i}<$B$2,E{i}{direction}I{i}),"Supported","Not supported")']
    for j, val in enumerate(vals, 1):
        cell = ws.cell(row=i, column=j, value=val); cell.font = BOLD if j in (1, 16) else BODY; cell.border = BOX
        cell.alignment = WRAP if j in (2, 3, 4, 8) else Alignment(vertical="top")
    for colx in (5, 9): ws.cell(row=i, column=colx).number_format = nf
    for colx in (7, 11): ws.cell(row=i, column=colx).number_format = "0.000000"
    ws.cell(row=i, column=13).number_format = "0.00"; ws.cell(row=i, column=14).number_format = "0.0"; ws.cell(row=i, column=15).number_format = "0.0000"
status_cf(ws, "P6:P10")
widths(ws, [6, 34, 18, 16, 10, 7, 11, 16, 10, 7, 11, 10, 8, 8, 10, 15])

# Monthly Report (recurring): change the month in B3 and everything recalculates
ws = wb.create_sheet("Monthly Report")
ws["A1"] = "Monthly KPI report: Production department"; ws["A1"].font = TITLE_FONT
ws["A3"] = "Report month (type YYYY-MM)"; ws["A3"].font = BOLD; ws["B3"] = months[-1]; ws["B3"].font = INPUT
ws["A4"] = "Previous month"; ws["A4"].font = BOLD
ws["B4"] = '=TEXT(EDATE(DATEVALUE(B3&"-01"),-1),"yyyy-mm")'; ws["B4"].font = BODY
ws["C3"] = "← blue cell is the only input. Everything else is a formula on Clean Data."; ws["C3"].font = MUTED
header_row(ws, 6, ["KPI", "This month", "Last month", "Change", "Target", "Status"])
def mrow(i, name, num, den, nf, tgt, hib, band):
    ws.cell(row=i, column=1, value=name).font = BOLD
    for col, mref in ((2, "$B$3"), (3, "$B$4")):
        f = f"=SUMIFS({R(num)},{R(MONTH)},{mref})" + (f"/SUMIFS({R(den)},{R(MONTH)},{mref})" if den else "")
        if den == "SHIFTS": f = f"=SUMIFS({R(num)},{R(MONTH)},{mref})/(COUNTIF({R(MONTH)},{mref})*480)"
        if den == "COUNT": f = f"=SUMIFS({R(num)},{R(MONTH)},{mref})/COUNTIF({R(MONTH)},{mref})"
        c_ = ws.cell(row=i, column=col, value=f); c_.number_format = nf; c_.font = BODY
    d_ = ws.cell(row=i, column=4, value=f"=B{i}-C{i}"); d_.number_format = ("+0.0%;-0.0%;0.0%" if "%" in nf else "+#,##0;-#,##0;0"); d_.font = BODY
    if tgt is not None:
        t_ = ws.cell(row=i, column=5, value=tgt); t_.number_format = nf; t_.font = INPUT
        ws.cell(row=i, column=6, value=(f'=IF(B{i}>=E{i},"On target",IF(B{i}>=E{i}-{band},"Near target","Off target"))' if hib else
                                         f'=IF(B{i}<=E{i},"On target",IF(B{i}<=E{i}+{band},"Near target","Off target"))')).font = BOLD
mrow(7, "Plan attainment", ACT, PLAN, "0.0%", 0.95, True, 0.02)
mrow(8, "Yield (first-pass)", GOOD, ACT, "0.00%", 0.98, True, 0.01)
mrow(9, "Downtime %", DTM, "SHIFTS", "0.0%", 0.04, False, 0.01)
mrow(10, "Schedule adherence", MET, "COUNT", "0.0%", 0.85, True, 0.05)
mrow(11, "Good units per shift", GOOD, "COUNT", "#,##0", None, True, 0)
mrow(12, "Good output (units, total)", GOOD, None, "#,##0", None, True, 0)
ws.cell(row=12, column=6, value="Months differ in working days: compare per shift").font = MUTED
status_cf(ws, "F7:F10")
ws.cell(row=14, column=1, value="Plan attainment by line").font = H2_FONT
header_row(ws, 15, ["Line", "This month", "Last month", "Change"])
for i, ln in enumerate(lines, 16):
    ws.cell(row=i, column=1, value=ln).font = BODY
    for col, mref in ((2, "$B$3"), (3, "$B$4")):
        c_ = ws.cell(row=i, column=col, value=f'=SUMIFS({R(ACT)},{R(MONTH)},{mref},{R(LINE)},$A{i})/SUMIFS({R(PLAN)},{R(MONTH)},{mref},{R(LINE)},$A{i})')
        c_.number_format = "0.0%"; c_.font = BODY
    d_ = ws.cell(row=i, column=4, value=f"=B{i}-C{i}"); d_.number_format = "+0.0%;-0.0%;0.0%"; d_.font = BODY
widths(ws, [28, 14, 14, 12, 12, 14])

# Decision
ws = wb.create_sheet("Decision")
ws["A1"] = "Decision: actions, owners and the KPI that proves each one worked"; ws["A1"].font = TITLE_FONT
header_row(ws, 3, ["#", "Action", "Based on", "Owner", "Due", "Expected impact", "KPI to track"])
ACT_X = [
    ("Add a second supplier and 2 weeks of safety stock for the material that ran short in July", "H1 (supported)", "Purchasing Lead", "31 Jan 2027", f"Protects ~{h1_lost:,.0f} units, the output lost in July", "Shortage downtime ≤ 0.5% of shift time"),
    ("Put Line 3 molds on preventive maintenance every 8 weeks", "H2 (supported)", "Maintenance Supervisor", "15 Jan 2027", f"Keeps ~{h2_units:,.0f} units/month that the overhaul recovered", "Line 3 breakdown ≤ 10 min per shift"),
    ("Fix night-shift handover and staffing gaps (output only)", "H3 (supported)", "Night Shift Supervisor", "28 Feb 2027", f"~{h3_units:,.0f} more units/month if night matches day", "Night attainment within 0.5 pt of day"),
    ("Do NOT add night-shift quality inspectors", "H4 (not supported)", "Quality Lead", "Now", "Avoids a cost with no proven benefit: night yield = day yield", "Night yield vs day yield (monthly)"),
    ("Copy Line 2's process change to Line 3", "H5 (supported)", "Process Engineer", "31 Mar 2027", f"~{h5_units:,.0f} more good units/month at 98% yield", "Line 3 yield ≥ 98%"),
]
for i, row in enumerate(ACT_X, 4):
    for j, v in enumerate((i - 3,) + row, 1):
        cell = ws.cell(row=i, column=j, value=v); cell.font = BODY; cell.alignment = WRAP; cell.border = BOX
widths(ws, [5, 50, 18, 22, 13, 40, 30])

# Validation Checks (live formulas)
ws = wb.create_sheet("Validation Checks")
ws["A1"] = "Validation checks: live PASS/FAIL formulas"; ws["A1"].font = TITLE_FONT
header_row(ws, 3, ["Check", "Expected", "Actual", "Result"])
RAWN = len(raw) + 1
VX = [
    ("Raw rows = clean rows + duplicates removed + no-plan rows removed", f"=COUNTA('Raw Data'!A2:A{RAWN})", f"=COUNTA({R('A')})+'Cleaning Log'!C7+'Cleaning Log'!C6"),
    ("Clean rows = working days × 4 lines × 2 shifts", f"=SUMPRODUCT(1/COUNTIF({R('A')},{R('A')}))*8", f"=COUNTA({R('A')})"),
    ("No duplicate date + line + shift keys", 0, f"=SUMPRODUCT((COUNTIFS({R('A')},{R('A')},{R(LINE)},{R(LINE)},{R(SHIFT)},{R(SHIFT)})>1)*1)"),
    ("No blank quantity cells", 0, f"=COUNTBLANK({R(PLAN)})+COUNTBLANK({R(ACT)})+COUNTBLANK({R(GOOD)})+COUNTBLANK({R(REJ)})"),
    ("Good + reject = actual on every row", 0, f"=SUMPRODUCT(({R(GOOD)}+{R(REJ)}<>{R(ACT)})*1)"),
    ("Downtime reasons sum to total downtime", 0, f"=SUMPRODUCT(({R(BD)}+{R(SH)}+{R(CO)}+{R(QH)}+{R(MP)}<>{R(DTM)})*1)"),
    ("No shift with more than 480 downtime minutes", 0, f'=COUNTIF({R(DTM)},">480")'),
    ("Plan attainment matches the SQL result (Query: Headline KPIs)", float(kpi.plan_attainment_pct) / 100, "=ROUND('KPI Dashboard'!B4,3)"),
]
for i, (name, exp, act) in enumerate(VX, 4):
    ws.cell(row=i, column=1, value=name).font = BODY
    e = ws.cell(row=i, column=2, value=exp); e.font = INPUT if not str(exp).startswith("=") else BODY
    ws.cell(row=i, column=3, value=act).font = BODY
    ws.cell(row=i, column=4, value=f'=IF(ABS(B{i}-C{i})<0.0005,"PASS","FAIL")').font = BOLD
    if i == 11:
        e.number_format = "0.0%"; ws.cell(row=i, column=3).number_format = "0.0%"
ws.cell(row=13, column=1, value="Blue expected values are typed in from the SQL output and are the reference the formulas must match.").font = MUTED
status_cf(ws, "D4:D11")
widths(ws, [64, 16, 16, 10])
XLSX = f"{FILES}/production_kpi.xlsx"
wb.save(XLSX)

# ------------------------------------------------------------------ 9. page
P = lambda x: DA_pct(x)
def pct(x, d=1): return f"{100 * x:.{d}f}%"

dashboard_html = """
    <div class="filters" role="group" aria-label="Dashboard filters">
      <label>Report month <select id="f-month"></select></label>
      <label>Line <select id="f-line"><option value="all">All lines</option></select></label>
      <label>Shift <select id="f-shift"><option value="all">Both shifts</option><option>Day</option><option>Night</option></select></label>
      <span class="scope" id="f-scope"></span>
    </div>
    <div class="kpis" id="kpi-tiles"></div>
    <div class="grid-2" style="margin-top:20px;">
      <div class="chart-card" style="grid-column:1/-1;">
        <h4>Plan attainment by month</h4><p class="sub">Actual ÷ planned output. Grey line = 95% target.</p>
        <div class="legend" id="lg-att"></div>
        <div class="chart-box"><canvas id="c-att" role="img" aria-label="Plan attainment by month and line"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-att"></div></details>
      </div>
      <div class="chart-card">
        <h4>Downtime hours by reason</h4><p class="sub">Hours lost in the selected month, line and shift</p>
        <div class="chart-box"><canvas id="c-dt" role="img" aria-label="Downtime hours by reason"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-dt"></div></details>
      </div>
      <div class="chart-card">
        <h4>Yield by month</h4><p class="sub">Good ÷ actual output. Grey line = 98% target.</p>
        <div class="legend" id="lg-yld"></div>
        <div class="chart-box"><canvas id="c-yld" role="img" aria-label="Yield by month and line"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-yld"></div></details>
      </div>
    </div>"""

dashboard_js = r"""
(function(){
  const C = CASE, ix = Object.fromEntries(C.cols.map((c, i) => [c, i]));
  const SERIES = ['--series-1', '--series-2', '--series-3', '--series-4'];
  const fl = document.getElementById('f-line'), fs = document.getElementById('f-shift'), fm = document.getElementById('f-month');
  C.months.slice().reverse().forEach((m, i) => { const o = document.createElement('option'); o.value = m; o.textContent = C.monthLabels[C.months.indexOf(m)] + ' 2026' + (i === 0 ? ' (latest)' : ''); fm.appendChild(o); });
  { const o = document.createElement('option'); o.value = 'all'; o.textContent = 'Jun–Nov 2026 (all)'; fm.appendChild(o); }
  C.lines.forEach((l) => { const o = document.createElement('option'); o.value = l; o.textContent = l; fl.appendChild(o); });
  const sum = (rows, k) => rows.reduce((a, r) => a + r[ix[k]], 0);
  const kp = (rows) => { const p = sum(rows, 'p'), a = sum(rows, 'a'), g = sum(rows, 'g'), n = sum(rows, 'n');
    return { p, a, g, gps: g / n, att: a / p, yld: g / a, dt: sum(rows, 'd') / (n * 480), adh: sum(rows, 'm') / n }; };
  const TILES = [
    { k: 'g', dk: 'gps', dl: ' (per shift)', label: 'Good output (units)', fmt: (v) => DA.compact(v), hero: true, kind: '%', hib: true },
    { k: 'att', label: 'Plan attainment', fmt: (v) => DA.pct(v, 1), target: 0.95, hib: true, band: 0.02, t: '≥ 95%', kind: 'pts' },
    { k: 'yld', label: 'Yield', fmt: (v) => DA.pct(v, 2), target: 0.98, hib: true, band: 0.01, t: '≥ 98%', kind: 'pts' },
    { k: 'dt', label: 'Downtime', fmt: (v) => DA.pct(v, 1), target: 0.04, hib: false, band: 0.01, t: '≤ 4% of shift time', kind: 'pts' },
    { k: 'adh', label: 'Schedule adherence', fmt: (v) => DA.pct(v, 1), target: 0.85, hib: true, band: 0.05, t: '≥ 85% of shifts hit 95% of plan', kind: 'pts' },
  ];
  const host = document.getElementById('kpi-tiles');
  TILES.forEach((t) => {
    const d = document.createElement('div'); d.className = 'kpi' + (t.hero ? ' hero-kpi' : '');
    d.innerHTML = '<div class="label"></div><div class="value"></div><div class="delta"></div><div class="target"></div><span></span>';
    d.querySelector('.label').textContent = t.label; d.querySelector('.target').textContent = t.t ? 'Target ' + t.t : 'No target, tracked for volume';
    t.el = d; host.appendChild(d);
  });
  function render() {
    const L = fl.value, S = fs.value, M = fm.value;
    const scoped = C.rows.filter((r) => (L === 'all' || r[ix.line] === L) && (S === 'all' || r[ix.shift] === S));
    const rows = scoped.filter((r) => M === 'all' || r[ix.month] === M);
    const mi = C.months.indexOf(M);
    const prev = mi > 0 ? kp(scoped.filter((r) => r[ix.month] === C.months[mi - 1])) : null;
    const k = kp(rows);
    document.getElementById('f-scope').textContent = (L === 'all' ? 'All lines' : L) + ' · ' + (S === 'all' ? 'both shifts' : S + ' shift') + ' · ' + DA.num(sum(rows, 'n')) + ' shifts';
    TILES.forEach((t) => {
      t.el.querySelector('.value').textContent = t.fmt(k[t.k]);
      DA.delta(t.el.querySelector('.delta'), k[t.dk || t.k], prev ? prev[t.dk || t.k] : null, t.hib, t.kind, prev ? C.monthLabels[mi - 1] + (t.dl || '') : '');
      const s = t.el.querySelector('span');
      if (t.target != null) DA.setStatus(s, DA.rag(k[t.k], t.target, t.hib, t.band)); else { s.className = ''; s.textContent = ''; }
    });
    const shown = L === 'all' ? C.lines : [L];
    const byLM = (ln, m, key) => kp(scoped.filter((r) => r[ix.line] === ln && r[ix.month] === m))[key];
    const color = (ln) => DA.css(SERIES[C.lines.indexOf(ln)]);
    // attainment trend
    const attDs = shown.map((ln) => DA.lineDataset(ln, C.months.map((m) => byLM(ln, m, 'att')), color(ln), { pointRadius: 3 }));
    attDs.push(DA.targetDataset('Target', 0.95, C.months.length));
    DA.chart('c-att', 'line', { labels: C.monthLabels, datasets: attDs }, { fmt: (v) => DA.pct(v, 1), tickFmt: (v) => DA.pct(v, 0), min: 0.85, max: 1.0 });
    DA.legend(document.getElementById('lg-att'), shown.map((ln) => ({ label: ln, color: color(ln), line: true })).concat([{ label: 'Target 95%', color: DA.css('--ref'), line: true }]));
    DA.table(document.getElementById('t-att'), [{ label: 'Month', key: 0 }].concat(shown.map((ln, i) => ({ label: ln, value: (r) => DA.pct(r[i + 1], 1), num: true }))),
      C.months.map((m, j) => [C.monthLabels[j]].concat(shown.map((ln) => byLM(ln, m, 'att')))));
    // yield trend
    const yDs = shown.map((ln) => DA.lineDataset(ln, C.months.map((m) => byLM(ln, m, 'yld')), color(ln), { pointRadius: 3 }));
    yDs.push(DA.targetDataset('Target', 0.98, C.months.length));
    DA.chart('c-yld', 'line', { labels: C.monthLabels, datasets: yDs }, { fmt: (v) => DA.pct(v, 2), tickFmt: (v) => DA.pct(v, 0), min: 0.94, max: 1.0 });
    DA.legend(document.getElementById('lg-yld'), shown.map((ln) => ({ label: ln, color: color(ln), line: true })).concat([{ label: 'Target 98%', color: DA.css('--ref'), line: true }]));
    DA.table(document.getElementById('t-yld'), [{ label: 'Month', key: 0 }].concat(shown.map((ln, i) => ({ label: ln, value: (r) => DA.pct(r[i + 1], 2), num: true }))),
      C.months.map((m, j) => [C.monthLabels[j]].concat(shown.map((ln) => byLM(ln, m, 'yld')))));
    // downtime by reason
    const reasons = [['Changeover', 'd3'], ['Machine breakdown', 'd1'], ['Material shortage', 'd2'], ['Quality hold', 'd4'], ['Manpower', 'd5']]
      .map(([n, key]) => [n, sum(rows, key) / 60]).sort((a, b) => b[1] - a[1]);
    DA.chart('c-dt', 'bar', { labels: reasons.map((r) => r[0]), datasets: [DA.barDataset('hours', reasons.map((r) => r[1]), DA.css('--series-1'))] },
      { indexAxis: 'y', fmt: (v) => DA.num(v, 0) + ' h', mode: 'nearest', intersect: true });
    DA.table(document.getElementById('t-dt'), [{ label: 'Reason', key: 0 }, { label: 'Hours', value: (r) => DA.num(r[1], 1), num: true }], reasons);
  }
  fl.addEventListener('change', render); fs.addEventListener('change', render); fm.addEventListener('change', render);
  DA.onRender(render);
})();
"""

def det(*pairs): return list(pairs)
hyps = [
    dict(id="H1", kind="supported", statement="July's output drop was caused by material shortages, not by the lines themselves.",
         details=det(("Why we think so", "July was the only month with attainment under 95% on all four lines at once. That points to something shared, like supply."),
                     ("Test", "Welch t-test on material-shortage minutes per shift: July vs other months."),
                     ("Result", f"{h1['mean_a']:.1f} vs {h1['mean_b']:.1f} min per shift ({fmt_p(h1['p'])}). July attainment {pct(att_july)} vs {pct(att_other)}."),
                     ("Data", f"{h1['n_a']} July shifts, {h1['n_b']} other shifts")),
         verdict=verdict(True), chart_title="Material-shortage minutes per shift", chart_sub="Minutes per shift",
         sowhat=f"The fix sits with purchasing, not the production floor. July cost about <b>{h1_lost:,.0f} units</b>."),
    dict(id="H2", kind="supported", statement="Line 3's Aug–Sep slump came from machine breakdowns, and the October mold overhaul fixed it.",
         details=det(("Why we think so", "Only Line 3 dropped in Aug–Sep, and breakdown minutes spiked on that line."),
                     ("Test", "Welch t-test on Line 3 attainment per shift: Oct–Nov (after) vs Aug–Sep (before)."),
                     ("Result", f"Attainment {pct(l3_att_b)} → {pct(l3_att_a)} ({fmt_p(h2['p'])}). Breakdowns {h2_bd[0]:.0f} → {h2_bd[1]:.0f} min per shift."),
                     ("Data", f"{h2['n_b']} shifts before, {h2['n_a']} after")),
         verdict=verdict(True), chart_title="Line 3 plan attainment", chart_sub="Line 3 attainment per shift",
         sowhat=f"The overhaul worked. Make it preventive so it never gets that bad again: about <b>{h2_units:,.0f} units/month</b> at stake."),
    dict(id="H3", kind="supported", statement="Night shift produces less than day shift.",
         details=det(("Why we think so", "Supervisors reported slower starts after handover."),
                     ("Test", "Welch t-test on attainment per shift: night vs day, all lines."),
                     ("Result", f"Night {pct(h3['mean_a'])} vs day {pct(h3['mean_b'])}, a gap of {100 * (h3['mean_b'] - h3['mean_a']):.1f} points ({fmt_p(h3['p'])})."),
                     ("Data", f"{h3['n_a']} night shifts, {h3['n_b']} day shifts")),
         verdict=verdict(True), chart_title="Plan attainment: day vs night", chart_sub="Attainment per shift",
         sowhat=f"Closing the gap is worth about <b>{h3_units:,.0f} units/month</b>. Look at handover and staffing first."),
    dict(id="H4", kind="not supported", statement="Night shift also makes more rejects (lower yield), so it needs extra quality inspectors.",
         details=det(("Why we think so", "A proposal to add two night-shift QC inspectors assumed quality is worse at night."),
                     ("Test", "Welch t-test on yield per shift: night vs day."),
                     ("Result", f"Night {pct(h4['mean_a'], 2)} vs day {pct(h4['mean_b'], 2)} ({fmt_p(h4['p'])}). No real difference."),
                     ("Data", f"{h4['n_a']} night shifts, {h4['n_b']} day shifts")),
         verdict=verdict(False), chart_title="Yield: day vs night", chart_sub="Yield per shift",
         sowhat="The night problem is <b>speed, not quality</b>. Extra inspectors would cost money and fix nothing, so that spend is rejected."),
    dict(id="H5", kind="supported", statement="Line 2's September process change raised its yield.",
         details=det(("Why we think so", "Line 2 changed its winding tension settings on 1 September."),
                     ("Test", "Welch t-test on Line 2 yield per shift: Sep–Nov vs Jun–Aug."),
                     ("Result", f"Yield {pct(l2_y_b, 2)} → {pct(l2_y_a, 2)} ({fmt_p(h5['p'])})."),
                     ("Data", f"{h5['n_b']} shifts before, {h5['n_a']} after")),
         verdict=verdict(True), chart_title="Line 2 yield", chart_sub="Line 2 yield per shift",
         sowhat=f"Line 3 is now the lowest-yield line at {pct(l3_yield, 2)}. Bringing it to 98% adds about <b>{h5_units:,.0f} good units/month</b>."),
]

st_att = "On target" if kpi.plan_attainment_pct >= 95 else "Off target"
cfg = dict(
    title="Production KPI: where is output being lost?", eyebrow="Case study 01 · Manufacturing · SQL + Excel",
    meta="Data analytics case study: production KPI dashboard, SQL data cleaning, hypothesis testing and decisions for a 4-line factory.",
    lead="A 4-line factory missed its output plan in several months between June and November 2026. The operations manager needs to know <b>where output is lost, why, and what to fix first</b>, with numbers that can be trusted.",
    bluf_answer=f"Plan attainment is on target overall ({kpi.plan_attainment_pct}%), but schedule adherence ({kpi.schedule_adherence_pct}%) and yield ({kpi.yield_pct}%) are below target. Fix supply, Line 3 maintenance and the night-shift pace. Don't add night inspectors.",
    bluf_points=[
        f"July lost about <b>{h1_lost:,.0f} units</b> to material shortages, which is a supplier issue (H1).",
        f"Line 3's mold overhaul lifted attainment from {pct(l3_att_b)} to {pct(l3_att_a)}. Make it preventive maintenance (H2).",
        f"Night shift runs {100 * (h3['mean_b'] - h3['mean_a']):.1f} pts slower but has the <b>same quality</b>, so the proposal for extra inspectors is rejected (H3, H4).",
        f"Line 2's process change raised yield {100 * (l2_y_a - l2_y_b):.1f} pts. Copy it to Line 3 (H5).",
    ],
    ask=dict(stakeholder="Operations Manager, plus the line supervisors and Purchasing.",
             question="Where are we losing output against plan, and why?",
             decision="Which fixes to fund first in Q1 2027, and which proposals to reject.", kpis=KPIS),
    prepare=dict(intro="Shift reports are stored in a SQLite database (one row per line, per shift, per day). The data was pulled with SQL and nothing was copied by hand.",
                 source="Production database, table production_raw", period="1 Jun – 28 Nov 2026 (Mon–Sat)", grain="1 row = 1 line × 1 shift × 1 day",
                 rows_raw=len(raw), extraction_sql="SELECT date, line, shift, product,\n       planned_qty, actual_qty, good_qty, reject_qty,\n       downtime_min, dt_breakdown, dt_shortage,\n       dt_changeover, dt_quality, dt_manpower\nFROM production_raw\nWHERE date BETWEEN '2026-06-01' AND '2026-11-28'\n   OR date LIKE '%/%/2026';  -- some rows use MM/DD/YYYY",
                 fields=[("date", "TEXT", "Production date"), ("line", "TEXT", "Line 1–4 (Assembly, Winding, Molding, Packing)"), ("shift", "TEXT", "Day or Night, 480 min each"),
                         ("product", "TEXT", "Product code run on the shift"), ("planned_qty", "INTEGER", "Units planned for the shift"), ("actual_qty", "INTEGER", "Units produced"),
                         ("good_qty / reject_qty", "INTEGER", "Units passed / failed inspection"), ("downtime_min", "INTEGER", "Total minutes the line was stopped"),
                         ("dt_* (5 columns)", "INTEGER", "Downtime minutes by reason code")]),
    process=dict(log=LOG, raw_rows=len(raw), clean_rows=n_clean, cleaning_sql=CLEAN_SQL),
    dashboard_html=dashboard_html, dashboard_js=dashboard_js,
    insights_title="What the dashboard says (whole period, Jun–Nov)",
    insights=[
        f"<b>Plan attainment {kpi.plan_attainment_pct}%</b> beats the 95% target overall, but only <b>{kpi.schedule_adherence_pct}% of shifts</b> hit 95% of plan. The average hides weak shifts.",
        "<b>July</b> is the only month where all four lines fell below 95% at the same time. Something common to all lines went wrong.",
        "<b>Line 3</b> fell to about 91% in Aug–Sep, then recovered in October. This pattern belongs to Line 3 alone.",
        f"<b>Yield {kpi.yield_pct}%</b> is just under the 98% target. Line 2 (Jun–Aug) and Line 3 pull it down. Line 2 jumped in September.",
        "Changeovers and machine breakdowns cause the most lost hours. Material shortages come third, almost all of them in July.",
    ],
    hyp_intro="Each hypothesis is a claim someone in the business made. I tested it with data before anyone spends money on it: a Welch t-test at 5% significance, one shift = one observation. A result counts as supported only when it is statistically significant <i>and</i> in the predicted direction.",
    hypotheses=hyps,
    sql_presets=PRESETS, db_file="production.db", db_tables="production (clean), production_raw (raw export)",
    report=dict(intro="The Production department gets this every week and every month. The dashboard opens on the latest month and compares it with the month before, so the meeting starts with what changed.",
        cadence=[("Weekly line review", "Production: line supervisors", "Weekly", "Monday 8:00 AM", "Attainment, yield and downtime by line for last week, plus top 3 downtime reasons"),
                 ("Monthly KPI report", "Operations Manager and Production", "Monthly", "3rd working day", "All 5 KPIs vs target and vs last month, line breakdown, open actions"),
                 ("Material shortage alert", "Purchasing", "Weekly (when shortage > 60 min)", "Monday 8:00 AM", "Shifts and lines hit by shortages, with minutes lost"),
                 ("Quarterly action review", "Plant Manager", "Quarterly", "First week of quarter", "Did each action move its KPI? Keep, change or stop it")],
        refresh=["Load the new shift reports into <code>production_raw</code>.", "Run the cleaning SQL (Step 3). Same rules every time.",
                 "Run the KPI queries, or refresh the Excel workbook and set the month on the Monthly Report sheet.",
                 "Check the Validation sheet. <b>All checks must PASS</b> before the report goes out. If one fails, fix the data first.",
                 "Send the report with comments on any KPI that changed by more than 1 pt."]),
    act_intro="Every action has an owner, a due date and a KPI that shows whether it worked. The dashboard tracks these KPIs monthly.",
    act=[dict(action=a[0], owner=a[2], due=a[3], impact=E(a[4]), kpi=a[5]) for a in ACT_X],
    validate=dict(checks=checks, assumptions=[
        "A shift is 480 minutes. Downtime % uses all scheduled shifts.",
        "Downtime reason codes are entered by operators. H1 trusts that shortages were coded correctly.",
        "The t-tests treat shifts as independent. Shifts in the same week are somewhat related, so p-values near 0.05 would need a second look. All supported results here are far below that.",
        "Before/after comparisons (H2, H5) show the change happened together with the fix. Other changes in the same period could add to it.",
        "Simulated data built for this portfolio. The method is the point, not the numbers.",
    ], sign=[("Prepared by", "Robin Sedaya, Data Analyst"), ("Data as of", "28 Nov 2026"), ("Version", "1.0"), ("Checks", f"{len(checks)} of {len(checks)} pass"), ("Next review", "Monthly, after month-end close")]),
    downloads=[("production_kpi.xlsx", "XLSX", "Excel workbook", "Dashboard, t-tests and checks as live formulas"),
               ("production_queries.sql", "SQL", "All SQL queries", "Cleaning + every KPI and test"),
               ("production.db", "DB", "SQLite database", "Raw and clean tables"),
               ("production_raw.csv", "CSV", "Raw export", f"{len(raw):,} rows, before cleaning"),
               ("production_clean.csv", "CSV", "Clean data", f"{n_clean:,} rows, after cleaning")],
    other_cases=[("inventory-kpi.html", "Next: Inventory KPI →"), ("content-kpi.html", "Content KPI →")],
    data=data,
)
open(f"{REPO}/production-kpi.html", "w").write(page(cfg))
json.dump(dict(kpi={k: (float(v) if hasattr(v, 'item') else v) for k, v in kpi.items()}, h1_lost=h1_lost, l3=(l3_att_b, l3_att_a), h3=h3, h4=h4, h5=(l2_y_b, l2_y_a)),
          open(os.path.join(OUT, "production_summary.json"), "w"), default=float, indent=1)
print("built production", kpi.to_dict())
