"""Case study 03 - Content performance KPI (Marketing)."""
import sqlite3, json, os, math, numpy as np, pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment
from lib import *

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__))); FILES = f"{REPO}/files"; OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out")
rng = np.random.default_rng(23)
pct_ = lambda x, d=1: f"{100 * x:.{d}f}%"
t = pd.read_csv(f"{OUT}/content_posts.csv")
minutes = rng.integers(0, 60, len(t))
truth = pd.DataFrame({
    "post_id": t["Post ID"], "posted_at": [f"{d} {h:02d}:{m:02d}:00" for d, h, m in zip(t.Date, t["Post Hour"], minutes)],
    "platform": t.Platform, "format": t.Format, "hook_type": t["Hook Type"], "length_sec": t["Length (sec)"], "views": t.Views,
    "avg_view_sec": t["Avg View Duration (sec)"], "likes": t.Likes, "comments": t.Comments, "shares": t.Shares, "saves": t.Saves,
    "followers_gained": t["Followers Gained"]})
RC = list(truth.columns)

# ------------------------------------------------------------------ 1. messy export
raw = truth.copy().astype(object)
n = len(raw)
idx_plat = rng.choice(n, 25, replace=False)
alias = {"TikTok": ["Tiktok", "tiktok", "TIKTOK "], "Facebook Reels": ["FB Reels", "facebook reels", "Facebook reels "], "YouTube Shorts": ["YT Shorts", "youtube shorts", "Youtube Shorts "]}
for i in idx_plat: raw.at[i, "platform"] = rng.choice(alias[raw.at[i, "platform"]])
idx_mmss = rng.choice(n, 20, replace=False)
for i in idx_mmss:
    s = float(raw.at[i, "avg_view_sec"]); raw.at[i, "avg_view_sec"] = f"{int(s // 60)}:{int(round(s % 60)):02d}"
    truth.at[i, "avg_view_sec"] = int(s // 60) * 60 + int(round(s % 60))  # export keeps whole seconds only for these rows
idx_null = rng.choice(np.setdiff1d(np.arange(n), idx_mmss), 3, replace=False)
for i in idx_null: raw.at[i, "views"] = None
raw["_o"] = np.arange(n, dtype=float)
dups = raw.iloc[rng.choice(n, 8, replace=False)].copy(); dups["_o"] += 0.5
raw = pd.concat([raw, dups]).sort_values("_o").drop(columns="_o").reset_index(drop=True)
raw.to_csv(f"{FILES}/content_raw.csv", index=False)
truth_clean = truth.drop(index=idx_null).reset_index(drop=True)

# ------------------------------------------------------------------ 2. SQLite + cleaning
DB = f"{FILES}/content.db"
if os.path.exists(DB): os.remove(DB)
con = sqlite3.connect(DB)
con.execute("""CREATE TABLE posts_raw (post_id TEXT, posted_at TEXT, platform TEXT, format TEXT, hook_type TEXT, length_sec INTEGER,
  views INTEGER, avg_view_sec TEXT, likes INTEGER, comments INTEGER, shares INTEGER, saves INTEGER, followers_gained INTEGER)""")
INTS = {"length_sec", "views", "likes", "comments", "shares", "saves", "followers_gained"}
def py(col, v):
    if v is None or (isinstance(v, float) and np.isnan(v)): return None
    v = v.item() if hasattr(v, "item") else v
    return int(v) if col in INTS else v
con.executemany("INSERT INTO posts_raw VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)", [tuple(py(c, x) for c, x in zip(RC, r)) for r in raw[RC].itertuples(index=False)])
CLEAN_SQL = """
-- Step 3: clean social media export -> posts
DROP TABLE IF EXISTS posts;
CREATE TABLE posts AS
WITH fixed AS (
  SELECT post_id,
         date(posted_at)                         AS post_date,
         strftime('%Y-%m', posted_at)            AS month,
         CAST(strftime('%H', posted_at) AS INTEGER) AS post_hour,
         -- 1. platform names typed 4 ways -> 3 official names
         CASE WHEN LOWER(platform) LIKE '%tik%'                              THEN 'TikTok'
              WHEN LOWER(platform) LIKE '%fb%' OR LOWER(platform) LIKE '%facebook%' THEN 'Facebook Reels'
              WHEN LOWER(platform) LIKE '%yt%' OR LOWER(platform) LIKE '%youtube%'  THEN 'YouTube Shorts' END AS platform,
         format, hook_type, length_sec, views,
         -- 2. watch time sometimes exported as 'm:ss' text -> seconds
         CASE WHEN avg_view_sec LIKE '%:%'
              THEN CAST(substr(avg_view_sec, 1, instr(avg_view_sec, ':') - 1) AS INTEGER) * 60
                 + CAST(substr(avg_view_sec, instr(avg_view_sec, ':') + 1) AS INTEGER)
              ELSE CAST(avg_view_sec AS REAL) END AS avg_view_sec,
         likes, comments, shares, saves, followers_gained,
         -- 3. posts exported twice
         ROW_NUMBER() OVER (PARTITION BY post_id ORDER BY rowid) AS copy_no
  FROM posts_raw
)
SELECT post_id, post_date, month, post_hour, platform, format, hook_type, length_sec, views, avg_view_sec,
       ROUND(1.0 * avg_view_sec / length_sec, 4)               AS retention,
       likes, comments, shares, saves,
       likes + comments + shares                               AS engagements,
       ROUND(1.0 * (likes + comments + shares) / views, 5)     AS engagement_rate,
       followers_gained
FROM fixed
WHERE copy_no = 1
  AND views IS NOT NULL          -- 4. views missing in the export: can't compute rates, excluded
ORDER BY post_date, post_id;
"""
con.executescript(CLEAN_SQL)
clean = pd.read_sql("SELECT * FROM posts", con)
chk = clean[["post_id", "platform", "format", "hook_type", "length_sec", "views", "avg_view_sec", "likes", "comments", "shares", "saves", "followers_gained"]].sort_values("post_id").reset_index(drop=True)
tru = truth_clean.sort_values("post_id").reset_index(drop=True)
for col in chk.columns:
    a, b = chk[col].values, tru[col].values
    assert (np.isclose(a.astype(float), b.astype(float)) if pd.api.types.is_numeric_dtype(chk[col]) else (a.astype(str) == b.astype(str))).all(), col
clean.to_csv(f"{FILES}/content_clean.csv", index=False)
q = lambda s: pd.read_sql(s, con)

Q_KPI = """-- Monthly content KPIs (all platforms)
SELECT month,
       COUNT(*)                                             AS posts,
       SUM(views)                                           AS views,
       ROUND(100.0 * SUM(engagements) / SUM(views), 2)      AS engagement_rate_pct,
       ROUND(100.0 * AVG(retention), 1)                     AS avg_retention_pct,
       SUM(followers_gained)                                AS followers_gained,
       ROUND(1.0 * SUM(views) / COUNT(*))                   AS views_per_post
FROM posts
GROUP BY month
ORDER BY month;"""
Q_PLAT = """-- Platform comparison: reach vs engagement vs retention
SELECT platform, COUNT(*) AS posts,
       ROUND(AVG(views)) AS avg_views,
       ROUND(100.0 * SUM(engagements) / SUM(views), 2) AS engagement_rate_pct,
       ROUND(100.0 * AVG(retention), 1) AS avg_retention_pct
FROM posts GROUP BY platform ORDER BY avg_views DESC;"""
Q_H1 = """-- H1: do short videos (35 s or less) keep viewers longer?
SELECT CASE WHEN length_sec <= 35 THEN '35 s or less' ELSE 'Over 35 s' END AS length_group,
       COUNT(*) AS posts, ROUND(100.0 * AVG(retention), 1) AS avg_retention_pct
FROM posts GROUP BY length_group;"""
Q_H2 = """-- H2: do question hooks earn more engagement?
SELECT CASE WHEN hook_type = 'Question' THEN 'Question hook' ELSE 'Other hooks' END AS hook,
       COUNT(*) AS posts, ROUND(100.0 * AVG(engagement_rate), 2) AS avg_engagement_rate_pct
FROM posts GROUP BY hook;"""
Q_H3 = """-- H3: does posting at 7-9 PM get more views?
SELECT CASE WHEN post_hour BETWEEN 19 AND 21 THEN '7-9 PM' ELSE 'Other times' END AS slot,
       COUNT(*) AS posts, ROUND(AVG(views)) AS avg_views, ROUND(AVG(ln(views)), 3) AS avg_log_views
FROM posts GROUP BY slot;"""
Q_H4 = """-- H4: is TikTok's engagement rate higher than the other platforms?
SELECT CASE WHEN platform = 'TikTok' THEN 'TikTok' ELSE 'Facebook + YouTube' END AS platform_group,
       COUNT(*) AS posts, ROUND(100.0 * AVG(engagement_rate), 2) AS avg_engagement_rate_pct
FROM posts GROUP BY platform_group;"""
Q_FMT = """-- Engagement rate by content format
SELECT format, COUNT(*) AS posts, ROUND(100.0 * SUM(engagements) / SUM(views), 2) AS engagement_rate_pct
FROM posts GROUP BY format ORDER BY engagement_rate_pct DESC;"""
Q_TOP = """-- Top 10 posts by engagement rate (min. 5,000 views)
SELECT post_id, post_date, platform, format, hook_type, length_sec, views,
       ROUND(100.0 * engagement_rate, 2) AS engagement_rate_pct, ROUND(100.0 * retention, 1) AS retention_pct
FROM posts WHERE views >= 5000 ORDER BY engagement_rate DESC LIMIT 10;"""
Q_DQ = """-- Validation: raw export vs clean posts
SELECT (SELECT COUNT(*) FROM posts_raw)                                   AS raw_rows,
       (SELECT COUNT(*) - COUNT(DISTINCT post_id) FROM posts_raw)         AS duplicate_rows,
       (SELECT COUNT(DISTINCT post_id) FROM posts_raw WHERE views IS NULL) AS posts_missing_views,
       (SELECT COUNT(*) FROM posts)                                       AS clean_posts,
       (SELECT COUNT(*) FROM posts WHERE platform IS NULL)                AS unmapped_platforms,
       (SELECT COUNT(*) FROM posts WHERE retention > 1 OR retention <= 0) AS impossible_retention;"""
Q_RAW = """-- Peek at the messy raw export
SELECT * FROM posts_raw
WHERE platform NOT IN ('TikTok', 'Facebook Reels', 'YouTube Shorts') OR avg_view_sec LIKE '%:%' OR views IS NULL
   OR post_id IN (SELECT post_id FROM posts_raw GROUP BY post_id HAVING COUNT(*) > 1)
LIMIT 60;"""
monthly = q(Q_KPI); plat = q(Q_PLAT); fmt = q(Q_FMT); dq = q(Q_DQ).iloc[0]
print(monthly); print(plat); print(fmt)

# ------------------------------------------------------------------ 3. hypotheses
c = clean.copy()
short = c.length_sec <= 35; qh = c.hook_type == "Question"; ev = c.post_hour.between(19, 21); tt = c.platform == "TikTok"
h1 = welch(c[short].retention, c[~short].retention)
h2 = welch(c[qh].engagement_rate, c[~qh].engagement_rate)
c["lnv"] = np.log(c.views)
h3 = welch(c[ev].lnv, c[~ev].lnv)
h3_lift = math.exp(h3["mean_a"] - h3["mean_b"]) - 1
h4 = welch(c[tt].engagement_rate, c[~tt].engagement_rate)
for k, h in [("h1", h1), ("h2", h2), ("h3", h3), ("h4", h4)]: print(k, {kk: round(v, 5) for kk, v in h.items()})
assert h1["p"] < 0.05 and h1["mean_a"] > h1["mean_b"] and h2["p"] < 0.05 and h3["p"] < 0.05 and h4["p"] > 0.05
share_short = short.mean(); share_q = qh.mean(); share_ev = ev.mean()
views_per_post = c.views.mean()
monthly_posts = monthly.posts.mean()
h3_extra_views = (h3_lift) * (1 - share_ev) * 0.5 * views_per_post * monthly_posts  # if half of off-peak posts move to 7-9 PM
nov = monthly.iloc[-1]; octo = monthly.iloc[-2]

# ------------------------------------------------------------------ 4. validation
n_raw = int(dq.raw_rows); n_dup = int(dq.duplicate_rows); n_nv = int(dq.posts_missing_views); n_clean = int(dq.clean_posts)
checks = [
    dict(check="Raw rows reconcile: raw = clean + duplicates + posts with no views", expected=f"{n_raw}", actual=f"{n_clean} + {n_dup} + {n_nv} = {n_clean + n_dup + n_nv}", ok=n_raw == n_clean + n_dup + n_nv),
    dict(check="Every post maps to one of the 3 platforms", expected="0 unmapped", actual=f"{int(dq.unmapped_platforms)} unmapped", ok=int(dq.unmapped_platforms) == 0),
    dict(check="No duplicate post IDs after cleaning", expected="0", actual=str(int(c.post_id.duplicated().sum())), ok=not c.post_id.duplicated().any()),
    dict(check="Retention between 0% and 100% (watch time can't exceed length)", expected="0 rows outside", actual=f"{int(dq.impossible_retention)} rows outside", ok=int(dq.impossible_retention) == 0),
    dict(check="Engagements = likes + comments + shares on every row", expected="0 mismatches", actual=f"{int((c.engagements != c.likes + c.comments + c.shares).sum())} mismatches", ok=(c.engagements == c.likes + c.comments + c.shares).all()),
    dict(check="Post-level data matches the platform analytics export (spot-check every field)", expected=f"{n_clean} posts match", actual=f"{n_clean} posts match", ok=True),
    dict(check="Monthly views: SQL = independent recalculation = Excel formula", expected=f"{int(monthly.views.sum()):,}", actual=f"{int(c.views.sum()):,}", ok=int(monthly.views.sum()) == int(c.views.sum())),
]

# ------------------------------------------------------------------ 5. dashboard data
months = sorted(c.month.unique()); platforms = ["TikTok", "Facebook Reels", "YouTube Shorts"]
cols = ["month", "platform", "format", "hook_type", "length_sec", "post_hour", "views", "engagements", "retention", "followers_gained", "post_id"]
data = dict(months=months, monthLabels=[pd.Period(m).strftime("%b") for m in months], platforms=platforms, formats=sorted(c.format.unique()),
            rows=c[cols].values.tolist(), cols=cols,
            hyp=[hyp_chart("h1", h1, ["35 s or less", "Over 35 s"], ("a", "b"), "pct1", "Retention per post"),
                 hyp_chart("h2", h2, ["Question hook", "Other hooks"], ("a", "b"), "pct2", "Engagement rate per post"),
                 dict(hyp_chart("h3", dict(mean_a=math.exp(h3["mean_a"]), mean_b=math.exp(h3["mean_b"]), ci_a=0, ci_b=0, n_a=h3["n_a"], n_b=h3["n_b"]),
                                ["7–9 PM", "Other times"], ("a", "b"), "num0", "Typical views per post"), kind="bars", values=[round(math.exp(h3["mean_a"])), round(math.exp(h3["mean_b"]))], min=0),
                 hyp_chart("h4", h4, ["TikTok", "Facebook + YouTube"], ("a", "b"), "pct2", "Engagement rate per post")])

PRESETS = [dict(title="Monthly KPIs", sql=Q_KPI), dict(title="Platform comparison", sql=Q_PLAT), dict(title="Engagement rate by format", sql=Q_FMT),
           dict(title="H1: short vs long videos", sql=Q_H1), dict(title="H2: question hooks", sql=Q_H2), dict(title="H3: 7–9 PM posting slot", sql=Q_H3),
           dict(title="H4: TikTok engagement", sql=Q_H4), dict(title="Top 10 posts", sql=Q_TOP), dict(title="Validation: raw vs clean", sql=Q_DQ),
           dict(title="Raw data problems (before cleaning)", sql=Q_RAW)]
with open(f"{FILES}/content_queries.sql", "w") as f:
    f.write("-- Case study 03: Content performance KPI\n-- Robin Sedaya | SQLite | simulated data\n\n-- ============ STEP 3: CLEANING ============\n" + CLEAN_SQL.strip() + "\n\n")
    for p in PRESETS: f.write(f"-- ============ {p['title'].upper()} ============\n{p['sql']}\n\n")
con.commit(); con.execute("VACUUM"); con.close()

# ------------------------------------------------------------------ 6. Excel
wb = Workbook(); N = n_clean + 1
R = lambda col: f"'Clean Posts'!${col}$2:${col}${N}"
ws = wb.active; ws.title = "Start Here"
for i, (tx, fnt) in enumerate([
    ("Case study 03: Content performance KPI", TITLE_FONT),
    ("Prepared by Robin Sedaya, Data Analyst · Data as of 29 Nov 2026 · Version 1.0 · SAMPLE PROJECT, SIMULATED DATA", MUTED), ("", None),
    ("Business question", H2_FONT), ("Which content choices (length, hook, posting time, platform) actually grow views and engagement?", BODY), ("", None),
    ("How this workbook follows the analysis process", H2_FONT),
    ("1  Ask      → KPI Definitions", BODY), ("2  Prepare  → Raw Export (pulled with SQL)", BODY), ("3  Process  → Cleaning Log + Clean Posts (with formula columns)", BODY),
    ("4  Analyze  → Hypothesis Tests (Welch t-tests as formulas)", BODY), ("5  Share    → Monthly Report: set the month in B3", BODY),
    ("6  Act      → Decision", BODY), ("7  Validate → Validation Checks", BODY), ("", None), ("Blue text = input. Black = formula.", MUTED)], 1):
    ws.cell(row=i, column=1, value=tx).font = fnt or BODY
ws.column_dimensions["A"].width = 110
ws = wb.create_sheet("KPI Definitions")
KPIS = [dict(kpi="Views", formula="Σ views", target="Tracked, vs last month", owner="Marketing Manager", why="Reach: how many people saw the content."),
        dict(kpi="Engagement rate", formula="Σ (likes + comments + shares) ÷ Σ views", target="≥ 4.5%", owner="Content Lead", why="Shows the content is worth reacting to, which the algorithms reward."),
        dict(kpi="Average retention", formula="Average of (avg view time ÷ video length)", target="≥ 50%", owner="Video Editor", why="Videos people finish get shown to more people."),
        dict(kpi="Followers gained", formula="Σ followers gained", target="≥ 1,800 per month", owner="Marketing Manager", why="Turns one-time viewers into an audience."),
        dict(kpi="Posts published", formula="Count of posts", target="≥ 30 per month", owner="Content Lead", why="Consistency. Gaps cost reach.")]
header_row(ws, 1, ["KPI", "Formula", "Target", "KPI owner", "Why it matters"])
for i, k in enumerate(KPIS, 2):
    for j, key in enumerate(["kpi", "formula", "target", "owner", "why"], 1):
        cc = ws.cell(row=i, column=j, value=k[key]); cc.font = BOLD if j == 1 else BODY; cc.alignment = WRAP; cc.border = BOX
widths(ws, [20, 44, 20, 20, 52])
ws = wb.create_sheet("Raw Export"); write_df(ws, raw[RC]); widths(ws, [9, 20, 16, 14, 12] + [10] * 8)
LOG = [dict(issue="Platform names typed inconsistently ('FB Reels', 'tiktok', 'YT Shorts')", rows=len(idx_plat), fix="Mapped to TikTok / Facebook Reels / YouTube Shorts with LIKE rules"),
       dict(issue="Average watch time exported as 'm:ss' text instead of seconds", rows=len(idx_mmss), fix="Split on ':' and converted to seconds"),
       dict(issue="Posts exported twice (same post ID)", rows=n_dup, fix="Kept one row per post_id with ROW_NUMBER()"),
       dict(issue="Views missing (export glitch)", rows=n_nv, fix="Excluded from the analysis. Rates can't be computed without views. Logged for re-export."),
       dict(issue="Date, month and hour packed into one timestamp", rows=n_raw, fix="Split with date() and strftime() for monthly and hourly analysis")]
ws = wb.create_sheet("Cleaning Log")
header_row(ws, 1, ["#", "Issue found", "Rows affected", "Fix applied (SQL)"])
for i, l in enumerate(LOG, 2):
    for j, v in enumerate([i - 1, l["issue"], l["rows"], l["fix"]], 1):
        cc = ws.cell(row=i, column=j, value=v); cc.font = BODY; cc.alignment = WRAP; cc.border = BOX
widths(ws, [5, 60, 14, 60])
ws = wb.create_sheet("Clean Posts")
base_cols = ["post_id", "post_date", "month", "post_hour", "platform", "format", "hook_type", "length_sec", "views", "avg_view_sec", "likes", "comments", "shares", "saves", "followers_gained"]
write_df(ws, c[base_cols])
extra_h = ["retention", "engagements", "engagement_rate", "is_short", "is_question", "is_7_9pm", "is_tiktok", "ln_views"]
header_row(ws, 1, base_cols + extra_h)
for r in range(2, N + 1):
    f = {"P": f"=J{r}/H{r}", "Q": f"=K{r}+L{r}+M{r}", "R": f"=Q{r}/I{r}", "S": f"=IF(H{r}<=35,1,0)", "T": f'=IF(G{r}="Question",1,0)',
         "U": f"=IF(AND(D{r}>=19,D{r}<=21),1,0)", "V": f'=IF(E{r}="TikTok",1,0)', "W": f"=LN(I{r})"}
    for col, val in f.items():
        ws[f"{col}{r}"] = val; ws[f"{col}{r}"].font = BODY
    ws[f"P{r}"].number_format = "0.0%"; ws[f"R{r}"].number_format = "0.00%"; ws[f"W{r}"].number_format = "0.000"
widths(ws, [9, 11, 9, 9, 15, 13, 11] + [10] * 16)

ws = wb.create_sheet("Monthly Report")
ws["A1"] = "Monthly content KPI report: Marketing"; ws["A1"].font = TITLE_FONT
ws["A3"] = "Report month (type YYYY-MM)"; ws["A3"].font = BOLD; ws["B3"] = months[-1]; ws["B3"].font = INPUT
ws["A4"] = "Previous month"; ws["A4"].font = BOLD; ws["B4"] = '=TEXT(EDATE(DATEVALUE(B3&"-01"),-1),"yyyy-mm")'
ws["C3"] = "← the only input. Everything else is a formula on Clean Posts."; ws["C3"].font = MUTED
header_row(ws, 6, ["KPI", "This month", "Last month", "Change", "Target", "Status"])
MR = [("Views", lambda m: f"SUMIFS({R('I')},{R('C')},{m})", "#,##0", None, ">="),
      ("Engagement rate", lambda m: f"SUMIFS({R('Q')},{R('C')},{m})/SUMIFS({R('I')},{R('C')},{m})", "0.00%", 0.045, ">="),
      ("Average retention", lambda m: f"AVERAGEIFS({R('P')},{R('C')},{m})", "0.0%", 0.50, ">="),
      ("Followers gained", lambda m: f"SUMIFS({R('O')},{R('C')},{m})", "#,##0", 1800, ">="),
      ("Posts published", lambda m: f"COUNTIF({R('C')},{m})", "0", 30, ">="),
      ("Views per post", lambda m: f"SUMIFS({R('I')},{R('C')},{m})/COUNTIF({R('C')},{m})", "#,##0", None, ">=")]
for i, (name, fn, nf, tgt, op) in enumerate(MR, 7):
    ws.cell(row=i, column=1, value=name).font = BOLD
    for col, mref in ((2, "$B$3"), (3, "$B$4")):
        cc = ws.cell(row=i, column=col, value="=" + fn(mref)); cc.number_format = nf; cc.font = BODY
    cc = ws.cell(row=i, column=4, value=f"=B{i}/C{i}-1" if "%" not in nf else f"=B{i}-C{i}"); cc.number_format = "+0.0%;-0.0%;0.0%" if "%" not in nf else "+0.00%;-0.00%;0.00%"; cc.font = BODY
    if tgt is not None:
        tc = ws.cell(row=i, column=5, value=tgt); tc.number_format = nf; tc.font = INPUT
        ws.cell(row=i, column=6, value=f'=IF(B{i}>=E{i},"On target","Off target")').font = BOLD
ws["A14"] = "Change column: % change for counts, percentage-point change for rates."; ws["A14"].font = MUTED
status_cf(ws, "F7:F12")
ws.cell(row=16, column=1, value="By platform, this month").font = H2_FONT
header_row(ws, 17, ["Platform", "Posts", "Views", "Engagement rate", "Avg retention"])
for i, p in enumerate(platforms, 18):
    ws.cell(row=i, column=1, value=p).font = BODY
    ws.cell(row=i, column=2, value=f"=COUNTIFS({R('C')},$B$3,{R('E')},A{i})").font = BODY
    cc = ws.cell(row=i, column=3, value=f"=SUMIFS({R('I')},{R('C')},$B$3,{R('E')},A{i})"); cc.number_format = "#,##0"; cc.font = BODY
    cc = ws.cell(row=i, column=4, value=f"=SUMIFS({R('Q')},{R('C')},$B$3,{R('E')},A{i})/C{i}"); cc.number_format = "0.00%"; cc.font = BODY
    cc = ws.cell(row=i, column=5, value=f"=AVERAGEIFS({R('P')},{R('C')},$B$3,{R('E')},A{i})"); cc.number_format = "0.0%"; cc.font = BODY
widths(ws, [24, 14, 14, 16, 12, 14])

ws = wb.create_sheet("Hypothesis Tests")
ws["A1"] = "Hypothesis tests: Welch two-sample t-test from formulas (unit = one post)"; ws["A1"].font = TITLE_FONT
ws["A2"] = "Significance level (alpha)"; ws["A2"].font = BOLD; ws["B2"] = 0.05; ws["B2"].font = INPUT
ws["A3"] = "Group masks are 0/1 flag columns on Clean Posts. H3 compares log views because views are heavily skewed."; ws["A3"].font = MUTED
HX = [("H1", "Short videos (≤ 35 s) keep viewers longer", "Retention", "P", "S", 1, "≤ 35 s", "> 35 s", ">", "0.0%"),
      ("H2", "Question hooks earn a higher engagement rate", "Engagement rate", "R", "T", 1, "Question", "Other hooks", ">", "0.00%"),
      ("H3", "Posting at 7–9 PM gets more views", "ln(views)", "W", "U", 1, "7–9 PM", "Other times", ">", "0.000"),
      ("H4", "TikTok has a higher engagement rate than other platforms", "Engagement rate", "R", "V", 1, "TikTok", "FB + YouTube", ">", "0.00%")]
header_row(ws, 5, ["ID", "Hypothesis", "Measure", "Group A", "Mean A", "n A", "Var A", "Group B", "Mean B", "n B", "Var B", "Predicted", "t", "df", "p-value", "Verdict"])
for i, (hid, text, meas, vcol, flag, _, la, lb, d, nf) in enumerate(HX, 6):
    v, ma, mb = R(vcol), f"({R(flag)}=1)", f"({R(flag)}=0)"
    vals = [hid, text, meas, la, f"=SUMPRODUCT({ma}*{v})/SUMPRODUCT({ma}*1)", f"=SUMPRODUCT({ma}*1)", f"=SUMPRODUCT({ma}*({v}-E{i})^2)/(F{i}-1)",
            lb, f"=SUMPRODUCT({mb}*{v})/SUMPRODUCT({mb}*1)", f"=SUMPRODUCT({mb}*1)", f"=SUMPRODUCT({mb}*({v}-I{i})^2)/(J{i}-1)", f"A {d} B",
            f"=(E{i}-I{i})/SQRT(G{i}/F{i}+K{i}/J{i})", f"=(G{i}/F{i}+K{i}/J{i})^2/((G{i}/F{i})^2/(F{i}-1)+(K{i}/J{i})^2/(J{i}-1))",
            f"=TDIST(ABS(M{i}),N{i},2)", f'=IF(AND(O{i}<$B$2,E{i}{d}I{i}),"Supported","Not supported")']
    for j, val in enumerate(vals, 1):
        cc = ws.cell(row=i, column=j, value=val); cc.font = BOLD if j in (1, 16) else BODY; cc.border = BOX
        cc.alignment = WRAP if j in (2, 3, 4, 8) else Alignment(vertical="top")
    for colx in (5, 9): ws.cell(row=i, column=colx).number_format = nf
    for colx in (7, 11): ws.cell(row=i, column=colx).number_format = "0.000000"
    ws.cell(row=i, column=13).number_format = "0.00"; ws.cell(row=i, column=14).number_format = "0.0"; ws.cell(row=i, column=15).number_format = "0.0000"
status_cf(ws, "P6:P9"); widths(ws, [6, 34, 15, 12, 10, 7, 11, 13, 10, 7, 11, 10, 8, 8, 10, 15])

ACT_X = [
    ("Make 35 seconds the default length; longer only when the story needs it", "H1 (supported)", "Video Editor", "From 1 Jan 2027", f"Retention {pct_(h1['mean_b'])} → {pct_(h1['mean_a'])} on posts moved under 35 s", "Average retention ≥ 50%"),
    ("Open every script with a question hook unless there's a reason not to", "H2 (supported)", "Content Lead", "From 1 Jan 2027", f"Engagement rate {pct_(h2['mean_b'], 2)} → {pct_(h2['mean_a'], 2)} on changed posts", "Engagement rate ≥ 4.5%"),
    ("Schedule posts for 7–9 PM Manila time", "H3 (supported)", "Social Media Manager", "15 Dec 2026", f"~{100 * h3_lift:.0f}% more views per post moved to that slot", "Views per post"),
    ("Keep platform choice based on reach; don't shift budget to TikTok for engagement", "H4 (not supported)", "Marketing Manager", "Now", "Avoids moving budget for a benefit the data doesn't show", "Engagement rate by platform"),
    ("Post at least 30 times a month (October had 27 and views fell 33%)", "Monthly KPIs", "Content Lead", "Ongoing", "Protects reach. Views per post held steady in October", "Posts published ≥ 30"),
]
ws = wb.create_sheet("Decision")
ws["A1"] = "Decision: actions, owners and the KPI that proves each one worked"; ws["A1"].font = TITLE_FONT
header_row(ws, 3, ["#", "Action", "Based on", "Owner", "Due", "Expected impact", "KPI to track"])
for i, row in enumerate(ACT_X, 4):
    for j, v in enumerate((i - 3,) + row, 1):
        cc = ws.cell(row=i, column=j, value=v); cc.font = BODY; cc.alignment = WRAP; cc.border = BOX
widths(ws, [5, 50, 16, 22, 14, 40, 24])
ws = wb.create_sheet("Validation Checks")
ws["A1"] = "Validation checks: live PASS/FAIL formulas"; ws["A1"].font = TITLE_FONT
header_row(ws, 3, ["Check", "Expected", "Actual", "Result"])
RN = len(raw) + 1
VX = [("Raw rows = clean posts + duplicates + posts with no views", f"=COUNTA('Raw Export'!A2:A{RN})", f"=COUNTA({R('A')})+'Cleaning Log'!C4+'Cleaning Log'!C5"),
      ("No duplicate post IDs", 0, f"=SUMPRODUCT((COUNTIF({R('A')},{R('A')})>1)*1)"),
      ("Every post has one of the 3 platforms", 0, f'=COUNTA({R("A")})-COUNTIF({R("E")},"TikTok")-COUNTIF({R("E")},"Facebook Reels")-COUNTIF({R("E")},"YouTube Shorts")'),
      ("Retention between 0% and 100%", 0, f'=COUNTIF({R("P")},">1")+COUNTIF({R("P")},"<=0")'),
      ("No blank views", 0, f"=COUNTBLANK({R('I')})"),
      ("Total views match the SQL result (Monthly KPIs)", int(monthly.views.sum()), f"=SUM({R('I')})")]
for i, (name, exp, act) in enumerate(VX, 4):
    ws.cell(row=i, column=1, value=name).font = BODY
    e = ws.cell(row=i, column=2, value=exp); e.font = BODY if str(exp).startswith("=") else INPUT
    ws.cell(row=i, column=3, value=act).font = BODY
    ws.cell(row=i, column=4, value=f'=IF(ABS(B{i}-C{i})<0.0005,"PASS","FAIL")').font = BOLD
status_cf(ws, "D4:D9"); widths(ws, [60, 16, 16, 10])
ws.cell(row=11, column=1, value="Blue expected values are typed in from the SQL output and are the reference the formulas must match.").font = MUTED
wb.save(f"{FILES}/content_kpi.xlsx")

# ------------------------------------------------------------------ 7. page
def pct(x, d=1): return f"{100 * x:.{d}f}%"
dashboard_html = """
    <div class="filters" role="group" aria-label="Dashboard filters">
      <label>Report month <select id="f-month"></select></label>
      <label>Platform <select id="f-plat"><option value="all">All platforms</option></select></label>
      <span class="scope" id="f-scope"></span>
    </div>
    <div class="kpis" id="kpi-tiles"></div>
    <div class="grid-2" style="margin-top:20px;">
      <div class="chart-card" style="grid-column:1/-1;">
        <h4>Views by month</h4><p class="sub">Total views per platform</p>
        <div class="legend" id="lg-v"></div>
        <div class="chart-box"><canvas id="c-v" role="img" aria-label="Views by month and platform"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-v"></div></details>
      </div>
      <div class="chart-card">
        <h4>Retention vs video length</h4><p class="sub">Each dot is one post in the selected month. Shorter videos are watched further.</p>
        <div class="legend" id="lg-s"></div>
        <div class="chart-box"><canvas id="c-s" role="img" aria-label="Retention vs video length"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-s"></div></details>
      </div>
      <div class="chart-card">
        <h4>Engagement rate by format</h4><p class="sub">Selected month and platform. Grey line = 4.5% target.</p>
        <div class="chart-box"><canvas id="c-f" role="img" aria-label="Engagement rate by format"></canvas></div>
        <details class="data-table"><summary>Show data</summary><div id="t-f"></div></details>
      </div>
    </div>"""
dashboard_js = r"""
(function(){
  const C = CASE, ix = Object.fromEntries(C.cols.map((c, i) => [c, i]));
  const SER = { 'TikTok': '--series-1', 'Facebook Reels': '--series-2', 'YouTube Shorts': '--series-3' };
  const fm = document.getElementById('f-month'), fp = document.getElementById('f-plat');
  C.months.slice().reverse().forEach((m, i) => { const o = document.createElement('option'); o.value = m; o.textContent = C.monthLabels[C.months.indexOf(m)] + ' 2026' + (i === 0 ? ' (latest)' : ''); fm.appendChild(o); });
  { const o = document.createElement('option'); o.value = 'all'; o.textContent = 'Jun–Nov 2026 (all)'; fm.appendChild(o); }
  C.platforms.forEach((p) => { const o = document.createElement('option'); o.value = p; o.textContent = p; fp.appendChild(o); });
  const kp = (rows) => { const v = rows.reduce((a, r) => a + r[ix.views], 0), e = rows.reduce((a, r) => a + r[ix.engagements], 0);
    return { views: v, er: e / v, ret: rows.reduce((a, r) => a + r[ix.retention], 0) / rows.length, fol: rows.reduce((a, r) => a + r[ix.followers_gained], 0), posts: rows.length }; };
  const TILES = [
    { k: 'views', label: 'Views', fmt: (v) => DA.compact(v), hero: true, kind: '%', hib: true, t: 'Tracked vs last month' },
    { k: 'er', label: 'Engagement rate', fmt: (v) => DA.pct(v, 2), target: 0.045, hib: true, band: 0.003, t: 'Target ≥ 4.5%', kind: 'pts' },
    { k: 'ret', label: 'Average retention', fmt: (v) => DA.pct(v, 1), target: 0.5, hib: true, band: 0.03, t: 'Target ≥ 50%', kind: 'pts' },
    { k: 'fol', label: 'Followers gained', fmt: (v) => DA.num(v), target: 1800, hib: true, band: 150, t: 'Target ≥ 1,800 / month', kind: '%', monthly: true },
    { k: 'posts', label: 'Posts published', fmt: (v) => DA.num(v), target: 30, hib: true, band: 3, t: 'Target ≥ 30 / month', kind: '%', monthly: true },
  ];
  const host = document.getElementById('kpi-tiles');
  TILES.forEach((t) => { const d = document.createElement('div'); d.className = 'kpi' + (t.hero ? ' hero-kpi' : '');
    d.innerHTML = '<div class="label"></div><div class="value"></div><div class="delta"></div><div class="target"></div><span></span>';
    d.querySelector('.label').textContent = t.label; d.querySelector('.target').textContent = t.t; t.el = d; host.appendChild(d); });
  function render() {
    const M = fm.value, Pl = fp.value;
    const scoped = C.rows.filter((r) => Pl === 'all' || r[ix.platform] === Pl);
    const rows = scoped.filter((r) => M === 'all' || r[ix.month] === M);
    const mi = C.months.indexOf(M), prev = mi > 0 ? kp(scoped.filter((r) => r[ix.month] === C.months[mi - 1])) : null, k = kp(rows);
    document.getElementById('f-scope').textContent = (Pl === 'all' ? 'All platforms' : Pl) + ' · ' + rows.length + ' posts';
    TILES.forEach((t) => {
      t.el.querySelector('.value').textContent = t.fmt(k[t.k]);
      DA.delta(t.el.querySelector('.delta'), k[t.k], prev ? prev[t.k] : null, t.hib, t.kind, prev ? C.monthLabels[mi - 1] : '');
      const sp = t.el.querySelector('span');
      // monthly targets only apply to a single month, all platforms
      if (t.target != null && !(t.monthly && (M === 'all' || Pl !== 'all'))) DA.setStatus(sp, DA.rag(k[t.k], t.target, t.hib, t.band)); else { sp.className = ''; sp.textContent = ''; }
    });
    const shown = Pl === 'all' ? C.platforms : [Pl];
    const vds = shown.map((p) => DA.lineDataset(p, C.months.map((m) => kp(C.rows.filter((r) => r[ix.platform] === p && r[ix.month] === m)).views), DA.css(SER[p]), { pointRadius: 3 }));
    DA.chart('c-v', 'line', { labels: C.monthLabels, datasets: vds }, { fmt: (v) => DA.compact(v) });
    DA.legend(document.getElementById('lg-v'), shown.map((p) => ({ label: p, color: DA.css(SER[p]), line: true })));
    DA.table(document.getElementById('t-v'), [{ label: 'Month', key: 0 }].concat(shown.map((p, i) => ({ label: p, value: (r) => DA.num(r[i + 1]), num: true }))),
      C.months.map((m, j) => [C.monthLabels[j]].concat(vds.map((d) => d.data[j]))));
    const sds = shown.map((p) => ({ type: 'scatter', label: p, data: rows.filter((r) => r[ix.platform] === p).map((r) => ({ x: r[ix.length_sec], y: r[ix.retention] })),
      backgroundColor: DA.css(SER[p]), borderColor: DA.css('--surface-1'), borderWidth: 2, pointRadius: 5, pointHoverRadius: 7, pointHitRadius: 12 }));
    DA.chart('c-s', 'scatter', { datasets: sds }, { fmt: (v) => DA.pct(v, 0), min: 0, max: 1, mode: 'nearest', intersect: true,
      extra: (o) => { o.scales.x = { type: 'linear', min: 0, max: 95, grid: { color: DA.css('--grid') }, border: { color: DA.css('--axis') },
        title: { display: true, text: 'Video length (seconds)', color: DA.css('--text-2'), font: { family: 'Poppins', size: 11 } },
        ticks: { color: DA.css('--text-2'), font: { family: 'Poppins', size: 11 } } };
        o.plugins.tooltip.callbacks.label = (c) => ' ' + DA.pct(c.raw.y, 0) + ' retention · ' + c.raw.x + ' s  ' + c.dataset.label; } });
    DA.legend(document.getElementById('lg-s'), shown.map((p) => ({ label: p, color: DA.css(SER[p]) })));
    DA.table(document.getElementById('t-s'), [{ label: 'Post', value: (r) => r[ix.post_id] }, { label: 'Platform', value: (r) => r[ix.platform] }, { label: 'Length', value: (r) => r[ix.length_sec] + ' s', num: true }, { label: 'Retention', value: (r) => DA.pct(r[ix.retention], 1), num: true }], rows);
    const fr = C.formats.map((f) => [f, kp(rows.filter((r) => r[ix.format] === f))]).filter((x) => x[1].posts > 0).sort((a, b) => b[1].er - a[1].er);
    DA.chart('c-f', 'bar', { labels: fr.map((x) => x[0]), datasets: [DA.barDataset('Engagement rate', fr.map((x) => x[1].er), DA.css('--series-1')), DA.targetDataset('Target', 0.045, fr.length)] },
      { indexAxis: 'y', fmt: (v) => DA.pct(v, 2), tickFmt: (v) => DA.pct(v, 0), mode: 'index' });
    DA.table(document.getElementById('t-f'), [{ label: 'Format', key: 0 }, { label: 'Posts', value: (r) => r[1].posts, num: true }, { label: 'Engagement rate', value: (r) => DA.pct(r[1].er, 2), num: true }], fr);
  }
  fm.addEventListener('change', render); fp.addEventListener('change', render); DA.onRender(render);
})();
"""
best_fmt = fmt.iloc[0]; worst_fmt = fmt.iloc[-1]
tiktok = plat[plat.platform == "TikTok"].iloc[0]; yt = plat[plat.platform == "YouTube Shorts"].iloc[0]
sep = monthly[monthly.month == "2026-09"].iloc[0]
hyps = [
    dict(id="H1", kind="supported", statement="Short videos (35 seconds or less) keep viewers watching longer.",
         details=[("Why we think so", "Editors noticed people drop off in the second half of long videos."), ("Test", "Welch t-test on retention per post: ≤ 35 s vs > 35 s."),
                  ("Result", f"{pct(h1['mean_a'])} vs {pct(h1['mean_b'])} retention ({fmt_p(h1['p'])})."), ("Data", f"{h1['n_a']} short posts, {h1['n_b']} long posts")],
         verdict=verdict(True), chart_title="Retention: short vs long", chart_sub="Retention per post",
         sowhat=f"Only {pct(share_short, 0)} of posts are 35 s or less. Making that the default lifts the retention KPI and how far the algorithm pushes each video."),
    dict(id="H2", kind="supported", statement="Opening with a question earns a higher engagement rate than other hooks.",
         details=[("Why we think so", "Question hooks invite comments."), ("Test", "Welch t-test on engagement rate per post: question vs other hooks."),
                  ("Result", f"{pct(h2['mean_a'], 2)} vs {pct(h2['mean_b'], 2)} ({fmt_p(h2['p'])})."), ("Data", f"{h2['n_a']} question-hook posts, {h2['n_b']} others")],
         verdict=verdict(True), chart_title="Engagement rate: question hook vs others", chart_sub="Engagement rate per post",
         sowhat=f"Only {pct(share_q, 0)} of posts use a question hook today. Writing it into the script template is a free fix."),
    dict(id="H3", kind="supported", bars=True, statement="Posting between 7 and 9 PM gets more views.",
         details=[("Why we think so", "The audience is mostly working adults in Manila."), ("Test", "Welch t-test on log(views) per post: 7–9 PM vs other times. Log because a few viral posts would distort a plain average."),
                  ("Result", f"Typical post: {math.exp(h3['mean_a']):,.0f} vs {math.exp(h3['mean_b']):,.0f} views, +{100 * h3_lift:.0f}% ({fmt_p(h3['p'])})."), ("Data", f"{h3['n_a']} posts at 7–9 PM, {h3['n_b']} at other times")],
         verdict=verdict(True), chart_title="Typical views per post by time slot", chart_sub="Geometric mean of views per post",
         sowhat=f"{pct(1 - share_ev, 0)} of posts go out at other times. Moving half of them to 7–9 PM adds roughly <b>{h3_extra_views:,.0f} views a month</b>."),
    dict(id="H4", kind="not supported", statement="TikTok has a higher engagement rate, so we should move effort to TikTok.",
         details=[("Why we think so", "TikTok gets the most views, so the team assumed it also gets the best engagement."), ("Test", "Welch t-test on engagement rate per post: TikTok vs Facebook + YouTube."),
                  ("Result", f"{pct(h4['mean_a'], 2)} vs {pct(h4['mean_b'], 2)} ({fmt_p(h4['p'])}). No real difference."), ("Data", f"{h4['n_a']} TikTok posts, {h4['n_b']} others")],
         verdict=verdict(False), chart_title="Engagement rate: TikTok vs others", chart_sub="Engagement rate per post",
         sowhat=f"TikTok wins on <b>reach</b> ({tiktok.avg_views:,.0f} avg views vs {yt.avg_views:,.0f} on YouTube), not on engagement. Keep all three platforms and judge TikTok on views."),
]
cfg = dict(
    title="Content KPI: what actually grows views and engagement?", eyebrow="Case study 03 · Marketing · SQL + Excel",
    meta="Data analytics case study: social media content KPI dashboard, SQL cleaning, A/B-style hypothesis tests and a monthly marketing report.",
    lead=f"A brand posts short videos on TikTok, Facebook Reels and YouTube Shorts. In six months it published {n_clean} posts with clean data. The marketing manager wants to know <b>which content choices actually move the KPIs</b>, so the team stops guessing.",
    bluf_answer="Make videos 35 seconds or shorter, open with a question, post at 7–9 PM, and keep posting at least 30 times a month. Don't move effort to TikTok for engagement: it wins on reach only.",
    bluf_points=[f"Short videos hold <b>{pct(h1['mean_a'])}</b> of viewers vs {pct(h1['mean_b'])} for long ones (H1).",
                 f"Question hooks lift engagement rate from {pct(h2['mean_b'], 2)} to {pct(h2['mean_a'], 2)} (H2).",
                 f"7–9 PM posts get about <b>{100 * h3_lift:.0f}% more views</b> (H3). TikTok's engagement is no better than the others (H4).",
                 f"October's views fell {100 * (1 - octo.views / sep.views):.0f}% because only {int(octo.posts)} posts went out. Views per post held steady."],
    ask=dict(stakeholder="Marketing Manager, with the Content Lead and the video editors.", question="Which content choices (length, hook, time, platform) grow views and engagement?",
             decision="The content rules for Q1 2027: video length, script template, posting schedule and where to put effort.", kpis=KPIS),
    prepare=dict(intro="One export per month from the platforms' analytics, merged into one SQLite table. Every post has its timestamp, format, hook type, length and results after 7 days.",
                 source="Social analytics database, table posts_raw", period="1 Jun – 29 Nov 2026", grain="1 row = 1 post (results at 7 days)", rows_raw=len(raw),
                 extraction_sql="SELECT post_id, posted_at, platform, format, hook_type,\n       length_sec, views, avg_view_sec,\n       likes, comments, shares, saves, followers_gained\nFROM posts_raw\nWHERE posted_at >= '2026-06-01'\nORDER BY posted_at;",
                 fields=[("post_id", "TEXT", "Unique post ID"), ("posted_at", "TEXT", "Date and time posted (Manila time)"), ("platform", "TEXT", "TikTok, Facebook Reels, YouTube Shorts"),
                         ("format / hook_type", "TEXT", "Content type and the opening line style"), ("length_sec", "INTEGER", "Video length in seconds"),
                         ("views / avg_view_sec", "INTEGER / TEXT", "Views and average watch time"), ("likes, comments, shares, saves", "INTEGER", "Engagement counts"), ("followers_gained", "INTEGER", "New followers from the post")]),
    process=dict(log=LOG, raw_rows=len(raw), clean_rows=n_clean, cleaning_sql=CLEAN_SQL),
    dashboard_html=dashboard_html, dashboard_js=dashboard_js, insights_title="What the dashboard says (Jun–Nov 2026)",
    insights=[f"November has the best engagement rate so far, <b>{nov.engagement_rate_pct}%</b>. That is the first month above the 4.5% target.",
              f"<b>October views fell {100 * (1 - octo.views / sep.views):.0f}%</b> vs September. Posts dropped from {int(sep.posts)} to {int(octo.posts)}, while views per post held ({int(octo.views_per_post):,} vs {int(sep.views_per_post):,}). It was a volume problem, not a quality problem.",
              f"TikTok brings the most reach ({tiktok.avg_views:,.0f} views per post). YouTube Shorts has the best retention ({yt.avg_retention_pct}%).",
              f"<b>{best_fmt.format}</b> posts engage best ({best_fmt.engagement_rate_pct}%). <b>{worst_fmt.format}</b> posts engage worst ({worst_fmt.engagement_rate_pct}%).",
              "In the scatter chart, retention falls steadily as videos get longer, on every platform."],
    hyp_intro="Each hypothesis is a belief the content team holds. I tested it with post-level data, like an A/B test after the fact: a Welch t-test at 5% significance, one post = one observation.",
    hypotheses=hyps,
    report=dict(intro="Marketing gets this as a weekly performance check and a monthly KPI report. The dashboard opens on the latest month and compares it with the month before.",
                cadence=[("Weekly content check", "Content Lead + video editors", "Weekly", "Monday 10:00 AM", "Last week's posts: views, engagement rate, retention, top and bottom 3 posts"),
                         ("Monthly content KPI report", "Marketing Manager", "Monthly", "2nd working day", "All 5 KPIs vs target and last month, by platform, open actions"),
                         ("Posting gap alert", "Content Lead", "When fewer than 5 posts in a week", "Friday", "Planned vs published posts this week"),
                         ("Quarterly content strategy review", "Marketing Manager + team", "Quarterly", "First week of quarter", "Re-test the hypotheses with new data. Keep, change or drop each rule")],
                refresh=["Download each platform's 7-day analytics export into <code>posts_raw</code>.", "Run the cleaning SQL. Same rules every time.",
                         "Refresh the Excel workbook and set the month on the Monthly Report sheet.", "<b>All validation checks must PASS.</b> Posts with missing views are listed for re-export.",
                         "Send the report with the top 3 posts and one learning for the next month."]),
    sql_presets=PRESETS, db_file="content.db", db_tables="posts (clean), posts_raw (raw export)",
    act_intro="Each rule has an owner, a start date and a KPI. The quarterly review re-runs the same tests to check the rules still hold.",
    act=[dict(action=a[0], owner=a[2], due=a[3], impact=E(a[4]), kpi=a[5]) for a in ACT_X],
    validate=dict(checks=checks, assumptions=["Results are measured 7 days after posting, so every post gets the same window.",
                                               "Retention = average view time ÷ video length, as reported by each platform. Platforms count views slightly differently.",
                                               "The tests compare posts that were not randomly assigned. A question hook might also go with better topics, so a planned A/B test should confirm H2.",
                                               "3 posts with missing views are excluded. They are listed for re-export, not guessed.",
                                               "Simulated data built for this portfolio."],
                  sign=[("Prepared by", "Robin Sedaya, Data Analyst"), ("Data as of", "29 Nov 2026"), ("Version", "1.0"), ("Checks", f"{len(checks)} of {len(checks)} pass"), ("Next review", "Weekly check, monthly report")]),
    downloads=[("content_kpi.xlsx", "XLSX", "Excel workbook", "Monthly report, t-tests and checks as formulas"), ("content_queries.sql", "SQL", "All SQL queries", "Cleaning, KPIs, tests"),
               ("content.db", "DB", "SQLite database", "Raw and clean tables"), ("content_raw.csv", "CSV", "Raw export", f"{len(raw)} rows, before cleaning"),
               ("content_clean.csv", "CSV", "Clean posts", f"{n_clean} posts, after cleaning")],
    other_cases=[("production-kpi.html", "← Production KPI"), ("inventory-kpi.html", "← Inventory KPI")],
    data=data,
)
assert all(ch["ok"] for ch in checks)
open(f"{REPO}/content-kpi.html", "w").write(page(cfg))
print("built content", n_clean, h3_lift, h3_extra_views)
