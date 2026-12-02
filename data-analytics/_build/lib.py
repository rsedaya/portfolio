"""Shared helpers: HTML page rendering, SQL highlighting, Excel styling, stats."""
import html, json, re, math
import numpy as np
from scipy import stats

E = html.escape

# ---------------------------------------------------------------- stats
def welch(a, b):
    """Welch two-sample t-test. Returns dict with means, n, t, df, p."""
    import numpy as np
    a, b = np.asarray(a, float), np.asarray(b, float)
    r = stats.ttest_ind(a, b, equal_var=False)
    va, vb = a.var(ddof=1) / len(a), b.var(ddof=1) / len(b)
    df = (va + vb) ** 2 / (va ** 2 / (len(a) - 1) + vb ** 2 / (len(b) - 1))
    ci = lambda x: float(stats.t.ppf(0.975, len(x) - 1) * x.std(ddof=1) / np.sqrt(len(x)))
    return dict(mean_a=float(a.mean()), mean_b=float(b.mean()), n_a=len(a), n_b=len(b), ci_a=ci(a), ci_b=ci(b),
                t=float(r.statistic), df=float(df), p=float(r.pvalue))

def hyp_chart(id_, h, labels, order, fmt, label, pad=None):
    """Mean +/- 95% CI chart data. order: ('a','b') or ('b','a') = which group is drawn first."""
    means = [h[f"mean_{g}"] for g in order]; cis = [h[f"ci_{g}"] for g in order]; ns = [h[f"n_{g}"] for g in order]
    lo = min(m - c for m, c in zip(means, cis)); hi = max(m + c for m, c in zip(means, cis))
    span = hi - lo; pad = pad if pad is not None else span * 0.35
    raw_step = (span + 2 * pad) / 4
    mag = 10 ** math.floor(math.log10(raw_step)); step = min((m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw_step))
    mn = max(0, math.floor((lo - pad) / step) * step); mx = math.ceil((hi + pad) / step) * step
    if fmt.startswith("pct") and hi <= 1: mx = min(mx, 1.0)
    return dict(id=id_, labels=labels, means=[round(m, 6) for m in means], ci=[round(c, 6) for c in cis], n=ns, fmt=fmt, label=label,
                min=round(mn, 6), max=round(mx, 6), step=step)

def fmt_p(p):
    return "p < 0.001" if p < 0.001 else f"p = {p:.3f}"

# ---------------------------------------------------------------- SQL highlight
KW = r"\b(SELECT|FROM|WHERE|GROUP BY|ORDER BY|AS|AND|OR|NOT|CASE|WHEN|THEN|ELSE|END|WITH|JOIN|LEFT JOIN|ON|SUM|AVG|COUNT|ROUND|MIN|MAX|COALESCE|TRIM|UPPER|LOWER|REPLACE|CAST|REAL|INTEGER|TEXT|DISTINCT|UNION ALL|LIMIT|DESC|ASC|OVER|PARTITION BY|ROW_NUMBER|CREATE TABLE|DROP TABLE IF EXISTS|IN|LIKE|IS|NULL|HAVING|BETWEEN|strftime|substr|ABS|NULLIF|IFNULL|LAG)\b"
def hl_sql(sql):
    out = []
    for line in sql.strip("\n").split("\n"):
        if "--" in line:
            code, cm = line.split("--", 1)
            cm = "--" + cm
        else:
            code, cm = line, ""
        code = E(code)
        code = re.sub(r"('[^']*')", r'<span class="str">\1</span>', code.replace("&#x27;", "'"))
        code = re.sub(KW, r'<span class="kw">\1</span>', code)
        out.append(code + (f'<span class="cm">{E(cm)}</span>' if cm else ""))
    return "\n".join(out)

def sql_block(sql):
    return f'<pre class="sql"><code>{hl_sql(sql)}</code></pre>'

# ---------------------------------------------------------------- HTML pieces
def table(cols, rows, num_cols=()):
    h = "".join(f'<th class="num">{E(c)}</th>' if i in num_cols else f"<th>{E(c)}</th>" for i, c in enumerate(cols))
    body = ""
    for r in rows:
        tds = ""
        for i, v in enumerate(r):
            cls = ' class="num"' if i in num_cols else ""
            tds += f"<td{cls}>{v}</td>"  # cells are pre-escaped / trusted markup built here
        body += f"<tr>{tds}</tr>"
    return f'<div class="tbl-wrap"><table><thead><tr>{h}</tr></thead><tbody>{body}</tbody></table></div>'

def status(cls, label):
    return f'<span class="status {cls}">{E(label)}</span>'

def verdict(supported, partly=False):
    if partly:
        return status("warning", "Partly supported")
    return status("good", "Supported") if supported else status("critical", "Not supported")

THEME_BOOT = """<script>(function(){var t=null;try{t=localStorage.getItem('theme');}catch(e){}if(!t)t=window.matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light';document.documentElement.setAttribute('data-theme',t);})();</script>"""

ICON_DL = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 4v11M7 10l5 5 5-5M5 20h14"/></svg>'

def page(c):
    """Render a full case-study page from a config dict."""
    steps = [("ask", "Ask"), ("prepare", "Prepare"), ("process", "Process"), ("analyze", "Analyze"),
             ("report", "Share"), ("act", "Act"), ("validate", "Validate")]
    rep = c["report"]
    cad_rows = [[f"<b>{E(r[0])}</b>", E(r[1]), E(r[2]), E(r[3]), E(r[4])] for r in rep["cadence"]]
    refresh = "".join(f"<li>{s}</li>" for s in rep["refresh"])
    stepper = "".join(f'<li><a class="key" href="#{a}"><span class="n">{i}</span>{E(t)}</a></li>' for i, (a, t) in enumerate(steps, 1))
    bluf_pts = "".join(f"<li>{p}</li>" for p in c["bluf_points"])

    ask = c["ask"]
    kpi_rows = [[f"<b>{E(k['kpi'])}</b>", E(k["formula"]), E(k["target"]), E(k["owner"]), E(k["why"])] for k in ask["kpis"]]
    prep = c["prepare"]
    field_rows = [[f"<code>{E(f)}</code>", E(t), E(d)] for f, t, d in prep["fields"]]
    proc = c["process"]
    log_rows = [[E(l["issue"]), f'{l["rows"]:,}', E(l["fix"])] for l in proc["log"]]

    hyps = ""
    for h in c["hypotheses"]:
        dl = "".join(f"<dt>{E(k)}</dt><dd>{v}</dd>" for k, v in h["details"])
        hyps += f"""
      <article class="hyp glass" id="{h['id'].lower()}">
        <div>
          <p class="hid">{E(h['id'])} · {E(h['kind'])}</p>
          <h3>{E(h['statement'])}</h3>
          <dl>{dl}</dl>
          <div class="verdict">{h['verdict']}</div>
          <p class="sowhat"><b>So what:</b> {h['sowhat']}</p>
        </div>
        <div class="chart-card">
          <h4>{E(h['chart_title'])}</h4>
          <p class="sub">{E(h['chart_sub'])}{'' if h.get('bars') else ". Dot = mean, bar = 95% confidence interval. Bars that don't overlap mean a real difference."}</p>
          <div class="chart-box short"><canvas id="{h['id'].lower()}-chart" role="img" aria-label="{E(h['chart_title'])}"></canvas></div>
          <details class="data-table"><summary>Show data</summary><div data-table-for="{h['id'].lower()}"></div></details>
        </div>
      </article>"""

    act_rows = [[f"<b>{E(a['action'])}</b>", E(a["owner"]), E(a["due"]), a["impact"], E(a["kpi"])] for a in c["act"]]
    val = c["validate"]
    chk_rows = [[E(ch["check"]), E(ch["expected"]), E(ch["actual"]), status("good", "PASS") if ch["ok"] else status("critical", "FAIL")] for ch in val["checks"]]
    n_pass = sum(ch["ok"] for ch in val["checks"])
    assumptions = "".join(f"<li>{a}</li>" for a in val["assumptions"])
    sign = "".join(f"<div><b>{E(k)}</b>{E(v)}</div>" for k, v in val["sign"])
    dls = "".join(f'<a class="dl glass" href="files/{E(f)}" download><span class="ext">{E(ext)}</span><span><b>{E(t)}</b><span>{E(d)}</span></span></a>' for f, ext, t, d in c["downloads"])
    others = "".join(f'<a class="pill-btn light" href="{E(h)}">{E(t)}</a>' for h, t in c["other_cases"])
    insights = "".join(f"<li>{i}</li>" for i in c["insights"])

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{E(c['title'])} | Robin Sedaya, Data Analyst</title>
<meta name="description" content="{E(c['meta'])}">
<meta name="author" content="Robin Cornelio Sedaya">
<link rel="icon" href="../profile.png">
{THEME_BOOT}
<link rel="stylesheet" href="assets/da.css">
</head>
<body>
<header>
  <div class="bar glass">
    <a class="logo" href="../index.html#analytics" aria-label="Back to Robin Sedaya's portfolio">RCS</a>
    <nav aria-label="Case study">
      <a class="key" href="../index.html#analytics">← All projects</a>
      <a class="key" href="#analyze">Dashboard</a>
      <a class="key" href="#hypotheses">Hypotheses</a>
      <a class="key" href="#act">Decision</a>
      <a class="key" href="#downloads">Downloads</a>
    </nav>
    <button class="theme-toggle key" id="themeToggle" aria-label="Toggle light and dark theme">
      <svg class="icon-moon" viewBox="0 0 24 24"><path d="M21 12.8A9 9 0 1 1 11.2 3 7 7 0 0 0 21 12.8z"/></svg>
      <svg class="icon-sun" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>
    </button>
  </div>
</header>

<main class="wrap">
  <section class="hero">
    <p class="eyebrow">{E(c['eyebrow'])}</p>
    <h1>{E(c['title'])}</h1>
    <p class="lead">{c['lead']}</p>
    <p class="sample-flag">Sample project built on simulated data. No real company data is used.</p>
    <div class="bluf glass">
      <h2>The decision, up front</h2>
      <p class="answer">{c['bluf_answer']}</p>
      <ul>{bluf_pts}</ul>
    </div>
    <ol class="stepper" aria-label="Analysis steps">{stepper}</ol>
  </section>

  <section id="ask">
    <div class="sec-head"><span class="num">STEP 1</span><h2>Ask: the business question</h2></div>
    <p class="sec-intro">Before touching data: who needs the answer, what decision it supports, and how success is measured.</p>
    <div class="grid-3">
      <div class="card glass"><h3>Stakeholder</h3><p>{E(ask['stakeholder'])}</p></div>
      <div class="card glass"><h3>Business question</h3><p>{E(ask['question'])}</p></div>
      <div class="card glass"><h3>Decision to support</h3><p>{E(ask['decision'])}</p></div>
    </div>
    <h3 class="sub">KPIs and targets</h3>
    {table(['KPI', 'Formula', 'Target', 'KPI owner', 'Why it matters'], kpi_rows)}
  </section>

  <section id="prepare">
    <div class="sec-head"><span class="num">STEP 2</span><h2>Prepare: access the data with SQL</h2></div>
    <p class="sec-intro">{prep['intro']}</p>
    <div class="grid-2">
      <div>
        <dl class="kv card glass">
          <dt>Source</dt><dd>{E(prep['source'])}</dd>
          <dt>Period</dt><dd>{E(prep['period'])}</dd>
          <dt>Grain</dt><dd>{E(prep['grain'])}</dd>
          <dt>Raw rows</dt><dd>{prep['rows_raw']:,}</dd>
        </dl>
        <h3 class="sub">Extraction query</h3>
        {sql_block(prep['extraction_sql'])}
      </div>
      <div>{table(['Field', 'Type', 'Meaning'], field_rows)}</div>
    </div>
  </section>

  <section id="process">
    <div class="sec-head"><span class="num">STEP 3</span><h2>Process: clean and check the data</h2></div>
    <p class="sec-intro">The raw export had {len(proc['log'])} types of problems. Each one was fixed in SQL, and nothing was edited by hand, so the cleaning can be repeated on next month's data. <b>{proc['raw_rows']:,} raw rows → {proc['clean_rows']:,} clean rows.</b></p>
    {table(['Issue found', 'Rows affected', 'Fix applied'], log_rows, num_cols=(1,))}
    <details class="data-table"><summary>Show the cleaning SQL</summary>{sql_block(proc['cleaning_sql'])}</details>
  </section>

  <section id="analyze">
    <div class="sec-head"><span class="num">STEP 4</span><h2>Analyze: what happened</h2><span class="type-tag">Descriptive analytics</span></div>
    <p class="sec-intro">KPI dashboard. The filters change every tile and chart below them. Status uses the targets from Step 1: <span class="status good">On target</span> <span class="status warning">Near target</span> <span class="status critical">Off target</span></p>
    {c['dashboard_html']}
    <h3 class="sub">{E(c.get("insights_title", "What the dashboard says"))}</h3>
    <ul class="insights">{insights}</ul>
  </section>

  <section id="hypotheses">
    <div class="sec-head"><span class="num">STEP 4B</span><h2>Analyze: why it happened</h2><span class="type-tag">Diagnostic analytics · hypothesis testing</span></div>
    <p class="sec-intro">{c['hyp_intro']}</p>
    {hyps}
  </section>

  {c.get('predictive_html', '')}

  <section id="report">
    <div class="sec-head"><span class="num">STEP 5</span><h2>Share: a recurring report, not a one-off</h2></div>
    <p class="sec-intro">{rep['intro']}</p>
    {table(['Report', 'Department / audience', 'Frequency', 'Delivered', 'What it contains'], cad_rows)}
    <div class="grid-2" style="margin-top:20px;">
      <div class="card glass"><h3>Refresh routine (about 15 minutes)</h3><ol class="insights" style="font-size:14px;color:var(--muted);">{refresh}</ol></div>
      <div class="card glass"><h3>Why it is repeatable</h3><p>The same cleaning SQL, KPI queries and Excel formulas run every period. Nothing is retyped, so this month's numbers are calculated exactly like last month's, and the validation checks catch a bad export before anyone sees it.</p></div>
    </div>
  </section>

  <section id="sql">
    <div class="sec-head"><span class="num">STEP 5B</span><h2>Share: run the SQL yourself</h2></div>
    <p class="sec-intro">Every number on this page comes from a SQL query on the project database. Pick a query, edit it if you want, and run it. It runs on the real SQLite file in your browser.</p>
    <div class="sql-lab glass" data-db="files/{E(c['db_file'])}">
      <div class="row">
        <label for="sql-preset" style="font-weight:700;font-size:13px;">Query</label>
        <select id="sql-preset"></select>
        <button type="button" class="pill-btn" data-run>Run query</button>
      </div>
      <textarea spellcheck="false" aria-label="SQL query"></textarea>
      <p class="msg" aria-live="polite">Tables: {E(c['db_tables'])}</p>
      <div class="result"></div>
    </div>
  </section>

  <section id="act">
    <div class="sec-head"><span class="num">STEP 6</span><h2>Act: the decision</h2><span class="type-tag">Prescriptive analytics</span></div>
    <p class="sec-intro">{c['act_intro']}</p>
    {table(['Action', 'Owner', 'Due', 'Expected impact', 'KPI to track it'], act_rows)}
  </section>

  <section id="validate">
    <div class="sec-head"><span class="num">STEP 7</span><h2>Validate: accountability for the numbers</h2></div>
    <p class="sec-intro">A decision is only as good as the numbers behind it. These checks run in SQL and again as live formulas in the Excel workbook. <b>{n_pass} of {len(val['checks'])} checks pass.</b></p>
    {table(['Check', 'Expected', 'Actual', 'Result'], chk_rows)}
    <div class="grid-2" style="margin-top:20px;">
      <div class="card glass"><h3>Assumptions and limitations</h3><ul class="insights" style="font-size:14px;color:var(--muted);">{assumptions}</ul></div>
      <div class="card glass"><h3>Sign-off</h3><div class="sign">{sign}</div></div>
    </div>
  </section>

  <section id="downloads">
    <div class="sec-head"><h2>Downloads</h2></div>
    <p class="sec-intro">Everything needed to reproduce the analysis.</p>
    <div class="dl-grid">{dls}</div>
  </section>
</main>

<footer>
  <div class="next-links">{others}<a class="pill-btn" href="../index.html#contacts">Hire me</a></div>
  <p>© 2026 Robin Cornelio Sedaya · Data Analyst · Sample project with simulated data.</p>
</footer>

<script id="sql-presets" type="application/json">{json.dumps(c['sql_presets'])}</script>
<script>window.CASE = {json.dumps(c['data'], separators=(',', ':'))};</script>
<script src="assets/chart.umd.min.js"></script>
<script src="assets/sql-wasm.js"></script>
<script src="assets/da.js"></script>
<script>
{HYP_JS}
{c['dashboard_js']}
DA.sqlLab(document.querySelector('.sql-lab'));
</script>
</body>
</html>
"""

HYP_JS = r"""
(function(){
  const F = { pct1:(v)=>DA.pct(v,1), pct2:(v)=>DA.pct(v,2), num0:(v)=>DA.num(v,0), num1:(v)=>DA.num(v,1), php:(v)=>DA.php(v) };
  DA.onRender(() => {
    (CASE.hyp || []).forEach((h) => {
      const fmt = F[h.fmt];
      if (h.kind === 'bars') {
        const ds = [DA.barDataset(h.label, h.values, DA.css('--series-1'))];
        if (h.target != null) ds.push(DA.targetDataset('Target', h.target, h.values.length));
        DA.chart(h.id + '-chart', 'bar', { labels: h.labels, datasets: ds }, { fmt, min: h.min, max: h.max, mode: 'index', indexAxis: h.horizontal ? 'y' : 'x' });
        const host = document.querySelector('[data-table-for="' + h.id + '"]');
        if (host && !host.dataset.done) {
          DA.table(host, [{ label: 'Group', key: 0 }, { label: h.label, value: (r) => fmt(r[1]), num: true }], h.labels.map((l, i) => [l, h.values[i]]));
          host.dataset.done = '1';
        }
        return;
      }
      const ciDs = DA.barDataset('95% confidence interval', h.means.map((m, i) => [m - h.ci[i], m + h.ci[i]]), DA.alpha(DA.css('--series-1'), 0.32),
        { borderSkipped: false, borderRadius: 6, maxBarThickness: 16 });
      const meanDs = DA.lineDataset('Mean', h.means, DA.css('--series-1'), { showLine: false, pointRadius: 6, pointHoverRadius: 7,
        pointBorderColor: DA.css('--surface-1'), pointBorderWidth: 2, pointHitRadius: 14 });
      DA.chart(h.id + '-chart', 'bar', { labels: h.labels, datasets: [ciDs, meanDs] }, { fmt, min: h.min, max: h.max, beginAtZero: false,
        extra: (o) => { o.scales.y.ticks.stepSize = h.step; o.plugins.tooltip.callbacks.label = (c) => c.datasetIndex === 0
          ? ' 95% CI ' + fmt(c.raw[0]) + ' – ' + fmt(c.raw[1]) : ' Mean ' + fmt(c.raw) + '  (n = ' + DA.num(h.n[c.dataIndex]) + ')'; } });
      const host = document.querySelector('[data-table-for="' + h.id + '"]');
      if (host && !host.dataset.done) {
        DA.table(host, [{ label: 'Group', key: 0 }, { label: 'Mean', value: (r) => fmt(r[1]), num: true },
          { label: '95% CI', value: (r) => fmt(r[1] - r[2]) + ' – ' + fmt(r[1] + r[2]), num: true }, { label: 'n', value: (r) => DA.num(r[3]), num: true }],
          h.labels.map((l, i) => [l, h.means[i], h.ci[i], h.n[i]]));
        host.dataset.done = '1';
      }
    });
  });
})();
"""

# ---------------------------------------------------------------- Excel styling
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F1D1A")
HDR_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(name=FONT, bold=True, size=16)
H2_FONT = Font(name=FONT, bold=True, size=12)
BODY = Font(name=FONT, size=10)
BOLD = Font(name=FONT, size=10, bold=True)
INPUT = Font(name=FONT, size=10, color="0000FF")
MUTED = Font(name=FONT, size=9, italic=True, color="666666")
THIN = Side(style="thin", color="D9D2C3")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
GOOD_FILL = PatternFill("solid", fgColor="D7F2DB"); WARN_FILL = PatternFill("solid", fgColor="FFF0C2"); BAD_FILL = PatternFill("solid", fgColor="F9D6D5")
WRAP = Alignment(wrap_text=True, vertical="top")

def header_row(ws, row, headers, col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col + i, value=h)
        c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = Alignment(vertical="center", wrap_text=True); c.border = BOX

def body_font(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.font is None or c.font.name != FONT:
                c.font = Font(name=FONT, size=c.font.size if c.font and c.font.size else 10, bold=c.font.bold if c.font else False,
                              italic=c.font.italic if c.font else False, color=c.font.color if c.font else None)

def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(i)].width = x

def status_cf(ws, rng):
    """Colour status text cells: On target / Near target / Off target, PASS / FAIL, Supported / Not supported."""
    first = rng.split(":")[0]
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({first}="On target",{first}="PASS",{first}="Supported")'], fill=GOOD_FILL))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({first}="Near target",{first}="Partly supported")'], fill=WARN_FILL))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'OR({first}="Off target",{first}="FAIL",{first}="Not supported")'], fill=BAD_FILL))

def write_df(ws, df, start_row=1, num_formats=None):
    header_row(ws, start_row, list(df.columns))
    for r_i, row in enumerate(df.itertuples(index=False), start=start_row + 1):
        for c_i, v in enumerate(row, start=1):
            if v is None or (isinstance(v, float) and math.isnan(v)):
                v = None
            elif hasattr(v, "item"):
                v = v.item()
            cell = ws.cell(row=r_i, column=c_i, value=v)
            cell.font = BODY
    if num_formats:
        for col, f in num_formats.items():
            for r in range(start_row + 1, start_row + 1 + len(df)):
                ws.cell(row=r, column=col).number_format = f
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
