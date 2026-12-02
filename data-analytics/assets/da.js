/* Data Analytics case studies - shared helpers: theme, formatting, charts, tables, SQL lab */
(function () {
  const DA = (window.DA = {});
  const root = document.documentElement;

  /* ---------- theme (shares the "theme" key with the main portfolio) ---------- */
  const renderers = [];
  DA.onRender = (fn) => { renderers.push(fn); fn(); };
  const rerender = () => renderers.forEach((fn) => fn());
  const toggle = document.getElementById('themeToggle');
  if (toggle) toggle.addEventListener('click', () => {
    const next = root.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
    root.setAttribute('data-theme', next);
    try { localStorage.setItem('theme', next); } catch (e) {}
    rerender();
  });

  /* ---------- formatting ---------- */
  DA.css = (name) => getComputedStyle(root).getPropertyValue(name).trim();
  DA.num = (x, d = 0) => Number(x).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
  DA.pct = (x, d = 1) => (x * 100).toFixed(d) + '%';
  DA.compact = (x) => {
    const a = Math.abs(x);
    if (a >= 1e6) return (x / 1e6).toFixed(a >= 1e7 ? 1 : 2).replace(/\.0+$/, '') + 'M';
    if (a >= 1e4) return (x / 1e3).toFixed(0) + 'K';
    if (a >= 1e3) return (x / 1e3).toFixed(1).replace(/\.0$/, '') + 'K';
    return DA.num(x);
  };
  DA.php = (x) => '₱' + DA.compact(x);
  DA.alpha = (hex, a) => { const h = hex.replace('#', ''); const n = parseInt(h.length === 3 ? h.split('').map((c) => c + c).join('') : h, 16);
    return 'rgba(' + (n >> 16 & 255) + ',' + (n >> 8 & 255) + ',' + (n & 255) + ',' + a + ')'; };

  /* status: green/amber/red with icon + label (never colour alone) */
  DA.rag = (value, target, higherIsBetter, amberBand) => {
    const gap = higherIsBetter ? value - target : target - value;
    if (gap >= 0) return { cls: 'good', label: 'On target' };
    if (-gap <= amberBand) return { cls: 'warning', label: 'Near target' };
    return { cls: 'critical', label: 'Off target' };
  };
  DA.setStatus = (el, s) => { el.className = 'status ' + s.cls; el.textContent = s.label; };

  /* ---------- tables (textContent only) ---------- */
  DA.table = (container, columns, rows) => {
    container.textContent = '';
    const wrap = document.createElement('div'); wrap.className = 'tbl-wrap';
    const t = document.createElement('table');
    const thead = t.createTHead().insertRow();
    columns.forEach((c) => { const th = document.createElement('th'); th.textContent = c.label; if (c.num) th.className = 'num'; thead.appendChild(th); });
    const tb = t.createTBody();
    rows.forEach((r) => {
      const tr = tb.insertRow();
      columns.forEach((c) => {
        const td = tr.insertCell(); const v = typeof c.value === 'function' ? c.value(r) : r[c.key];
        if (c.status) { const s = document.createElement('span'); DA.setStatus(s, v); td.appendChild(s); }
        else td.textContent = v == null ? '' : v;
        if (c.num) td.className = 'num';
      });
    });
    wrap.appendChild(t); container.appendChild(wrap);
  };

  DA.legend = (el, items) => {
    el.textContent = '';
    items.forEach((it) => {
      const s = document.createElement('span'); const i = document.createElement('i');
      if (it.line) i.className = 'line';
      i.style.background = it.color; s.appendChild(i); s.appendChild(document.createTextNode(it.label)); el.appendChild(s);
    });
  };

  /* ---------- charts (Chart.js) ---------- */
  const charts = new Map();
  const crosshair = {
    id: 'crosshair',
    afterDatasetsDraw(chart) {
      if (chart.config.type !== 'line') return;
      const act = chart.tooltip && chart.tooltip.getActiveElements();
      if (!act || !act.length) return;
      const x = act[0].element.x, { top, bottom } = chart.chartArea, ctx = chart.ctx;
      ctx.save(); ctx.strokeStyle = DA.css('--axis'); ctx.lineWidth = 1;
      ctx.beginPath(); ctx.moveTo(x, top); ctx.lineTo(x, bottom); ctx.stroke(); ctx.restore();
    },
  };

  function base(o) {
    const grid = DA.css('--grid'), axis = DA.css('--axis'), t2 = DA.css('--text-2'), ink = DA.css('--ink');
    const fmt = o.fmt || ((v) => DA.num(v));
    const valueAxis = {
      grid: { color: grid, drawTicks: false }, border: { color: axis, display: true },
      ticks: { color: t2, padding: 8, callback: (v) => (o.tickFmt || fmt)(v), maxTicksLimit: 6, font: { family: 'Poppins', size: 11 } },
      min: o.min, max: o.max, beginAtZero: o.beginAtZero !== false && o.min == null,
      title: o.valueTitle ? { display: true, text: o.valueTitle, color: t2, font: { family: 'Poppins', size: 11 } } : undefined,
    };
    const catAxis = {
      grid: { display: false }, border: { color: axis },
      ticks: { color: t2, font: { family: 'Poppins', size: 11 }, autoSkip: true, maxRotation: 0 },
      title: o.catTitle ? { display: true, text: o.catTitle, color: t2, font: { family: 'Poppins', size: 11 } } : undefined,
    };
    const horizontal = o.indexAxis === 'y';
    return {
      responsive: true, maintainAspectRatio: false, animation: { duration: 350 },
      indexAxis: o.indexAxis || 'x',
      interaction: { mode: o.mode || 'index', intersect: o.intersect || false, axis: horizontal ? 'y' : 'x' },
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: DA.css('--surface-1'), titleColor: t2, bodyColor: ink, borderColor: axis, borderWidth: 1,
          padding: 10, boxPadding: 4, usePointStyle: true, titleFont: { family: 'Poppins', size: 12 }, bodyFont: { family: 'Poppins', size: 13, weight: '600' },
          callbacks: {
            label: (c) => {
              const v = horizontal ? c.parsed.x : c.parsed.y;
              return ' ' + (o.tipFmt || fmt)(v, c) + '  ' + (c.dataset.label || '');
            },
            labelPointStyle: () => ({ pointStyle: 'line', rotation: 0 }),
          },
        },
      },
      scales: horizontal ? { x: valueAxis, y: catAxis } : { x: catAxis, y: valueAxis },
    };
  }

  DA.chart = (canvasId, type, data, opts) => {
    const el = document.getElementById(canvasId);
    if (!el || !window.Chart) return null;
    if (charts.has(canvasId)) charts.get(canvasId).destroy();
    const o = base(opts || {});
    if (opts && opts.extra) opts.extra(o);
    const c = new Chart(el, { type, data, options: o, plugins: [crosshair] });
    charts.set(canvasId, c);
    return c;
  };

  DA.barDataset = (label, values, color, extra) => Object.assign({
    type: 'bar', label, data: values, backgroundColor: color, hoverBackgroundColor: color,
    borderRadius: 4, borderSkipped: 'start', maxBarThickness: 24, categoryPercentage: 0.7, barPercentage: 0.9,
    borderColor: DA.css('--surface-1'), borderWidth: 0,
  }, extra || {});
  DA.lineDataset = (label, values, color, extra) => Object.assign({
    type: 'line', label, data: values, borderColor: color, backgroundColor: color, borderWidth: 2,
    pointRadius: 0, pointHoverRadius: 5, pointHoverBorderWidth: 2, pointHoverBorderColor: DA.css('--surface-1'),
    cubicInterpolationMode: 'monotone', borderCapStyle: 'round', borderJoinStyle: 'round', spanGaps: true,
  }, extra || {});
  DA.targetDataset = (label, value, n) => ({
    type: 'line', label, data: Array(n).fill(value), borderColor: DA.css('--ref'), borderWidth: 1.5,
    pointRadius: 0, pointHoverRadius: 0, fill: false, order: -1, tension: 0,
  });

  /* ---------- SQL lab (sql.js, loaded on first run) ---------- */
  DA.sqlLab = (rootEl) => {
    if (!rootEl) return;
    const presets = JSON.parse(document.getElementById('sql-presets').textContent);
    const sel = rootEl.querySelector('select'), ta = rootEl.querySelector('textarea');
    const run = rootEl.querySelector('[data-run]'), msg = rootEl.querySelector('.msg'), out = rootEl.querySelector('.result');
    presets.forEach((p, i) => { const op = document.createElement('option'); op.value = i; op.textContent = p.title; sel.appendChild(op); });
    const load = () => { ta.value = presets[sel.value].sql; };
    sel.addEventListener('change', load); load();
    let dbPromise = null;
    const getDb = () => {
      if (!dbPromise) {
        dbPromise = Promise.all([
          window.initSqlJs({ locateFile: (f) => 'assets/' + f, useOldExtensionFunctions: false }),
          fetch(rootEl.dataset.db).then((r) => { if (!r.ok) throw new Error('Could not load the database file'); return r.arrayBuffer(); }),
        ]).then(([SQL, buf]) => new SQL.Database(new Uint8Array(buf)));
      }
      return dbPromise;
    };
    run.addEventListener('click', async () => {
      msg.textContent = 'Running…';
      try {
        const db = await getDb();
        const t0 = performance.now();
        const res = db.exec(ta.value);
        const ms = (performance.now() - t0).toFixed(1);
        if (!res.length) { out.textContent = ''; msg.textContent = 'Query ran (' + ms + ' ms) and returned no rows.'; return; }
        const r = res[res.length - 1];
        const cols = r.columns.map((c, i) => ({ label: c, value: (row) => row[i], num: r.values.length && typeof r.values[0][i] === 'number' }));
        DA.table(out, cols, r.values.slice(0, 300));
        msg.textContent = r.values.length + ' row' + (r.values.length === 1 ? '' : 's') + ' · ' + ms + ' ms' + (r.values.length > 300 ? ' · showing first 300' : '');
      } catch (e) {
        out.textContent = ''; msg.textContent = 'Error: ' + e.message;
      }
    });
  };
})();

/* delta helper: d = current - previous; unit 'pts' or '%' */
DA.delta = (el, cur, prev, higherIsBetter, kind, prevLabel) => {
  if (prev == null || !isFinite(prev)) { el.className = 'delta'; el.textContent = ''; return; }
  let d, txt;
  if (kind === 'pts') { d = (cur - prev) * 100; txt = Math.abs(d).toFixed(1) + ' pts'; }
  else { d = (cur / prev - 1) * 100; txt = Math.abs(d).toFixed(1) + '%'; }
  const up = d > 0.05, down = d < -0.05;
  const arrow = up ? '▲ ' : down ? '▼ ' : '● ';
  el.textContent = arrow + (up || down ? txt : 'no change') + ' vs ' + prevLabel;
  el.className = 'delta ' + (up ? (higherIsBetter ? 'up-good' : 'up-bad') : down ? (higherIsBetter ? 'down-bad' : 'down-good') : '');
};
