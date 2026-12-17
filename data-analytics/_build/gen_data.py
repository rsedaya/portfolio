"""Generate simulated datasets for three KPI portfolio projects (fixed seed)."""
import numpy as np, pandas as pd, json, os
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "out"); os.makedirs(OUT, exist_ok=True)
rng = np.random.default_rng(20261202)

# ---------------- 1. Production KPI ----------------
dates = pd.bdate_range("2026-06-01", "2026-11-28", freq="C", weekmask="Mon Tue Wed Thu Fri Sat")
lines = {
    "Line 1 - Assembly": {"products": ["ASM-110", "ASM-120"], "cap": 1200, "yield": 0.978},
    "Line 2 - Winding":  {"products": ["WND-210", "WND-220", "WND-230"], "cap": 950, "yield": 0.955},
    "Line 3 - Molding":  {"products": ["MLD-310", "MLD-320"], "cap": 1500, "yield": 0.972},
    "Line 4 - Packing":  {"products": ["PCK-410"], "cap": 2200, "yield": 0.990},
}
reasons = ["Machine breakdown", "Material shortage", "Changeover", "Quality hold", "Manpower"]
rows = []
for d in dates:
    m = d.month
    for ln, cfg in lines.items():
        for shift in ["Day", "Night"]:
            prod = cfg["products"][(d.dayofyear + (shift == "Night")) % len(cfg["products"])]
            planned = int(round(cfg["cap"] * rng.uniform(0.92, 1.0) / 10) * 10)
            # downtime events (minutes) - base random small events
            dt = {r: 0 for r in reasons}
            if rng.random() < 0.30: dt["Changeover"] += int(rng.integers(10, 35))
            if rng.random() < 0.10: dt["Machine breakdown"] += int(rng.integers(10, 45))
            if rng.random() < 0.05: dt["Manpower"] += int(rng.integers(10, 30))
            if rng.random() < 0.04: dt["Quality hold"] += int(rng.integers(15, 40))
            # Story A: July supplier delay -> material shortage on all lines
            if m == 7 and rng.random() < 0.28: dt["Material shortage"] += int(rng.integers(30, 90))
            elif rng.random() < 0.03: dt["Material shortage"] += int(rng.integers(10, 30))
            # Story B: Line 3 mold wear -> breakdowns Aug-Sep, overhaul early Oct
            if ln.startswith("Line 3") and m in (8, 9) and rng.random() < 0.45:
                dt["Machine breakdown"] += int(rng.integers(40, 110))
            total_dt = sum(dt.values())
            avail = max(0.0, 1 - total_dt / 480)
            perf = rng.normal(1.008 if shift == "Day" else 0.992, 0.015)
            actual = int(max(0, min(planned * 1.04, planned * avail * perf)))
            y = cfg["yield"]
            if ln.startswith("Line 2") and (m >= 9):  # Story C: process improvement
                y = 0.985
            good = int(round(actual * min(0.999, rng.normal(y, 0.006))))
            main_reason = max(dt, key=dt.get) if total_dt > 0 else ""
            rows.append({
                "Date": d.date().isoformat(), "Month": d.strftime("%Y-%m"), "Week": int(d.isocalendar().week),
                "Line": ln, "Shift": shift, "Product": prod, "Planned Qty": planned, "Actual Qty": actual,
                "Good Qty": good, "Reject Qty": actual - good, "Downtime (min)": total_dt,
                **{f"DT {r} (min)": v for r, v in dt.items()},
            })
prod_df = pd.DataFrame(rows)
prod_df.to_csv(f"{OUT}/production_data.csv", index=False)

# ---------------- 2. Inventory & Materials KPI ----------------
months = pd.period_range("2025-01", "2026-11", freq="M")
# (description, category, unit cost PHP, base monthly qty, lead time days, cv, target status)
MAT = [
 ("Copper wire 0.5mm (kg)", "Raw material", 620, 2400, 30, .10, "Reorder"),
 ("Ferrite powder (kg)", "Raw material", 210, 5200, 45, .10, "Stockout risk"),
 ("PBT resin (kg)", "Raw material", 185, 3800, 30, .11, "OK"),
 ("Epoxy adhesive (kg)", "Raw material", 950, 260, 21, .14, "OK"),
 ("Steel shaft 6mm (pc)", "Raw material", 9.5, 48000, 45, .10, "OK"),
 ("Neodymium magnet blank (pc)", "Raw material", 38, 30000, 60, .10, "OK"),
 ("Insulation tape (roll)", "Raw material", 145, 900, 21, .14, "Overstock"),
 ("Solder alloy (kg)", "Raw material", 1850, 140, 30, .13, "OK"),
 ("Bobbin PA66 (pc)", "Raw material", 4.2, 52000, 30, .10, "OK"),
 ("Terminal pin (pc)", "Raw material", 0.85, 210000, 21, .10, "OK"),
 ("Carton box M (pc)", "Packaging", 28, 6500, 14, .13, "Reorder"),
 ("Carton box L (pc)", "Packaging", 42, 2800, 14, .14, "OK"),
 ("Antistatic bag (pc)", "Packaging", 3.6, 40000, 21, .12, "OK"),
 ("PET tray 20-cell (pc)", "Packaging", 12.5, 9000, 21, .12, "OK"),
 ("Bubble wrap (roll)", "Packaging", 520, 60, 7, .18, "Overstock"),
 ("Pallet wrap film (roll)", "Packaging", 380, 140, 7, .15, "OK"),
 ("Label sticker (roll)", "Packaging", 260, 220, 14, .15, "OK"),
 ("Desiccant pack (pc)", "Packaging", 1.9, 30000, 14, .14, "Overstock"),
 ("Cutting oil (L)", "Consumables", 340, 420, 14, .16, "OK"),
 ("Cleaning solvent IPA (L)", "Consumables", 165, 600, 7, .18, "Reorder"),
 ("Nitrile gloves (box)", "Consumables", 290, 180, 7, .15, "OK"),
 ("Grinding wheel (pc)", "Consumables", 1250, 36, 14, .22, "Overstock"),
 ("Flux paste (kg)", "Consumables", 2100, 22, 14, .22, "Stockout risk"),
 ("Wiping cloth (pack)", "Consumables", 95, 300, 7, .18, "OK"),
 ("Mold release spray (can)", "Consumables", 410, 45, 14, .22, "OK"),
 ("Mold heater band (pc)", "Spare parts", 4800, 6, 60, .40, "Overstock"),
 ("Winding nozzle (pc)", "Spare parts", 2600, 14, 45, .35, "OK"),
 ("Servo belt (pc)", "Spare parts", 3900, 5, 60, .45, "Stockout risk"),
 ("Vacuum pad (pc)", "Spare parts", 180, 60, 30, .30, "Reorder"),
 ("Proximity sensor (pc)", "Spare parts", 2300, 8, 45, .40, "OK"),
]
prefix = {"Raw material": "RM", "Packaging": "PK", "Consumables": "CN", "Spare parts": "SP"}
cons_rows, master = [], []
for i, (desc, cat, cost, base, lt, cv, target) in enumerate(MAT, start=1):
    code = f"{prefix[cat]}-{1000+i}"
    trend = rng.normal(0.006, 0.006)
    qs = []
    for t, p in enumerate(months):
        season = 1 + 0.08 * np.sin((p.month - 3) / 12 * 2 * np.pi)
        q = max(0, int(round(base * (1 + trend) ** t * season * rng.normal(1, cv))))
        qs.append(q)
        cons_rows.append({"Material Code": code, "Month": str(p), "Consumption Qty": q})
    qs = np.array(qs, dtype=float)
    daily = qs[-3:].mean() / 30
    ss = 1.65 * (qs[-12:].std(ddof=1) / np.sqrt(30)) * np.sqrt(lt)
    lt_dem = daily * lt; rop = lt_dem + ss; maxlvl = rop + 2 * daily * 30
    on_order = 0
    if target == "Stockout risk": on_hand = lt_dem * rng.uniform(0.35, 0.6)
    elif target == "Reorder":
        on_hand = lt_dem * rng.uniform(0.75, 0.9); on_order = lt_dem * 0.25  # position between LT demand and ROP
        if on_hand + on_order >= rop: on_order = max(0, rop * 0.97 - on_hand)
        if on_hand + on_order < lt_dem: on_order = lt_dem * 1.02 - on_hand
    elif target == "Overstock": on_hand = maxlvl * rng.uniform(1.4, 2.2)
    else:
        on_hand = rng.uniform(rop * 1.05, maxlvl * 0.95)
        if rng.random() < 0.3: on_order = daily * 30
    master.append({"Material Code": code, "Description": desc, "Category": cat, "Unit Cost (PHP)": cost,
                   "Lead Time (days)": lt, "On Hand Qty": int(round(on_hand)), "On Order Qty": int(round(on_order))})
mat_df = pd.DataFrame(master)
cons_df = pd.DataFrame(cons_rows)
mat_df.to_csv(f"{OUT}/materials_master.csv", index=False)
cons_df.to_csv(f"{OUT}/materials_consumption.csv", index=False)

# ---------------- 3. Content Performance KPI ----------------
post_dates = pd.date_range("2026-06-01", "2026-11-29", freq="D")
platforms = {"TikTok": (9000, 0.9), "Facebook Reels": (5500, 0.85), "YouTube Shorts": (4200, 0.8)}
formats = ["Story", "Tutorial", "Explainer", "Animation", "Product / UGC"]
fmt_eng = {"Story": 1.15, "Tutorial": 1.05, "Explainer": 0.95, "Animation": 1.1, "Product / UGC": 0.75}
hooks = ["Question", "Bold claim", "POV", "Countdown"]
hook_eng = {"Question": 1.2, "Bold claim": 1.0, "POV": 1.05, "Countdown": 0.9}
posts = []
pid = 0
for d in post_dates:
    if rng.random() < 0.12: continue  # missed days
    n = 1 + (rng.random() < 0.35)
    for _ in range(n):
        pid += 1
        plat = rng.choice(list(platforms), p=[0.4, 0.35, 0.25])
        fmt = rng.choice(formats, p=[0.28, 0.2, 0.22, 0.18, 0.12])
        hook = rng.choice(hooks)
        length = int(np.clip(rng.gamma(4, 11), 12, 90))
        hour = int(rng.choice([7, 8, 12, 13, 17, 18, 19, 20, 21, 22], p=[.06, .06, .12, .1, .1, .12, .14, .14, .1, .06]))
        month_idx = (d.month - 6)
        growth = 1 + 0.09 * month_idx
        evening = 1.3 if 19 <= hour <= 21 else (1.0 if hour >= 17 or 12 <= hour <= 13 else 0.8)
        base, sigma = platforms[plat]
        views = int(base * growth * evening * fmt_eng[fmt] ** 0.5 * rng.lognormal(0, 0.65))
        ret = np.clip(0.78 - 0.0055 * length + rng.normal(0, 0.06) + (0.04 if plat == "YouTube Shorts" else 0), 0.12, 0.95)
        avd = round(length * ret, 1)
        er = np.clip(0.035 * fmt_eng[fmt] * hook_eng[hook] * (1 + 0.04 * month_idx) * rng.lognormal(0, 0.25), 0.005, 0.2)
        inter = views * er
        likes = int(inter * 0.78); comments = int(inter * 0.07); shares = int(inter * 0.15)
        saves = int(views * er * 0.12)
        follows = int(views * rng.uniform(0.002, 0.006) * (1.2 if ret > 0.5 else 0.8))
        posts.append({"Post ID": f"P{pid:04d}", "Date": d.date().isoformat(), "Month": d.strftime("%Y-%m"),
                      "Platform": plat, "Format": fmt, "Hook Type": hook, "Length (sec)": length,
                      "Post Hour": hour, "Views": views, "Avg View Duration (sec)": avd,
                      "Likes": likes, "Comments": comments, "Shares": shares, "Saves": saves,
                      "Followers Gained": follows})
content_df = pd.DataFrame(posts)
content_df.to_csv(f"{OUT}/content_posts.csv", index=False)
print(len(prod_df), len(mat_df), len(cons_df), len(content_df))
