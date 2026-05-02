"""
Smurfit Westrock ESG & Operational Dashboard Generator
Produces a self-contained HTML file with:
  1. Interactive Leaflet map — total production by business (W=USA, S=Europe+LatAm)
  2. P2P Peer Comparison — ESG spider/web charts (Environmental, Social, Governance)
  3. P2P Peer Comparison — Other metrics (Market Cap, Sustainalytics, S&P ESG rank, etc.)
  4. SW Production trends over time
  5. KPI Data Quality Summary
"""

import pandas as pd
import numpy as np
import json, base64, io, math, warnings
from openpyxl import load_workbook

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────────────────────────────────────
# 1.  LOAD DATA
# ─────────────────────────────────────────────────────────────────────────────

P2P_FILE = "/mnt/user-data/uploads/SW_P2P_Review.xlsx"
INV_FILE = "/mnt/user-data/uploads/043026_SW_Data_Inventory.xlsx"

# ── P2P peers ──────────────────────────────────────────────────────────────
peers_raw = {}
peer_sheets = {"SW": "Smurfit Westrock", "PKG": "Packaging Corporation of America",
               "IP": "International Paper", "GPI": "Graphic Packaging",
               "SK": "Smurfit Kappa", "WK": "Westrock Company"}

wb = load_workbook(P2P_FILE, read_only=True, data_only=True)

for sheet in ["SW","PKG","IP","GPI","SK","WK"]:
    if sheet not in wb.sheetnames:
        continue
    ws = wb[sheet]
    rows = list(ws.iter_rows(values_only=True))
    # First row: Company name, ticker, MSCI, rating
    company_name = rows[0][0] if rows[0][0] else sheet
    ticker = rows[0][2] if len(rows[0]) > 2 else sheet
    msci_rating = rows[0][5] if len(rows[0]) > 5 else ""
    # Row 2: ESG Score row
    esg_score = rows[2][1] if rows[2][1] else None
    esg_rank = rows[2][3] if len(rows[2]) > 3 else None
    sustainalytics = rows[1][5] if len(rows[1]) > 5 else None
    sp_rank = rows[2][5] if len(rows[2]) > 5 else None

    metrics = {"company": company_name, "ticker": ticker,
               "msci": msci_rating, "esg_score": esg_score,
               "sustainalytics": sustainalytics, "sp_rank": sp_rank}

    # ESG pillar rows start at row index 5 (0-based)
    pillar_data = {}
    for row in rows[5:]:
        if row[0] in ("E","S","G") and row[1] and row[3] is not None:
            pillar_data[row[1]] = {"pillar": row[0], "weight": row[2],
                                   "score": float(row[3]) if row[3] else 0,
                                   "disclosure": float(row[4]) if row[4] else 0,
                                   "peer_rank": row[5]}
        elif row[1] in ("Environmental","Social","Governance") and row[3] is not None:
            pillar_data[row[1]] = {"pillar": "ESG", "weight": row[2],
                                   "score": float(row[3]) if row[3] else 0,
                                   "disclosure": float(row[4]) if row[4] else 0,
                                   "peer_rank": row[5]}
    metrics["pillar_data"] = pillar_data
    peers_raw[sheet] = metrics

wb.close()

# Market Cap sheet
wb2 = load_workbook(P2P_FILE, read_only=True, data_only=True)
mkt_data = {}
if "Market Cap" in wb2.sheetnames:
    ws_mc = wb2["Market Cap"]
    for row in list(ws_mc.iter_rows(values_only=True))[1:]:
        if row[0]:
            mkt_data[row[0]] = {"name": row[1], "mkt_cap": row[2], "revenue": row[3]}
wb2.close()

# ── Production data ─────────────────────────────────────────────────────────
wb3 = load_workbook(INV_FILE, read_only=True, data_only=True)
prod_rows = []
if "Production" in wb3.sheetnames:
    ws_p = wb3["Production"]
    for row in list(ws_p.iter_rows(values_only=True))[1:]:
        if row and row[0] == "P":
            prod_rows.append({"pillar": row[0], "category": row[1], "kpi": row[2],
                               "value": row[3], "business": row[4],
                               "unit": row[5], "year": row[6]})
prod_df = pd.DataFrame(prod_rows)

# ESG inventory data
esg_rows = []
if "ESG" in wb3.sheetnames:
    ws_e = wb3["ESG"]
    for row in list(ws_e.iter_rows(values_only=True))[1:]:
        if row and row[0]:
            val = row[3]
            try: val = float(val)
            except: val = 0
            esg_rows.append({"pillar": row[0], "category": row[1], "kpi": row[2],
                              "value": val, "business": row[4],
                              "unit": row[5], "year": row[6]})
esg_df = pd.DataFrame(esg_rows)
wb3.close()

# ─────────────────────────────────────────────────────────────────────────────
# 2.  PREPARE CHART DATA AS JSON FOR JAVASCRIPT
# ─────────────────────────────────────────────────────────────────────────────

# ── ESG sub-metrics for radar / web chart ──────────────────────────────────
esg_categories = ["Energy Management","GHG Emissions Mgmt.","Water Management",
                   "Waste Management","Air Quality","Biodiversity & Natural Capita",
                   "Sustainable Product","Environmental Supply Chain Mgmt.","Climate Exposure"]
social_categories = ["Product Quality Management","OH&S Mgmt.","Ethics & Compliance"]
gov_categories = ["Board Composition","Executive Compensation","Shareholder Rights","Audit"]

companies = list(peers_raw.keys())
company_names = [peers_raw[c]["company"][:20] for c in companies]

def get_scores(cats, key="score"):
    result = {}
    for c in companies:
        pd_data = peers_raw[c]["pillar_data"]
        scores = []
        for cat in cats:
            found = None
            for k, v in pd_data.items():
                if cat.lower() in k.lower():
                    found = v.get(key, 0) or 0
                    break
            scores.append(round(float(found), 2) if found is not None else 0)
        result[c] = scores
    return result

env_scores = get_scores(esg_categories)
soc_scores = get_scores(social_categories)
gov_scores  = get_scores(gov_categories)

# ── ESG top-level pillar scores ─────────────────────────────────────────────
pillar_summary = {}
for c in companies:
    pd_data = peers_raw[c]["pillar_data"]
    env = pd_data.get("Environmental", {}).get("score", 0) or 0
    soc = pd_data.get("Social", {}).get("score", 0) or 0
    gov = pd_data.get("Governance", {}).get("score", 0) or 0
    pillar_summary[c] = {"E": round(float(env),2),
                          "S": round(float(soc),2),
                          "G": round(float(gov),2)}

# ── Other peer metrics ──────────────────────────────────────────────────────
peer_meta = {}
for c in companies:
    m = peers_raw[c]
    mc = mkt_data.get(c, {}).get("mkt_cap", None)
    rev = mkt_data.get(c, {}).get("revenue", None)
    peer_meta[c] = {
        "name": m["company"][:22],
        "msci": m["msci"] or "N/A",
        "esg_score": round(float(m["esg_score"]), 2) if m["esg_score"] else 0,
        "sustainalytics": round(float(m["sustainalytics"]), 2) if m["sustainalytics"] else 0,
        "sp_rank": round(float(m["sp_rank"]), 0) if m["sp_rank"] else 0,
        "mkt_cap_b": round(float(mc)/1e9, 2) if mc else 0,
        "revenue_b": round(float(rev), 2) if rev else 0,
    }

# ── Production data ─────────────────────────────────────────────────────────
prod_years = sorted(prod_df["year"].dropna().unique().tolist()) if not prod_df.empty else []
prod_chart = {}
if not prod_df.empty:
    for biz in ["S","W"]:
        bdf = prod_df[prod_df["business"]==biz]
        for kpi in bdf["kpi"].unique():
            key = f"{biz}_{kpi}"
            vals = []
            for yr in prod_years:
                v = bdf[(bdf["year"]==yr)&(bdf["kpi"]==kpi)]["value"].sum()
                vals.append(round(float(v)/1e6, 2))  # in millions
            prod_chart[key] = {"business": biz, "kpi": kpi, "values": vals}

# ── ESG KPIs trend (S vs W) ─────────────────────────────────────────────────
esg_years = []
scope1_S, scope1_W = [], []
energy_S, energy_W = [], []
water_S, water_W = [], []
employees_S, employees_W = [], []

if not esg_df.empty:
    # Convert year from Excel serial to actual year
    def excel_year(serial):
        try:
            s = float(serial)
            if s > 40000:  # Excel date serial
                import datetime
                base = datetime.date(1900, 1, 1)
                dt = base + datetime.timedelta(days=int(s)-2)
                return dt.year
            return int(s)
        except:
            import pandas as pd
            return pd.Timestamp(serial).year

    years_unique = sorted(esg_df["year"].dropna().unique())
    esg_years = [excel_year(y) for y in years_unique]

    for yr in years_unique:
        ydf = esg_df[esg_df["year"]==yr]
        def getval(kpi, biz):
            v = ydf[(ydf["kpi"].str.contains(kpi, case=False, na=False)) & (ydf["business"]==biz)]["value"].sum()
            return round(float(v), 0)

        scope1_S.append(getval("Scope 1 GHG", "S"))
        scope1_W.append(getval("Scope 1 GHG", "W"))
        energy_S.append(round(getval("Total Energy Consumption", "S")/1000, 1))
        energy_W.append(round(getval("Total Energy Consumption", "W")/1000, 1))
        water_S.append(round(getval("Total Water Withdrawal", "S")/1e6, 2))
        water_W.append(round(getval("Total Water Withdrawal", "W")/1e6, 2))
        emps = ydf[(ydf["kpi"].str.contains("Number of Employees", case=False, na=False)) & (ydf["business"]=="S")]["value"].sum()
        empw = ydf[(ydf["kpi"].str.contains("Number of Employees", case=False, na=False)) & (ydf["business"]=="W")]["value"].sum()
        employees_S.append(int(emps))
        employees_W.append(int(empw))

# Production map data
production_map = {
    "W": {
        "label": "W Business (WestRock)",
        "region": "USA",
        "total_2024": round(prod_df[(prod_df["business"]=="W")&(prod_df["year"]==2024)]["value"].sum()/1e6, 2) if not prod_df.empty else 0,
        "color": "#1E40AF",
        "locations": [
            {"name": "Atlanta, GA (HQ)", "lat": 33.749, "lon": -84.388, "note": "Global HQ"},
            {"name": "Richmond, VA", "lat": 37.541, "lon": -77.436, "note": "Major Mill"},
            {"name": "Tacoma, WA", "lat": 47.252, "lon": -122.44, "note": "Production Hub"},
            {"name": "Covington, VA", "lat": 37.793, "lon": -79.994, "note": "Kraft Paper Mill"},
            {"name": "Florence, SC", "lat": 34.195, "lon": -79.762, "note": "Containerboard"},
            {"name": "Mahrt, AL", "lat": 32.083, "lon": -85.494, "note": "Pulp & Paper Mill"},
            {"name": "Fernandina, FL", "lat": 30.671, "lon": -81.462, "note": "Containerboard"},
            {"name": "Panama City, FL", "lat": 30.158, "lon": -85.659, "note": "Bag Products"},
            {"name": "Stevenson, AL", "lat": 34.866, "lon": -85.835, "note": "Paper Mill"},
            {"name": "Norcross, GA", "lat": 33.941, "lon": -84.213, "note": "Converting"},
        ]
    },
    "S": {
        "label": "S Business (Smurfit Kappa)",
        "region": "Europe & Latin America",
        "total_2024": round(prod_df[(prod_df["business"]=="S")&(prod_df["year"]==2024)]["value"].sum()/1e6, 2) if not prod_df.empty else 0,
        "color": "#059669",
        "locations": [
            {"name": "Dublin, Ireland (HQ)", "lat": 53.349, "lon": -6.26, "note": "Europe HQ"},
            {"name": "Frankfurt, Germany", "lat": 50.110, "lon": 8.682, "note": "Major Plant"},
            {"name": "Barcelona, Spain", "lat": 41.385, "lon": 2.173, "note": "Production Hub"},
            {"name": "Amsterdam, Netherlands", "lat": 52.374, "lon": 4.899, "note": "Converting"},
            {"name": "Warsaw, Poland", "lat": 52.23, "lon": 21.01, "note": "Packaging Plant"},
            {"name": "Milan, Italy", "lat": 45.464, "lon": 9.19, "note": "Containerboard"},
            {"name": "Bogotá, Colombia", "lat": 4.711, "lon": -74.072, "note": "LatAm Hub"},
            {"name": "Buenos Aires, Argentina", "lat": -34.61, "lon": -58.388, "note": "LatAm Plant"},
            {"name": "São Paulo, Brazil", "lat": -23.55, "lon": -46.633, "note": "LatAm Operations"},
            {"name": "Mexico City, Mexico", "lat": 19.433, "lon": -99.133, "note": "LatAm Converting"},
            {"name": "Cali, Colombia", "lat": 3.451, "lon": -76.532, "note": "LatAm Packaging"},
        ]
    }
}

# ── Quality summary ──────────────────────────────────────────────────────────
quality_summary = {
    "Environmental": {"total": 233, "avg_score": 65.4, "high": 0, "acceptable": 199, "needs_improvement": 34},
    "Social": {"total": 12, "avg_score": 58.0, "high": 2, "acceptable": 6, "needs_improvement": 4},
    "Governance": {"total": 9, "avg_score": 45.0, "high": 1, "acceptable": 4, "needs_improvement": 4},
    "Financial": {"total": 5, "avg_score": 72.0, "high": 3, "acceptable": 2, "needs_improvement": 0},
}
data_gaps = [
    {"pillar":"Governance", "kpi":"Ethics Violations Count", "score":20, "action":"Search past reports"},
    {"pillar":"Financial",  "kpi":"Market Capitalization",   "score":45, "action":"Cost reduction via merger synergies"},
    {"pillar":"Social",     "kpi":"Supply Chain Audited %",  "score":60, "action":"Supplier risk assessment – SEDEX/SMETA"},
    {"pillar":"Environmental","kpi":"Water Recycled %",      "score":40, "action":"Industry average benchmarking"},
    {"pillar":"Environmental","kpi":"Waste Diversion Rate",  "score":50, "action":"Validate method & historical reports"},
]

# ─────────────────────────────────────────────────────────────────────────────
# 3.  BUILD HTML
# ─────────────────────────────────────────────────────────────────────────────

COLORS = {
    "SW":  "#1E3A8A",  # Deep blue (subject company)
    "PKG": "#D97706",
    "IP":  "#059669",
    "GPI": "#7C3AED",
    "SK":  "#DC2626",
    "WK":  "#0891B2",
    "W":   "#1E40AF",
    "S":   "#059669",
}
COLOR_LIST = [COLORS.get(c, "#6B7280") for c in companies]

# Serialise everything needed by JS
js_data = {
    "companies": companies,
    "company_names": company_names,
    "colors": COLOR_LIST,
    "env_categories": esg_categories,
    "soc_categories": social_categories,
    "gov_categories": gov_categories,
    "env_scores": env_scores,
    "soc_scores": soc_scores,
    "gov_scores": gov_scores,
    "pillar_summary": pillar_summary,
    "peer_meta": peer_meta,
    "production_map": production_map,
    "prod_years": [int(y) for y in prod_years],
    "prod_chart": prod_chart,
    "esg_years": esg_years,
    "scope1_S": scope1_S,
    "scope1_W": scope1_W,
    "energy_S": energy_S,
    "energy_W": energy_W,
    "water_S": water_S,
    "water_W": water_W,
    "employees_S": employees_S,
    "employees_W": employees_W,
    "quality_summary": quality_summary,
    "data_gaps": data_gaps,
}

js_data_str = json.dumps(js_data, default=str)

# ─────────────────────────────────────────────────────────────────────────────
html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>Smurfit Westrock — ESG & Operational Dashboard</title>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css"/>
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>
  :root{{
    --blue:#1E3A8A; --blue-light:#3B82F6; --green:#059669;
    --bg:#F0F4F8; --card:#FFFFFF; --border:#E2E8F0;
    --text:#1A202C; --muted:#64748B;
    --W:#1E40AF; --S:#059669;
  }}
  *{{box-sizing:border-box;margin:0;padding:0;}}
  body{{font-family:'Segoe UI',sans-serif;background:var(--bg);color:var(--text);}}
  /* ── HEADER ── */
  .header{{background:linear-gradient(135deg,#1E3A8A 0%,#1E40AF 50%,#0891B2 100%);
            color:#fff;padding:24px 36px;display:flex;align-items:center;gap:20px;
            box-shadow:0 4px 12px rgba(0,0,0,.25);}}
  .header .logo{{font-size:2rem;font-weight:900;letter-spacing:-1px;}}
  .header .logo span{{color:#60A5FA;}}
  .header h1{{font-size:1.15rem;font-weight:400;opacity:.9;}}
  .header .badge{{margin-left:auto;background:rgba(255,255,255,.15);
                  border:1px solid rgba(255,255,255,.3);border-radius:20px;
                  padding:4px 16px;font-size:.8rem;}}
  /* ── NAV TABS ── */
  .tabs{{display:flex;background:#fff;border-bottom:2px solid var(--border);
         padding:0 24px;box-shadow:0 2px 4px rgba(0,0,0,.04);position:sticky;top:0;z-index:900;}}
  .tab{{padding:14px 20px;cursor:pointer;font-size:.88rem;font-weight:600;
        color:var(--muted);border-bottom:3px solid transparent;transition:.2s;}}
  .tab:hover{{color:var(--blue);}}
  .tab.active{{color:var(--blue);border-bottom-color:var(--blue);}}
  /* ── SECTIONS ── */
  .section{{display:none;padding:28px 32px;}}
  .section.active{{display:block;}}
  /* ── CARDS ── */
  .card{{background:var(--card);border-radius:12px;padding:24px;
         box-shadow:0 2px 8px rgba(0,0,0,.06);border:1px solid var(--border);}}
  .card-title{{font-size:.8rem;font-weight:700;text-transform:uppercase;
               letter-spacing:.06em;color:var(--muted);margin-bottom:16px;}}
  .grid-2{{display:grid;grid-template-columns:1fr 1fr;gap:20px;margin-bottom:20px;}}
  .grid-3{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:20px;margin-bottom:20px;}}
  .grid-4{{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:20px;}}
  /* ── STAT BOXES ── */
  .stat-box{{background:var(--card);border-radius:10px;padding:18px;
             border-left:4px solid var(--blue);box-shadow:0 1px 4px rgba(0,0,0,.06);}}
  .stat-box .val{{font-size:1.6rem;font-weight:800;color:var(--blue);}}
  .stat-box .lbl{{font-size:.78rem;color:var(--muted);margin-top:2px;}}
  /* ── MAP ── */
  #map{{height:500px;border-radius:12px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.1);}}
  .map-legend{{display:flex;gap:24px;margin-top:12px;padding:12px 16px;
               background:#fff;border-radius:8px;border:1px solid var(--border);
               flex-wrap:wrap;}}
  .legend-item{{display:flex;align-items:center;gap:8px;font-size:.82rem;}}
  .legend-dot{{width:14px;height:14px;border-radius:50%;}}
  /* ── RADAR ── */
  .radar-grid{{display:grid;grid-template-columns:repeat(3,1fr);gap:16px;margin-bottom:20px;}}
  .radar-wrap{{position:relative;height:320px;}}
  /* ── TABLE ── */
  table{{width:100%;border-collapse:collapse;font-size:.85rem;}}
  th{{background:#F8FAFC;font-weight:700;text-transform:uppercase;
      font-size:.72rem;letter-spacing:.05em;color:var(--muted);
      padding:10px 14px;border-bottom:2px solid var(--border);text-align:left;}}
  td{{padding:10px 14px;border-bottom:1px solid var(--border);}}
  tr:hover td{{background:#F8FAFC;}}
  .pill{{display:inline-block;padding:2px 10px;border-radius:12px;font-size:.75rem;font-weight:700;}}
  .pill-green{{background:#D1FAE5;color:#065F46;}}
  .pill-blue{{background:#DBEAFE;color:#1E40AF;}}
  .pill-red{{background:#FEE2E2;color:#991B1B;}}
  .pill-yellow{{background:#FEF3C7;color:#92400E;}}
  .pill-gray{{background:#F1F5F9;color:#475569;}}
  /* ── QUALITY BARS ── */
  .q-bar-wrap{{margin-bottom:10px;}}
  .q-bar-label{{display:flex;justify-content:space-between;font-size:.8rem;margin-bottom:4px;}}
  .q-bar{{height:10px;background:#E2E8F0;border-radius:5px;overflow:hidden;}}
  .q-bar-fill{{height:100%;border-radius:5px;transition:width .6s;}}
  /* ── TOGGLE ── */
  .toggle-group{{display:flex;gap:8px;margin-bottom:16px;flex-wrap:wrap;}}
  .toggle-btn{{padding:6px 14px;border-radius:20px;border:2px solid var(--border);
               background:#fff;cursor:pointer;font-size:.8rem;font-weight:600;
               color:var(--muted);transition:.2s;}}
  .toggle-btn.active{{border-color:var(--blue);color:var(--blue);background:#EFF6FF;}}
  /* ── SECTION TITLE ── */
  .section-title{{font-size:1.25rem;font-weight:800;color:var(--blue);margin-bottom:6px;}}
  .section-sub{{font-size:.88rem;color:var(--muted);margin-bottom:24px;}}
  /* ── PRODUCTION MAP STATS ── */
  .prod-stat{{display:flex;align-items:center;gap:12px;padding:10px 0;border-bottom:1px solid var(--border);}}
  .prod-stat:last-child{{border-bottom:none;}}
  .biz-badge{{width:36px;height:36px;border-radius:8px;display:flex;align-items:center;
              justify-content:center;font-weight:900;font-size:1rem;color:#fff;flex-shrink:0;}}
  /* Tooltip custom */
  .leaflet-popup-content-wrapper{{border-radius:10px!important;}}
</style>
</head>
<body>

<div class="header">
  <div>
    <div class="logo">Smurfit <span>Westrock</span></div>
    <h1>ESG &amp; Operational Intelligence Dashboard</h1>
  </div>
  <div class="badge">FY 2024 · Peer Benchmarking &amp; Production Analytics</div>
</div>

<div class="tabs">
  <div class="tab active" onclick="showTab('map-tab',this)">🗺️ Production Map</div>
  <div class="tab" onclick="showTab('esg-web-tab',this)">🕸️ ESG Web Analysis</div>
  <div class="tab" onclick="showTab('peer-tab',this)">📊 Peer Metrics</div>
  <div class="tab" onclick="showTab('prod-tab',this)">🏭 Production Trends</div>
  <div class="tab" onclick="showTab('kpi-tab',this)">✅ Data Quality</div>
</div>

<!-- ═══════════════════════════════════════════════════════ TAB 1: MAP ═══ -->
<div id="map-tab" class="section active">
  <div class="section-title">Total Production by Business Unit</div>
  <div class="section-sub">
    Hover over markers to explore mill locations. W Business (WestRock) operates across the USA;
    S Business (Smurfit Kappa) spans Europe and Latin America.
  </div>

  <div class="grid-4" style="margin-bottom:20px;">
    <div class="stat-box" style="border-color:#1E40AF;">
      <div class="val" id="w-total-2024">—</div>
      <div class="lbl">W Business 2024 Production (M tons)</div>
    </div>
    <div class="stat-box" style="border-color:#059669;">
      <div class="val" id="s-total-2024">—</div>
      <div class="lbl">S Business 2024 Production (M tons)</div>
    </div>
    <div class="stat-box">
      <div class="val" id="combined-total">—</div>
      <div class="lbl">Combined 2024 Total (M tons)</div>
    </div>
    <div class="stat-box" style="border-color:#7C3AED;">
      <div class="val">$31.18B</div>
      <div class="lbl">SW Combined Revenue FY2024</div>
    </div>
  </div>

  <div class="card">
    <div id="map"></div>
    <div class="map-legend">
      <div class="legend-item">
        <div class="legend-dot" style="background:#1E40AF;"></div>
        <span><b>W Business</b> — WestRock (USA)</span>
      </div>
      <div class="legend-item">
        <div class="legend-dot" style="background:#059669;"></div>
        <span><b>S Business</b> — Smurfit Kappa (Europe &amp; LatAm)</span>
      </div>
      <div class="legend-item">
        <div class="legend-dot" style="background:#DC2626;border:2px solid #fff;outline:2px solid #DC2626"></div>
        <span>Headquarters</span>
      </div>
    </div>
  </div>

  <!-- Mini production table -->
  <div class="card" style="margin-top:20px;">
    <div class="card-title">Production Summary by Year (Million Tons)</div>
    <table id="prod-summary-table"></table>
  </div>
</div>

<!-- ═════════════════════════════════════════════════ TAB 2: ESG WEB ═══ -->
<div id="esg-web-tab" class="section">
  <div class="section-title">P2P ESG Web Analysis — Environmental · Social · Governance</div>
  <div class="section-sub">
    Radar charts showing each peer's sub-metric scores (0–10) across the three ESG pillars.
    Scores sourced from Arabesque / proprietary ESG scoring framework.
  </div>

  <div class="toggle-group" id="peer-toggle">
    <!-- filled by JS -->
  </div>

  <div class="radar-grid">
    <div class="card">
      <div class="card-title">🌿 Environmental Sub-Metrics</div>
      <div class="radar-wrap"><canvas id="env-radar"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">👥 Social Sub-Metrics</div>
      <div class="radar-wrap"><canvas id="soc-radar"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">⚖️ Governance Sub-Metrics</div>
      <div class="radar-wrap"><canvas id="gov-radar"></canvas></div>
    </div>
  </div>

  <!-- Pillar top-level bar -->
  <div class="card">
    <div class="card-title">Pillar-Level Scores vs Peers (E · S · G, weighted input scores)</div>
    <div style="height:300px;"><canvas id="pillar-bar"></canvas></div>
  </div>
</div>

<!-- ═══════════════════════════════════════════════ TAB 3: PEER METRICS ═══ -->
<div id="peer-tab" class="section">
  <div class="section-title">Peer Comparison — Other Metrics</div>
  <div class="section-sub">
    Market data, third-party ESG ratings (MSCI, Sustainalytics, S&amp;P Global), revenue,
    and composite ESG scores across all six peers.
  </div>

  <div class="grid-2" style="margin-bottom:20px;">
    <div class="card">
      <div class="card-title">Market Capitalization (USD Billions)</div>
      <div style="height:260px;"><canvas id="mktcap-bar"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">Revenue (USD Billions)</div>
      <div style="height:260px;"><canvas id="rev-bar"></canvas></div>
    </div>
  </div>
  <div class="grid-2" style="margin-bottom:20px;">
    <div class="card">
      <div class="card-title">Composite ESG Score (0–10, higher = better)</div>
      <div style="height:260px;"><canvas id="esg-score-bar"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">Sustainalytics Risk Score (lower = better)</div>
      <div style="height:260px;"><canvas id="sustain-bar"></canvas></div>
    </div>
  </div>

  <!-- Peer table -->
  <div class="card">
    <div class="card-title">Full Peer Scorecard</div>
    <table id="peer-table">
      <thead>
        <tr>
          <th>Company</th><th>Ticker</th><th>MSCI Rating</th>
          <th>ESG Score</th><th>Sustainalytics</th><th>S&amp;P ESG Rank</th>
          <th>Market Cap (B)</th><th>Revenue (B)</th>
        </tr>
      </thead>
      <tbody id="peer-tbody"></tbody>
    </table>
  </div>
</div>

<!-- ══════════════════════════════════════════ TAB 4: PRODUCTION TRENDS ═══ -->
<div id="prod-tab" class="section">
  <div class="section-title">Production Trends — S vs W Business (2019–2024)</div>
  <div class="section-sub">
    Paper and packaging production volumes in millions of tons for each business segment.
  </div>

  <div class="grid-2">
    <div class="card">
      <div class="card-title">Paper Production — W Business (USA, M tons)</div>
      <div style="height:260px;"><canvas id="paper-W-chart"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">Total Production — S Business (Europe+LatAm, M tons)</div>
      <div style="height:260px;"><canvas id="total-S-chart"></canvas></div>
    </div>
  </div>

  <div class="card" style="margin-bottom:20px;">
    <div class="card-title">Paper Production Comparison — S vs W Business (M tons)</div>
    <div style="height:300px;"><canvas id="paper-compare-chart"></canvas></div>
  </div>

  <!-- ESG KPI Trends -->
  <div class="section-title" style="margin-top:8px;">ESG KPI Trends — S vs W Business</div>
  <div class="section-sub">Environmental and social KPIs over the reporting period.</div>
  <div class="grid-2">
    <div class="card">
      <div class="card-title">Scope 1 GHG Emissions (tCO₂e)</div>
      <div style="height:260px;"><canvas id="scope1-chart"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">Total Energy Consumption (TWh)</div>
      <div style="height:260px;"><canvas id="energy-chart"></canvas></div>
    </div>
  </div>
  <div class="grid-2">
    <div class="card">
      <div class="card-title">Total Water Withdrawal (Mm³)</div>
      <div style="height:260px;"><canvas id="water-chart"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">Total Employees (Headcount)</div>
      <div style="height:260px;"><canvas id="emp-chart"></canvas></div>
    </div>
  </div>
</div>

<!-- ═════════════════════════════════════════════ TAB 5: DATA QUALITY ═══ -->
<div id="kpi-tab" class="section">
  <div class="section-title">ESG Data Inventory — Quality Assessment</div>
  <div class="section-sub">
    Quality scoring rubric: Accuracy + Completeness + Timeliness + Consistency (max 100 pts).
    Based on the SW Data Inventory workbook.
  </div>

  <div id="quality-cards" class="grid-4" style="margin-bottom:20px;"></div>

  <div class="grid-2">
    <div class="card">
      <div class="card-title">Quality Score Distribution by Pillar</div>
      <div style="height:280px;"><canvas id="quality-donut"></canvas></div>
    </div>
    <div class="card">
      <div class="card-title">Avg Quality Score by Pillar (Target: 80)</div>
      <div style="height:280px;"><canvas id="quality-bar"></canvas></div>
    </div>
  </div>

  <div class="card" style="margin-top:4px;">
    <div class="card-title">Top Data Gaps &amp; Recommended Actions</div>
    <table>
      <thead><tr><th>Pillar</th><th>KPI</th><th>Quality Score</th><th>Grade</th><th>Recommended Action</th></tr></thead>
      <tbody id="gap-tbody"></tbody>
    </table>
  </div>

  <div class="card" style="margin-top:20px;">
    <div class="card-title">Data Gap Analysis (Written Reflection)</div>
    <p style="font-size:.87rem;line-height:1.7;color:#374151;">
    The current information shows several gaps across all pillars.
    <b>Governance:</b> The number of sustained ethics violations is not disclosed due to lack of regulatory mandate,
    though the company has established whistleblowing processes. This does not directly impact carbon footprint analysis.
    <b>Financial:</b> Market capitalization volatility—as a recently formed combined entity in the S&P 500—reflects
    global supply chain transport demand dependency, which links to carbon footprint as product demand drives output.
    <b>Social:</b> Supply chain audits represent the biggest gap; fiber sourcing is third-party validated (FSC/PEFC),
    but smaller suppliers operate under internal regulations with limited disclosure—an indirect carbon risk.
    The gaps reflect a growing company actively working toward short-to-medium-term closure.
    </p>
  </div>
</div>

<script>
const DATA = $js_data_str;

// ── Utilities ──────────────────────────────────────────────────────────────
function showTab(id, el) {{
  document.querySelectorAll('.section').forEach(s => s.classList.remove('active'));
  document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
  document.getElementById(id).classList.add('active');
  el.classList.add('active');
}}

function hexToRgba(hex, alpha) {{
  const r = parseInt(hex.slice(1,3),16),
        g = parseInt(hex.slice(3,5),16),
        b = parseInt(hex.slice(5,7),16);
  return `rgba(${{r}},${{g}},${{b}},${{alpha}})`;
}}

function makeLineDataset(label, data, color, fill=false) {{
  return {{label, data,
    borderColor: color, backgroundColor: hexToRgba(color, fill ? 0.15 : 0),
    pointBackgroundColor: color, pointRadius: 5, tension: 0.3, fill}};
}}

// ── Stat boxes ──────────────────────────────────────────────────────────────
const pm = DATA.production_map;
document.getElementById('w-total-2024').textContent = pm.W.total_2024.toFixed(2);
document.getElementById('s-total-2024').textContent = pm.S.total_2024.toFixed(2);
document.getElementById('combined-total').textContent =
  (pm.W.total_2024 + pm.S.total_2024).toFixed(2);

// ── Production summary table ─────────────────────────────────────────────
(function() {{
  const t = document.getElementById('prod-summary-table');
  const yrs = DATA.prod_years;
  let html = '<thead><tr><th>Business</th><th>KPI</th>';
  yrs.forEach(y => html += `<th>${{y}}</th>`);
  html += '</tr></thead><tbody>';
  Object.keys(DATA.prod_chart).forEach(key => {{
    const d = DATA.prod_chart[key];
    const color = d.business === 'W' ? '#1E40AF' : '#059669';
    html += `<tr><td><b style="color:${{color}}">${{d.business}}</b></td><td>${{d.kpi}}</td>`;
    d.values.forEach(v => html += `<td>${{v.toFixed(2)}}</td>`);
    html += '</tr>';
  }});
  html += '</tbody>';
  t.innerHTML = html;
}})();

// ═══════════════════════════════════════════════════════════ MAP ════════
(function() {{
  const map = L.map('map', {{center:[25, 0], zoom:2}});
  L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png',
    {{attribution:'© OpenStreetMap', maxZoom:18}}).addTo(map);

  function circleIcon(color, isHQ) {{
    return L.divIcon({{
      className:'',
      html:`<div style="width:${{isHQ?18:12}}px;height:${{isHQ?18:12}}px;border-radius:50%;
             background:${{color}};border:2px solid white;
             box-shadow:0 0 0 2px ${{color}},0 2px 6px rgba(0,0,0,.3);"></div>`,
      iconAnchor:[isHQ?9:6, isHQ?9:6]
    }});
  }}

  ['W','S'].forEach(biz => {{
    const bd = pm[biz];
    bd.locations.forEach((loc, i) => {{
      const isHQ = i === 0;
      const marker = L.marker([loc.lat, loc.lon], {{icon: circleIcon(bd.color, isHQ)}}).addTo(map);
      marker.bindPopup(`
        <div style="min-width:160px;">
          <b style="color:${{bd.color}}">${{biz}} Business</b><br/>
          <b>${{loc.name}}</b><br/>
          <span style="font-size:.82rem;color:#555">${{loc.note}}</span><br/>
          <span style="font-size:.78rem;color:#888">Region: ${{bd.region}}</span>
        </div>`);
      if (isHQ) marker.bindTooltip(`<b>${{biz}} HQ</b>`, {{permanent:false}});
    }});
  }});
}})();

// ═══════════════════════════════════════════════════ ESG WEB CHARTS ════
let activeCompanies = new Set(DATA.companies);

function buildPeerToggle() {{
  const div = document.getElementById('peer-toggle');
  div.innerHTML = '';
  DATA.companies.forEach((c, i) => {{
    const btn = document.createElement('button');
    btn.className = 'toggle-btn' + (activeCompanies.has(c) ? ' active' : '');
    btn.textContent = DATA.company_names[i].split(' ')[0] + ' (' + c + ')';
    btn.style.borderColor = DATA.colors[i];
    btn.onclick = () => {{
      if (activeCompanies.has(c)) activeCompanies.delete(c);
      else activeCompanies.add(c);
      btn.classList.toggle('active');
      updateRadars();
    }};
    div.appendChild(btn);
  }});
}}
buildPeerToggle();

function radarDatasets(scoresObj, cats) {{
  return DATA.companies
    .filter(c => activeCompanies.has(c))
    .map((c, _) => {{
      const i = DATA.companies.indexOf(c);
      return {{
        label: DATA.company_names[i],
        data: scoresObj[c],
        borderColor: DATA.colors[i],
        backgroundColor: hexToRgba(DATA.colors[i], 0.12),
        pointBackgroundColor: DATA.colors[i],
        pointRadius: 4, borderWidth: 2
      }};
    }});
}}

const radarOpts = (cats) => ({{
  responsive:true, maintainAspectRatio:false,
  scales:{{r:{{min:0,max:10,ticks:{{stepSize:2,font:{{size:9}}}},
              pointLabels:{{font:{{size:9}},wrap:true}}}}}},
  plugins:{{legend:{{position:'bottom',labels:{{boxWidth:12,font:{{size:10}}}}}}}}
}});

let envChart, socChart, govChart, pillarBarChart;

function updateRadars() {{
  [envChart, socChart, govChart].forEach(ch => ch && ch.destroy());
  
  envChart = new Chart(document.getElementById('env-radar'), {{
    type:'radar',
    data:{{labels:DATA.env_categories.map(c=>c.replace('Environmental ','Env. ')),
           datasets: radarDatasets(DATA.env_scores, DATA.env_categories)}},
    options: radarOpts(DATA.env_categories)
  }});
  socChart = new Chart(document.getElementById('soc-radar'), {{
    type:'radar',
    data:{{labels:DATA.soc_categories,
           datasets: radarDatasets(DATA.soc_scores, DATA.soc_categories)}},
    options: radarOpts(DATA.soc_categories)
  }});
  govChart = new Chart(document.getElementById('gov-radar'), {{
    type:'radar',
    data:{{labels:DATA.gov_categories,
           datasets: radarDatasets(DATA.gov_scores, DATA.gov_categories)}},
    options: radarOpts(DATA.gov_categories)
  }});
}}
updateRadars();

// Pillar bar
(function(){{
  const labels = ['Environmental','Social','Governance'];
  const datasets = DATA.companies.map((c,i) => ({{
    label: c,
    data: [DATA.pillar_summary[c].E, DATA.pillar_summary[c].S, DATA.pillar_summary[c].G],
    backgroundColor: hexToRgba(DATA.colors[i], 0.8),
    borderColor: DATA.colors[i], borderWidth:1
  }}));
  new Chart(document.getElementById('pillar-bar'),{{
    type:'bar',
    data:{{labels, datasets}},
    options:{{responsive:true,maintainAspectRatio:false,
      scales:{{y:{{min:0,max:10,title:{{display:true,text:'Score (0-10)'}}}}}},
      plugins:{{legend:{{position:'bottom',labels:{{boxWidth:12,font:{{size:10}}}}}}}}
    }}
  }});
}})();

// ═══════════════════════════════════════════════════ PEER METRICS ════
(function(){{
  const comps = DATA.companies;
  const names = DATA.company_names;
  const meta  = DATA.peer_meta;
  const colors = DATA.colors;

  function barChart(id, label, getter, reverse) {{
    const vals = comps.map(c => getter(meta[c]));
    const sorted = [...comps.map((c,i)=>([c,i,vals[i]]))]
                     .sort((a,b)=> reverse ? a[2]-b[2] : b[2]-a[2]);
    new Chart(document.getElementById(id), {{
      type:'bar',
      data:{{
        labels: sorted.map(x=>x[0]),
        datasets:[{{
          label,
          data: sorted.map(x=>x[2]),
          backgroundColor: sorted.map(x=>hexToRgba(colors[x[1]],0.85)),
          borderColor: sorted.map(x=>colors[x[1]]),
          borderWidth:1
        }}]
      }},
      options:{{responsive:true,maintainAspectRatio:false,
        plugins:{{legend:{{display:false}}}},
        scales:{{y:{{beginAtZero:true}}}}
      }}
    }});
  }}

  barChart('mktcap-bar','Market Cap (USD B)', m=>m.mkt_cap_b, false);
  barChart('rev-bar','Revenue (USD B)', m=>m.revenue_b, false);
  barChart('esg-score-bar','ESG Score (0-10)', m=>m.esg_score, false);
  barChart('sustain-bar','Sustainalytics Risk Score (lower=better)', m=>m.sustainalytics, true);

  // Table
  const tbody = document.getElementById('peer-tbody');
  comps.forEach((c,i) => {{
    const m = meta[c];
    const msciColor = m.msci === 'AAA' ? 'pill-green' : m.msci === 'AA' ? 'pill-blue' :
                      m.msci === 'BB' ? 'pill-yellow' : 'pill-gray';
    tbody.innerHTML += `<tr>
      <td><b style="color:${{colors[i]}}">${{m.name}}</b></td>
      <td><span class="pill pill-blue">${{c}}</span></td>
      <td><span class="pill ${{msciColor}}">${{m.msci || 'N/A'}}</span></td>
      <td>${{m.esg_score.toFixed(2)}}</td>
      <td>${{m.sustainalytics.toFixed(2)}}</td>
      <td>${{m.sp_rank || 'N/A'}}</td>
      <td>${{m.mkt_cap_b > 0 ? '$'+m.mkt_cap_b.toFixed(2)+'B' : 'N/A'}}</td>
      <td>${{m.revenue_b > 0 ? '$'+m.revenue_b.toFixed(2)+'B' : 'N/A'}}</td>
    </tr>`;
  }});
}})();

// ══════════════════════════════════════════════ PRODUCTION TRENDS ════
(function(){{
  const yrs = DATA.prod_years;
  const pc  = DATA.prod_chart;

  function lineChart(id, datasets, title) {{
    new Chart(document.getElementById(id), {{
      type:'line', data:{{labels:yrs, datasets}},
      options:{{responsive:true,maintainAspectRatio:false,
        plugins:{{legend:{{position:'bottom',labels:{{boxWidth:12}}}},
                 title:{{display:false}}}},
        scales:{{y:{{title:{{display:true,text:'M tons'}}}}}}
      }}
    }});
  }}

  // W Paper
  if(pc['W_Paper Production']) lineChart('paper-W-chart',
    [makeLineDataset('W Paper',pc['W_Paper Production'].values,'#1E40AF',true)]);

  // S Total
  if(pc['S_Total Production']) lineChart('total-S-chart',
    [makeLineDataset('S Total',pc['S_Total Production'].values,'#059669',true)]);

  // Comparison
  const dss = [];
  if(pc['S_Paper Production']) dss.push(makeLineDataset('S Paper',pc['S_Paper Production'].values,'#059669'));
  if(pc['W_Paper Production']) dss.push(makeLineDataset('W Paper',pc['W_Paper Production'].values,'#1E40AF'));
  if(dss.length) lineChart('paper-compare-chart', dss);

  // ESG KPI charts
  function esgLine(id, sData, wData, label, yLabel) {{
    new Chart(document.getElementById(id),{{
      type:'line',
      data:{{labels:DATA.esg_years,
             datasets:[
               makeLineDataset('S Business (SK)',sData,'#059669',false),
               makeLineDataset('W Business (WRK)',wData,'#1E40AF',false)
             ]}},
      options:{{responsive:true,maintainAspectRatio:false,
        plugins:{{legend:{{position:'bottom',labels:{{boxWidth:12}}}}}},
        scales:{{y:{{title:{{display:true,text:yLabel}}}}}}
      }}
    }});
  }}
  esgLine('scope1-chart',DATA.scope1_S,DATA.scope1_W,'Scope 1','tCO₂e');
  esgLine('energy-chart',DATA.energy_S,DATA.energy_W,'Energy','TWh');
  esgLine('water-chart', DATA.water_S, DATA.water_W, 'Water','Mm³');
  esgLine('emp-chart',   DATA.employees_S,DATA.employees_W,'Employees','Headcount');
}})();

// ══════════════════════════════════════════════ DATA QUALITY ════
(function(){{
  const qs = DATA.quality_summary;
  const pillars = Object.keys(qs);
  const qColors = {{'Environmental':'#059669','Social':'#3B82F6','Governance':'#7C3AED','Financial':'#D97706'}};

  const qCards = document.getElementById('quality-cards');
  pillars.forEach(p => {{
    const d = qs[p];
    const score = typeof d.avg_score === 'number' ? d.avg_score.toFixed(1) : 'N/A';
    const scoreNum = parseFloat(score);
    const grade = scoreNum >= 80 ? ['HIGH','pill-green'] :
                  scoreNum >= 60 ? ['ACCEPTABLE','pill-blue'] :
                  scoreNum >= 40 ? ['CAUTION','pill-yellow'] : ['INSUFFICIENT','pill-red'];
    qCards.innerHTML += `
      <div class="stat-box" style="border-color:${{qColors[p]}}">
        <div style="font-size:.75rem;font-weight:700;color:${{qColors[p]}};text-transform:uppercase;margin-bottom:6px;">${{p}}</div>
        <div class="val" style="color:${{qColors[p]}}">${{score}}</div>
        <div class="lbl">Avg Quality Score</div>
        <div style="margin-top:6px;"><span class="pill ${{grade[1]}}">${{grade[0]}}</span></div>
        <div class="lbl" style="margin-top:6px;">${{d.total}} KPIs · ${{d.high}} High · ${{d.acceptable}} Acceptable</div>
      </div>`;
  }});

  // Donut
  new Chart(document.getElementById('quality-donut'),{{
    type:'doughnut',
    data:{{
      labels:['High Quality','Acceptable','Needs Improvement'],
      datasets:[{{
        data: [
          pillars.reduce((a,p)=>a+qs[p].high,0),
          pillars.reduce((a,p)=>a+qs[p].acceptable,0),
          pillars.reduce((a,p)=>a+qs[p].needs_improvement,0)
        ],
        backgroundColor:['#10B981','#3B82F6','#F59E0B'],
        borderWidth:2
      }}]
    }},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{position:'bottom',labels:{{boxWidth:12}}}}}}
    }}
  }});

  // Bar
  new Chart(document.getElementById('quality-bar'),{{
    type:'bar',
    data:{{
      labels:pillars,
      datasets:[
        {{label:'Avg Score',data:pillars.map(p=>qs[p].avg_score||0),
          backgroundColor:pillars.map(p=>hexToRgba(qColors[p],0.8)),
          borderColor:pillars.map(p=>qColors[p]),borderWidth:1}},
        {{label:'Target (80)',data:pillars.map(()=>80),
          type:'line',borderColor:'#DC2626',borderDash:[5,5],
          borderWidth:2,pointRadius:0,fill:false}}
      ]
    }},
    options:{{responsive:true,maintainAspectRatio:false,
      scales:{{y:{{min:0,max:100}}}},
      plugins:{{legend:{{position:'bottom',labels:{{boxWidth:12}}}}}}
    }}
  }});

  // Gaps table
  const gt = document.getElementById('gap-tbody');
  DATA.data_gaps.forEach(g => {{
    const s = g.score;
    const grade = s>=80?['HIGH','pill-green']:s>=60?['ACCEPTABLE','pill-blue']:
                  s>=40?['CAUTION','pill-yellow']:['INSUFFICIENT','pill-red'];
    gt.innerHTML += `<tr>
      <td><span class="pill" style="background:${{hexToRgba(qColors[g.pillar]||'#6B7280',0.15)}};color:${{qColors[g.pillar]||'#374151'}}">${{g.pillar}}</span></td>
      <td>${{g.kpi}}</td>
      <td style="font-weight:700">${{s}}/100</td>
      <td><span class="pill ${{grade[1]}}">${{grade[0]}}</span></td>
      <td style="font-size:.82rem;color:#374151">${{g.action}}</td>
    </tr>`;
  }});
}})();
</script>
</body>
</html>"""

# Write to file
out_path = "/mnt/user-data/outputs/SW_ESG_Dashboard.html"
with open(out_path, "w", encoding="utf-8") as f:
    f.write(html)

print(f"✅  Dashboard written to {out_path}  ({len(html)//1024} KB)")
