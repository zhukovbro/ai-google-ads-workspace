#!/usr/bin/env python3
"""
Demo SaaS — Simple Google Ads Plan-vs-Fact Traffic Light Script.

Automatically discovers all monthly folders in reports/YYYY-MM/,
uses the latest month as Current and the prior month as Previous,
and generates:
  - output/dashboard.html
  - output/next-meeting-brief.md
"""

from __future__ import annotations

import csv
from datetime import datetime
import json
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parent.parent
REPORTS_DIR = ROOT / "reports"
OUT_DIR = ROOT / "output"
OUT_HTML = OUT_DIR / "dashboard.html"
OUT_BRIEF = OUT_DIR / "next-meeting-brief.md"

MONTH_DIR_RE = re.compile(r"^\d{4}-\d{2}$")

# Plan targets & Traffic Light thresholds (matches context/company.md)
PLAN = {
    "spend": 15000.0,
    "cac": 95.0,       # Green <= 95, Yellow 96..105, Red > 105
    "aov": 120.0,      # Green >= 120, Yellow 108..119, Red < 108
    "roas": 1.20,      # Green >= 120%, Yellow 100..119%, Red < 100%
    "cr_reg_purch": 0.08,
}


def discover_month_reports() -> list[tuple[str, Path]]:
    """Find all reports/YYYY-MM folders containing a CSV (or XLSX) report."""
    found: list[tuple[str, Path]] = []
    if not REPORTS_DIR.exists():
        raise FileNotFoundError(f"Reports directory not found: {REPORTS_DIR}")

    for subdir in sorted(REPORTS_DIR.iterdir()):
        if not subdir.is_dir() or not MONTH_DIR_RE.match(subdir.name):
            continue
        csv_files = sorted(p for p in subdir.glob("*.csv") if not p.name.startswith("~$"))
        if csv_files:
            found.append((subdir.name, csv_files[0]))
            continue
        xlsx_files = sorted(p for p in subdir.glob("*.xlsx") if not p.name.startswith("~$"))
        if xlsx_files:
            found.append((subdir.name, xlsx_files[0]))

    if not found:
        raise FileNotFoundError(
            f"No YYYY-MM report folders with .csv/.xlsx files found in {REPORTS_DIR}"
        )
    return found


def month_labels(ym: str) -> dict[str, str]:
    dt = datetime.strptime(ym, "%Y-%m")
    next_year = dt.year + (1 if dt.month == 12 else 0)
    next_month = 1 if dt.month == 12 else dt.month + 1
    next_dt = datetime(next_year, next_month, 1)
    return {
        "ym": ym,
        "full": dt.strftime("%B %Y"),
        "short": dt.strftime("%b"),
        "short_year": dt.strftime("%b %Y"),
        "next_full": next_dt.strftime("%B %Y"),
    }


def _row_to_campaign(r: dict) -> dict | None:
    name = str(r.get("Campaign", "") or "").strip()
    if not name or name.upper() == "TOTAL":
        return None
    cost = float(r["Cost"])
    clicks = int(float(r["Clicks"]))
    signups = float(r["Sign-ups"])
    purch = float(r["Purchases"])
    rev = float(r["Revenue"])
    status = str(r.get("Status", "") or "").strip()
    return {
        "campaign": name,
        "cost": cost,
        "clicks": clicks,
        "sign_ups": signups,
        "purchases": purch,
        "revenue": rev,
        "status_note": status,
        "cpl": round(cost / signups, 2) if signups else 0.0,
        "cac": round(cost / purch, 2) if purch else 0.0,
        "aov": round(rev / purch, 2) if purch else 0.0,
        "roas": round(rev / cost, 4) if cost else 0.0,
        "cr": round(purch / signups, 4) if signups else 0.0,
    }


def load_campaigns(path: Path) -> list[dict]:
    rows: list[dict] = []
    if path.suffix.lower() == ".csv":
        with path.open("r", encoding="utf-8-sig") as f:
            for r in csv.DictReader(f):
                item = _row_to_campaign(r)
                if item:
                    rows.append(item)
    elif path.suffix.lower() == ".xlsx":
        import openpyxl

        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        headers = [str(c.value).strip() if c.value is not None else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
        for row in ws.iter_rows(min_row=2, values_only=True):
            r = dict(zip(headers, row))
            item = _row_to_campaign(r)
            if item:
                rows.append(item)
    else:
        raise ValueError(f"Unsupported report format: {path}")
    return rows


def summarize(rows: list[dict]) -> dict:
    cost = sum(r["cost"] for r in rows)
    clicks = sum(r["clicks"] for r in rows)
    signups = sum(r["sign_ups"] for r in rows)
    purch = sum(r["purchases"] for r in rows)
    rev = sum(r["revenue"] for r in rows)
    return {
        "cost": round(cost, 2),
        "clicks": clicks,
        "sign_ups": round(signups, 1),
        "purchases": round(purch, 1),
        "revenue": round(rev, 2),
        "cpl": round(cost / signups, 2) if signups else 0.0,
        "cac": round(cost / purch, 2) if purch else 0.0,
        "aov": round(rev / purch, 2) if purch else 0.0,
        "roas": round(rev / cost, 4) if cost else 0.0,
        "cr": round(purch / signups, 4) if signups else 0.0,
    }


def score_campaign(c: dict) -> dict:
    if c["roas"] >= 1.20 and c["cac"] <= 95.0:
        light, action, delta = "GREEN", "SCALE +25%", 0.25
        reason = f"Strong ROAS ({c['roas']*100:.0f}%) and CAC (${c['cac']:.0f} <= $95) — ready to scale."
    elif c["roas"] >= 1.00 and c["cac"] <= 105.0:
        light, action, delta = "YELLOW", "FIX & HOLD", 0.0
        reason = f"Near target (ROAS {c['roas']*100:.0f}%, CAC ${c['cac']:.0f}) — hold budget and optimize."
    else:
        light, action, delta = "RED", "CUT -70%", -0.70
        reason = f"High CAC (${c['cac']:.0f}) and {c['roas']*100:.0f}% ROAS are dragging total profit down."
    return {**c, "light": light, "action": action, "delta": delta, "reason": reason}


def score_kpis(prev_tot: dict | None, curr_tot: dict, prev_label: str) -> list[dict]:
    def light_high(val: float, green_min: float, yellow_min: float) -> str:
        return "GREEN" if val >= green_min else ("YELLOW" if val >= yellow_min else "RED")

    def light_low(val: float, green_max: float, yellow_max: float) -> str:
        return "GREEN" if val <= green_max else ("YELLOW" if val <= yellow_max else "RED")

    spend_diff = abs(curr_tot["cost"] - PLAN["spend"]) / PLAN["spend"]
    spend_light = "GREEN" if spend_diff <= 0.15 else ("YELLOW" if spend_diff <= 0.25 else "RED")

    return [
        {
            "label": "Monthly Spend",
            "actual": f"${curr_tot['cost']:,.0f}",
            "plan": f"${PLAN['spend']:,.0f}",
            "prev": f"${prev_tot['cost']:,.0f}" if prev_tot else "—",
            "prev_label": prev_label,
            "light": spend_light,
        },
        {
            "label": "CAC (Cost / Purchase)",
            "actual": f"${curr_tot['cac']:,.2f}",
            "plan": f"≤ ${PLAN['cac']:.0f}",
            "prev": f"${prev_tot['cac']:,.2f}" if prev_tot else "—",
            "prev_label": prev_label,
            "light": light_low(curr_tot["cac"], 95.0, 105.0),
        },
        {
            "label": "AOV (Avg. 1st Check)",
            "actual": f"${curr_tot['aov']:,.2f}",
            "plan": f"≥ ${PLAN['aov']:.0f}",
            "prev": f"${prev_tot['aov']:,.2f}" if prev_tot else "—",
            "prev_label": prev_label,
            "light": light_high(curr_tot["aov"], 120.0, 108.0),
        },
        {
            "label": "ROAS (Rev / Spend)",
            "actual": f"{curr_tot['roas']*100:.1f}%",
            "plan": f"≥ {PLAN['roas']*100:.0f}%",
            "prev": f"{prev_tot['roas']*100:.1f}%" if prev_tot else "—",
            "prev_label": prev_label,
            "light": light_high(curr_tot["roas"], 1.20, 1.00),
        },
    ]


def overall_account_light(kpis: list[dict], campaigns: list[dict]) -> str:
    if all(k["light"] == "GREEN" for k in kpis):
        return "GREEN"
    if any(k["light"] == "RED" for k in kpis) and sum(1 for c in campaigns if c["light"] == "RED") >= 2:
        return "RED"
    return "YELLOW"


def build_meeting_brief(
    kpis: list[dict],
    campaigns: list[dict],
    curr_tot: dict,
    curr_meta: dict[str, str],
    prev_meta: dict[str, str] | None,
) -> str:
    proj_spend = sum(c["cost"] * (1 + c["delta"]) for c in campaigns)
    proj_rev = sum(c["revenue"] * (1 + c["delta"]) for c in campaigns)
    proj_purch = sum(c["purchases"] * (1 + c["delta"]) for c in campaigns)
    proj_cac = proj_spend / proj_purch if proj_purch else 0.0
    proj_roas = proj_rev / proj_spend if proj_spend else 0.0

    emoji = {"GREEN": "🟢", "YELLOW": "🟡", "RED": "🔴"}
    style_map = {
        "GREEN": "fill:#dcfce7,stroke:#16a34a",
        "YELLOW": "fill:#fef3c7,stroke:#d97706",
        "RED": "fill:#fee2e2,stroke:#dc2626",
    }

    prev_col = f"{prev_meta['short']} Actual" if prev_meta else "Prev"
    kpi_rows = "\n".join(
        f"| **{k['label']}** | {k['plan']} | {k['prev']} | **{k['actual']}** | {emoji[k['light']]} {k['light']} |"
        for k in kpis
    )
    camp_rows = "\n".join(
        f"| **{c['campaign']}** | {emoji[c['light']]} {c['light']} | ${c['cost']:,.0f} | {c['purchases']:.0f} | ${c['cac']:.2f} | {c['roas']*100:.0f}% | **{c['action']}** |"
        for c in campaigns
    )

    roas_light = "GREEN" if curr_tot["roas"] >= 1.20 else ("YELLOW" if curr_tot["roas"] >= 1.00 else "RED")
    cac_light = "GREEN" if curr_tot["cac"] <= 95.0 else ("YELLOW" if curr_tot["cac"] <= 105.0 else "RED")
    proj_cac_light = "GREEN" if proj_cac <= 95.0 else ("YELLOW" if proj_cac <= 105.0 else "RED")
    proj_roas_light = "GREEN" if proj_roas >= 1.20 else ("YELLOW" if proj_roas >= 1.00 else "RED")

    mermaid_nodes = []
    mermaid_edges = []
    mermaid_styles = []
    for idx, c in enumerate(campaigns, start=1):
        cid = f"C{idx}"
        aid = f"A{idx}"
        short_name = c["campaign"].replace('"', "'")
        mermaid_nodes.append(
            f'    A --> {cid}["{idx}. {short_name}<br/>ROAS {c["roas"]*100:.0f}% · CAC ${c["cac"]:.0f} {emoji[c["light"]]}"]'
        )
        mermaid_edges.append(f'    {cid} --> {aid}["{c["action"]}"]')
        mermaid_styles.append(f"    style {cid} {style_map[c['light']]}")

    decisions = []
    for idx, c in enumerate(campaigns, start=1):
        dollar_delta = c["cost"] * c["delta"]
        if c["light"] == "GREEN":
            decisions.append(
                f"{idx}. 🟢 **Scale `{c['campaign']}` (+25% / +${dollar_delta:,.0f}):** "
                f"ROAS is `{c['roas']*100:.0f}%` and CAC is `${c['cac']:.0f}` ({c['status_note']})."
            )
        elif c["light"] == "YELLOW":
            decisions.append(
                f"{idx}. 🟡 **Fix & Hold `{c['campaign']}` ($0 change):** "
                f"ROAS is `{c['roas']*100:.0f}%`, CAC `${c['cac']:.0f}` — address `{c['status_note']}` before scaling."
            )
        else:
            decisions.append(
                f"{idx}. 🔴 **Cut `{c['campaign']}` (-70% / -${abs(dollar_delta):,.0f}):** "
                f"ROAS is `{c['roas']*100:.0f}%`, CAC `${c['cac']:.0f}` — pause weak ads ({c['status_note']})."
            )

    spend_diff = curr_tot["cost"] - proj_spend
    spend_note = (
        f"saves **`${spend_diff:,.0f}/mo`**"
        if spend_diff >= 0
        else f"invests **`+${abs(spend_diff):,.0f}/mo`** into 🟢 winners"
    )

    return f"""# Next Marketing Sync — Demo SaaS (1-Page Brief)

## 1. Account Traffic Light ({curr_meta['short_year']} vs. Plan)

| Metric | Plan | {prev_col} | {curr_meta['short']} Actual | Status |
| :--- | :---: | :---: | :---: | :---: |
{kpi_rows}

---

## 2. {len(campaigns)} Campaigns — Scale, Fix, or Cut

```mermaid
flowchart LR
    A["{curr_meta['short']} Account<br/>Spend ${curr_tot['cost']:,.0f} · ROAS {curr_tot['roas']*100:.0f}% {emoji[roas_light]}"]
{chr(10).join(mermaid_nodes)}

{chr(10).join(mermaid_edges)}

{chr(10).join(mermaid_styles)}
```

| Campaign | Light | Spend | Purchases | CAC | ROAS | Next Step |
| :--- | :---: | ---: | ---: | ---: | ---: | :--- |
{camp_rows}

---

## 3. Decisions for This Meeting ({len(campaigns)} Actions)

{chr(10).join(decisions)}

### Projected Result for {curr_meta['next_full']}
- **Spend:** `${curr_tot['cost']:,.0f}` → **`${proj_spend:,.0f}`** ({spend_note})
- **CAC:** `${curr_tot['cac']:.2f}` {emoji[cac_light]} → **`${proj_cac:.2f}`** {emoji[proj_cac_light]} (target `≤ $95`)
- **ROAS:** `{curr_tot['roas']*100:.1f}%` {emoji[roas_light]} → **`{proj_roas*100:.1f}%`** {emoji[proj_roas_light]} (target `≥ 120%`)
"""


def build_html(
    kpis: list[dict],
    campaigns: list[dict],
    curr_tot: dict,
    curr_meta: dict[str, str],
    history_labels: list[str],
) -> str:
    n_green = sum(1 for c in campaigns if c["light"] == "GREEN")
    n_yellow = sum(1 for c in campaigns if c["light"] == "YELLOW")
    n_red = sum(1 for c in campaigns if c["light"] == "RED")
    header_pill_light = overall_account_light(kpis, campaigns)
    history_text = " → ".join(history_labels)

    payload = json.dumps(
        {
            "kpis": kpis,
            "campaigns": campaigns,
            "curr": curr_tot,
            "meta": curr_meta,
        },
        indent=2,
    )
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Demo SaaS — Google Ads Traffic Light ({curr_meta['full']})</title>
<style>
  :root {{
    --bg: #f8fafc;
    --card: #ffffff;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --green: #16a34a;
    --green-bg: #dcfce7;
    --yellow: #d97706;
    --yellow-bg: #fef3c7;
    --red: #dc2626;
    --red-bg: #fee2e2;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", sans-serif;
    background: var(--bg);
    color: var(--text);
  }}
  .page {{
    max-width: 1020px;
    margin: 0 auto;
    padding: 36px 28px 64px;
  }}
  header {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
    margin-bottom: 28px;
  }}
  .brand {{
    display: flex;
    align-items: center;
    gap: 14px;
  }}
  .logo {{
    width: 46px;
    height: 46px;
    border-radius: 12px;
    background: #0f172a;
    color: #fff;
    font-weight: 800;
    font-size: 18px;
    display: grid;
    place-items: center;
  }}
  h1 {{ margin: 0; font-size: 24px; letter-spacing: -0.02em; }}
  .sub {{ margin: 4px 0 0; font-size: 14px; color: var(--muted); }}

  .pill {{
    display: inline-flex;
    align-items: center;
    gap: 6px;
    padding: 5px 12px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 700;
    white-space: nowrap;
  }}
  .pill.GREEN {{ background: var(--green-bg); color: #166534; }}
  .pill.YELLOW {{ background: var(--yellow-bg); color: #92400e; }}
  .pill.RED {{ background: var(--red-bg); color: #991b1b; }}

  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 16px;
    margin-bottom: 24px;
  }}
  @media (max-width: 780px) {{ .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }} }}
  .kpi {{
    background: var(--card);
    border: 1px solid var(--border);
    border-top: 5px solid var(--border);
    border-radius: 16px;
    padding: 20px;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
  }}
  .kpi.GREEN {{ border-top-color: var(--green); }}
  .kpi.YELLOW {{ border-top-color: var(--yellow); }}
  .kpi.RED {{ border-top-color: var(--red); }}
  .kpi-head {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    font-size: 13px;
    font-weight: 600;
    color: var(--muted);
  }}
  .kpi-num {{
    font-size: 32px;
    font-weight: 800;
    margin: 12px 0 8px;
    letter-spacing: -0.02em;
  }}
  .kpi-foot {{
    font-size: 13px;
    color: var(--muted);
  }}

  .card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 24px;
    margin-bottom: 24px;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
  }}
  .card h2 {{
    margin: 0 0 4px;
    font-size: 18px;
  }}
  .card p.hint {{
    margin: 0 0 18px;
    font-size: 14px;
    color: var(--muted);
  }}

  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 15px;
  }}
  th, td {{
    padding: 14px 12px;
    border-bottom: 1px solid var(--border);
    text-align: right;
  }}
  th {{
    font-size: 12px;
    text-transform: uppercase;
    letter-spacing: 0.04em;
    color: var(--muted);
    background: #f8fafc;
  }}
  th:first-child, td:first-child, th.left, td.left {{ text-align: left; }}
  tr:last-child td {{ border-bottom: none; }}

  .sim-grid {{
    display: grid;
    grid-template-columns: 1.25fr 1fr;
    gap: 24px;
    align-items: center;
  }}
  @media (max-width: 780px) {{ .sim-grid {{ grid-template-columns: 1fr; }} }}
  .slider-row {{
    display: grid;
    grid-template-columns: 1fr 140px 64px;
    gap: 14px;
    align-items: center;
    padding: 12px 0;
    border-bottom: 1px dashed var(--border);
    font-size: 14px;
  }}
  .slider-row:last-child {{ border-bottom: none; }}
  .slider-row input {{ width: 100%; accent-color: #2563eb; cursor: pointer; }}
  .result-grid {{
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 12px;
  }}
  .res-box {{
    background: #f8fafc;
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 14px;
    text-align: center;
  }}
  .res-lbl {{ font-size: 12px; color: var(--muted); font-weight: 600; text-transform: uppercase; }}
  .res-val {{ font-size: 22px; font-weight: 800; margin: 6px 0; }}
  .res-sub {{ font-size: 12px; color: var(--muted); }}
  .reset-btn {{
    padding: 7px 14px;
    border-radius: 999px;
    border: 1px solid var(--border);
    background: #fff;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
  }}
  .reset-btn:hover {{ background: #f1f5f9; }}
</style>
</head>
<body>
<div class="page">
  <header>
    <div class="brand">
      <div class="logo">DS</div>
      <div>
        <h1>Demo SaaS — Google Ads Traffic Light</h1>
        <p class="sub">{curr_meta['full']} · {len(campaigns)} Campaigns · Loaded: {history_text}</p>
      </div>
    </div>
    <span class="pill {header_pill_light}">{n_green} 🟢 Scale · {n_yellow} 🟡 Fix · {n_red} 🔴 Cut</span>
  </header>

  <section class="kpi-grid" id="kpis"></section>

  <section class="card">
    <h2>1. Spend vs. Revenue by Campaign</h2>
    <p class="hint">Gray = Ad Spend · Colored = Revenue (🟢 Scale · 🟡 Fix · 🔴 Cut)</p>
    <div id="chart"></div>
  </section>

  <section class="card">
    <h2>2. Campaign Traffic Light &amp; Actions</h2>
    <p class="hint">Simple 1-2-3 decision table for the next marketing sync</p>
    <table>
      <thead>
        <tr>
          <th>Campaign</th>
          <th>Light</th>
          <th>Spend</th>
          <th>Purchases</th>
          <th>CAC</th>
          <th>ROAS</th>
          <th class="left">Action</th>
        </tr>
      </thead>
      <tbody id="tableBody"></tbody>
    </table>
  </section>

  <section class="card">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
      <div>
        <h2 style="margin:0;">3. What-If Budget Simulator ({curr_meta['next_full']} Plan)</h2>
        <p class="hint" style="margin:4px 0 0;">Move the sliders to test budget changes for next month</p>
      </div>
      <button class="reset-btn" id="resetBtn" type="button">Reset to Recommended</button>
    </div>
    <div class="sim-grid">
      <div id="sliders"></div>
      <div class="result-grid" id="simResult"></div>
    </div>
  </section>
</div>

<script>
const DATA = {payload};
const emoji = (l) => l === "GREEN" ? "🟢" : l === "YELLOW" ? "🟡" : "🔴";

// KPI Cards
document.getElementById("kpis").innerHTML = DATA.kpis.map(k => `
  <div class="kpi ${{k.light}}">
    <div class="kpi-head">
      <span>${{k.label}}</span>
      <span class="pill ${{k.light}}">${{emoji(k.light)}} ${{k.light}}</span>
    </div>
    <div class="kpi-num">${{k.actual}}</div>
    <div class="kpi-foot">Plan: <strong>${{k.plan}}</strong> · ${{k.prev_label}}: ${{k.prev}}</div>
  </div>
`).join("");

// Clean Big Bar Chart
(() => {{
  const cs = DATA.campaigns;
  const W = 920, H = 230, padL = 250, padR = 120, padT = 16, padB = 34;
  const maxV = Math.max(...cs.flatMap(c => [c.cost, c.revenue])) * 1.12;
  const rowH = (H - padT - padB) / cs.length;
  const barH = 18;
  const colorOf = (l) => l === "GREEN" ? "#16a34a" : l === "YELLOW" ? "#d97706" : "#dc2626";

  let svg = `<svg viewBox="0 0 ${{W}} ${{H}}" width="100%" style="display:block;">`;
  for (let i = 0; i <= 4; i++) {{
    const v = (maxV / 4) * i;
    const x = padL + ((W - padL - padR) * i) / 4;
    svg += `<line x1="${{x}}" y1="${{padT}}" x2="${{x}}" y2="${{H - padB}}" stroke="#e2e8f0" stroke-dasharray="4,4" />`;
    svg += `<text x="${{x}}" y="${{H - 10}}" text-anchor="middle" font-size="12" fill="#64748b">$${{Math.round(v/1000)}}k</text>`;
  }}
  cs.forEach((c, idx) => {{
    const yc = padT + idx * rowH + rowH / 2;
    const wCost = (c.cost / maxV) * (W - padL - padR);
    const wRev = (c.revenue / maxV) * (W - padL - padR);
    const col = colorOf(c.light);
    svg += `<text x="${{padL - 14}}" y="${{yc + 5}}" text-anchor="end" font-size="14" font-weight="700" fill="#0f172a">${{c.campaign}}</text>`;
    svg += `<rect x="${{padL}}" y="${{yc - barH - 2}}" width="${{wCost}}" height="${{barH}}" rx="5" fill="#94a3b8" />`;
    svg += `<rect x="${{padL}}" y="${{yc + 2}}" width="${{wRev}}" height="${{barH}}" rx="5" fill="${{col}}" />`;
    svg += `<text x="${{W - padR + 14}}" y="${{yc + 6}}" font-size="15" font-weight="800" fill="${{col}}">${{Math.round(c.roas * 100)}}% ROAS</text>`;
  }});
  svg += `</svg>`;
  document.getElementById("chart").innerHTML = svg;
}})();

// Campaign Table
document.getElementById("tableBody").innerHTML = DATA.campaigns.map(c => `
  <tr>
    <td>
      <strong>${{c.campaign}}</strong>
      <div style="font-size:12px;color:#64748b;margin-top:2px;">${{c.status_note}}</div>
    </td>
    <td><span class="pill ${{c.light}}">${{emoji(c.light)}} ${{c.light}}</span></td>
    <td>$${{c.cost.toLocaleString()}}</td>
    <td>${{c.purchases}}</td>
    <td>$${{c.cac.toFixed(2)}}</td>
    <td><strong>${{Math.round(c.roas * 100)}}%</strong></td>
    <td class="left"><span class="pill ${{c.light}}">${{c.action}}</span></td>
  </tr>
`).join("");

// 3-Slider Simulator
const state = DATA.campaigns.map(c => Math.round(c.delta * 100));

function renderSim() {{
  document.getElementById("sliders").innerHTML = DATA.campaigns.map((c, i) => `
    <div class="slider-row">
      <div><strong>${{c.campaign}}</strong><div style="font-size:12px;color:#64748b;">Now $${{c.cost.toLocaleString()}}</div></div>
      <input type="range" min="-100" max="60" step="5" value="${{state[i]}}" data-i="${{i}}" />
      <div id="sv-${{i}}" style="text-align:right;font-weight:800;color:${{state[i] > 0 ? '#16a34a' : state[i] < 0 ? '#dc2626' : '#475569'}};">
        ${{state[i] >= 0 ? "+" : ""}}${{state[i]}}%
      </div>
    </div>
  `).join("");
  document.querySelectorAll("#sliders input").forEach(inp => {{
    inp.addEventListener("input", (e) => {{
      const i = Number(e.target.dataset.i);
      state[i] = Number(e.target.value);
      const el = document.getElementById(`sv-${{i}}`);
      el.textContent = (state[i] >= 0 ? "+" : "") + state[i] + "%";
      el.style.color = state[i] > 0 ? "#16a34a" : state[i] < 0 ? "#dc2626" : "#475569";
      updateSim();
    }});
  }});
  updateSim();
}}

function updateSim() {{
  let spend = 0, rev = 0, purch = 0;
  DATA.campaigns.forEach((c, i) => {{
    const factor = 1 + state[i] / 100;
    spend += c.cost * factor;
    rev += c.revenue * factor;
    purch += c.purchases * factor;
  }});
  const cac = purch > 0 ? spend / purch : 0;
  const roas = spend > 0 ? rev / spend : 0;
  const cacL = cac <= 95 ? "GREEN" : cac <= 105 ? "YELLOW" : "RED";
  const roasL = roas >= 1.2 ? "GREEN" : roas >= 1.0 ? "YELLOW" : "RED";
  const saved = DATA.curr.cost - spend;

  document.getElementById("simResult").innerHTML = `
    <div class="res-box">
      <div class="res-lbl">New Spend</div>
      <div class="res-val">$${{Math.round(spend).toLocaleString()}}</div>
      <div class="res-sub">${{saved >= 0 ? "Saves $" + Math.round(saved).toLocaleString() : "+$" + Math.round(-saved).toLocaleString()}}</div>
    </div>
    <div class="res-box">
      <div class="res-lbl">New CAC</div>
      <div class="res-val">$${{cac.toFixed(0)}}</div>
      <div class="res-sub"><span class="pill ${{cacL}}">${{emoji(cacL)}} ${{cacL}}</span></div>
    </div>
    <div class="res-box">
      <div class="res-lbl">New ROAS</div>
      <div class="res-val">${{Math.round(roas * 100)}}%</div>
      <div class="res-sub"><span class="pill ${{roasL}}">${{emoji(roasL)}} ${{roasL}}</span></div>
    </div>
  `;
}}

document.getElementById("resetBtn").addEventListener("click", () => {{
  DATA.campaigns.forEach((c, i) => state[i] = Math.round(c.delta * 100));
  renderSim();
}});
renderSim();
</script>
</body>
</html>
"""


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    discovered = discover_month_reports()
    curr_ym, curr_path = discovered[-1]
    curr_meta = month_labels(curr_ym)
    history_labels = [month_labels(ym)["short_year"] for ym, _ in discovered]

    prev_tot = None
    prev_meta = None
    if len(discovered) >= 2:
        prev_ym, prev_path = discovered[-2]
        prev_meta = month_labels(prev_ym)
        prev_tot = summarize(load_campaigns(prev_path))

    curr_rows = [score_campaign(c) for c in load_campaigns(curr_path)]
    curr_tot = summarize(curr_rows)
    kpis = score_kpis(prev_tot, curr_tot, prev_meta["short"] if prev_meta else "Prev")

    OUT_HTML.write_text(
        build_html(kpis, curr_rows, curr_tot, curr_meta, history_labels),
        encoding="utf-8",
    )
    OUT_BRIEF.write_text(
        build_meeting_brief(kpis, curr_rows, curr_tot, curr_meta, prev_meta),
        encoding="utf-8",
    )

    emoji = {"GREEN": "🟢", "YELLOW": "🟡", "RED": "🔴"}
    print(f"=== Demo SaaS — {curr_meta['full']} Traffic Light ===")
    print(f"Source: {curr_path.relative_to(ROOT)} (Loaded: {' -> '.join(history_labels)})")
    for k in kpis:
        print(f"  {emoji[k['light']]} {k['label']:22s}: {k['actual']:>8s}  (Plan {k['plan']} | {k['prev_label']} {k['prev']})")
    print(f"\n=== {len(curr_rows)} Campaigns ===")
    for c in curr_rows:
        print(
            f"  {emoji[c['light']]} {c['campaign']:32s} | Spend ${c['cost']:,.0f} | "
            f"CAC ${c['cac']:.0f} | ROAS {c['roas']*100:.0f}% -> {c['action']}"
        )
    print(f"\nGenerated:\n  - {OUT_HTML.relative_to(ROOT)}\n  - {OUT_BRIEF.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
