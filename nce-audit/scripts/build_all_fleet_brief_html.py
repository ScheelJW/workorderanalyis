#!/usr/bin/env python3
"""Build All_Fleet_Brief.html from Fleet_Maintenance_Report.xlsx.

Prefer: npm run brief:html:all — regenerates the workbook for ALL assets then builds HTML.
Or: python scripts/fleet_maintenance_report.py && python scripts/build_all_fleet_brief_html.py
"""
from __future__ import annotations

import html as html_module
import json
import math
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
XLSX = ROOT / "nce-audit" / "data" / "Fleet_Maintenance_Report.xlsx"
OUT = ROOT / "nce-audit" / "data" / "All_Fleet_Brief.html"


def money(x: float) -> str:
    return f"${x:,.2f}" if pd.notna(x) else "—"


def _json_float(x: object) -> float | None:
    if x is None or (isinstance(x, float) and (math.isnan(x) or math.isinf(x))):
        return None
    if pd.isna(x):
        return None
    return float(x)


def build_concerning_table(v: pd.DataFrame) -> tuple[str, str]:
    """Return (HTML tbody inner, intro note HTML)."""
    n = len(v)
    df = v.copy()
    tc = pd.to_numeric(df["Total_Actual_Cost"], errors="coerce")
    vq = pd.to_numeric(df["Avg_WOs_Per_Quarter"], errors="coerce")
    od = pd.to_numeric(df["Avg_Days_Open_Per_WO"], errors="coerce")
    rows_out: list[tuple[pd.Series, str]] = []

    if n < 8:
        intro = (
            f"Fewer than eight vehicles in this extract; the table lists the "
            f"<strong>{min(15, n)}</strong> highest total maintenance costs."
        )
        pick = df.assign(_tc=tc).nlargest(min(15, n), "_tc")
        for _, r in pick.iterrows():
            rows_out.append((r, "Among highest total cost (short list for small fleets)"))
    else:
        intro = (
            "These units meet <strong>at least one</strong> of: total maintenance cost, visits per calendar quarter, "
            "or average days open in the <strong>top quartile</strong> for this dataset and period."
        )
        q_cost = float(tc.quantile(0.75))
        q_vq = float(vq.quantile(0.75))
        q_open = float(od.quantile(0.75))
        for _, r in df.iterrows():
            bits: list[str] = []
            tcv = r.get("Total_Actual_Cost")
            vqv = r.get("Avg_WOs_Per_Quarter")
            odv = r.get("Avg_Days_Open_Per_WO")
            if pd.notna(tcv) and float(tcv) >= q_cost:
                bits.append("Total cost (top quartile)")
            if pd.notna(vqv) and float(vqv) >= q_vq:
                bits.append("Visits per quarter (top quartile)")
            if pd.notna(odv) and float(odv) >= q_open:
                bits.append("Avg days open (top quartile)")
            if bits:
                rows_out.append((r, "; ".join(bits)))
        rows_out.sort(
            key=lambda x: float(x[0].get("Total_Actual_Cost") or 0),
            reverse=True,
        )

    parts: list[str] = []
    for r, why in rows_out:
        aid = html_module.escape(str(r["Asset_ID"]))
        lin = str(r.get("LIN_TAMCN", "") or "").strip()
        lin_h = html_module.escape(lin) if lin else "—"
        w = html_module.escape(why)
        parts.append(
            f"""<tr><td class="mono">{aid}</td>
            <td class="mono">{lin_h}</td>
            <td class="num strong">{money(float(r["Total_Actual_Cost"]))}</td>
            <td class="num">{int(r["Work_Orders"])}</td>
            <td class="num">{round(float(r["Avg_WOs_Per_Quarter"]), 1)}</td>
            <td class="num warn">{round(float(r["Avg_Days_Open_Per_WO"]), 1)}</td>
            <td>{w}</td></tr>"""
        )
    if not parts:
        parts.append(
            '<tr><td colspan="7" class="note">No vehicles matched the rules for this section.</td></tr>'
        )
    return "\n".join(parts), intro


def main() -> int:
    if not XLSX.exists():
        print(
            f"Missing {XLSX}. Generate it with: python nce-audit/scripts/fleet_maintenance_report.py",
            file=sys.stderr,
        )
        return 1
    v = pd.read_excel(XLSX, sheet_name="01_Vehicles")
    if "LIN_TAMCN" not in v.columns:
        v = v.copy()
        v["LIN_TAMCN"] = ""
    else:
        v["LIN_TAMCN"] = v["LIN_TAMCN"].fillna("").astype(str).str.strip()
    n = len(v)
    tot = float(v.Total_Actual_Cost.sum())
    stats = {
        "n_veh": n,
        "n_wo": int(v.Work_Orders.sum()),
        "sub_lines": int(v.Sub_Work_Orders.sum()),
        "tot": tot,
        "tot_s": money(tot),
        "lab_s": money(float(v.Total_Labor_Cost.sum())),
        "parts_s": money(float(v.Total_Parts_Cost.sum())),
        "parts_pct": round(100 * float(v.Total_Parts_Cost.sum()) / tot, 1),
        "mean_cost_v_s": money(float(v.Total_Actual_Cost.mean())),
        "mean_wo": round(float(v.Work_Orders.mean()), 2),
        "mean_wo_q": round(float(v.Avg_WOs_Per_Quarter.mean()), 2),
        "mean_open": round(float(v.Avg_Days_Open_Per_WO.mean()), 1),
        "med_open": round(float(v.Avg_Days_Open_Per_WO.median()), 1),
        "mean_between": round(float(v.Avg_Days_Between_WOs.mean()), 1),
        "shop_days": int(v.Total_Shop_Days_Sum.sum()),
        "mean_vpy": round(float(v.Visits_Per_Year.mean()), 2),
        "mean_mpm": round(float(v.Est_Miles_Per_Month.mean()), 0),
        "med_mpm": round(float(v.Est_Miles_Per_Month.median()), 0),
        "mean_mpy": round(float(v.Est_Miles_Per_Year.mean()), 0),
        "cost_per_wo_s": money(float(tot / v.Work_Orders.sum())),
        "sub_per_wo": round(float(v.Sub_Work_Orders.sum() / v.Work_Orders.sum()), 1),
    }

    reg = v[
        [
            "Asset_ID",
            "LIN_TAMCN",
            "Work_Orders",
            "Sub_Work_Orders",
            "Total_Actual_Cost",
            "Total_Parts_Cost",
            "Total_Labor_Cost",
            "Est_Miles_Per_Month",
            "Est_Miles_Per_Year",
            "Visits_Per_Year",
            "Avg_Days_Open_Per_WO",
            "Median_Days_Open_Per_WO",
            "Avg_WOs_Per_Quarter",
            "Total_Shop_Days_Sum",
            "Avg_Days_Between_WOs",
        ]
    ].sort_values("Asset_ID")

    rows_reg = []
    for _, r in reg.iterrows():
        mpm = r["Est_Miles_Per_Month"]
        mpy = r["Est_Miles_Per_Year"]
        lin_raw = str(r.get("LIN_TAMCN", "") or "").strip()
        lin_attr = html_module.escape(lin_raw, quote=True)
        lin_cell = html_module.escape(lin_raw) if lin_raw else "—"
        rows_reg.append(
            f"""<tr data-lin-tamcn="{lin_attr}"><td class="mono">{r["Asset_ID"]}</td><td class="mono">{lin_cell}</td><td class="num">{int(r["Work_Orders"])}</td>
            <td class="num strong">{money(float(r["Total_Actual_Cost"]))}</td>
            <td class="num">{money(float(r["Total_Parts_Cost"]))}</td>
            <td class="num">{money(float(r["Total_Labor_Cost"]))}</td>
            <td class="num">{int(mpm) if pd.notna(mpm) else "—"}</td>
            <td class="num">{int(mpy) if pd.notna(mpy) else "—"}</td>
            <td class="num">{int(r["Visits_Per_Year"]) if pd.notna(r["Visits_Per_Year"]) else "—"}</td>
            <td class="num">{round(float(r["Avg_Days_Open_Per_WO"]), 1)}</td>
            <td class="num">{round(float(r["Avg_WOs_Per_Quarter"]), 1)}</td></tr>"""
        )

    def table_top(df: pd.DataFrame, kind: str) -> str:
        parts = []
        for i, (_, r) in enumerate(df.iterrows(), 1):
            if kind == "cost":
                parts.append(
                    f"""<tr><td class="num">{i}</td><td class="mono">{r["Asset_ID"]}</td>
                    <td class="num">{int(r["Work_Orders"])}</td>
                    <td class="num strong">{money(float(r["Total_Actual_Cost"]))}</td>
                    <td class="num">{int(r["Est_Miles_Per_Month"]) if pd.notna(r["Est_Miles_Per_Month"]) else "—"}</td>
                    <td class="num warn">{round(float(r["Avg_Days_Open_Per_WO"]), 1)}</td></tr>"""
                )
            elif kind == "burden":
                parts.append(
                    f"""<tr><td class="num">{i}</td><td class="mono">{r["Asset_ID"]}</td>
                    <td class="num warn">{round(float(r["Avg_WOs_Per_Quarter"]), 1)}</td>
                    <td class="num">{int(r["Work_Orders"])}</td>
                    <td class="num">{round(float(r["Avg_Days_Open_Per_WO"]), 1)}</td>
                    <td class="num">{money(float(r["Total_Actual_Cost"]))}</td></tr>"""
                )
        return "\n".join(parts)

    top_n = 10
    top_cost = v.nlargest(top_n, "Total_Actual_Cost")
    top_burden = v.nlargest(top_n, "Avg_WOs_Per_Quarter")

    concerning_rows, concerning_intro = build_concerning_table(v)

    lin_vals = sorted({str(x).strip() for x in v["LIN_TAMCN"] if str(x).strip()})
    lin_options_parts = ['<option value="">All LIN/TAMCN</option>']
    for lin in lin_vals:
        le = html_module.escape(str(lin), quote=True)
        lt = html_module.escape(str(lin), quote=False)
        lin_options_parts.append(f'<option value="{le}">{lt}</option>')
    lin_options_str = "\n        ".join(lin_options_parts)

    vehicles_payload: list[dict] = []
    for _, r in reg.iterrows():
        aid = str(r["Asset_ID"])
        wo = int(r["Work_Orders"])
        tot_c = float(r["Total_Actual_Cost"])
        parts_c = float(r["Total_Parts_Cost"])
        lab_c = float(r["Total_Labor_Cost"])
        sub = int(r["Sub_Work_Orders"])
        vehicles_payload.append(
            {
                "id": aid,
                "visits": wo,
                "tasks": sub,
                "total": tot_c,
                "labor": lab_c,
                "parts": parts_c,
                "partsPct": round(100 * parts_c / tot_c, 1) if tot_c else 0.0,
                "costPerVisit": (tot_c / wo) if wo else None,
                "visitsPerYear": _json_float(r["Visits_Per_Year"]),
                "avgDaysOpen": _json_float(r["Avg_Days_Open_Per_WO"]),
                "medianDaysOpen": _json_float(r.get("Median_Days_Open_Per_WO")),
                "tasksPerVisit": (sub / wo) if wo else 0.0,
                "visitsPerQuarter": _json_float(r["Avg_WOs_Per_Quarter"]),
                "milesMo": _json_float(r["Est_Miles_Per_Month"]),
                "milesYr": _json_float(r["Est_Miles_Per_Year"]),
                "shopDaysSum": int(r["Total_Shop_Days_Sum"])
                if pd.notna(r["Total_Shop_Days_Sum"])
                else 0,
                "avgDaysBetween": _json_float(r["Avg_Days_Between_WOs"]),
                "linTamcn": str(r.get("LIN_TAMCN", "") or "").strip(),
            }
        )
    brief_json = json.dumps({"vehicles": vehicles_payload}, allow_nan=False)

    s = stats
    gen = datetime.now().strftime("%d %b %Y")

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Fleet maintenance summary (all vehicles)</title>
  <style>
    :root {{
      --bg: #0f1419;
      --card: #1a2332;
      --border: #2d3a4f;
      --text: #e8eef7;
      --muted: #8b9cb3;
      --accent: #e85d4c;
      --accent2: #3d9cf5;
      --good: #4ade80;
      --warn: #fbbf24;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: "Segoe UI", system-ui, -apple-system, Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.55;
      font-size: 16px;
    }}
    .wrap {{ max-width: 1100px; margin: 0 auto; padding: 2.5rem 1.5rem 4rem; }}
    header {{
      border-bottom: 1px solid var(--border);
      padding-bottom: 2rem;
      margin-bottom: 2rem;
    }}
    .eyebrow {{
      text-transform: uppercase;
      letter-spacing: 0.12em;
      font-size: 0.72rem;
      color: var(--accent);
      font-weight: 700;
      margin-bottom: 0.5rem;
    }}
    h1 {{
      font-size: clamp(1.75rem, 4vw, 2.35rem);
      font-weight: 700;
      margin: 0 0 0.75rem;
      line-height: 1.2;
    }}
    .sub {{
      color: var(--muted);
      font-size: 1.05rem;
      max-width: 42em;
    }}
    .hero-stats {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(140px, 1fr));
      gap: 1rem;
      margin: 2rem 0;
    }}
    .hero-stat {{
      background: linear-gradient(145deg, var(--card), #152030);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 1.15rem 1.25rem;
      text-align: center;
    }}
    .hero-stat .val {{
      font-size: 1.65rem;
      font-weight: 800;
      color: var(--accent2);
      line-height: 1.1;
    }}
    .hero-stat .val.money {{ color: var(--accent); }}
    .hero-stat .lbl {{ font-size: 0.78rem; color: var(--muted); margin-top: 0.35rem; text-transform: uppercase; letter-spacing: 0.06em; }}
    .pitch {{
      background: var(--card);
      border-left: 4px solid var(--accent);
      border-radius: 0 12px 12px 0;
      padding: 1.5rem 1.75rem;
      margin: 2rem 0;
      font-size: 1.08rem;
    }}
    .pitch strong {{ color: #fff; }}
    h2 {{
      font-size: 1.15rem;
      font-weight: 700;
      margin: 2.5rem 0 1rem;
      color: #fff;
      display: flex;
      align-items: center;
      gap: 0.5rem;
    }}
    h2::before {{
      content: "";
      width: 4px;
      height: 1.1em;
      background: var(--accent2);
      border-radius: 2px;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.9rem;
      margin: 1rem 0 2rem;
      background: var(--card);
      border-radius: 12px;
      overflow: hidden;
      border: 1px solid var(--border);
    }}
    th {{
      text-align: left;
      padding: 0.85rem 1rem;
      background: #243044;
      color: var(--muted);
      font-weight: 600;
      text-transform: uppercase;
      font-size: 0.68rem;
      letter-spacing: 0.07em;
    }}
    td {{
      padding: 0.75rem 1rem;
      border-top: 1px solid var(--border);
    }}
    tr:hover td {{ background: rgba(61, 156, 245, 0.06); }}
    .num {{ text-align: right; font-variant-numeric: tabular-nums; }}
    .mono {{ font-family: ui-monospace, Consolas, monospace; font-size: 0.88em; }}
    .strong {{ font-weight: 700; color: #fff; }}
    .warn {{ color: var(--warn); font-weight: 600; }}
    .grid-2 {{
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 1.5rem;
    }}
    @media (max-width: 800px) {{ .grid-2 {{ grid-template-columns: 1fr; }} }}
    footer {{
      margin-top: 3rem;
      padding-top: 1.5rem;
      border-top: 1px solid var(--border);
      font-size: 0.82rem;
      color: var(--muted);
    }}
    ul.lead {{ margin: 1rem 0; padding-left: 1.2rem; }}
    ul.lead li {{ margin: 0.5rem 0; }}
    .asset-bar {{
      display: flex;
      align-items: center;
      gap: 0.75rem;
      margin-bottom: 1.75rem;
      flex-wrap: wrap;
    }}
    .asset-bar label {{
      font-size: 0.9rem;
      color: var(--muted);
      font-weight: 600;
    }}
    .asset-bar select {{
      min-width: 16rem;
      max-width: 100%;
      padding: 0.55rem 2rem 0.55rem 0.85rem;
      font-size: 0.95rem;
      border-radius: 8px;
      border: 1px solid var(--border);
      background: var(--card);
      color: var(--text);
      cursor: pointer;
    }}
    .asset-bar select:focus {{
      outline: 2px solid var(--accent2);
      outline-offset: 2px;
    }}
    .asset-bar input[type="text"] {{
      min-width: 12rem;
      max-width: 22rem;
      flex: 1;
      padding: 0.55rem 0.85rem;
      font-size: 0.95rem;
      border-radius: 8px;
      border: 1px solid var(--border);
      background: var(--card);
      color: var(--text);
    }}
    .asset-bar input[type="text"]:focus {{
      outline: 2px solid var(--accent2);
      outline-offset: 2px;
    }}
    .asset-bar button {{
      padding: 0.55rem 1rem;
      font-size: 0.9rem;
      border-radius: 8px;
      border: 1px solid var(--border);
      background: #243044;
      color: var(--text);
      cursor: pointer;
      white-space: nowrap;
    }}
    .asset-bar button:hover {{ background: #2d3d54; }}
    p.note {{
      color: var(--muted);
      font-size: 0.92rem;
      max-width: 50em;
      margin: 0 0 1rem;
    }}
  </style>
</head>
<body>
  <div class="wrap">
    <div class="asset-bar">
      <label for="lin-filter">LIN/TAMCN</label>
      <select id="lin-filter" autocomplete="off" title="Filter tables and search by equipment LIN/TAMCN from work orders">
        {lin_options_str}
      </select>
      <label for="asset-search">Vehicle</label>
      <input type="text" id="asset-search" list="asset-datalist" placeholder="Type to search ID or LIN/TAMCN…" autocomplete="off" />
      <datalist id="asset-datalist"></datalist>
      <button type="button" id="fleet-btn">Entire fleet</button>
    </div>
    <div id="view-fleet">
    <header>
      <div class="eyebrow">Fleet maintenance summary</div>
      <h1>Fleet maintenance summary</h1>
      <p class="sub"><strong>{s["n_veh"]} vehicles</strong> in scope. Figures below summarize recorded maintenance cost, visit counts, open time, and reported mileage for the same period as the underlying data.</p>
      <div class="hero-stats">
        <div class="hero-stat"><div class="val money">{s["tot_s"]}</div><div class="lbl">Total maintenance (review period)</div></div>
        <div class="hero-stat"><div class="val">{s["n_wo"]}</div><div class="lbl">Maintenance visits</div></div>
        <div class="hero-stat"><div class="val">{s["n_veh"]}</div><div class="lbl">Vehicles</div></div>
        <div class="hero-stat"><div class="val">{s["parts_pct"]:.0f}%</div><div class="lbl">Share that is parts / material</div></div>
        <div class="hero-stat"><div class="val">{s["mean_vpy"]:.1f}</div><div class="lbl">Avg visits / truck / year</div></div>
        <div class="hero-stat"><div class="val">{s["mean_mpm"]:,.0f}</div><div class="lbl">Avg miles / month (fleet)</div></div>
      </div>
    </header>

    <div class="pitch">
      <p><strong>{s["n_wo"]} maintenance visits</strong> with <strong>{s["sub_lines"]:,} logged repair tasks</strong> in total. Parts and materials: <strong>{s["parts_s"]}</strong> ({s["parts_pct"]:.0f}% of total cost). Labor: <strong>{s["lab_s"]}</strong>. Average cost per visit: <strong>{s["cost_per_wo_s"]}</strong>. Fleet average: <strong>{s["mean_vpy"]:.1f}</strong> visits per truck per year.</p>
    </div>

    <h2>Operating profile</h2>
    <ul class="lead">
      <li><strong>Visit frequency:</strong> Fleet average <strong>{s["mean_vpy"]:.1f}</strong> shop visits per truck per year (~<strong>one per quarter</strong> at the fleet average).</li>
      <li><strong>Days open:</strong> Mean <strong>{s["mean_open"]:.0f}</strong> days open per visit; median across trucks <strong>{s["med_open"]:.0f}</strong> days. Some units are above the median.</li>
      <li><strong>Tasks per visit:</strong> Average <strong>{s["sub_per_wo"]:.1f}</strong> repair tasks logged per visit.</li>
      <li><strong>Reported usage:</strong> Fleet average <strong>{s["mean_mpm"]:,.0f}</strong> miles per month (~<strong>{s["mean_mpy"]:,.0f}</strong> miles per year).</li>
    </ul>

    <h2>Fleet snapshot</h2>
    <table>
      <thead><tr><th>Metric</th><th class="num">Value</th></tr></thead>
      <tbody>
        <tr><td>Total maintenance cost</td><td class="num strong">{s["tot_s"]}</td></tr>
        <tr><td>Labor</td><td class="num">{s["lab_s"]}</td></tr>
        <tr><td>Parts &amp; materials</td><td class="num">{s["parts_s"]}</td></tr>
        <tr><td>Average cost per vehicle (review period)</td><td class="num">{s["mean_cost_v_s"]}</td></tr>
        <tr><td>Average cost per maintenance visit</td><td class="num">{s["cost_per_wo_s"]}</td></tr>
        <tr><td>Repair tasks logged (all visits combined)</td><td class="num">{s["sub_lines"]:,}</td></tr>
        <tr><td>Average visits per calendar quarter (fleet)</td><td class="num">{s["mean_wo_q"]:.2f}</td></tr>
        <tr><td>Average days open per visit (opened to closed)</td><td class="num">{s["mean_open"]:.1f}</td></tr>
        <tr><td>Average days between visits (vehicles with multiple visits)</td><td class="num">{s["mean_between"]:.1f}</td></tr>
        <tr><td>Combined “days open” (all visits; may overlap in calendar)</td><td class="num">{s["shop_days"]:,}</td></tr>
        <tr><td>Average miles per month (from mileage reporting)</td><td class="num">{s["mean_mpm"]:,.0f}</td></tr>
        <tr><td>Median miles per month</td><td class="num">{s["med_mpm"]:,.0f}</td></tr>
      </tbody>
    </table>

    <h2>Vehicles worth a closer look</h2>
    <p class="note">{concerning_intro}</p>
    <table>
      <thead><tr><th>Vehicle</th><th>LIN/TAMCN</th><th class="num">Total cost</th><th class="num">Visits</th><th class="num">Visits/qtr</th><th class="num">Avg days open</th><th>Criteria met</th></tr></thead>
      <tbody>{concerning_rows}</tbody>
    </table>

    <div class="grid-2">
      <div>
        <h2>Highest spenders</h2>
        <table>
          <thead><tr><th class="num">#</th><th>Vehicle</th><th class="num">Visits</th><th class="num">Total cost</th><th class="num">Miles/mo</th><th class="num">Avg days open</th></tr></thead>
          <tbody>{table_top(top_cost, "cost")}</tbody>
        </table>
      </div>
      <div>
        <h2>Highest visit intensity</h2>
        <table>
          <thead><tr><th class="num">#</th><th>Vehicle</th><th class="num">Visits/qtr</th><th class="num">Visits</th><th class="num">Avg days open</th><th class="num">Total cost</th></tr></thead>
          <tbody>{table_top(top_burden, "burden")}</tbody>
        </table>
      </div>
    </div>

    <h2>Vehicle detail</h2>
    <table>
      <thead><tr><th>Vehicle</th><th>LIN/TAMCN</th><th class="num">Visits</th><th class="num">Total</th><th class="num">Parts</th><th class="num">Labor</th>
      <th class="num">Miles/mo</th><th class="num">Miles/yr</th><th class="num">Visits/yr</th><th class="num">Avg days open</th><th class="num">Visits/qtr</th></tr></thead>
      <tbody id="vehicle-detail-tbody">{"".join(rows_reg)}</tbody>
    </table>

    </div>

    <div id="view-asset" hidden>
    <header>
      <div class="eyebrow">Single vehicle</div>
      <h1 id="asset-title"></h1>
      <p class="sub" id="asset-sub"></p>
      <div class="hero-stats" id="asset-hero-stats"></div>
    </header>
    <div class="pitch" id="asset-pitch"></div>
    <h2>Operating profile</h2>
    <ul class="lead" id="asset-profile"></ul>
    <h2>Vehicle snapshot</h2>
    <table>
      <thead><tr><th>Metric</th><th class="num">Value</th></tr></thead>
      <tbody id="asset-snapshot-tbody"></tbody>
    </table>
    <h2>Vehicle detail</h2>
    <table>
      <thead><tr><th>Vehicle</th><th>LIN/TAMCN</th><th class="num">Visits</th><th class="num">Total</th><th class="num">Parts</th><th class="num">Labor</th>
      <th class="num">Miles/mo</th><th class="num">Miles/yr</th><th class="num">Visits/yr</th><th class="num">Avg days open</th><th class="num">Visits/qtr</th></tr></thead>
      <tbody id="asset-detail-tbody"></tbody>
    </table>
    </div>

    <footer>
      Prepared <strong>{gen}</strong>.&nbsp; Scope: <strong>{s["n_veh"]} vehicles</strong> (all assets in source extract); voided maintenance excluded. Same period and rules as <strong>Fleet_Maintenance_Report.xlsx</strong>.
    </footer>
  </div>
  <script>
 window.__BRIEF__ = __BRIEF_PLACEHOLDER__;
  (function () {{
    var data = window.__BRIEF__;
    if (!data || !data.vehicles) return;
    var linFilter = document.getElementById("lin-filter");
    var assetSearch = document.getElementById("asset-search");
    var fleetBtn = document.getElementById("fleet-btn");
    var datalistEl = document.getElementById("asset-datalist");
    var fleetEl = document.getElementById("view-fleet");
    var assetEl = document.getElementById("view-asset");
    var detailTbody = document.getElementById("vehicle-detail-tbody");
    if (!linFilter || !assetSearch || !fleetBtn || !datalistEl || !fleetEl || !assetEl || !detailTbody) return;

    function getLinSel() {{ return (linFilter.value || "").trim(); }}
    function getFiltered() {{
      var sel = getLinSel();
      if (!sel) return data.vehicles;
      return data.vehicles.filter(function (v) {{ return (v.linTamcn || "") === sel; }});
    }}
    function fillDatalist(fv) {{
      datalistEl.innerHTML = "";
      fv.forEach(function (v) {{
        var o = document.createElement("option");
        o.value = v.id;
        if (v.linTamcn) o.label = v.linTamcn;
        datalistEl.appendChild(o);
      }});
    }}
    function filterDetailRows() {{
      var sel = getLinSel();
      var rows = detailTbody.querySelectorAll("tr");
      for (var i = 0; i < rows.length; i++) {{
        var tr = rows[i];
        var l = tr.getAttribute("data-lin-tamcn") || "";
        tr.hidden = !!(sel && l !== sel);
      }}
    }}
    function findVehicleByInput(raw) {{
      var q = raw.trim();
      if (!q) return null;
      var i, fv = getFiltered();
      for (i = 0; i < data.vehicles.length; i++) {{
        if (data.vehicles[i].id === q) return data.vehicles[i];
      }}
      var ql = q.toLowerCase();
      for (i = 0; i < fv.length; i++) {{
        if (fv[i].id.toLowerCase() === ql) return fv[i];
        if ((fv[i].linTamcn || "").toLowerCase() === ql) return fv[i];
      }}
      for (i = 0; i < fv.length; i++) {{
        if (fv[i].id.toLowerCase().indexOf(ql) !== -1) return fv[i];
        if ((fv[i].linTamcn || "").toLowerCase().indexOf(ql) !== -1) return fv[i];
      }}
      return null;
    }}

    function fmtMoney(n) {{
      if (n == null || n === "") return "—";
      return "$" + Number(n).toLocaleString("en-US", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
    }}
    function fmtInt(n) {{
      if (n == null) return "—";
      return String(Math.round(Number(n)));
    }}
    function fmtNum(n, d) {{
      if (n == null) return "—";
      return Number(n).toFixed(d);
    }}

    function row(label, value, strong) {{
      var c = strong ? ' class="num strong"' : ' class="num"';
      return "<tr><td>" + label + "</td><td" + c + ">" + value + "</td></tr>";
    }}

    function renderAsset(id) {{
      var v = null;
      for (var i = 0; i < data.vehicles.length; i++) {{
        if (data.vehicles[i].id === id) {{ v = data.vehicles[i]; break; }}
      }}
      if (!v) return;

      document.getElementById("asset-title").textContent = v.id;
      document.getElementById("asset-sub").innerHTML =
        "<strong>1 vehicle</strong> (selected). Figures below are for this unit for the same period as the fleet data.";

      var costPer = v.costPerVisit != null ? fmtMoney(v.costPerVisit) : "—";
      var partsPct = v.partsPct != null ? Math.round(v.partsPct) : "—";
      var hero = document.getElementById("asset-hero-stats");
      hero.innerHTML =
        '<div class="hero-stat"><div class="val money">' + fmtMoney(v.total) + '</div><div class="lbl">Total maintenance (review period)</div></div>' +
        '<div class="hero-stat"><div class="val">' + v.visits + '</div><div class="lbl">Maintenance visits</div></div>' +
        '<div class="hero-stat"><div class="val">1</div><div class="lbl">Vehicles</div></div>' +
        '<div class="hero-stat"><div class="val">' + partsPct + '%</div><div class="lbl">Share that is parts / material</div></div>' +
        '<div class="hero-stat"><div class="val">' + (v.visitsPerYear != null ? fmtNum(v.visitsPerYear, 1) : "—") + '</div><div class="lbl">Visits / truck / year</div></div>' +
        '<div class="hero-stat"><div class="val">' + (v.milesMo != null ? Math.round(v.milesMo).toLocaleString("en-US") : "—") + '</div><div class="lbl">Miles / month (reported)</div></div>';

      var vpy = v.visitsPerYear != null ? fmtNum(v.visitsPerYear, 1) : "—";
      document.getElementById("asset-pitch").innerHTML =
        "<p><strong>" + v.visits + " maintenance visits</strong> with <strong>" +
        v.tasks.toLocaleString("en-US") + " logged repair tasks</strong> in total. Parts and materials: <strong>" +
        fmtMoney(v.parts) + "</strong> (" + partsPct + "% of total cost). Labor: <strong>" +
        fmtMoney(v.labor) + "</strong>. Average cost per visit: <strong>" + costPer +
        "</strong>. Visits per year (reported): <strong>" + vpy + "</strong>.</p>";

      var med = v.medianDaysOpen != null ? "; median <strong>" + fmtNum(v.medianDaysOpen, 0) + "</strong> days" : "";
      document.getElementById("asset-profile").innerHTML =
        "<li><strong>Visit frequency:</strong> <strong>" + (v.visitsPerYear != null ? fmtNum(v.visitsPerYear, 1) : "—") + "</strong> visits per year (reported).</li>" +
        "<li><strong>Days open:</strong> Average <strong>" + (v.avgDaysOpen != null ? fmtNum(v.avgDaysOpen, 0) : "—") + "</strong> days open per visit" + med + ".</li>" +
        "<li><strong>Tasks per visit:</strong> Average <strong>" + fmtNum(v.tasksPerVisit, 1) + "</strong> repair tasks logged per visit.</li>" +
        "<li><strong>Reported usage:</strong> <strong>" + (v.milesMo != null ? Math.round(v.milesMo).toLocaleString("en-US") : "—") + "</strong> miles per month (~<strong>" +
        (v.milesYr != null ? Math.round(v.milesYr).toLocaleString("en-US") : "—") + "</strong> miles per year).</li>";

      var linShow = v.linTamcn || "—";
      document.getElementById("asset-snapshot-tbody").innerHTML =
        row("LIN / TAMCN", linShow, false) +
        row("Total maintenance cost", fmtMoney(v.total), true) +
        row("Labor", fmtMoney(v.labor), false) +
        row("Parts & materials", fmtMoney(v.parts), false) +
        row("Parts share of total cost", v.partsPct != null ? fmtNum(v.partsPct, 1) + "%" : "—", false) +
        row("Average cost per maintenance visit", costPer, false) +
        row("Repair tasks logged (all visits)", v.tasks.toLocaleString("en-US"), false) +
        row("Average visits per calendar quarter", v.visitsPerQuarter != null ? fmtNum(v.visitsPerQuarter, 2) : "—", false) +
        row("Average days open per visit (opened to closed)", v.avgDaysOpen != null ? fmtNum(v.avgDaysOpen, 1) : "—", false) +
        row("Average days between visits", v.avgDaysBetween != null ? fmtNum(v.avgDaysBetween, 1) : "—", false) +
        row("Combined “days open” (all visits; may overlap in calendar)", v.shopDaysSum.toLocaleString("en-US"), false) +
        row("Miles per month (from mileage reporting)", v.milesMo != null ? Math.round(v.milesMo).toLocaleString("en-US") : "—", false) +
        row("Miles per year (from mileage reporting)", v.milesYr != null ? Math.round(v.milesYr).toLocaleString("en-US") : "—", false) +
        row("Visits per year (reported)", v.visitsPerYear != null ? fmtNum(v.visitsPerYear, 1) : "—", false);

      var mmo = v.milesMo != null ? Math.round(v.milesMo).toLocaleString("en-US") : "—";
      var myr = v.milesYr != null ? Math.round(v.milesYr).toLocaleString("en-US") : "—";
      var vyr = v.visitsPerYear != null ? String(Math.round(v.visitsPerYear)) : "—";
      var linCell = v.linTamcn ? v.linTamcn : "—";
      document.getElementById("asset-detail-tbody").innerHTML =
        '<tr><td class="mono">' + v.id + '</td><td class="mono">' + linCell + '</td><td class="num">' + v.visits + '</td><td class="num strong">' + fmtMoney(v.total) +
        '</td><td class="num">' + fmtMoney(v.parts) + '</td><td class="num">' + fmtMoney(v.labor) + '</td><td class="num">' + mmo +
        '</td><td class="num">' + myr + '</td><td class="num">' + vyr + '</td><td class="num">' +
        (v.avgDaysOpen != null ? fmtNum(v.avgDaysOpen, 1) : "—") + '</td><td class="num">' +
        (v.visitsPerQuarter != null ? fmtNum(v.visitsPerQuarter, 1) : "—") + '</td></tr>';
    }}

    function setView(mode, id) {{
      if (mode === "fleet") {{
        fleetEl.hidden = false;
        assetEl.hidden = true;
      }} else {{
        fleetEl.hidden = true;
        assetEl.hidden = false;
        renderAsset(id);
      }}
    }}

    linFilter.addEventListener("change", function () {{
      fillDatalist(getFiltered());
      filterDetailRows();
      assetSearch.value = "";
      setView("fleet");
    }});
    fleetBtn.addEventListener("click", function () {{
      assetSearch.value = "";
      setView("fleet");
    }});
    assetSearch.addEventListener("change", function () {{
      var v = findVehicleByInput(assetSearch.value);
      if (v) {{
        assetSearch.value = v.id;
        setView("asset", v.id);
      }}
    }});

    fillDatalist(data.vehicles);
    filterDetailRows();
  }})();
  </script>
</body>
</html>"""

    html = html.replace("__BRIEF_PLACEHOLDER__", brief_json)
    OUT.write_text(html, encoding="utf-8")
    print(f"Wrote {OUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
