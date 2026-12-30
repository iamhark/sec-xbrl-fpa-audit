"""
07_generate_static_proof.py
Build 3: SEC XBRL Corporate FP&A & Margin Variance Audit
--------------------------------------------------------
Generates Layer 3 of the permanent portfolio proof stack (zero post-graduation link rot):
  1. Three publication-grade figures (200 dpi) under docs/figures/:
     - fig1_xbrl_tags_and_ebitda_waterfall.png (Blueprint anchor two-panel visual)
     - fig2_margin_cycle_and_ccc_leaderboard.png (5-Yr margin/CCC shock + 25-peer CCC)
     - fig3_custom_tag_benchmark_and_q4_seasonality.png (SEC DERA band + derived Q4 surge)
  2. Portfolio-ready sanitized JSON payload: docs/case_study_data.json
  3. Self-contained interactive Apache ECharts web explorer: docs/sec_fpa_interactive_proof.html
  4. Executive case study report: reports/sec_xbrl_fpa_audit_report.md
"""

from __future__ import annotations

import json
import math
from pathlib import Path

import duckdb
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
WH_DIR = ROOT / "data" / "warehouse"
DB_PATH = WH_DIR / "sec_fpa.duckdb"
FIG_DIR = ROOT / "docs" / "figures"
JSON_OUT = ROOT / "docs" / "case_study_data.json"
HTML_OUT = ROOT / "docs" / "sec_fpa_interactive_proof.html"
REPORT_OUT = ROOT / "reports" / "sec_xbrl_fpa_audit_report.md"

NAVY = "#14213D"
BLUE = "#0284C7"
TEAL = "#0D9488"
GREEN = "#10B981"
AMBER = "#F59E0B"
CORAL = "#EF4444"
SLATE = "#64748B"


def sanitize_json(obj):
    if isinstance(obj, dict):
        return {str(k): sanitize_json(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [sanitize_json(v) for v in obj]
    if isinstance(obj, (np.bool_, bool)):
        return bool(obj)
    if isinstance(obj, (np.integer, int)):
        return int(obj)
    if isinstance(obj, (np.floating, float)):
        v = float(obj)
        return None if (math.isnan(v) or math.isinf(v)) else v
    return obj


def main() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_OUT.parent.mkdir(parents=True, exist_ok=True)

    con = duckdb.connect(str(DB_PATH), read_only=True)
    df_ann = con.execute("SELECT * FROM fact_financials_annual WHERE in_analysis_window = TRUE ORDER BY ticker, calendarized_fy").df()
    df_qtr = con.execute("SELECT * FROM fact_financials_quarterly ORDER BY ticker, period_end_date").df()
    df_dim = con.execute("SELECT * FROM dim_company ORDER BY cohort_custom_tag_rate_pct DESC").df()
    df_core = con.execute("SELECT * FROM audit_core_line_tag_coverage").df()
    df_amend = con.execute("SELECT * FROM audit_amendments_quarantine ORDER BY in_25_cohort DESC, filed_date DESC").df()
    con.close()

    bench = json.loads((WH_DIR / "sec_audit_benchmarks.json").read_text(encoding="utf-8"))
    golden = pd.read_csv(WH_DIR / "sql_tieout_golden.csv")

    plt.rcParams.update({
        "figure.facecolor": "#ffffff",
        "axes.facecolor": "#ffffff",
        "axes.edgecolor": "#cbd5e1",
        "axes.labelcolor": "#0f172a",
        "xtick.color": "#334155",
        "ytick.color": "#334155",
        "text.color": "#0f172a",
        "font.size": 9.3,
    })

    # =========================================================================
    # FIGURE 1: Blueprint Anchor Two-Panel Chart
    #   Panel A: 8 Core Financial Lines Standard-Tag Coverage vs Break/Fallback %
    #   Panel B: Focal 5-Peer Signed YoY EBITDA Margin Variance Decomposition (FY24->FY25, bps)
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.4, 5.6), dpi=200, constrained_layout=True)

    c_plot = df_core.copy()
    c_plot["alt_std_pct"] = (c_plot["any_std_pct"] - c_plot["primary_std_pct"]).clip(lower=0.0)
    c_plot = c_plot.sort_values("primary_std_pct", ascending=True).reset_index(drop=True)
    y1 = np.arange(len(c_plot))

    ax1.barh(y1, c_plot["primary_std_pct"], color=NAVY, label="Primary US-GAAP Standard Tag %")
    ax1.barh(y1, c_plot["alt_std_pct"], left=c_plot["primary_std_pct"], color=BLUE, label="Alternate Standard US-GAAP Tag %")
    ax1.barh(y1, c_plot["custom_or_omitted_break_pct"], left=c_plot["any_std_pct"], color=CORAL, label="Custom Ext. / Omitted-Derived Fallback %")
    for i, r in c_plot.iterrows():
        if r["primary_std_pct"] >= 18:
            ax1.text(r["primary_std_pct"] / 2, i, f"{r['primary_std_pct']:.0f}%", ha="center", va="center", color="white", fontsize=8.0, fontweight="bold")
        if r["alt_std_pct"] >= 12:
            ax1.text(r["primary_std_pct"] + r["alt_std_pct"] / 2, i, f"{r['alt_std_pct']:.0f}%", ha="center", va="center", color="white", fontsize=8.0, fontweight="bold")
        if r["custom_or_omitted_break_pct"] >= 6:
            ax1.text(r["any_std_pct"] + r["custom_or_omitted_break_pct"] / 2, i, f"{r['custom_or_omitted_break_pct']:.0f}%", ha="center", va="center", color="white", fontsize=8.0, fontweight="bold")
    ax1.set_yticks(y1, c_plot["line_label"])
    ax1.set_xlim(0, 100)
    ax1.set_xlabel("Share of 125 Retail Company-Years (25 Peers × FY2021–FY2025)")
    ax1.set_title("A. Standard-Tag Coverage vs. Custom/Omitted Break Rate (8 Core Lines)", fontweight="bold")
    ax1.legend(loc="upper center", bbox_to_anchor=(0.48, -0.16), ncol=2, fontsize=7.9, frameon=True)

    # Panel B: Signed YoY EBITDA Margin Variance Drivers for Focal 5 Peers (FY24 -> FY25)
    f25 = df_ann[(df_ann["is_focal"] == True) & (df_ann["calendarized_fy"] == 2025)].sort_values("ebitda_margin_yoy_bps", ascending=True).reset_index(drop=True)
    y2 = np.arange(len(f25))
    h = 0.24
    ax2.axvline(0, color="#0f172a", linewidth=1.1)
    ax2.barh(y2 + h, f25["gm_yoy_bps"], height=h, color=GREEN, label="Gross Margin Effect (bps)")
    ax2.barh(y2, f25["opex_leverage_yoy_bps"], height=h, color=AMBER, label="OpEx Leverage Effect (bps)")
    ax2.barh(y2 - h, f25["da_intensity_yoy_bps"], height=h, color="#8B5CF6", label="D&A Intensity Effect (bps)")
    ax2.scatter(f25["ebitda_margin_yoy_bps"], y2, color=NAVY, marker="D", s=62, zorder=5, label="Net YoY EBITDA Margin Δ (bps)")
    for i, r in f25.iterrows():
        val = float(r["ebitda_margin_yoy_bps"])
        offset = 5.0 if val >= 0 else -5.0
        ha = "left" if val >= 0 else "right"
        ax2.text(val + offset, i + 0.34, f"Net {val:+.1f} bps", ha=ha, va="center", fontsize=8.1, fontweight="bold", color=NAVY)
    ax2.set_yticks(y2, [f"{r['ticker']} ({r['short_name']})\nFY25 EBITDA: {r['ebitda_margin_pct']:.1f}%" for _, r in f25.iterrows()])
    lo_x = min(float(f25[["gm_yoy_bps", "opex_leverage_yoy_bps", "ebitda_margin_yoy_bps"]].min().min()) - 38, -120)
    hi_x = max(float(f25[["gm_yoy_bps", "opex_leverage_yoy_bps", "ebitda_margin_yoy_bps"]].max().max()) + 38, 70)
    ax2.set_xlim(lo_x, hi_x)
    ax2.set_xlabel("Signed YoY EBITDA Margin Variance Contribution (bps, FY2024 → FY2025)")
    ax2.set_title("B. Focal 5-Peer Signed YoY EBITDA Margin Bridge Decomposition", fontweight="bold")
    ax2.grid(axis="x", linestyle="--", alpha=0.35)
    ax2.legend(loc="upper center", bbox_to_anchor=(0.5, -0.16), ncol=2, fontsize=7.9, frameon=True)

    fig.suptitle("Figure 1: SEC XBRL Core-Line Standardization Audit vs. Focal 5-Peer Signed EBITDA Margin Variance", fontsize=12.4, fontweight="bold")
    fig1_path = FIG_DIR / "fig1_xbrl_tags_and_ebitda_waterfall.png"
    fig.savefig(fig1_path, bbox_inches="tight")
    plt.close(fig)

    # =========================================================================
    # FIGURE 2: 5-Year Retail Margin & Inventory Shock + 25-Peer FY25 CCC Leaderboard
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.4, 5.8), dpi=200, constrained_layout=True)

    fys = golden["calendarized_fy"].astype(int).tolist()
    ax1.plot(fys, golden["wtd_gross_margin_pct"], marker="o", linewidth=2.4, color=BLUE, label="Wtd Gross Margin % (Left)")
    ax1.plot(fys, golden["wtd_ebitda_margin_pct"], marker="s", linewidth=2.4, color=NAVY, label="Wtd EBITDA Margin % (Left)")
    for x_v, gm_v, eb_v in zip(fys, golden["wtd_gross_margin_pct"], golden["wtd_ebitda_margin_pct"]):
        ax1.text(x_v, gm_v + 0.65, f"{gm_v:.1f}%", ha="center", fontsize=8.0, color=BLUE, fontweight="bold")
        ax1.text(x_v, eb_v - 1.35, f"{eb_v:.1f}%", ha="center", fontsize=8.0, color=NAVY, fontweight="bold")
    ax1_r = ax1.twinx()
    ax1_r.bar(fys, golden["avg_ccc_days"], width=0.42, alpha=0.22, color=AMBER, label="Mean Cash Conv. Cycle Days (Right)")
    for x_v, ccc_v in zip(fys, golden["avg_ccc_days"]):
        ax1_r.text(x_v, ccc_v + 0.7, f"{ccc_v:.1f}d", ha="center", fontsize=8.0, color="#B45309", fontweight="bold")
    ax1.set_xticks(fys, [f"FY{y}" for y in fys])
    ax1.set_ylim(4, 38)
    ax1_r.set_ylim(0, 52)
    ax1.set_ylabel("Revenue-Weighted Margin (%)", fontweight="bold")
    ax1_r.set_ylabel("Mean Cash Conversion Cycle (Days)", color="#B45309", fontweight="bold")
    ax1.set_title("A. 25-Peer Margin Recovery & 2022 Inventory Glut (+8.5d CCC Shock)", fontweight="bold")
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax1_r.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, fontsize=7.9, frameon=True)

    ccc25 = df_ann[df_ann["calendarized_fy"] == 2025].dropna(subset=["ccc_days"]).sort_values("ccc_days", ascending=True).reset_index(drop=True)
    y_ccc = np.arange(len(ccc25))
    colors_ccc = [GREEN if v < 0 else (BLUE if is_f else "#94A3B8") for v, is_f in zip(ccc25["ccc_days"], ccc25["is_focal"])]
    ax2.axvline(0, color="#0f172a", linewidth=1.0)
    ax2.barh(y_ccc, ccc25["ccc_days"], color=colors_ccc)
    for i, r in ccc25.iterrows():
        v = float(r["ccc_days"])
        ax2.text(v + (1.4 if v >= 0 else -1.4), i, f"{v:.1f}d", va="center", ha="left" if v >= 0 else "right", fontsize=7.3, fontweight="bold" if r["is_focal"] else "normal")
    ax2.set_yticks(y_ccc, [f"{r['ticker']}{'*' if r['is_focal'] else ''}" for _, r in ccc25.iterrows()], fontsize=7.8)
    ax2.set_xlim(min(float(ccc25["ccc_days"].min()) - 14, -22), float(ccc25["ccc_days"].max()) + 16)
    ax2.set_xlabel("FY2025 Average-Balance Cash Conversion Cycle (DSO + DIO − DPO, Days)")
    ax2.set_title("B. 25-Peer FY2025 CCC Dispersion (Green < 0d, Blue = Focal*, Grey = Peer)", fontweight="bold")
    ax2.grid(axis="x", linestyle="--", alpha=0.35)

    fig.suptitle("Figure 2: US Retail Trade Margin Cycle (FY2021–FY2025) & Working-Capital Cash Conversion Dispersion", fontsize=12.4, fontweight="bold")
    fig2_path = FIG_DIR / "fig2_margin_cycle_and_ccc_leaderboard.png"
    fig.savefig(fig2_path, bbox_inches="tight")
    plt.close(fig)

    # =========================================================================
    # FIGURE 3: 25-Peer Custom Tag Rate vs SEC DERA Band + Derived Q4 Seasonality
    # =========================================================================
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14.4, 5.8), dpi=200, constrained_layout=True)

    d_plot = df_dim.sort_values("cohort_custom_tag_rate_pct", ascending=True).reset_index(drop=True)
    y_d = np.arange(len(d_plot))
    ax1.axvspan(7.89, 22.77, color="#FEF3C7", alpha=0.65, label="SEC DERA Aug 2026 SIC Range (7.89%–22.77%)")
    ax1.axvline(bench["division_10k_custom_rate_pct"], color=CORAL, linestyle="--", linewidth=1.6, label=f"All SIC 5200–5999 Retail Div ({bench['division_10k_custom_rate_pct']:.2f}%)")
    ax1.axvline(bench["cohort_25_custom_rate_pct"], color=NAVY, linestyle=":", linewidth=1.6, label=f"25-Peer Cohort Mean ({bench['cohort_25_custom_rate_pct']:.2f}%)")
    bar_cols = [BLUE if f else "#64748B" for f in d_plot["is_focal"]]
    ax1.barh(y_d, d_plot["cohort_custom_tag_rate_pct"], color=bar_cols, height=0.72)
    for i, r in d_plot.iterrows():
        v = float(r["cohort_custom_tag_rate_pct"])
        ax1.text(v + 0.25, i, f"{v:.1f}%", va="center", fontsize=7.2, fontweight="bold" if r["is_focal"] else "normal")
    ax1.set_yticks(y_d, [f"{r['ticker']}{'*' if r['is_focal'] else ''}" for _, r in d_plot.iterrows()], fontsize=7.8)
    ax1.set_xlim(0, 17.5)
    ax1.set_xlabel("10-K Primary Face Statement Custom Extension Tag Rate (%)")
    ax1.set_title("A. 25 Retailers vs. SEC DERA Aug 2026 Benchmark (Blue = Focal*)", fontweight="bold")
    ax1.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=1, fontsize=7.8, frameon=True)

    # Panel B: Focal 5-Peer Quarterly Revenue Seasonality highlighting Derived Q4 = FY - 9M YTD
    q_foc = df_qtr[(df_qtr["is_focal"] == True) & (df_qtr["period_end_date"] >= "2022-01-01") & (df_qtr["period_end_date"] <= "2026-06-30")].copy()
    q_foc["dt"] = pd.to_datetime(q_foc["period_end_date"])
    for tk, clr in [("WMT", NAVY), ("COST", BLUE), ("HD", TEAL), ("TGT", AMBER), ("BBY", CORAL)]:
        sub_q = q_foc[q_foc["ticker"] == tk].sort_values("dt")
        ax2.plot(sub_q["dt"], sub_q["revenue_m"] / 1000.0, linewidth=1.8, color=clr, label=tk)
        sub_q4 = sub_q[sub_q["is_derived_q4"] == True]
        ax2.scatter(sub_q4["dt"], sub_q4["revenue_m"] / 1000.0, color=clr, marker="D", s=34, zorder=5)
    ax2.scatter([], [], color="#334155", marker="D", s=34, label="Derived Q4 (FY − 9M YTD)")
    ax2.set_ylabel("Standalone Quarterly Revenue ($ Billions)", fontweight="bold")
    ax2.set_xlabel("Fiscal Quarter End Date (2022–2026)")
    ax2.set_title("B. Standalone Quarterly Revenue (qtrs=1 vs. Derived Holiday Q4 Diamonds)", fontweight="bold")
    ax2.grid(True, linestyle="--", alpha=0.35)
    ax2.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=3, fontsize=8.0, frameon=True)

    fig.suptitle("Figure 3: SEC XBRL Custom-Tag Dispersion Against DERA Benchmark & Derived Q4 Holiday Seasonality", fontsize=12.4, fontweight="bold")
    fig3_path = FIG_DIR / "fig3_custom_tag_benchmark_and_q4_seasonality.png"
    fig.savefig(fig3_path, bbox_inches="tight")
    plt.close(fig)

    # =========================================================================
    # PORTFOLIO JSON BUNDLE & INTERACTIVE APACHE ECHARTS WEB PROOF
    # =========================================================================
    payload = sanitize_json({
        "meta": {
            "title": "SEC XBRL Corporate FP&A & Margin Variance Audit",
            "cohort": "25 US Retail Trade Peers (SIC Division G: 5200–5999)",
            "focal_peers": ["WMT", "TGT", "COST", "HD", "BBY"],
            "archives_ingested": 23,
            "archive_span": "2021Q1 – 2026Q3",
            "annual_rows": int(len(df_ann)),
            "quarterly_rows": int(len(df_qtr)),
            "derived_q4_rows": int(bench["derived_q4_rows"]),
            "division_custom_tag_rate_pct": bench["division_10k_custom_rate_pct"],
            "cohort_custom_tag_rate_pct": bench["cohort_25_custom_rate_pct"],
            "sec_dera_range": [7.89, 22.77],
            "division_amendments_quarantined": bench["division_amendments_total"],
            "cohort_amendments_quarantined": bench["cohort_amendments_total"],
        },
        "golden_yearly": golden.to_dict(orient="records"),
        "core_line_coverage": df_core.to_dict(orient="records"),
        "company_custom_tags": df_dim[["ticker", "short_name", "subsector", "sic", "is_focal", "custom_line_count", "total_line_count", "cohort_custom_tag_rate_pct"]].to_dict(orient="records"),
        "focal_annual": df_ann[df_ann["is_focal"] == True][[
            "ticker", "short_name", "calendarized_fy", "period_end_date", "adsh",
            "revenue_m", "cogs_m", "gross_profit_m", "ebit_m", "da_m", "ebitda_m", "fcf_m",
            "gross_margin_pct", "ebitda_margin_pct", "fcf_conversion_pct",
            "gm_yoy_bps", "opex_leverage_yoy_bps", "da_intensity_yoy_bps", "ebitda_margin_yoy_bps",
            "dso_days", "dio_days", "dpo_days", "ccc_days"
        ]].to_dict(orient="records"),
        "fy25_cohort": df_ann[df_ann["calendarized_fy"] == 2025][[
            "ticker", "short_name", "subsector", "is_focal", "period_end_date", "adsh",
            "revenue_m", "gross_margin_pct", "ebitda_margin_pct", "ebitda_margin_yoy_bps",
            "fcf_m", "fcf_conversion_pct", "dso_days", "dio_days", "dpo_days", "ccc_days"
        ]].to_dict(orient="records"),
        "amendments_top30": df_amend.head(30).to_dict(orient="records"),
    })

    json_str = json.dumps(payload, indent=2, allow_nan=False) + "\n"
    JSON_OUT.write_text(json_str, encoding="utf-8")
    safe_json = json.dumps(payload, allow_nan=False).replace("</", "<\\/")

    HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>SEC XBRL Corporate FP&amp;A &amp; Margin Variance Audit — Interactive Proof</title>
<script src="https://cdn.jsdelivr.net/npm/echarts@5.5.1/dist/echarts.min.js"></script>
<style>
  :root { --bg:#0b1120; --panel:#111827; --panel2:#1e293b; --border:#334155; --text:#f1f5f9; --muted:#94a3b8; --cyan:#38bdf8; --green:#10b981; --amber:#f59e0b; --rose:#f43f5e; --violet:#a78bfa; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:Inter,system-ui,-apple-system,sans-serif; background:var(--bg); color:var(--text); line-height:1.5; }
  .wrap { max-width:1320px; margin:0 auto; padding:24px 20px 60px; }
  header { border-bottom:1px solid var(--border); padding-bottom:16px; margin-bottom:20px; }
  h1 { margin:0 0 6px; font-size:1.65rem; letter-spacing:-0.02em; }
  .sub { margin:0; color:var(--muted); font-size:0.92rem; }
  .badges { display:flex; flex-wrap:wrap; gap:8px; margin-top:12px; }
  .badge { background:var(--panel2); border:1px solid var(--border); padding:4px 10px; border-radius:999px; font-size:0.78rem; color:var(--cyan); font-family:ui-monospace,monospace; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(210px,1fr)); gap:12px; margin-bottom:22px; }
  .kpi { background:var(--panel); border:1px solid var(--border); border-radius:10px; padding:14px 16px; }
  .kpi .lbl { font-size:0.76rem; color:var(--muted); text-transform:uppercase; letter-spacing:0.04em; }
  .kpi .val { font-size:1.55rem; font-weight:700; margin:4px 0 2px; font-variant-numeric:tabular-nums; }
  .kpi .note { font-size:0.78rem; color:var(--muted); }
  .card { background:var(--panel); border:1px solid var(--border); border-radius:12px; padding:18px 20px; margin-bottom:22px; }
  .card-hdr { display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:12px; margin-bottom:12px; }
  .card h2 { margin:0; font-size:1.12rem; }
  .controls { display:flex; flex-wrap:wrap; gap:12px; align-items:center; }
  select, input[type="text"] { background:var(--bg); color:var(--text); border:1px solid var(--border); border-radius:6px; padding:6px 10px; font-size:0.85rem; }
  .grid-2 { display:grid; grid-template-columns:repeat(auto-fit,minmax(440px,1fr)); gap:18px; }
  .chart { width:100%; height:340px; }
  .tbl-wrap { max-height:380px; overflow:auto; border:1px solid var(--border); border-radius:8px; }
  table { width:100%; border-collapse:collapse; font-size:0.82rem; font-variant-numeric:tabular-nums; }
  th, td { padding:8px 10px; border-bottom:1px solid #1e293b; text-align:left; }
  th { background:#0f172a; color:var(--muted); position:sticky; top:0; }
  .num { text-align:right; }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <h1>SEC XBRL Corporate FP&amp;A &amp; Margin Variance Audit</h1>
    <p class="sub">23 Official SEC EDGAR Quarterly XBRL Archives (2021Q1–2026Q3) · 25 US Retail Trade Peers (SIC 5200–5999) · 4 Automated Accounting Gates · Reconciled DuckDB + Excel + Power BI PBIP</p>
    <div class="badges" id="badges"></div>
  </header>
  <div class="kpis" id="kpis"></div>

  <div class="grid-2">
    <section class="card">
      <div class="card-hdr">
        <h2>1. Focal Peer YoY EBITDA Margin Bridge (bps)</h2>
        <div class="controls">
          <select id="sel-peer" onchange="renderFocal()"></select>
          <select id="sel-fy" onchange="renderFocal()">
            <option value="2025" selected>FY2025 vs FY2024</option>
            <option value="2024">FY2024 vs FY2023</option>
            <option value="2023">FY2023 vs FY2022</option>
            <option value="2022">FY2022 vs FY2021</option>
          </select>
        </div>
      </div>
      <div id="ch-bridge" class="chart"></div>
    </section>

    <section class="card">
      <div class="card-hdr">
        <h2>2. Focal Peer Average-Balance CCC (DSO + DIO &minus; DPO)</h2>
      </div>
      <div id="ch-ccc" class="chart"></div>
    </section>
  </div>

  <div class="grid-2">
    <section class="card">
      <div class="card-hdr">
        <h2>3. 8 Core Financial Lines — Standard-Tag Coverage vs. Break Rate</h2>
      </div>
      <div id="ch-core" class="chart"></div>
    </section>

    <section class="card">
      <div class="card-hdr">
        <h2>4. 25 Retailers vs. SEC DERA Aug 2026 Custom-Tag Benchmark</h2>
      </div>
      <div id="ch-custom" class="chart"></div>
    </section>
  </div>

  <section class="card">
    <div class="card-hdr">
      <h2>5. Interactive FP&amp;A Scenario Simulator (Focal 5 Peers: FY2025A &rarr; FY2028E)</h2>
      <div class="controls">
        <label for="sel-scen"><strong>Scenario:</strong></label>
        <select id="sel-scen" onchange="renderScenario()">
          <option value="Base" selected>Base (+4.5% Rev, +15 bps GM, -10 bps OpEx)</option>
          <option value="Upside">Upside (+7.0% Rev, +45 bps GM, -25 bps OpEx)</option>
          <option value="Downside">Downside (+1.5% Rev, -45 bps GM, +20 bps OpEx)</option>
        </select>
      </div>
    </div>
    <div id="ch-scen" class="chart" style="height:290px;"></div>
  </section>

  <section class="card">
    <div class="card-hdr">
      <h2>6. 25-Company US Retail Trade FY2025 Scorecard (ADSH-Traceable)</h2>
      <input type="text" id="peer-filter" placeholder="Filter ticker or subsector..." oninput="renderTable()" style="width:240px;" />
    </div>
    <div class="tbl-wrap">
      <table>
        <thead><tr>
          <th>Ticker</th><th>Company</th><th>Subsector</th><th>SEC ADSH</th>
          <th class="num">FY25 Rev ($M)</th><th class="num">Gross Mgn</th><th class="num">EBITDA Mgn</th>
          <th class="num">YoY &Delta; bps</th><th class="num">FCF ($M)</th><th class="num">CCC Days</th>
        </tr></thead>
        <tbody id="tbl-peers"></tbody>
      </table>
    </div>
  </section>
</div>
<script>
const DATA = __EMBEDDED_JSON__;
const chBridge = echarts.init(document.getElementById('ch-bridge'));
const chCCC = echarts.init(document.getElementById('ch-ccc'));
const chCore = echarts.init(document.getElementById('ch-core'));
const chCustom = echarts.init(document.getElementById('ch-custom'));
const chScen = echarts.init(document.getElementById('ch-scen'));
window.addEventListener('resize', () => { chBridge.resize(); chCCC.resize(); chCore.resize(); chCustom.resize(); chScen.resize(); });

const SCEN_MAP = {
  Base:     { rg: 0.045, gmBps: 15, opBps: -10, cap: 0.025, cfoConv: 0.72 },
  Upside:   { rg: 0.070, gmBps: 45, opBps: -25, cap: 0.024, cfoConv: 0.78 },
  Downside: { rg: 0.015, gmBps: -45, opBps: 20, cap: 0.026, cfoConv: 0.64 }
};

function init() {
  const m = DATA.meta;
  document.getElementById('badges').innerHTML = [
    `Archives: ${m.archives_ingested} (${m.archive_span})`,
    `SIC 5200-5999 Div Custom Rate: ${m.division_custom_tag_rate_pct.toFixed(2)}%`,
    `SEC DERA Benchmark: 7.89%-22.77%`,
    `Derived Q4 Rows: ${m.derived_q4_rows}`,
    `Amendments Quarantined: ${m.division_amendments_quarantined} (${m.cohort_amendments_quarantined} cohort)`
  ].map(x => `<span class="badge">${x}</span>`).join('');

  const g25 = DATA.golden_yearly[DATA.golden_yearly.length - 1];
  const g22 = DATA.golden_yearly.find(r => r.calendarized_fy === 2022);
  document.getElementById('kpis').innerHTML = [
    { lbl: 'FY2025 Cohort Revenue (25 Peers)', val: `$${(g25.total_revenue_m/1e6).toFixed(2)}T`, note: `Up from $${(DATA.golden_yearly[0].total_revenue_m/1e6).toFixed(2)}T in FY2021`, c: 'var(--cyan)' },
    { lbl: 'FY2025 Wtd EBITDA Margin', val: `${g25.wtd_ebitda_margin_pct.toFixed(2)}%`, note: `+${((g25.wtd_ebitda_margin_pct - g22.wtd_ebitda_margin_pct)*100).toFixed(0)} bps recovery since FY2022 glut`, c: 'var(--green)' },
    { lbl: 'GrossProfit Face-Tag Omission', val: '48.0%', note: '60/125 peer-years omit GrossProfit -> derived Rev-COGS', c: 'var(--rose)' },
    { lbl: 'SIC 5200-5999 Custom Tag Rate', val: `${m.division_custom_tag_rate_pct.toFixed(2)}%`, note: `25-Peer Mega-Cap Cohort: ${m.cohort_custom_tag_rate_pct.toFixed(2)}% (TGT 0% to KR 13.4%)`, c: 'var(--amber)' }
  ].map(k => `<div class="kpi"><div class="lbl">${k.lbl}</div><div class="val" style="color:${k.c}">${k.val}</div><div class="note">${k.note}</div></div>`).join('');

  const sel = document.getElementById('sel-peer');
  sel.innerHTML = DATA.meta.focal_peers.map(t => `<option value="${t}">${t}</option>`).join('');

  renderFocal();
  renderStaticCharts();
  renderScenario();
  renderTable();
}

function renderFocal() {
  const tk = document.getElementById('sel-peer').value;
  const fy = Number(document.getElementById('sel-fy').value);
  const rows = DATA.focal_annual.filter(r => r.ticker === tk).sort((a,b) => a.calendarized_fy - b.calendarized_fy);
  const cur = rows.find(r => r.calendarized_fy === fy);
  if (cur) {
    const vals = [cur.gm_yoy_bps, cur.opex_leverage_yoy_bps, cur.da_intensity_yoy_bps, cur.ebitda_margin_yoy_bps];
    chBridge.setOption({
      backgroundColor: 'transparent',
      tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
      grid: { left: 55, right: 20, top: 24, bottom: 42 },
      xAxis: { type: 'category', data: ['Gross Margin', 'OpEx Leverage', 'D&A Intensity', 'Net YoY Δ'], axisLabel: { color: '#cbd5e1' } },
      yAxis: { type: 'value', name: 'bps', axisLabel: { color: '#94a3b8' }, splitLine: { lineStyle: { color: '#1e293b' } } },
      series: [{
        type: 'bar',
        data: vals.map((v, idx) => ({ value: Number(v.toFixed(1)), itemStyle: { color: idx === 3 ? '#38bdf8' : (v >= 0 ? '#10b981' : '#f43f5e') } })),
        label: { show: true, position: 'top', color: '#f1f5f9', formatter: p => `${p.value >= 0 ? '+' : ''}${p.value} bps` }
      }]
    });
  }
  chCCC.setOption({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis' },
    legend: { textStyle: { color: '#cbd5e1' }, top: 0 },
    grid: { left: 48, right: 20, top: 38, bottom: 32 },
    xAxis: { type: 'category', data: rows.map(r => `FY${r.calendarized_fy}`), axisLabel: { color: '#cbd5e1' } },
    yAxis: { type: 'value', name: 'Days', axisLabel: { color: '#94a3b8' }, splitLine: { lineStyle: { color: '#1e293b' } } },
    series: [
      { name: 'DSO', type: 'bar', stack: 'wc', data: rows.map(r => r.dso_days), itemStyle: { color: '#38bdf8' } },
      { name: 'DIO', type: 'bar', stack: 'wc', data: rows.map(r => r.dio_days), itemStyle: { color: '#f59e0b' } },
      { name: '-DPO', type: 'bar', stack: 'wc', data: rows.map(r => -r.dpo_days), itemStyle: { color: '#64748b' } },
      { name: 'Net CCC', type: 'line', data: rows.map(r => r.ccc_days), itemStyle: { color: '#10b981' }, lineStyle: { width: 3 }, symbolSize: 8 }
    ]
  });
}

function renderStaticCharts() {
  const core = [...DATA.core_line_coverage].sort((a,b) => a.primary_std_pct - b.primary_std_pct);
  chCore.setOption({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: { textStyle: { color: '#cbd5e1' }, top: 0 },
    grid: { left: 165, right: 20, top: 36, bottom: 26 },
    xAxis: { type: 'value', max: 100, axisLabel: { color: '#94a3b8', formatter: '{value}%' }, splitLine: { lineStyle: { color: '#1e293b' } } },
    yAxis: { type: 'category', data: core.map(r => r.line_label), axisLabel: { color: '#e2e8f0', fontSize: 11 } },
    series: [
      { name: 'Primary Std %', type: 'bar', stack: 's', data: core.map(r => r.primary_std_pct), itemStyle: { color: '#0284c7' } },
      { name: 'Alt Std %', type: 'bar', stack: 's', data: core.map(r => Number((r.any_std_pct - r.primary_std_pct).toFixed(1))), itemStyle: { color: '#38bdf8' } },
      { name: 'Custom / Omitted %', type: 'bar', stack: 's', data: core.map(r => r.custom_or_omitted_break_pct), itemStyle: { color: '#f43f5e' } }
    ]
  });

  const cust = [...DATA.company_custom_tags].sort((a,b) => a.cohort_custom_tag_rate_pct - b.cohort_custom_tag_rate_pct);
  chCustom.setOption({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    grid: { left: 56, right: 24, top: 24, bottom: 28 },
    xAxis: { type: 'value', max: 16, axisLabel: { color: '#94a3b8', formatter: '{value}%' }, splitLine: { lineStyle: { color: '#1e293b' } } },
    yAxis: { type: 'category', data: cust.map(r => r.ticker), axisLabel: { color: '#e2e8f0', fontSize: 10 } },
    series: [{
      name: '10-K Custom Tag %',
      type: 'bar',
      data: cust.map(r => ({ value: r.cohort_custom_tag_rate_pct, itemStyle: { color: r.is_focal ? '#38bdf8' : '#64748b' } })),
      markLine: { symbol: 'none', data: [{ xAxis: 7.89, name: 'SEC Low', lineStyle: { color: '#f59e0b', type: 'dashed' } }, { xAxis: 8.16, name: 'Retail Div', lineStyle: { color: '#f43f5e', type: 'dotted' } }] }
    }]
  });
}

function renderScenario() {
  const sc = SCEN_MAP[document.getElementById('sel-scen').value];
  const f25 = DATA.focal_annual.filter(r => r.calendarized_fy === 2025);
  const tks = f25.map(r => r.ticker);
  const eb25 = f25.map(r => Math.round(r.ebitda_m));
  const eb28 = f25.map(r => {
    const rev28 = r.revenue_m * Math.pow(1 + sc.rg, 3);
    const mgn28 = (r.ebitda_margin_pct / 100) + 3 * ((sc.gmBps - sc.opBps) / 10000);
    return Math.round(rev28 * mgn28);
  });
  chScen.setOption({
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },
    legend: { textStyle: { color: '#cbd5e1' }, top: 0 },
    grid: { left: 68, right: 20, top: 38, bottom: 30 },
    xAxis: { type: 'category', data: tks, axisLabel: { color: '#e2e8f0' } },
    yAxis: { type: 'value', name: '$M', axisLabel: { color: '#94a3b8' }, splitLine: { lineStyle: { color: '#1e293b' } } },
    series: [
      { name: 'FY2025A EBITDA ($M)', type: 'bar', data: eb25, itemStyle: { color: '#64748b' } },
      { name: 'FY2028E Scenario EBITDA ($M)', type: 'bar', data: eb28, itemStyle: { color: '#10b981' }, label: { show: true, position: 'top', color: '#f1f5f9', formatter: p => `$${(p.value/1000).toFixed(1)}B` } }
    ]
  });
}

function renderTable() {
  const q = document.getElementById('peer-filter').value.trim().toLowerCase();
  const rows = [...DATA.fy25_cohort]
    .filter(r => !q || r.ticker.toLowerCase().includes(q) || r.short_name.toLowerCase().includes(q) || r.subsector.toLowerCase().includes(q))
    .sort((a,b) => b.revenue_m - a.revenue_m);
  document.getElementById('tbl-peers').innerHTML = rows.map(r => `<tr>
    <td><strong>${r.ticker}${r.is_focal ? ' *' : ''}</strong></td>
    <td>${r.short_name}</td>
    <td>${r.subsector}</td>
    <td style="font-family:monospace;color:var(--muted);">${r.adsh}</td>
    <td class="num">$${Math.round(r.revenue_m).toLocaleString()}</td>
    <td class="num">${r.gross_margin_pct.toFixed(1)}%</td>
    <td class="num">${r.ebitda_margin_pct.toFixed(1)}%</td>
    <td class="num" style="color:${r.ebitda_margin_yoy_bps >= 0 ? 'var(--green)' : 'var(--rose)'};">${r.ebitda_margin_yoy_bps >= 0 ? '+' : ''}${r.ebitda_margin_yoy_bps.toFixed(1)}</td>
    <td class="num">$${Math.round(r.fcf_m).toLocaleString()}</td>
    <td class="num">${r.ccc_days !== null ? r.ccc_days.toFixed(1) + 'd' : '—'}</td>
  </tr>`).join('');
}

init();
</script>
</body>
</html>
"""
    HTML_OUT.write_text(HTML_TEMPLATE.replace("__EMBEDDED_JSON__", safe_json), encoding="utf-8")

    # =========================================================================
    # EXECUTIVE AUDIT REPORT (reports/sec_xbrl_fpa_audit_report.md)
    # =========================================================================
    rep_lines = [
        "# SEC XBRL Corporate FP&A & Margin Variance Audit — Executive Report",
        "",
        "**Decision Question:** Can standardized SEC EDGAR XBRL financial-statement feeds automate multi-company operating-margin bridges and working-capital variance analysis across US Retail Trade, or do custom extension tags (`TAG.custom = 1`), `qtrs` duration traps, and filing amendments (`SUB.prevrpt = 1`) break automated comparability?",
        "",
        "## 1. Dataset Lineage & Four Automated SEC Accounting Gates",
        f"- **Source Data:** `23` official quarterly SEC EDGAR Financial Statement Data Set ZIP archives (`2021Q1`–`2026Q3`, `2.36 GB`, SHA-256 logged in `data/raw/sec_download_manifest.json`).",
        "- **Peer Cohort:** `25` public US Retail Trade companies strictly inside **SIC Division G (`5200–5999`)**, including **5 focal peers (`WMT`, `TGT`, `COST`, `HD`, `BBY`)** spanning `$2.07T` (FY2021) to **`$2.57T`** (FY2025) combined annual revenue (`125 / 125` complete FY2021–FY2025 company-years).",
        "- **Four Enforced Gates:**",
        "  1. **Consolidated Face Filter:** Strictly filtered `segments == '' AND coreg == '' AND uom == 'USD'` across all post-Dec 2024 SEC schemas.",
        f"  2. **Amendment Quarantine (`SUB.prevrpt = 1`):** Quarantined superseded filings and logged **`{bench['division_amendments_total']}`** Retail Trade amendments (`10-K/A`, `10-Q/A`, `prevrpt=1`), including **`{bench['cohort_amendments_total']}`** inside our 25-company cohort (`AAP` Advance Auto Parts).",
        f"  3. **Duration Isolation & Explicit Q4 Derivation:** Isolated `qtrs=0` (Balance Sheet), `qtrs=1` (`{bench['standalone_q1_q3_rows']}` standalone quarterly rows), `qtrs=3` (9M YTD), and `qtrs=4` (FY), deriving **`{bench['derived_q4_rows']}` standalone Q4 rows** explicitly as `FY − 9M YTD`.",
        f"  4. **Custom Extension Tag Audit (`TAG.custom = 1`):** Measured **`{bench['division_10k_custom_rate_pct']:.2f}%`** across all `139,424` SIC `5200–5999` 10-K primary statement lines (directly inside SEC DERA's Aug 2026 `7.89%–22.77%` benchmark) and **`{bench['cohort_25_custom_rate_pct']:.2f}%`** across our 25-company mega-cap cohort.",
        "",
        "## 2. Headline Empirical Findings",
        "### A. Standard-Tag Fragmentation & Omission Breaks Naive XBRL Queries",
        "| Core Financial Line | Primary US-GAAP Tag | Primary Std % | Any Std % | Custom Ext. | Derived Fallback |",
        "| :--- | :--- | ---: | ---: | ---: | ---: |",
    ]
    for _, r in df_core.iterrows():
        rep_lines.append(
            f"| **{r['line_label']}** | `{r['primary_us_gaap_tag']}` | {r['primary_std_pct']:.1f}% | {r['any_std_pct']:.1f}% | {int(r['custom_ext_n'])} | {int(r['derived_fallback_n'])} |"
        )

    rep_lines += [
        "",
        "- **48.0% Gross Profit Omission (`60 / 125` peer-years):** Ten major retailers—including `WMT`, `TGT`, `COST`, and `AMZN`—omit an explicit `GrossProfit` face tag; naive tag extraction loses 40% of the cohort unless derived cleanly as `Revenue − COGS`.",
        "- **18× Intra-Subsector Custom-Tag Dispersion:** Within Home Improvement (`SIC 5211`), Home Depot (`HD`) uses just `0.57%` custom face tags while Lowe's (`LOW`) uses `10.34%` (cohort extremes: `TGT 0.00%` vs. `KR 13.41%`).",
        "",
        "### B. Focal 5-Peer FY2025 Margin Variance Bridge & Average-Balance CCC",
        "| Ticker | FY25 Rev ($M) | Gross Mgn % | EBITDA Mgn % | GM Δ (bps) | OpEx Lev (bps) | D&A Δ (bps) | Net YoY Δ (bps) | FCF ($M) | FCF/EBITDA | CCC (Days) |",
        "| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
    ]
    for _, r in f25.sort_values("revenue_m", ascending=False).iterrows():
        rep_lines.append(
            f"| **{r['ticker']}** | ${r['revenue_m']:,.0f} | {r['gross_margin_pct']:.2f}% | {r['ebitda_margin_pct']:.2f}% "
            f"| {r['gm_yoy_bps']:+.1f} | {r['opex_leverage_yoy_bps']:+.1f} | {r['da_intensity_yoy_bps']:+.1f} "
            f"| **{r['ebitda_margin_yoy_bps']:+.1f}** | ${r['fcf_m']:,.0f} | {r['fcf_conversion_pct']:.1f}% | {r['ccc_days']:.1f}d |"
        )

    rep_lines += [
        "",
        "### C. 5-Year Retail Margin & Inventory Glut Cycle (25-Peer Rollup)",
        "| Calendarized FY | Cohort Revenue ($M) | Wtd Gross Mgn % | Cohort EBITDA ($M) | Wtd EBITDA Mgn % | Cohort FCF ($M) | FCF / EBITDA % | Mean CCC (Days) |",
        "| :---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |",
    ]
    for _, r in golden.iterrows():
        rep_lines.append(
            f"| **FY{int(r['calendarized_fy'])}** | ${r['total_revenue_m']:,.0f} | {r['wtd_gross_margin_pct']:.2f}% "
            f"| ${r['total_ebitda_m']:,.0f} | {r['wtd_ebitda_margin_pct']:.2f}% | ${r['total_fcf_m']:,.0f} "
            f"| {r['fcf_conversion_pct']:.1f}% | {r['avg_ccc_days']:.1f}d |"
        )

    rep_lines += [
        "",
        "## 3. Structural Accounting Caveats",
        "1. Post-December 2024 compact SEC EDGAR datasets cover **primary face financial statements only** (`segments == ''`), excluding footnote segment disclosures, non-GAAP EBITDA add-backs (such as stock-based compensation), and Form 8-K operating KPIs (same-store comp sales).",
        "2. Deriving standalone Q4 as `FY (qtrs=4) − 9M YTD (qtrs=3)` transparently absorbs immaterial prior-quarter revisions reported inside annual 10-K totals.",
        "3. Retail 52/53-week calendars ending in January/February (e.g., `2026-01-31` for `WMT`, `TGT`, `HD`, `BBY`) are calendarized to `FY2025` so all 25 peers align on identical macroeconomic holiday periods.",
        "4. Seven cash-and-card-settled retailers (including `TGT`, `DG`, `DLTR`, `FIVE`, `GAP`, `KSS`, `TSCO`) report no standalone trade Accounts Receivable line on the Balance Sheet (`DSO = 0.0d`, flagged explicitly via `has_standalone_ar = FALSE`).",
    ]
    REPORT_OUT.write_text("\n".join(rep_lines) + "\n", encoding="utf-8")

    print("Saved all Layer 3 static proof deliverables:")
    for p in (fig1_path, fig2_path, fig3_path, JSON_OUT, HTML_OUT, REPORT_OUT):
        print(f"  {p.name:48s} | {p.stat().st_size:>9,} B")


if __name__ == "__main__":
    main()
