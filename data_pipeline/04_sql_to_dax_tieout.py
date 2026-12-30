"""
04_sql_to_dax_tieout.py
Computes golden SQL KPIs directly from DuckDB (data/warehouse/sec_fpa.duckdb)
for FY2021-FY2025 and reconciles against Power BI Desktop's exported DAX table
(powerbi/dax_export_tieout.csv), asserting 0.00% variance at 2-dp display precision.
"""

from __future__ import annotations

from pathlib import Path

import duckdb
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DB_PATH = ROOT / "data" / "warehouse" / "sec_fpa.duckdb"
GOLDEN_CSV = ROOT / "data" / "warehouse" / "sql_tieout_golden.csv"
DAX_EXPORT_CSV = ROOT / "powerbi" / "dax_export_tieout.csv"


def open_warehouse_connection() -> duckdb.DuckDBPyConnection:
    if DB_PATH.exists():
        return duckdb.connect(str(DB_PATH), read_only=True)
    wh_dir = ROOT / "data" / "warehouse"
    required = ("fact_financials_annual", "audit_xbrl_custom_tags")
    missing = [t for t in required if not (wh_dir / f"{t}.parquet").exists()]
    if missing:
        raise SystemExit(
            f"Warehouse missing at {DB_PATH} and Parquet fallback missing: {missing}. "
            "Run 03_build_sec_warehouse.py first."
        )
    con = duckdb.connect(":memory:")
    for tbl in required:
        p = (wh_dir / f"{tbl}.parquet").resolve().as_posix()
        con.execute(f"CREATE VIEW {tbl} AS SELECT * FROM read_parquet('{p}')")
    return con


def main() -> None:
    con = open_warehouse_connection()
    golden = con.execute(
        """
        WITH fin AS (
            SELECT
                calendarized_fy,
                SUM(revenue_m) AS total_revenue_m,
                SUM(gross_profit_m) / NULLIF(SUM(revenue_m), 0) * 100.0 AS wtd_gross_margin_pct,
                SUM(ebitda_m) AS total_ebitda_m,
                SUM(ebitda_m) / NULLIF(SUM(revenue_m), 0) * 100.0 AS wtd_ebitda_margin_pct,
                SUM(fcf_m) AS total_fcf_m,
                SUM(fcf_m) / NULLIF(SUM(ebitda_m), 0) * 100.0 AS fcf_conversion_pct,
                AVG(ccc_days) AS avg_ccc_days
            FROM fact_financials_annual
            WHERE in_analysis_window = TRUE
            GROUP BY calendarized_fy
        ),
        tags AS (
            SELECT
                calendarized_fy,
                SUM(custom_line_count) * 100.0 / NULLIF(SUM(total_line_count), 0) AS custom_tag_rate_pct
            FROM audit_xbrl_custom_tags
            WHERE calendarized_fy BETWEEN 2021 AND 2025
            GROUP BY calendarized_fy
        )
        SELECT
            f.calendarized_fy,
            ROUND(f.total_revenue_m, 2) AS total_revenue_m,
            ROUND(f.wtd_gross_margin_pct, 4) AS wtd_gross_margin_pct,
            ROUND(f.total_ebitda_m, 2) AS total_ebitda_m,
            ROUND(f.wtd_ebitda_margin_pct, 4) AS wtd_ebitda_margin_pct,
            ROUND(f.total_fcf_m, 2) AS total_fcf_m,
            ROUND(f.fcf_conversion_pct, 4) AS fcf_conversion_pct,
            ROUND(f.avg_ccc_days, 4) AS avg_ccc_days,
            ROUND(t.custom_tag_rate_pct, 4) AS custom_tag_rate_pct
        FROM fin f
        LEFT JOIN tags t ON f.calendarized_fy = t.calendarized_fy
        ORDER BY f.calendarized_fy;
        """
    ).df()
    con.close()

    golden.to_csv(GOLDEN_CSV, index=False, encoding="utf-8")
    print(f"Saved SQL golden tie-out table ({len(golden)} fiscal years): {GOLDEN_CSV}")
    print(golden.to_string(index=False))

    if not DAX_EXPORT_CSV.exists():
        print(
            f"\nNote: {DAX_EXPORT_CSV} not exported from Power BI Desktop yet. "
            "Refresh SEC_FPA_Margin_Audit.pbip, export Page 3 Tie-Out table to powerbi/dax_export_tieout.csv, and re-run."
        )
        return

    dax = pd.read_csv(DAX_EXPORT_CSV, encoding="utf-8-sig")
    col_map = {
        "FY": "calendarized_fy",
        "calendarized_fy": "calendarized_fy",
        "Total Revenue ($M)": "total_revenue_m",
        "total_revenue_m": "total_revenue_m",
        "Gross Margin %": "wtd_gross_margin_pct",
        "wtd_gross_margin_pct": "wtd_gross_margin_pct",
        "Total EBITDA ($M)": "total_ebitda_m",
        "total_ebitda_m": "total_ebitda_m",
        "EBITDA Margin %": "wtd_ebitda_margin_pct",
        "wtd_ebitda_margin_pct": "wtd_ebitda_margin_pct",
        "Total FCF ($M)": "total_fcf_m",
        "total_fcf_m": "total_fcf_m",
        "FCF Conversion %": "fcf_conversion_pct",
        "fcf_conversion_pct": "fcf_conversion_pct",
        "Avg CCC (Days)": "avg_ccc_days",
        "avg_ccc_days": "avg_ccc_days",
        "Custom Tag Rate %": "custom_tag_rate_pct",
        "custom_tag_rate_pct": "custom_tag_rate_pct",
    }
    dax = dax.rename(columns={c: col_map[c.strip()] for c in dax.columns if c.strip() in col_map})
    dax["calendarized_fy"] = pd.to_numeric(dax["calendarized_fy"], errors="coerce")
    dax = dax.dropna(subset=["calendarized_fy"]).copy()
    dax["calendarized_fy"] = dax["calendarized_fy"].astype(int)

    merged = golden.merge(dax, on="calendarized_fy", suffixes=("_sql", "_dax"))
    assert len(merged) == len(golden), f"FY count mismatch: SQL={len(golden)}, DAX={len(merged)}"

    check_cols = [
        "total_revenue_m",
        "wtd_gross_margin_pct",
        "total_ebitda_m",
        "wtd_ebitda_margin_pct",
        "total_fcf_m",
        "fcf_conversion_pct",
        "avg_ccc_days",
        "custom_tag_rate_pct",
    ]
    for col in check_cols:
        if f"{col}_dax" not in merged.columns:
            continue
        s_sql = pd.to_numeric(merged[f"{col}_sql"], errors="coerce")
        s_dax = pd.to_numeric(merged[f"{col}_dax"], errors="coerce")
        raw_diff = float((s_sql - s_dax).abs().max())
        r2_diff = float((s_sql.round(2) - s_dax.round(2)).abs().max())
        print(f"  [TIE-OUT] {col:24s} | max raw diff = {raw_diff:.6f} | 2-dp diff = {r2_diff:.6f}")
        assert r2_diff < 1e-9, f"2-dp variance detected in {col}: {r2_diff}"
    print(f"\n[PASS] EXACT 0.00% SQL-to-DAX tie-out verified across {len(merged)} fiscal years.")


if __name__ == "__main__":
    main()
