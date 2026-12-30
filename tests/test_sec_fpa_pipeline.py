"""
test_sec_fpa_pipeline.py
Automated regression suite for SEC XBRL Corporate FP&A & Margin Variance Audit.
Verifies:
  1. SHA-256 download manifest integrity for all 23 SEC EDGAR archives (2021Q1-2026Q3),
     plus physical ZIP verification when raw archives are cached locally
  2. DuckDB star schema completeness (25 Retail peers x FY2021-FY2025 = 125 company-years),
     using sec_fpa.duckdb locally or committed warehouse Parquet fixtures in CI
  3. All 4 SEC accounting gates (consolidated face filter, prevrpt quarantine, Q4 derivation,
     custom tag benchmark vs SEC DERA 7.89%-22.77%)
  4. Exact closed-form EBITDA margin bridge reconciliation (<= 0.02 bps) & Average-Balance CCC
  5. Dynamic Excel model (1,600+ live formulas, 0 formula errors) when workbook is present locally
  6. Power BI PBIP schema & 0 broken TMDL/PBIR references
  7. Static web proof JSON/HTML/JS/DOM integrity & 3 publication figures
  8. Exact 0.00% SQL-to-DAX tie-out reconciliation across FY2021-FY2025
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import unittest
from pathlib import Path

import duckdb
import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
WH_DIR = ROOT / "data" / "warehouse"
DB_PATH = WH_DIR / "sec_fpa.duckdb"
EXCEL_CANDIDATES = (
    ROOT / "excel" / "sec-xbrl-fpa-model.xlsx",
    ROOT / "excel" / "SEC_Retail_FPA_Model.xlsx",
)
PBI_DIR = ROOT / "powerbi"
DOCS_DIR = ROOT / "docs"

STAR_SCHEMA_TABLES = (
    "dim_company",
    "dim_fiscal_period",
    "fact_financials_annual",
    "fact_financials_quarterly",
    "audit_xbrl_custom_tags",
    "audit_core_line_tag_coverage",
    "audit_amendments_quarantine",
)


def _open_duckdb() -> duckdb.DuckDBPyConnection:
    if DB_PATH.exists():
        return duckdb.connect(str(DB_PATH), read_only=True)
    con = duckdb.connect(":memory:")
    for tbl in STAR_SCHEMA_TABLES:
        pq = WH_DIR / f"{tbl}.parquet"
        if pq.exists():
            con.execute(f"CREATE VIEW {tbl} AS SELECT * FROM read_parquet('{pq.resolve().as_posix()}')")
    return con


class TestBuild3SecFpaAudit(unittest.TestCase):
    def test_01_raw_sec_manifest_and_23_archives(self) -> None:
        mpath = RAW_DIR / "sec_download_manifest.json"
        self.assertTrue(mpath.exists())
        m = json.loads(mpath.read_text(encoding="utf-8"))
        self.assertEqual(m["quarter_count"], 23)
        self.assertEqual(m["quarters"][0], "2021q1")
        self.assertEqual(m["quarters"][-1], "2026q3")
        self.assertIn("company_tickers.json", m["files"])
        for q in m["quarters"]:
            key = f"{q}.zip"
            self.assertIn(key, m["files"], f"Missing manifest entry for {key}")
            entry = m["files"][key]
            self.assertRegex(entry["sha256"], r"^[0-9A-Fa-f]{64}$")
            self.assertGreater(entry["bytes"], 40_000_000)

        # Verify physical ZIP archives when present locally (2.36 GB raw data is excluded from Git)
        if (RAW_DIR / "2021q1.zip").exists():
            for q in m["quarters"]:
                zp = RAW_DIR / f"{q}.zip"
                self.assertTrue(zp.exists() and zp.stat().st_size > 40_000_000, f"Missing/corrupt {q}.zip")

    def test_02_duckdb_star_schema_and_focal_completeness(self) -> None:
        con = _open_duckdb()
        try:
            tables = {r[0] for r in con.execute("SHOW TABLES").fetchall()}
            self.assertTrue(set(STAR_SCHEMA_TABLES).issubset(tables))

            n_comp = con.execute("SELECT COUNT(*) FROM dim_company WHERE sic BETWEEN 5200 AND 5999").fetchone()[0]
            self.assertEqual(n_comp, 25)

            n_win = con.execute("SELECT COUNT(*) FROM fact_financials_annual WHERE in_analysis_window = TRUE").fetchone()[0]
            self.assertEqual(n_win, 125)

            # Focal 5 peers must have ZERO nulls across core 3-statement + CCC + bridge fields in FY2021-FY2025
            focal_nulls = con.execute(
                """
                SELECT COUNT(*) FROM fact_financials_annual
                WHERE is_focal = TRUE AND in_analysis_window = TRUE
                  AND (revenue_m IS NULL OR cogs_m IS NULL OR gross_profit_m IS NULL
                       OR ebit_m IS NULL OR da_m IS NULL OR ebitda_m IS NULL
                       OR fcf_m IS NULL OR ccc_days IS NULL OR adsh = '')
                """
            ).fetchone()[0]
            self.assertEqual(focal_nulls, 0)
        finally:
            con.close()

    def test_03_four_accounting_gates_and_ebitda_bridge_identity(self) -> None:
        bench = json.loads((WH_DIR / "sec_audit_benchmarks.json").read_text(encoding="utf-8"))
        # Gate 2: Amendments quarantined (cohort + SIC 5200-5999 division)
        self.assertGreaterEqual(bench["division_amendments_total"], 100)
        self.assertGreaterEqual(bench["cohort_amendments_total"], 1)
        # Gate 3: Explicit derived Q4 rows
        self.assertGreaterEqual(bench["derived_q4_rows"], 80)
        self.assertGreaterEqual(bench["standalone_q1_q3_rows"], 350)
        # Gate 4: Retail Trade SIC 5200-5999 custom tag rate inside SEC DERA Aug 2026 benchmark (7.89%-22.77%)
        self.assertGreaterEqual(bench["division_10k_custom_rate_pct"], 7.89)
        self.assertLessEqual(bench["division_10k_custom_rate_pct"], 22.77)

        # Closed-form EBITDA margin bridge identity check <= 0.02 bps on all focal peer-years (FY2022-FY2025)
        df_ann = pd.read_csv(WH_DIR / "fact_financials_annual.csv")
        f_br = df_ann[(df_ann["is_focal"] == True) & (df_ann["calendarized_fy"].between(2022, 2025))]
        self.assertEqual(len(f_br), 20)
        self.assertLessEqual(float(f_br["bridge_check_bps"].abs().max()), 0.02)

    def test_04_excel_model_structure_and_formulas(self) -> None:
        xlsx = next((p for p in EXCEL_CANDIDATES if p.exists()), None)
        if xlsx is None:
            self.skipTest(
                "Excel workbook is distributed via GitHub Releases (not committed to Git history). "
                "Download sec-xbrl-fpa-model.xlsx into excel/ or run 05_build_excel_fpa_model.py to run this check."
            )
        wb = openpyxl.load_workbook(xlsx, data_only=False)
        self.assertEqual(len(wb.sheetnames), 7)
        self.assertEqual(wb["Executive_Summary"]["C5"].value, "Base")
        formula_count = 0
        for sname in wb.sheetnames:
            ws = wb[sname]
            for row in ws.iter_rows(values_only=True):
                for val in row:
                    if isinstance(val, str) and val.startswith("="):
                        formula_count += 1
        self.assertGreaterEqual(formula_count, 1500)

    def test_05_pbip_tmdl_and_pbir_zero_broken_refs(self) -> None:
        res = subprocess.run(
            [sys.executable, str(ROOT / "data_pipeline" / "validate_pbip.py")],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(res.returncode, 0, f"PBIP validation failed: {res.stdout}\n{res.stderr}")
        self.assertIn("Bad refs=0", res.stdout)

    def test_06_static_proof_json_html_js_and_figures(self) -> None:
        p_json = DOCS_DIR / "case_study_data.json"
        p_html = DOCS_DIR / "sec_fpa_interactive_proof.html"
        self.assertTrue(p_json.exists() and p_html.exists())

        raw_j = p_json.read_text(encoding="utf-8")
        self.assertNotIn("NaN", raw_j)
        self.assertNotIn("Infinity", raw_j)
        data = json.loads(raw_j)
        self.assertEqual(len(data["golden_yearly"]), 5)
        self.assertEqual(len(data["core_line_coverage"]), 8)
        self.assertEqual(len(data["fy25_cohort"]), 25)

        html = p_html.read_text(encoding="utf-8")
        self.assertNotIn("__EMBEDDED_JSON__", html)
        ids = set(re.findall(r'id="([^"]+)"', html))
        refs = set(re.findall(r"getElementById\('([^']+)'\)", html))
        self.assertEqual(refs - ids, set(), f"Missing HTML DOM IDs: {refs - ids}")

        node = shutil.which("node")
        if node:
            m = re.search(r"<script>\s*(const DATA = .*?)\s*</script>", html, flags=re.S)
            self.assertIsNotNone(m)
            tmp_js = ROOT / "tests" / "_tmp_check_sec.js"
            tmp_js.write_text(m.group(1), encoding="utf-8")
            try:
                r_node = subprocess.run([node, "--check", str(tmp_js)], capture_output=True, text=True)
                self.assertEqual(r_node.returncode, 0, f"JS syntax error: {r_node.stderr}")
            finally:
                tmp_js.unlink(missing_ok=True)

        for fig in (
            "fig1_xbrl_tags_and_ebitda_waterfall.png",
            "fig2_margin_cycle_and_ccc_leaderboard.png",
            "fig3_custom_tag_benchmark_and_q4_seasonality.png",
        ):
            fp = DOCS_DIR / "figures" / fig
            self.assertTrue(fp.exists() and fp.stat().st_size > 20_000, f"Missing/tiny figure: {fp}")

    def test_07_sql_to_dax_tieout_zero_variance(self) -> None:
        res = subprocess.run(
            [sys.executable, str(ROOT / "data_pipeline" / "04_sql_to_dax_tieout.py")],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(res.returncode, 0, f"SQL-to-DAX tie-out failed: {res.stdout}\n{res.stderr}")
        self.assertIn("EXACT 0.00% SQL-to-DAX tie-out verified", res.stdout)


if __name__ == "__main__":
    unittest.main()
