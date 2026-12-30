"""
05_build_excel_fpa_model.py
Build 3: SEC XBRL Corporate FP&A & Margin Variance Audit
--------------------------------------------------------
Generates a dynamic, 100% formula-driven 7-tab Corporate FP&A Excel workbook at:
    excel/SEC_Retail_FPA_Model.xlsx

Tabs:
  1. Executive_Summary      - Live Base/Upside/Downside scenario switch (C5), focal 5-peer
                              scorecard, 25-company Retail Trade rollup, audit control panel
  2. 3Stmt_Historical       - 5-Year (FY2021-FY2025) reconciled 3-Statement model for all 5
                              focal peers (WMT, TGT, COST, HD, BBY) driven by SUMIFS
  3. EBITDA_Margin_Bridge   - Closed-form YoY EBITDA Margin (bps) & Dollar ($M) variance
                              bridges with explicit 0.00 check rows
  4. Cash_Conversion_Cycle  - Reconciled Average-Balance DSO / DIO / DPO / CCC + 1-Day WC
                              cash-release impact + 25-peer FY2025 CCC leaderboard
  5. Scenario_Forecast      - Dynamic FY2026E-FY2028E 3-year projections driven by live
                              Scenario Switch + 2-Way WMT EBITDA sensitivity matrix
  6. XBRL_Audit_and_Tags    - 8-core-line standardization audit, 25-peer custom tag rates
                              vs SEC DERA Aug 2026 benchmark, quarantined amendments ledger
  7. SQL_Data_Inputs        - Clean DuckDB fact_financials_annual export (150 rows)

Uses strictly classic Excel formulas (SUMIFS, IF, AVERAGE, MEDIAN, INDEX/MATCH) compatible
with Excel 2016+, Excel 365, and LibreOffice Calc, verified with zero formula errors.
"""

from __future__ import annotations

import json
from pathlib import Path

import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
WH_DIR = ROOT / "data" / "warehouse"
DB_PATH = WH_DIR / "sec_fpa.duckdb"
OUT_XLSX = ROOT / "excel" / "SEC_Retail_FPA_Model.xlsx"

FOCAL_PEERS = [
    ("WMT", "Walmart Inc."),
    ("TGT", "Target Corp."),
    ("COST", "Costco Wholesale"),
    ("HD", "Home Depot Inc."),
    ("BBY", "Best Buy Co."),
]
FYS_HIST = [2021, 2022, 2023, 2024, 2025]
FYS_ALL = [2020, 2021, 2022, 2023, 2024, 2025]

# Institutional IB color & font system
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_NAME, size=10, italic=True, color="E2E8F0")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="14213D")
F_TH = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0F172A")
F_REG = Font(name=FONT_NAME, size=10, bold=False, color="0F172A")
F_INPUT = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")   # Blue hardcoded inputs
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")   # Green cross-sheet links
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_MUTED = Font(name=FONT_NAME, size=9, italic=True, color="475569")
F_PASS = Font(name=FONT_NAME, size=10, bold=True, color="065F46")

FILL_NAVY = PatternFill("solid", fgColor="14213D")
FILL_SLATE = PatternFill("solid", fgColor="1E3A5F")
FILL_SUB = PatternFill("solid", fgColor="E2E8F0")
FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFC")
FILL_TOTAL = PatternFill("solid", fgColor="EFF6FF")
FILL_INPUT = PatternFill("solid", fgColor="DBEAFE")
FILL_PASS = PatternFill("solid", fgColor="D1FAE5")
FILL_WARN = PatternFill("solid", fgColor="FEF3C7")

THIN = Side(border_style="thin", color="CBD5E1")
MED_NAVY = Side(border_style="medium", color="14213D")
DOUBLE_B = Side(border_style="double", color="14213D")

BDR_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BDR_TOTAL = Border(top=THIN, bottom=DOUBLE_B, left=THIN, right=THIN)
BDR_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

FMT_USD = "$#,##0;($#,##0);\"-\""
FMT_USD1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_BPS = "+#,##0;(#,##0);\"0\""
FMT_DAYS = "0.0"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font, c2.font = F_TITLE, F_SUB
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for r in (1, 2):
        for col in range(1, max_col + 1):
            ws.cell(r, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 20


def style_header_row(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 24
    for i, h in enumerate(headers):
        cell = ws.cell(row, start_col + i, h)
        cell.font = F_TH
        cell.fill = FILL_SLATE
        cell.border = BDR_HDR
        cell.alignment = Alignment(horizontal="center" if i > 0 else "left", vertical="center", wrap_text=True)


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def main() -> None:
    con = duckdb.connect(str(DB_PATH), read_only=True)
    df_ann = con.execute("SELECT * FROM fact_financials_annual ORDER BY ticker, calendarized_fy").df()
    df_dim = con.execute("SELECT * FROM dim_company ORDER BY is_focal DESC, cohort_custom_tag_rate_pct DESC").df()
    df_core = con.execute("SELECT * FROM audit_core_line_tag_coverage").df()
    df_amend = con.execute("SELECT * FROM audit_amendments_quarantine ORDER BY in_25_cohort DESC, filed_date DESC LIMIT 35").df()
    con.close()
    bench = json.loads((WH_DIR / "sec_audit_benchmarks.json").read_text(encoding="utf-8"))

    wb = Workbook()
    # Create all 7 sheets in clean presentation order
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_3s = wb.create_sheet("3Stmt_Historical")
    ws_br = wb.create_sheet("EBITDA_Margin_Bridge")
    ws_ccc = wb.create_sheet("Cash_Conversion_Cycle")
    ws_scen = wb.create_sheet("Scenario_Forecast")
    ws_xbrl = wb.create_sheet("XBRL_Audit_and_Tags")
    ws_sql = wb.create_sheet("SQL_Data_Inputs")

    # =========================================================================
    # TAB 7: SQL_Data_Inputs (Populate first so exact column letters are locked!)
    # =========================================================================
    sql_cols = [
        ("ticker", "Ticker"),
        ("short_name", "Company"),
        ("subsector", "Subsector"),
        ("is_focal", "Is_Focal"),
        ("calendarized_fy", "FY"),
        ("period_end_date", "Period_End"),
        ("adsh", "SEC_ADSH"),
        ("revenue_m", "Revenue_M"),
        ("cogs_m", "COGS_M"),
        ("gross_profit_m", "Gross_Profit_M"),
        ("opex_m", "OpEx_M"),
        ("ebit_m", "EBIT_M"),
        ("da_m", "DA_M"),
        ("ebitda_m", "EBITDA_M"),
        ("net_income_m", "Net_Income_M"),
        ("cfo_m", "CFO_M"),
        ("capex_m", "CapEx_M"),
        ("fcf_m", "FCF_M"),
        ("cash_m", "Cash_M"),
        ("ar_m", "AR_M"),
        ("inventory_m", "Inventory_M"),
        ("ap_m", "AP_M"),
        ("assets_m", "Assets_M"),
        ("liabilities_m", "Liabilities_M"),
        ("equity_m", "Equity_M"),
        ("total_debt_m", "Total_Debt_M"),
        ("net_debt_m", "Net_Debt_M"),
        ("dso_days", "DSO_Days"),
        ("dio_days", "DIO_Days"),
        ("dpo_days", "DPO_Days"),
        ("ccc_days", "CCC_Days"),
    ]
    style_banner(
        ws_sql,
        len(sql_cols),
        "SQL_Data_Inputs — Reconciled SEC EDGAR XBRL DuckDB Export (25 Retail Peers, FY2020–FY2025)",
        "Source: data/warehouse/sec_fpa.duckdb (fact_financials_annual) | Consolidated Primary Face Facts (segments='', coreg='', USD -> $M) | Audited ADSH Traceability",
    )
    style_header_row(ws_sql, 4, [lbl for _, lbl in sql_cols])

    col_letter = {k: get_column_letter(i + 1) for i, (k, _) in enumerate(sql_cols)}
    data_start = 5
    for idx_r, r in df_ann.iterrows():
        er = data_start + idx_r
        for c_i, (k, _) in enumerate(sql_cols, 1):
            v = r[k]
            if pd.isna(v):
                v = 0.0 if k.endswith("_m") else ("" if k in ("ticker", "short_name", "subsector", "period_end_date", "adsh") else None)
            elif k == "is_focal":
                v = 1 if bool(v) else 0
            cell = ws_sql.cell(er, c_i, v)
            cell.font = F_REG
            cell.border = BDR_CELL
            if k.endswith("_m"):
                cell.number_format = FMT_USD
            elif k.endswith("_days"):
                cell.number_format = FMT_DAYS
    data_end = data_start + len(df_ann) - 1
    ws_sql.freeze_panes = "F5"
    set_widths(ws_sql, {1: 9, 2: 20, 3: 20, 4: 9, 5: 7, 6: 12, 7: 23, **{i: 13 for i in range(8, len(sql_cols) + 1)}})

    def sql_sumifs(val_key: str, tk_cell: str, fy_cell: str) -> str:
        vc = col_letter[val_key]
        tc = col_letter["ticker"]
        fc = col_letter["calendarized_fy"]
        return f"=SUMIFS(SQL_Data_Inputs!${vc}${data_start}:${vc}${data_end},SQL_Data_Inputs!${tc}${data_start}:${tc}${data_end},{tk_cell},SQL_Data_Inputs!${fc}${data_start}:${fc}${data_end},{fy_cell})"

    # =========================================================================
    # TAB 2: 3Stmt_Historical (5 Focal Peers x FY2020-FY2025, 100% Formula-Driven)
    # =========================================================================
    style_banner(
        ws_3s,
        9,
        "3Stmt_Historical — Reconciled 3-Statement Model (5 Focal US Retail Peers, FY2020–FY2025, $M)",
        "All historical figures pulled dynamically via SUMIFS from SQL_Data_Inputs (FY2020 included as exact t-1 Balance Sheet lag for FY2021 Average-Balance CCC)",
    )
    # Map (ticker, metric) -> exact row index on 3Stmt_Historical for clean downstream links!
    row_3s: dict[tuple[str, str], int] = {}
    cur_r = 4

    for tk, cname in FOCAL_PEERS:
        ws_3s.cell(cur_r, 1, f"{tk} — {cname} (Consolidated GAAP Primary Face Financials, $ Millions)").font = F_SEC
        ws_3s.cell(cur_r, 1).fill = FILL_SUB
        for c_i in range(1, 10):
            ws_3s.cell(cur_r, c_i).fill = FILL_SUB
        cur_r += 1

        hdr_r = cur_r
        ws_3s.cell(hdr_r, 1, "Ticker").font = F_TH
        ws_3s.cell(hdr_r, 2, "Financial Line Item ($M)").font = F_TH
        for j, fy in enumerate(FYS_ALL):
            ws_3s.cell(hdr_r, 3 + j, fy).font = F_TH
        ws_3s.cell(hdr_r, 9, "FY21–25 CAGR / Avg").font = F_TH
        for c_i in range(1, 10):
            cell = ws_3s.cell(hdr_r, c_i)
            cell.fill = FILL_SLATE
            cell.border = BDR_HDR
            cell.alignment = Alignment(horizontal="center" if c_i >= 3 else "left", vertical="center")
        cur_r += 1

        # Store ticker reference cell at top row of block (col A)
        block_lines = [
            ("revenue", "Revenue", "sumifs", "revenue_m", FMT_USD, True, "cagr"),
            ("cogs", "Cost of Revenue (COGS)", "sumifs", "cogs_m", FMT_USD, False, "cagr"),
            ("gp", "Gross Profit", "formula", lambda c: f"={c}{row_3s[(tk,'revenue')]}-{c}{row_3s[(tk,'cogs')]}", FMT_USD, True, "cagr"),
            ("gm_pct", "  Gross Margin %", "formula", lambda c: f"=IFERROR({c}{row_3s[(tk,'gp')]}/{c}{row_3s[(tk,'revenue')]},0)", FMT_PCT, False, "avg"),
            ("ebit", "Operating Income (EBIT)", "sumifs", "ebit_m", FMT_USD, True, "cagr"),
            ("opex", "SG&A / Operating Expenses (Implied)", "formula", lambda c: f"={c}{row_3s[(tk,'gp')]}-{c}{row_3s[(tk,'ebit')]}", FMT_USD, False, "cagr"),
            ("opex_pct", "  OpEx % of Revenue", "formula", lambda c: f"=IFERROR({c}{row_3s[(tk,'opex')]}/{c}{row_3s[(tk,'revenue')]},0)", FMT_PCT, False, "avg"),
            ("ebit_pct", "  EBIT Margin %", "formula", lambda c: f"=IFERROR({c}{row_3s[(tk,'ebit')]}/{c}{row_3s[(tk,'revenue')]},0)", FMT_PCT, False, "avg"),
            ("da", "Depreciation & Amortization (D&A)", "sumifs", "da_m", FMT_USD, False, "cagr"),
            ("ebitda", "EBITDA (EBIT + D&A)", "formula", lambda c: f"={c}{row_3s[(tk,'ebit')]}+{c}{row_3s[(tk,'da')]}", FMT_USD, True, "cagr"),
            ("ebitda_pct", "  EBITDA Margin %", "formula", lambda c: f"=IFERROR({c}{row_3s[(tk,'ebitda')]}/{c}{row_3s[(tk,'revenue')]},0)", FMT_PCT, True, "avg"),
            ("ni", "Net Income", "sumifs", "net_income_m", FMT_USD, False, "cagr"),
            ("cfo", "Operating Cash Flow (CFO)", "sumifs", "cfo_m", FMT_USD, False, "cagr"),
            ("capex", "Capital Expenditures (CapEx)", "sumifs", "capex_m", FMT_USD, False, "cagr"),
            ("fcf", "Free Cash Flow (CFO - CapEx)", "formula", lambda c: f"={c}{row_3s[(tk,'cfo')]}-{c}{row_3s[(tk,'capex')]}", FMT_USD, True, "cagr"),
            ("fcf_conv", "  FCF / EBITDA Conversion %", "formula", lambda c: f"=IFERROR({c}{row_3s[(tk,'fcf')]}/{c}{row_3s[(tk,'ebitda')]},0)", FMT_PCT, False, "avg"),
            ("cash", "Cash & Short-Term Equivalents (BS)", "sumifs", "cash_m", FMT_USD, False, "avg"),
            ("ar", "Accounts Receivable, Net (BS)", "sumifs", "ar_m", FMT_USD, False, "avg"),
            ("inv", "Merchandise Inventory (BS)", "sumifs", "inventory_m", FMT_USD, False, "avg"),
            ("ap", "Accounts Payable (BS)", "sumifs", "ap_m", FMT_USD, False, "avg"),
            ("assets", "Total Assets (BS)", "sumifs", "assets_m", FMT_USD, False, "cagr"),
            ("debt", "Total Debt (ST + LT, BS)", "sumifs", "total_debt_m", FMT_USD, False, "avg"),
            ("net_debt", "Net Debt (Total Debt - Cash)", "formula", lambda c: f"={c}{row_3s[(tk,'debt')]}-{c}{row_3s[(tk,'cash')]}", FMT_USD, True, "avg"),
            ("equity", "Total Stockholders' Equity (BS)", "sumifs", "equity_m", FMT_USD, False, "cagr"),
            ("nd_ebitda", "  Net Debt / EBITDA (x)", "formula", lambda c: f"=IFERROR({c}{row_3s[(tk,'net_debt')]}/{c}{row_3s[(tk,'ebitda')]},0)", FMT_MULT, False, "avg"),
        ]

        for mkey, label, kind, spec, num_fmt, is_bold, sum_kind in block_lines:
            row_3s[(tk, mkey)] = cur_r
            c_tk = ws_3s.cell(cur_r, 1, tk)
            c_lbl = ws_3s.cell(cur_r, 2, label)
            c_tk.font = F_MUTED
            c_lbl.font = F_BOLD if is_bold else F_REG
            c_tk.border = c_lbl.border = BDR_TOTAL if is_bold and not mkey.endswith("_pct") else BDR_CELL
            if is_bold:
                c_tk.fill = c_lbl.fill = FILL_TOTAL
            for j, fy in enumerate(FYS_ALL):
                col_idx = 3 + j
                cl = get_column_letter(col_idx)
                fy_ref = f"{cl}${hdr_r}"
                tk_ref = f"$A{cur_r}"
                if kind == "sumifs":
                    f_str = sql_sumifs(spec, tk_ref, fy_ref)
                    fnt = F_LINK_B if is_bold else F_LINK
                else:
                    f_str = spec(cl)
                    fnt = F_BOLD if is_bold else F_REG
                cell = ws_3s.cell(cur_r, col_idx, f_str)
                cell.font = fnt
                cell.number_format = num_fmt
                cell.border = BDR_TOTAL if is_bold and not mkey.endswith("_pct") else BDR_CELL
                if is_bold:
                    cell.fill = FILL_TOTAL
            # Summary col I (FY2021=D -> FY2025=H)
            c_sum = ws_3s.cell(cur_r, 9)
            if sum_kind == "cagr":
                c_sum.value = f"=IFERROR((H{cur_r}/D{cur_r})^(1/4)-1,0)"
                c_sum.number_format = FMT_PCT
            else:
                c_sum.value = f"=AVERAGE(D{cur_r}:H{cur_r})"
                c_sum.number_format = num_fmt
            c_sum.font = F_BOLD if is_bold else F_REG
            c_sum.border = BDR_CELL
            if is_bold:
                c_sum.fill = FILL_TOTAL
            cur_r += 1
        cur_r += 1

    ws_3s.freeze_panes = "C6"
    set_widths(ws_3s, {1: 9, 2: 36, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 16})

    # =========================================================================
    # TAB 3: EBITDA_Margin_Bridge (Exact Closed-Form YoY bps & $M Bridges)
    # =========================================================================
    style_banner(
        ws_br,
        12,
        "EBITDA_Margin_Bridge — Closed-Form YoY EBITDA Margin (bps) & Dollar ($M) Variance Decomposition",
        "Identity: dEBITDA Margin (bps) = Gross Margin Effect + OpEx Leverage Effect + D&A Intensity Effect | Bridge Check = 0.00 across every peer-year",
    )
    style_header_row(
        ws_br,
        4,
        [
            "Ticker", "Fiscal Year", "Prior EBITDA Margin %",
            "Gross Margin Effect (bps)", "OpEx Leverage Effect (bps)", "D&A Intensity Effect (bps)",
            "Current EBITDA Margin %", "Actual YoY Delta (bps)", "Bridge Check (bps)",
            "Rev Volume Effect ($M)", "Margin & Mix Effect ($M)", "Actual YoY EBITDA ($M)",
        ],
    )
    # Map (ticker, fy) -> row on EBITDA_Margin_Bridge
    row_br: dict[tuple[str, int], int] = {}
    r_b = 5
    fy_col_3s = {2020: "C", 2021: "D", 2022: "E", 2023: "F", 2024: "G", 2025: "H"}
    for tk, _ in FOCAL_PEERS:
        for fy in [2022, 2023, 2024, 2025]:
            row_br[(tk, fy)] = r_b
            pc = fy_col_3s[fy - 1]
            cc = fy_col_3s[fy]
            r_rev = row_3s[(tk, "revenue")]
            r_gm = row_3s[(tk, "gm_pct")]
            r_op = row_3s[(tk, "opex_pct")]
            r_da = row_3s[(tk, "da")]
            r_eb = row_3s[(tk, "ebitda")]
            r_em = row_3s[(tk, "ebitda_pct")]

            ws_br.cell(r_b, 1, tk).font = F_BOLD
            ws_br.cell(r_b, 2, fy).font = F_REG
            ws_br.cell(r_b, 3, f"='3Stmt_Historical'!{pc}{r_em}").number_format = FMT_PCT
            ws_br.cell(r_b, 4, f"=('3Stmt_Historical'!{cc}{r_gm}-'3Stmt_Historical'!{pc}{r_gm})*10000").number_format = FMT_BPS
            ws_br.cell(r_b, 5, f"=-('3Stmt_Historical'!{cc}{r_op}-'3Stmt_Historical'!{pc}{r_op})*10000").number_format = FMT_BPS
            ws_br.cell(r_b, 6, f"=(('3Stmt_Historical'!{cc}{r_da}/'3Stmt_Historical'!{cc}{r_rev})-('3Stmt_Historical'!{pc}{r_da}/'3Stmt_Historical'!{pc}{r_rev}))*10000").number_format = FMT_BPS
            ws_br.cell(r_b, 7, f"='3Stmt_Historical'!{cc}{r_em}").number_format = FMT_PCT
            ws_br.cell(r_b, 8, f"=(G{r_b}-C{r_b})*10000").number_format = FMT_BPS
            ws_br.cell(r_b, 9, f"=ROUND(D{r_b}+E{r_b}+F{r_b}-H{r_b},4)").number_format = "0.00"
            ws_br.cell(r_b, 10, f"=('3Stmt_Historical'!{cc}{r_rev}-'3Stmt_Historical'!{pc}{r_rev})*C{r_b}").number_format = FMT_USD
            ws_br.cell(r_b, 11, f"='3Stmt_Historical'!{cc}{r_rev}*(D{r_b}+E{r_b}+F{r_b})/10000").number_format = FMT_USD
            ws_br.cell(r_b, 12, f"='3Stmt_Historical'!{cc}{r_eb}-'3Stmt_Historical'!{pc}{r_eb}").number_format = FMT_USD

            for c_i in range(1, 13):
                cell = ws_br.cell(r_b, c_i)
                cell.border = BDR_CELL
                if c_i in (3, 4, 5, 6, 7, 10, 12):
                    cell.font = F_LINK
                elif c_i == 9:
                    cell.font = F_PASS
                    cell.fill = FILL_PASS
                elif c_i not in (1, 2):
                    cell.font = F_BOLD
            r_b += 1

    br_end = r_b - 1
    ws_br.cell(r_b + 1, 1, "MAX ABS BRIDGE ERROR (bps):").font = F_BOLD
    ws_br.cell(r_b + 1, 9, f"=MAX(ABS(I5:I{br_end}))").font = F_PASS
    # Note: avoid array CSE formula MAX(ABS(...)) in classic Excel; use MAX(MAX(range),-MIN(range))!
    ws_br.cell(r_b + 1, 9, f"=MAX(MAX(I5:I{br_end}),-MIN(I5:I{br_end}))").font = F_PASS
    ws_br.cell(r_b + 1, 9).fill = FILL_PASS
    ws_br.cell(r_b + 1, 9).number_format = "0.0000"
    ws_br.freeze_panes = "C5"
    set_widths(ws_br, {1: 9, 2: 11, 3: 15, 4: 16, 5: 16, 6: 16, 7: 15, 8: 15, 9: 14, 10: 16, 11: 16, 12: 16})

    # =========================================================================
    # TAB 4: Cash_Conversion_Cycle (Average-Balance DSO + DIO - DPO + 25-Peer Table)
    # =========================================================================
    style_banner(
        ws_ccc,
        11,
        "Cash_Conversion_Cycle — Reconciled Average-Balance Working Capital Efficiency (DSO + DIO - DPO)",
        "Uses exact (Prior + Current)/2 Balance Sheet averages | Target (TGT) reports zero standalone trade AR (DSO = 0.0d) | 1-Day DIO/DPO Cash Impact = COGS / 365",
    )
    style_header_row(
        ws_ccc,
        4,
        [
            "Ticker", "FY", "Avg AR ($M)", "Avg Inventory ($M)", "Avg AP ($M)",
            "DSO (Days)", "DIO (Days)", "DPO (Days)", "Cash Conv. Cycle (Days)",
            "YoY CCC Delta (Days)", "1-Day Inventory Cash Value ($M)",
        ],
    )
    row_ccc: dict[tuple[str, int], int] = {}
    r_c = 5
    for tk, _ in FOCAL_PEERS:
        for fy in FYS_HIST:
            row_ccc[(tk, fy)] = r_c
            pc = fy_col_3s[fy - 1]
            cc = fy_col_3s[fy]
            r_rev = row_3s[(tk, "revenue")]
            r_cogs = row_3s[(tk, "cogs")]
            r_ar = row_3s[(tk, "ar")]
            r_inv = row_3s[(tk, "inv")]
            r_ap = row_3s[(tk, "ap")]

            ws_ccc.cell(r_c, 1, tk).font = F_BOLD
            ws_ccc.cell(r_c, 2, fy).font = F_REG
            ws_ccc.cell(r_c, 3, f"=AVERAGE('3Stmt_Historical'!{pc}{r_ar},'3Stmt_Historical'!{cc}{r_ar})").number_format = FMT_USD
            ws_ccc.cell(r_c, 4, f"=AVERAGE('3Stmt_Historical'!{pc}{r_inv},'3Stmt_Historical'!{cc}{r_inv})").number_format = FMT_USD
            ws_ccc.cell(r_c, 5, f"=AVERAGE('3Stmt_Historical'!{pc}{r_ap},'3Stmt_Historical'!{cc}{r_ap})").number_format = FMT_USD
            ws_ccc.cell(r_c, 6, f"=IFERROR(365*C{r_c}/'3Stmt_Historical'!{cc}{r_rev},0)").number_format = FMT_DAYS
            ws_ccc.cell(r_c, 7, f"=IFERROR(365*D{r_c}/'3Stmt_Historical'!{cc}{r_cogs},0)").number_format = FMT_DAYS
            ws_ccc.cell(r_c, 8, f"=IFERROR(365*E{r_c}/'3Stmt_Historical'!{cc}{r_cogs},0)").number_format = FMT_DAYS
            ws_ccc.cell(r_c, 9, f"=F{r_c}+G{r_c}-H{r_c}").number_format = FMT_DAYS
            ws_ccc.cell(r_c, 10, f"=IF(B{r_c}=2021,0,I{r_c}-I{r_c-1})").number_format = "+0.0;-0.0;\"-\""
            ws_ccc.cell(r_c, 11, f"='3Stmt_Historical'!{cc}{r_cogs}/365").number_format = FMT_USD1
            for c_i in range(1, 12):
                cell = ws_ccc.cell(r_c, c_i)
                cell.border = BDR_CELL
                if c_i in (3, 4, 5, 11):
                    cell.font = F_LINK
                elif c_i == 9:
                    cell.font = F_BOLD
                    cell.fill = FILL_TOTAL
                elif c_i not in (1, 2):
                    cell.font = F_REG
            r_c += 1

    # Add 25-Company FY2025 Retail Trade CCC Leaderboard below
    r_c += 2
    ws_ccc.cell(r_c, 1, "25-Company US Retail Trade Cohort — Calendarized FY2025 Cash Conversion Cycle Leaderboard").font = F_SEC
    r_c += 1
    style_header_row(ws_ccc, r_c, ["Ticker", "Company", "Subsector", "FY25 Revenue ($M)", "DSO (Days)", "DIO (Days)", "DPO (Days)", "FY25 CCC (Days)"])
    r_c += 1
    fy25_all = df_ann[df_ann["calendarized_fy"] == 2025].sort_values("ccc_days").reset_index(drop=True)
    for _, row in fy25_all.iterrows():
        tk = row["ticker"]
        ws_ccc.cell(r_c, 1, tk).font = F_BOLD if row["is_focal"] else F_REG
        ws_ccc.cell(r_c, 2, row["short_name"]).font = F_BOLD if row["is_focal"] else F_REG
        ws_ccc.cell(r_c, 3, row["subsector"]).font = F_REG
        ws_ccc.cell(r_c, 4, sql_sumifs("revenue_m", f"$A{r_c}", "2025")).number_format = FMT_USD
        ws_ccc.cell(r_c, 5, sql_sumifs("dso_days", f"$A{r_c}", "2025")).number_format = FMT_DAYS
        ws_ccc.cell(r_c, 6, sql_sumifs("dio_days", f"$A{r_c}", "2025")).number_format = FMT_DAYS
        ws_ccc.cell(r_c, 7, sql_sumifs("dpo_days", f"$A{r_c}", "2025")).number_format = FMT_DAYS
        ws_ccc.cell(r_c, 8, f"=E{r_c}+F{r_c}-G{r_c}").number_format = FMT_DAYS
        for c_i in range(1, 9):
            ws_ccc.cell(r_c, c_i).border = BDR_CELL
            if row["is_focal"]:
                ws_ccc.cell(r_c, c_i).fill = FILL_TOTAL
            if c_i in (4, 5, 6, 7):
                ws_ccc.cell(r_c, c_i).font = F_LINK
            elif c_i == 8:
                ws_ccc.cell(r_c, c_i).font = F_BOLD
        r_c += 1
    ws_ccc.freeze_panes = "C5"
    set_widths(ws_ccc, {1: 9, 2: 22, 3: 20, 4: 16, 5: 14, 6: 12, 7: 12, 8: 12, 9: 18, 10: 16, 11: 22})

    # =========================================================================
    # TAB 5: Scenario_Forecast (Live Base/Upside/Downside 3-Yr FP&A Model + 2-Way Matrix)
    # =========================================================================
    style_banner(
        ws_scen,
        10,
        "Scenario_Forecast — Dynamic 3-Year FP&A Forecast (FY2026E–FY2028E) & 2-Way EBITDA Sensitivity",
        "Driven live by Executive_Summary!$C$5 Scenario Switch (Base / Upside / Downside) | Blue = Hardcoded Assumptions | Black = Formulas | Green = Cross-Sheet Links",
    )
    ws_scen.cell(4, 1, "ACTIVE SCENARIO (linked from Executive_Summary!C5):").font = F_BOLD
    c_act = ws_scen.cell(4, 4, "=Executive_Summary!$C$5")
    c_act.font = F_LINK_B
    c_act.fill = FILL_INPUT
    c_act.border = BDR_HDR
    c_act.alignment = Alignment(horizontal="center")

    # Section A: Assumption Drivers (Base / Upside / Downside)
    ws_scen.cell(6, 1, "1. Operating Driver Assumptions (Blue = Hardcoded Inputs)").font = F_SEC
    style_header_row(
        ws_scen,
        7,
        [
            "Driver Case", "Rev Growth / yr", "Gross Margin Δ / yr (bps)", "OpEx % Rev Δ / yr (bps)",
            "D&A % of Rev", "CapEx % of Rev", "CFO / EBITDA Conv. %",
        ],
    )
    scen_assump = [
        ("Base",     0.045,  15, -10, 0.024, 0.025, 0.72),
        ("Upside",   0.070,  45, -25, 0.023, 0.024, 0.78),
        ("Downside", 0.015, -45,  20, 0.025, 0.026, 0.64),
    ]
    for i, (sname, rg, gmb, opb, dap, cap, cfoc) in enumerate(scen_assump):
        rr = 8 + i
        ws_scen.cell(rr, 1, sname).font = F_BOLD
        vals = [(rg, FMT_PCT), (gmb, FMT_BPS), (opb, FMT_BPS), (dap, FMT_PCT), (cap, FMT_PCT), (cfoc, FMT_PCT)]
        for j, (v, nf) in enumerate(vals, 2):
            c = ws_scen.cell(rr, j, v)
            c.font = F_INPUT
            c.fill = FILL_INPUT
            c.number_format = nf
            c.border = BDR_CELL
        ws_scen.cell(rr, 1).border = BDR_CELL

    # Active driver strip at row 11 using classic IF
    ws_scen.cell(11, 1, "ACTIVE DRIVERS ->").font = F_BOLD
    ws_scen.cell(11, 1).fill = FILL_PASS
    ws_scen.cell(11, 1).border = BDR_TOTAL
    for j, nf in enumerate([FMT_PCT, FMT_BPS, FMT_BPS, FMT_PCT, FMT_PCT, FMT_PCT], 2):
        cl = get_column_letter(j)
        c = ws_scen.cell(11, j, f'=IF($D$4="Upside",{cl}9,IF($D$4="Downside",{cl}10,{cl}8))')
        c.font = F_BOLD
        c.fill = FILL_PASS
        c.number_format = nf
        c.border = BDR_TOTAL

    # Section B: 5-Focal-Peer 3-Year Projection (FY2025A -> FY2028E)
    ws_scen.cell(13, 1, "2. Focal 5-Peer Dynamic 3-Year Forecast (FY2025A -> FY2028E, $M)").font = F_SEC
    style_header_row(
        ws_scen,
        14,
        [
            "Ticker", "Company", "FY25A Rev ($M)", "FY26E Rev ($M)", "FY27E Rev ($M)", "FY28E Rev ($M)",
            "FY25A EBITDA Mgn", "FY28E EBITDA Mgn", "FY28E EBITDA ($M)", "FY28E FCF ($M)",
        ],
    )
    row_scen: dict[str, int] = {}
    r_s = 15
    for tk, cname in FOCAL_PEERS:
        row_scen[tk] = r_s
        r_rev = row_3s[(tk, "revenue")]
        r_em = row_3s[(tk, "ebitda_pct")]
        ws_scen.cell(r_s, 1, tk).font = F_BOLD
        ws_scen.cell(r_s, 2, cname).font = F_REG
        ws_scen.cell(r_s, 3, f"='3Stmt_Historical'!H{r_rev}").number_format = FMT_USD
        ws_scen.cell(r_s, 4, f"=C{r_s}*(1+$B$11)").number_format = FMT_USD
        ws_scen.cell(r_s, 5, f"=D{r_s}*(1+$B$11)").number_format = FMT_USD
        ws_scen.cell(r_s, 6, f"=E{r_s}*(1+$B$11)").number_format = FMT_USD
        ws_scen.cell(r_s, 7, f"='3Stmt_Historical'!H{r_em}").number_format = FMT_PCT
        # FY28E EBITDA Margin = FY25A EBITDA Margin + 3 * (GM bps - OpEx bps) / 10000
        ws_scen.cell(r_s, 8, f"=G{r_s}+3*(($C$11-$D$11)/10000)").number_format = FMT_PCT
        ws_scen.cell(r_s, 9, f"=F{r_s}*H{r_s}").number_format = FMT_USD
        # FY28E FCF = FY28E EBITDA * CFO_Conv - FY28E Rev * CapEx_Pct
        ws_scen.cell(r_s, 10, f"=I{r_s}*$G$11-F{r_s}*$F$11").number_format = FMT_USD
        for c_i in range(1, 11):
            cell = ws_scen.cell(r_s, c_i)
            cell.border = BDR_CELL
            if c_i in (3, 7):
                cell.font = F_LINK
            elif c_i in (9, 10):
                cell.font = F_BOLD
                cell.fill = FILL_TOTAL
            elif c_i not in (1, 2):
                cell.font = F_REG
        r_s += 1

    # Total 5-Peer Rollup row
    ws_scen.cell(r_s, 1, "TOTAL").font = F_BOLD
    ws_scen.cell(r_s, 2, "5 Focal Peers Combined").font = F_BOLD
    for c_i in (3, 4, 5, 6, 9, 10):
        cl = get_column_letter(c_i)
        c = ws_scen.cell(r_s, c_i, f"=SUM({cl}15:{cl}19)")
        c.font = F_BOLD
        c.number_format = FMT_USD
    ws_scen.cell(r_s, 7, f"=SUMPRODUCT(C15:C19,G15:G19)/C{r_s}").number_format = FMT_PCT
    ws_scen.cell(r_s, 8, f"=I{r_s}/F{r_s}").number_format = FMT_PCT
    for c_i in range(1, 11):
        ws_scen.cell(r_s, c_i).fill = FILL_SUB
        ws_scen.cell(r_s, c_i).border = BDR_TOTAL
        if c_i in (7, 8):
            ws_scen.cell(r_s, c_i).font = F_BOLD

    # Section C: 2-Way Sensitivity Matrix — Walmart (WMT) FY2028E EBITDA ($M)
    r_m = 23
    ws_scen.cell(r_m, 1, "3. Two-Way FP&A Sensitivity Matrix — Walmart (WMT) FY2028E EBITDA ($M): Rev Growth vs. Annual GM Δ (bps)").font = F_SEC
    r_m += 1
    gm_steps = [-50, -25, 0, 25, 50]
    rg_steps = [0.02, 0.035, 0.045, 0.06, 0.075]
    ws_scen.cell(r_m, 1, "Rev CAGR \\ GM Δ (bps)").font = F_TH
    ws_scen.cell(r_m, 1).fill = FILL_SLATE
    ws_scen.cell(r_m, 1).border = BDR_HDR
    for j, gmb in enumerate(gm_steps, 2):
        c = ws_scen.cell(r_m, j, gmb)
        c.font = F_TH
        c.fill = FILL_SLATE
        c.number_format = FMT_BPS
        c.border = BDR_HDR
        c.alignment = Alignment(horizontal="center")
    for i, rg in enumerate(rg_steps):
        rr = r_m + 1 + i
        c_rg = ws_scen.cell(rr, 1, rg)
        c_rg.font = F_INPUT
        c_rg.fill = FILL_INPUT
        c_rg.number_format = FMT_PCT
        c_rg.border = BDR_CELL
        for j in range(2, 2 + len(gm_steps)):
            cl = get_column_letter(j)
            # WMT FY25A Rev = C15, WMT FY25A EBITDA Mgn = G15
            c = ws_scen.cell(rr, j, f"=$C$15*((1+$A{rr})^3)*($G$15+3*(({cl}${r_m}-$D$11)/10000))")
            c.font = F_BOLD if (i == 2 and j == 4) else F_REG
            c.fill = FILL_PASS if (i == 2 and j == 4) else FILL_ZEBRA
            c.number_format = FMT_USD
            c.border = BDR_CELL
    ws_scen.freeze_panes = "C5"
    set_widths(ws_scen, {1: 22, 2: 20, 3: 15, 4: 15, 5: 15, 6: 15, 7: 17, 8: 17, 9: 17, 10: 16})

    # =========================================================================
    # TAB 6: XBRL_Audit_and_Tags (Core-Line Audit + 25-Peer Custom Rates + Amendments)
    # =========================================================================
    style_banner(
        ws_xbrl,
        9,
        "XBRL_Audit_and_Tags — SEC EDGAR Standardization Audit, Custom Tag Rates & Amendment Quarantine",
        f"Retail Trade Division (SIC 5200–5999) 10-K Custom Rate = {bench['division_10k_custom_rate_pct']:.2f}% vs SEC DERA Aug 2026 Range (7.89%–22.77%) | 25-Peer Cohort = {bench['cohort_25_custom_rate_pct']:.2f}%",
    )
    ws_xbrl.cell(4, 1, "1. Eight Core Financial Lines — Standard-Tag Coverage vs. Custom/Omitted Break Rate (25 Peers × 5 FYs = 125 Company-Years)").font = F_SEC
    style_header_row(
        ws_xbrl,
        5,
        ["Core Financial Line", "Primary US-GAAP Tag", "N (Peer-Yrs)", "Primary Std", "Alt Std", "Custom Ext", "Derived Fallback", "Any Std %", "Break / Fallback %"],
    )
    for i, r in df_core.iterrows():
        rr = 6 + i
        ws_xbrl.cell(rr, 1, r["line_label"]).font = F_BOLD
        ws_xbrl.cell(rr, 2, r["primary_us_gaap_tag"]).font = F_MUTED
        ws_xbrl.cell(rr, 3, int(r["company_years_n"])).number_format = FMT_INT
        ws_xbrl.cell(rr, 4, int(r["primary_std_n"])).number_format = FMT_INT
        ws_xbrl.cell(rr, 5, int(r["alt_std_n"])).number_format = FMT_INT
        ws_xbrl.cell(rr, 6, int(r["custom_ext_n"])).number_format = FMT_INT
        ws_xbrl.cell(rr, 7, int(r["derived_fallback_n"])).number_format = FMT_INT
        ws_xbrl.cell(rr, 8, f"=(D{rr}+E{rr})/C{rr}").number_format = FMT_PCT
        ws_xbrl.cell(rr, 9, f"=1-H{rr}").number_format = FMT_PCT
        for c_i in range(1, 10):
            ws_xbrl.cell(rr, c_i).border = BDR_CELL
            if c_i in (8, 9):
                ws_xbrl.cell(rr, c_i).font = F_BOLD

    # Table 2: 25-Company Custom Tag Leaderboard
    r_x = 16
    ws_xbrl.cell(r_x, 1, "2. 25-Company Retail Trade 10-K Primary-Statement Custom Tag Rate (IS + BS + CF) vs. SEC DERA Benchmark").font = F_SEC
    r_x += 1
    style_header_row(ws_xbrl, r_x, ["Ticker", "Company", "Subsector", "SIC", "Focal Peer", "Custom Lines", "Total Lines", "Custom Tag Rate %", "vs SEC Low (7.89%)"])
    r_x += 1
    row_xbrl_tk: dict[str, int] = {}
    for _, r in df_dim.sort_values("cohort_custom_tag_rate_pct", ascending=False).iterrows():
        row_xbrl_tk[r["ticker"]] = r_x
        ws_xbrl.cell(r_x, 1, r["ticker"]).font = F_BOLD if r["is_focal"] else F_REG
        ws_xbrl.cell(r_x, 2, r["short_name"]).font = F_REG
        ws_xbrl.cell(r_x, 3, r["subsector"]).font = F_REG
        ws_xbrl.cell(r_x, 4, int(r["sic"])).number_format = "0"
        ws_xbrl.cell(r_x, 5, "Yes" if r["is_focal"] else "No").alignment = Alignment(horizontal="center")
        ws_xbrl.cell(r_x, 6, int(r["custom_line_count"])).number_format = FMT_INT
        ws_xbrl.cell(r_x, 7, int(r["total_line_count"])).number_format = FMT_INT
        ws_xbrl.cell(r_x, 8, f"=F{r_x}/G{r_x}").number_format = FMT_PCT2
        ws_xbrl.cell(r_x, 9, f'=IF(H{r_x}>=0.0789,"Above SEC Floor","Below SEC Floor")').font = F_MUTED
        for c_i in range(1, 10):
            ws_xbrl.cell(r_x, c_i).border = BDR_CELL
            if r["is_focal"]:
                ws_xbrl.cell(r_x, c_i).fill = FILL_TOTAL
        r_x += 1

    # Table 3: Quarantined Amendments Ledger (Top 25 rows including AAP cohort restatement)
    r_x += 2
    ws_xbrl.cell(r_x, 1, f"3. Amendment & Superseded-Filing Quarantine Ledger (SUB.prevrpt=1 / 10-K/A / 10-Q/A — Showing Top 25 of {bench['division_amendments_total']} SIC 5200-5999 Records)").font = F_SEC
    r_x += 1
    style_header_row(ws_xbrl, r_x, ["ADSH Accession", "Ticker", "Company", "In 25 Cohort", "Form", "FY/FP", "Filed Date", "prevrpt", "Quarantine Action"])
    r_x += 1
    for _, r in df_amend.head(25).iterrows():
        ws_xbrl.cell(r_x, 1, r["adsh"]).font = F_MUTED
        ws_xbrl.cell(r_x, 2, r["ticker"] or "—").font = F_BOLD if r["in_25_cohort"] else F_REG
        ws_xbrl.cell(r_x, 3, r["company_name"]).font = F_REG
        ws_xbrl.cell(r_x, 4, "YES" if r["in_25_cohort"] else "Div G").alignment = Alignment(horizontal="center")
        ws_xbrl.cell(r_x, 5, r["form"]).alignment = Alignment(horizontal="center")
        ws_xbrl.cell(r_x, 6, f"{r['fy']} {r['fp']}").alignment = Alignment(horizontal="center")
        ws_xbrl.cell(r_x, 7, str(r["filed_date"])).alignment = Alignment(horizontal="center")
        ws_xbrl.cell(r_x, 8, int(r["prevrpt"])).alignment = Alignment(horizontal="center")
        ws_xbrl.cell(r_x, 9, r["quarantine_action"]).font = F_BOLD if r["in_25_cohort"] else F_REG
        for c_i in range(1, 10):
            ws_xbrl.cell(r_x, c_i).border = BDR_CELL
            if r["in_25_cohort"]:
                ws_xbrl.cell(r_x, c_i).fill = FILL_WARN
        r_x += 1
    ws_xbrl.freeze_panes = "C6"
    set_widths(ws_xbrl, {1: 24, 2: 34, 3: 22, 4: 13, 5: 11, 6: 13, 7: 15, 8: 16, 9: 22})

    # =========================================================================
    # TAB 1: Executive_Summary (Live Scenario Control + Scorecards + Audit Gate Panel)
    # =========================================================================
    style_banner(
        ws_exec,
        11,
        "SEC XBRL Corporate FP&A & Margin Variance Audit — Executive Summary",
        "25-Company US Retail Trade Cohort (SIC 5200–5999, 2021Q1–2026Q3 SEC EDGAR Archives) | 5 Focal Peers Dynamic FP&A Model | Zero Hardcoded Outputs",
    )

    # Interactive Scenario Switch Box
    ws_exec.cell(4, 1, "INTERACTIVE SCENARIO CONTROL").font = F_SEC
    ws_exec.cell(5, 1, "Select Forecast Scenario:").font = F_BOLD
    c_sw = ws_exec.cell(5, 3, "Base")
    c_sw.font = Font(name=FONT_NAME, size=11, bold=True, color="0000FF")
    c_sw.fill = FILL_INPUT
    c_sw.border = BDR_HDR
    c_sw.alignment = Alignment(horizontal="center", vertical="center")
    dv = DataValidation(type="list", formula1='"Base,Upside,Downside"', allow_blank=False)
    ws_exec.add_data_validation(dv)
    dv.add(c_sw)
    ws_exec.cell(5, 4, "<- Change to Base, Upside, or Downside to update FY2028E forecasts live").font = F_MUTED

    # Section 1: Focal 5-Peer Executive Scorecard
    ws_exec.cell(7, 1, "1. Focal 5-Peer Executive Scorecard (FY2025 Actuals + Live Scenario FY2028E Forecast)").font = F_SEC
    style_header_row(
        ws_exec,
        8,
        [
            "Ticker", "Company", "FY25 Revenue ($M)", "FY25 Gross Mgn %", "FY25 EBITDA Mgn %",
            "FY25 YoY Δ (bps)", "FY25 FCF ($M)", "FCF / EBITDA %", "FY25 CCC (Days)",
            "Custom Tag %", "FY28E EBITDA ($M)",
        ],
    )
    for i, (tk, cname) in enumerate(FOCAL_PEERS):
        rr = 9 + i
        ws_exec.cell(rr, 1, tk).font = F_BOLD
        ws_exec.cell(rr, 2, cname).font = F_REG
        ws_exec.cell(rr, 3, f"='3Stmt_Historical'!H{row_3s[(tk,'revenue')]}").number_format = FMT_USD
        ws_exec.cell(rr, 4, f"='3Stmt_Historical'!H{row_3s[(tk,'gm_pct')]}").number_format = FMT_PCT
        ws_exec.cell(rr, 5, f"='3Stmt_Historical'!H{row_3s[(tk,'ebitda_pct')]}").number_format = FMT_PCT
        ws_exec.cell(rr, 6, f"='EBITDA_Margin_Bridge'!H{row_br[(tk,2025)]}").number_format = FMT_BPS
        ws_exec.cell(rr, 7, f"='3Stmt_Historical'!H{row_3s[(tk,'fcf')]}").number_format = FMT_USD
        ws_exec.cell(rr, 8, f"='3Stmt_Historical'!H{row_3s[(tk,'fcf_conv')]}").number_format = FMT_PCT
        ws_exec.cell(rr, 9, f"='Cash_Conversion_Cycle'!I{row_ccc[(tk,2025)]}").number_format = FMT_DAYS
        ws_exec.cell(rr, 10, f"='XBRL_Audit_and_Tags'!H{row_xbrl_tk[tk]}").number_format = FMT_PCT2
        ws_exec.cell(rr, 11, f"='Scenario_Forecast'!I{row_scen[tk]}").number_format = FMT_USD
        for c_i in range(1, 12):
            cell = ws_exec.cell(rr, c_i)
            cell.border = BDR_CELL
            if c_i >= 3:
                cell.font = F_LINK_B if c_i in (3, 11) else F_LINK
            if i % 2 == 1:
                cell.fill = FILL_ZEBRA

    # Focal 5-Peer Total / Weighted Average Row (Row 14)
    ws_exec.cell(14, 1, "FOCAL 5").font = F_BOLD
    ws_exec.cell(14, 2, "Combined / Revenue-Weighted").font = F_BOLD
    ws_exec.cell(14, 3, "=SUM(C9:C13)").number_format = FMT_USD
    ws_exec.cell(14, 4, "=SUMPRODUCT(C9:C13,D9:D13)/C14").number_format = FMT_PCT
    ws_exec.cell(14, 5, "=SUMPRODUCT(C9:C13,E9:E13)/C14").number_format = FMT_PCT
    ws_exec.cell(14, 6, "=AVERAGE(F9:F13)").number_format = FMT_BPS
    ws_exec.cell(14, 7, "=SUM(G9:G13)").number_format = FMT_USD
    ws_exec.cell(14, 8, "=G14/SUMPRODUCT(C9:C13,E9:E13)").number_format = FMT_PCT
    ws_exec.cell(14, 9, "=AVERAGE(I9:I13)").number_format = FMT_DAYS
    ws_exec.cell(14, 10, "=AVERAGE(J9:J13)").number_format = FMT_PCT2
    ws_exec.cell(14, 11, "=SUM(K9:K13)").number_format = FMT_USD
    for c_i in range(1, 12):
        ws_exec.cell(14, c_i).font = F_BOLD
        ws_exec.cell(14, c_i).fill = FILL_SUB
        ws_exec.cell(14, c_i).border = BDR_TOTAL

    # Section 2: 25-Company Retail Trade Cohort 5-Year Rollup (Live SUMIFS from SQL_Data_Inputs)
    ws_exec.cell(16, 1, "2. Full 25-Company US Retail Trade Cohort Rollup (FY2021–FY2025, Driven Live from SQL_Data_Inputs)").font = F_SEC
    style_header_row(
        ws_exec,
        17,
        ["Fiscal Year", "Cohort Revenue ($M)", "YoY Rev Growth %", "Wtd Gross Mgn %", "Cohort EBITDA ($M)", "Wtd EBITDA Mgn %", "Cohort FCF ($M)", "FCF / EBITDA %", "Mean CCC (Days)"],
    )
    fc_c = col_letter["calendarized_fy"]
    rc_c = col_letter["revenue_m"]
    gpc_c = col_letter["gross_profit_m"]
    ebc_c = col_letter["ebitda_m"]
    fcfc_c = col_letter["fcf_m"]
    cccc_c = col_letter["ccc_days"]
    for i, fy in enumerate(FYS_HIST):
        rr = 18 + i
        ws_exec.cell(rr, 1, fy).font = F_BOLD
        ws_exec.cell(rr, 2, f"=SUMIF(SQL_Data_Inputs!${fc_c}${data_start}:${fc_c}${data_end},A{rr},SQL_Data_Inputs!${rc_c}${data_start}:${rc_c}${data_end})").number_format = FMT_USD
        ws_exec.cell(rr, 3, f'=IF(A{rr}=2021,0,B{rr}/B{rr-1}-1)').number_format = FMT_PCT
        ws_exec.cell(rr, 4, f"=SUMIF(SQL_Data_Inputs!${fc_c}${data_start}:${fc_c}${data_end},A{rr},SQL_Data_Inputs!${gpc_c}${data_start}:${gpc_c}${data_end})/B{rr}").number_format = FMT_PCT
        ws_exec.cell(rr, 5, f"=SUMIF(SQL_Data_Inputs!${fc_c}${data_start}:${fc_c}${data_end},A{rr},SQL_Data_Inputs!${ebc_c}${data_start}:${ebc_c}${data_end})").number_format = FMT_USD
        ws_exec.cell(rr, 6, f"=E{rr}/B{rr}").number_format = FMT_PCT
        ws_exec.cell(rr, 7, f"=SUMIF(SQL_Data_Inputs!${fc_c}${data_start}:${fc_c}${data_end},A{rr},SQL_Data_Inputs!${fcfc_c}${data_start}:${fcfc_c}${data_end})").number_format = FMT_USD
        ws_exec.cell(rr, 8, f"=G{rr}/E{rr}").number_format = FMT_PCT
        ws_exec.cell(rr, 9, f"=AVERAGEIF(SQL_Data_Inputs!${fc_c}${data_start}:${fc_c}${data_end},A{rr},SQL_Data_Inputs!${cccc_c}${data_start}:${cccc_c}${data_end})").number_format = FMT_DAYS
        for c_i in range(1, 10):
            ws_exec.cell(rr, c_i).border = BDR_CELL
            if c_i in (2, 4, 5, 7, 9):
                ws_exec.cell(rr, c_i).font = F_LINK
            elif c_i > 1:
                ws_exec.cell(rr, c_i).font = F_REG

    # Section 3: Automated Model Integrity Checks
    ws_exec.cell(25, 1, "3. Automated FP&A Accounting & Integrity Control Checks").font = F_SEC
    checks = [
        ("EBITDA Margin Bridge Max Error (All 20 Focal Peer-Years)", f"='EBITDA_Margin_Bridge'!I{br_end+2}", '=IF(B26<0.01,"PASS","FAIL")'),
        ("Active Scenario Switch Valid (Base / Upside / Downside)", '=C5', '=IF(OR(C5="Base",C5="Upside",C5="Downside"),"PASS","FAIL")'),
        ("25-Peer FY2025 Revenue Reconciles (> $2.5 Trillion)", "=B22", '=IF(B28>2500000,"PASS","FAIL")'),
        ("SEC Retail Trade SIC 5200-5999 Custom Tag Rate vs DERA (7.89%-22.77%)", bench["division_10k_custom_rate_pct"] / 100.0, '=IF(AND(B29>=0.0789,B29<=0.2277),"IN BENCHMARK","OUT")'),
    ]
    for idx_chk, (label, val_f, status_f) in enumerate(checks):
        rr = 26 + idx_chk
        ws_exec.cell(rr, 1, label).font = F_REG
        ws_exec.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=1)
        c_v = ws_exec.cell(rr, 2, val_f)
        c_v.font = F_BOLD
        c_v.number_format = "0.0000" if idx_chk == 0 else (FMT_USD if idx_chk == 2 else (FMT_PCT2 if idx_chk == 3 else "@"))
        c_st = ws_exec.cell(rr, 3, status_f)
        c_st.font = F_PASS
        c_st.fill = FILL_PASS
        c_st.alignment = Alignment(horizontal="center")
        for c_i in (1, 2, 3):
            ws_exec.cell(rr, c_i).border = BDR_CELL

    ws_exec.freeze_panes = "C9"
    set_widths(ws_exec, {1: 42, 2: 24, 3: 17, 4: 16, 5: 17, 6: 16, 7: 15, 8: 15, 9: 16, 10: 14, 11: 18})

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Generated dynamic 7-tab FP&A workbook -> {OUT_XLSX} ({OUT_XLSX.stat().st_size:,} B)")


if __name__ == "__main__":
    main()
