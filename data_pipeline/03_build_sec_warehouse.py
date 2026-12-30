"""
03_build_sec_warehouse.py
Build 3: SEC XBRL Corporate FP&A & Margin Variance Audit
--------------------------------------------------------
Ingests all 23 cached quarterly SEC EDGAR Financial Statement Data Sets (2021q1-2026q3)
for our verified 25-company US Retail Trade peer cohort (SIC Division G: 5200-5999)
and enforces four automated SEC accounting gates:
  Gate 1 — Consolidated Face Filter: segments == '' AND coreg == '' AND uom == 'USD'
  Gate 2 — Amendment Quarantine: quarantines SUB.prevrpt = 1 superseded filings and logs
           all 10-K/A & 10-Q/A amendments (cohort + entire SIC 5200-5999 division)
  Gate 3 — Duration Gate (qtrs): isolates qtrs=0 (BS), qtrs=1 (standalone Q1-Q3),
           qtrs=3 (9M YTD), qtrs=4 (FY) and derives standalone Q4 = FY - 9M YTD explicitly
  Gate 4 — Custom Extension Tag Audit: joins NUM/PRE to TAG on (tag, version), computes
           TAG.custom = 1 rates vs SEC DERA Aug 2026 benchmarks (7.89%-22.77% SIC;
           8.90%-18.19% filer status) and 8-core-line standard-tag coverage.

Outputs:
  - DuckDB warehouse: data/warehouse/sec_fpa.duckdb
  - Clean Parquet & CSV star-schema tables under data/warehouse/ for Power BI & Excel.
"""

from __future__ import annotations

import json
import time
import zipfile
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

import duckdb
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
CFG_DIR = ROOT / "data_pipeline" / "config"
WH_DIR = ROOT / "data" / "warehouse"
DB_PATH = WH_DIR / "sec_fpa.duckdb"

# Priority-ordered verified US-GAAP / custom tag hierarchies (from 02b empirical audit)
FLOW_TAG_MAP = {
    "revenue": [
        "Revenues",
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "RevenueFromContractWithCustomerIncludingAssessedTax",
        "SalesRevenueNet",
    ],
    "cogs": [
        "CostOfGoodsAndServicesSold",
        "CostOfRevenue",
        "CostOfGoodsAndServiceExcludingDepreciationDepletionAndAmortization",
        "CostOfGoodsSoldAndOccupancyExpenses",  # custom extension tag observed in cohort
    ],
    "gross_profit_reported": [
        "GrossProfit",
    ],
    "ebit": [
        "OperatingIncomeLoss",
    ],
    "pretax_income": [
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments",
    ],
    "interest_exp": [
        "InterestExpense",
        "InterestExpenseNonoperating",
        "InterestExpenseDebt",
    ],
    "interest_net": [
        "InterestIncomeExpenseNonoperatingNet",
        "InterestRevenueExpenseNet",
    ],
    "da": [
        "DepreciationDepletionAndAmortization",
        "DepreciationAndAmortization",
        "DepreciationAmortizationAndAccretionNet",
        "Depreciation",
    ],
    "net_income": [
        "NetIncomeLoss",
        "ProfitLoss",
    ],
    "cfo": [
        "NetCashProvidedByUsedInOperatingActivities",
        "NetCashProvidedByUsedInOperatingActivitiesContinuingOperations",
    ],
    "capex": [
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "PaymentsToAcquireProductiveAssets",
    ],
}

BS_TAG_MAP = {
    "cash": [
        "CashAndCashEquivalentsAtCarryingValue",
        "CashCashEquivalentsAndShortTermInvestments",
        "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
    ],
    "ar": [
        "AccountsReceivableNetCurrent",
        "ReceivablesNetCurrent",
        "AccountsNotesAndLoansReceivableNetCurrent",
    ],
    "inventory": [
        "InventoryNet",
        "InventoryFinishedGoodsNetOfReserves",
        "RetailRelatedInventoryMerchandise",
        "InventoryFinishedGoods",
    ],
    "fifo_inventory": ["FIFOInventoryAmount"],
    "lifo_reserve": ["InventoryLIFOReserve"],
    "ap": [
        "AccountsPayableCurrent",
        "AccountsPayableTradeCurrent",
    ],
    "assets": ["Assets"],
    "liabilities": ["Liabilities"],
    "liab_and_equity": ["LiabilitiesAndStockholdersEquity"],
    "equity": [
        "StockholdersEquity",
        "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    ],
    "debt_lt": [
        "LongTermDebtNoncurrent",
        "LongTermDebtAndCapitalLeaseObligations",
        "LongTermDebt",
    ],
    "debt_st": [
        "LongTermDebtCurrent",
        "LongTermDebtAndCapitalLeaseObligationsCurrent",
        "ShortTermBorrowings",
    ],
}

ALL_WANTED_TAGS = set()
for _m in (FLOW_TAG_MAP, BS_TAG_MAP):
    for _tlist in _m.values():
        ALL_WANTED_TAGS.update(_tlist)
ALL_WANTED_TAGS_B = {t.encode("utf-8") for t in ALL_WANTED_TAGS}

CORE_8_LINES = [
    ("revenue", "Revenue", "RevenueFromContractWithCustomerExcludingAssessedTax", FLOW_TAG_MAP["revenue"]),
    ("cogs", "Cost of Revenue (COGS)", "CostOfGoodsAndServicesSold", FLOW_TAG_MAP["cogs"]),
    ("gross_profit_reported", "Gross Profit (Face Tag)", "GrossProfit", FLOW_TAG_MAP["gross_profit_reported"]),
    ("ebit", "Operating Income (EBIT)", "OperatingIncomeLoss", FLOW_TAG_MAP["ebit"]),
    ("da", "Depreciation & Amortization", "DepreciationDepletionAndAmortization", FLOW_TAG_MAP["da"]),
    ("net_income", "Net Income", "NetIncomeLoss", FLOW_TAG_MAP["net_income"]),
    ("cfo", "Operating Cash Flow (CFO)", "NetCashProvidedByUsedInOperatingActivities", FLOW_TAG_MAP["cfo"]),
    ("capex", "Capital Expenditures (CapEx)", "PaymentsToAcquirePropertyPlantAndEquipment", FLOW_TAG_MAP["capex"]),
]


def parse_yyyymmdd(s: str) -> date | None:
    s = (s or "").strip()
    if len(s) != 8 or not s.isdigit():
        return None
    try:
        return date(int(s[:4]), int(s[4:6]), int(s[6:8]))
    except ValueError:
        return None


def calendarize_fy(d: date) -> int:
    """
    Wall Street retail calendarization:
    Retailers with Jan/Feb 52-53 week fiscal year-ends (e.g., WMT/TGT/HD/BBY ending ~Jan 31, 2026)
    reflect 11 months of calendar 2025 + Holiday 2025, aligning cleanly with Dec-31/Aug-31 peers as FY2025.
    """
    return d.year - 1 if d.month in (1, 2) else d.year


def main() -> None:
    t0 = time.time()
    WH_DIR.mkdir(parents=True, exist_ok=True)
    manifest = json.loads((RAW_DIR / "sec_download_manifest.json").read_text(encoding="utf-8"))
    cohort = json.loads((CFG_DIR / "cohort_25.json").read_text(encoding="utf-8"))

    comp_by_cik = {int(c["cik"]): c for c in cohort["companies"]}
    ciks = set(comp_by_cik.keys())

    # Collected datasets across all 23 quarterly ZIPs
    amendment_rows = []
    custom_filing_rows = []
    div_custom_by_afs = defaultdict(lambda: [0, 0])  # afs -> [custom_lines, total_lines]
    div_custom_totals = [0, 0]

    # Store consolidated candidate facts keyed cleanly for deduplication by latest filed non-superseded filing
    # key = (cik, ddate_str, qtrs_int, tag) -> (form_rank, filed_str, value_float, adsh, version, is_custom, form)
    # form_rank: 2 for 10-K / 10-K/A, 1 for 10-Q / 10-Q/A
    facts_best: dict[tuple[int, str, int, str], tuple[int, str, float, str, str, int, str]] = {}
    # Also track each company's official fiscal year-end dates from 10-K submissions (period)
    fy_periods_by_cik: dict[int, set[str]] = defaultdict(set)
    # Track 10-Q period dates for quarterly table
    q_periods_by_cik: dict[int, list[tuple[str, str, str, str]]] = defaultdict(list)  # (ddate, fp, adsh, filed)

    print(f"[1/5] Streaming all {len(manifest['quarters'])} SEC XBRL archives for 25 Retail peers + SIC 5200-5999 audit...")
    for qtr in manifest["quarters"]:
        zp = RAW_DIR / f"{qtr}.zip"
        with zipfile.ZipFile(zp, "r") as zf:
            cohort_valid_adsh_b = {}  # adsh_b -> (cik, form, fy, fp, period, filed, prevrpt, afs)
            div_10k_adsh_b = {}       # adsh_b -> (cik, afs, form, fy, period, filed)
            with zf.open("sub.txt") as fh:
                hdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                ia = hdr.index("adsh")
                ic = hdr.index("cik")
                inm = hdr.index("name")
                isic = hdr.index("sic")
                iafs = hdr.index("afs")
                iform = hdr.index("form")
                iper = hdr.index("period")
                ify = hdr.index("fy")
                ifp = hdr.index("fp")
                ifiled = hdr.index("filed")
                iprev = hdr.index("prevrpt")

                for raw_ln in fh:
                    p = raw_ln.decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                    if len(p) <= iprev:
                        continue
                    form = p[iform]
                    if form not in ("10-K", "10-Q", "10-K/A", "10-Q/A"):
                        continue
                    cik_s, sic_s = p[ic], p[isic]
                    if not cik_s.isdigit():
                        continue
                    cik = int(cik_s)
                    sic = int(sic_s) if sic_s.isdigit() else -1
                    prevrpt = int(p[iprev]) if p[iprev].isdigit() else 0
                    in_cohort = cik in ciks
                    in_div = 5200 <= sic <= 5999
                    adsh = p[ia]
                    adsh_b = adsh.encode("utf-8")

                    # Gate 2: Quarantine superseded filings (prevrpt=1) & log amendments (10-K/A, 10-Q/A)
                    if (in_cohort or in_div) and (prevrpt == 1 or form.endswith("/A")):
                        reason = (
                            "Superseded original filing (SUB.prevrpt=1)"
                            if prevrpt == 1 and not form.endswith("/A")
                            else ("Superseded amendment (prevrpt=1)" if prevrpt == 1 else f"Restatement / Amendment ({form})")
                        )
                        amendment_rows.append({
                            "sec_archive_qtr": qtr,
                            "adsh": adsh,
                            "cik": cik,
                            "ticker": comp_by_cik[cik]["ticker"] if in_cohort else "",
                            "company_name": comp_by_cik[cik]["short_name"] if in_cohort else p[inm][:60],
                            "in_25_cohort": bool(in_cohort),
                            "sic": sic,
                            "afs": p[iafs],
                            "form": form,
                            "fy": p[ify],
                            "fp": p[ifp],
                            "period_end": p[iper],
                            "filed_date": p[ifiled],
                            "prevrpt": prevrpt,
                            "quarantine_action": "EXCLUDED_SUPERSEDED" if prevrpt == 1 else "LOGGED_AMENDMENT",
                            "quarantine_reason": reason,
                        })

                    if prevrpt == 1:
                        continue  # Gate 2 strictly excludes superseded filings from primary facts

                    if in_div and form == "10-K":
                        div_10k_adsh_b[adsh_b] = (cik, p[iafs] or "Unknown", form, p[ify], p[iper], p[ifiled])

                    if in_cohort:
                        cohort_valid_adsh_b[adsh_b] = (cik, form, p[ify], p[ifp], p[iper], p[ifiled], p[iafs] or "Unknown")
                        if form in ("10-K", "10-K/A") and len(p[iper]) == 8:
                            fy_periods_by_cik[cik].add(p[iper])
                        elif form in ("10-Q", "10-Q/A") and len(p[iper]) == 8:
                            q_periods_by_cik[cik].append((p[iper], p[ifp], adsh, p[ifiled]))

            # Load custom=1 tag keys once per archive
            custom_keys = set()
            with zf.open("tag.txt") as fh:
                thdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                it_tag, it_ver, it_cust = thdr.index("tag"), thdr.index("version"), thdr.index("custom")
                for raw_ln in fh:
                    parts = raw_ln.split(b"\t", 3)
                    if len(parts) >= 3 and parts[it_cust] == b"1":
                        custom_keys.add((parts[it_tag].decode("utf-8", errors="replace"), parts[it_ver].decode("utf-8", errors="replace")))

            # Gate 4: Audit pre.txt primary face statements (IS/BS/CF) for custom tag rates (10-K)
            if div_10k_adsh_b:
                per_adsh_counts = defaultdict(lambda: [0, 0, 0, 0, 0, 0])  # is_c,is_t,bs_c,bs_t,cf_c,cf_t
                with zf.open("pre.txt") as fh:
                    phdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                    ip_stmt, ip_tag, ip_ver = phdr.index("stmt"), phdr.index("tag"), phdr.index("version")
                    for raw_ln in fh:
                        tab = raw_ln.find(b"\t")
                        if tab == -1:
                            continue
                        ab = raw_ln[:tab]
                        if ab not in div_10k_adsh_b:
                            continue
                        parts = raw_ln.decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                        if len(parts) <= ip_ver:
                            continue
                        stmt = parts[ip_stmt]
                        if stmt not in ("IS", "BS", "CF"):
                            continue
                        is_c = 1 if (parts[ip_tag], parts[ip_ver]) in custom_keys else 0
                        cik, afs, form, fy, per, filed = div_10k_adsh_b[ab]
                        div_custom_totals[0] += is_c
                        div_custom_totals[1] += 1
                        div_custom_by_afs[afs][0] += is_c
                        div_custom_by_afs[afs][1] += 1
                        if cik in ciks:
                            slot = 0 if stmt == "IS" else (2 if stmt == "BS" else 4)
                            per_adsh_counts[ab][slot] += is_c
                            per_adsh_counts[ab][slot + 1] += 1

                for ab, cnts in per_adsh_counts.items():
                    cik, afs, form, fy, per, filed = div_10k_adsh_b[ab]
                    tot_c = cnts[0] + cnts[2] + cnts[4]
                    tot_l = cnts[1] + cnts[3] + cnts[5]
                    pd_end = parse_yyyymmdd(per)
                    custom_filing_rows.append({
                        "adsh": ab.decode("utf-8"),
                        "cik": cik,
                        "ticker": comp_by_cik[cik]["ticker"],
                        "short_name": comp_by_cik[cik]["short_name"],
                        "subsector": comp_by_cik[cik]["subsector"],
                        "sic": comp_by_cik[cik]["sic"],
                        "afs": afs,
                        "form": form,
                        "period_end_date": str(pd_end) if pd_end else per,
                        "calendarized_fy": calendarize_fy(pd_end) if pd_end else None,
                        "filed_date": filed,
                        "is_custom_lines": cnts[0],
                        "is_total_lines": cnts[1],
                        "bs_custom_lines": cnts[2],
                        "bs_total_lines": cnts[3],
                        "cf_custom_lines": cnts[4],
                        "cf_total_lines": cnts[5],
                        "custom_line_count": tot_c,
                        "total_line_count": tot_l,
                        "custom_tag_rate_pct": round(tot_c / max(tot_l, 1) * 100.0, 2),
                    })

            # Gate 1 & Gate 3: Stream num.txt for our 25 cohort filings (strictly consolidated USD)
            if cohort_valid_adsh_b:
                with zf.open("num.txt") as fh:
                    nhdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                    in_tag = nhdr.index("tag")
                    in_ver = nhdr.index("version")
                    in_dd = nhdr.index("ddate")
                    in_q = nhdr.index("qtrs")
                    in_uom = nhdr.index("uom")
                    in_seg = nhdr.index("segments")
                    in_cor = nhdr.index("coreg")
                    in_val = nhdr.index("value")

                    for raw_ln in fh:
                        tab1 = raw_ln.find(b"\t")
                        if tab1 == -1:
                            continue
                        ab = raw_ln[:tab1]
                        if ab not in cohort_valid_adsh_b:
                            continue
                        tab2 = raw_ln.find(b"\t", tab1 + 1)
                        if tab2 == -1 or raw_ln[tab1 + 1 : tab2] not in ALL_WANTED_TAGS_B:
                            continue
                        parts = raw_ln.decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                        if len(parts) <= in_val:
                            continue
                        # Gate 1: Consolidated primary face facts only
                        if parts[in_seg] != "" or parts[in_cor] != "" or parts[in_uom] != "USD":
                            continue
                        q_s = parts[in_q]
                        if q_s not in ("0", "1", "3", "4"):
                            continue
                        val_s = parts[in_val]
                        if not val_s:
                            continue
                        try:
                            val = float(val_s)
                        except ValueError:
                            continue

                        cik, form, fy, fp, per, filed, afs = cohort_valid_adsh_b[ab]
                        tag = parts[in_tag]
                        ver = parts[in_ver]
                        dd = parts[in_dd]
                        q_i = int(q_s)
                        is_c = 1 if (tag, ver) in custom_keys else 0
                        # Prefer 10-K/10-K-A over 10-Q for annual/BS-end, and always latest filed date
                        f_rank = 2 if form.startswith("10-K") else 1
                        key = (cik, dd, q_i, tag)
                        cand = (f_rank, filed, val, ab.decode("utf-8"), ver, is_c, form)
                        prev = facts_best.get(key)
                        if prev is None or (cand[0], cand[1]) >= (prev[0], prev[1]):
                            facts_best[key] = cand

    print(f"  Streamed 23 archives in {time.time()-t0:.1f}s | Extracted {len(facts_best):,} deduplicated consolidated facts.")

    # ------------------------------------------------------------------
    # [2/5] Assemble Calendarized Annual 3-Statement Fact Table (FY2020 - FY2025)
    # ------------------------------------------------------------------
    print("[2/5] Assembling calendarized annual 3-statement panel (FY2020-FY2025)...")

    def pick_fact(cik: int, dd: str, qtrs: int, tag_list: list[str]):
        for idx_t, tag in enumerate(tag_list):
            rec = facts_best.get((cik, dd, qtrs, tag))
            if rec is not None:
                return rec[2], tag, rec[3], rec[4], rec[5], idx_t  # val, tag, adsh, ver, is_cust, rank
        return None, None, None, None, 0, -1

    # Discover all annual qtrs=4 revenue period-end dates per CIK (covers comparative years FY2020..FY2025 cleanly!)
    annual_ddates_by_cik: dict[int, dict[int, str]] = defaultdict(dict)
    for (cik, dd, q_i, tag), rec in facts_best.items():
        if q_i != 4 or tag not in FLOW_TAG_MAP["revenue"]:
            continue
        d_obj = parse_yyyymmdd(dd)
        if d_obj is None:
            continue
        cfy = calendarize_fy(d_obj)
        if 2020 <= cfy <= 2025:
            # Prefer date closest to actual 10-K period if multiple (rare fiscal-year-end change)
            existing = annual_ddates_by_cik[cik].get(cfy)
            if existing is None or dd in fy_periods_by_cik[cik] or dd > existing:
                annual_ddates_by_cik[cik][cfy] = dd

    annual_rows = []
    core_line_audit_rows = []

    for c in cohort["companies"]:
        cik = int(c["cik"])
        tk = c["ticker"]
        for cfy in sorted(annual_ddates_by_cik[cik].keys()):
            dd = annual_ddates_by_cik[cik][cfy]
            d_obj = parse_yyyymmdd(dd)

            # Pull flow lines (qtrs=4)
            rev, rev_tag, rev_adsh, rev_ver, rev_cust, rev_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["revenue"])
            cogs, cogs_tag, _, _, cogs_cust, cogs_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["cogs"])
            gp_rep, gp_tag, _, _, gp_cust, gp_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["gross_profit_reported"])
            ebit, ebit_tag, _, _, ebit_cust, ebit_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["ebit"])
            da, da_tag, _, _, da_cust, da_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["da"])
            ni, ni_tag, _, _, ni_cust, ni_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["net_income"])
            cfo, cfo_tag, _, _, cfo_cust, cfo_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["cfo"])
            capex_raw, capex_tag, _, _, capex_cust, capex_rk = pick_fact(cik, dd, 4, FLOW_TAG_MAP["capex"])

            # Revenue sanity: if both Revenues and RevenueFromContractWithCustomerExcludingAssessedTax exist,
            # Revenues is total revenue (e.g. WMT/BURL); pick_fact already prioritizes Revenues first!
            # Derived Gross Profit when omitted on face statement
            derived_gp = False
            if gp_rep is not None:
                gp = gp_rep
            elif rev is not None and cogs is not None:
                gp = rev - cogs
                derived_gp = True
            else:
                gp = None

            # Derived EBIT for BURL / TJX when OperatingIncomeLoss is omitted
            derived_ebit = False
            if ebit is None:
                pt, _, _, _, _, _ = pick_fact(cik, dd, 4, FLOW_TAG_MAP["pretax_income"])
                int_exp, _, _, _, _, _ = pick_fact(cik, dd, 4, FLOW_TAG_MAP["interest_exp"])
                int_net, _, _, _, _, _ = pick_fact(cik, dd, 4, FLOW_TAG_MAP["interest_net"])
                if pt is not None:
                    if int_exp is not None:
                        ebit = pt + abs(int_exp)
                        derived_ebit = True
                        ebit_tag = "DERIVED:PreTax+InterestExp"
                    elif int_net is not None:
                        # For TJX, InterestRevenueExpenseNet is net interest income (+) or expense (-); wait:
                        # check sign: TJX is net cash -> positive interest income -> EBIT = PreTax - interest_income
                        ebit = pt - int_net
                        derived_ebit = True
                        ebit_tag = "DERIVED:PreTax-NetInterest"

            capex = abs(capex_raw) if capex_raw is not None else None
            ebitda = (ebit + da) if (ebit is not None and da is not None) else None
            opex = (gp - ebit) if (gp is not None and ebit is not None) else None
            fcf = (cfo - capex) if (cfo is not None and capex is not None) else None

            # Pull Balance Sheet point-in-time lines (qtrs=0 at exact fiscal year-end ddate)
            cash, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["cash"])
            ar, ar_tag, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["ar"])
            inv, inv_tag, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["inventory"])
            derived_inv = False
            if inv is None:
                fifo_v, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["fifo_inventory"])
                lifo_v, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["lifo_reserve"])
                if fifo_v is not None:
                    inv = fifo_v - abs(lifo_v or 0.0)
                    derived_inv = True
                    inv_tag = "DERIVED:FIFO-LIFOReserve"
            ap, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["ap"])
            assets, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["assets"])
            liab, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["liabilities"])
            equity, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["equity"])
            if liab is None and assets is not None and equity is not None:
                liab = assets - equity
            debt_lt, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["debt_lt"])
            debt_st, _, _, _, _, _ = pick_fact(cik, dd, 0, BS_TAG_MAP["debt_st"])
            total_debt = (debt_lt or 0.0) + (debt_st or 0.0) if (debt_lt is not None or debt_st is not None) else None
            net_debt = (total_debt - (cash or 0.0)) if total_debt is not None else None

            S = 1e6  # Standardize raw USD -> $ Millions cleanly once at ingestion
            def to_m(v):
                return round(v / S, 2) if v is not None else None

            annual_rows.append({
                "cik": cik,
                "ticker": tk,
                "short_name": c["short_name"],
                "subsector": c["subsector"],
                "sic": c["sic"],
                "is_focal": bool(c["is_focal"]),
                "calendarized_fy": cfy,
                "period_end_date": str(d_obj),
                "adsh": rev_adsh or "",
                "revenue_m": to_m(rev),
                "cogs_m": to_m(cogs),
                "gross_profit_m": to_m(gp),
                "opex_m": to_m(opex),
                "ebit_m": to_m(ebit),
                "da_m": to_m(da),
                "ebitda_m": to_m(ebitda),
                "net_income_m": to_m(ni),
                "cfo_m": to_m(cfo),
                "capex_m": to_m(capex),
                "fcf_m": to_m(fcf),
                "cash_m": to_m(cash),
                "ar_m": to_m(ar),
                "inventory_m": to_m(inv),
                "ap_m": to_m(ap),
                "assets_m": to_m(assets),
                "liabilities_m": to_m(liab),
                "equity_m": to_m(equity),
                "total_debt_m": to_m(total_debt),
                "net_debt_m": to_m(net_debt),
                "derived_gross_profit": derived_gp,
                "derived_ebit": derived_ebit,
                "derived_inventory": derived_inv,
                "has_standalone_ar": ar is not None,
                "revenue_tag": rev_tag or "",
                "cogs_tag": cogs_tag or "",
                "ebit_tag": ebit_tag or "",
                "da_tag": da_tag or "",
                "capex_tag": capex_tag or "",
                "inventory_tag": inv_tag or "",
                "cogs_excludes_da_flag": cogs_tag == "CostOfGoodsAndServiceExcludingDepreciationDepletionAndAmortization",
                "cogs_custom_tag_flag": bool(cogs_cust),
            })

            # Audit 8 core financial lines for FY2021-FY2025 (125 company-years)
            if 2021 <= cfy <= 2025:
                line_results = [
                    ("revenue", "Revenue", "RevenueFromContractWithCustomerExcludingAssessedTax", rev, rev_tag, rev_cust, False),
                    ("cogs", "Cost of Revenue (COGS)", "CostOfGoodsAndServicesSold", cogs, cogs_tag, cogs_cust, False),
                    ("gross_profit_reported", "Gross Profit (Face Tag)", "GrossProfit", gp_rep, gp_tag, gp_cust, derived_gp),
                    ("ebit", "Operating Income (EBIT)", "OperatingIncomeLoss", None if derived_ebit else ebit, ebit_tag, ebit_cust, derived_ebit),
                    ("da", "Depreciation & Amortization", "DepreciationDepletionAndAmortization", da, da_tag, da_cust, False),
                    ("net_income", "Net Income", "NetIncomeLoss", ni, ni_tag, ni_cust, False),
                    ("cfo", "Operating Cash Flow", "NetCashProvidedByUsedInOperatingActivities", cfo, cfo_tag, cfo_cust, False),
                    ("capex", "Capital Expenditures", "PaymentsToAcquirePropertyPlantAndEquipment", capex_raw, capex_tag, capex_cust, False),
                ]
                for lkey, llabel, primary_tag, raw_v, used_tag, is_cust, is_der in line_results:
                    if raw_v is not None and not is_cust and used_tag == primary_tag:
                        status = "PRIMARY_STANDARD_TAG"
                    elif raw_v is not None and not is_cust:
                        status = "ALT_STANDARD_TAG"
                    elif raw_v is not None and is_cust:
                        status = "CUSTOM_EXTENSION_TAG"
                    elif is_der:
                        status = "OMITTED_DERIVED_FALLBACK"
                    else:
                        status = "MISSING"
                    core_line_audit_rows.append({
                        "ticker": tk,
                        "calendarized_fy": cfy,
                        "line_key": lkey,
                        "line_label": llabel,
                        "primary_us_gaap_tag": primary_tag,
                        "observed_tag": used_tag or "",
                        "tag_status": status,
                    })

    df_ann = pd.DataFrame(annual_rows).sort_values(["ticker", "calendarized_fy"]).reset_index(drop=True)

    # Compute margins, closed-form YoY EBITDA/Operating Margin Bridges (bps & $M),
    # and Average-Balance Cash Conversion Cycle (DSO, DIO, DPO, CCC) using exact t-1 & t averages!
    df_ann["gross_margin_pct"] = (df_ann["gross_profit_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["opex_pct_rev"] = (df_ann["opex_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["ebit_margin_pct"] = (df_ann["ebit_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["da_pct_rev"] = (df_ann["da_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["ebitda_margin_pct"] = (df_ann["ebitda_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["net_margin_pct"] = (df_ann["net_income_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["fcf_margin_pct"] = (df_ann["fcf_m"] / df_ann["revenue_m"] * 100.0).round(4)
    df_ann["fcf_conversion_pct"] = (df_ann["fcf_m"] / df_ann["ebitda_m"] * 100.0).round(4)
    df_ann["net_debt_to_ebitda"] = (df_ann["net_debt_m"] / df_ann["ebitda_m"]).round(4)

    # Prior-year lags strictly within each ticker (asserting contiguous fy - prev_fy == 1)
    grp = df_ann.groupby("ticker", sort=False)
    df_ann["prev_fy"] = grp["calendarized_fy"].shift(1)
    contiguous = (df_ann["calendarized_fy"] - df_ann["prev_fy"]) == 1

    for col in ("revenue_m", "ebitda_m", "ebit_m", "gross_margin_pct", "opex_pct_rev", "ebit_margin_pct", "da_pct_rev", "ebitda_margin_pct", "ar_m", "inventory_m", "ap_m"):
        df_ann[f"prev_{col}"] = np.where(contiguous, grp[col].shift(1), np.nan)

    df_ann["rev_growth_yoy_pct"] = ((df_ann["revenue_m"] / df_ann["prev_revenue_m"] - 1.0) * 100.0).round(4)
    # Margin Bridge in basis points (100 bps = 1.00 percentage point)
    df_ann["gm_yoy_bps"] = ((df_ann["gross_margin_pct"] - df_ann["prev_gross_margin_pct"]) * 100.0).round(2)
    df_ann["opex_leverage_yoy_bps"] = (-(df_ann["opex_pct_rev"] - df_ann["prev_opex_pct_rev"]) * 100.0).round(2)
    df_ann["ebit_margin_yoy_bps"] = ((df_ann["ebit_margin_pct"] - df_ann["prev_ebit_margin_pct"]) * 100.0).round(2)
    df_ann["da_intensity_yoy_bps"] = ((df_ann["da_pct_rev"] - df_ann["prev_da_pct_rev"]) * 100.0).round(2)
    df_ann["ebitda_margin_yoy_bps"] = ((df_ann["ebitda_margin_pct"] - df_ann["prev_ebitda_margin_pct"]) * 100.0).round(2)
    # Exact closed-form dollar EBITDA bridge ($M):
    # dEBITDA = dRev * prev_ebitda_margin + Rev * dGM + Rev * dOpExLev + Rev * dDA_pct
    df_ann["ebitda_yoy_m"] = (df_ann["ebitda_m"] - df_ann["prev_ebitda_m"]).round(2)
    df_ann["bridge_rev_vol_m"] = ((df_ann["revenue_m"] - df_ann["prev_revenue_m"]) * (df_ann["prev_ebitda_margin_pct"] / 100.0)).round(2)
    df_ann["bridge_gm_rate_m"] = (df_ann["revenue_m"] * (df_ann["gm_yoy_bps"] / 10000.0)).round(2)
    df_ann["bridge_opex_lev_m"] = (df_ann["revenue_m"] * (df_ann["opex_leverage_yoy_bps"] / 10000.0)).round(2)
    df_ann["bridge_da_mix_m"] = (df_ann["revenue_m"] * (df_ann["da_intensity_yoy_bps"] / 10000.0)).round(2)
    df_ann["bridge_check_bps"] = (
        df_ann["gm_yoy_bps"] + df_ann["opex_leverage_yoy_bps"] + df_ann["da_intensity_yoy_bps"] - df_ann["ebitda_margin_yoy_bps"]
    ).round(4)

    # Reconciled Average-Balance Cash Conversion Cycle (DSO + DIO - DPO)
    # Note: zero-AR cash retailers (has_standalone_ar == False) get dso_days = 0.0 (explicitly flagged!)
    avg_ar = np.where(df_ann["has_standalone_ar"], (df_ann["ar_m"].fillna(0.0) + df_ann["prev_ar_m"].fillna(0.0)) / 2.0, 0.0)
    avg_inv = (df_ann["inventory_m"] + df_ann["prev_inventory_m"]) / 2.0
    avg_ap = (df_ann["ap_m"] + df_ann["prev_ap_m"]) / 2.0

    df_ann["dso_days"] = np.where(contiguous & df_ann["revenue_m"].notna(), 365.0 * avg_ar / df_ann["revenue_m"], np.nan).round(2)
    df_ann["dio_days"] = np.where(contiguous & df_ann["cogs_m"].notna(), 365.0 * avg_inv / df_ann["cogs_m"], np.nan).round(2)
    df_ann["dpo_days"] = np.where(contiguous & df_ann["cogs_m"].notna(), 365.0 * avg_ap / df_ann["cogs_m"], np.nan).round(2)
    df_ann["ccc_days"] = (df_ann["dso_days"] + df_ann["dio_days"] - df_ann["dpo_days"]).round(2)

    # Keep FY2021-FY2025 as clean main analytical window (FY2020 served as exact t-1 lag for FY2021 YoY & Average-Balance CCC!)
    df_ann["in_analysis_window"] = df_ann["calendarized_fy"].between(2021, 2025)

    # Drop temporary prev_* helper columns from final exported fact table (keep clean schema)
    drop_prev = [c for c in df_ann.columns if c.startswith("prev_")]
    df_ann_out = df_ann.drop(columns=drop_prev).copy()
    df_ann_out["period_key"] = df_ann_out["calendarized_fy"] * 100 + 4

    # ------------------------------------------------------------------
    # [3/5] Gate 3: Standalone Quarterly Fact Table (qtrs=1 Q1-Q3 + Derived Q4 = FY - 9M)
    # ------------------------------------------------------------------
    print("[3/5] Building standalone quarterly panel (qtrs=1 Q1-Q3 + explicit Q4 = FY - 9M YTD)...")
    q_rows = []
    for c in cohort["companies"]:
        cik = int(c["cik"])
        tk = c["ticker"]
        # Collect all qtrs=1 standalone quarterly revenue dates
        q1_dates = sorted({
            dd for (ck, dd, qi, tag) in facts_best.keys()
            if ck == cik and qi == 1 and tag in FLOW_TAG_MAP["revenue"] and parse_yyyymmdd(dd) is not None
        })
        # Collect all qtrs=3 (9M YTD) dates to pair with FY (qtrs=4) for explicit Q4 = FY - 9M derivation
        ytd9_dates = sorted({
            dd for (ck, dd, qi, tag) in facts_best.keys()
            if ck == cik and qi == 3 and tag in FLOW_TAG_MAP["revenue"] and parse_yyyymmdd(dd) is not None
        })

        for dd in q1_dates:
            d_obj = parse_yyyymmdd(dd)
            if d_obj is None or d_obj.year < 2021:
                continue
            rev, rev_tag, rev_adsh, _, _, _ = pick_fact(cik, dd, 1, FLOW_TAG_MAP["revenue"])
            cogs, _, _, _, _, _ = pick_fact(cik, dd, 1, FLOW_TAG_MAP["cogs"])
            gp_rep, _, _, _, _, _ = pick_fact(cik, dd, 1, FLOW_TAG_MAP["gross_profit_reported"])
            ebit, _, _, _, _, _ = pick_fact(cik, dd, 1, FLOW_TAG_MAP["ebit"])
            ni, _, _, _, _, _ = pick_fact(cik, dd, 1, FLOW_TAG_MAP["net_income"])
            gp = gp_rep if gp_rep is not None else (rev - cogs if rev is not None and cogs is not None else None)
            q_rows.append({
                "cik": cik,
                "ticker": tk,
                "short_name": c["short_name"],
                "is_focal": bool(c["is_focal"]),
                "period_end_date": str(d_obj),
                "calendar_year": d_obj.year,
                "calendar_quarter": (d_obj.month - 1) // 3 + 1,
                "qtrs_source": 1,
                "is_derived_q4": False,
                "adsh": rev_adsh or "",
                "q4_9m_adsh": "",
                "revenue_m": round(rev / 1e6, 2) if rev is not None else None,
                "cogs_m": round(cogs / 1e6, 2) if cogs is not None else None,
                "gross_profit_m": round(gp / 1e6, 2) if gp is not None else None,
                "ebit_m": round(ebit / 1e6, 2) if ebit is not None else None,
                "net_income_m": round(ni / 1e6, 2) if ni is not None else None,
            })

        # Derive Q4 explicitly as FY (qtrs=4) - 9M YTD (qtrs=3) where 9M end is 75-110 days before FY end
        for cfy, fy_dd in sorted(annual_ddates_by_cik[cik].items()):
            if cfy < 2021:
                continue
            fy_dt = parse_yyyymmdd(fy_dd)
            if fy_dt is None:
                continue
            # Skip if standalone qtrs=1 already exists for this exact FY end date
            if fy_dd in q1_dates:
                continue
            best_9m = None
            for y_dd in ytd9_dates:
                y_dt = parse_yyyymmdd(y_dd)
                if y_dt is not None and 70 <= (fy_dt - y_dt).days <= 115:
                    best_9m = y_dd
            if best_9m is None:
                continue
            rev_fy, _, fy_adsh, _, _, _ = pick_fact(cik, fy_dd, 4, FLOW_TAG_MAP["revenue"])
            rev_9m, _, m9_adsh, _, _, _ = pick_fact(cik, best_9m, 3, FLOW_TAG_MAP["revenue"])
            cogs_fy, _, _, _, _, _ = pick_fact(cik, fy_dd, 4, FLOW_TAG_MAP["cogs"])
            cogs_9m, _, _, _, _, _ = pick_fact(cik, best_9m, 3, FLOW_TAG_MAP["cogs"])
            ebit_fy, _, _, _, _, _ = pick_fact(cik, fy_dd, 4, FLOW_TAG_MAP["ebit"])
            ebit_9m, _, _, _, _, _ = pick_fact(cik, best_9m, 3, FLOW_TAG_MAP["ebit"])
            ni_fy, _, _, _, _, _ = pick_fact(cik, fy_dd, 4, FLOW_TAG_MAP["net_income"])
            ni_9m, _, _, _, _, _ = pick_fact(cik, best_9m, 3, FLOW_TAG_MAP["net_income"])
            if rev_fy is None or rev_9m is None:
                continue
            rev_q4 = rev_fy - rev_9m
            cogs_q4 = (cogs_fy - cogs_9m) if (cogs_fy is not None and cogs_9m is not None) else None
            gp_q4 = (rev_q4 - cogs_q4) if cogs_q4 is not None else None
            ebit_q4 = (ebit_fy - ebit_9m) if (ebit_fy is not None and ebit_9m is not None) else None
            ni_q4 = (ni_fy - ni_9m) if (ni_fy is not None and ni_9m is not None) else None
            q_rows.append({
                "cik": cik,
                "ticker": tk,
                "short_name": c["short_name"],
                "is_focal": bool(c["is_focal"]),
                "period_end_date": str(fy_dt),
                "calendar_year": fy_dt.year,
                "calendar_quarter": (fy_dt.month - 1) // 3 + 1,
                "qtrs_source": 4,  # derived from qtrs=4 minus qtrs=3
                "is_derived_q4": True,
                "adsh": fy_adsh or "",
                "q4_9m_adsh": m9_adsh or "",
                "revenue_m": round(rev_q4 / 1e6, 2),
                "cogs_m": round(cogs_q4 / 1e6, 2) if cogs_q4 is not None else None,
                "gross_profit_m": round(gp_q4 / 1e6, 2) if gp_q4 is not None else None,
                "ebit_m": round(ebit_q4 / 1e6, 2) if ebit_q4 is not None else None,
                "net_income_m": round(ni_q4 / 1e6, 2) if ni_q4 is not None else None,
            })

    df_qtr = pd.DataFrame(q_rows).sort_values(["ticker", "period_end_date"]).reset_index(drop=True)
    df_qtr["gross_margin_pct"] = (df_qtr["gross_profit_m"] / df_qtr["revenue_m"] * 100.0).round(4)
    df_qtr["ebit_margin_pct"] = (df_qtr["ebit_m"] / df_qtr["revenue_m"] * 100.0).round(4)

    # ------------------------------------------------------------------
    # [4/5] Build Audit Tables & Dimensions
    # ------------------------------------------------------------------
    print("[4/5] Building dimension tables and SEC XBRL governance audit tables...")
    df_custom = pd.DataFrame(custom_filing_rows).sort_values(["ticker", "period_end_date"]).reset_index(drop=True)
    df_amend = pd.DataFrame(amendment_rows).drop_duplicates(subset=["adsh"]).sort_values(["in_25_cohort", "filed_date"], ascending=[False, False]).reset_index(drop=True)
    df_core_audit = pd.DataFrame(core_line_audit_rows)

    # Summarize 8 core lines coverage for chart & report
    core_summary_rows = []
    for lkey, llabel, ptag, _ in CORE_8_LINES:
        sub = df_core_audit[df_core_audit["line_key"] == lkey]
        n = len(sub)
        n_prim = int((sub["tag_status"] == "PRIMARY_STANDARD_TAG").sum())
        n_alt = int((sub["tag_status"] == "ALT_STANDARD_TAG").sum())
        n_cust = int((sub["tag_status"] == "CUSTOM_EXTENSION_TAG").sum())
        n_der = int((sub["tag_status"] == "OMITTED_DERIVED_FALLBACK").sum())
        n_miss = int((sub["tag_status"] == "MISSING").sum())
        core_summary_rows.append({
            "line_key": lkey,
            "line_label": llabel,
            "primary_us_gaap_tag": ptag,
            "company_years_n": n,
            "primary_std_n": n_prim,
            "alt_std_n": n_alt,
            "custom_ext_n": n_cust,
            "derived_fallback_n": n_der,
            "missing_n": n_miss,
            "primary_std_pct": round(n_prim / max(n, 1) * 100.0, 2),
            "any_std_pct": round((n_prim + n_alt) / max(n, 1) * 100.0, 2),
            "custom_or_omitted_break_pct": round((n_cust + n_der + n_miss) / max(n, 1) * 100.0, 2),
        })
    df_core_summary = pd.DataFrame(core_summary_rows)

    # Company custom-tag summary joined onto dim_company
    cust_by_tk = (
        df_custom.groupby("ticker", as_index=False)[["custom_line_count", "total_line_count"]]
        .sum()
        .assign(cohort_custom_tag_rate_pct=lambda d: (d["custom_line_count"] / d["total_line_count"] * 100.0).round(2))
    )
    df_dim_company = pd.DataFrame([
        {
            "cik": int(c["cik"]),
            "ticker": c["ticker"],
            "short_name": c["short_name"],
            "sec_title": c["sec_title"],
            "subsector": c["subsector"],
            "sic": int(c["sic"]),
            "is_focal": bool(c["is_focal"]),
        }
        for c in cohort["companies"]
    ]).merge(cust_by_tk, on="ticker", how="left")

    # Marked Time/Fiscal Period dimension for Power BI (annual calendarized FY2020-FY2025)
    df_dim_period = pd.DataFrame([
        {
            "period_key": fy * 100 + 4,
            "calendarized_fy": fy,
            "fy_label": f"FY{fy}",
            "period_anchor_date": f"{fy}-12-31",
            "in_analysis_window": 2021 <= fy <= 2025,
        }
        for fy in range(2020, 2026)
    ])

    # Division-wide benchmark JSON summary (for charts, report & explorer)
    div_bench = {
        "sic_division": "Division G: Retail Trade (SIC 5200-5999)",
        "division_10k_custom_lines": div_custom_totals[0],
        "division_10k_total_lines": div_custom_totals[1],
        "division_10k_custom_rate_pct": round(div_custom_totals[0] / max(div_custom_totals[1], 1) * 100.0, 2),
        "cohort_25_custom_lines": int(df_custom["custom_line_count"].sum()),
        "cohort_25_total_lines": int(df_custom["total_line_count"].sum()),
        "cohort_25_custom_rate_pct": round(float(df_custom["custom_line_count"].sum() / max(df_custom["total_line_count"].sum(), 1) * 100.0), 2),
        "sec_dera_aug2026_sic_benchmark_low_pct": 7.89,
        "sec_dera_aug2026_sic_benchmark_high_pct": 22.77,
        "sec_dera_aug2026_filer_status_low_pct": 8.90,
        "sec_dera_aug2026_filer_status_high_pct": 18.19,
        "division_by_filer_status": {
            k: {
                "custom_lines": v[0],
                "total_lines": v[1],
                "custom_rate_pct": round(v[0] / max(v[1], 1) * 100.0, 2),
            }
            for k, v in sorted(div_custom_by_afs.items())
        },
        "division_amendments_total": int(len(df_amend)),
        "cohort_amendments_total": int(df_amend["in_25_cohort"].sum()),
        "derived_q4_rows": int(df_qtr["is_derived_q4"].sum()),
        "standalone_q1_q3_rows": int((~df_qtr["is_derived_q4"]).sum()),
    }
    (WH_DIR / "sec_audit_benchmarks.json").write_text(json.dumps(div_bench, indent=2) + "\n", encoding="utf-8")

    # ------------------------------------------------------------------
    # [5/5] Write DuckDB Warehouse + Parquet + UTF-8 CSVs (Power BI / Excel Ready)
    # ------------------------------------------------------------------
    print("[5/5] Persisting DuckDB warehouse + Parquet + CSV star-schema tables...")
    if DB_PATH.exists():
        DB_PATH.unlink()
    con = duckdb.connect(str(DB_PATH))

    tables_to_save = {
        "dim_company": df_dim_company,
        "dim_fiscal_period": df_dim_period,
        "fact_financials_annual": df_ann_out,
        "fact_financials_quarterly": df_qtr,
        "audit_xbrl_custom_tags": df_custom,
        "audit_core_line_tag_coverage": df_core_summary,
        "audit_amendments_quarantine": df_amend,
    }
    for tname, df_t in tables_to_save.items():
        con.register("_tmp_df", df_t)
        con.execute(f"CREATE TABLE {tname} AS SELECT * FROM _tmp_df;")
        con.unregister("_tmp_df")
        df_t.to_parquet(WH_DIR / f"{tname}.parquet", index=False)
        df_t.to_csv(WH_DIR / f"{tname}.csv", index=False, encoding="utf-8")
        print(f"  [SAVED] {tname:30s} | {len(df_t):5,} rows x {len(df_t.columns):2d} cols")
    con.close()

    # Executive sanity checks on 5 Focal Peers (FY2025)
    print("\n=== FOCAL 5-PEER SANITY TIE-OUT (CALENDARIZED FY2025, $M) ===")
    f25 = df_ann_out[(df_ann_out["is_focal"]) & (df_ann_out["calendarized_fy"] == 2025)]
    print(
        f25[[
            "ticker", "period_end_date", "revenue_m", "gross_margin_pct", "ebitda_margin_pct",
            "ebitda_margin_yoy_bps", "bridge_check_bps", "fcf_m", "fcf_conversion_pct",
            "dso_days", "dio_days", "dpo_days", "ccc_days"
        ]].to_string(index=False)
    )
    print("\n=== 8 CORE FINANCIAL LINE STANDARDIZATION AUDIT (25 PEERS x 5 FYS = 125 COMPANY-YEARS) ===")
    print(
        df_core_summary[[
            "line_label", "primary_std_pct", "any_std_pct", "custom_ext_n", "derived_fallback_n", "missing_n"
        ]].to_string(index=False)
    )
    print(f"\n=== SEC DERA BENCHMARK CHECK ===")
    print(f"  Retail Trade Division (SIC 5200-5999) 10-K Custom Rate: {div_bench['division_10k_custom_rate_pct']:.2f}% (SEC DERA Aug 2026: 7.89%-22.77%)")
    print(f"  25-Company Mega-Cap Retail Cohort 10-K Custom Rate:     {div_bench['cohort_25_custom_rate_pct']:.2f}%")
    print(f"  Quarantined Amendments / Superseded Filings Logged:     {div_bench['division_amendments_total']} division ({div_bench['cohort_amendments_total']} in 25-peer cohort)")
    print(f"  Quarterly Panel: {div_bench['standalone_q1_q3_rows']} standalone qtrs=1 + {div_bench['derived_q4_rows']} derived Q4 (FY - 9M)")
    print(f"\nDONE in {time.time()-t0:.1f}s -> {DB_PATH}")


if __name__ == "__main__":
    main()
