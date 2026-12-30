# SEC XBRL Corporate FP&A & Margin Variance Audit

[![Verify SEC XBRL FP&A Audit](https://github.com/iamhark/sec-xbrl-fpa-audit/actions/workflows/verify.yml/badge.svg)](https://github.com/iamhark/sec-xbrl-fpa-audit/actions/workflows/verify.yml)

**Live Interactive Audit:** [harkirat-analytics.pages.dev/sec-xbrl-fpa/](https://harkirat-analytics.pages.dev/sec-xbrl-fpa/)  
**3-Minute Executive Writeup:** [harkirat-analytics.pages.dev/sec-xbrl-fpa/writeup/](https://harkirat-analytics.pages.dev/sec-xbrl-fpa/writeup/)  
**Downloadable Excel Model (1,754 Formulas, 0 Errors):** [GitHub Release `v1.0.0`](https://github.com/iamhark/sec-xbrl-fpa-audit/releases/tag/v1.0.0)

---

## Decision Question

> Can standardized **SEC EDGAR XBRL** financial-statement feeds automate multi-company operating-margin bridges and working-capital variance analysis across **US Consumer Merchandising (`SIC 5200–5999`)**, or do custom extension tags (`TAG.custom = 1`), `qtrs` duration traps, and filing amendments (`SUB.prevrpt = 1`) break automated comparability?

---

## Headline Empirical Findings

* **Direct SEC DERA August 2026 Benchmark Validation:** Across all **`139,424`** primary face statement lines in **`1,506`** Retail Trade / Consumer Merchandising (`SIC 5200–5999`) Form 10-K filings (`23` quarterly archives, `2021Q1`–`2026Q3`), the observed `TAG.custom = 1` rate is **`8.16%`**—landing squarely inside SEC DERA's Aug 2026 SIC-division benchmark (`7.89%–22.77%`). Inside the 25-company mega-cap cohort (`4.60%` overall), governance varies **18×** within the same subsector (`HD 0.57%` vs. `LOW 10.34%`; cohort range: `TGT 0.00%` to `KR 13.41%`).
* **48.0% `GrossProfit` Face-Tag Omission (`60 / 125` Company-Years):** Ten major merchandisers—including `WMT`, `TGT`, `COST`, and `AMZN`—omit an explicit `GrossProfit` face tag, causing naive XBRL parsers to silently drop 40% of the cohort unless derived explicitly as `Revenue − COGS`.
* **5-Year Margin & Inventory Glut Cycle (`$2.07T → $2.57T` Revenue) + Ex-AMZN Pure-Play Mix Check:**
  * Across all 25 peers (`125 / 125` Revenue company-years), the 2022 inventory shock compressed weighted EBITDA margin by **`-129 bps`** (`9.75% → 8.46%`) while spiking mean Cash Conversion Cycle by **`+8.5 days`** (`19.3d → 27.8d`), followed by a **`+304 bps`** headline recovery to **`11.50%`** by FY2025.
  * **Ex-AMZN Mix Decomposition (24 Pure-Play Merchandisers):** Because `AMZN` alone accounts for `27.91%` of FY2025 cohort revenue (`$716.9B`) and `49.35%` of FY2025 EBITDA (`$145.7B`, `20.33%` margin reflecting AWS + Ads), `AMZN` drives **`91.5%`** of the headline `+304 bps` FY22→FY25 margin recovery and `100%` of the cohort FCF/EBITDA drop (`$131.8B` FY25 CapEx). Excluding `AMZN`, the 24 pure-play merchandisers moved from `8.90%` (FY21) → `7.82%` (FY22) → **`8.08%` (FY25)** (`+26 bps` FY22→FY25, still `-82 bps` below FY21), while ex-AMZN FCF/EBITDA edged up (`47.3%` FY24 → `47.7%` FY25).
  * On working capital, `DLTR`'s FY22 Family Dollar discontinued-ops recast (`+70.8d` CCC) accounts for **`33.3%`** of the cohort's `+8.5d` FY22 CCC jump.
* **Exact 0.00% SQL-to-DAX Tie-Out & Zero-Error FP&A Model:** Every annual cohort KPI (`Revenue`, `Gross Margin %`, `EBITDA`, `EBITDA Margin %`, `FCF`, `FCF Conversion %`, `Avg CCC`, `Custom Tag Rate %`) ties out to **`0.00%` variance** between DuckDB SQL and Power BI DAX (`powerbi/dax_export_tieout.csv`), verified automatically in GitHub Actions CI.

### Focal 5-Peer FY2025 Scorecard (`$1.30T` Combined Revenue)

| Ticker | FY25 Rev ($M) | Gross Mgn % | EBITDA Mgn % | GM Δ (bps) | OpEx Lev (bps) | D&A Δ (bps) | Net YoY Δ (bps) | FCF ($M) | FCF / EBITDA | CCC (Days) |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| **WMT** | $713,163 | 24.93% | 6.17% | +7.6 | -20.3 | +8.7 | **-4.1** | $14,923 | 33.9% | 3.2d |
| **COST** | $275,235 | 12.84% | 4.65% | +23.0 | -10.7 | +0.2 | **+12.6** | $7,837 | 61.2% | 2.1d |
| **HD** | $164,683 | 33.32% | 14.82% | -10.3 | -70.6 | +4.2 | **-76.7** | $12,646 | 51.8% | 54.6d |
| **TGT** | $104,780 | 27.93% | 7.87% | -27.8 | -6.2 | +19.4 | **-14.6** | $2,835 | 34.4% | -1.5d |
| **BBY** | $41,691 | 22.48% | 5.32% | -11.7 | +41.0 | -9.2 | **+20.1** | $1,258 | 56.7% | 12.5d |

---

## Honest Caveats & Structural Accounting Limits

1. **Primary Face Statements Only:** Post-December 2024 compact SEC EDGAR Financial Statement Data Sets cover primary face statements (`segments == '' AND coreg == ''`) and exclude footnote segment breakdowns, non-GAAP EBITDA add-backs (e.g., stock-based compensation), and Form 8-K operating KPIs (same-store comp sales).
2. **Compact-Feed Nulls (`ROST`):** The 25-peer panel achieves `125 / 125` Revenue company-years and `123 / 125` EBIT/EBITDA company-years (`ROST` FY20–21 EBIT/EBITDA face tags are absent in compact SEC feeds and preserved explicitly as `NULL`, never imputed).
3. **Derived Standalone Q4:** Deriving standalone Q4 as `FY (qtrs=4) − 9M YTD (qtrs=3)` (`106` derived rows alongside `444` standalone `qtrs=1` rows) transparently absorbs immaterial prior-quarter revisions booked into annual 10-K totals.
4. **52/53-Week Calendarization:** Jan/Feb fiscal year-ends (e.g., `2026-01-31` for `WMT`, `TGT`, `HD`, `BBY`) are calendarized to `FY2025` so all 25 peers align on the same holiday selling season.
5. **Zero-AR Cash Merchandisers:** Seven cash-and-card-settled retailers (`TGT`, `DG`, `DLTR`, `FIVE`, `GAP`, `KSS`, `TSCO`) report no standalone trade Accounts Receivable line on the Balance Sheet (`DSO = 0.0d`, flagged via `has_standalone_ar = FALSE`).

---

## Repository Structure

```text
sec-xbrl-fpa-audit/
├── .github/workflows/verify.yml        # GitHub Actions CI: PBIP check + 0.00% SQL-to-DAX tie-out + pytest
├── data/
│   ├── raw/sec_download_manifest.json  # SHA-256 manifest for all 23 SEC EDGAR ZIPs (2021Q1–2026Q3, 2.36 GB)
│   └── warehouse/                      # Lightweight (~400 KB) star-schema CSV + Parquet tables & golden tie-out
├── data_pipeline/
│   ├── config/                         # Locked 25-peer cohort (cohort_25.json) & tag profile (tag_profile_25.json)
│   ├── 01_fetch_sec_xbrl.py            # Throttled SEC EDGAR fetcher with SHA-256 & ZIP validation
│   ├── 02_discover_cohort_and_schema.py
│   ├── 02b_audit_cohort_tags.py
│   ├── 03_build_sec_warehouse.py       # Four accounting gates -> DuckDB + Parquet/CSV star schema
│   ├── 04_sql_to_dax_tieout.py         # Asserts 0.00% SQL-to-DAX variance (DuckDB or Parquet fallback)
│   ├── 05_build_excel_fpa_model.py     # Dynamic 7-tab corporate FP&A Excel model generator
│   ├── 06_generate_pbip.py             # TMDL v4.2 + PBIR v4.0 Power BI Project generator
│   ├── 07_generate_static_proof.py     # Publication figures + interactive Apache ECharts explorer
│   └── validate_pbip.py                # Zero-broken-reference PBIR/TMDL validator
├── docs/                               # Interactive ECharts HTML proof, sanitized JSON & 3 high-DPI figures
├── powerbi/
│   ├── SEC_FPA_Margin_Audit.pbip       # Git-native Power BI Project (TMDL + PBIR, 6 tables, 29 visuals, 3 pages)
│   └── dax_export_tieout.csv           # Verified Power BI Desktop export (0.00% variance vs DuckDB SQL)
├── reports/
│   └── sec_xbrl_fpa_audit_report.md    # Full executive audit report
└── tests/
    └── test_sec_fpa_pipeline.py        # Automated regression suite
```

### Release `v1.0.0` Binary Deliverables (Kept Out of Git History)

| File | Size | SHA-256 | Notes |
| :--- | ---: | :--- | :--- |
| `sec-xbrl-fpa-model.xlsx` | `102,104` B | `257B1D177F86F8D87528C58DC9F2EDCC6566941E8ECA4A9F72452E7387051903` | 7-tab dynamic FP&A workbook (`1,754` live formulas, `0` formula errors, Ex-AMZN mix check, `5/5` Balance Sheet `A = L + E` checks, live `Base / Upside / Downside` scenario switch) |
| `SHA256SUMS.txt` | — | — | Verification checksum file |

---

## Reproduction Steps

### 1. Fast Verification (Lightweight Committed Warehouse Fixtures — `< 15s`)

```bash
python -m venv .venv
source .venv/bin/activate        # Windows PowerShell: .\.venv\Scripts\Activate.ps1
pip install -r requirements.txt

python data_pipeline/validate_pbip.py
python data_pipeline/04_sql_to_dax_tieout.py
pytest -v
```

### 2. Full End-to-End SEC EDGAR Replay (`23` Archives, `2.36 GB`)

SEC EDGAR enforces a fair-access `User-Agent` header (`Name email@domain.com`). Set `SEC_USER_AGENT` before fetching:

```bash
export SEC_USER_AGENT="YourName your.email@domain.com"   # PowerShell: $env:SEC_USER_AGENT="YourName your.email@domain.com"
python data_pipeline/01_fetch_sec_xbrl.py
python data_pipeline/02_discover_cohort_and_schema.py
python data_pipeline/02b_audit_cohort_tags.py
python data_pipeline/03_build_sec_warehouse.py
python data_pipeline/04_sql_to_dax_tieout.py
python data_pipeline/05_build_excel_fpa_model.py
python data_pipeline/07_generate_static_proof.py
pytest -v
```

### 3. Opening the Power BI Project (`.pbip`)

1. Open `powerbi/SEC_FPA_Margin_Audit.pbip` in **Power BI Desktop** (with *Power BI Project* preview enabled).
2. Go to **Home → Transform data → Edit parameters** and set `SEC_WarehouseFolder` to your local clone's `data/warehouse` absolute path (forward slashes, e.g., `C:/repos/sec-xbrl-fpa-audit/data/warehouse`), then click **Refresh**.
3. On **Page 3 (`3. XBRL Audit & SQL-DAX Tie-Out`)**, export the tie-out table to `powerbi/dax_export_tieout.csv` and re-run `python data_pipeline/04_sql_to_dax_tieout.py` to confirm **`0.00%` SQL-to-DAX variance**.
