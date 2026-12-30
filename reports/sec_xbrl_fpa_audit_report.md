# SEC XBRL Corporate FP&A & Margin Variance Audit — Executive Report

**Decision Question:** Can standardized SEC EDGAR XBRL financial-statement feeds automate multi-company operating-margin bridges and working-capital variance analysis across US Retail Trade, or do custom extension tags (`TAG.custom = 1`), `qtrs` duration traps, and filing amendments (`SUB.prevrpt = 1`) break automated comparability?

## 1. Dataset Lineage & Four Automated SEC Accounting Gates
- **Source Data:** `23` official quarterly SEC EDGAR Financial Statement Data Set ZIP archives (`2021Q1`–`2026Q3`, `2.36 GB`, SHA-256 logged in `data/raw/sec_download_manifest.json`).
- **Peer Cohort:** `25` public US Retail Trade companies strictly inside **SIC Division G (`5200–5999`)**, including **5 focal peers (`WMT`, `TGT`, `COST`, `HD`, `BBY`)** spanning `$2.07T` (FY2021) to **`$2.57T`** (FY2025) combined annual revenue (`125 / 125` complete FY2021–FY2025 company-years).
- **Four Enforced Gates:**
  1. **Consolidated Face Filter:** Strictly filtered `segments == '' AND coreg == '' AND uom == 'USD'` across all post-Dec 2024 SEC schemas.
  2. **Amendment Quarantine (`SUB.prevrpt = 1`):** Quarantined superseded filings and logged **`195`** Retail Trade amendments (`10-K/A`, `10-Q/A`, `prevrpt=1`), including **`2`** inside our 25-company cohort (`AAP` Advance Auto Parts).
  3. **Duration Isolation & Explicit Q4 Derivation:** Isolated `qtrs=0` (Balance Sheet), `qtrs=1` (`444` standalone quarterly rows), `qtrs=3` (9M YTD), and `qtrs=4` (FY), deriving **`106` standalone Q4 rows** explicitly as `FY − 9M YTD`.
  4. **Custom Extension Tag Audit (`TAG.custom = 1`):** Measured **`8.16%`** across all `139,424` SIC `5200–5999` 10-K primary statement lines (directly inside SEC DERA's Aug 2026 `7.89%–22.77%` benchmark) and **`4.60%`** across our 25-company mega-cap cohort.

## 2. Headline Empirical Findings
### A. Standard-Tag Fragmentation & Omission Breaks Naive XBRL Queries
| Core Financial Line | Primary US-GAAP Tag | Primary Std % | Any Std % | Custom Ext. | Derived Fallback |
| :--- | :--- | ---: | ---: | ---: | ---: |
| **Revenue** | `RevenueFromContractWithCustomerExcludingAssessedTax` | 56.0% | 100.0% | 0 | 0 |
| **Cost of Revenue (COGS)** | `CostOfGoodsAndServicesSold` | 76.0% | 98.4% | 2 | 0 |
| **Gross Profit (Face Tag)** | `GrossProfit` | 52.0% | 52.0% | 0 | 60 |
| **Operating Income (EBIT)** | `OperatingIncomeLoss` | 91.2% | 91.2% | 0 | 10 |
| **Depreciation & Amortization** | `DepreciationDepletionAndAmortization` | 80.0% | 100.0% | 0 | 0 |
| **Net Income** | `NetIncomeLoss` | 96.8% | 98.4% | 0 | 0 |
| **Operating Cash Flow (CFO)** | `NetCashProvidedByUsedInOperatingActivities` | 98.4% | 100.0% | 0 | 0 |
| **Capital Expenditures (CapEx)** | `PaymentsToAcquirePropertyPlantAndEquipment` | 76.0% | 100.0% | 0 | 0 |

- **48.0% Gross Profit Omission (`60 / 125` peer-years):** Ten major retailers—including `WMT`, `TGT`, `COST`, and `AMZN`—omit an explicit `GrossProfit` face tag; naive tag extraction loses 40% of the cohort unless derived cleanly as `Revenue − COGS`.
- **18× Intra-Subsector Custom-Tag Dispersion:** Within Home Improvement (`SIC 5211`), Home Depot (`HD`) uses just `0.57%` custom face tags while Lowe's (`LOW`) uses `10.34%` (cohort extremes: `TGT 0.00%` vs. `KR 13.41%`).

### B. Focal 5-Peer FY2025 Margin Variance Bridge & Average-Balance CCC
| Ticker | FY25 Rev ($M) | Gross Mgn % | EBITDA Mgn % | GM Δ (bps) | OpEx Lev (bps) | D&A Δ (bps) | Net YoY Δ (bps) | FCF ($M) | FCF/EBITDA | CCC (Days) |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| **WMT** | $713,163 | 24.93% | 6.17% | +7.6 | -20.3 | +8.7 | **-4.1** | $14,923 | 33.9% | 3.2d |
| **COST** | $275,235 | 12.84% | 4.65% | +23.0 | -10.7 | +0.2 | **+12.6** | $7,837 | 61.2% | 2.1d |
| **HD** | $164,683 | 33.32% | 14.82% | -10.3 | -70.6 | +4.2 | **-76.7** | $12,646 | 51.8% | 54.6d |
| **TGT** | $104,780 | 27.93% | 7.87% | -27.8 | -6.2 | +19.4 | **-14.6** | $2,835 | 34.4% | -1.5d |
| **BBY** | $41,691 | 22.48% | 5.32% | -11.7 | +41.0 | -9.2 | **+20.1** | $1,258 | 56.7% | 12.5d |

### C. 5-Year Retail Margin & Inventory Glut Cycle (25-Peer Rollup)
| Calendarized FY | Cohort Revenue ($M) | Wtd Gross Mgn % | Cohort EBITDA ($M) | Wtd EBITDA Mgn % | Cohort FCF ($M) | FCF / EBITDA % | Mean CCC (Days) |
| :---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| **FY2021** | $2,067,816 | 30.38% | $201,544 | 9.75% | $55,724 | 27.6% | 19.3d |
| **FY2022** | $2,192,159 | 29.92% | $185,382 | 8.46% | $31,336 | 16.9% | 27.8d |
| **FY2023** | $2,297,991 | 31.27% | $225,546 | 9.81% | $105,546 | 46.8% | 29.3d |
| **FY2024** | $2,412,881 | 32.31% | $267,381 | 11.08% | $101,957 | 38.1% | 27.4d |
| **FY2025** | $2,569,035 | 33.08% | $295,324 | 11.50% | $79,075 | 26.8% | 28.7d |

## 3. Structural Accounting Caveats
1. Post-December 2024 compact SEC EDGAR datasets cover **primary face financial statements only** (`segments == ''`), excluding footnote segment disclosures, non-GAAP EBITDA add-backs (such as stock-based compensation), and Form 8-K operating KPIs (same-store comp sales).
2. Deriving standalone Q4 as `FY (qtrs=4) − 9M YTD (qtrs=3)` transparently absorbs immaterial prior-quarter revisions reported inside annual 10-K totals.
3. Retail 52/53-week calendars ending in January/February (e.g., `2026-01-31` for `WMT`, `TGT`, `HD`, `BBY`) are calendarized to `FY2025` so all 25 peers align on identical macroeconomic holiday periods.
4. Seven cash-and-card-settled retailers (including `TGT`, `DG`, `DLTR`, `FIVE`, `GAP`, `KSS`, `TSCO`) report no standalone trade Accounts Receivable line on the Balance Sheet (`DSO = 0.0d`, flagged explicitly via `has_standalone_ar = FALSE`).
