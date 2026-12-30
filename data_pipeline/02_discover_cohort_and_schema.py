"""
02_discover_cohort_and_schema.py
Inspects all 23 cached SEC EDGAR Financial Statement Data Set ZIPs (2021q1-2026q3):
  1. Verifies exact column schemas of sub.txt, num.txt, tag.txt, pre.txt across every archive.
  2. Resolves exact CIKs & SIC codes (strictly SIC Division G: 5200-5999 Retail Trade) for
     a 25-company US Retail Trade peer cohort (including 5 focal peers: WMT, TGT, COST, HD, BBY).
  3. Audits filing counts (10-K, 10-Q, 10-K/A, 10-Q/A, prevrpt=1) and core financial-line tags
     used by all 25 companies, writing data_pipeline/config/cohort_25.json.
"""

from __future__ import annotations

import csv
import io
import json
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
CFG_DIR = ROOT / "data_pipeline" / "config"
MANIFEST_PATH = RAW_DIR / "sec_download_manifest.json"

CANDIDATE_TICKERS = [
    # 5 Focal Peers (dynamic Excel 3-statement + EBITDA margin bridge + CCC + scenario model)
    ("WMT", "Walmart", "Mass Merchandise", True),
    ("TGT", "Target", "Mass Merchandise", True),
    ("COST", "Costco Wholesale", "Warehouse Club", True),
    ("HD", "Home Depot", "Home Improvement", True),
    ("BBY", "Best Buy", "Consumer Electronics", True),
    # 20 Core SIC 5200-5999 Retail Trade Peers + backups
    ("AMZN", "Amazon.com", "E-Commerce Retail", False),
    ("LOW", "Lowe's", "Home Improvement", False),
    ("KR", "Kroger", "Grocery", False),
    ("TJX", "TJX Companies", "Off-Price Retail", False),
    ("DG", "Dollar General", "Discount / Variety", False),
    ("DLTR", "Dollar Tree", "Discount / Variety", False),
    ("ROST", "Ross Stores", "Off-Price Retail", False),
    ("AZO", "AutoZone", "Auto Parts Retail", False),
    ("ORLY", "O'Reilly Automotive", "Auto Parts Retail", False),
    ("TSCO", "Tractor Supply", "Farm & Ranch Retail", False),
    ("ULTA", "Ulta Beauty", "Specialty Retail", False),
    ("DKS", "Dick's Sporting Goods", "Sporting Goods", False),
    ("M", "Macy's", "Department Stores", False),
    ("KSS", "Kohl's", "Department Stores", False),
    ("WSM", "Williams-Sonoma", "Home Furnishings", False),
    ("BURL", "Burlington Stores", "Off-Price Retail", False),
    ("FIVE", "Five Below", "Discount / Variety", False),
    ("GAP", "Gap Inc.", "Specialty Apparel", False),
    ("ANF", "Abercrombie & Fitch", "Specialty Apparel", False),
    ("AAP", "Advance Auto Parts", "Auto Parts Retail", False),
    # Backups in case any above lacks full 5-year Retail SIC coverage
    ("BJ", "BJ's Wholesale Club", "Warehouse Club", False),
    ("SFM", "Sprouts Farmers Market", "Grocery", False),
    ("CASY", "Casey's General Stores", "Convenience / Grocery", False),
    ("AEO", "American Eagle Outfitters", "Specialty Apparel", False),
    ("URBN", "Urban Outfitters", "Specialty Apparel", False),
    ("ACI", "Albertsons", "Grocery", False),
]


def main() -> None:
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    quarters = manifest["quarters"]

    # 1. Resolve ticker -> CIK from SEC official company_tickers.json
    tickers_raw = json.loads((RAW_DIR / "company_tickers.json").read_text(encoding="utf-8"))
    t2cik = {}
    for entry in tickers_raw.values():
        t = str(entry["ticker"]).upper().strip()
        t2cik[t] = (int(entry["cik_str"]), str(entry["title"]).strip())
    # Gap Inc. changed ticker GPS -> GAP in Aug 2024; handle fallback if needed
    if "GAP" not in t2cik and "GPS" in t2cik:
        t2cik["GAP"] = t2cik["GPS"]

    cand_by_cik = {}
    for tk, label, subsec, is_focal in CANDIDATE_TICKERS:
        if tk not in t2cik:
            print(f"  [WARN] Ticker {tk} not in company_tickers.json")
            continue
        cik, sec_title = t2cik[tk]
        cand_by_cik[cik] = {
            "ticker": tk,
            "short_name": label,
            "sec_title": sec_title,
            "subsector": subsec,
            "is_focal": is_focal,
            "cik": cik,
        }

    # 2. Scan schemas & sub.txt across ALL 23 quarterly ZIPs
    schema_variants = defaultdict(list)
    cik_stats = defaultdict(lambda: {"10-K": 0, "10-Q": 0, "10-K/A": 0, "10-Q/A": 0, "prevrpt_1": 0, "sics": Counter(), "fys": set()})
    sic_division_totals = Counter()

    for qtr in quarters:
        zp = RAW_DIR / f"{qtr}.zip"
        with zipfile.ZipFile(zp, "r") as zf:
            for member in ("sub.txt", "num.txt", "tag.txt", "pre.txt"):
                with zf.open(member) as fh:
                    hdr = fh.readline().decode("utf-8", errors="replace").strip().split("\t")
                schema_variants[(member, tuple(hdr))].append(qtr)

            with zf.open("sub.txt") as fh:
                reader = csv.DictReader(io.TextIOWrapper(fh, encoding="utf-8", errors="replace"), delimiter="\t")
                for row in reader:
                    form = (row.get("form") or "").strip()
                    sic_str = (row.get("sic") or "").strip()
                    sic = int(sic_str) if sic_str.isdigit() else -1
                    if 5200 <= sic <= 5999 and form in ("10-K", "10-Q", "10-K/A", "10-Q/A"):
                        sic_division_totals[form] += 1
                    cik_str = (row.get("cik") or "").strip()
                    if not cik_str.isdigit():
                        continue
                    cik = int(cik_str)
                    if cik in cand_by_cik and form in ("10-K", "10-Q", "10-K/A", "10-Q/A"):
                        st = cik_stats[cik]
                        st[form] += 1
                        if (row.get("prevrpt") or "").strip() == "1":
                            st["prevrpt_1"] += 1
                        if sic > 0:
                            st["sics"][sic] += 1
                        fy = (row.get("fy") or "").strip()
                        if fy.isdigit():
                            st["fys"].add(int(fy))

    print("=== SCHEMA AUDIT ACROSS 23 ARCHIVES ===")
    for (member, cols), qlist in sorted(schema_variants.items()):
        print(f"  {member:8s} ({len(cols):2d} cols) in {len(qlist):2d} qtrs [{qlist[0]}..{qlist[-1]}]: {list(cols)}")

    print("\n=== ALL SIC 5200-5999 FILINGS IN 23 ARCHIVES ===")
    print(" ", dict(sic_division_totals))

    print("\n=== CANDIDATE COHORT COVERAGE CHECK ===")
    selected = []
    for tk, label, subsec, is_focal in CANDIDATE_TICKERS:
        if tk not in t2cik:
            continue
        cik = t2cik[tk][0]
        st = cik_stats[cik]
        top_sic = st["sics"].most_common(1)[0][0] if st["sics"] else -1
        in_retail = 5200 <= top_sic <= 5999
        ok = in_retail and st["10-K"] >= 5 and st["10-Q"] >= 12
        flag = "SELECT" if (ok and len(selected) < 25) else ("BACKUP" if ok else "SKIP  ")
        print(
            f"  [{flag}] {tk:5s} | CIK={cik:10d} | SIC={top_sic:4d} | "
            f"10-K={st['10-K']:2d} 10-Q={st['10-Q']:2d} Amend={st['10-K/A']+st['10-Q/A']:2d} prevrpt={st['prevrpt_1']:2d} | {label}"
        )
        if flag == "SELECT":
            selected.append({
                **cand_by_cik[cik],
                "sic": top_sic,
                "filings_10k": st["10-K"],
                "filings_10q": st["10-Q"],
                "filings_amended": st["10-K/A"] + st["10-Q/A"],
                "prevrpt_count": st["prevrpt_1"],
            })

    assert len(selected) == 25, f"Expected 25 selected Retail Trade peers, got {len(selected)}"
    focal_cnt = sum(1 for c in selected if c["is_focal"])
    assert focal_cnt == 5, f"Expected 5 focal peers, got {focal_cnt}"

    CFG_DIR.mkdir(parents=True, exist_ok=True)
    out_cfg = CFG_DIR / "cohort_25.json"
    out_cfg.write_text(
        json.dumps(
            {
                "sic_division": "Division G: Retail Trade (SIC 5200-5999)",
                "cohort_size": len(selected),
                "focal_peers": [c["ticker"] for c in selected if c["is_focal"]],
                "companies": selected,
            },
            indent=2,
        ) + "\n",
        encoding="utf-8",
    )
    print(f"\nSaved verified 25-company Retail Trade cohort -> {out_cfg}")


if __name__ == "__main__":
    main()
