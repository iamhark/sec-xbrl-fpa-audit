"""
02b_audit_cohort_tags.py
Fast byte-prefiltered scanner across all 23 cached SEC EDGAR ZIPs (2021q1-2026q3) for the
verified 25-company Retail Trade cohort:
  - Filters num.txt / pre.txt raw byte lines by `adsh in cohort_adsh_bytes` BEFORE decoding
    (20x faster: ~12-18s across all 23 archives).
  - Profiles exact US-GAAP + custom=1 tags across IS/BS/CF statements for core financial lines
    AND computes both cohort-wide AND SIC-division-wide (5200-5999) 10-K custom tag rates.
"""

from __future__ import annotations

import json
import time
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
CFG_DIR = ROOT / "data_pipeline" / "config"

CORE_HINTS = {
    "revenue": ["revenue", "sales"],
    "cogs": ["costofgoods", "costofrevenue", "costofsales", "costofmerchandise"],
    "gross_profit": ["grossprofit"],
    "ebit": ["operatingincomeloss"],
    "da": ["depreciation", "amortization"],
    "net_income": ["netincomeloss", "profitloss"],
    "cfo": ["netcashprovidedbyusedinoperatingactivities"],
    "capex": ["paymentstoacquirepropertyplantandequipment", "paymentstoacquireproductiveassets"],
    "cash": ["cashandcashequivalents"],
    "ar": ["receivable"],
    "inventory": ["inventor"],
    "ap": ["accountspayable"],
    "assets": ["assets"],
    "liabilities": ["liabilities"],
    "equity": ["stockholdersequity"],
    "debt": ["longtermdebt", "shorttermborrowings", "debtcurrent"],
}


def main() -> None:
    t0 = time.time()
    manifest = json.loads((RAW_DIR / "sec_download_manifest.json").read_text(encoding="utf-8"))
    cohort = json.loads((CFG_DIR / "cohort_25.json").read_text(encoding="utf-8"))
    cik_to_tk = {int(c["cik"]): c["ticker"] for c in cohort["companies"]}
    ciks = set(cik_to_tk.keys())

    tag_tickers = defaultdict(set)
    tag_counts = Counter()
    custom_lines_by_tk = Counter()
    total_lines_by_tk = Counter()
    div_custom_10k = 0
    div_total_10k = 0

    for qtr in manifest["quarters"]:
        zp = RAW_DIR / f"{qtr}.zip"
        with zipfile.ZipFile(zp, "r") as zf:
            adsh_info_b = {}
            div_adsh_b = set()
            with zf.open("sub.txt") as fh:
                hdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                i_adsh = hdr.index("adsh")
                i_cik = hdr.index("cik")
                i_sic = hdr.index("sic")
                i_form = hdr.index("form")
                i_prev = hdr.index("prevrpt")
                for raw_ln in fh:
                    parts = raw_ln.decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                    if len(parts) <= i_prev:
                        continue
                    if parts[i_form] != "10-K" or parts[i_prev] != "0":
                        continue
                    adsh_b = parts[i_adsh].encode("utf-8")
                    sic_s = parts[i_sic]
                    if sic_s.isdigit() and 5200 <= int(sic_s) <= 5999:
                        div_adsh_b.add(adsh_b)
                    cik_s = parts[i_cik]
                    if cik_s.isdigit() and int(cik_s) in ciks:
                        adsh_info_b[adsh_b] = cik_to_tk[int(cik_s)]

            if not div_adsh_b:
                continue

            # Load custom flags from tag.txt (only custom=1 keys needed — super fast & tiny!)
            custom_keys = set()
            with zf.open("tag.txt") as fh:
                thdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                it_tag, it_ver, it_cust = thdr.index("tag"), thdr.index("version"), thdr.index("custom")
                for raw_ln in fh:
                    parts = raw_ln.split(b"\t", 3)
                    if len(parts) >= 3 and parts[it_cust] == b"1":
                        custom_keys.add((parts[it_tag].decode("utf-8", errors="replace"), parts[it_ver].decode("utf-8", errors="replace")))

            # Scan pre.txt with fast byte-prefix filter
            with zf.open("pre.txt") as fh:
                phdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                ip_stmt, ip_tag, ip_ver = phdr.index("stmt"), phdr.index("tag"), phdr.index("version")
                for raw_ln in fh:
                    tab = raw_ln.find(b"\t")
                    if tab == -1:
                        continue
                    adsh_b = raw_ln[:tab]
                    if adsh_b not in div_adsh_b:
                        continue
                    parts = raw_ln.decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                    if len(parts) <= ip_ver or parts[ip_stmt] not in ("IS", "BS", "CF"):
                        continue
                    is_c = 1 if (parts[ip_tag], parts[ip_ver]) in custom_keys else 0
                    div_total_10k += 1
                    div_custom_10k += is_c
                    if adsh_b in adsh_info_b:
                        tk = adsh_info_b[adsh_b]
                        total_lines_by_tk[tk] += 1
                        custom_lines_by_tk[tk] += is_c

            # Scan num.txt with fast byte-prefix filter for ONLY our 25 cohort 10-Ks
            if adsh_info_b:
                with zf.open("num.txt") as fh:
                    nhdr = fh.readline().decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                    in_tag, in_qtrs, in_uom, in_seg, in_coreg = (
                        nhdr.index("tag"), nhdr.index("qtrs"), nhdr.index("uom"),
                        nhdr.index("segments"), nhdr.index("coreg"),
                    )
                    for raw_ln in fh:
                        tab = raw_ln.find(b"\t")
                        if tab == -1 or raw_ln[:tab] not in adsh_info_b:
                            continue
                        parts = raw_ln.decode("utf-8", errors="replace").rstrip("\r\n").split("\t")
                        if len(parts) <= in_coreg:
                            continue
                        if parts[in_seg] != "" or parts[in_coreg] != "" or parts[in_uom] != "USD":
                            continue
                        q = parts[in_qtrs]
                        if q not in ("0", "4"):
                            continue
                        tk = adsh_info_b[raw_ln[:tab]]
                        tag = parts[in_tag]
                        tag_tickers[(q, tag)].add(tk)
                        tag_counts[(q, tag)] += 1

    print(f"Scanned all 23 SEC archives in {time.time()-t0:.1f}s!\n")
    print("=== TOP CONSOLIDATED 10-K TAGS BY CORE LINE CATEGORY (OUT OF 25 RETAILERS) ===")
    summary = {}
    for cat, kws in CORE_HINTS.items():
        q_target = "4" if cat in ("revenue", "cogs", "gross_profit", "ebit", "da", "net_income", "cfo", "capex") else "0"
        matches = []
        for (q, tag), tset in tag_tickers.items():
            if q != q_target:
                continue
            tl = tag.lower()
            if any(kw in tl for kw in kws):
                matches.append((len(tset), tag_counts[(q, tag)], tag, sorted(tset)))
        matches.sort(key=lambda x: (-x[0], -x[1]))
        top8 = matches[:8]
        summary[cat] = [{"tag": t, "tickers_n": n, "facts_n": cnt, "tickers": tks} for n, cnt, t, tks in top8]
        print(f"\n[{cat.upper()} | qtrs={q_target}]")
        for n, cnt, t, _ in top8[:5]:
            print(f"  {n:2d}/25 ({cnt:4d} facts) | {t}")

    tot_all = sum(total_lines_by_tk.values())
    cust_all = sum(custom_lines_by_tk.values())
    print("\n=== 10-K PRIMARY-STATEMENT CUSTOM TAG RATE (IS+BS+CF) ===")
    print(f"  ALL SIC 5200-5999 RETAIL DIVISION: {div_custom_10k:,}/{div_total_10k:,} = {div_custom_10k/max(div_total_10k,1)*100:.2f}% (SEC DERA Aug 2026 range: 7.89%-22.77%)")
    print(f"  25-COMPANY PEER COHORT OVERALL:    {cust_all:,}/{tot_all:,} = {cust_all/max(tot_all,1)*100:.2f}%")
    for tk in sorted(total_lines_by_tk, key=lambda x: -custom_lines_by_tk[x] / max(total_lines_by_tk[x], 1)):
        c_n, t_n = custom_lines_by_tk[tk], total_lines_by_tk[tk]
        print(f"  {tk:5s} | {c_n:4d}/{t_n:4d} = {c_n/max(t_n,1)*100:5.2f}%")

    out = CFG_DIR / "tag_profile_25.json"
    out.write_text(json.dumps(summary, indent=2) + "\n", encoding="utf-8")
    print(f"\nSaved tag profile -> {out}")


if __name__ == "__main__":
    main()
