"""
01_fetch_sec_xbrl.py
Build 3: SEC XBRL Corporate FP&A & Margin Variance Audit
--------------------------------------------------------
Downloads and locally caches all 23 quarterly SEC EDGAR Financial Statement Data Sets
(2021q1 through 2026q3) plus official SEC company_tickers.json with:
  - Real SEC fair-access User-Agent header
  - Strict request throttling (<= 5 req/s, well below SEC's 10 req/s ceiling)
  - Atomic .tmp -> .zip writes & ZIP central-directory verification (sub/num/tag/pre.txt)
  - Resume-safe local caching (reruns never re-hit sec.gov)
  - Full SHA-256 audit manifest at data/raw/sec_download_manifest.json
"""

from __future__ import annotations

import hashlib
import json
import os
import time
import zipfile
from datetime import datetime, timezone
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
MANIFEST_PATH = RAW_DIR / "sec_download_manifest.json"

# SEC EDGAR requires a descriptive User-Agent header: "Sample Company Name AdminContact@<sample company domain>.com"
# Set SEC_USER_AGENT in your environment before running (e.g., export SEC_USER_AGENT="YourName your.email@domain.com").
HEADERS = {
    "User-Agent": os.environ.get("SEC_USER_AGENT", "SEC-XBRL-FPA-Audit research@example.com"),
    "Accept-Encoding": "gzip, deflate",
    "Host": "www.sec.gov",
}
BASE_URL = "https://www.sec.gov/files/dera/data/financial-statement-data-sets/"
TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"

QUARTERS = [
    f"{yr}q{q}"
    for yr in range(2021, 2027)
    for q in range(1, 5)
    if not (yr == 2026 and q == 4)
]
REQUIRED_MEMBERS = {"sub.txt", "num.txt", "tag.txt", "pre.txt"}


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def is_valid_sec_zip(path: Path) -> bool:
    if not path.exists() or path.stat().st_size < 100_000:
        return False
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = {n.lower() for n in zf.namelist()}
            return REQUIRED_MEMBERS.issubset(names)
    except Exception:
        return False


def download_stream(session: requests.Session, url: str, dst: Path) -> int:
    tmp = dst.with_suffix(dst.suffix + ".tmp")
    with session.get(url, headers=HEADERS, stream=True, timeout=60) as resp:
        resp.raise_for_status()
        with tmp.open("wb") as f:
            for chunk in resp.iter_content(chunk_size=1 << 18):
                if chunk:
                    f.write(chunk)
    tmp.replace(dst)
    return dst.stat().st_size


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    t0 = time.time()
    session = requests.Session()
    records = {}

    # 1. Official SEC company_tickers.json
    tick_dst = RAW_DIR / "company_tickers.json"
    if not tick_dst.exists() or tick_dst.stat().st_size < 10_000:
        sz = download_stream(session, TICKERS_URL, tick_dst)
        print(f"[FETCHED] company_tickers.json ({sz/1e3:.1f} KB)")
        time.sleep(0.20)
    else:
        print(f"[CACHED ] company_tickers.json ({tick_dst.stat().st_size/1e3:.1f} KB)")
    records["company_tickers.json"] = {
        "url": TICKERS_URL,
        "bytes": tick_dst.stat().st_size,
        "sha256": sha256_file(tick_dst),
    }

    # 2. All 23 quarterly SEC Financial Statement Data Sets (2021q1 - 2026q3)
    total_bytes = 0
    for idx, qtr in enumerate(QUARTERS, 1):
        fname = f"{qtr}.zip"
        dst = RAW_DIR / fname
        url = f"{BASE_URL}{fname}"
        if is_valid_sec_zip(dst):
            sz = dst.stat().st_size
            status = "CACHED "
        else:
            sz = download_stream(session, url, dst)
            assert is_valid_sec_zip(dst), f"Downloaded {fname} failed ZIP member check!"
            status = "FETCHED"
            time.sleep(0.20)
        total_bytes += sz
        digest = sha256_file(dst)
        records[fname] = {
            "quarter": qtr,
            "url": url,
            "bytes": sz,
            "sha256": digest,
            "sha256_prefix16": digest[:16],
        }
        print(
            f"[{status}] ({idx:2d}/{len(QUARTERS)}) {fname:10s} | "
            f"{sz/1e6:6.2f} MB | SHA256={digest[:16]} | {time.time()-t0:5.1f}s"
        )

    manifest = {
        "source": "SEC EDGAR Financial Statement Data Sets (DERA)",
        "quarters": QUARTERS,
        "quarter_count": len(QUARTERS),
        "total_zip_bytes": total_bytes,
        "generated_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "files": records,
    }
    MANIFEST_PATH.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    print(
        f"\nDONE in {time.time()-t0:.1f}s | {len(QUARTERS)} SEC quarterly archives "
        f"({total_bytes/1e9:.2f} GB) verified -> {MANIFEST_PATH}"
    )


if __name__ == "__main__":
    main()
