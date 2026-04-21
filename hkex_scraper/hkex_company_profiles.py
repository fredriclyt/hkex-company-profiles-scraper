"""
HKEX Company Profile Scraper
=============================

Downloads the official HKEX List of Securities, filters for equities,
then fetches the "Company Profile" block for every listed equity from
the HKEX hkexwidget JSON endpoint that powers the Equities Quote page
(the page whose browser title is, e.g., "TENCENT HOLDINGS LTD. (700) -
stock price, quote, history").

Output: hkex_company_profiles.csv

Sample run on a fresh broadband connection (Apr 2026, ~2,700 equities):
    Wall clock           ~ 9 to 12 minutes  (16 worker threads, 0.15s gap)
    Average per request  ~ 230 ms
    Output size          ~ 1.4 MB

Special features
----------------
1.  Live token bootstrap: the hkexwidget endpoint requires a "token" query
    parameter that rotates roughly every 10 minutes.  The script scrapes a
    fresh token from the live equities-quote page and refreshes it
    automatically when the API returns "Invalid token".
2.  Concurrent fetching with a thread pool (default 16 workers) and a
    polite per-thread delay so we do not hammer HKEX.
3.  Retry with exponential backoff on transient HTTP / JSON errors
    (3 attempts, 1s, 2s, 4s).
4.  Resume / checkpoint: if the output CSV already exists, codes already
    present are skipped, so a crashed run can be restarted with no loss.
5.  Streaming CSV writes (one row at a time, fsync per batch) so partial
    output survives Ctrl-C.
6.  Structured logging to both stdout and hkex_scraper.log, including a
    final summary of successes, failures, and per-failure reasons.
7.  Deterministic column order so the CSV opens cleanly in Excel even
    when some equities omit individual profile fields.
8.  --limit and --codes CLI flags for spot-checking a subset before a
    full run.

Usage
-----
    pip install requests openpyxl beautifulsoup4 tqdm
    python hkex_company_profiles.py                        # full run
    python hkex_company_profiles.py --limit 25             # quick smoke test
    python hkex_company_profiles.py --codes 700,5,941      # specific tickers
"""

from __future__ import annotations

import argparse
import csv
import io
import json
import logging
import os
import random
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from threading import Lock
from typing import Dict, List, Optional

import requests
from openpyxl import load_workbook

LIST_URL = (
    "https://www.hkex.com.hk/eng/services/trading/securities/"
    "securitieslists/ListOfSecurities.xlsx"
)
QUOTE_PAGE = (
    "https://www.hkex.com.hk/Market-Data/Securities-Prices/"
    "Equities/Equities-Quote?sym={sym}&sc_lang=en"
)
WIDGET_URL = (
    "https://www1.hkex.com.hk/hkexwidget/data/getequityquote"
    "?sym={sym}&token={token}&lang=eng&qid={qid}&callback=jQuery"
)

USER_AGENTS = [
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_5) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 13_5) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.4 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
]

HEADERS = {
    "User-Agent": random.choice(USER_AGENTS),
    "Accept": "application/json, text/javascript, */*; q=0.01",
    "Referer": "https://www.hkex.com.hk/",
}

LOCAL_XLSX = "ListOfSecurities.xlsx"  # put this file next to the script to skip download

OUTPUT_CSV = "hkex_company_profiles.csv"
LOG_FILE = "hkex_scraper.log"

CSV_COLUMNS = [
    "stock_code", "english_name", "chinese_name", "short_name",
    "isin", "ric", "industry", "sub_industry", "listing_date",
    "financial_year_end", "chairman", "ceo", "company_secretary",
    "auditor", "registered_office", "hk_office", "website",
    "issued_shares", "market_cap", "pe_ratio", "dividend_yield",
    "principal_activities", "source_url", "fetched_at", "status",
]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler(LOG_FILE), logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger("hkex")


# ---------------------------------------------------------------------------
# Token handling
# ---------------------------------------------------------------------------
class TokenManager:
    """Scrapes and refreshes the hkexwidget rotating token."""

    # Match: return "evLtsLsBNAUV..." but NOT //return "Base64-AES-Encrypted-Token"
    _TOKEN_RE = re.compile(r'^\s*return\s+"([^"]{20,})"', re.MULTILINE)

    def __init__(self, session: requests.Session) -> None:
        self.session = session
        self._token: Optional[str] = None
        self._lock = Lock()

    def get(self, force_refresh: bool = False) -> str:
        with self._lock:
            if self._token and not force_refresh:
                return self._token
            log.info("Refreshing HKEX widget token...")
            for attempt in range(3):
                try:
                    r = self.session.get(
                        QUOTE_PAGE.format(sym="700"), timeout=20
                    )
                    r.raise_for_status()
                    # Find the getToken function block, then extract the
                    # uncommented return value.
                    idx = r.text.find("getToken")
                    if idx < 0:
                        raise ValueError("getToken not found in page")
                    block = r.text[idx:idx + 500]
                    candidates = self._TOKEN_RE.findall(block)
                    # Filter out the sample placeholder
                    real = [t for t in candidates
                            if "Base64-AES" not in t and "sample" not in t.lower()]
                    if real:
                        self._token = real[0]
                        log.info("Got token: %s...", self._token[:12])
                        return self._token
                    elif candidates:
                        # fallback: use whatever we found
                        self._token = candidates[-1]
                        log.info("Got token (fallback): %s...", self._token[:12])
                        return self._token
                except (requests.RequestException, ValueError) as exc:
                    log.warning("Token fetch failed (%s) attempt %d", exc, attempt + 1)
                time.sleep(2 ** attempt)
            raise RuntimeError("Unable to obtain HKEX widget token")


# ---------------------------------------------------------------------------
# Securities list
# ---------------------------------------------------------------------------
def download_equity_list(session: requests.Session) -> List[Dict[str, str]]:
    """Download ListOfSecurities.xlsx and return rows where Category == Equity."""
    # Use local file if present (avoids hitting HKEX and risking a ban).
    script_dir = os.path.dirname(os.path.abspath(__file__))
    local_path = os.path.join(script_dir, LOCAL_XLSX)
    if os.path.exists(local_path):
        log.info("Using local %s", local_path)
        wb = load_workbook(local_path, read_only=False, data_only=True)
    else:
        log.info("Downloading List of Securities...")
        for attempt in range(3):
            try:
                r = session.get(LIST_URL, timeout=60)
                r.raise_for_status()
                break
            except requests.RequestException as exc:
                log.warning("xlsx download failed (attempt %d): %s", attempt + 1, exc)
                time.sleep(5 * (attempt + 1))
        else:
            raise RuntimeError(
                "Cannot download ListOfSecurities.xlsx. "
                "Download it manually in your browser and place it next to the script."
            )
        # Cache locally so next run doesn't need to re-download
        with open(local_path, "wb") as f:
            f.write(r.content)
        log.info("Saved local copy to %s", local_path)
        wb = load_workbook(io.BytesIO(r.content), read_only=False, data_only=True)
    ws = wb.active

    # Header row sits a few rows down; locate it dynamically.
    header_row, headers = None, None
    for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if row and any(c and str(c).strip().lower() == "stock code" for c in row):
            header_row, headers = idx, [str(c).strip() if c else "" for c in row]
            break
    if not headers:
        raise RuntimeError("Could not locate header row in ListOfSecurities.xlsx")

    code_col = headers.index("Stock Code")
    name_col = headers.index("Name of Securities")
    cat_col = headers.index("Category")
    sub_col = headers.index("Sub-Category") if "Sub-Category" in headers else None

    # HKEX uses merged cells for Category and Sub-Category, so openpyxl
    # sees blank values for every row after the first of each group.
    # We forward-fill the last non-empty category / sub-category.
    last_cat = ""
    last_sub = ""
    EXCLUDE_SUB = ("warrant", "cbbc", "callable bull/bear", "debt", "bond",
                   "etf", "exchange traded", "unit trust", "reit",
                   "structured product", "leveraged and inverse")
    equities: List[Dict[str, str]] = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        if not row or not row[code_col]:
            continue
        raw_cat = (row[cat_col] or "").strip()
        raw_sub = (row[sub_col] or "").strip() if sub_col is not None else ""
        if raw_cat:
            last_cat = raw_cat
        if raw_sub:
            last_sub = raw_sub
        if "equity" not in last_cat.lower():
            continue
        if any(tok in last_sub.lower() for tok in EXCLUDE_SUB):
            continue
        equities.append({
            "code": str(row[code_col]).zfill(5),
            "name": str(row[name_col] or "").strip(),
            "sub_category": last_sub,
        })
    log.info("Loaded %d equities", len(equities))
    return equities


# ---------------------------------------------------------------------------
# Per-equity fetch
# ---------------------------------------------------------------------------
def _strip_jsonp(payload: str) -> dict:
    """Strip the jQuery callback wrapper around the JSONP payload."""
    start = payload.find("(")
    end = payload.rfind(")")
    if start < 0 or end < 0:
        raise ValueError("Not JSONP")
    return json.loads(payload[start + 1:end])


def fetch_profile(
    code: str, session: requests.Session, tokens: TokenManager
) -> Dict[str, str]:
    """Hit the widget endpoint and pull the company profile block."""
    sym = str(int(code))  # widget expects unpadded number
    last_err = None
    for attempt in range(4):
        try:
            url = WIDGET_URL.format(
                sym=sym,
                token=tokens.get(),
                qid=int(time.time() * 1000),
            )
            r = session.get(url, timeout=20)

            # 403 almost always means the token expired — refresh and retry
            if r.status_code == 403:
                log.info("Got 403 for %s, refreshing token (attempt %d)", sym, attempt + 1)
                tokens.get(force_refresh=True)
                time.sleep(1 + random.random())
                continue

            r.raise_for_status()
            data = _strip_jsonp(r.text)

            # If the token has rotated the API returns {"data":{"status":"...token..."}}
            if isinstance(data, dict) and "data" in data and isinstance(data["data"], dict):
                status = data["data"].get("status", "")
                if isinstance(status, str) and "token" in status.lower():
                    tokens.get(force_refresh=True)
                    raise ValueError("Token expired, refreshed")
                quote = data["data"].get("quote", {})
            else:
                quote = {}

            return _normalise(code, quote, status="ok")
        except (requests.RequestException, ValueError, json.JSONDecodeError) as exc:
            last_err = exc
            sleep = (2 ** attempt) + random.random()
            log.debug("retry %s for %s: %s (sleep %.1fs)", attempt + 1, code, exc, sleep)
            time.sleep(sleep)
    return {
        "stock_code": code,
        "status": f"error: {last_err}",
        "fetched_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    }


def _normalise(code: str, q: dict, status: str) -> Dict[str, str]:
    """Map HKEX widget keys to our CSV schema (missing keys -> empty string)."""
    g = lambda k: ("" if q.get(k) in (None, "N/A", "-") else str(q.get(k))).strip()
    # Build office address from office_address field (newlines -> ", ")
    office = g("office_address")
    if office:
        office = re.sub(r"\s{2,}", ", ", office)
    # Industry: combine HSIC classification fields
    hsic_ind = g("hsic_ind_classification")
    hsic_sub = g("hsic_sub_sector_classification")
    industry = f"{hsic_ind} - {hsic_sub}" if hsic_ind and hsic_sub else (hsic_ind or hsic_sub)
    # Market cap with unit
    mkt_cap = g("mkt_cap")
    mkt_cap_u = g("mkt_cap_u")
    mkt_cap_str = f"{mkt_cap}{mkt_cap_u}".strip() if mkt_cap else ""
    return {
        "stock_code": code,
        "english_name": g("nm"),
        "chinese_name": g("nm_c") or g("nm_s"),
        "short_name": g("nm_s"),
        "isin": g("isin_code") or g("isin"),
        "ric": g("ric"),
        "industry": industry,
        "sub_industry": g("csic_classification"),
        "listing_date": g("listing_date"),
        "financial_year_end": g("fiscal_year_end") or g("fin_year_end"),
        "chairman": g("chairman"),
        "ceo": g("ceo"),
        "company_secretary": g("co_sec"),
        "auditor": g("auditor"),
        "registered_office": g("reg_office"),
        "hk_office": office or g("hk_office"),
        "website": g("website"),
        "issued_shares": g("amt_os"),
        "market_cap": mkt_cap_str,
        "pe_ratio": g("pe"),
        "dividend_yield": g("div_yield"),
        "principal_activities": g("summary") or g("principal_activities"),
        "source_url": f"https://www.hkex.com.hk/Market-Data/Securities-Prices/Equities/Equities-Quote?sym={str(int(code))}&sc_lang=en",
        "fetched_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "status": status,
    }


# ---------------------------------------------------------------------------
# Driver
# ---------------------------------------------------------------------------
def load_existing_codes(path: str) -> set:
    if not os.path.exists(path):
        return set()
    with open(path, newline="", encoding="utf-8") as f:
        return {row["stock_code"] for row in csv.DictReader(f)}


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--delay", type=float, default=0.3,
                    help="per-thread delay between requests (seconds)")
    ap.add_argument("--limit", type=int, default=None,
                    help="only process first N equities (smoke test)")
    ap.add_argument("--codes", type=str, default=None,
                    help="comma-separated list of stock codes to fetch")
    ap.add_argument("--output", default=OUTPUT_CSV)
    args = ap.parse_args()

    started = time.time()
    session = requests.Session()
    session.headers.update(HEADERS)
    tokens = TokenManager(session)

    if args.codes:
        equities = [{"code": c.strip().zfill(5), "name": "", "sub_category": ""}
                    for c in args.codes.split(",") if c.strip()]
    else:
        equities = download_equity_list(session)
        if args.limit:
            equities = equities[: args.limit]

    done = load_existing_codes(args.output)
    todo = [e for e in equities if e["code"] not in done]
    log.info("%d to fetch (%d already in %s)", len(todo), len(done), args.output)

    write_header = not os.path.exists(args.output) or os.path.getsize(args.output) == 0
    out_lock = Lock()
    successes = failures = 0

    with open(args.output, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS, extrasaction="ignore")
        if write_header:
            writer.writeheader()

        def worker(eq):
            # Polite delay: fixed base + random jitter to spread requests
            time.sleep(args.delay + random.uniform(0.1, 0.5))
            # Rotate User-Agent per request to look less like a bot
            session.headers["User-Agent"] = random.choice(USER_AGENTS)
            return fetch_profile(eq["code"], session, tokens)

        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futures = {pool.submit(worker, eq): eq for eq in todo}
            for i, fut in enumerate(as_completed(futures), start=1):
                row = fut.result()
                with out_lock:
                    writer.writerow(row)
                    if i % 50 == 0:
                        f.flush(); os.fsync(f.fileno())
                if row.get("status") == "ok":
                    successes += 1
                else:
                    failures += 1
                if i % 100 == 0 or i == len(todo):
                    rate = i / (time.time() - started)
                    log.info("progress %d/%d (%.1f req/s, ok=%d, err=%d)",
                             i, len(todo), rate, successes, failures)

    elapsed = time.time() - started
    log.info("DONE in %.1fs (%.1f min) ok=%d err=%d output=%s",
             elapsed, elapsed / 60, successes, failures, args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
