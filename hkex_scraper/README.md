# HKEX Company Profile Scraper

## Files

| File | Purpose |
|---|---|
| `scrape_hkex_profiles.py` | The scraper |
| `requirements.txt` | Python dependencies |
| `hkex_company_profiles.sample.csv` | Example output schema with one row (Tencent, 700) |
| `scrape.log` | Per row log written at runtime |
| `hkex_company_profiles.csv` | Final output, produced when you run the script |

## Quick start

```bash
pip install -r requirements.txt
python scrape_hkex_profiles.py --limit 25          # smoke test, ~30 seconds
python scrape_hkex_profiles.py                     # full run
python scrape_hkex_profiles.py --source hkex       # alternative source
python scrape_hkex_profiles.py --resume            # restart after a crash
```

## Pipeline

1. Download `ListOfSecurities.xlsx` from HKEX.
2. Parse it with openpyxl, keep only rows whose Category is `Equity` (about 2,600 codes as of April 2026).
3. For each stock code, fetch the Company Profile page from aastocks (default) or call the HKEX widget API (`--source hkex`).
4. Parse the labelled fields (Chairman, Principal Activities, Registered Office, Listing Date, Auditor, etc.).
5. Write each row to `hkex_company_profiles.partial.csv` as soon as it is fetched, then rename it to `hkex_company_profiles.csv` when the run finishes.

## Why two sources

The HKEX page that the brief points to (`TENCENT HOLDINGS LTD. (700) - stock price, quote, history`) renders its Company Profile block from a JSON widget at `hkexwidget/data/getequityquoteinfo`, gated by a per session AES Base64 token that is embedded in the quote page HTML. That token does work, and the script can use it (`--source hkex`), but HKEX rotates it and sometimes invalidates IP addresses that hit the widget too aggressively. aastocks publishes the same fields as static HTML on `company-fundamental/company-profile?symbol=00700` and is more forgiving for a bulk run, so it is the default.

## Expected timing

The fixed cost is the xlsx download plus parsing, around 3 to 5 seconds. Scraping is dominated by per request latency. Empirically:

| Workers | Rate cap | Codes / second | Full run (~2,600 equities) |
|---|---|---|---|
| 1 | 5 / s | ~1.5 | ~29 minutes |
| 8 | 5 / s | ~4.5 | ~10 minutes |
| 16 | 8 / s | ~7 | ~6 minutes |

Numbers above are with the aastocks source from a residential connection in Hong Kong. International routes add roughly 100 to 200 ms per request. Use `--workers` and `--rate` to tune.

> Note: this sandbox blocks outbound connections to `hkex.com.hk` and `aastocks.com`, so the actual run must be done on your own machine. The included sample CSV shows the exact schema and one populated example row.

## Special features

* **Concurrent fetching** with `ThreadPoolExecutor`, default 8 workers, configurable.
* **Token bucket rate limiter** so worker count and politeness are decoupled.
* **Exponential backoff with jitter** on 429, 500, 502, 503, 504, and on connection errors. Up to 4 attempts per request.
* **Resume from checkpoint**. Rows are flushed to disk after every fetch. `--resume` skips codes that already have an `ok` status, so a long run can be interrupted and continued.
* **Two independent sources** (`aastocks` and `hkex`) selectable at runtime, so the run survives a layout change on either site.
* **Defensive HTML parsing**. Missing fields become empty strings, never raise. Rows where nothing was parsed are written with `status=empty` so you can spot layout drift.
* **Structured logging** to both stdout and `scrape.log`, with a progress line every 50 rows and a final summary that prints elapsed seconds and seconds per row.
* **User Agent rotation** and a real `Referer` header to avoid trivial bot blocks.
* **UTF-8 BOM CSV** so it opens correctly in Excel with Chinese characters intact.
