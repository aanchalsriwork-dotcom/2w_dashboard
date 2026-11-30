"""
Fetch global petrol / diesel prices from globalpetrolprices.com and write ONE csv:

    wb_code, ind_code, period_date, value

Two stages:
  1. parse_page()    scrape - identical to the Excel macro (UpdateGraphSheet), no mapping involved
  2. build_records() map    - country-code lookup (was a VLOOKUP into external 'Country_Mapping_WB'),
                              runs only after the scrape

Mapping file (fuel_price_country_mapping.csv)
    Mapping_Source       country name exactly as the website shows it   (lookup key)
    Mapping_Database     country name as per your database              (-> `country`)
    Mapping_Database_WB  country code as per your database              (-> `wb_code`)
Countries on the site that are not in the mapping file are skipped (and listed in the log).

Usage:
    python fuel_prices.py                         # petrol + diesel -> data/fuel_prices.csv
    python fuel_prices.py --fuels petrol
    python fuel_prices.py --latest-only           # overwrite file instead of accumulating history
"""
from __future__ import annotations

import argparse
import csv
import html as htmllib
import logging
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import requests

# ---------------------------------------------------------------- config ----
PAGES = {
    "Petrol": "https://www.globalpetrolprices.com/gasoline_prices/",
    "Diesel": "https://www.globalpetrolprices.com/diesel_prices/",
    # add more pages here
}
DEFAULT_MAPPING = Path(__file__).with_name("fuel_price_country_mapping.csv")
DEFAULT_OUTPUT = Path("data/fuel_prices.csv")
COLUMNS = ["wb_code", "ind_code", "period_date", "value"]
# value written to ind_code for each page (CLI/--fuels still uses the short names above)
IND_CODES = {
    "Petrol": "Petrol/ Gasoline Price",
    "Diesel": "Diesel Price",
}

HEADERS = {"User-Agent": "Mozilla/5.0"}
TIMEOUT = 30
RETRIES = 3

RX_DATE = re.compile(r"\d{2}-[A-Za-z]{3}-\d{4}")
RX_NAME = re.compile(r"class='graph_outside_link'>([^<]+)</a>")
RX_PRICE = re.compile(r'height: 15px; color: #000000;">([0-9.]+)</div>')

log = logging.getLogger("fuel_prices")


def _key(name: str) -> str:
    """Normalise a country name for matching (case, spaces, nbsp)."""
    return re.sub(r"\s+", " ", name.replace("\xa0", " ")).strip().casefold()


# ---------------------------------------------------------------- scraping ---
def download(url: str) -> str:
    last_err: Exception | None = None
    for attempt in range(1, RETRIES + 1):
        try:
            r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
            if r.status_code == 200:
                return r.text
            last_err = RuntimeError(f"HTTP {r.status_code}")
        except requests.RequestException as e:
            last_err = e
        log.warning("attempt %d/%d failed for %s: %s", attempt, RETRIES, url, last_err)
        time.sleep(2 * attempt)
    raise RuntimeError(f"page not reachable: {url} ({last_err})")


def parse_page(html: str) -> tuple[str, list[tuple[str, float, str]]]:
    """STAGE 1 - scrape, exactly as the macro did.
    Returns (page_date_as_on_site, [(country_as_on_site, price, frequency), ...]). No mapping here."""
    start = html.lower().find('id="outsidelinks"')
    if start == -1:
        raise ValueError('graph section not found (id="outsideLinks")')
    seg = html[start:]
    date_zone = html[max(start - 800, 0):start]

    dates = RX_DATE.findall(date_zone)
    page_date = dates[-1] if dates else "Not found"          # same fallback as the macro

    names = RX_NAME.findall(seg)
    prices = RX_PRICE.findall(seg)
    if len(names) != len(prices):
        log.warning("%d names but %d prices - check the page layout", len(names), len(prices))
    n = min(len(names), len(prices))
    if n == 0:
        raise ValueError("no data found")

    rows = []
    for raw, price in zip(names[:n], prices[:n]):
        nm = htmllib.unescape(raw).replace("\xa0", "")       # &nbsp;, &amp;, Chr(160)
        freq = "Weekly" if "*" in nm else "Monthly"
        rows.append((nm.replace("*", "").strip(), float(price), freq))
    return page_date, rows


# ---------------------------------------------------------------- mapping ----
def load_mapping(path: Path) -> dict[str, tuple[str, str]]:
    """{normalised source name: (database country name, wb_code)}"""
    mapping: dict[str, tuple[str, str]] = {}
    with path.open(newline="", encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            src = (r.get("Mapping_Source") or "").strip()
            db_name = (r.get("Mapping_Database") or "").strip()
            code = (r.get("Mapping_Database_WB") or "").strip()
            if not src:
                continue
            if _key(src) in mapping:
                log.warning("duplicate Mapping_Source %r - keeping the first", src)
                continue
            mapping[_key(src)] = (db_name or src, code)
    if not mapping:
        raise ValueError(f"mapping file {path} is empty")
    return mapping


def build_records(fuel: str, page_date: str, rows, mapping):
    """STAGE 2 - map scraped rows to the database country name + wb_code (runs after scraping).
    Returns (records, unmapped_source_names, matched_keys)."""
    try:                                                      # 23-Nov-2026 -> 2026-11-23
        page_date = datetime.strptime(page_date, "%d-%b-%Y").strftime("%Y-%m-%d")
    except ValueError:
        pass                                                  # e.g. "Not found" stays as is
    records, unmapped, matched = [], [], set()
    for src_name, price, _freq in rows:
        hit = mapping.get(_key(src_name))
        if not hit:
            unmapped.append(src_name)
            continue
        matched.add(_key(src_name))
        _db_country, code = hit          # country name is looked up but not written to the output
        records.append({"wb_code": code, "ind_code": IND_CODES[fuel], "period_date": page_date,
                        "value": f"{price:.3f}"})
    return records, unmapped, matched


# ---------------------------------------------------------------- output -----
def write_output(path: Path, new_records: list[dict], latest_only: bool) -> int:
    """Upsert on (wb_code, ind_code, period_date). Returns total rows written."""
    path.parent.mkdir(parents=True, exist_ok=True)
    data: dict[tuple, dict] = {}
    if path.exists() and not latest_only:
        with path.open(newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            if reader.fieldnames and list(reader.fieldnames) == COLUMNS:
                for r in reader:
                    data[(r["wb_code"], r["ind_code"], r["period_date"])] = {c: r[c] for c in COLUMNS}
            else:                                        # file from an older version / different layout
                old_header = reader.fieldnames
                reader = None
        if not data and path.stat().st_size and reader is None:
            backup = path.with_name(path.stem + ".old_layout" + path.suffix)
            log.warning("%s has a different header %s - moving it to %s and starting fresh",
                        path.name, old_header, backup.name)
            os.replace(path, backup)
    for r in new_records:
        data[(r["wb_code"], r["ind_code"], r["period_date"])] = r
    ordered = sorted(data.values(), key=lambda r: (r["period_date"], r["ind_code"], r["wb_code"]))

    tmp = path.with_name(path.name + ".tmp")
    with tmp.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        w.writerows(ordered)
    try:
        os.replace(tmp, path)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise PermissionError(f"cannot write {path} - is it open in Excel? Close it and run again.") from None
    return len(ordered)


# ---------------------------------------------------------------- main -------
def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--fuels", nargs="+", default=list(PAGES), choices=list(PAGES), type=str.title)
    ap.add_argument("--mapping", type=Path, default=DEFAULT_MAPPING)
    ap.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    ap.add_argument("--latest-only", action="store_true",
                    help="overwrite the output instead of accumulating one block per period_date")
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(asctime)s %(levelname)s %(message)s")

    mapping = load_mapping(args.mapping)
    all_records: list[dict] = []
    failures = 0
    for fuel in args.fuels:
        try:
            page_date, rows = parse_page(download(PAGES[fuel]))
        except Exception as e:                      # one fuel failing shouldn't hide the other
            log.error("%s: %s", fuel, e)
            failures += 1
            continue
        records, unmapped, matched = build_records(fuel, page_date, rows, mapping)
        not_seen = [k for k in mapping if k not in matched]
        log.info("%s: page date %s | %d scraped, %d mapped, %d skipped (not in mapping)",
                 fuel, page_date, len(rows), len(records), len(unmapped))
        if unmapped:
            log.debug("%s skipped: %s", fuel, ", ".join(unmapped))
        if not_seen:
            log.warning("%s: %d mapping rows matched nothing on the site (name changed?): %s",
                        fuel, len(not_seen), ", ".join(sorted(not_seen)))
        all_records += records

    if all_records:
        try:
            total = write_output(args.output, all_records, args.latest_only)
        except PermissionError as e:
            log.error("%s", e)
            return 1
        log.info("wrote %s (%d rows total)", args.output, total)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())