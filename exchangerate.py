from __future__ import annotations
import argparse
import csv
import html as htmllib
import logging
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path

import requests
from psycopg2.extras import execute_values

from db_connect import get_connection

# ---------------------------------------------------------------- config ----
PAGES = {
    "Petrol": "https://www.globalpetrolprices.com/gasoline_prices/",
    "Diesel": "https://www.globalpetrolprices.com/diesel_prices/",
    # add more pages here
}
# value written to ind_code for each page (CLI/--fuels still uses the short names above)
IND_CODES = {
    "Petrol": "Petrol_Price",
    "Diesel": "Diesel_Price",
}
DEFAULT_MAPPING = Path(__file__).with_name("fuel_price_country_mapping.csv")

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
    """STAGE 2 - map scraped rows to wb_code (runs after scraping).
    Returns (records, unmapped_source_names, matched_keys). Raises ValueError if the page date
    is missing/unreadable, because period_date is part of the table key."""
    try:                                                      # 23-Nov-2026 -> date(2026, 11, 23)
        period_date: date = datetime.strptime(page_date, "%d-%b-%Y").date()
    except ValueError:
        raise ValueError(f"unusable page date {page_date!r}") from None

    records, unmapped, matched = [], [], set()
    for src_name, price, _freq in rows:
        hit = mapping.get(_key(src_name))
        if not hit:
            unmapped.append(src_name)
            continue
        matched.add(_key(src_name))
        _db_country, code = hit          # country name is looked up but not written
        records.append((code, IND_CODES[fuel], period_date, round(price, 3)))
    return records, unmapped, matched


# ---------------------------------------------------------------- database ---
UPSERT_SQL = """
    INSERT INTO fact_macro (wb_code, ind_code, period_date, value)
    VALUES %s
    ON CONFLICT (wb_code, ind_code, period_date)
    DO UPDATE SET value = EXCLUDED.value, updated_at = now()
"""


def upsert_rates(conn, rows: list[tuple]) -> int:
    """Upsert (wb_code, ind_code, period_date, value) rows in ONE transaction.
    Rolls back and re-raises on any error so the caller / GitHub Action sees the failure."""
    # ON CONFLICT cannot touch the same key twice in one statement -> de-duplicate (last one wins)
    unique = {(r[0], r[1], r[2]): r for r in rows}
    if len(unique) != len(rows):
        log.warning("%d duplicate (wb_code, ind_code, period_date) rows collapsed", len(rows) - len(unique))
    batch = list(unique.values())
    try:
        with conn.cursor() as cur:
            execute_values(cur, UPSERT_SQL, batch)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    return len(batch)


# ---------------------------------------------------------------- main -------
def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--fuels", nargs="+", default=list(PAGES), choices=list(PAGES), type=str.title)
    ap.add_argument("--mapping", type=Path, default=DEFAULT_MAPPING)
    ap.add_argument("--dry-run", action="store_true", help="scrape + map only; do not write to the database")
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.INFO,
                        format="%(asctime)s %(levelname)s %(message)s")

    mapping = load_mapping(args.mapping)
    all_rows: list[tuple] = []
    failures = 0
    for fuel in args.fuels:
        try:
            page_date, scraped = parse_page(download(PAGES[fuel]))
            rows, unmapped, matched = build_records(fuel, page_date, scraped, mapping)
        except Exception as e:                      # one fuel failing shouldn't hide the other
            log.error("%s: %s", fuel, e)
            failures += 1
            continue
        not_seen = [k for k in mapping if k not in matched]
        log.info("%s: page date %s | %d scraped, %d mapped, %d skipped (not in mapping)",
                 fuel, page_date, len(scraped), len(rows), len(unmapped))
        if unmapped:
            log.debug("%s skipped: %s", fuel, ", ".join(unmapped))
        if not_seen:
            log.warning("%s: %d mapping rows matched nothing on the site (name changed?): %s",
                        fuel, len(not_seen), ", ".join(sorted(not_seen)))
        all_rows += rows

    if not all_rows:
        log.error("nothing to upsert")
        return 1
    if args.dry_run:
        log.info("dry run: %d rows ready, database not touched", len(all_rows))
        return 1 if failures else 0

    conn = get_connection()
    try:
        n = upsert_rates(conn, all_rows)
    except Exception:
        log.exception("upsert into fact_macro failed - rolled back")
        return 1
    finally:
        conn.close()
    log.info("upserted %d rows into fact_macro", n)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())