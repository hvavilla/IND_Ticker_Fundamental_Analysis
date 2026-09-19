"""
Nifty Watchlist Builder
=======================
Downloads the official constituent lists for the Nifty 50 and Nifty Next 50
indices from NSE Indices and writes them as watchlist spreadsheets that
fundamental_analysis.py can read directly:

    nifty50.xlsx       - Nifty 50
    niftynext50.xlsx   - Nifty Next 50

Each sheet has the same columns as the US watchlist.xlsx:
    Category (NSE industry), Ticker (SYMBOL.NS), Company, Role (ISIN)

NSE rebalances these indices twice a year (end of March and end of
September) - re-run this script after each rebalance.

Usage:
    python build_watchlists.py

Requires:
    pip install openpyxl
"""

import csv
import io
import sys
import urllib.request

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
except ImportError:
    sys.exit("openpyxl is not installed. Run:  pip install openpyxl")


# (output file, sheet title, constituent CSV file name)
INDICES = [
    ("nifty50.xlsx", "Nifty 50", "ind_nifty50list.csv"),
    ("niftynext50.xlsx", "Nifty Next 50", "ind_niftynext50list.csv"),
]

SOURCES = [
    "https://www.niftyindices.com/IndexConstituent/",
    "https://archives.nseindia.com/content/indices/",
]

# NSE's servers reject requests without a browser-like User-Agent.
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                  "AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/126.0 Safari/537.36",
    "Accept": "text/csv,text/plain,*/*",
}

EXPECTED_COUNT = 50


def fetch_constituents(csv_name):
    """Return a list of dicts (Company Name, Industry, Symbol, ISIN Code)."""
    errors = []
    for base in SOURCES:
        url = base + csv_name
        try:
            req = urllib.request.Request(url, headers=HEADERS)
            with urllib.request.urlopen(req, timeout=30) as resp:
                text = resp.read().decode("utf-8-sig")
            rows = list(csv.DictReader(io.StringIO(text)))
            rows = [{k.strip(): (v or "").strip() for k, v in r.items() if k}
                    for r in rows]
            rows = [r for r in rows if r.get("Symbol")]
            if rows:
                print(f"  downloaded {len(rows)} rows from {url}")
                return rows
            errors.append(f"{url}: empty file")
        except Exception as exc:
            errors.append(f"{url}: {exc}")
    sys.exit(f"Could not download {csv_name}:\n  " + "\n  ".join(errors))


def existing_rows(path):
    """Data rows of an existing watchlist, or None if absent/unreadable."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        return [list(r) for r in wb.active.iter_rows(min_row=2,
                                                     values_only=True)]
    except Exception:
        return None


def write_watchlist(path, title, rows):
    """Write the watchlist; return False if it was already up to date.

    Skipping unchanged files matters for the scheduled GitHub Action:
    openpyxl stamps a modification time into every save, which would
    otherwise produce a pointless commit each run."""
    rows = sorted(rows, key=lambda r: (r.get("Industry", ""),
                                       r.get("Company Name", "")))
    data = [[r.get("Industry") or "Uncategorized",
             f"{r['Symbol']}.NS",
             r.get("Company Name", ""),
             r.get("ISIN Code", "")] for r in rows]
    if existing_rows(path) == data:
        return False

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    ws.append(["Category", "Ticker", "Company", "Role"])
    for row in data:
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="22384F")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    for col, width in zip("ABCD", (38, 18, 46, 16)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:D{ws.max_row}"
    wb.save(path)
    return True


def main():
    seen = {}
    for path, title, csv_name in INDICES:
        print(f"{title}:")
        rows = fetch_constituents(csv_name)
        if len(rows) != EXPECTED_COUNT:
            sys.exit(f"  expected {EXPECTED_COUNT} constituents, got "
                     f"{len(rows)} - NSE file format may have changed.")
        for r in rows:
            sym = r["Symbol"]
            if sym in seen:
                print(f"  warning: {sym} also appears in {seen[sym]}")
            seen[sym] = title
        n_cat = len({r.get("Industry") for r in rows})
        if write_watchlist(path, title, rows):
            print(f"  wrote {path} ({len(rows)} tickers, {n_cat} categories)")
        else:
            print(f"  {path} unchanged ({len(rows)} tickers)")


if __name__ == "__main__":
    main()
