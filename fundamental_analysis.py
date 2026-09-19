"""
Fundamental Analysis Tool
=========================
Pulls latest data from Yahoo Finance for a list of tickers and produces
the ratio tables from our learning sessions, with an auto-interpretation
column based on the rules of thumb we covered.

Works for US tickers (NVDA) and Indian NSE/BSE tickers (RELIANCE.NS,
TCS.BO). Indian tickers get amounts in rupees (Cr / Lakh Cr) and
India-specific valuation thresholds; banks, NBFCs and insurers get
lender-appropriate metrics in every market.

Usage:
    python fundamental_analysis.py
    python fundamental_analysis.py --file nifty50.xlsx --html nifty50.html --title "Nifty 50"
    python fundamental_analysis.py --quarters 8 --csv results.csv

Requires:
    pip install yfinance pandas tabulate openpyxl
"""

import argparse
import html as htmllib
import os
import re
import sys
import time
from datetime import date, timedelta

import pandas as pd

try:
    import yfinance as yf
except ImportError:
    sys.exit("yfinance is not installed. Run:  pip install yfinance")

try:
    from tabulate import tabulate
    HAVE_TABULATE = True
except ImportError:
    HAVE_TABULATE = False


# ----------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------

def fmt_num(x, pct=False, money=False, currency="USD"):
    """Format a number for display; return '-' when missing.

    INR amounts use Indian units: Cr (crore = 1e7) and L Cr (lakh crore
    = 1e12)."""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return "-"
    if pct:
        return f"{x * 100:,.1f}%"
    if money and currency == "INR":
        sign, absx = ("-" if x < 0 else ""), abs(x)
        if absx >= 1e12:
            return f"{sign}₹{absx / 1e12:,.2f} L Cr"
        if absx >= 1e7:
            return f"{sign}₹{absx / 1e7:,.0f} Cr"
        return f"{sign}₹{absx:,.2f}"
    if money:
        absx = abs(x)
        if absx >= 1e12:
            return f"${x / 1e12:,.2f}T"
        if absx >= 1e9:
            return f"${x / 1e9:,.1f}B"
        if absx >= 1e6:
            return f"${x / 1e6:,.1f}M"
        return f"${x:,.0f}"
    return f"{x:,.2f}"


def safe_div(a, b):
    try:
        if a is None or b in (None, 0) or pd.isna(a) or pd.isna(b):
            return None
        return a / b
    except Exception:
        return None


def first_row_value(df, candidates):
    """Return the first matching row label's most-recent value from a
    financial-statement DataFrame (columns = periods, newest first)."""
    if df is None or df.empty:
        return None
    for label in candidates:
        if label in df.index:
            series = df.loc[label].dropna()
            if len(series):
                return float(series.iloc[0])
    return None


def market_of(ticker_symbol):
    """'IN' for NSE (.NS) / BSE (.BO) tickers, else 'US'."""
    return "IN" if ticker_symbol.upper().endswith((".NS", ".BO")) else "US"


def latest_ratio(num_df, num_labels, den_df, den_labels):
    """num / den using the most recent value of each statement row."""
    return safe_div(first_row_value(num_df, num_labels),
                    first_row_value(den_df, den_labels))


def find_period(columns, target, tolerance_days=25):
    """Return the column whose date is within tolerance of target."""
    for col in columns:
        try:
            if abs((pd.Timestamp(col) - pd.Timestamp(target)).days) \
                    <= tolerance_days:
                return col
        except (TypeError, ValueError):
            continue
    return None


def read_watchlist(path):
    """Return (tickers, category_order, ticker_category).

    .xlsx files must have 'Category' and 'Ticker' columns in their header
    row; rows are read top to bottom, so both ticker order and category
    order in the report follow the sheet. .txt files (one ticker per
    line, '#' lines ignored) have no categories and are grouped into a
    single 'Watchlist' bucket.
    """
    ext = os.path.splitext(path)[1].lower()
    tickers = []
    ticker_category = {}
    category_order = []

    if ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError:
            sys.exit("openpyxl is not installed. Run:  pip install openpyxl")
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return tickers, category_order, ticker_category
        header = [str(h).strip().lower() if h else "" for h in rows[0]]
        try:
            cat_idx = header.index("category")
            tick_idx = header.index("ticker")
        except ValueError:
            sys.exit(f"'{path}' must have 'Category' and 'Ticker' columns "
                     f"in its header row.")
        for row in rows[1:]:
            if row is None or tick_idx >= len(row) or not row[tick_idx]:
                continue
            ticker = str(row[tick_idx]).strip().upper()
            if not ticker:
                continue
            category = "Uncategorized"
            if cat_idx < len(row) and row[cat_idx]:
                category = str(row[cat_idx]).strip()
            if category not in category_order:
                category_order.append(category)
            ticker_category[ticker] = category
            tickers.append(ticker)
    else:
        with open(path) as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                ticker = line.upper()
                tickers.append(ticker)
                ticker_category[ticker] = "Watchlist"
        if tickers:
            category_order.append("Watchlist")

    return tickers, category_order, ticker_category


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-") or "category"


# ----------------------------------------------------------------------
# Interpretation rules (the "rules of thumb" from our sessions)
# ----------------------------------------------------------------------

# Valuation cutoffs that differ by market. Indian large caps structurally
# trade at higher multiples (Nifty 50 long-run P/E ~20-23x vs S&P ~16-20x),
# so the US cutoffs would flag most of the Nifty as "premium".
THRESHOLDS = {
    "US": {
        "pe_trailing": (15, 30),      # cheap below, average up to
        "pe_forward": (15, 25),
        "pb_typical": 5,
        "ev_ebitda": (10, 15, 20),    # cheap, typical, pricey
    },
    "IN": {
        "pe_trailing": (20, 40),
        "pe_forward": (18, 30),
        "pb_typical": 6,
        "ev_ebitda": (12, 20, 28),
    },
}

# Metrics that do not describe a lender/insurer: interest is their cost
# of goods, borrowed money is their raw material, and they have no
# classic current assets or capex cycle.
NOT_FOR_FINANCIALS = {"Gross margin", "Current ratio", "Debt/Equity",
                      "EV/EBITDA", "FCF vs earnings", "Capex % of revenue",
                      "P/S"}
FINANCIALS_NA = "n/a for banks/NBFCs"


def interpret(metric, value, market="US", financial=False):
    t = THRESHOLDS.get(market, THRESHOLDS["US"])

    if financial and metric in NOT_FOR_FINANCIALS:
        return FINANCIALS_NA

    if value is None or (isinstance(value, float) and pd.isna(value)):
        return "no data"

    if metric == "P/E (trailing)":
        cheap, avg = t["pe_trailing"]
        if value < 0:
            return "negative earnings"
        if value < cheap:
            return "cheap vs market"
        if value <= avg:
            return "around market average"
        return "premium pricing - needs growth to justify"

    if metric == "P/E (forward)":
        cheap, avg = t["pe_forward"]
        if value < 0:
            return "losses expected"
        if value < cheap:
            return "cheap on estimates"
        if value <= avg:
            return "reasonable on estimates"
        return "expensive even on estimates"

    if metric == "PEG":
        if value < 0:
            return "negative growth - ratio breaks"
        if value < 1:
            return "growth looks cheap"
        if value <= 2:
            return "fairly priced for growth"
        return "expensive for the growth"

    if metric == "Net margin":
        if value > 0.20:
            return "strong pricing power"
        if value > 0.10:
            return "healthy"
        if value > 0:
            return "thin - check industry norm"
        return "losing money"

    if metric == "Gross margin":
        if value > 0.50:
            return "high pricing power"
        if value > 0.30:
            return "decent"
        return "low - commodity-like"

    if metric == "ROE":
        if value > 0.40:
            return "exceptional - check buyback inflation"
        if value > 0.15:
            return "good efficiency"
        if value > 0:
            return "mediocre"
        return "destroying equity"

    if metric == "Debt/Equity":
        if value < 0.5:
            return "conservative"
        if value <= 1.0:
            return "manageable - check cash flow"
        return "heavy - check interest coverage"

    if metric == "Current ratio":
        if value >= 1.5:
            return "comfortable"
        if value >= 1.0:
            return "adequate"
        return "warning - short-term strain"

    if metric == "P/S":
        if value < 1:
            return "classically cheap - check margins"
        if value <= 10:
            return "normal range - judge with margin"
        return "aggressive - needs fat margins"

    if metric == "P/B":
        if financial:
            # For lenders book value is the core asset base, so P/B is
            # the primary valuation lens (read it together with ROE/ROA).
            if value < 1:
                return "below book - value or trap?"
            if value <= 3:
                return "typical for a lender"
            return "premium franchise - needs high ROE"
        if value < 1:
            return "below book - value or trap?"
        if value <= t["pb_typical"]:
            return "typical"
        return "high - normal for IP-driven tech"

    if metric == "EV/EBITDA":
        cheap, typical, pricey = t["ev_ebitda"]
        if value < cheap:
            return "cheap"
        if value <= typical:
            return "typical"
        if value <= pricey:
            return "pricey"
        return "expensive"

    if metric == "ROA":
        if financial:
            if value > 0.015:
                return "strong for a lender"
            if value >= 0.008:
                return "healthy for a lender"
            if value > 0:
                return "weak - check asset quality"
            return "losing money"
        if value > 0.10:
            return "strong asset returns"
        if value > 0.05:
            return "decent"
        if value > 0:
            return "thin - asset-heavy or low margin"
        return "losing money"

    if metric == "Promoter/insider %":
        if market != "IN":
            return ""   # informational only for US companies
        if value >= 0.50:
            return "strong promoter skin in the game"
        if value >= 0.25:
            return "decent promoter stake"
        return "widely held - check who governs"

    if metric == "FCF vs earnings":
        # value = FCF / net income
        if value > 0.8:
            return "cash tracks earnings - honest"
        if value > 0.4:
            return "gap - check why"
        return "big gap - dig into accounting"

    if metric == "Capex % of revenue":
        if value < 0.05:
            return "asset-light business"
        if value <= 0.15:
            return "moderate reinvestment"
        return "capital-heavy - check if growth follows"

    if metric == "Revenue growth (YoY)":
        if value > 0.30:
            return "very fast"
        if value > 0.10:
            return "solid"
        if value > 0:
            return "slow"
        return "shrinking"

    if metric == "Dividend payout":
        if value == 0:
            return "no dividend - reinvests all"
        if value < 0.5:
            return "room to grow dividend"
        if value <= 0.8:
            return "moderate"
        return "stretched"

    return ""


# ----------------------------------------------------------------------
# Core analysis
# ----------------------------------------------------------------------

def analyze_ticker(ticker_symbol, quarters):
    """Return (name, snapshot_rows, quarterly_df, meta) for one ticker.

    meta = {"currency", "market", "financial", "notes"}; notes are short
    data-quality remarks shown under the company in the report."""
    tk = yf.Ticker(ticker_symbol)
    info = tk.info or {}
    if not info or not (info.get("shortName") or info.get("longName")):
        raise ValueError("no data returned - check the ticker symbol")

    market = market_of(ticker_symbol)
    currency = info.get("financialCurrency") or info.get("currency") or "USD"
    financial = info.get("sector") == "Financial Services"
    notes = []

    name = info.get("shortName", ticker_symbol)
    price = info.get("currentPrice") or info.get("regularMarketPrice")
    market_cap = info.get("marketCap") or info.get("nonDilutedMarketCap")
    if market_cap is None:
        try:
            market_cap = tk.fast_info.get("marketCap")
        except Exception:
            pass

    def money(x):
        return fmt_num(x, money=True, currency=currency)

    def rule(metric, value):
        return interpret(metric, value, market, financial)

    # --- Statements ---------------------------------------------------
    q_inc = tk.quarterly_income_stmt
    q_cf = tk.quarterly_cashflow
    # Annual statements are the fallback: Indian companies publish cash
    # flow and balance sheet only half-yearly, so Yahoo's quarterly
    # versions are usually empty for NSE/BSE tickers.
    a_inc = tk.income_stmt
    a_bal = tk.balance_sheet
    a_cf = tk.cashflow

    # --- Snapshot metrics (mostly from .info, with fallbacks) ---------
    trailing_pe = info.get("trailingPE")
    forward_pe = info.get("forwardPE")
    peg = info.get("trailingPegRatio") or info.get("pegRatio")
    net_margin = info.get("profitMargins")
    gross_margin = info.get("grossMargins")
    roe = info.get("returnOnEquity")
    ps = info.get("priceToSalesTrailing12Months")
    pb = info.get("priceToBook")
    ev_ebitda = info.get("enterpriseToEbitda")
    payout = info.get("payoutRatio")
    rev_growth = info.get("revenueGrowth")  # YoY, most recent quarter

    # Yahoo leaves some of these blank for many NSE tickers; derive them
    # from the latest annual statements when possible.
    if roe is None:
        roe = latest_ratio(a_inc, ["Net Income",
                                   "Net Income Common Stockholders"],
                           a_bal, ["Stockholders Equity",
                                   "Common Stock Equity"])
    if ps is None:
        ps = safe_div(market_cap, info.get("totalRevenue"))

    current_ratio = info.get("currentRatio")
    if current_ratio is None and not financial:
        current_ratio = latest_ratio(a_bal, ["Current Assets"],
                                     a_bal, ["Current Liabilities"])

    roa = info.get("returnOnAssets")
    if roa is None:
        roa = latest_ratio(a_inc, ["Net Income",
                                   "Net Income Common Stockholders"],
                           a_bal, ["Total Assets"])

    # Promoter holding (India) / insider holding (US)
    insiders = info.get("heldPercentInsiders")
    if insiders is None:
        try:
            mh = tk.major_holders
            if mh is not None and "insidersPercentHeld" in mh.index:
                insiders = float(mh.loc["insidersPercentHeld"].iloc[0])
        except Exception:
            pass

    # Debt/equity: yfinance reports it as a percentage (e.g. 74.5)
    de = info.get("debtToEquity")
    if de is not None and de > 5:
        de = de / 100.0

    # FCF honesty check: FCF / net income (trailing)
    fcf = info.get("freeCashflow")
    fcf_note = ""
    if fcf is None:
        fcf = first_row_value(a_cf, ["Free Cash Flow"])
        if fcf is not None:
            fcf_note = "latest fiscal year (annual report)"
    net_income = info.get("netIncomeToCommon")
    if fcf_note:
        # Compare like with like: annual FCF vs annual net income
        net_income = first_row_value(
            a_inc, ["Net Income", "Net Income Common Stockholders"]) \
            or net_income
    fcf_vs_earnings = safe_div(fcf, net_income)

    # Book value per share ("fair value floor" - accounting net assets)
    book_value_ps = info.get("bookValue")

    # Capital expenditure: sum of the last 4 quarters from the cash flow
    # statement (reported as negative numbers = cash going out); falls
    # back to the latest annual figure when quarterly cash flow is absent
    capex_ttm = None
    capex_note = "investment in equipment/factories - already subtracted in FCF"
    if q_cf is not None and not q_cf.empty:
        for label in ["Capital Expenditure", "Capital Expenditures"]:
            if label in q_cf.index:
                series = q_cf.loc[label].dropna()
                if len(series) >= 4:
                    capex_ttm = float(series.iloc[:4].sum())
                break
    if capex_ttm is None:
        capex_ttm = first_row_value(a_cf, ["Capital Expenditure",
                                           "Capital Expenditures"])
        if capex_ttm is not None:
            capex_note = ("latest fiscal year (annual) - quarterly cash "
                          "flow not available")
    capex_pct_rev = None
    total_rev = info.get("totalRevenue")
    if capex_ttm is not None and total_rev:
        capex_pct_rev = abs(capex_ttm) / total_rev

    snapshot = [
        ("Price", money(price), ""),
        ("Market cap", money(market_cap), ""),
        ("Book value / share", money(book_value_ps),
         "accounting net assets per share - compare with price via P/B"),
        ("P/E (trailing)", fmt_num(trailing_pe),
         rule("P/E (trailing)", trailing_pe)),
        ("P/E (forward)", fmt_num(forward_pe),
         rule("P/E (forward)", forward_pe)),
        ("PEG", fmt_num(peg), rule("PEG", peg)),
        ("Gross margin", fmt_num(gross_margin, pct=True),
         rule("Gross margin", gross_margin)),
        ("Net margin", fmt_num(net_margin, pct=True),
         rule("Net margin", net_margin)),
        ("ROE", fmt_num(roe, pct=True), rule("ROE", roe)),
        ("ROA", fmt_num(roa, pct=True), rule("ROA", roa)),
        ("Debt/Equity", fmt_num(de), rule("Debt/Equity", de)),
        ("Current ratio", fmt_num(current_ratio),
         rule("Current ratio", current_ratio)),
        ("Free cash flow", money(fcf), fcf_note),
        ("Capex (TTM)",
         money(abs(capex_ttm) if capex_ttm is not None else None),
         capex_note),
        ("Capex % of revenue", fmt_num(capex_pct_rev, pct=True),
         rule("Capex % of revenue", capex_pct_rev)),
        ("FCF vs earnings", fmt_num(fcf_vs_earnings),
         rule("FCF vs earnings", fcf_vs_earnings)),
        ("P/S", fmt_num(ps), rule("P/S", ps)),
        ("P/B", fmt_num(pb), rule("P/B", pb)),
        ("EV/EBITDA", fmt_num(ev_ebitda), rule("EV/EBITDA", ev_ebitda)),
        ("Revenue growth (YoY)", fmt_num(rev_growth, pct=True),
         rule("Revenue growth (YoY)", rev_growth)),
        ("Dividend payout", fmt_num(payout, pct=True),
         rule("Dividend payout", payout)),
        ("Promoter/insider %", fmt_num(insiders, pct=True),
         rule("Promoter/insider %", insiders)),
    ]

    if financial:
        notes.append("Financial company (bank/NBFC/insurer): judge it on "
                      "P/B, ROE and ROA; industrial metrics are marked n/a.")

    # --- Quarterly staircase ------------------------------------------
    quarterly = build_quarterly_table(q_inc, q_cf, quarters)
    if quarterly is not None and len(quarterly):
        try:
            latest = pd.Timestamp(quarterly.attrs["latest"]).date()
            if (date.today() - latest).days > 200:
                notes.append(f"Latest quarter on Yahoo is "
                             f"{latest:%Y-%m} - quarterly data looks stale; "
                             f"check the company's exchange filings.")
        except (KeyError, TypeError, ValueError):
            pass
        if quarterly.attrs.get("gaps"):
            notes.append("Yahoo is missing some quarters; growth rates are "
                         "only shown where the comparison quarter exists.")

    meta = {"currency": currency, "market": market,
            "financial": financial, "notes": notes}
    return name, snapshot, quarterly, meta


def build_quarterly_table(q_inc, q_cf, quarters):
    """Income-statement staircase per quarter + growth rates.

    Growth is matched by date, not by row position: Yahoo sometimes skips
    quarters (common for Indian tickers), and a positional comparison
    would silently compare the wrong periods."""
    if q_inc is None or q_inc.empty:
        return None

    all_cols = sorted(q_inc.columns, reverse=True)   # newest first

    def get(labels, col):
        for label in labels:
            if label in q_inc.index:
                v = q_inc.at[label, col]
                if pd.notna(v):
                    return float(v)
        return None

    def revenue_at(col):
        return get(["Total Revenue", "Operating Revenue"], col) \
            if col is not None else None

    def growth(col, days_back):
        prev = find_period(all_cols, pd.Timestamp(col) -
                           timedelta(days=days_back))
        cur, old = revenue_at(col), revenue_at(prev)
        if cur is None or old is None:
            return None
        return safe_div(cur - old, abs(old))

    has_q_cf = q_cf is not None and not q_cf.empty
    rows = []
    gaps = False
    for i, col in enumerate(all_cols[:quarters]):
        period = col.strftime("%Y-%m") if hasattr(col, "strftime") else str(col)
        if i + 1 < len(all_cols) and find_period(
                [all_cols[i + 1]], pd.Timestamp(col) - timedelta(days=91)) \
                is None:
            gaps = True

        revenue = revenue_at(col)
        net = get(["Net Income", "Net Income Common Stockholders"], col)

        fcf_q = None
        capex_q = None
        if has_q_cf and col in q_cf.columns:
            for label in ["Free Cash Flow"]:
                if label in q_cf.index and pd.notna(q_cf.at[label, col]):
                    fcf_q = float(q_cf.at[label, col])
                    break
            for label in ["Capital Expenditure", "Capital Expenditures"]:
                if label in q_cf.index and pd.notna(q_cf.at[label, col]):
                    capex_q = abs(float(q_cf.at[label, col]))
                    break

        rows.append({
            "Quarter": period,
            "Revenue": revenue,
            "Gross profit": get(["Gross Profit"], col),
            "Operating profit": get(["Operating Income", "EBIT"], col),
            "Net income": net,
            "Free cash flow": fcf_q,
            "Capex": capex_q,
            "Net margin": safe_div(net, revenue),
            "Rev growth QoQ": growth(col, 91),
            "Rev growth YoY": growth(col, 365),
        })

    df = pd.DataFrame(rows)
    # Quarterly cash flow is rarely published for Indian companies; drop
    # the columns rather than show a wall of dashes.
    for c in ["Free cash flow", "Capex", "Gross profit"]:
        if df[c].isna().all():
            df = df.drop(columns=c)
    df.attrs["latest"] = all_cols[0]
    df.attrs["gaps"] = gaps
    return df


def format_quarterly(df, currency="USD"):
    disp = df.copy()
    for col in ["Revenue", "Gross profit", "Operating profit",
                "Net income", "Free cash flow", "Capex"]:
        if col in disp.columns:
            disp[col] = disp[col].map(
                lambda v: fmt_num(v, money=True, currency=currency))
    for col in ["Net margin", "Rev growth QoQ", "Rev growth YoY"]:
        disp[col] = disp[col].map(lambda v: fmt_num(v, pct=True))
    return disp


def print_table(df_or_rows, headers):
    if HAVE_TABULATE:
        print(tabulate(df_or_rows, headers=headers, tablefmt="rounded_grid"))
    else:
        print(pd.DataFrame(df_or_rows, columns=headers).to_string(index=False))


# ----------------------------------------------------------------------
# HTML report
# ----------------------------------------------------------------------

def assess_class(text):
    """Map an assessment string to a css severity class."""
    t = (text or "").lower()
    if not t or t == "no data" or t.startswith("n/a"):
        return "na"
    bad = ["warning", "losing", "destroying", "shrinking", "stretched",
           "big gap", "trap", "negative", "strain", "expensive even",
           "heavy"]
    warn = ["premium", "check", "pricey", "aggressive", "expensive",
            "mediocre", "slow", "gap -", "moderate", "thin", "adequate",
            "commodity", "breaks", "high -"]
    good = ["cheap", "strong", "healthy", "comfortable", "conservative",
            "honest", "solid", "very fast", "good", "fair", "reasonable",
            "typical", "exceptional", "room to grow", "average",
            "reinvests", "normal range", "below book", "decent"]
    for kw in bad:
        if kw in t:
            return "bad"
    for kw in warn:
        if kw in t:
            return "warn"
    for kw in good:
        if kw in t:
            return "good"
    return "na"


def build_html_report(results, quarters_requested, category_order,
                       ticker_category, title="Fundamental Analysis Report"):
    """results: list of (symbol, name, snapshot_rows, quarterly_df, meta)."""
    today = date.today().strftime("%B %d, %Y")
    esc = htmllib.escape
    currencies = {r[4]["currency"] for r in results}
    units = ""
    if "INR" in currencies:
        units = (" &middot; amounts in &#8377; (Cr = crore = 10 million, "
                 "L Cr = lakh crore)")

    css = """
    :root { color-scheme:light dark;
            --ink:#182430; --mut:#5c6b7a; --line:#dbe3ea; --bg:#f6f8fa;
            --card:#ffffff; --stripe:#fbfcfd; --rowhover:#eef2f6;
            --accent:#22384f; --accent-strong:#22384f;
            --good:#0d7a3f; --goodbg:#e3f4ea; --warn:#8a6100; --warnbg:#fdf3d7;
            --bad:#b02a1e; --badbg:#fde5e2; --nabg:#eef1f4;
            --shadow:0 2px 8px rgba(20,30,45,.16); --ambient:none;
            --glow-good:none; --glow-warn:none; --glow-bad:none; }
    @media (prefers-color-scheme:dark) {
      :root { --ink:#e8edf3; --mut:#8fa3b8; --line:#22334a; --bg:#0a121c;
               --card:#121d2b; --stripe:#101926; --rowhover:#182534;
               --accent:#4fa8de; --accent-strong:#16233a;
               --good:#5cdb9b; --goodbg:rgba(92,219,155,.14); --warn:#e8c765;
               --warnbg:rgba(232,199,101,.14); --bad:#ff8367;
               --badbg:rgba(255,131,103,.14); --nabg:#182534;
               --shadow:0 1px 2px rgba(0,0,0,.35), 0 10px 28px -12px rgba(0,0,0,.55);
               --ambient:radial-gradient(1100px 460px at 12% -8%, rgba(79,168,222,.14), transparent 60%),
                         radial-gradient(760px 380px at 100% 0%, rgba(232,199,101,.05), transparent 55%);
               --glow-good:0 0 0 1px rgba(92,219,155,.20), 0 0 14px -4px rgba(92,219,155,.55);
               --glow-warn:0 0 0 1px rgba(232,199,101,.20), 0 0 14px -4px rgba(232,199,101,.55);
               --glow-bad:0 0 0 1px rgba(255,131,103,.20), 0 0 14px -4px rgba(255,131,103,.55); }
    }
    :root[data-theme="dark"] {
      color-scheme:dark;
      --ink:#e8edf3; --mut:#8fa3b8; --line:#22334a; --bg:#0a121c;
      --card:#121d2b; --stripe:#101926; --rowhover:#182534;
      --accent:#4fa8de; --accent-strong:#16233a;
      --good:#5cdb9b; --goodbg:rgba(92,219,155,.14); --warn:#e8c765;
      --warnbg:rgba(232,199,101,.14); --bad:#ff8367;
      --badbg:rgba(255,131,103,.14); --nabg:#182534;
      --shadow:0 1px 2px rgba(0,0,0,.35), 0 10px 28px -12px rgba(0,0,0,.55);
      --ambient:radial-gradient(1100px 460px at 12% -8%, rgba(79,168,222,.14), transparent 60%),
                radial-gradient(760px 380px at 100% 0%, rgba(232,199,101,.05), transparent 55%);
      --glow-good:0 0 0 1px rgba(92,219,155,.20), 0 0 14px -4px rgba(92,219,155,.55);
      --glow-warn:0 0 0 1px rgba(232,199,101,.20), 0 0 14px -4px rgba(232,199,101,.55);
      --glow-bad:0 0 0 1px rgba(255,131,103,.20), 0 0 14px -4px rgba(255,131,103,.55);
    }
    :root[data-theme="light"] {
      color-scheme:light;
      --ink:#182430; --mut:#5c6b7a; --line:#dbe3ea; --bg:#f6f8fa;
      --card:#ffffff; --stripe:#fbfcfd; --rowhover:#eef2f6;
      --accent:#22384f; --accent-strong:#22384f;
      --good:#0d7a3f; --goodbg:#e3f4ea; --warn:#8a6100; --warnbg:#fdf3d7;
      --bad:#b02a1e; --badbg:#fde5e2; --nabg:#eef1f4;
      --shadow:0 2px 8px rgba(20,30,45,.16); --ambient:none;
      --glow-good:none; --glow-warn:none; --glow-bad:none;
    }
    * { box-sizing:border-box; }
    @media (prefers-reduced-motion:reduce) { * { transition:none !important; animation:none !important; } }
    body { font-family:Georgia,'Times New Roman',serif; color:var(--ink);
           background-color:var(--bg); background-image:var(--ambient);
           background-attachment:fixed; margin:0; padding:32px 20px;
           transition:background-color .25s ease, color .25s ease; }
    .wrap { max-width:1060px; margin:0 auto; position:relative; }
    h1 { font-size:26px; margin:0 0 4px; text-wrap:balance; }
    .sub { color:var(--mut); font-size:14px; margin-bottom:14px; }
    .accent-bar { height:3px; width:84px; border-radius:3px; margin:0 0 26px;
                  background:linear-gradient(90deg, var(--accent-strong), var(--accent)); }
    h2 { font-size:19px; margin:34px 0 10px; border-bottom:2px solid var(--accent);
         padding-bottom:5px; }
    h3 { font-size:15px; margin:26px 0 8px; color:var(--accent); }
    h4 { font-size:14.5px; margin:18px 0 6px; font-weight:bold; }
    h5 { font-size:11.5px; margin:14px 0 6px; color:var(--mut);
         font-family:Verdana,Arial,sans-serif; text-transform:uppercase;
         letter-spacing:.04em; font-weight:normal; }
    .theme-toggle { position:fixed; top:18px; right:18px; z-index:20;
         width:38px; height:38px; border-radius:50%; border:1px solid var(--line);
         background:var(--card); color:var(--accent); cursor:pointer;
         display:flex; align-items:center; justify-content:center;
         box-shadow:var(--shadow); transition:transform .15s ease, background-color .25s ease; }
    .theme-toggle:hover { transform:translateY(-1px) scale(1.05); }
    .theme-toggle:focus-visible { outline:2px solid var(--accent); outline-offset:2px; }
    .theme-toggle svg { width:18px; height:18px; }
    .icon-sun { display:none; }
    .icon-moon { display:block; }
    @media (prefers-color-scheme:dark) {
      .icon-sun { display:block; } .icon-moon { display:none; }
    }
    :root[data-theme="dark"] .icon-sun { display:block; }
    :root[data-theme="dark"] .icon-moon { display:none; }
    :root[data-theme="light"] .icon-sun { display:none; }
    :root[data-theme="light"] .icon-moon { display:block; }
    .toc-wrap { position:sticky; top:0; z-index:10; background:var(--bg);
                margin:0 0 30px; padding:14px 0 10px; border-bottom:1px solid var(--line);
                transition:background-color .25s ease, border-color .25s ease; }
    .toc { display:flex; flex-wrap:wrap; gap:8px; margin:0; padding:0;
           list-style:none; }
    .toc a { display:inline-block; padding:5px 12px; border-radius:14px;
             background:var(--card); border:1px solid var(--line);
             color:var(--accent); text-decoration:none;
             font-family:Verdana,Arial,sans-serif; font-size:12px;
             transition:transform .12s ease, background-color .2s ease,
                        color .2s ease, border-color .2s ease; }
    .toc a:hover { transform:translateY(-1px); border-color:var(--accent); }
    .toc a.active { background:var(--accent-strong); color:#fff;
                    border-color:var(--accent-strong); }
    .table-wrap { overflow-x:auto; margin-bottom:8px;
                  -webkit-overflow-scrolling:touch; }
    table { border-collapse:collapse; width:100%; background:var(--card);
            font-size:13.5px; }
    th { background:var(--accent-strong); color:#fff; text-align:left; padding:7px 10px;
         white-space:nowrap; font-family:Verdana,Arial,sans-serif;
         font-size:11.5px; letter-spacing:.03em; }
    td { border:1px solid var(--line); padding:6px 10px;
         transition:background-color .15s ease; }
    tr:nth-child(even) td { background:var(--stripe); }
    tr:hover td { background:var(--rowhover); }
    td.num { font-variant-numeric:tabular-nums; text-align:right;
             white-space:nowrap;
             font-family:'SF Mono',Menlo,Consolas,'Courier New',monospace;
             font-size:13px; }
    .tag { display:inline-block; padding:1px 8px; border-radius:9px;
           font-family:Verdana,Arial,sans-serif; font-size:10.5px;
           transition:box-shadow .25s ease; }
    .good { color:var(--good); background:var(--goodbg); }
    .warn { color:var(--warn); background:var(--warnbg); }
    .bad  { color:var(--bad);  background:var(--badbg); }
    .na   { color:var(--mut);  background:var(--nabg); }
    .tag.good { box-shadow:var(--glow-good); }
    .tag.warn { box-shadow:var(--glow-warn); }
    .tag.bad  { box-shadow:var(--glow-bad); }
    /* hover tooltips in the summary table */
    .tip { position:relative; cursor:help;
           border-bottom:1px dotted var(--mut); }
    .tip::after { content:attr(data-a); position:absolute; left:50%;
           bottom:130%; transform:translateX(-50%); white-space:nowrap;
           padding:4px 10px; border-radius:6px; font-size:11px;
           font-family:Verdana,Arial,sans-serif; opacity:0;
           pointer-events:none; transition:opacity .12s; z-index:5;
           box-shadow:var(--shadow); }
    .tip:hover::after { opacity:1; }
    .tip.good::after { color:#04170d; background:var(--good); }
    .tip.warn::after { color:#3a2c00; background:#f5c944; }
    .tip.bad::after  { color:#2a0a05; background:var(--bad); }
    .tip.na::after   { color:#fff; background:var(--mut); }
    .tip.good { border-bottom-color:var(--good); }
    .tip.warn { border-bottom-color:var(--warn); }
    .tip.bad  { border-bottom-color:var(--bad); }
    .note { color:var(--mut); font-size:12.5px; margin:6px 0 0; }
    .disclaimer { margin-top:36px; padding:12px 16px; border-left:4px solid
                  var(--accent); background:var(--card); color:var(--mut);
                  font-size:12.5px; }
    """

    toggle_svg = """
    <button id='theme-toggle' class='theme-toggle' type='button'
            aria-label='Toggle dark mode'>
      <svg class='icon-sun' viewBox='0 0 24 24' fill='none' stroke='currentColor'
           stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'>
        <circle cx='12' cy='12' r='4'></circle>
        <path d='M12 2v2M12 20v2M4.2 4.2l1.4 1.4M18.4 18.4l1.4 1.4M2 12h2M20 12h2M4.2 19.8l1.4-1.4M18.4 5.6l1.4-1.4'></path>
      </svg>
      <svg class='icon-moon' viewBox='0 0 24 24' fill='none' stroke='currentColor'
           stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'>
        <path d='M20 14.5A8 8 0 1 1 9.5 4a6.5 6.5 0 0 0 10.5 10.5Z'></path>
      </svg>
    </button>
    """

    parts = ["<!DOCTYPE html><html><head><meta charset='utf-8'>",
             "<meta name='viewport' content='width=device-width, "
             "initial-scale=1'>",
             f"<title>{esc(title)}</title>",
             f"<style>{css}</style></head><body><div class='wrap'>",
             toggle_svg,
             f"<h1>{esc(title)}</h1>",
             f"<p class='sub'>Generated {today} &middot; data: Yahoo Finance "
             f"{units} &middot; educational use only</p>",
             "<div class='accent-bar'></div>"]

    # ---- Group fetched results by category, preserving sheet order ----
    by_category = {}
    for r in results:
        cat = ticker_category.get(r[0], "Uncategorized")
        by_category.setdefault(cat, []).append(r)
    ordered_cats = [c for c in category_order if c in by_category]
    for c in by_category:
        if c not in ordered_cats:
            ordered_cats.append(c)
    multi_category = len(ordered_cats) > 1

    if multi_category:
        parts.append("<div class='toc-wrap'><ul class='toc'>")
        for cat in ordered_cats:
            parts.append(f"<li><a href='#sum-{slugify(cat)}'>{esc(cat)}</a>"
                         f"</li>")
        parts.append("</ul></div>")

    # ---- Summary comparison, one table per category ----
    parts.append("<h2>Summary — Side-by-side Comparison</h2>")
    for cat in ordered_cats:
        cat_results = by_category[cat]
        if multi_category:
            parts.append(f"<h3 id='sum-{slugify(cat)}'>{esc(cat)}</h3>")
        metrics = [m for m, _, _ in cat_results[0][2]]
        header = "".join(f"<th>{sym}</th>" for sym, *_ in cat_results)
        parts.append("<div class='table-wrap'>")
        parts.append(f"<table><tr><th>Metric</th>{header}</tr>")
        lookup = {sym: {m: (v, a) for m, v, a in snap}
                  for sym, _, snap, *_ in cat_results}
        for m in metrics:
            cells = []
            for sym, *_ in cat_results:
                v, a = lookup[sym].get(m, ("-", ""))
                if a:
                    cells.append(f"<td class='num'><span class='tip "
                                 f"{assess_class(a)}' data-a='{a}'>{v}"
                                 f"</span></td>")
                else:
                    cells.append(f"<td class='num'>{v}</td>")
            parts.append(f"<tr><td>{m}</td>{''.join(cells)}</tr>")
        parts.append("</table></div>")
    parts.append("<p class='note'>Hover over any underlined value to see "
                 "its assessment (green = favorable, amber = caution, "
                 "red = warning). Assessments are rule-of-thumb only; "
                 "always judge ratios against industry peers and the "
                 "company's own history.</p>")

    # ---- Per-company detail, grouped by category ----
    parts.append("<h2>Individual Company Analysis</h2>")
    for cat in ordered_cats:
        cat_results = by_category[cat]
        if multi_category:
            parts.append(f"<h3 id='det-{slugify(cat)}'>{esc(cat)}</h3>")
        for sym, name, snapshot, quarterly, meta in cat_results:
            parts.append(f"<h4>{esc(name)} ({sym})</h4>")
            for note in meta["notes"]:
                parts.append(f"<p class='note'>{esc(note)}</p>")
            parts.append("<h5>Fundamental snapshot</h5>")
            parts.append("<div class='table-wrap'>")
            parts.append("<table><tr><th>Metric</th><th>Value</th>"
                         "<th>Assessment</th></tr>")
            for m, v, a in snapshot:
                tag = (f"<span class='tag {assess_class(a)}'>{a}</span>"
                       if a else "")
                parts.append(f"<tr><td>{m}</td><td class='num'>{v}</td>"
                             f"<td>{tag}</td></tr>")
            parts.append("</table></div>")

            if quarterly is not None and len(quarterly):
                if len(quarterly) < quarters_requested:
                    parts.append(f"<p class='note'>Requested "
                                 f"{quarters_requested} quarters; only "
                                 f"{len(quarterly)} available (newly listed "
                                 f"company or Yahoo history limit).</p>")
                parts.append(f"<h5>Income statement staircase — last "
                             f"{len(quarterly)} quarters (newest first)</h5>")
                disp = format_quarterly(quarterly, meta["currency"])
                cols = list(disp.columns)
                parts.append("<div class='table-wrap'>")
                parts.append("<table><tr>" +
                             "".join(f"<th>{c}</th>" for c in cols) + "</tr>")
                for _, row in disp.iterrows():
                    tds = [f"<td>{row[cols[0]]}</td>"]
                    tds += [f"<td class='num'>{row[c]}</td>" for c in cols[1:]]
                    parts.append("<tr>" + "".join(tds) + "</tr>")
                parts.append("</table></div>")

    parts.append("<div class='disclaimer'>Educational tool only. Data "
                 "quality depends on Yahoo Finance and can lag or contain "
                 "errors, especially right after earnings. Ratios always "
                 "need context (industry, cycle, growth). Not investment "
                 "advice.</div>")
    parts.append("</div>")
    parts.append("""
    <script>
    (function () {
      var root = document.documentElement;
      var KEY = 'far-theme';
      var btn = document.getElementById('theme-toggle');

      function isDark() {
        var explicit = root.getAttribute('data-theme');
        if (explicit) return explicit === 'dark';
        return window.matchMedia('(prefers-color-scheme: dark)').matches;
      }
      function apply(theme) {
        if (theme) { root.setAttribute('data-theme', theme); }
        else { root.removeAttribute('data-theme'); }
      }

      apply(localStorage.getItem(KEY));
      if (btn) {
        btn.addEventListener('click', function () {
          var next = isDark() ? 'light' : 'dark';
          localStorage.setItem(KEY, next);
          apply(next);
        });
      }

      // Highlight the active category pill as its summary table scrolls by.
      var links = document.querySelectorAll('.toc a');
      if (links.length && 'IntersectionObserver' in window) {
        var map = {};
        links.forEach(function (a) { map[a.getAttribute('href').slice(1)] = a; });
        var headers = Object.keys(map)
          .map(function (id) { return document.getElementById(id); })
          .filter(Boolean);
        var observer = new IntersectionObserver(function (entries) {
          entries.forEach(function (entry) {
            if (!entry.isIntersecting) return;
            links.forEach(function (l) { l.classList.remove('active'); });
            map[entry.target.id].classList.add('active');
          });
        }, { rootMargin: '-15% 0px -75% 0px', threshold: 0 });
        headers.forEach(function (h) { observer.observe(h); });
      }
    })();
    </script>
    """)
    parts.append("</body></html>")
    return "\n".join(parts)


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Fundamental analysis from Yahoo Finance data. "
                    "Tickers are read from a watchlist file.")
    parser.add_argument("--file", default="watchlist.xlsx", metavar="FILE",
                        help="Watchlist file (default: watchlist.xlsx). An "
                             ".xlsx file needs 'Category' and 'Ticker' "
                             "columns; a .txt file has one ticker per line "
                             "(# lines ignored) and is treated as a single "
                             "unnamed category")
    parser.add_argument("--quarters", type=int, default=4,
                        help="Number of quarters of history (default 4, "
                             "Yahoo usually provides up to ~5-8)")
    parser.add_argument("--csv", metavar="FILE",
                        help="Save a one-time snapshot comparison to a CSV "
                             "file (overwrites the file each run)")
    parser.add_argument("--journal", metavar="FILE",
                        help="Append today's snapshot as new rows to a "
                             "growing CSV journal (keeps all history)")
    parser.add_argument("--note", default="",
                        help="Optional note stored with journal entries, "
                             "e.g. --note \"bought 2 shares, AI thesis\"")
    parser.add_argument("--html", default="index.html", metavar="FILE",
                        help="HTML report output file (default: "
                             "index.html); summary comparison on top, "
                             "then per-company detail")
    parser.add_argument("--title", default="Fundamental Analysis Report",
                        help="Report heading, e.g. --title \"Nifty 50\"")
    parser.add_argument("--delay", type=float, default=1.0, metavar="SEC",
                        help="Pause between tickers to avoid Yahoo rate "
                             "limits (default 1.0)")
    parser.add_argument("--retries", type=int, default=3,
                        help="Attempts per ticker before giving up, with "
                             "exponential backoff (default 3)")
    args = parser.parse_args()

    # Read tickers (and categories, for .xlsx) from the watchlist file
    if not os.path.exists(args.file):
        sys.exit(f"Watchlist file '{args.file}' not found. Create an "
                 f".xlsx with 'Category' and 'Ticker' columns, or a .txt "
                 f"file with one ticker per line, e.g.:\n  NVDA\n  AVGO\n  AAPL")
    tickers, category_order, ticker_category = read_watchlist(args.file)
    if not tickers:
        sys.exit(f"'{args.file}' contains no tickers.")

    all_snapshots = {}
    results = []

    failed = []
    for n, symbol in enumerate(tickers):
        if n and args.delay > 0:
            time.sleep(args.delay)
        print(f"[{n + 1}/{len(tickers)}] Fetching {symbol}...", end=" ",
              flush=True)
        outcome = None
        for attempt in range(1, max(args.retries, 1) + 1):
            try:
                outcome = analyze_ticker(symbol, args.quarters)
                break
            except Exception as exc:
                if attempt >= args.retries:
                    print(f"FAILED ({exc})")
                else:
                    wait = 2 ** attempt
                    print(f"retry in {wait}s ({exc})...", end=" ",
                          flush=True)
                    time.sleep(wait)
        if outcome is None:
            failed.append(symbol)
            continue
        name, snapshot, quarterly, meta = outcome

        nq = len(quarterly) if quarterly is not None else 0
        extra = ""
        if nq and nq < args.quarters:
            extra = (f" (only {nq}/{args.quarters} quarters available - "
                     f"newly listed or Yahoo history limit)")
        print(f"ok - {name}, {nq} quarters{extra}")

        all_snapshots[symbol] = {m: v for m, v, _ in snapshot}
        results.append((symbol, name, snapshot, quarterly, meta))

    if not results:
        sys.exit("No data fetched for any ticker.")
    if failed:
        print(f"\n{len(failed)} ticker(s) failed: {', '.join(failed)}")

    if args.csv and all_snapshots:
        pd.DataFrame(all_snapshots).to_csv(args.csv)
        print(f"\nSaved comparison to {args.csv}")

    if args.journal and all_snapshots:
        today = date.today().isoformat()
        rows = []
        for symbol, metrics in all_snapshots.items():
            row = {"Date": today, "Ticker": symbol}
            row.update(metrics)
            row["Note"] = args.note
            rows.append(row)
        journal_df = pd.DataFrame(rows)
        file_exists = os.path.exists(args.journal)
        journal_df.to_csv(args.journal, mode="a", index=False,
                          header=not file_exists)
        print(f"\nAppended {len(rows)} entr"
              f"{'y' if len(rows) == 1 else 'ies'} to {args.journal}")

    if args.html and results:
        html = build_html_report(results, args.quarters, category_order,
                                 ticker_category, args.title)
        with open(args.html, "w", encoding="utf-8") as f:
            f.write(html)
        print(f"Report written to {args.html} - open it in a browser.")

    print("Note: educational tool only - not investment advice.")


if __name__ == "__main__":
    main()
