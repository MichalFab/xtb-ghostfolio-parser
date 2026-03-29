#!/usr/bin/env python3
"""
XTB New Format → Ghostfolio JSON Converter
===========================================
Converts XTB XLSX exports (new 2025+ format with 'Cash Operations' sheet)
to a Ghostfolio-compatible JSON import file.

Supported XTB transaction types:
  Stock purchase        → BUY
  Stock sell            → SELL
  Dividend              → DIVIDEND
  Withholding tax       → FEE
  Free funds interest   → INTEREST
  Free funds interest tax → FEE
  Custody fee / SEC fee → FEE
  Deposit / Withdrawal  → SKIPPED (cash-only, add manually in Ghostfolio)
  Rights issue / Fractional shares → DIVIDEND
  Close trade / Swap / Total → SKIPPED (CFD)

Usage:
    python3 convert_xtb_to_ghostfolio.py [--output FILE] [FILE1.xlsx FILE2.xlsx ...]

If no files given, all *.xlsx files in subdirectories are discovered automatically.
Output defaults to ghostfolio_import.json in the current directory.
"""

import sys
import re
import json
import argparse
from datetime import datetime, timezone
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl required. Install with: pip3 install openpyxl")
    sys.exit(1)


# ---------------------------------------------------------------------------
# SYMBOL MAPPING
# Maps XTB instrument name → Yahoo Finance ticker.
# For dividends/taxes the ticker is extracted automatically from the comment
# (e.g. "FB.US USD 0.5250/ SHR" → auto-normalised to "META").
# This dict covers BUY/SELL entries where the comment has no ticker.
# ---------------------------------------------------------------------------
SYMBOL_MAPPING: dict[str, str] = {
    # ─── ETFs ────────────────────────────────────────────────────────────────
    "Core MSCI World":                  "IWDA.AS",
    "Core S&P 500":                     "CSPX.L",
    "Nasdaq-100":                       "CNDX.L",
    "NASDAQ 100":                       "CNDX.L",
    "S&P 500":                          "CSPX.L",
    "MSCI ACWI":                        "ACWI",
    "Core MSCI EM IMI":                 "EIMI.L",
    "Core Global Aggregate Bond":       "AGGG.L",
    "Treasury Bond 20+yr":              "TLT",
    "STOXX Europe 600 Travel & Leis":   "EXV3.DE",

    # ─── US Stocks ───────────────────────────────────────────────────────────
    "Amazon":               "AMZN",
    "Apple":                "AAPL",
    "Alphabet":             "GOOGL",
    "Alphabet A":           "GOOGL",
    "Alphabet C":           "GOOG",
    "Meta":                 "META",
    "Facebook":             "META",
    "Microsoft":            "MSFT",
    "Netflix":              "NFLX",
    "Nvidia":               "NVDA",
    "Tesla":                "TSLA",
    "Walt Disney":          "DIS",
    "Sea":                  "SE",
    "PayPal":               "PYPL",
    "Snap":                 "SNAP",
    "Sabre":                "SABR",
    "Shopify":              "SHOP",
    "Palantir":             "PLTR",
    "AMD":                  "AMD",
    "Intel":                "INTC",
    "Salesforce":           "CRM",
    "Block":                "SQ",
    "Airbnb":               "ABNB",
    "Uber":                 "UBER",
    "Lyft":                 "LYFT",
    "Coinbase":             "COIN",
    "Rivian":               "RIVN",
    "Lucid":                "LCID",
    "Robinhood":            "HOOD",
    "Affirm":               "AFRM",
    "Twilio":               "TWLO",
    "Datadog":              "DDOG",
    "Snowflake":            "SNOW",
    "Cloudflare":           "NET",
    "CrowdStrike":          "CRWD",
    "Roblox":               "RBLX",
    "Unity":                "U",
    "Zoom":                 "ZM",
    "Peloton":              "PTON",
    "Warner Bros":          "WBD",
    "AT&T":                 "T",
    "Verizon":              "VZ",
    "Ford":                 "F",
    "General Motors":       "GM",
    "Boeing":               "BA",
    "Lockheed Martin":      "LMT",
    "Raytheon":             "RTX",
    "ExxonMobil":           "XOM",
    "Chevron":              "CVX",
    "Johnson & Johnson":    "JNJ",
    "Pfizer":               "PFE",
    "Moderna":              "MRNA",
    "BioNTech":             "BNTX",
    "JPMorgan":             "JPM",
    "Goldman Sachs":        "GS",
    "Bank of America":      "BAC",
    "Visa":                 "V",
    "Mastercard":           "MA",
    "Berkshire Hathaway B": "BRK-B",
    "Energy Fuels":         "UUUU",
    "Natural Gas":          "UNG",
    "Take-Two Interactive": "TTWO",

    # ─── European Stocks ─────────────────────────────────────────────────────
    "TUI":              "TUI1.DE",   # XETRA (Yahoo uses TUI1.DE)
    "ASML":             "ASML.AS",  # Euronext Amsterdam
    "SAP":              "SAP.DE",
    "Volkswagen":       "VOW3.DE",
    "BMW":              "BMW.DE",
    "Mercedes-Benz":    "MBG.DE",
    "Siemens":          "SIE.DE",
    "Airbus":           "AIR.PA",
    "LVMH":             "MC.PA",
    "L'Oreal":          "OR.PA",
    "Stellantis":       "STLAM.MI",
    "Unilever":         "ULVR.L",
    "Shell":            "SHEL.L",
    "BP":               "BP.L",
    "HSBC":             "HSBA.L",
    "Barclays":         "BARC.L",
    "Rolls-Royce":      "RR.L",
    "Ferrari":          "RACE",
    "Wizz Air":         "WIZZ.L",

    # ─── Polish ETFs / Indices ────────────────────────────────────────────────
    "WIG20TR":          "WIG20TR.WA",
    "sWIG80TR":         "SWIG80TR.WA",

    # ─── Polish Stocks (WSE) — Yahoo uses .WA suffix ─────────────────────────
    "Apator":           "APT.WA",
    "SFD":              "SFD.WA",
    "Dino":             "DNP.WA",
    "Pepco":            "PCO.WA",
    "XTB":              "XTB.WA",
    "PKN Orlen":        "PKN.WA",
    "KGHM":             "KGH.WA",
    "PGE":              "PGE.WA",
    "PKO BP":           "PKO.WA",
    "Pekao":            "PEO.WA",
    "mBank":            "MBK.WA",
    "Allegro":          "ALE.WA",
    "CD Projekt":       "CDR.WA",
    "LPP":              "LPP.WA",
    "CCC":              "CCC.WA",
    "Santander Bank Polska": "SPL.WA",
}

# XTB exchange suffix → Yahoo Finance suffix
XTB_TO_YAHOO_SUFFIX = {
    ".PL": ".WA",   # Warsaw Stock Exchange
    ".US": "",      # NYSE/NASDAQ — no suffix
    ".NL": ".AS",   # Euronext Amsterdam
    ".UK": ".L",    # London Stock Exchange
    ".FR": ".PA",   # Euronext Paris
    ".IT": ".MI",   # Borsa Italiana
    ".ES": ".MC",   # Bolsa de Madrid
    ".PT": ".LS",   # Euronext Lisbon
    ".BE": ".BR",   # Euronext Brussels
    ".JP": ".T",    # Tokyo
}

# Specific ticker overrides (XTB ticker → Yahoo ticker)
TICKER_OVERRIDES = {
    "TUI.DE":     "TUI1.DE",   # TUI on XETRA
    "FB":         "META",      # Facebook rebranded
    "FB.US":      "META",
    "ASML.NL":    "ASML.AS",
    "ASML.US":    "ASML",
    "SXTPEX.DE":  "EXV3.DE",   # STOXX Europe 600 Travel & Leisure ETF (XTB internal → Yahoo)
}

SKIP_TYPES = {"Close trade", "Swap", "Total"}
CASH_ONLY_TYPES = {"Deposit", "Withdrawal"}
INTEREST_TYPES = {"Free funds interest"}
INTEREST_TAX_TYPES = {"Free funds interest tax"}
FEE_TYPES = {"Custody fee", "SEC fee"}


def normalize_ticker(symbol: str) -> str:
    """Convert XTB-format ticker to Yahoo Finance ticker."""
    if not symbol or symbol.startswith("_"):
        return symbol
    # Specific overrides first
    if symbol in TICKER_OVERRIDES:
        return TICKER_OVERRIDES[symbol]
    # Try XTB exchange suffix mapping
    m = re.match(r'^([A-Z0-9\-]+)(\.[A-Z]{2,3})$', symbol)
    if m:
        base, suffix = m.group(1), m.group(2)
        if suffix in XTB_TO_YAHOO_SUFFIX:
            return base + XTB_TO_YAHOO_SUFFIX[suffix]
    return symbol


def extract_currency_from_filename(path: Path) -> str | None:
    name = path.stem.upper()
    for cur in ("PLN", "USD", "EUR", "GBP", "CHF", "CZK"):
        if name.startswith(cur + "_") or name.endswith("_" + cur):
            return cur
    return None


def extract_ticker_from_comment(comment: str) -> str:
    """Extract and normalize ticker from dividend/WHT comments like 'FB.US USD 0.5250/ SHR'."""
    if not comment:
        return ""
    first_token = comment.strip().split()[0]
    if re.match(r'^[A-Z0-9]+\.[A-Z]+\d*$', first_token):
        return normalize_ticker(first_token)
    return ""


def parse_open_close_comment(comment: str) -> tuple[float, float] | None:
    """
    Parse (shares, unit_price) from OPEN/CLOSE BUY comment.
      'OPEN BUY 28 @ 124.440'       → (28.0, 124.44)
      'OPEN BUY 15/20 @ 80.20'      → (15.0, 80.20)  partial fill
      'CLOSE BUY 5 @ 90.91'         → (5.0, 90.91)
      'CLOSE BUY 3/3.7267 @ 109.63' → (3.0, 109.63)
    """
    m = re.match(
        r'(?:OPEN|CLOSE) BUY\s+([\d.]+)(?:/[\d.]+)?\s*@\s*([\d.]+)',
        comment, re.IGNORECASE,
    )
    return (float(m.group(1)), float(m.group(2))) if m else None


def process_file(xlsx_path: Path) -> list[dict]:
    activities: list[dict] = []
    unmapped: set[str] = set()

    wb = openpyxl.load_workbook(xlsx_path)
    if "Cash Operations" not in wb.sheetnames:
        print(f"  ⚠  Skipping {xlsx_path.name}: no 'Cash Operations' sheet")
        return []

    ws = wb["Cash Operations"]

    currency = extract_currency_from_filename(xlsx_path)
    if not currency:
        for row in ws.iter_rows(min_row=1, max_row=4, values_only=True):
            for val in row:
                if isinstance(val, str) and val.upper() in ("PLN", "USD", "EUR", "GBP", "CHF"):
                    currency = val.upper()
                    break
    currency = currency or "USD"
    print(f"  Currency: {currency}")

    rows = list(ws.iter_rows(values_only=True))
    header_idx = next(
        (i for i, row in enumerate(rows) if row and str(row[0]).strip().lower() == "type"),
        None
    )
    if header_idx is None:
        print(f"  ⚠  Header not found in {xlsx_path.name}")
        return []

    COL_TYPE, COL_INSTRUMENT, COL_TIME = 0, 1, 2
    COL_AMOUNT, COL_ID, COL_COMMENT = 3, 4, 5

    for row in rows[header_idx + 1:]:
        if not row or row[COL_TYPE] is None:
            continue
        xtb_type = str(row[COL_TYPE] or "").strip()
        if not xtb_type or xtb_type in SKIP_TYPES:
            continue

        instrument = str(row[COL_INSTRUMENT] or "").strip()
        time_val   = row[COL_TIME]
        amount     = row[COL_AMOUNT]
        tx_id      = str(row[COL_ID] or "").strip()
        comment    = str(row[COL_COMMENT] or "").strip()

        # Parse datetime
        if isinstance(time_val, datetime):
            dt = time_val.replace(tzinfo=timezone.utc)
        elif isinstance(time_val, str):
            try:
                dt = datetime.fromisoformat(time_val).replace(tzinfo=timezone.utc)
            except ValueError:
                dt = datetime.now(timezone.utc)
        else:
            dt = datetime.now(timezone.utc)

        date_str   = dt.strftime("%Y-%m-%dT%H:%M:%S.000Z")
        abs_amount = abs(float(amount)) if amount is not None else 0.0

        # ── Deposits / Withdrawals ─────────────────────────────────────────
        if xtb_type in CASH_ONLY_TYPES:
            print(f"    ℹ  Skipped {xtb_type} {abs_amount} {currency} on {date_str[:10]}")
            continue

        # ── BUY ───────────────────────────────────────────────────────────
        if xtb_type == "Stock purchase":
            parsed = parse_open_close_comment(comment)
            shares, unit_price = parsed if parsed else (1.0, abs_amount)
            if not parsed:
                print(f"    ⚠  Cannot parse BUY comment: {comment!r}")
            symbol = SYMBOL_MAPPING.get(instrument)
            if not symbol:
                symbol = instrument
                unmapped.add(instrument)
            else:
                symbol = normalize_ticker(symbol)
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "YAHOO", "date": date_str,
                "fee": 0, "quantity": shares, "symbol": symbol,
                "type": "BUY", "unitPrice": unit_price,
            })

        # ── SELL ──────────────────────────────────────────────────────────
        elif xtb_type == "Stock sell":
            parsed = parse_open_close_comment(comment)
            shares, unit_price = parsed if parsed else (1.0, abs_amount)
            if not parsed:
                print(f"    ⚠  Cannot parse SELL comment: {comment!r}")
            symbol = SYMBOL_MAPPING.get(instrument)
            if not symbol:
                symbol = instrument
                unmapped.add(instrument)
            else:
                symbol = normalize_ticker(symbol)
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "YAHOO", "date": date_str,
                "fee": 0, "quantity": shares, "symbol": symbol,
                "type": "SELL", "unitPrice": unit_price,
            })

        # ── DIVIDEND ──────────────────────────────────────────────────────
        elif xtb_type in ("Dividend", "Rights issue", "Fractional shares"):
            ticker = extract_ticker_from_comment(comment) or \
                     normalize_ticker(SYMBOL_MAPPING.get(instrument, instrument))
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "YAHOO", "date": date_str,
                "fee": 0, "quantity": 1, "symbol": ticker,
                "type": "DIVIDEND", "unitPrice": abs_amount,
            })

        # ── TAX → FEE ─────────────────────────────────────────────────────
        elif xtb_type == "Withholding tax":
            ticker = extract_ticker_from_comment(comment) or \
                     normalize_ticker(SYMBOL_MAPPING.get(instrument, instrument))
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "YAHOO", "date": date_str,
                "fee": abs_amount, "quantity": 1, "symbol": ticker,
                "type": "FEE", "unitPrice": 0,
            })

        # ── INTEREST ──────────────────────────────────────────────────────
        elif xtb_type in INTEREST_TYPES:
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "MANUAL", "date": date_str,
                "fee": 0, "quantity": 1, "symbol": f"_INTEREST_{currency}",
                "type": "INTEREST", "unitPrice": abs_amount,
            })

        # ── INTEREST TAX → FEE ────────────────────────────────────────────
        elif xtb_type in INTEREST_TAX_TYPES:
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "MANUAL", "date": date_str,
                "fee": abs_amount, "quantity": 1, "symbol": f"_INTEREST_{currency}",
                "type": "FEE", "unitPrice": 0,
            })

        # ── CUSTODY / SEC FEE ─────────────────────────────────────────────
        elif xtb_type in FEE_TYPES:
            activities.append({
                "accountId": "", "comment": f"[{tx_id}] {comment}",
                "currency": currency, "dataSource": "MANUAL", "date": date_str,
                "fee": abs_amount, "quantity": 1, "symbol": f"_FEE_{currency}",
                "type": "FEE", "unitPrice": 0,
            })

        else:
            print(f"    ℹ  Unknown type (skipped): {xtb_type!r} | {instrument!r}")

    if unmapped:
        print(f"  ⚠  Unmapped instruments — add to SYMBOL_MAPPING:")
        for name in sorted(unmapped):
            print(f"       {name!r}")

    return activities


def main():
    parser = argparse.ArgumentParser(
        description="Convert XTB XLSX exports (new format) to Ghostfolio JSON."
    )
    parser.add_argument("files", nargs="*",
                        help="XLSX file(s). If omitted, all *.xlsx in subdirs are used.")
    parser.add_argument("--output", "-o", default="ghostfolio_import.json")
    args = parser.parse_args()

    xlsx_files = [Path(f) for f in args.files] if args.files else \
                 sorted(Path(".").rglob("*.xlsx"))

    if not xlsx_files:
        print("No XLSX files found.")
        sys.exit(1)

    all_activities: list[dict] = []
    for f in xlsx_files:
        if not f.exists():
            print(f"WARNING: File not found: {f}")
            continue
        print(f"\n📂 Processing: {f}")
        acts = process_file(f)
        all_activities.extend(acts)
        print(f"   → {len(acts)} activities")

    # Sort by date, deduplicate by transaction ID
    all_activities.sort(key=lambda a: a["date"])
    seen_ids: set[str] = set()
    deduped: list[dict] = []
    for act in all_activities:
        m = re.match(r'^\[(\d+)\]', act.get("comment", ""))
        tx_id = m.group(1) if m else None
        if tx_id and tx_id in seen_ids:
            continue
        if tx_id:
            seen_ids.add(tx_id)
        deduped.append(act)

    output = {
        "meta": {
            "date": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z"),
            "device": "xtb-converter",
            "version": 2,
        },
        "activities": deduped,
    }

    out_path = Path(args.output)
    out_path.write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"\n✅ Done! {len(deduped)} activities → {out_path}")
    from collections import Counter
    for t, c in sorted(Counter(a["type"] for a in deduped).items()):
        print(f"   {t:12s}: {c}")


if __name__ == "__main__":
    main()
