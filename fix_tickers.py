#!/usr/bin/env python3
"""
Normalizes ticker symbols in a Ghostfolio import JSON from XTB internal format
to Yahoo Finance format.

XTB exchange code → Yahoo Finance suffix:
  .PL  → .WA   (Warsaw Stock Exchange / GPW)
  .US  → ""    (NYSE/NASDAQ - no suffix needed)
  .NL  → .AS   (Euronext Amsterdam)
  .UK  → .L    (London Stock Exchange)
  .FR  → .PA   (Euronext Paris)
  .IT  → .MI   (Borsa Italiana / Milan)
  .ES  → .MC   (Bolsa de Madrid)
  .PT  → .LS   (Euronext Lisbon)
  .BE  → .BR   (Euronext Brussels)
  .DE  → .DE   (XETRA - unchanged)
  .HK  → .HK   (Hong Kong - unchanged)
  .JP  → .T    (Tokyo)
  .CN  → .SS   (Shanghai) / .SZ (Shenzhen)

Usage: python3 fix_tickers.py [input.json] [--output output.json]
"""
import json
import re
import argparse
from pathlib import Path

# Map XTB exchange suffix → Yahoo Finance suffix
XTB_TO_YAHOO = {
    ".PL": ".WA",   # Warsaw Stock Exchange
    ".US": "",      # NYSE / NASDAQ - no suffix
    ".NL": ".AS",   # Euronext Amsterdam
    ".UK": ".L",    # London Stock Exchange
    ".FR": ".PA",   # Euronext Paris
    ".IT": ".MI",   # Borsa Italiana
    ".ES": ".MC",   # Bolsa de Madrid
    ".PT": ".LS",   # Euronext Lisbon
    ".BE": ".BR",   # Euronext Brussels
    ".JP": ".T",    # Tokyo Stock Exchange
    # No change needed: .DE .HK .L .AS .WA etc.
}

# Tickers that are already in correct Yahoo format (don't touch them)
# Pattern: known Yahoo suffixes that should NOT be re-mapped
YAHOO_SUFFIXES = {".WA", ".AS", ".L", ".PA", ".MI", ".DE", ".T", ".BR", ".LS", ".MC"}


def normalize_ticker(symbol: str) -> str:
    """Convert XTB-format ticker to Yahoo Finance ticker."""
    if not symbol or symbol.startswith("_"):
        return symbol  # pseudo-symbols like _INTEREST_PLN — leave as-is

    # Check if it already has a known Yahoo suffix (already correct)
    for sfx in YAHOO_SUFFIXES:
        if symbol.endswith(sfx):
            return symbol

    # Try to match XTB suffix
    m = re.match(r'^([A-Z0-9\-]+)(\.[A-Z]{2,3})$', symbol)
    if m:
        base, suffix = m.group(1), m.group(2)
        if suffix in XTB_TO_YAHOO:
            yahoo_suffix = XTB_TO_YAHOO[suffix]
            return base + yahoo_suffix  # e.g. "ALE" + ".WA" or "META" + ""

    # No XTB suffix found — return unchanged (e.g. pure US tickers: MSFT, AAPL)
    return symbol


def main():
    parser = argparse.ArgumentParser(description="Fix XTB ticker formats for Ghostfolio/Yahoo Finance.")
    parser.add_argument("input", nargs="?", default="ghostfolio_import.json")
    parser.add_argument("--output", "-o", default=None,
                        help="Output file (default: overwrite input)")
    args = parser.parse_args()

    in_path = Path(args.input)
    out_path = Path(args.output) if args.output else in_path

    data = json.loads(in_path.read_text(encoding="utf-8"))
    activities = data["activities"]

    changed = 0
    ticker_map: dict[str, str] = {}

    for act in activities:
        orig = act.get("symbol", "")
        fixed = normalize_ticker(orig)
        if fixed != orig:
            ticker_map[orig] = fixed
            act["symbol"] = fixed
            changed += 1

    out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Fixed {changed} activities in {out_path.name}")
    if ticker_map:
        print("\nTicker conversions applied:")
        for old, new in sorted(set(ticker_map.items())):
            print(f"  {old:20s} → {new}")


if __name__ == "__main__":
    main()
