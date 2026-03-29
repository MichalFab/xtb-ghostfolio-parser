#!/usr/bin/env python3
"""
XTB Export → Portfolio Performance CSV Converter
=================================================
Converts XTB XLSX exports to a single CSV file importable in Portfolio Performance.
Based directly on the logic from the XTB_convert_script.ps1 reference.

Usage:
    python3 convert_xtb_to_pp.py [file1.xlsx file2.xlsx ...] [--output-dir DIR]

If no files are specified, all .xlsx files in the current directory are processed.
"""

import sys
import os
import csv
import argparse
from datetime import datetime
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl is required. Install with: pip3 install openpyxl")
    sys.exit(1)


def get_account_currency(ws) -> str:
    """Extract account currency from row 6, col 6 of CASH OPERATION HISTORY."""
    try:
        # 1-based indexing for openpyxl
        # PS1: (Import-Excel ... -StartRow 6).P6[0]
        # In the file, row 6 (index 5) has: ['', '', '', 'Name', 'Account', 'Currency', ...]
        # Actually row 6 in openpyxl is index 6 if 1-based. Let's just scan rows 5-8 for currency string.
        for row in ws.iter_rows(min_row=5, max_row=8, values_only=True):
            non_none = [v for v in row if v is not None and v != ""]
            for v in non_none:
                if isinstance(v, str) and v.upper() in ("PLN", "USD", "EUR", "GBP", "CHF"):
                    return v.upper()
    except Exception:
        pass
    return "EUR" # default fallback


def clean_ticker(symbol: str) -> str:
    """Return the raw symbol (in PS1 they didn't trim the .US, but it's good practice for PP)."""
    if not symbol:
        return ""
    return symbol


def process_file(xlsx_path: Path, output_dir: Path):
    print(f"\nProcessing: {xlsx_path.name}")
    wb = openpyxl.load_workbook(xlsx_path)

    if "CASH OPERATION HISTORY" not in wb.sheetnames:
        print(f"  Skipping: No 'CASH OPERATION HISTORY' sheet found.")
        return

    ws = wb["CASH OPERATION HISTORY"]
    file_currency = get_account_currency(ws)
    print(f"  Currency detected: {file_currency}")

    # PS1 Logic: start reading data from row 12 (after headers at row 11)
    # The header in CASH OPERATION HISTORY is: ID, Type, Time, Comment, Symbol, Amount
    # We will locate the header row dynamically to be safe
    header_idx = -1
    rows = list(ws.iter_rows(values_only=True))
    for i, row in enumerate(rows):
        # Look for "ID" and "Type"
        text_vals = [str(v).lower() for v in row if v and isinstance(v, str)]
        if "id" in text_vals and "type" in text_vals and "comment" in text_vals:
            header_idx = i
            break

    if header_idx == -1:
        print("  Error: Could not find header row in CASH OPERATION HISTORY")
        return

    # Map column names to their indices exactly
    headers = [str(v).strip() if v else "" for v in rows[header_idx]]
    col_map = {name: idx for idx, name in enumerate(headers) if name}
    
    # Required columns
    col_id = col_map.get("ID")
    col_type = col_map.get("Type")
    col_time = col_map.get("Time")
    col_comment = col_map.get("Comment")
    col_symbol = col_map.get("Symbol")
    col_amount = col_map.get("Amount")

    if None in (col_type, col_time, col_comment, col_amount):
        print("  Error: Missing required columns in CASH OPERATION HISTORY")
        return

    csv_rows = []
    
    for row in rows[header_idx + 1:]:
        if not row or all(v is None or v == "" for v in row):
            continue
            
        # Stop at summary row
        if str(row[col_id]).lower() in ("total", "sum") or str(row[col_type]).lower() == "sum":
            break

        xtb_type = str(row[col_type] or "").strip()
        time_val = row[col_time]
        comment = str(row[col_comment] or "").strip()
        symbol = str(row[col_symbol] or "").strip()
        amount = row[col_amount]

        # skip line (duplicity)
        if "close trade" in xtb_type.lower() or "profit of position" in comment.lower():
            continue

        # Format datetime
        date_str = ""
        time_str = ""
        if isinstance(time_val, datetime):
            date_str = time_val.strftime("%Y-%m-%d")
            time_str = time_val.strftime("%H:%M")
        elif isinstance(time_val, str) and " " in time_val:
            parts = time_val.split(" ")
            date_str = parts[0]
            if len(parts) > 1:
                time_str = parts[1]

        # Map XTB type to Portfolio Performance Type
        xtb_lower = xtb_type.lower()
        pp_type = "Deposit"  # fallback
        if "deposit" in xtb_lower:
            pp_type = "Deposit"
        elif "withdrawal" in xtb_lower:
            pp_type = "Removal"
        elif "purchase" in xtb_lower or "open buy" in comment.upper():
            pp_type = "Buy"
        elif "sale" in xtb_lower or "close buy" in comment.upper():
            pp_type = "Sell"
        elif "divident" in xtb_lower or "dividend" in xtb_lower:
            pp_type = "Dividend"
        elif "tax" in xtb_lower:
            pp_type = "Taxes"
        elif "interest" in xtb_lower:
            pp_type = "Interest"
        elif "fee" in xtb_lower or "commission" in xtb_lower:
            pp_type = "Fees"
        elif "transfer" in xtb_lower:
            if amount and float(amount) > 0:
                pp_type = "Transfer (Inbound)"
            else:
                pp_type = "Transfer (Outbound)"
        else:
            if amount and float(amount) >= 0:
                pp_type = "Deposit"
            else:
                pp_type = "Removal"
        
        shares = ""
        gross_amount = ""
        value = amount if amount is not None else 0.0

        if "OPEN BUY" in comment or "CLOSE BUY" in comment:
            # e.g., "OPEN BUY 122/142 @ 3.620" or "OPEN BUY 60 @ 26.835"
            try:
                # remove the prefix "OPEN BUY " or "CLOSE BUY " (length 9/10)
                prefix = "OPEN BUY " if "OPEN BUY" in comment else "CLOSE BUY "
                idx_prefix = comment.find(prefix) + len(prefix)
                
                if "/" in comment:
                    idx1 = comment.find("/")
                    idx2 = comment.find("@")
                else:
                    idx1 = comment.find("@")
                    idx2 = comment.find("@")
                
                shares_str = comment[idx_prefix:idx1].strip()
                gross_amt_str = comment[idx2 + 1:].strip()
                
                shares = float(shares_str)
                gross_amount = float(gross_amt_str)
                # calculate exact absolute value according to PS1:
                value = shares * gross_amount
                
                # if it was an open buy, it was a cost (negative in PP, or just let type handle it)
                # Wait, PP Buy/Sell Value is always positive in the import file.
                value = abs(value)
                shares = abs(shares)
                gross_amount = abs(gross_amount)
                
            except Exception as e:
                print(f"    Warning: Could not parse comment for shares/price: {comment}")
                value = abs(float(amount)) if amount is not None else 0.0
        else:
            value = float(amount) if amount is not None else 0.0

        # Output dictionary mapping PS1 column names
        out = {
            "ID": str(row[col_id] or ""),
            "Type": pp_type,
            "Date": date_str,
            "Time": time_str,
            "Ticker symbol": clean_ticker(symbol),
            "Note": comment,
            "Value": f"{value:.4f}",
            "Transaction Currency": file_currency,
            "Shares": f"{shares:.4f}" if shares != "" else "",
            "Gross Amount": f"{gross_amount:.4f}" if gross_amount != "" else "",
            "Currency Gross Amount": file_currency,
            "Cash Account": file_currency,
            "Securities Account": f"XTB {file_currency}"
        }
        csv_rows.append(out)

    # Sort
    def sort_key(r):
        try:
            return datetime.strptime(r["Date"], "%Y-%m-%d")
        except Exception:
            return datetime.min

    csv_rows.sort(key=sort_key)

    # Export
    out_name = xlsx_path.stem + "_out.csv"
    out_path = output_dir / out_name
    
    fieldnames = [
        "ID", "Type", "Date", "Time", "Ticker symbol", "Note", "Value", 
        "Transaction Currency", "Shares", "Gross Amount", "Currency Gross Amount", 
        "Cash Account", "Securities Account"
    ]
    
    with open(out_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, delimiter=";")
        writer.writeheader()
        writer.writerows(csv_rows)
        
    print(f"  → Written: {out_name} ({len(csv_rows)} rows)")


def main():
    parser = argparse.ArgumentParser(
        description="Convert XTB XLSX exports to Portfolio Performance CSV (based on PS1 logic)."
    )
    parser.add_argument(
        "files",
        nargs="*",
        help="XTB XLSX export file(s). If omitted, all .xlsx files in the current directory are used.",
    )
    parser.add_argument(
        "--output-dir",
        "-o",
        default=".",
        help="Directory to write output CSV files (default: current directory).",
    )
    args = parser.parse_args()

    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    if args.files:
        xlsx_files = [Path(f) for f in args.files]
    else:
        xlsx_files = sorted(Path(".").glob("account_*.xlsx"))
        if not xlsx_files:
            xlsx_files = sorted(Path(".").glob("*.xlsx"))

    if not xlsx_files:
        print("No XLSX files found. Specify files as arguments or run in the folder containing them.")
        sys.exit(1)

    for f in xlsx_files:
        if not f.exists():
            print(f"WARNING: File not found: {f}")
            continue
        process_file(f, output_dir)


if __name__ == "__main__":
    main()
