"""
convert.py — Convert "Resource Event.xlsx" → events.json

Usage:
  1. Close the Excel file (or it will be copied automatically)
  2. Run:  python convert.py
  3. Commit and push events.json to GitHub

Requires:  pip install openpyxl
"""

import json
import re
import shutil
import sys
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("Missing dependency — run:  pip install openpyxl")

XLSX_FILE  = "Resource Event.xlsx"
JSON_FILE  = "events.json"
SHEET_NAME = "Events"

MONTH_MAP = {
    "jan":"01","feb":"02","mar":"03","apr":"04",
    "may":"05","jun":"06","jul":"07","aug":"08",
    "sep":"09","oct":"10","nov":"11","dec":"12",
}


def parse_date_start(raw: str) -> str:
    """
    Extract the first (start) date from strings such as:
      "13–14 Apr 2026"        → "2026-04-13"
      "14 Apr 2026"           → "2026-04-14"
      "28 Apr 2026 (nearest)" → "2026-04-28"
      "Oct 2026 (TBC)"        → "2026-10-01"
    Returns "" if nothing can be parsed.
    """
    if not raw:
        return ""
    s = str(raw).strip()

    # Pattern: one or two digits, then optional range/text, then month-word, then 4-digit year
    m = re.search(r"(\d{1,2})\s*[\u2013\u2014\-–]?\s*\d*\s+([A-Za-z]{3})\s+(\d{4})", s)
    if m:
        day  = m.group(1).zfill(2)
        mon  = MONTH_MAP.get(m.group(2).lower(), "")
        year = m.group(3)
        if mon:
            return f"{year}-{mon}-{day}"

    # Fallback: "Mon YYYY" only (TBC cases)
    m = re.search(r"([A-Za-z]{3})\s+(\d{4})", s)
    if m:
        mon  = MONTH_MAP.get(m.group(1).lower(), "")
        year = m.group(2)
        if mon:
            return f"{year}-{mon}-01"

    return ""


def load_workbook_safe(path: str):
    """Try to open the workbook; if locked, copy it first."""
    try:
        return openpyxl.load_workbook(path, data_only=True, read_only=True)
    except PermissionError:
        tmp = Path(path).stem + "_tmp.xlsx"
        print(f"  File is locked — copying to {tmp} …")
        shutil.copy2(path, tmp)
        wb = openpyxl.load_workbook(tmp, data_only=True, read_only=True)
        Path(tmp).unlink(missing_ok=True)
        return wb


def clean(val) -> str:
    return str(val).strip() if val is not None else ""


def main():
    print(f"Reading {XLSX_FILE} …")
    wb = load_workbook_safe(XLSX_FILE)

    if SHEET_NAME not in wb.sheetnames:
        sys.exit(f"Sheet '{SHEET_NAME}' not found. Available: {wb.sheetnames}")

    ws = wb[SHEET_NAME]

    # Read header row and build column-name → index map
    headers = [clean(ws.cell(1, c).value) for c in range(1, 13)]
    col = {name: idx for idx, name in enumerate(headers) if name}

    required = {"ID", "Conference Name", "Dates", "Location", "City",
                "Sector", "Sub-Industry", "Cost", "Cost Details", "Website", "Notes"}
    missing = required - col.keys()
    if missing:
        sys.exit(f"Missing columns in sheet: {missing}\nFound: {list(col.keys())}")

    events = []
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_col=12, values_only=True), start=2):
        if not row[col["ID"]]:          # skip blank rows
            continue
        try:
            event_id = int(row[col["ID"]])
        except (ValueError, TypeError):
            print(f"  Row {row_idx}: non-numeric ID '{row[col['ID']]}' — skipped")
            continue

        dates = clean(row[col["Dates"]])
        events.append({
            "id":        event_id,
            "name":      clean(row[col["Conference Name"]]),
            "dates":     dates,
            "dateStart": parse_date_start(dates),
            "location":  clean(row[col["Location"]]),
            "city":      clean(row[col["City"]]),
            "sector":    clean(row[col["Sector"]]),
            "sub":       clean(row[col["Sub-Industry"]]),
            "cost":      clean(row[col["Cost"]]),
            "costd":     clean(row[col["Cost Details"]]),
            "url":       clean(row[col["Website"]]),
            "notes":     clean(row[col["Notes"]]),
        })

    output = json.dumps({"events": events}, ensure_ascii=False, indent=2)
    Path(JSON_FILE).write_text(output, encoding="utf-8")

    print(f"✓  Exported {len(events)} events → {JSON_FILE}")
    print(f"   Next step: commit and push {JSON_FILE} to GitHub.")


if __name__ == "__main__":
    main()
