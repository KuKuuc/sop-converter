"""
SOP Converter
─────────────
Drop this .py file into the same folder as your Excel file and double-click it.

• Automatically finds the only .xlsx / .xlsm / .xls file in the folder
• Scans every sheet for a column header named "SOP" (any row, any column)
• Converts the dates and writes a brand-new  *_SOP_Converted.xlsx  file
• Color coding:
    no fill  → converted successfully  (e.g. "III/2024" → "03/2024")
    yellow   → kept as-is             ("0" or "laufend")
    red      → could not convert      (needs manual review)

Requirements: Python 3.7+  +  openpyxl
  Install once with:  pip install openpyxl
"""

import sys
import os
import re
import glob
from pathlib import Path

# ── Try to import openpyxl, give a friendly error if missing ─────────────────
try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    input(
        "\n  openpyxl is not installed.\n"
        "  Open a terminal / command prompt and run:\n\n"
        "      pip install openpyxl\n\n"
        "  Then try again.  Press Enter to close..."
    )
    sys.exit(1)


# ── Colors ────────────────────────────────────────────────────────────────────
YELLOW = PatternFill("solid", fgColor="FFFF00")
RED    = PatternFill("solid", fgColor="FF0000")
BLUE   = PatternFill("solid", fgColor="D9E1F2")   # header background
NO_FILL = PatternFill(fill_type=None)


# ── Roman-numeral month map ───────────────────────────────────────────────────
ROMAN = {
    "I": 1, "II": 2, "III": 3, "IV": 4,
    "V": 5, "VI": 6, "VII": 7, "VIII": 8,
    "IX": 9, "X": 10, "XI": 11, "XII": 12,
}


def iso_week_to_month(week: int, year: int) -> int:
    """Return the calendar month that contains the Monday of ISO week *week*."""
    import datetime
    # ISO week 1 is the week containing the first Thursday of January.
    # Its Monday can be found via fromisocalendar (Python 3.8+) or manually.
    try:
        monday = datetime.date.fromisocalendar(year, week, 1)
    except AttributeError:
        # Fallback for Python 3.7
        jan4 = datetime.date(year, 1, 4)
        week1_mon = jan4 - datetime.timedelta(days=jan4.weekday())
        monday = week1_mon + datetime.timedelta(weeks=week - 1)
    return monday.month


def convert_sop(raw: str):
    """
    Convert a raw SOP string to MM/YYYY.

    Returns (converted: str, status: str)
      status is one of: "ok", "kept", "error"
    """
    val = raw.strip()

    # Keep as-is
    if val == "0" or val.lower() == "laufend":
        return val, "kept"

    # Must contain exactly one "/"
    if val.count("/") != 1:
        return val, "error"

    left, right = val.split("/")
    left  = left.strip()
    right = right.strip()

    # Right side = 2- or 4-digit year
    if not right.isdigit():
        return val, "error"
    year = int(right)
    if len(right) == 2:
        year = 2000 + year
    if not (2000 <= year <= 2099):
        return val, "error"

    # Left side: plain month, ISO week, or Roman numeral
    if left.isdigit():
        n = int(left)
        if 1 <= n <= 12:
            return f"{n:02d}/{year}", "ok"
        elif 13 <= n <= 53:
            m = iso_week_to_month(n, year)
            return f"{m:02d}/{year}", "ok"
        else:
            return val, "error"
    else:
        m = ROMAN.get(left.upper())
        if m:
            return f"{m:02d}/{year}", "ok"
        return val, "error"


# ── Find source Excel file ────────────────────────────────────────────────────
def find_source_excel(folder: Path) -> Path:
    patterns = ["*.xlsx", "*.xlsm", "*.xls", "*.xlsb"]
    found = []
    for pat in patterns:
        for f in folder.glob(pat):
            # Skip any file we would have created ourselves
            if "_SOP_Converted" not in f.name:
                found.append(f)
    return found


# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    script_dir = Path(sys.argv[0]).resolve().parent

    candidates = find_source_excel(script_dir)

    if len(candidates) == 0:
        input(
            "\n  No Excel file found in the same folder as this script.\n"
            "  Put your .xlsx (or .xlsm) file next to sop_converter.py and try again.\n\n"
            "  Press Enter to close..."
        )
        sys.exit(1)

    if len(candidates) > 1:
        print("\n  More than one Excel file found:\n")
        for i, p in enumerate(candidates, 1):
            print(f"    {i}. {p.name}")
        try:
            choice = int(input("\n  Enter the number of the file to convert: ").strip())
            src_path = candidates[choice - 1]
        except (ValueError, IndexError):
            input("  Invalid choice. Press Enter to close...")
            sys.exit(1)
    else:
        src_path = candidates[0]

    print(f"\n  Source file : {src_path.name}")

    # Load workbook (data_only so we read values, not formulas)
    try:
        wb_src = load_workbook(src_path, data_only=True)
    except Exception as e:
        input(f"\n  Could not open the file:\n  {e}\n\n  Press Enter to close...")
        sys.exit(1)

    # ── Find the SOP column (any sheet, any row, any column) ─────────────────
    sop_col_idx  = None   # 1-based column index
    sop_header_row = None # 1-based row index
    sop_sheet    = None

    for sheet in wb_src.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if str(cell.value).strip() == "SOP":
                    sop_col_idx    = cell.column
                    sop_header_row = cell.row
                    sop_sheet      = sheet
                    break
            if sop_col_idx:
                break
        if sop_col_idx:
            break

    if sop_col_idx is None:
        input(
            '\n  Could not find a column named "SOP" in any sheet.\n'
            '  Make sure the header cell contains exactly the text  SOP\n\n'
            "  Press Enter to close..."
        )
        sys.exit(1)

    print(f"  SOP column  : column {sop_col_idx}, header on row {sop_header_row} "
          f"(sheet: '{sop_sheet.title}')")

    # ── Build output workbook ─────────────────────────────────────────────────
    wb_out   = Workbook()
    ws_out   = wb_out.active
    ws_out.title = "SOP Converted"

    header_font = Font(name="Arial", size=11, bold=True)
    data_font   = Font(name="Arial", size=10)
    center      = Alignment(horizontal="center")

    # Header
    for col, text in enumerate(["SOP (original)", "SOP (converted)", "Status"], start=1):
        c = ws_out.cell(row=1, column=col, value=text)
        c.font      = header_font
        c.fill      = BLUE
        c.alignment = center

    ws_out.column_dimensions["A"].width = 20
    ws_out.column_dimensions["B"].width = 18
    ws_out.column_dimensions["C"].width = 26

    # Process data rows
    out_row      = 2
    count_ok     = 0
    count_kept   = 0
    count_error  = 0
    count_empty  = 0

    max_row = sop_sheet.max_row

    for r in range(sop_header_row + 1, max_row + 1):
        raw_val = sop_sheet.cell(row=r, column=sop_col_idx).value
        raw_str = str(raw_val).strip() if raw_val is not None else ""

        # Empty rows: still write a blank row to keep alignment with source table
        if raw_str in ("", "None", "False"):
            count_empty += 1
            for col in range(1, 4):
                c = ws_out.cell(row=out_row, column=col, value="")
                c.font = data_font
            out_row += 1
            continue

        converted, status = convert_sop(raw_str)

        if   status == "ok"    : count_ok    += 1
        elif status == "kept"  : count_kept  += 1
        elif status == "error" : count_error += 1

        status_label = {
            "ok"   : "OK",
            "kept" : "Kept (laufend / 0)",
            "error": f"UNKNOWN: {raw_str}",
        }.get(status, "")

        fill = {"kept": YELLOW, "error": RED}.get(status, NO_FILL)

        for col, value in enumerate([raw_str, converted, status_label], start=1):
            c = ws_out.cell(row=out_row, column=col, value=value)
            c.font = data_font
            c.fill = fill

        out_row += 1

    # Summary row
    summary_row = out_row + 1
    ws_out.merge_cells(
        start_row=summary_row, start_column=1,
        end_row=summary_row,   end_column=3
    )
    summary_cell = ws_out.cell(
        row=summary_row, column=1,
        value=(
            f"Converted: {count_ok}   |   "
            f"Kept: {count_kept}   |   "
            f"Unknown: {count_error}   |   "
            f"Empty/skipped: {count_empty}"
        )
    )
    summary_cell.font = Font(name="Arial", size=10, bold=True)

    # ── Save output ───────────────────────────────────────────────────────────
    out_name = src_path.stem + "_SOP_Converted.xlsx"
    out_path = script_dir / out_name

    try:
        wb_out.save(out_path)
    except Exception as e:
        input(f"\n  Could not save output file:\n  {e}\n\n  Press Enter to close...")
        sys.exit(1)

    print(f"\n  ✓ Converted  : {count_ok}")
    print(f"  ○ Kept       : {count_kept}  (yellow)")
    print(f"  ✗ Unknown    : {count_error}  (red)")
    print(f"  – Empty/skip : {count_empty}")
    print(f"\n  Output saved : {out_name}")
    input("\n  Done!  Press Enter to close...")


if __name__ == "__main__":
    main()
