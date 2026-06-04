#!/usr/bin/env python3
"""
fix_excel_ui.py
Fixes column widths and row heights across all Finance model Excel files.
Run once from the Finance folder:  python3 fix_excel_ui.py
"""
import openpyxl
from openpyxl.utils import get_column_letter
from pathlib import Path

FINANCE = Path(__file__).parent

# Per-sheet minimum column widths (col letter → min width in chars)
# "Buying Entries" gets extra width on the label column
BUYING_ENTRIES_WIDTHS = {
    "A": 50, "B": 22, "C": 22, "D": 18,
    "E": 18, "F": 18, "G": 18, "H": 18,
}

DEFAULT_WIDTHS = {
    "A": 38, "B": 18, "C": 18, "D": 16,
    "E": 16, "F": 16, "G": 16, "H": 16,
}

MIN_ROW_HEIGHT_DATA  = 22   # normal data rows
MIN_ROW_HEIGHT_TITLE = 28   # row 1 titles

TITLE_ROWS = {1, 2}  # rows that get extra height


def fix_sheet(ws):
    sheet_name = ws.title

    widths = BUYING_ENTRIES_WIDTHS if sheet_name == "Buying Entries" else DEFAULT_WIDTHS

    # ── Column widths ──
    for col_letter, min_w in widths.items():
        cur = ws.column_dimensions[col_letter].width or 0
        if cur < min_w:
            ws.column_dimensions[col_letter].width = min_w

    # Also widen any extra columns that were set but are too narrow
    for col_idx in range(1, ws.max_column + 1):
        cl = get_column_letter(col_idx)
        cur = ws.column_dimensions[cl].width or 0
        if 0 < cur < 14:
            ws.column_dimensions[cl].width = 14

    # ── Row heights ──
    for row_idx in range(1, ws.max_row + 1):
        cur = ws.row_dimensions[row_idx].height or 0
        if row_idx in TITLE_ROWS:
            if cur < MIN_ROW_HEIGHT_TITLE:
                ws.row_dimensions[row_idx].height = MIN_ROW_HEIGHT_TITLE
        else:
            if cur < MIN_ROW_HEIGHT_DATA:
                ws.row_dimensions[row_idx].height = MIN_ROW_HEIGHT_DATA


def fix_workbook(path):
    try:
        wb = openpyxl.load_workbook(path)
        for ws in wb.worksheets:
            fix_sheet(ws)
        wb.save(path)
        return True
    except Exception as e:
        print(f"  ERROR {path.name}: {e}")
        return False


def main():
    xlsx_files = sorted(
        p for p in FINANCE.rglob("*.xlsx")
        if not p.name.startswith("~$")   # skip Excel lock files
        and "Ignore" not in str(p)       # skip ignore folder
    )

    if not xlsx_files:
        print("No .xlsx files found.")
        return

    print(f"Found {len(xlsx_files)} workbook(s). Fixing...\n")
    ok = 0
    for f in xlsx_files:
        rel = f.relative_to(FINANCE)
        if fix_workbook(f):
            print(f"  ✓  {rel}")
            ok += 1
        else:
            print(f"  ✗  {rel}")

    print(f"\nDone — {ok}/{len(xlsx_files)} workbooks updated.")


if __name__ == "__main__":
    main()
