#!/usr/bin/env python3
"""
Build the New Rental Equipment Received Excel report.
Usage: python build_report.py --data <path-to-data.json> --output <output.xlsx>

Data JSON structure: list of objects with keys:
  category, item_description, new_DE, new_NV, new_NJ, total_DE, total_NV, total_NJ
"""

import argparse
import json
import re
from datetime import datetime, timedelta
from itertools import groupby

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Constants ─────────────────────────────────────────────────────────────────

SITES = ["DE", "NV", "NJ"]

# Friendly display names for category codes (mirrors used-shipped-report)
CATEGORY_DISPLAY_NAMES = {
    "ASTERA":          "Astera",
    "CABLE":           "Cable",
    "CONVFIXT":        "Conventional Fixtures",
    "DISTRO":          "Distro",
    "ENDOFLIFE":       "End of Life",
    "FOLLOWSPOT":      "Follow Spots",
    "GRIPGEAR":        "Grip Gear",
    "LEDLIGHT":        "LED Lights",
    "LENSTUBES":       "Lens Tubes",
    "MOVLIGHT":        "Moving Lights",
    "NETWORKING":      "Networking",
    "OBSOLETE":        "Obsolete",
    "PART":            "Parts",
    "PRODUCTION":      "Production",
    "RIGGING":         "Rigging",
    "SALEITEMS":       "Sale Items",
    "SMKANDEFF":       "Smoke and Effects",
    "SOFTLED":         "Soft LED",
    "SPECIALTY":       "Specialty",
    "TRUSS":           "Truss",
    "TV-FILM":         "TV / Film",
}

def category_display_name(code):
    """Return friendly display name for a category code."""
    if not code:
        return ""
    return CATEGORY_DISPLAY_NAMES.get(code.upper(), code.title())

# Colours (matching Used Shipped report style)
HDR_FILL    = PatternFill("solid", fgColor="B70013")   # Main Light red (matches title banner)
HDR_FONT    = Font(name="Arial", bold=True, color="FFFFFF", size=14)
TITLE_FILL  = PatternFill("solid", fgColor="B70013")   # Main Light red accent
SUB_FILL    = PatternFill("solid", fgColor="F5F5F5")   # Main Light light gray background
ALT_FILL    = PatternFill("solid", fgColor="F5D5D7")   # Light red tint for category rows
WHITE_FILL  = PatternFill("solid", fgColor="FFFFFF")
TOTALS_FILL = PatternFill("solid", fgColor="C6EFCE")   # light green totals
SEP_FILL    = PatternFill("solid", fgColor="000000")   # black separator

THIN   = Side(style="thin", color="000000")            # thin black borders
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NO_BORDER = Border()


def cell_font(bold=False, color="333333", size=14):
    return Font(name="Arial", bold=bold, color=color, size=size)


# ── Column Layout ─────────────────────────────────────────────────────────────
# A=Item | B=New DE | C=New NV | D=New NJ | E=(sep) | F=Total DE | G=Total NV | H=Total NJ | I=Total

COLUMNS = [
    ("A", "Item",             34),
    ("B", "New\nDE",           8),
    ("C", "New\nNV",           8),
    ("D", "New\nNJ",           8),
    ("E", "",                  1),   # separator
    ("F", "Total\nDE",         8),
    ("G", "Total\nNV",         8),
    ("H", "Total\nNJ",         8),
    ("I", "Grand\nTotal",      8),
]


def write_banner(ws, title, subtitle):
    """Write a 2-row title banner across all columns."""
    num_cols = len(COLUMNS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    c = ws.cell(row=1, column=1, value=title)
    c.font = Font(name="Arial", bold=True, color="FFFFFF", size=14)
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font = Font(name="Arial", bold=False, color="333333", size=9)
    c.fill = SUB_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 16


def write_header_row(ws, row_num):
    """Write and style the header row; set column widths."""
    for col_idx, (letter, name, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=name)
        if letter == "E":
            # Separator column — solid black from header row down
            cell.value = ""
            cell.fill = SEP_FILL
            cell.border = BORDER
        else:
            cell.font = HDR_FONT
            cell.fill = HDR_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = BORDER
        ws.column_dimensions[letter].width = width
    ws.row_dimensions[row_num].height = 48


def write_data_rows_grouped(ws, records, start_row):
    """Write category header rows + indented item rows. Returns next available row.

    Category rows: light blue fill, friendly display name in column A only,
    number columns blank. Item rows: white fill, 5-space indent on description.
    Column E (separator) stays solid black on every row.
    """
    col_map = {
        1: "item_description",
        2: "new_DE",
        3: "new_NV",
        4: "new_NJ",
        5: None,        # separator
        6: "total_DE",
        7: "total_NV",
        8: "total_NJ",
        9: None,        # formula column
    }

    r = start_row
    for category, group in groupby(records, key=lambda x: x.get("category", "")):
        group_list = list(group)
        display_name = category_display_name(category)

        # ── Category header row — light blue fill, name in col A only ────────
        for col in range(1, 10):
            cell = ws.cell(row=r, column=col)
            if col == 5:
                cell.fill = SEP_FILL
                cell.border = BORDER
                continue
            cell.value = display_name if col == 1 else None
            cell.font = cell_font(bold=True)
            cell.fill = ALT_FILL
            cell.border = BORDER
            cell.alignment = Alignment(
                horizontal="left" if col == 1 else "center",
                vertical="center"
            )
        ws.row_dimensions[r].height = 18
        r += 1

        # ── Item rows — white fill, description indented ─────────────────────
        for rec in group_list:
            for col in range(1, 10):
                cell = ws.cell(row=r, column=col)

                if col == 5:
                    cell.fill = SEP_FILL
                    cell.border = BORDER
                    continue

                if col == 9:
                    cell.value = f"=SUM(F{r}:H{r})"
                else:
                    key = col_map[col]
                    val = rec.get(key, "")
                    if key == "item_description":
                        val = f"     {val or ''}"   # 5-space indent
                    else:
                        try:
                            val = int(val) if val else None
                        except (TypeError, ValueError):
                            val = None
                        # Blank "New" cells when zero to keep the report clean
                        if col <= 4 and (val is None or val == 0):
                            val = None
                    cell.value = val

                cell.font = cell_font()
                cell.fill = WHITE_FILL
                cell.border = BORDER
                cell.alignment = Alignment(
                    horizontal="left" if col == 1 else "center",
                    vertical="center"
                )
            ws.row_dimensions[r].height = 16
            r += 1

    return r


def write_totals_row(ws, header_row, num_data_rows):
    """Write a SUM totals row with green fill."""
    data_start = header_row + 1
    data_end = header_row + num_data_rows
    totals_row = data_end + 1

    for col in range(1, 10):
        cell = ws.cell(row=totals_row, column=col)

        if col == 5:
            cell.fill = SEP_FILL
            cell.border = BORDER
            continue

        cell.fill = TOTALS_FILL
        cell.font = cell_font(bold=True)
        cell.border = BORDER
        cell.alignment = Alignment(
            horizontal="left" if col == 1 else "center",
            vertical="center"
        )

        if col == 1:
            cell.value = "TOTALS"
        elif col >= 2:
            ltr = get_column_letter(col)
            cell.value = f"=SUM({ltr}{data_start}:{ltr}{data_end})"

    ws.row_dimensions[totals_row].height = 18


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data",   required=True, help="Path to JSON data file")
    parser.add_argument("--output", required=True, help="Output .xlsx path")
    args = parser.parse_args()

    with open(args.data, "r") as f:
        records = json.load(f)

    # Sort by category, then by item description using natural sort so embedded
    # numbers (lengths like 8', 10', 20') sort numerically rather than lexically.
    # Example desired order: "Tyler 8' x 20\" T-Max Black" before "Tyler 10' x 20\" T-Max Black"
    def natural_key(s):
        # Split into a list of strings and integers; integers sort before strings
        # of the same position. Lowercase text for case-insensitive comparison.
        tokens = re.split(r'(\d+)', s or "")
        return [int(t) if t.isdigit() else t.lower() for t in tokens]

    records.sort(key=lambda r: (
        (r.get("category") or "").lower(),
        natural_key(r.get("item_description", "")),
    ))

    now = datetime.now()
    run_date = now.strftime("%B %d, %Y")
    week_start = now - timedelta(days=7)

    # Tab name: "Week of MM-DD-YYYY"
    tab_name = f"Week of {week_start.strftime('%m-%d-%Y')}"

    subtitle = f"New Rental Barcodes Created  |  Last 7 Days  |  Generated: {run_date}"

    wb = Workbook()
    ws = wb.active
    ws.title = tab_name[:31]

    write_banner(ws, "New Rental Equipment Received", subtitle)
    write_header_row(ws, 3)
    write_data_rows_grouped(ws, records, 4)
    ws.freeze_panes = "A4"

    # Auto-size the Item column (A) based on widest content (descriptions
    # include a 5-space indent + category names are shown flush left).
    max_item_len = len("Item")
    for rec in records:
        desc = rec.get("item_description") or ""
        max_item_len = max(max_item_len, len(desc) + 5)  # +5 for indent
        cat = category_display_name(rec.get("category", ""))
        max_item_len = max(max_item_len, len(cat))
    # Scale for 14pt font and add padding
    ws.column_dimensions["A"].width = max(20, (max_item_len + 3) * 1.15)

    wb.save(args.output)

    total_new = sum(
        int(r.get("new_DE") or 0) + int(r.get("new_NV") or 0) + int(r.get("new_NJ") or 0)
        for r in records
    )
    print(f"Saved: {args.output}  ({len(records)} items, {total_new} new units received)")


if __name__ == "__main__":
    main()
