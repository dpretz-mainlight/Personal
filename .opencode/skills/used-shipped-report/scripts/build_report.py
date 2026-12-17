#!/usr/bin/env python3
"""
Build the Used Items Shipped Excel report.
Usage: python build_report.py --data <path-to-data.json> --output <output.xlsx>
"""

import argparse
import json
from datetime import datetime, timedelta
from itertools import groupby

import pytz
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Constants ─────────────────────────────────────────────────────────────────

SITE_ORDER = ["DE", "NJ", "NV"]   # preferred tab order; any extra sites appended alphabetically

SUMMARY_COLUMNS = [
    ("Item Description",    20),   # auto-sized at runtime
    ("Warehouse",           16),
    ("Qty\nShipped",        16),
    ("Current\nInventory",  16),
]

WAREHOUSE_COLUMNS = [
    ("Item Description",    20),   # auto-sized at runtime
    ("Qty\nShipped",        16),
    ("Current\nInventory",  16),
]

# Friendly display names for category codes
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
    return CATEGORY_DISPLAY_NAMES.get(code.upper(), code.title())

# Colours — Main Light brand palette
# Source: mainlight.com  (Used Sales = #3A4F6A, Accent red = #B70013)
HDR_FILL    = PatternFill("solid", fgColor="B70013")   # Main Light red (matches title banner)
HDR_FONT    = Font(name="Arial", bold=True, color="FFFFFF", size=14)
TITLE_FILL  = PatternFill("solid", fgColor="B70013")   # Main Light red accent
SUB_FILL    = PatternFill("solid", fgColor="F5F5F5")   # Main Light light gray background
ALT_FILL    = PatternFill("solid", fgColor="F5D5D7")   # Light red tint for category rows
WHITE_FILL  = PatternFill("solid", fgColor="FFFFFF")
TOTALS_FILL = PatternFill("solid", fgColor="C6EFCE")   # light green totals

THIN   = Side(style="thin", color="D9D9D9")            # Main Light border color
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ── Helpers ───────────────────────────────────────────────────────────────────

def cell_font(bold=False, color="333333", size=14):
    return Font(name="Arial", bold=bold, color=color, size=size)


def write_banner(ws, title, subtitle, num_cols):
    """Write a 2-row title banner across all columns."""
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


def write_header_row(ws, row_num, columns):
    """Write and style a header row; set column widths."""
    for col, (name, width) in enumerate(columns, start=1):
        cell = ws.cell(row=row_num, column=col, value=name)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[row_num].height = 48


def write_data_rows_grouped(ws, records, start_row, include_warehouse=True):
    """Write category header rows + indented item rows with alternating fill.
    Returns the next available row after all data."""
    num_cols = 4 if include_warehouse else 3
    CENTER_KEYS = {"warehouse", "qty_shipped", "current_inventory"}
    keys = (["item_description", "warehouse", "qty_shipped", "current_inventory"]
            if include_warehouse
            else ["item_description", "qty_shipped", "current_inventory"])

    r = start_row

    for category, group in groupby(records, key=lambda x: x.get("category", "")):
        group_list = list(group)

        # ── Category header row — light blue fill ─────────────────────────────
        display_name = category_display_name(category)
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=r, column=col, value=display_name if col == 1 else None)
            cell.font = cell_font(bold=True)
            cell.fill = ALT_FILL
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r].height = 18
        r += 1

        # ── Item rows — no fill ───────────────────────────────────────────────
        for rec in group_list:
            for col, key in enumerate(keys, start=1):
                val = rec.get(key, "")
                if key == "item_description":
                    val = f"     {val or ''}"   # 5-space indent
                elif key in ("qty_shipped", "current_inventory"):
                    try:
                        val = int(val)
                    except (TypeError, ValueError):
                        val = 0
                cell = ws.cell(row=r, column=col, value=val)
                cell.font = cell_font()
                cell.fill = WHITE_FILL
                cell.border = BORDER
                cell.alignment = Alignment(
                    horizontal="center" if key in CENTER_KEYS else "left",
                    vertical="center"
                )
            ws.row_dimensions[r].height = 16
            r += 1

    return r   # next available row


def write_totals_row(ws, data_start_row, data_end_row, include_warehouse=True):
    """Write a SUM totals row with green fill."""
    num_cols  = 4 if include_warehouse else 3
    qty_col   = 3 if include_warehouse else 2
    inv_col   = 4 if include_warehouse else 3
    totals_row = data_end_row

    for col in range(1, num_cols + 1):
        cell = ws.cell(row=totals_row, column=col)
        cell.fill   = TOTALS_FILL
        cell.font   = cell_font(bold=True)
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.cell(row=totals_row, column=1, value="TOTALS").alignment = Alignment(
        horizontal="left", vertical="center"
    )

    q_ltr = get_column_letter(qty_col)
    i_ltr = get_column_letter(inv_col)
    ws.cell(row=totals_row, column=qty_col).value = f"=SUM({q_ltr}{data_start_row}:{q_ltr}{totals_row - 1})"
    ws.cell(row=totals_row, column=inv_col).value = f"=SUM({i_ltr}{data_start_row}:{i_ltr}{totals_row - 1})"
    ws.row_dimensions[totals_row].height = 18


def auto_fit_item_column(ws, records, font_size=14, min_width=20, padding=4):
    """Dynamically size column A (Item Description) only, based on the widest
    content across category header rows and indented item rows.
    All other columns keep their fixed widths set in write_header_row."""
    scale = font_size / 10.0
    max_len = len("Item Description")   # seed with the column header text
    for rec in records:
        # Category display name appears flush-left in category header rows
        cat = category_display_name(rec.get("category", ""))
        max_len = max(max_len, len(cat))
        # Item descriptions carry a 5-space indent
        desc = rec.get("item_description") or ""
        max_len = max(max_len, len(desc) + 5)
    ws.column_dimensions["A"].width = max(min_width, (max_len + padding) * scale)


def build_sheet(ws, records, title, subtitle, include_warehouse=True):
    """Assemble a complete worksheet: banner → header → grouped data → totals."""
    columns = SUMMARY_COLUMNS if include_warehouse else WAREHOUSE_COLUMNS
    num_cols = len(columns)

    write_banner(ws, title, subtitle, num_cols)
    write_header_row(ws, 3, columns)
    data_start = 4
    write_data_rows_grouped(ws, records, data_start, include_warehouse=include_warehouse)
    auto_fit_item_column(ws, records)

    ws.freeze_panes = "A4"


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data",   required=True, help="Path to JSON data file")
    parser.add_argument("--output", required=True, help="Output .xlsx path")
    args = parser.parse_args()

    with open(args.data, "r") as f:
        records = json.load(f)

    now = datetime.now()
    run_date = now.strftime("%B %d, %Y")
    et = pytz.timezone('America/New_York')
    today_et = datetime.now(et).date()
    week_start = today_et - timedelta(days=today_et.weekday() + 7)
    week_end   = week_start + timedelta(days=6)
    week_range = f"{week_start.strftime('%b %-d')} – {week_end.strftime('%b %-d, %Y')}"
    subtitle = f"Used Sales Orders — Status: SHIPPED  |  Week of {week_range}  |  Generated: {run_date}"

    # Apply default exclusions as a safety net
    DEFAULT_EXCLUDED_CATEGORIES = {'ACCESSORIES', 'CABLEACCESSORIES', 'CASE', 'HARDWARE', 'SKIDS'}
    DEFAULT_EXCLUDED_ITEMS = {'BLANKBLANK', 'IECCORD'}
    DEFAULT_EXCLUDED_DESC_FRAGMENTS = ['hand count']
    if not getattr(args, 'include_all', False):
        records = [r for r in records
                   if r.get("category", "").upper() not in DEFAULT_EXCLUDED_CATEGORIES
                   and r.get("item_code", "").upper() not in DEFAULT_EXCLUDED_ITEMS
                   and not r.get("item_code", "").upper().endswith("KIT")
                   and not any(frag in (r.get("item_description") or "").lower()
                               for frag in DEFAULT_EXCLUDED_DESC_FRAGMENTS)]

    # Sort: category → item description → warehouse
    records.sort(key=lambda r: (
        r.get("category", ""),
        (r.get("item_description") or "").lower(),
        r.get("warehouse", ""),
    ))

    # Determine warehouse tabs in preferred order
    all_warehouses = sorted(set(r.get("warehouse", "") for r in records if r.get("warehouse")))
    ordered_wh = [w for w in SITE_ORDER if w in all_warehouses]
    ordered_wh += [w for w in all_warehouses if w not in ordered_wh]

    wb = Workbook()

    # ── Summary tab ──────────────────────────────────────────────────────────
    ws_sum = wb.active
    ws_sum.title = "Summary"
    build_sheet(ws_sum, records, "Used Items Shipped — All Warehouses", subtitle, include_warehouse=True)

    # ── Per-warehouse tabs ────────────────────────────────────────────────────
    for wh in ordered_wh:
        wh_rows = [r for r in records if r.get("warehouse") == wh]
        wh_name = wh_rows[0].get("warehouse_name", wh) if wh_rows else wh
        tab_name = f"{wh} - {wh_name}"[:31]
        ws = wb.create_sheet(tab_name)
        build_sheet(ws, wh_rows, f"Used Items Shipped — {wh} ({wh_name})", subtitle, include_warehouse=False)

    wb.save(args.output)
    total_qty = sum(int(r.get("qty_shipped") or 0) for r in records)
    print(f"Saved: {args.output}  ({len(records)} line items, {total_qty} total units)")


if __name__ == "__main__":
    main()
