#!/usr/bin/env python3
"""
Build the Open Repair Orders Excel report.
Usage: python build_report.py --data <path-to-data.json> --output <output.xlsx>
"""

import argparse
import json
import sys
from datetime import datetime, date

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

# ── Constants ────────────────────────────────────────────────────────────────

SITE_MAP = {
    "DE": "Delaware",
    "NJ": "New Jersey",
    "NV": "Nevada",
}

COLUMNS = [
    ("Repair ID",               14),
    ("Date Received",           15),
    ("Days Old",                10),
    ("Last Modified",           18),
    ("Status",                  20),
    ("Site",                    10),
    ("Make",                    16),
    ("Model",                   30),
    ("Barcode ID",              14),
    ("Problem Description",     40),
    ("Action Taken",            35),
    ("Comments",                35),
    ("Rental Repair",           13),
    ("Contract #",              14),
    ("RA Number",               12),
    ("RA PO Number",            14),
    ("RA Ship Date",            14),
    ("Created By",              20),
    ("Last Modified By",        20),
]

# Colours
HDR_FILL   = PatternFill("solid", fgColor="1F3864")   # dark navy
HDR_FONT   = Font(name="Arial", bold=True, italic=True, underline="single", color="FFFFFF", size=10)
ALT_FILL   = PatternFill("solid", fgColor="DCE6F1")   # light blue-grey
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
SUM_FILL   = PatternFill("solid", fgColor="D9E1F2")   # summary section
PINK_FILL  = PatternFill("solid", fgColor="FFD7D7")   # light pink — stale last-modified

REPAIR_ID_COL     = 1   # 1-based column index for Repair ID
DAYS_OLD_COL      = 3   # 1-based column index for Days Old
LAST_MODIFIED_COL = 4   # 1-based column index for Last Modified
STATUS_COL        = 5   # 1-based column index for Status

RO_BASE_URL = "https://portal.mainlight.com/advantage/repairs/view/id:"

STALE_STATUSES = {"newly reported", "examined"}   # statuses flagged red when > 20 days old

# Columns that stay top/left aligned because they contain long text
TEXT_COLS = frozenset(
    i + 1 for i, (name, _) in enumerate(COLUMNS)
    if name in {"Problem Description", "Action Taken", "Comments"}
)

THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ── Helpers ──────────────────────────────────────────────────────────────────

def parse_date(val):
    if not val:
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        try:
            return datetime.fromisoformat(val.replace("Z", "")).strftime("%Y-%m-%d")
        except Exception:
            return val
    return str(val)


def clean(val):
    if val is None:
        return ""
    if isinstance(val, bool):
        return "Yes" if val else "No"
    if isinstance(val, int) and val in (0, 1):
        # rental_repair field
        return val
    return val


def row_values(rec):
    return [
        rec.get("repair_id", ""),
        parse_date(rec.get("date_received", "")),
        rec.get("days_old", 0),
        parse_date(rec.get("last_modified", "")),
        clean(rec.get("status_description", "")),
        clean(rec.get("site_title", "")),
        clean(rec.get("make", "")),
        clean(rec.get("model", "")),
        clean(rec.get("barcode_id", "")),
        clean(rec.get("problem_description", "")),
        clean(rec.get("action_taken_to_repair", "")),
        clean(rec.get("comments", "")),
        rec.get("rental_repair", 0),
        clean(rec.get("rental_contract_number", "")),
        clean(rec.get("ra_number", "")),
        clean(rec.get("ra_po_number", "")),
        parse_date(rec.get("ra_ship_date", "")),
        clean(rec.get("creator_full_name", "")),
        clean(rec.get("modifier_full_name", "")),
    ]


def style_header_row(ws, row_num):
    for col_idx, (col_name, col_width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=row_num, column=col_idx, value=col_name)
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = col_width
    ws.row_dimensions[row_num].height = 30


def style_data_row(ws, row_num, is_alt):
    fill = ALT_FILL if is_alt else WHITE_FILL
    for col_idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.fill = fill
        cell.border = BORDER
        cell.font = Font(name="Arial", size=9)
        if col_idx in TEXT_COLS:
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        else:
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # Days Old cell — override font if > 20
    days_cell = ws.cell(row=row_num, column=DAYS_OLD_COL)
    if isinstance(days_cell.value, (int, float)) and days_cell.value > 20:
        days_cell.font = Font(name="Arial", size=9, bold=True, italic=True, color="FF0000")
    # Status cell — red bold italic if > 20 days old and status is Newly Reported or Examined
    days_val = ws.cell(row=row_num, column=DAYS_OLD_COL).value
    status_cell = ws.cell(row=row_num, column=STATUS_COL)
    if (isinstance(days_val, (int, float)) and days_val > 20
            and isinstance(status_cell.value, str)
            and status_cell.value.lower() in STALE_STATUSES):
        status_cell.font = Font(name="Arial", size=9, bold=True, italic=True, color="FF0000")
    # Last Modified cell — always bold; highlight pink if date is more than 30 days ago
    lm_cell = ws.cell(row=row_num, column=LAST_MODIFIED_COL)
    lm_cell.font = Font(name="Arial", size=9, bold=True)
    if lm_cell.value:
        try:
            lm_date = datetime.strptime(lm_cell.value, "%Y-%m-%d")
            if (datetime.now() - lm_date).days > 30:
                lm_cell.fill = PINK_FILL
        except (ValueError, TypeError):
            pass


def write_data_rows(ws, records, start_row):
    for i, rec in enumerate(records):
        row_num = start_row + i
        vals = row_values(rec)
        for col_idx, val in enumerate(vals, start=1):
            ws.cell(row=row_num, column=col_idx, value=val)
        style_data_row(ws, row_num, is_alt=(i % 2 == 1))
        # Repair ID — make it a clickable hyperlink
        repair_id = rec.get("repair_id")
        if repair_id:
            id_cell = ws.cell(row=row_num, column=REPAIR_ID_COL)
            id_cell.hyperlink = f"{RO_BASE_URL}{repair_id}"
            id_cell.font = Font(name="Arial", size=9, color="0563C1", underline="single")
    return start_row + len(records)


def write_sheet(ws, records, title, site_counts=None, run_date=None):
    """Write a complete sheet: optional summary, then header + data rows."""
    ws.freeze_panes = "A2"

    current_row = 1

    # ── Title row ────────────────────────────────────────────────────────────
    title_cell = ws.cell(row=current_row, column=1, value=title)
    title_cell.font = Font(name="Arial", bold=True, size=12, color="1F3864")
    if run_date:
        date_cell = ws.cell(row=current_row, column=len(COLUMNS),
                            value=f"Report pulled: {run_date}")
        date_cell.font = Font(name="Arial", italic=True, size=9, color="666666")
        date_cell.alignment = Alignment(horizontal="right")
    current_row += 1

    # ── Site summary (All Sites tab only) ────────────────────────────────────
    if site_counts:
        ws.cell(row=current_row, column=1,
                value="Open Repair Orders by Site").font = Font(
                    name="Arial", bold=True, size=10)
        current_row += 1
        for site_label, count in site_counts.items():
            label_cell = ws.cell(row=current_row, column=1, value=site_label)
            label_cell.font = Font(name="Arial", size=9)
            label_cell.fill = SUM_FILL
            label_cell.border = BORDER
            count_cell = ws.cell(row=current_row, column=2, value=count)
            count_cell.font = Font(name="Arial", size=9, bold=True)
            count_cell.fill = SUM_FILL
            count_cell.border = BORDER
            count_cell.alignment = Alignment(horizontal="center")
            current_row += 1
        total_cell = ws.cell(row=current_row, column=1, value="TOTAL")
        total_cell.font = Font(name="Arial", bold=True, size=9)
        total_cell.fill = SUM_FILL
        total_cell.border = BORDER
        total_count = ws.cell(row=current_row, column=2, value=sum(site_counts.values()))
        total_count.font = Font(name="Arial", bold=True, size=9)
        total_count.fill = SUM_FILL
        total_count.border = BORDER
        total_count.alignment = Alignment(horizontal="center")
        current_row += 2   # blank row between summary and data

    # ── Column count row ─────────────────────────────────────────────────────
    count_label = ws.cell(row=current_row, column=1,
                          value=f"Total records: {len(records)}")
    count_label.font = Font(name="Arial", italic=True, size=9, color="444444")
    current_row += 1

    # ── Freeze below title block ──────────────────────────────────────────────
    ws.freeze_panes = ws.cell(row=current_row + 1, column=1)

    # ── Header ───────────────────────────────────────────────────────────────
    style_header_row(ws, current_row)
    current_row += 1

    # ── Data ─────────────────────────────────────────────────────────────────
    write_data_rows(ws, records, current_row)

    # Set reasonable row heights for data rows
    for row_num in range(current_row, current_row + len(records)):
        ws.row_dimensions[row_num].height = 45


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--data",   required=True, help="Path to JSON data file")
    parser.add_argument("--output", required=True, help="Output .xlsx path")
    args = parser.parse_args()

    with open(args.data, "r") as f:
        records = json.load(f)

    run_date = datetime.now().strftime("%Y-%m-%d %H:%M")

    # Sort all records by days_old ascending (oldest at bottom)
    records.sort(key=lambda r: r.get("days_old", 0) or 0, reverse=False)

    # Build site counts (only for mapped sites)
    site_counts = {}
    for label in SITE_MAP.values():
        site_counts[label] = 0
    for rec in records:
        site_code = rec.get("site_title", "")
        label = SITE_MAP.get(site_code)
        if label:
            site_counts[label] += 1

    wb = Workbook()

    # ── Tab 1: All Open Repair Orders ────────────────────────────────────────
    ws_all = wb.active
    ws_all.title = "All Open Repair Orders"
    # Filter to known sites only for display
    all_records = [r for r in records if r.get("site_title") in SITE_MAP]
    write_sheet(ws_all, all_records,
                title="All Open Repair Orders — All Sites",
                site_counts=site_counts,
                run_date=run_date)

    # ── Per-site tabs ────────────────────────────────────────────────────────
    for site_code, site_label in SITE_MAP.items():
        site_records = [r for r in records if r.get("site_title") == site_code]
        ws = wb.create_sheet(title=site_label)
        write_sheet(ws, site_records,
                    title=f"Open Repair Orders — {site_label}",
                    run_date=run_date)

    wb.save(args.output)
    print(f"Saved: {args.output}  ({len(all_records)} total records)")


if __name__ == "__main__":
    main()
