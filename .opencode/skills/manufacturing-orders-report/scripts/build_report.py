#!/usr/bin/env python3
"""
Monthly Manufacturing Orders + linked POs report.

Prior complete month, summary + per-location + per-item tabs.

Run: python3 build_mo_report.py [YYYY-MM]
If no arg: uses prior complete month relative to today.
"""

import sys
import os
import datetime as dt
import calendar
import json
import subprocess

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

# ---------- THEME (matches Open Repair Orders / other reports) ----------
NAVY = "1F3864"
NAVY_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
NAVY_FILL = PatternFill("solid", fgColor=NAVY)

TITLE_FONT = Font(name="Arial", size=14, bold=True, color=NAVY)
SUBTITLE_FONT = Font(name="Arial", size=10, bold=True, color="333333")
META_FONT = Font(name="Arial", size=9, color="666666")
SECTION_FONT = Font(name="Arial", size=11, bold=True, color="FFFFFF")
SECTION_FILL = PatternFill("solid", fgColor="305496")

BODY_FONT = Font(name="Arial", size=9)
BODY_BOLD = Font(name="Arial", size=9, bold=True)
BAND_FILL = PatternFill("solid", fgColor="DCE6F1")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

SUMMARY_FILL = PatternFill("solid", fgColor="D9E1F2")
TOTAL_FILL = PatternFill("solid", fgColor="B4C7E7")

LEFT = Alignment(horizontal="left", vertical="center")
CENTER = Alignment(horizontal="center", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

THIN = Side(border_style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

CURRENCY_FMT = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
INT_FMT = "#,##0"


# ---------- DATA ----------
def get_target_month(arg=None):
    if arg:
        y, m = map(int, arg.split("-"))
        return y, m
    today = dt.date.today()
    first_of_this = today.replace(day=1)
    last_of_prior = first_of_this - dt.timedelta(days=1)
    return last_of_prior.year, last_of_prior.month


def run_query(sql):
    """Use mcp via subprocess fallback for standalone testing. In skill runtime
    the data will be passed in directly - this is for ad-hoc use."""
    # When called from the skill harness, ROWS_JSON env will be set with the data.
    rows = os.environ.get("ROWS_JSON")
    if rows:
        return json.loads(rows)
    raise RuntimeError("This script expects ROWS_JSON env from the orchestrator.")


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, str):
        return dt.datetime.fromisoformat(v.replace("Z", "+00:00")).date()
    return v


def fmt_date(d):
    if d is None:
        return ""
    return d.strftime("%Y-%m-%d")


# ---------- WORKBOOK BUILD ----------
def build_workbook(rows, year, month, output_path):
    month_name = calendar.month_name[month]
    month_str = f"{month_name} {year}"
    file_month = f"{year}-{month:02d}"

    wb = openpyxl.Workbook()
    # Remove default sheet, we'll add ours
    wb.remove(wb.active)

    # Normalize rows
    parsed = []
    for r in rows:
        parsed.append({
            "mo_number": str(r["mo_number"]),
            "mo_date": parse_date(r["mo_date"]),
            "site_id": r["site_id"],
            "site": r["site"] or "(Unknown)",
            "mo_status": r["mo_status"] or "",
            "item_code": r["item_code"] or "",
            "item_desc": r["item_desc"] or "",
            "mo_qty": int(r["mo_qty"] or 0),
            "mo_unit_cost": float(r["mo_unit_cost"] or 0),
            "mo_total_cost": float(r["mo_total_cost"] or 0),
            "po_number": str(r["po_number"]) if r["po_number"] else "",
            "po_date": parse_date(r["po_date"]),
            "vendor": r["vendor"] or "",
            "po_qty": int(r["po_qty"]) if r["po_qty"] is not None else None,
            "po_unit_cost": float(r["po_unit_cost"]) if r["po_unit_cost"] is not None else None,
            "po_line_total": float(r["po_line_total"]) if r["po_line_total"] is not None else None,
        })

    # Build the Summary sheet
    build_summary(wb, parsed, month_str)

    # Build one tab per site (active sites only that have data, otherwise show empty 3 anyway)
    site_order = [
        (1, "Delaware"),
        (3, "Nevada"),
        (5, "New Jersey"),
        (7, "Corporate"),
    ]
    for sid, sname in site_order:
        site_rows = [p for p in parsed if p["site_id"] == sid]
        if site_rows or sid in (1, 3, 5):  # always show DE/NV/NJ tabs
            build_site_sheet(wb, sname, site_rows, month_str)

    # Build per-item detail tabs (one tab per distinct item code that appears)
    item_codes = sorted({p["item_code"] for p in parsed if p["item_code"]})
    for code in item_codes:
        item_rows = [p for p in parsed if p["item_code"] == code]
        build_item_sheet(wb, code, item_rows, month_str)

    # Save
    wb.save(output_path)


def write_title_block(ws, title_text, month_str, last_col_letter):
    ws.cell(row=1, column=1, value=title_text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(5, ws.max_column or 5))
    ws.cell(row=1, column=1).alignment = LEFT

    ts = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    meta = ws.cell(row=2, column=1, value=f"Report period: {month_str}   |   Pulled: {ts}")
    meta.font = META_FONT
    meta.alignment = LEFT


def build_summary(wb, rows, month_str):
    ws = wb.create_sheet("Summary")
    ws.sheet_view.showGridLines = False

    write_title_block(ws, f"Manufacturing Orders Report — {month_str}", month_str, "G")

    # Site summary
    ws.cell(row=4, column=1, value="Summary by Location").font = SUBTITLE_FONT

    headers = ["Location", "# MOs", "MO Units", "MO Cost", "Linked PO Cost", "PO - MO Margin"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=5, column=i, value=h)
        c.font = NAVY_FONT
        c.fill = NAVY_FILL
        c.alignment = CENTER if i > 1 else LEFT
        c.border = BORDER

    # Group by site
    sites = {}
    for r in rows:
        s = sites.setdefault(r["site"], {"mos": set(), "qty": 0, "mo_cost": 0.0, "po_cost": 0.0})
        s["mos"].add(r["mo_number"])
        s["qty"] += r["mo_qty"]
        s["mo_cost"] += r["mo_total_cost"]
        s["po_cost"] += (r["po_line_total"] or 0)

    row_n = 6
    band = False
    tot_mo, tot_qty, tot_mo_c, tot_po_c = 0, 0, 0.0, 0.0
    for site in sorted(sites):
        s = sites[site]
        fill = BAND_FILL if band else WHITE_FILL
        band = not band
        vals = [site, len(s["mos"]), s["qty"], s["mo_cost"], s["po_cost"], s["po_cost"] - s["mo_cost"]]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=row_n, column=i, value=v)
            c.fill = fill
            c.font = BODY_FONT
            c.border = BORDER
            if i == 1:
                c.alignment = LEFT
            elif i in (2, 3):
                c.alignment = CENTER
                c.number_format = INT_FMT
            else:
                c.alignment = RIGHT
                c.number_format = CURRENCY_FMT
        tot_mo += len(s["mos"])
        tot_qty += s["qty"]
        tot_mo_c += s["mo_cost"]
        tot_po_c += s["po_cost"]
        row_n += 1

    # Total row
    totals = ["TOTAL", tot_mo, tot_qty, tot_mo_c, tot_po_c, tot_po_c - tot_mo_c]
    for i, v in enumerate(totals, start=1):
        c = ws.cell(row=row_n, column=i, value=v)
        c.fill = TOTAL_FILL
        c.font = BODY_BOLD
        c.border = BORDER
        if i == 1:
            c.alignment = LEFT
        elif i in (2, 3):
            c.alignment = CENTER
            c.number_format = INT_FMT
        else:
            c.alignment = RIGHT
            c.number_format = CURRENCY_FMT

    # MO list summary
    row_n += 3
    ws.cell(row=row_n, column=1, value="Manufacturing Orders This Period").font = SUBTITLE_FONT
    row_n += 1
    mo_headers = ["MO #", "Date", "Status", "Site", "Line Items", "Total Units", "MO Cost",
                  "Linked PO #", "Vendor", "PO Date", "PO Cost"]
    for i, h in enumerate(mo_headers, start=1):
        c = ws.cell(row=row_n, column=i, value=h)
        c.font = NAVY_FONT
        c.fill = NAVY_FILL
        c.alignment = CENTER
        c.border = BORDER
    row_n += 1

    # Group by MO
    mos = {}
    for r in rows:
        mo = mos.setdefault(r["mo_number"], {
            "date": r["mo_date"], "status": r["mo_status"], "site": r["site"],
            "lines": 0, "units": 0, "cost": 0.0,
            "po": r["po_number"], "vendor": r["vendor"], "po_date": r["po_date"], "po_cost": 0.0
        })
        mo["lines"] += 1
        mo["units"] += r["mo_qty"]
        mo["cost"] += r["mo_total_cost"]
        mo["po_cost"] += (r["po_line_total"] or 0)

    band = False
    for mo_num in sorted(mos, key=lambda x: (mos[x]["site"], int(x) if x.isdigit() else x)):
        mo = mos[mo_num]
        fill = BAND_FILL if band else WHITE_FILL
        band = not band
        vals = [mo_num, fmt_date(mo["date"]), mo["status"], mo["site"], mo["lines"],
                mo["units"], mo["cost"], mo["po"], mo["vendor"], fmt_date(mo["po_date"]), mo["po_cost"]]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=row_n, column=i, value=v)
            c.fill = fill
            c.font = BODY_FONT
            c.border = BORDER
            if i in (1, 2, 3, 4, 8, 9, 10):
                c.alignment = LEFT if i in (3, 4, 9) else CENTER
            elif i in (5, 6):
                c.alignment = CENTER
                c.number_format = INT_FMT
            else:
                c.alignment = RIGHT
                c.number_format = CURRENCY_FMT
        row_n += 1

    # Column widths
    widths = [14, 12, 12, 16, 12, 14, 14, 14, 28, 12, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A6"


def build_site_sheet(wb, site_name, rows, month_str):
    ws = wb.create_sheet(site_name)
    ws.sheet_view.showGridLines = False

    title = f"{site_name} — Manufacturing Orders — {month_str}"
    write_title_block(ws, title, month_str, "L")

    if not rows:
        ws.cell(row=4, column=1, value="No manufacturing orders for this site in this period.").font = META_FONT
        ws.column_dimensions["A"].width = 60
        return

    # Group lines by MO
    mos_in_order = []
    seen = set()
    for r in rows:
        if r["mo_number"] not in seen:
            mos_in_order.append(r["mo_number"])
            seen.add(r["mo_number"])

    row_n = 4
    for mo_num in mos_in_order:
        mo_rows = [r for r in rows if r["mo_number"] == mo_num]
        hdr = mo_rows[0]

        # MO section header
        section_text = (f"MO #{mo_num}   |   {fmt_date(hdr['mo_date'])}   |   "
                        f"Status: {hdr['mo_status']}   |   "
                        f"Linked PO: {hdr['po_number']} ({hdr['vendor']}, {fmt_date(hdr['po_date'])})")
        c = ws.cell(row=row_n, column=1, value=section_text)
        c.font = SECTION_FONT
        c.fill = SECTION_FILL
        c.alignment = LEFT
        ws.merge_cells(start_row=row_n, start_column=1, end_row=row_n, end_column=11)
        ws.row_dimensions[row_n].height = 22
        row_n += 1

        # Column headers
        headers = ["Item Code", "Description",
                   "MO Qty", "MO Unit Cost", "MO Total Cost",
                   "PO Qty", "PO Unit Cost", "PO Line Total",
                   "Unit Δ ($)", "Line Δ ($)", "Line Δ (%)"]
        for i, h in enumerate(headers, start=1):
            c = ws.cell(row=row_n, column=i, value=h)
            c.font = NAVY_FONT
            c.fill = NAVY_FILL
            c.alignment = CENTER
            c.border = BORDER
        row_n += 1

        band = False
        tot_mo_qty = tot_mo_cost = tot_po_qty = tot_po_cost = 0
        for r in mo_rows:
            fill = BAND_FILL if band else WHITE_FILL
            band = not band

            unit_delta = (r["po_unit_cost"] - r["mo_unit_cost"]) if r["po_unit_cost"] is not None else None
            line_delta = (r["po_line_total"] - r["mo_total_cost"]) if r["po_line_total"] is not None else None
            line_pct = (line_delta / r["mo_total_cost"]) if (line_delta is not None and r["mo_total_cost"]) else None

            vals = [r["item_code"], r["item_desc"],
                    r["mo_qty"], r["mo_unit_cost"], r["mo_total_cost"],
                    r["po_qty"], r["po_unit_cost"], r["po_line_total"],
                    unit_delta, line_delta, line_pct]
            for i, v in enumerate(vals, start=1):
                c = ws.cell(row=row_n, column=i, value=v)
                c.fill = fill
                c.font = BODY_FONT
                c.border = BORDER
                if i == 1:
                    c.alignment = LEFT
                elif i == 2:
                    c.alignment = WRAP
                elif i in (3, 6):
                    c.alignment = CENTER
                    c.number_format = INT_FMT
                elif i in (4, 5, 7, 8, 9, 10):
                    c.alignment = RIGHT
                    c.number_format = CURRENCY_FMT
                elif i == 11:
                    c.alignment = RIGHT
                    c.number_format = "0.0%"

            tot_mo_qty += r["mo_qty"]
            tot_mo_cost += r["mo_total_cost"]
            tot_po_qty += (r["po_qty"] or 0)
            tot_po_cost += (r["po_line_total"] or 0)
            row_n += 1

        # MO total row
        line_d = tot_po_cost - tot_mo_cost
        line_pct = (line_d / tot_mo_cost) if tot_mo_cost else None
        totals = ["MO Total", "",
                  tot_mo_qty, None, tot_mo_cost,
                  tot_po_qty, None, tot_po_cost,
                  None, line_d, line_pct]
        for i, v in enumerate(totals, start=1):
            c = ws.cell(row=row_n, column=i, value=v)
            c.fill = TOTAL_FILL
            c.font = BODY_BOLD
            c.border = BORDER
            if i == 1:
                c.alignment = LEFT
            elif i in (3, 6):
                c.alignment = CENTER
                c.number_format = INT_FMT
            elif i in (4, 5, 7, 8, 9, 10):
                c.alignment = RIGHT
                c.number_format = CURRENCY_FMT
            elif i == 11:
                c.alignment = RIGHT
                c.number_format = "0.0%"
        row_n += 2

    # Column widths
    widths = [18, 36, 9, 13, 14, 9, 13, 14, 12, 12, 11]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A4"


def build_item_sheet(wb, item_code, rows, month_str):
    # Sheet name max 31 chars
    name = item_code[:31] if len(item_code) > 31 else item_code
    # Avoid duplicate names
    base = name
    i = 2
    while name in wb.sheetnames:
        name = (base[:28] + f"_{i}")[:31]
        i += 1
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False

    desc = rows[0]["item_desc"] if rows else ""
    title = f"Item Detail — {item_code} — {desc}"
    write_title_block(ws, title[:100], month_str, "I")

    headers = ["MO #", "MO Date", "Site", "Status", "MO Qty", "MO Unit Cost", "MO Total",
               "PO #", "Vendor", "PO Date", "PO Qty", "PO Unit Cost", "PO Line Total",
               "Unit Δ ($)", "Line Δ ($)"]
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.font = NAVY_FONT
        c.fill = NAVY_FILL
        c.alignment = CENTER
        c.border = BORDER

    row_n = 5
    band = False
    tot_mo_qty = tot_mo_cost = tot_po_qty = tot_po_cost = 0
    for r in rows:
        fill = BAND_FILL if band else WHITE_FILL
        band = not band
        unit_delta = (r["po_unit_cost"] - r["mo_unit_cost"]) if r["po_unit_cost"] is not None else None
        line_delta = (r["po_line_total"] - r["mo_total_cost"]) if r["po_line_total"] is not None else None
        vals = [r["mo_number"], fmt_date(r["mo_date"]), r["site"], r["mo_status"],
                r["mo_qty"], r["mo_unit_cost"], r["mo_total_cost"],
                r["po_number"], r["vendor"], fmt_date(r["po_date"]),
                r["po_qty"], r["po_unit_cost"], r["po_line_total"],
                unit_delta, line_delta]
        for i, v in enumerate(vals, start=1):
            c = ws.cell(row=row_n, column=i, value=v)
            c.fill = fill
            c.font = BODY_FONT
            c.border = BORDER
            if i in (1, 2, 4, 8, 10):
                c.alignment = CENTER
            elif i in (3, 9):
                c.alignment = LEFT
            elif i in (5, 11):
                c.alignment = CENTER
                c.number_format = INT_FMT
            else:
                c.alignment = RIGHT
                c.number_format = CURRENCY_FMT
        tot_mo_qty += r["mo_qty"]
        tot_mo_cost += r["mo_total_cost"]
        tot_po_qty += (r["po_qty"] or 0)
        tot_po_cost += (r["po_line_total"] or 0)
        row_n += 1

    # Totals row
    line_d = tot_po_cost - tot_mo_cost
    totals = ["TOTAL", "", "", "",
              tot_mo_qty, None, tot_mo_cost,
              "", "", "",
              tot_po_qty, None, tot_po_cost,
              None, line_d]
    for i, v in enumerate(totals, start=1):
        c = ws.cell(row=row_n, column=i, value=v)
        c.fill = TOTAL_FILL
        c.font = BODY_BOLD
        c.border = BORDER
        if i in (1, 2, 3, 4, 8, 9, 10):
            c.alignment = LEFT
        elif i in (5, 11):
            c.alignment = CENTER
            c.number_format = INT_FMT
        else:
            c.alignment = RIGHT
            c.number_format = CURRENCY_FMT

    widths = [10, 12, 12, 12, 9, 13, 13, 11, 24, 12, 9, 13, 14, 12, 12]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A5"


if __name__ == "__main__":
    arg = sys.argv[1] if len(sys.argv) > 1 else None
    y, m = get_target_month(arg)
    rows = run_query(None)
    out_dir = sys.argv[2] if len(sys.argv) > 2 else "."
    fname = f"Manufacturing Orders {calendar.month_name[m]} {y}.xlsx"
    out_path = os.path.join(out_dir, fname)
    build_workbook(rows, y, m, out_path)
    print(f"Wrote {out_path}")
