#!/usr/bin/env python3
"""Build the Outstanding POs Excel report.

Reads open PO data + CY vendor activity data from JSON files, builds a
formatted Excel workbook with a Summary tab + one tab per vendor, archives
any existing report, and saves the new one.

Usage:
    python build_report.py \\
        --open-po /tmp/open_po_lines.json \\
        --all-cy /tmp/all_cy_vendor_po_lines.json \\
        --ytd-received 1354094.81 \\
        --capex-budget 5000000 \\
        --output "/path/to/Outstanding_POs_2026-04-14.xlsx"

Defaults:
    --capex-budget  5000000  (Dave standing assumption)
    --output        ~/claude/Current Reports/Outstanding_POs_<today>.xlsx
"""
import argparse
import glob
import json
import os
import re
import shutil
from collections import defaultdict
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ---- Defaults ----
DEFAULT_CURRENT_REPORTS = "/sessions/zealous-brave-shannon/mnt/Claude/Current Reports"
DEFAULT_ARCHIVE = "/sessions/zealous-brave-shannon/mnt/Claude/Archive"
DEFAULT_CAPEX_BUDGET = 5_000_000

INCLUDED_STATUS_IDS = {3, 11}  # Approved, Part-Received — "active open" for main table
MANUAL_PO_EXCLUSIONS = {"729454"}

# ---- Styling ----
NAVY = "1F4E79"          # headers, accents, titles
LIGHT_BLUE = "D6E4F0"    # alt-row banding
LIGHT_YELLOW = "FFF2CC"
DARK_GRAY = "4D4D4D"     # totals fill
CC_GRAY = "D9D9D9"       # light gray for CC lines & CapEx committed
LIGHT_BROWN = "D2B48C"   # deferred cell fill
BODY_COLOR = "333333"
PURPLE = "7030A0"
DARK_GREEN = "1B7A2B"

STATUS_MAP = {
    1: "DRAFT", 2: "PENDING", 3: "APPROVED", 6: "CANCELLED", 7: "SUBMITTED",
    9: "SHIPPED", 11: "PART-RECEIVED", 12: "RECEIVED", 15: "PAID",
}

PREPAY_TITLES = {
    "PREPAY", "100DEP", "50%DEP50%C", "50DEP50NET", "50%DEP50%N", "25%DEP75%R",
    "25%DEPWKLY", "50DEP40COD", "75%DEP25%NET30",
}
KEYWORD_RE = re.compile(
    r"\b(prepay|pre-pay|pre pay|deposit|\d{1,3}\s*%\s*(pre|down|dep)|net\s*60|net\s*45|net\s*90|net\s*120|net\s*15|net\s*7|net\s*10)\b",
    re.I,
)
CC_TERMS = {"CREDITCARD", "CC", "CREDIT CARD", "VISA", "AMEX", "MASTERCARD"}

thin = Side(border_style="thin", color="B4C6D9")
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)


def safe_float(x):
    try:
        return float(x or 0)
    except Exception:
        return 0.0


def extract_model(desc):
    if not desc:
        return ""
    first_line = desc.split("\n")[0].strip()
    return first_line[:120]


def is_deferred(po_description):
    """A PO is deferred if its description's first word starts with 'defer'
    (case-insensitive, tolerates typos like 'Deferrred')."""
    desc = (po_description or "").strip()
    if not desc:
        return False
    first_word = desc.split()[0].lower()
    return first_word.startswith("defer")


def style_header(ws, row, col_count):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=12)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all


def fmt_money(cell):
    cell.number_format = '"$"#,##0.00'


def fmt_int(cell):
    cell.number_format = "#,##0"


def autosize_columns(ws, min_w=8, max_w=60, padding=2, overflow_cells=None):
    overflow_cells = overflow_cells or set()
    for col_cells in ws.columns:
        letter = None
        max_len = 0
        for c in col_cells:
            if hasattr(c, "column_letter"):
                letter = c.column_letter
            if c.coordinate in overflow_cells:
                continue
            val = c.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                s = "$0,000,000.00"
            for line in s.split("\n"):
                if len(line) > max_len:
                    max_len = len(line)
        if letter:
            w = min(max(max_len + padding, min_w), max_w)
            ws.column_dimensions[letter].width = w


def load_and_filter_open_po(raw):
    """Convert the raw open PO line query output into the internal line dicts
    used for the main table. Applies status, $0, and tax-line filters."""
    lines = []
    for r in raw:
        d = r.get("po_date")
        d_str = d[:10] if d else None
        if r.get("pos_id") not in INCLUDED_STATUS_IDS:
            continue
        if str(r.get("po_number")) in MANUAL_PO_EXCLUSIONS:
            continue
        qty_open = safe_float(r.get("qty_open"))
        unit = safe_float(r.get("unit_amount"))
        open_amt = qty_open * unit
        if qty_open <= 0 or open_amt <= 0:
            continue
        desc_stripped = (r.get("line_description") or "").strip().lower()
        if desc_stripped in ("tax", "sales tax", "taxes") or desc_stripped.startswith("tax -") or desc_stripped.startswith("tax:"):
            continue
        lines.append({
            "po_id": r.get("po_id"),
            "po_number": r.get("po_number"),
            "po_date": d_str,
            "vendor": (r.get("vendor") or "").strip() or "(No Vendor)",
            "header_status": r.get("header_status"),
            "payment_terms": r.get("payment_terms"),
            "deposit_pct": safe_float(r.get("deposit_pct")),
            "term_days": int(r["term_days"]) if r.get("term_days") is not None else 0,
            "line_description": r.get("line_description") or "",
            "model": extract_model(r.get("line_description") or ""),
            "qty_ordered": safe_float(r.get("quantity")),
            "qty_received": safe_float(r.get("quantity_received")),
            "qty_open": qty_open,
            "unit_amount": unit,
            "open_amount": open_amt,
            "received_amount_line": safe_float(r.get("received_amount")),
            "est_delivery": r["est_delivery"][:10] if r.get("est_delivery") else "",
            "sort_order": r.get("sort_order"),
            "po_description": r.get("po_description", ""),
            "is_deferred": is_deferred(r.get("po_description", "")),
        })
    return lines


def categorize_pos(lines):
    """Identify deferred / CC / prepay POs from the filtered line set.
    Returns (deferred_pos, cc_pos, prepay_pos)."""
    deferred_pos, cc_pos, prepay_pos = {}, {}, {}
    po_group = defaultdict(list)
    for l in lines:
        po_group[l["po_number"]].append(l)

    for ponum, lst in po_group.items():
        first = lst[0]
        terms = (first["payment_terms"] or "").upper()
        dep = first["deposit_pct"]
        open_tot = sum(x["open_amount"] for x in lst)

        if first["is_deferred"]:
            deferred_pos[ponum] = {"vendor": first["vendor"], "open_amount_total": open_tot}

        if terms in CC_TERMS:
            cc_models = " / ".join(x["model"] for x in lst if x["model"])[:200]
            cc_pos[ponum] = {
                "vendor": first["vendor"],
                "terms": first["payment_terms"] or "",
                "model": cc_models,
                "open_amount_total": open_tot,
            }

        is_prepay = terms in PREPAY_TITLES or dep > 0
        if is_prepay:
            if terms in ("PREPAY", "100DEP"):
                implied = open_tot
            else:
                implied = open_tot * (dep / 100.0) if dep > 0 else 0
            prepay_pos[ponum] = {
                "vendor": first["vendor"],
                "terms": terms,
                "deposit_pct": dep,
                "open_amount_total": open_tot,
                "implied_prepay": implied,
                "reason": f"{terms}" + (f" ({dep:.0f}% deposit)" if dep else ""),
            }
    return deferred_pos, cc_pos, prepay_pos


def write_data_rows(ws, start_row, data, hdr_row, body_font, center_cols):
    """Write PO line rows to the given worksheet. Returns next row."""
    r = start_row
    for l in data:
        ws.cell(row=r, column=1, value=l["vendor"])
        ws.cell(row=r, column=2, value=l["po_number"])
        ws.cell(row=r, column=3, value=l["model"])
        c4 = ws.cell(row=r, column=4, value=l["qty_open"]); fmt_int(c4)
        dv = None
        if l["po_date"]:
            try:
                dv = datetime.strptime(l["po_date"], "%Y-%m-%d").date()
            except Exception:
                dv = l["po_date"]
        c5 = ws.cell(row=r, column=5, value=dv)
        c5.number_format = 'mmmm", "d yyyy'
        c6 = ws.cell(row=r, column=6, value=l["unit_amount"]); fmt_money(c6)
        c7 = ws.cell(row=r, column=7, value=l["open_amount"]); fmt_money(c7)
        terms_val = (l["payment_terms"] or "").strip()
        ws.cell(row=r, column=8, value="" if terms_val.upper() == "NET30" else terms_val)
        ws.cell(row=r, column=9, value=l["header_status"])
        lines_full = (l["line_description"] or "").split("\n")
        note = " | ".join(x.strip() for x in lines_full[1:] if x.strip())[:200]
        ws.cell(row=r, column=10, value=note)
        for c in range(1, 11):
            cell = ws.cell(row=r, column=c)
            cell.font = body_font
            if c in center_cols:
                cell.alignment = Alignment(horizontal="center", vertical="center")
        if (r - hdr_row) % 2 == 0:
            for c in range(1, 11):
                ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        r += 1
    return r


def safe_sheet_name(name):
    cleaned = re.sub(r'[:\\/?*\[\]]', '', name)
    return cleaned[:31] or "Vendor"


def build_workbook(lines, all_cy_lines, today, ytd_received, capex_budget):
    """Build the full Excel workbook and return it."""
    deferred_pos, cc_pos, prepay_pos = categorize_pos(lines)
    year = today.year

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary"

    ws.cell(row=1, column=1, value=f"Outstanding Equipment POs as of {today.strftime('%B %d, %Y')}").font = Font(bold=True, size=14, color=NAVY)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=10)

    headers = ["Vendor", "PO #", "Model / Description", "Open Qty", "Delivery By",
               "Unit Cost", "Ext. Open Cost", "Terms", "PO Status", "Notes"]
    header_row = 4
    for i, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header(ws, header_row, len(headers))
    ws.row_dimensions[header_row].height = 34

    sorted_lines = sorted(lines, key=lambda x: (x["vendor"].lower(), x["po_number"], x["sort_order"] or 0))
    active_lines = [l for l in sorted_lines if not l["is_deferred"]]
    deferred_lines = [l for l in sorted_lines if l["is_deferred"]]

    CENTER_COLS = {2, 4, 5, 6, 7, 8, 9}
    BODY_FONT = Font(name="Arial", color=BODY_COLOR, size=11)

    # Active PO data
    r = header_row + 1
    r = write_data_rows(ws, r, active_lines, header_row, BODY_FONT, CENTER_COLS)
    data_last = r - 1
    total_row = r
    ws.cell(row=total_row, column=6, value="Total Active POs").font = Font(bold=True, color="FFFFFF")
    ws.cell(row=total_row, column=6).alignment = Alignment(horizontal="center", vertical="center")
    c_tot = ws.cell(row=total_row, column=7, value=f"=SUM(G{header_row+1}:G{data_last})")
    fmt_money(c_tot); c_tot.font = Font(bold=True, color="FFFFFF")
    c_tot.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, 11):
        ws.cell(row=total_row, column=c).fill = PatternFill("solid", fgColor=DARK_GRAY)
        ws.cell(row=total_row, column=c).font = Font(bold=True, color="FFFFFF")
    r += 2

    # Deferred table
    deferred_total_row = None
    if deferred_lines:
        ws.cell(row=r, column=1, value="Deferred POs").font = Font(bold=True, color=NAVY, size=12)
        r += 1
        def_hdr_row = r
        for i, h in enumerate(headers, start=1):
            ws.cell(row=r, column=i, value=h)
        style_header(ws, r, len(headers))
        ws.row_dimensions[r].height = 34
        r += 1
        r = write_data_rows(ws, r, deferred_lines, def_hdr_row, BODY_FONT, CENTER_COLS)
        def_data_last = r - 1
        deferred_total_row = r
        ws.cell(row=r, column=6, value="Total Deferred POs").font = Font(bold=True)
        ws.cell(row=r, column=6).alignment = Alignment(horizontal="center", vertical="center")
        c_def = ws.cell(row=r, column=7, value=f"=SUM(G{def_hdr_row+1}:G{def_data_last})")
        fmt_money(c_def); c_def.font = Font(bold=True)
        c_def.alignment = Alignment(horizontal="center", vertical="center")
        for c in range(1, 11):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=LIGHT_BROWN)
        r += 2

    # CC sub-table
    ws.cell(row=r, column=1, value="Credit Card POs (paid on corporate card — deduct from balance owed)").font = Font(bold=True, color=NAVY)
    r += 1
    cc_hdr = ["Vendor", "PO #", "Model / Description", "Open PO Total", "Notes"]
    for i, h in enumerate(cc_hdr, start=1):
        ws.cell(row=r, column=i, value=h)
    style_header(ws, r, len(cc_hdr))
    cc_start = r + 1
    r += 1
    cc_note_cells = set()
    for ponum, cc in sorted(cc_pos.items(), key=lambda kv: -kv[1]["open_amount_total"]):
        ws.cell(row=r, column=1, value=cc["vendor"])
        ws.cell(row=r, column=2, value=ponum)
        ws.cell(row=r, column=3, value=cc.get("model", ""))
        c4 = ws.cell(row=r, column=4, value=cc["open_amount_total"]); fmt_money(c4)
        cc_note = ws.cell(row=r, column=5, value="Charged to corporate card; not owed to vendor on net terms")
        cc_note_cells.add(cc_note.coordinate)
        r += 1
    cc_last = r - 1
    if cc_last >= cc_start:
        ws.cell(row=r, column=3, value="Total Credit Card POs").font = Font(bold=True, color=NAVY)
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="right")
        c_cctot = ws.cell(row=r, column=4, value=f"=SUM(D{cc_start}:D{cc_last})")
        fmt_money(c_cctot); c_cctot.font = Font(bold=True, color=NAVY)
        for c in range(1, 6):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=CC_GRAY)
            ws.cell(row=r, column=c).font = Font(bold=True, color=NAVY)
        cc_total_row = r
        r += 2
    else:
        ws.cell(row=r, column=1, value="(none detected)").font = Font(italic=True, color="888888")
        cc_total_row = None
        r += 2

    # Prepayments sub-table
    ws.cell(row=r, column=1, value="Auto-detected Pre-payments / Deposits (deduct from balance owed)").font = Font(bold=True, color=NAVY)
    r += 1
    pre_hdr = ["Vendor", "PO #", "Terms", "Deposit %", "Open PO Total", "Implied Prepay $", "Notes"]
    for i, h in enumerate(pre_hdr, start=1):
        ws.cell(row=r, column=i, value=h)
    style_header(ws, r, len(pre_hdr))
    pre_start = r + 1
    r += 1
    for ponum, pp in sorted(prepay_pos.items(), key=lambda kv: -kv[1]["implied_prepay"]):
        ws.cell(row=r, column=1, value=pp["vendor"])
        ws.cell(row=r, column=2, value=ponum)
        ws.cell(row=r, column=3, value=pp["terms"])
        c4 = ws.cell(row=r, column=4, value=pp["deposit_pct"] / 100 if pp["deposit_pct"] else None)
        c4.number_format = "0.0%"
        c5 = ws.cell(row=r, column=5, value=pp["open_amount_total"]); fmt_money(c5)
        c6 = ws.cell(row=r, column=6, value=pp["implied_prepay"]); fmt_money(c6)
        ws.cell(row=r, column=7, value=pp["reason"])
        r += 1
    pre_last = r - 1
    if pre_last >= pre_start:
        c_ptot = ws.cell(row=r, column=6, value=f"=SUM(F{pre_start}:F{pre_last})")
        fmt_money(c_ptot); c_ptot.font = Font(bold=True)
        ws.cell(row=r, column=5, value="Total Prepay Deductions").font = Font(bold=True)
        ws.cell(row=r, column=5).alignment = Alignment(horizontal="right")
        for c in range(1, 8):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=LIGHT_YELLOW)
        prepay_total_row = r
        r += 2
    else:
        ws.cell(row=r, column=1, value="(none detected)").font = Font(italic=True, color="888888")
        prepay_total_row = None
        r += 2

    r += 4  # extra visual gap

    # Summary block
    ws.cell(row=r, column=5, value=f"SUMMARY as of {today.strftime('%m/%d/%Y')}").font = Font(bold=True, color=NAVY, size=12)
    r += 1
    summary_start = r
    overflow = set()
    SUM_FONT = 14

    def summary_label(row, label, font_kwargs=None):
        fk = font_kwargs or {}
        ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=6)
        cell = ws.cell(row=row, column=5, value=label)
        cell.font = Font(bold=True, size=SUM_FONT, **fk)
        cell.alignment = Alignment(horizontal="right", vertical="center")

    def summary_value(row, value, font_kwargs=None):
        fk = font_kwargs or {}
        cv = ws.cell(row=row, column=7, value=value)
        cv.font = Font(bold=True, size=SUM_FONT, **fk)
        cv.number_format = '"$"#,##0.00'
        return cv

    # YTD received
    summary_label(r, f"Total Received YTD {year}")
    summary_value(r, ytd_received)
    cap1 = ws.cell(row=r, column=8, value="Actual PO line cost (ADJUST); all categories; $0-cost excluded")
    cap1.font = Font(italic=True, size=9, color="666666")
    overflow.add(cap1.coordinate)
    r += 1

    # Balance on Open POs (filled in after we know deferred_total_row)
    summary_label(r, "Balance on Open POs")
    balance_row = r
    r += 1

    # Deferred line
    if deferred_total_row:
        summary_label(r, "Less: Deferred POs")
        summary_value(r, f"=-G{deferred_total_row}")
        for c in range(5, 8):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=LIGHT_BROWN)
        r += 1

    # CC line
    if cc_total_row:
        summary_label(r, "Less: Credit Card POs", {"color": NAVY})
        summary_value(r, f"=-D{cc_total_row}", {"color": NAVY})
        for c in range(5, 8):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=CC_GRAY)
        r += 1

    # Now fill balance row formula
    bal_fml = f"=G{total_row}"
    if deferred_total_row:
        bal_fml += f"+G{deferred_total_row}"
    summary_value(balance_row, bal_fml)

    # Prepay line
    if prepay_total_row:
        summary_label(r, "Less: Prepayments Already Paid")
        summary_value(r, f"=-F{prepay_total_row}")
        r += 1

    # Balance Left to Pay
    summary_label(r, "Balance Left to Pay", {"color": "FFFFFF"})
    fml = f"=G{total_row}"
    if deferred_total_row:
        fml += f"-G{deferred_total_row}"
    if cc_total_row:
        fml += f"-D{cc_total_row}"
    if prepay_total_row:
        fml += f"-F{prepay_total_row}"
    summary_value(r, fml, {"color": "FFFFFF"})
    for c in range(5, 8):
        ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=DARK_GRAY)
    r += 2

    # CapEx section
    summary_label(r, f"Total CapEx Committed CY{year}", {"color": DARK_GREEN})
    summary_value(r, f"=G{summary_start}+G{total_row}", {"color": DARK_GREEN})
    for c in range(5, 8):
        ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=CC_GRAY)
    cap2 = ws.cell(row=r, column=8, value="(Received YTD + Balance on Open POs)")
    cap2.font = Font(italic=True, size=9, color=DARK_GREEN)
    overflow.add(cap2.coordinate)
    r += 1

    summary_label(r, "CapEx Budget")
    cv = summary_value(r, capex_budget, {"color": "FFFFFF"})
    cv.fill = PatternFill("solid", fgColor=PURPLE)
    ws.cell(row=r, column=5).font = Font(bold=True, size=SUM_FONT, color="FFFFFF")
    for c in range(5, 8):
        ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=PURPLE)
    r += 1

    summary_label(r, "Budget Remaining")
    summary_value(r, f"=G{r-1}-G{r-2}")
    for c in range(5, 8):
        ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=LIGHT_YELLOW)
    r += 3

    # Column widths & freeze
    autosize_columns(ws, min_w=10, max_w=55, overflow_cells=overflow | cc_note_cells)
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 20
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 16
    ws.column_dimensions["I"].width = 16
    ws.freeze_panes = "A5"

    # ---- Per-vendor tabs ----
    vendor_all = defaultdict(list)
    for vl in all_cy_lines:
        vname = (vl.get("vendor") or "").strip() or "(No Vendor)"
        vendor_all[vname].append(vl)
    for l in lines:
        if l["vendor"] not in vendor_all:
            vendor_all[l["vendor"]] = []

    for vendor, vlines in sorted(vendor_all.items(), key=lambda kv: kv[0].lower()):
        sheet_name = safe_sheet_name(vendor)
        base = sheet_name
        suffix = 2
        while sheet_name in wb.sheetnames:
            sheet_name = f"{base[:28]}_{suffix}"
            suffix += 1
        vws = wb.create_sheet(sheet_name)

        vws.cell(row=1, column=1, value=f"{vendor} — CY{year} Equipment PO Activity").font = Font(bold=True, size=13, color=NAVY)
        vws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=9)
        vws.cell(row=2, column=1, value=f"As of {today.strftime('%B %d, %Y')} — includes all received & open POs").font = Font(italic=True, size=9, color="666666")

        vhdr = ["PO #", "Model / Description", "Status", "Qty Ordered", "Qty Received",
                "Qty Open", "Unit Cost", "Received $", "Open $"]
        hdr_row = 4
        for i, h in enumerate(vhdr, start=1):
            vws.cell(row=hdr_row, column=i, value=h)
        style_header(vws, hdr_row, len(vhdr))

        r2 = hdr_row + 1

        combined = []
        for vl in vlines:
            recv = safe_float(vl.get("received_amount"))
            opn = safe_float(vl.get("open_amount"))
            if recv == 0 and opn == 0:
                continue
            combined.append({
                "po_number": str(vl["po_number"]),
                "model": extract_model(vl.get("line_description", "")),
                "status": STATUS_MAP.get(vl.get("status_id"), f"STATUS_{vl.get('status_id')}"),
                "qty_ordered": safe_float(vl.get("qty_ordered")),
                "qty_received": safe_float(vl.get("qty_received")),
                "qty_open": safe_float(vl.get("qty_open")),
                "unit_amount": safe_float(vl.get("unit_amount")),
                "received_amount": recv,
                "open_amount": opn,
                "sort_order": vl.get("sort_order", 0),
            })
        # Also include open-only lines not in CY query (e.g. deferred POs with null date)
        for l in lines:
            if l["vendor"] == vendor and str(l["po_number"]) not in {c["po_number"] for c in combined}:
                combined.append({
                    "po_number": str(l["po_number"]),
                    "model": l["model"],
                    "status": l["header_status"],
                    "qty_ordered": l["qty_ordered"],
                    "qty_received": l["qty_received"],
                    "qty_open": l["qty_open"],
                    "unit_amount": l["unit_amount"],
                    "received_amount": l["received_amount_line"],
                    "open_amount": l["open_amount"],
                    "sort_order": l.get("sort_order", 0),
                })

        combined_sorted = sorted(combined, key=lambda x: (x["po_number"], x["sort_order"] or 0))
        for vl in combined_sorted:
            vws.cell(row=r2, column=1, value=vl["po_number"])
            vws.cell(row=r2, column=2, value=vl["model"])
            vws.cell(row=r2, column=3, value=vl["status"])
            c4 = vws.cell(row=r2, column=4, value=vl["qty_ordered"]); fmt_int(c4)
            c5 = vws.cell(row=r2, column=5, value=vl["qty_received"]); fmt_int(c5)
            c6 = vws.cell(row=r2, column=6, value=vl["qty_open"]); fmt_int(c6)
            c7 = vws.cell(row=r2, column=7, value=vl["unit_amount"]); fmt_money(c7)
            c8 = vws.cell(row=r2, column=8, value=vl["received_amount"]); fmt_money(c8)
            c9 = vws.cell(row=r2, column=9, value=vl["open_amount"]); fmt_money(c9)
            if (r2 - hdr_row) % 2 == 0:
                for c in range(1, 10):
                    vws.cell(row=r2, column=c).fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            r2 += 1

        last_v = r2 - 1
        if last_v >= hdr_row + 1:
            vws.cell(row=r2, column=7, value="Totals:").font = Font(bold=True, color="FFFFFF")
            vws.cell(row=r2, column=7).alignment = Alignment(horizontal="right")
            c_recv = vws.cell(row=r2, column=8, value=f"=SUM(H{hdr_row+1}:H{last_v})")
            fmt_money(c_recv); c_recv.font = Font(bold=True, color="FFFFFF")
            c_open = vws.cell(row=r2, column=9, value=f"=SUM(I{hdr_row+1}:I{last_v})")
            fmt_money(c_open); c_open.font = Font(bold=True, color="FFFFFF")
            for c in range(1, 10):
                vws.cell(row=r2, column=c).fill = PatternFill("solid", fgColor=DARK_GRAY)
                vws.cell(row=r2, column=c).font = Font(bold=True, color="FFFFFF")
            open_row = r2
            r2 += 2

            vws.cell(row=r2, column=1, value=f"Vendor CY{year} Summary — {vendor}").font = Font(bold=True, size=12, color=NAVY)
            r2 += 1
            vws.cell(row=r2, column=1, value=f"Total Received CY{year}:").font = Font(bold=True)
            cr = vws.cell(row=r2, column=4, value=f"=H{open_row}"); fmt_money(cr); cr.font = Font(bold=True)
            r2 += 1
            vws.cell(row=r2, column=1, value="Open Balance on Approved POs:").font = Font(bold=True)
            cr = vws.cell(row=r2, column=4, value=f"=I{open_row}"); fmt_money(cr); cr.font = Font(bold=True)
            r2 += 1
            vws.cell(row=r2, column=1, value="Combined CapEx Commitment with Vendor:").font = Font(bold=True)
            cr = vws.cell(row=r2, column=4, value=f"=D{r2-2}+D{r2-1}"); fmt_money(cr); cr.font = Font(bold=True, color="FFFFFF")
            for c in range(1, 10):
                vws.cell(row=r2, column=c).fill = PatternFill("solid", fgColor=NAVY)
                vws.cell(row=r2, column=c).font = Font(bold=True, color="FFFFFF")

        autosize_columns(vws, min_w=10, max_w=55)
        vws.freeze_panes = "A5"

    return wb


def archive_and_save(wb, output_path, archive_dir):
    """Move any existing Outstanding_POs*.xlsx files in the output directory to
    the archive with a timestamp suffix, then save the new workbook."""
    out_dir = os.path.dirname(output_path)
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(archive_dir, exist_ok=True)

    for old in glob.glob(os.path.join(out_dir, "Outstanding_POs*.xlsx")):
        try:
            ts = int(datetime.now().timestamp())
            dest = os.path.join(archive_dir, os.path.basename(old).replace(".xlsx", f"_archived_{ts}.xlsx"))
            shutil.copy2(old, dest)
            os.remove(old)
        except (PermissionError, OSError) as e:
            print(f"Skip archive for {old}: {e}")

    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Build the Outstanding POs Excel report")
    parser.add_argument("--open-po", required=True, help="Path to JSON of Query A results (open PO lines)")
    parser.add_argument("--all-cy", required=True, help="Path to JSON of Query B results (all CY vendor lines)")
    parser.add_argument("--ytd-received", type=float, required=True, help="YTD received total from Query C")
    parser.add_argument("--capex-budget", type=float, default=DEFAULT_CAPEX_BUDGET, help="CapEx budget (default $5M)")
    parser.add_argument("--today", default=None, help="Report date (YYYY-MM-DD). Defaults to today.")
    parser.add_argument("--output", default=None, help="Output .xlsx path")
    parser.add_argument("--archive-dir", default=DEFAULT_ARCHIVE, help="Archive directory for old reports")
    args = parser.parse_args()

    today = datetime.strptime(args.today, "%Y-%m-%d").date() if args.today else date.today()

    if args.output:
        output_path = args.output
    else:
        output_path = os.path.join(DEFAULT_CURRENT_REPORTS, f"Outstanding_POs_{today.isoformat()}.xlsx")

    with open(args.open_po) as f:
        raw_open = json.load(f)
    with open(args.all_cy) as f:
        all_cy = json.load(f)

    lines = load_and_filter_open_po(raw_open)
    print(f"Filtered line items: {len(lines)}")
    print(f"Distinct POs: {len({l['po_number'] for l in lines})}")

    wb = build_workbook(
        lines=lines,
        all_cy_lines=all_cy,
        today=today,
        ytd_received=args.ytd_received,
        capex_budget=args.capex_budget,
    )
    archive_and_save(wb, output_path, args.archive_dir)
    print(f"Saved: {output_path}")
    print(f"Sheets: {len(wb.sheetnames)} (1 Summary + {len(wb.sheetnames)-1} vendors)")


if __name__ == "__main__":
    main()
