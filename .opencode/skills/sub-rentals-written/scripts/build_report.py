#!/usr/bin/env python3
"""Build the Sub-Rentals Written Excel report.

Reads PO header + line item JSON from two Rental Advantage queries,
produces a formatted workbook with Vendor / Equipment / Site summary
tabs and one detail tab per vendor.

Usage:
    python build_report.py \\
        --headers /tmp/subrental_po_headers.json \\
        --lines   /tmp/subrental_po_lines.json \\
        --start   2026-01-01 \\
        --end     2026-04-27 \\
        --output  "~/claude/Current Reports/Sub_Rentals_2026-01-01_to_2026-04-27.xlsx"
"""
import argparse
import glob
import json
import os
import re
import shutil
from collections import defaultdict, Counter
from datetime import date, datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---- Paths ----
DEFAULT_CURRENT_REPORTS = "/sessions/confident-great-bardeen/mnt/Claude/Current Reports"
DEFAULT_ARCHIVE = "/sessions/confident-great-bardeen/mnt/Claude/Archive"

# Rental Advantage PO URL pattern (uses po.id UUID, not po.number)
RA_PO_URL_TEMPLATE = "https://portal.mainlight.com/advantage/purchase_orders/view/{po_id}"
RA_ORDER_URL_TEMPLATE = "https://portal.mainlight.com/advantage/orders/contract/Order.rental_contract_number:{contract_number}"  # corrected per Dave 2026-06-05 — uses contract # not UUID
HYPERLINK_BLUE = "0563C1"


def ra_po_url(po_id):
    """Build a clickable URL pointing to a PO in Rental Advantage."""
    if not po_id:
        return None
    return RA_PO_URL_TEMPLATE.format(po_id=po_id)


def estimate_description_row_height(text, chars_per_line=140, line_pt=14, min_height=22):
    """Estimate row height (in points) needed to display wrapped text.

    Counts hard line breaks and soft-wraps long lines based on an
    approximate chars-per-line for the merged row width on per-vendor
    detail tabs. Returns at least min_height."""
    if not text:
        return min_height
    visual_lines = 0
    for segment in str(text).split("\n"):
        seg = segment.strip()
        if not seg:
            visual_lines += 1
        else:
            visual_lines += max(1, (len(seg) + chars_per_line - 1) // chars_per_line)
    return max(min_height, visual_lines * line_pt + 4)


def style_po_link(cell, po_id):
    """Turn a PO# cell into a hyperlink to RA. No-op if po_id is missing."""
    url = ra_po_url(po_id)
    if not url:
        return
    cell.hyperlink = url
    cur = cell.font
    cell.font = Font(
        name=cur.name or "Arial",
        bold=cur.bold or False,
        size=cur.size or 10,
        color=HYPERLINK_BLUE,
        underline="single",
    )

# ---- Colors (match the other PO reports) ----
NAVY = "1F4E79"
LIGHT_BLUE = "D6E4F0"
DARK_GRAY = "4D4D4D"
LIGHT_YELLOW = "FFF2CC"
LIGHT_BROWN = "D2B48C"
PURPLE = "7030A0"
BORDER_COLOR = "B4C6D9"
BODY_COLOR = "333333"

# Tab strip color scheme — all-cool palette per Dave 2026-05-08.
# Three saturated darks at similar value for an even, scannable strip.
TAB_COLOR_SUMMARY  = "1F4E79"   # Navy — Vendor / Equipment / Site / ItemCode / PO Summary
TAB_COLOR_ITEMCODE = "2C7873"   # Teal — Featured fixture + SUBRENT* detail tabs
TAB_COLOR_VENDOR   = "5C4D8C"   # Slate Purple — per-vendor detail tabs

thin = Side(border_style="thin", color=BORDER_COLOR)
border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

# Generic placeholder item codes — not real fixture types
GENERIC_ITEM_CODES = {
    "SUBRENT", "BLANKBLANK", "SAFETY", "TAX", "SHIPPING",
}
GENERIC_PREFIXES = ("SUBRENT",)  # SUBRENTS60, SUBRENTSP3PIN, etc.

# Item categories to exclude from Equipment Summary, Site Summary, and
# per-vendor detail tabs. Vendor Summary still uses PO-header totals so
# vendor spend reflects everything they were paid in the window.
# Per Dave (2026-04-27) — these add noise without analytical value.
EXCLUDED_CATEGORIES = {
    "ACCESSORIES", "CASE", "FLUID", "HARDWARE", "MARKETING", "SALEITEMS",
}

# ItemCodes that bypass the category exclusion. These are placeholder
# codes (live under SALEITEMS) where the real fixture name is either in
# the item-master description (SUBRENT*) or in the line description
# (BLANKBLANK). Per Dave 2026-04-27.
CATEGORY_FILTER_BYPASS_CODES = {"BLANKBLANK", "NOTE"}  # NOTE added 2026-06-05 per Dave — used as a placeholder for sub-rental packages (e.g., Volt Lites Sceptron pkg PO #730131 → $73k linked to order line)
CATEGORY_FILTER_BYPASS_PREFIXES = ("SUBRENT",)


def is_bypass_code(code):
    if not code:
        return False
    c = code.strip().upper()
    if c in CATEGORY_FILTER_BYPASS_CODES:
        return True
    return any(c.startswith(p) for p in CATEGORY_FILTER_BYPASS_PREFIXES)


def is_mll_vendor(vendor_code, vendor_name):
    """Inter-site Main Light transfers — exclude from third-party
    sub-rental analysis (per Dave 2026-04-28). These are MLL <-> MLL
    inventory moves, not real sub-rentals from outside vendors."""
    code = (vendor_code or "").upper()
    name = (vendor_name or "").upper()
    if code.startswith("MLL"): return True
    if name.startswith("MAIN LIGHT"): return True
    return False


def apply_line_discounts(po_lines):
    """Apply per-line percentage_discount to each line's unit_cost and
    line_total, so downstream aggregations see post-discount values.

    Per Dave 2026-05-06: when a line has poi.percentage_discount > 0,
    the discount applies to the unit cost AND line total. Math:
        effective_unit_cost = amount * (1 - pct_disc/100)
        effective_line_total = amount_total * (1 - pct_disc/100)

    Mutates lines in place. Records `line_pct_disc_applied` and
    `line_pre_disc_unit` / `line_pre_disc_total` for transparency.
    Returns (count_lines_with_disc, total_discount_dollars)."""
    count = 0
    disc_total = 0.0
    for ln in po_lines:
        pct = safe_float(ln.get("line_pct_disc"))
        if pct <= 0:
            continue
        scale = 1.0 - (pct / 100.0)
        if scale < 0:
            scale = 0.0
        unit = safe_float(ln.get("unit_cost"))
        total = safe_float(ln.get("line_total"))
        ln["line_pre_disc_unit"] = unit
        ln["line_pre_disc_total"] = total
        ln["line_pct_disc_applied"] = pct
        ln["unit_cost"] = unit * scale
        ln["line_total"] = total * scale
        count += 1
        disc_total += total - (total * scale)
    return count, disc_total


def apply_header_discounts(po_headers, po_lines):
    """Apply header-level amount_discount as a derived percentage across
    each PO's paid lines, when a header dollar-amount discount is set
    and there's no line-level percentage_discount.

    Per Dave 2026-05-06:
      derived_pct = po.amount_discount / sum(paid non-tax line totals)
      effective_unit/line = raw × (1 − derived_pct)

    Only applies when no line on the PO already has
    poi.percentage_discount > 0 (those POs use the line-level path).
    Skips lines where line_total = 0 (throw-ins) and lines where
    item_code is "TAX" (taxes shouldn't be discounted).

    Mutates lines in place. Records pre-discount values and effective
    pct on each affected line. Returns (count_lines, total_disc_dollars)."""
    headers_by_id = {h["po_id"]: h for h in po_headers}
    lines_by_po = defaultdict(list)
    for ln in po_lines:
        lines_by_po[ln["po_id"]].append(ln)

    count = 0
    disc_total = 0.0
    for po_id, lines in lines_by_po.items():
        h = headers_by_id.get(po_id)
        if not h:
            continue
        amt_disc = safe_float(h.get("amount_discount"))
        if amt_disc <= 0:
            continue
        # Skip POs that have line-level discounts (those use the line path)
        if any(safe_float(ln.get("line_pct_disc")) > 0 for ln in lines):
            continue
        # Eligible: paid lines that aren't TAX
        eligible = [ln for ln in lines
                    if safe_float(ln.get("line_total")) > 0
                    and (ln.get("item_code") or "").upper() != "TAX"]
        denom = sum(safe_float(ln.get("line_total")) for ln in eligible)
        if denom <= 0:
            continue
        derived_pct = min(100.0, (amt_disc / denom) * 100.0)
        scale = 1.0 - (derived_pct / 100.0)
        for ln in eligible:
            unit = safe_float(ln.get("unit_cost"))
            total = safe_float(ln.get("line_total"))
            ln["line_pre_disc_unit"] = unit
            ln["line_pre_disc_total"] = total
            ln["line_pct_disc_applied"] = derived_pct
            ln["unit_cost"] = unit * scale
            ln["line_total"] = total * scale
            count += 1
            disc_total += total - (total * scale)
    return count, disc_total


def apply_tax_shipping_overhead(po_headers, po_lines):
    """Distribute each PO's tax + shipping ('overhead') proportionally
    across that PO's paid lines, so summed line costs reconcile to
    `po.amount_total` instead of just `po.amount_subtotal`.

    Per Dave 2026-05-07: tax and shipping are real money out the door
    and need to land in the margin math everywhere — Vendor / Equipment /
    Site / ItemCode summaries, per-vendor detail tabs.

    Math:
        ratio = (po.amount_tax + po.amount_shipping) / sum(paid line_total)
        effective_unit/line = raw × (1 + ratio)

    Eligibility (per Dave): ONLY apply to lines with line_total > 0.
    $0 throw-in lines don't pick up overhead.

    Mutates lines in place. Records `pre_overhead_unit` and
    `pre_overhead_total` for transparency. Returns
    (count_lines_touched, total_overhead_distributed)."""
    headers_by_id = {h["po_id"]: h for h in po_headers}
    lines_by_po = defaultdict(list)
    for ln in po_lines:
        lines_by_po[ln["po_id"]].append(ln)

    count = 0
    overhead_total = 0.0
    for po_id, lines in lines_by_po.items():
        h = headers_by_id.get(po_id)
        if not h:
            continue
        total_paid = safe_float(h.get("po_amount_total"))
        if total_paid <= 0:
            continue
        eligible = [ln for ln in lines if safe_float(ln.get("line_total")) > 0]
        denom = sum(safe_float(ln.get("line_total")) for ln in eligible)
        if denom <= 0:
            continue
        # Scale paid lines so they sum to total_paid. This absorbs both
        # tax+shipping AND any drift between line-discount math and the
        # header subtotal (e.g., when a 100% line discount isn't reflected
        # in header amount_discount).
        scale = total_paid / denom
        if scale <= 1.0:
            # No overhead to add — skip mutation
            continue
        for ln in eligible:
            unit = safe_float(ln.get("unit_cost"))
            total = safe_float(ln.get("line_total"))
            ln["pre_overhead_unit"] = unit
            ln["pre_overhead_total"] = total
            ln["unit_cost"] = unit * scale
            ln["line_total"] = total * scale
            count += 1
            overhead_total += total * (scale - 1.0)
    return count, overhead_total


def apply_proportional_revenue(po_lines, order_items):
    """Scale each linked line's billed revenue down to the share that the
    sub-rental actually supplied. Logic:

      proportion = min(1.0, po_qty / oi_qty)
      revenue_attributable = oi.amount_total * proportion

    The customer paid the full oi.amount_total for that order line. Of
    those units, MLL supplied (oi_qty - po_qty) from owned inventory and
    the sub-rental supplied po_qty. Only the sub-rented share of revenue
    is attributable to this PO line; the rest is internal MLL revenue.

    Mutates each line in place. Stores `billed_full` (pre-scale value)
    and `proportion` for transparency. Per Dave 2026-04-28."""
    oi_by_id = {oi["order_item_id"]: oi for oi in order_items}
    for ln in po_lines:
        oi_id = ln.get("order_item_id")
        if not oi_id:
            ln["billed_full"] = 0
            ln["proportion"] = 0
            ln["oi_qty"] = 0
            # Keep rental_billed as-is (probably 0 if unmatched)
            continue
        oi = oi_by_id.get(oi_id)
        if not oi:
            continue
        po_qty = safe_int(ln.get("qty_ordered"))
        oi_qty = safe_int(oi.get("quantity"))
        oi_full = safe_float(oi.get("amount_total"))
        ln["billed_full"] = oi_full
        ln["oi_qty"] = oi_qty
        if oi_qty > 0:
            proportion = min(1.0, po_qty / oi_qty)
            ln["proportion"] = proportion
            ln["rental_billed"] = oi_full * proportion
        else:
            ln["proportion"] = 0
            ln["rental_billed"] = 0


def heuristic_bucket(line_desc):
    """Sub-category for generic-coded lines (BLANKBLANK / bare SUBRENT)
    that have no item-master description, based on keywords in the line
    description. Helps cluster cases/racks/cables/etc.

    Only the FIRST LINE of the description is scanned — additional lines
    often carry order-metadata like '(52) Active, (3) Spare' that would
    pollute the bucketing."""
    first = (line_desc or "").split("\n")[0].strip().lower()
    d = first
    if not d:
        return "Generic - (blank desc)"
    if "case" in d:
        return "Generic - Case"
    if "rack" in d:
        return "Generic - Rack"
    if any(k in d for k in ("cable", "cord", "feeder", "jumper", "xlr")):
        return "Generic - Cable"
    if "lens" in d:
        return "Generic - Lens"
    if "psu" in d or "power supply" in d:
        return "Generic - PSU/Power"
    if "demo" in d or "spare" in d:
        return "Generic - Demo/Spare"
    return "Generic - Other Fixture"

# Vendor floor — vendors below this on Vendor Summary appear in a
# separate "below threshold" section but don't get a detail tab.
# Per Dave (lowered from $2,500 to $1,000 on 2026-05-07).
VENDOR_MIN_SPEND = 0.0  # Per Dave 2026-05-08: no floor by default — every vendor gets a detail tab. CLI flag --vendor-min-spend can override per-run.


def is_category_excluded(category):
    if not category:
        return False
    return category.strip().upper() in EXCLUDED_CATEGORIES


def safe_float(x):
    try:
        return float(x or 0)
    except Exception:
        return 0.0


def safe_int(x):
    try:
        return int(x or 0)
    except Exception:
        return 0


def date_str(s):
    if not s:
        return ""
    # JSON returns ISO strings; trim to YYYY-MM-DD
    return str(s)[:10]


def is_generic_code(code):
    if not code:
        return True
    c = code.strip().upper()
    if c in GENERIC_ITEM_CODES:
        return True
    for pfx in GENERIC_PREFIXES:
        if c.startswith(pfx):
            return True
    return False


def equipment_key(item_code, line_desc):
    """Build a normalized key for grouping equipment.

    For real ItemCodes: use the ItemCode.
    For generic SUBRENT/BLANKBLANK: use the line description (first line),
    title-cased + trimmed.
    """
    if not is_generic_code(item_code):
        return item_code.strip().upper()
    desc = (line_desc or "").split("\n")[0].strip()
    if not desc:
        return "(blank line)"
    return desc[:80]


def equipment_display(item_code, line_desc, item_master_desc):
    """The human-friendly name for the equipment."""
    desc = (line_desc or "").split("\n")[0].strip()
    if not is_generic_code(item_code):
        if item_master_desc:
            return f"{item_master_desc} ({item_code})"
        return item_code
    return desc or "(blank)"


def style_header_row(ws, row, col_count):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=12)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border_all
    ws.row_dimensions[row].height = 34


def style_total_row(ws, row, col_count, fill=DARK_GRAY, color="FFFFFF"):
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.font = Font(name="Arial", bold=True, color=color, size=11)
        cell.border = border_all


def fmt_money(cell):
    cell.number_format = '"$"#,##0.00'


def fmt_int(cell):
    cell.number_format = "#,##0"


def autosize_columns(ws, min_w=10, max_w=55, padding=2):
    for col_cells in ws.columns:
        letter = None
        max_len = 0
        for c in col_cells:
            if hasattr(c, "column_letter"):
                letter = c.column_letter
            val = c.value
            if val is None:
                continue
            s = str(val)
            for line in s.split("\n"):
                if len(line) > max_len:
                    max_len = len(line)
        if letter:
            w = min(max(max_len + padding, min_w), max_w)
            ws.column_dimensions[letter].width = w


def write_title(ws, text, col_count, row=1, size=14):
    ws.cell(row=row, column=1, value=text)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_count)
    cell = ws.cell(row=row, column=1)
    cell.font = Font(name="Arial", bold=True, color=NAVY, size=size)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 26


def write_window(ws, start, end, col_count, row=2):
    ws.cell(row=row, column=1, value=f"Date Range:  {start}  through  {end}")
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=col_count)
    cell = ws.cell(row=row, column=1)
    cell.fill = PatternFill("solid", fgColor=PURPLE)
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


# ---------------------------------------------------------------------------
# Tab builders
# ---------------------------------------------------------------------------

def margin_pct(billed, cost):
    """Margin % off billed (so 0.6 means we kept 60% of what we billed)."""
    if billed <= 0:
        return None
    return (billed - cost) / billed


def build_vendor_summary(ws, vendor_aggregates, start, end,
                         vendor_tab_map=None, below_threshold_aggs=None):
    """When vendor_tab_map is provided, vendor names become clickable
    internal links to the matching per-vendor detail tab. When
    below_threshold_aggs is provided, those vendors render in a separate
    section below the TOTAL row (no hyperlinks since they have no detail tabs)."""
    if vendor_tab_map is None:
        vendor_tab_map = {}
    if below_threshold_aggs is None:
        below_threshold_aggs = {}
    cols = ["Vendor", "# of POs", "Total Lines", "Total Quantity",
            "Subtotal", "Tax", "Shipping", "Total Paid",
            "Billed Revenue", "Margin $", "Margin %",
            "Avg per PO", "First PO Date", "Last PO Date"]

    write_title(ws, f"Sub-Rental Vendor Summary", len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    header_row = 4
    for i, h in enumerate(cols, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, len(cols))

    # Sort by total_paid desc
    sorted_vendors = sorted(vendor_aggregates.items(),
                            key=lambda kv: -kv[1]["total_paid"])

    r = header_row + 1
    for vendor, agg in sorted_vendors:
        avg = agg["total_paid"] / agg["po_count"] if agg["po_count"] else 0
        billed = agg["billed_revenue"]
        # Vendor margin uses Total Paid (everything wired to the vendor)
        # — independent of category filters that affect Equipment/Site/
        # ItemCode views. Per Dave 2026-05-07.
        margin_dollars = billed - agg["total_paid"]
        mp = margin_pct(billed, agg["total_paid"])
        row_vals = [
            vendor or "(No Vendor)",
            agg["po_count"],
            agg["line_count"],
            agg["total_qty"],
            agg["subtotal"],
            agg["tax"],
            agg["shipping"],
            agg["total_paid"],
            billed,
            margin_dollars,
            mp,
            avg,
            agg["first_date"] or "",
            agg["last_date"] or "",
        ]
        for i, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.border = border_all
            cell.font = Font(name="Arial", color=BODY_COLOR, size=11)
            if (r - header_row) % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            if i in (2, 3, 4):
                fmt_int(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i in (5, 6, 7, 8, 9, 10, 12):
                fmt_money(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i == 11:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            elif i in (13, 14):
                cell.alignment = Alignment(horizontal="center")
            # Vendor name (col 1) → internal hyperlink to detail tab
            if i == 1:
                tab_name = vendor_tab_map.get(vendor)
                if tab_name:
                    cell.hyperlink = f"#'{tab_name}'!A1"
                    cell.font = Font(
                        name="Arial", bold=True, size=11,
                        color=HYPERLINK_BLUE, underline="single",
                    )
        r += 1

    # Total row
    total_row = r
    total_billed = sum(a["billed_revenue"] for a in vendor_aggregates.values())
    # Cost basis = Total Paid (matches per-row math; ignores category filter)
    total_cost = sum(a["total_paid"] for a in vendor_aggregates.values())
    ws.cell(row=total_row, column=1, value="TOTAL")
    ws.cell(row=total_row, column=2, value=sum(a["po_count"] for a in vendor_aggregates.values()))
    ws.cell(row=total_row, column=3, value=sum(a["line_count"] for a in vendor_aggregates.values()))
    ws.cell(row=total_row, column=4, value=sum(a["total_qty"] for a in vendor_aggregates.values()))
    ws.cell(row=total_row, column=5, value=sum(a["subtotal"] for a in vendor_aggregates.values()))
    ws.cell(row=total_row, column=6, value=sum(a["tax"] for a in vendor_aggregates.values()))
    ws.cell(row=total_row, column=7, value=sum(a["shipping"] for a in vendor_aggregates.values()))
    grand_total = sum(a["total_paid"] for a in vendor_aggregates.values())
    ws.cell(row=total_row, column=8, value=grand_total)
    ws.cell(row=total_row, column=9, value=total_billed)
    ws.cell(row=total_row, column=10, value=total_billed - total_cost)
    mp = margin_pct(total_billed, total_cost)
    ws.cell(row=total_row, column=11, value=mp)
    style_total_row(ws, total_row, len(cols))
    for c in (2, 3, 4):
        fmt_int(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    for c in (5, 6, 7, 8, 9, 10):
        fmt_money(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    ws.cell(row=total_row, column=11).number_format = "0.0%"
    ws.cell(row=total_row, column=11).alignment = Alignment(horizontal="right")

    # Below-threshold section (vendors under VENDOR_MIN_SPEND) — listed
    # for visibility, no detail tabs created. Per Dave 2026-05-07.
    if below_threshold_aggs:
        r = total_row + 2  # 1-row gap below TOTAL
        # Section banner
        banner_row = r
        ws.cell(row=banner_row, column=1,
                value=f"BELOW THRESHOLD — vendors under ${VENDOR_MIN_SPEND:,.0f} window-total "
                      f"(no detail tab; informational only)")
        ws.merge_cells(start_row=banner_row, start_column=1,
                       end_row=banner_row, end_column=len(cols))
        bcell = ws.cell(row=banner_row, column=1)
        bcell.fill = PatternFill("solid", fgColor=LIGHT_BROWN)
        bcell.font = Font(name="Arial", bold=True, color=BODY_COLOR, size=11)
        bcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        bcell.border = border_all
        ws.row_dimensions[banner_row].height = 22
        r += 1

        # Sort below-threshold by total_paid desc
        below_sorted = sorted(below_threshold_aggs.items(),
                              key=lambda kv: -kv[1]["total_paid"])
        bt_first = r
        for vendor, agg in below_sorted:
            avg = agg["total_paid"] / agg["po_count"] if agg["po_count"] else 0
            billed = agg["billed_revenue"]
            margin_dollars = billed - agg["total_paid"]
            mp = margin_pct(billed, agg["total_paid"])
            row_vals = [
                vendor or "(No Vendor)",
                agg["po_count"], agg["line_count"], agg["total_qty"],
                agg["subtotal"], agg["tax"], agg["shipping"], agg["total_paid"],
                billed, margin_dollars, mp, avg,
                agg["first_date"] or "", agg["last_date"] or "",
            ]
            for i, v in enumerate(row_vals, start=1):
                cell = ws.cell(row=r, column=i, value=v)
                cell.border = border_all
                cell.font = Font(name="Arial", color=BODY_COLOR, size=11)
                if (r - bt_first) % 2 == 1:
                    cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
                if i in (2, 3, 4):
                    fmt_int(cell)
                    cell.alignment = Alignment(horizontal="right")
                elif i in (5, 6, 7, 8, 9, 10, 12):
                    fmt_money(cell)
                    cell.alignment = Alignment(horizontal="right")
                elif i == 11:
                    cell.number_format = "0.0%"
                    cell.alignment = Alignment(horizontal="right")
                elif i in (13, 14):
                    cell.alignment = Alignment(horizontal="center")
            r += 1

        # Below-threshold subtotal row
        bt_sub_row = r
        bt_total_paid = sum(a["total_paid"] for a in below_threshold_aggs.values())
        bt_billed = sum(a["billed_revenue"] for a in below_threshold_aggs.values())
        bt_margin = bt_billed - bt_total_paid
        bt_mp = margin_pct(bt_billed, bt_total_paid)
        ws.cell(row=bt_sub_row, column=1, value="Below-Threshold Subtotal")
        ws.cell(row=bt_sub_row, column=2,
                value=sum(a["po_count"] for a in below_threshold_aggs.values()))
        ws.cell(row=bt_sub_row, column=3,
                value=sum(a["line_count"] for a in below_threshold_aggs.values()))
        ws.cell(row=bt_sub_row, column=4,
                value=sum(a["total_qty"] for a in below_threshold_aggs.values()))
        ws.cell(row=bt_sub_row, column=5,
                value=sum(a["subtotal"] for a in below_threshold_aggs.values()))
        ws.cell(row=bt_sub_row, column=6,
                value=sum(a["tax"] for a in below_threshold_aggs.values()))
        ws.cell(row=bt_sub_row, column=7,
                value=sum(a["shipping"] for a in below_threshold_aggs.values()))
        ws.cell(row=bt_sub_row, column=8, value=bt_total_paid)
        ws.cell(row=bt_sub_row, column=9, value=bt_billed)
        ws.cell(row=bt_sub_row, column=10, value=bt_margin)
        ws.cell(row=bt_sub_row, column=11, value=bt_mp)
        style_total_row(ws, bt_sub_row, len(cols), fill=DARK_GRAY)
        for c in (2, 3, 4):
            fmt_int(ws.cell(row=bt_sub_row, column=c))
            ws.cell(row=bt_sub_row, column=c).alignment = Alignment(horizontal="right")
        for c in (5, 6, 7, 8, 9, 10):
            fmt_money(ws.cell(row=bt_sub_row, column=c))
            ws.cell(row=bt_sub_row, column=c).alignment = Alignment(horizontal="right")
        ws.cell(row=bt_sub_row, column=11).number_format = "0.0%"
        ws.cell(row=bt_sub_row, column=11).alignment = Alignment(horizontal="right")

    # widths
    widths = {1: 32, 2: 11, 3: 13, 4: 16, 5: 16, 6: 12, 7: 14, 8: 18,
              9: 17, 10: 14, 11: 11, 12: 14, 13: 14, 14: 14}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A5"
    # Enable per-column sort/filter dropdowns on header row.
    # Range covers ONLY the main (above-threshold) table, not the
    # below-threshold section — sorting that would jumble it.
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cols))}{total_row - 1}"


def build_itemcode_summary(ws, entries, start, end):
    """ItemCode Summary tab — one row per featured/SUBRENT* ItemCode that
    has its own detail tab. Tab Label cells link to the detail tabs.

    Each `entry` is a dict with: tab_label, tab_name, item_code,
    master_desc, lines (the filtered_lines for that code).
    """
    cols = ["Tab Label", "ItemCode", "Master Description", "# of POs",
            "# of Vendors", "Total Qty", "Total Cost", "Billed Revenue",
            "Margin $", "Margin %", "Auto-Match Lines"]

    write_title(ws, "ItemCode Summary — Featured Fixtures + SUBRENT* placeholders",
                len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    header_row = 4
    for i, h in enumerate(cols, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, len(cols))

    # Sort by total cost desc
    def total_cost(entry):
        return sum(ln["scaled_line_total"] for ln in entry["lines"])
    entries_sorted = sorted(entries, key=lambda e: -total_cost(e))

    r = header_row + 1
    grand_qty = 0
    grand_cost = 0.0
    grand_billed = 0.0
    grand_auto = 0
    for entry in entries_sorted:
        lines = entry["lines"]
        qty = sum(ln["qty"] for ln in lines)
        cost = sum(ln["scaled_line_total"] for ln in lines)
        billed = sum(ln["billed"] for ln in lines)
        margin = billed - cost
        mp = margin_pct(billed, cost)
        po_count = len({ln["po_number"] for ln in lines})
        vendor_count = len({ln["vendor_name"] for ln in lines})
        auto_count = sum(1 for ln in lines if ln.get("auto_matched"))

        row_vals = [
            entry["tab_label"],
            entry["item_code"],
            entry.get("master_desc") or "",
            po_count, vendor_count, qty, cost, billed, margin, mp, auto_count,
        ]
        for i, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.border = border_all
            cell.font = Font(name="Arial", color=BODY_COLOR, size=11)
            if (r - header_row) % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            if i in (4, 5, 6, 11):
                fmt_int(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i in (7, 8, 9):
                fmt_money(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i == 10:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left", indent=1)
            # Tab Label (col 1) → internal hyperlink to the detail tab
            if i == 1:
                tab_name = entry["tab_name"]
                if tab_name:
                    cell.hyperlink = f"#'{tab_name}'!A1"
                    cell.font = Font(
                        name="Arial", bold=True, size=11,
                        color=HYPERLINK_BLUE, underline="single",
                    )
        grand_qty += qty
        grand_cost += cost
        grand_billed += billed
        grand_auto += auto_count
        r += 1

    # Total row
    total_row = r
    ws.cell(row=total_row, column=1, value="TOTAL")
    ws.cell(row=total_row, column=4, value=sum(len({ln["po_number"] for ln in e["lines"]}) for e in entries_sorted))
    ws.cell(row=total_row, column=5, value=sum(len({ln["vendor_name"] for ln in e["lines"]}) for e in entries_sorted))
    ws.cell(row=total_row, column=6, value=grand_qty)
    ws.cell(row=total_row, column=7, value=grand_cost)
    ws.cell(row=total_row, column=8, value=grand_billed)
    ws.cell(row=total_row, column=9, value=grand_billed - grand_cost)
    ws.cell(row=total_row, column=10, value=margin_pct(grand_billed, grand_cost))
    ws.cell(row=total_row, column=11, value=grand_auto)
    style_total_row(ws, total_row, len(cols))
    for c in (4, 5, 6, 11):
        fmt_int(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    for c in (7, 8, 9):
        fmt_money(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    ws.cell(row=total_row, column=10).number_format = "0.0%"
    ws.cell(row=total_row, column=10).alignment = Alignment(horizontal="right")

    widths = {1: 22, 2: 22, 3: 38, 4: 9, 5: 11, 6: 11, 7: 14, 8: 16, 9: 14, 10: 11, 11: 14}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cols))}{total_row - 1}"


def build_po_summary(ws, po_headers, filtered_lines, vendor_aggregates,
                     canceled_po_ids, vendor_tab_map, po_row_map,
                     start, end, site_filter=None):
    """One row per included PO. Columns include vendor, dates, site,
    status, customer order #, line count, qty, subtotal/tax/shipping,
    total paid, billed revenue, margin. PO# cell hyperlinks to the
    matching PO header band on the per-vendor detail tab. Vendor cell
    hyperlinks to the vendor tab top.

    Pulls line-level data (qty, billed, line counts) from `filtered_lines`
    so totals reconcile with Vendor / Equipment / Site / ItemCode summary
    tabs. PO header values (subtotal/tax/shipping/total_paid) come from
    the raw PO header — same methodology as Vendor Summary.

    `site_filter` (optional, per Dave 2026-05-08): if set to a site_code
    (e.g., "DE", "NV", "NJ"), only include POs from that site. Used by
    the per-site PO Summary tabs."""
    cols = [
        "PO #", "PO Date", "Vendor", "Site", "Status", "Order #",
        "Order Status",                # NEW — per Dave 2026-06-05
        "Pickup", "Return", "# Lines", "Total Qty",
        "Subtotal", "Tax", "Shipping", "Total Paid",
        "Billed Revenue", "Margin $", "Margin %", "Header Disc",
    ]

    title = (f"PO Summary — {site_filter} only" if site_filter
             else "PO Summary — every PO with margin")
    write_title(ws, title, len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    header_row = 4
    for i, h in enumerate(cols, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, len(cols))

    # Index filtered_lines by PO
    lines_by_po = defaultdict(list)
    for ln in filtered_lines:
        lines_by_po[ln["po_id"]].append(ln)

    # Build PO summaries — only POs whose vendor is above-threshold and
    # not canceled.
    above_thresh_vendors = set(vendor_aggregates.keys())
    rows = []
    for h in po_headers:
        po_id = h["po_id"]
        if po_id in canceled_po_ids:
            continue
        if is_mll_vendor(h.get("vendor_code"), h.get("vendor_name")):
            continue
        vendor_name = (h.get("vendor_name") or h.get("vendor_code") or "(No Vendor)").strip()
        if vendor_name not in above_thresh_vendors:
            continue
        # Per-site filter (per Dave 2026-05-08) — used by per-site PO Summary tabs
        if site_filter is not None:
            ho_site = (h.get("site_code") or "").strip()
            if ho_site.upper() != site_filter.upper():
                continue
        po_lines_for_this = lines_by_po.get(po_id, [])
        # Filtered_lines are already paid (raw_line_total>0 or pre_disc>0
        # check happened during aggregate), so all included lines count.
        paid_lines = po_lines_for_this
        qty = sum(safe_int(ln.get("qty")) for ln in paid_lines)
        billed = sum(safe_float(ln.get("billed")) for ln in po_lines_for_this)
        total_paid = safe_float(h.get("po_amount_total"))
        margin_d = billed - total_paid
        mp = margin_pct(billed, total_paid)
        # Use the first non-empty rental_order_number among lines
        order_num = next((ln.get("rental_order_number") for ln in po_lines_for_this
                          if ln.get("rental_order_number")), "")
        # Header discount note
        amt_disc = safe_float(h.get("amount_discount"))
        pct_disc = safe_float(h.get("percentage_discount"))
        disc_parts = []
        if amt_disc > 0:
            disc_parts.append(f"$-{amt_disc:,.2f}")
        if pct_disc > 0:
            disc_parts.append(f"-{pct_disc:.0f}%")
        hdr_disc = " / ".join(disc_parts) if disc_parts else ""
        rows.append({
            "po_number": h.get("po_number") or "",
            "po_id": po_id,
            "po_date_str": h.get("po_date_str") or "",
            "vendor_name": vendor_name,
            "site_label": (h.get("site_code") or "").strip() or "",
            "status_title": h.get("status_title") or "",
            "order_num": order_num or "",
            "order_uuid": h.get("order_uuid") or "",
            "order_status": h.get("order_status") or "",
            "pickup": h.get("pickup_str") or "",
            "return_str": h.get("return_str") or "",
            "line_count": len(paid_lines),
            "qty": qty,
            "subtotal": safe_float(h.get("po_amount_subtotal")),
            "tax": safe_float(h.get("po_amount_tax")),
            "shipping": safe_float(h.get("po_amount_shipping")),
            "total_paid": total_paid,
            "billed": billed,
            "margin_d": margin_d,
            "mp": mp,
            "hdr_disc": hdr_disc,
        })

    # Sort by total_paid desc by default
    rows.sort(key=lambda x: -x["total_paid"])

    r = header_row + 1
    for row in rows:
        vals = [
            row["po_number"], row["po_date_str"], row["vendor_name"],
            row["site_label"], row["status_title"], row["order_num"],
            row["order_status"],          # NEW column 7 — order status
            row["pickup"], row["return_str"], row["line_count"],
            row["qty"], row["subtotal"], row["tax"], row["shipping"],
            row["total_paid"], row["billed"], row["margin_d"], row["mp"],
            row["hdr_disc"],
        ]
        for i, v in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.border = border_all
            cell.font = Font(name="Arial", color=BODY_COLOR, size=10)
            if (r - header_row) % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            if i in (10, 11):
                fmt_int(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i in (12, 13, 14, 15, 16, 17):
                fmt_money(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i == 18:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            elif i in (1, 2, 4, 5, 6, 7, 8, 9):
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.alignment = Alignment(horizontal="left", indent=1)

            # Hyperlink: PO# → per-vendor detail tab + specific row
            if i == 1 and v:
                target = po_row_map.get(row["po_id"])
                if target:
                    tab_name, target_row = target
                    cell.hyperlink = f"#'{tab_name}'!A{target_row}"
                    cell.font = Font(name="Arial", bold=True, size=10,
                                     color=HYPERLINK_BLUE, underline="single")
            # Hyperlink: Vendor → vendor tab top
            if i == 3 and v:
                tab_name = vendor_tab_map.get(row["vendor_name"])
                if tab_name:
                    cell.hyperlink = f"#'{tab_name}'!A1"
                    cell.font = Font(name="Arial", size=10,
                                     color=HYPERLINK_BLUE, underline="single")
            # Hyperlink: Order # → RA order view by rental_contract_number
            # (per Dave 2026-06-05 — UUID-based URL doesn't work, contract # does)
            if i == 6 and v:
                cell.hyperlink = RA_ORDER_URL_TEMPLATE.format(contract_number=v)
                cell.font = Font(name="Arial", bold=True, size=10,
                                 color=HYPERLINK_BLUE, underline="single")
        r += 1

    # Total row — column refs shifted by +1 starting from col 10 due to inserted Order Status at col 7
    total_row = r
    ws.cell(row=total_row, column=1, value="TOTAL")
    ws.cell(row=total_row, column=10, value=sum(x["line_count"] for x in rows))
    ws.cell(row=total_row, column=11, value=sum(x["qty"] for x in rows))
    ws.cell(row=total_row, column=12, value=sum(x["subtotal"] for x in rows))
    ws.cell(row=total_row, column=13, value=sum(x["tax"] for x in rows))
    ws.cell(row=total_row, column=14, value=sum(x["shipping"] for x in rows))
    tot_paid_sum = sum(x["total_paid"] for x in rows)
    tot_billed_sum = sum(x["billed"] for x in rows)
    ws.cell(row=total_row, column=15, value=tot_paid_sum)
    ws.cell(row=total_row, column=16, value=tot_billed_sum)
    ws.cell(row=total_row, column=17, value=tot_billed_sum - tot_paid_sum)
    ws.cell(row=total_row, column=18, value=margin_pct(tot_billed_sum, tot_paid_sum))
    style_total_row(ws, total_row, len(cols))
    for c in (10, 11):
        fmt_int(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    for c in (12, 13, 14, 15, 16, 17):
        fmt_money(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    ws.cell(row=total_row, column=18).number_format = "0.0%"
    ws.cell(row=total_row, column=18).alignment = Alignment(horizontal="right")

    # Widths shift by +1 from col 7 onward; col 7 (Order Status) gets 13
    widths = {1: 9, 2: 12, 3: 30, 4: 6, 5: 14, 6: 11, 7: 13, 8: 12, 9: 12,
              10: 9, 11: 11, 12: 13, 13: 11, 14: 11, 15: 14, 16: 16,
              17: 14, 18: 11, 19: 18}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cols))}{total_row - 1}"


def build_equipment_summary(ws, equipment_aggregates, start, end, site_lookup):
    cols = ["Equipment", "ItemCode", "Category", "# of POs", "Total Quantity",
            "Total Spend", "Billed Revenue", "Margin $", "Margin %",
            "Avg Unit Cost",
            "DE Qty", "NV Qty", "NJ Qty", "MC Qty",
            "Vendors Used"]

    write_title(ws, "Sub-Rental Equipment Summary", len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    header_row = 4
    for i, h in enumerate(cols, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, len(cols))

    # Sort: Category (asc) → Description (asc) → Total Quantity (desc)
    sorted_equip = sorted(
        equipment_aggregates.items(),
        key=lambda kv: (
            (kv[1].get("category") or "").upper(),
            (kv[1].get("display") or "").upper(),
            -kv[1]["total_qty"],
        ),
    )

    r = header_row + 1
    for key, agg in sorted_equip:
        avg_unit = (agg["total_spend"] / agg["total_qty"]) if agg["total_qty"] else 0
        site_qty = agg["site_qty"]
        vendors = ", ".join(sorted(agg["vendors"]))
        billed = agg["billed_revenue"]
        margin_dollars = billed - agg["total_spend"]
        mp = margin_pct(billed, agg["total_spend"])
        row_vals = [
            agg["display"],
            agg["item_code_display"],
            agg["category"] or "",
            len(agg["po_set"]),
            agg["total_qty"],
            agg["total_spend"],
            billed,
            margin_dollars,
            mp,
            avg_unit,
            site_qty.get("DE", 0),
            site_qty.get("NV", 0),
            site_qty.get("NJ", 0),
            site_qty.get("MC", 0),
            vendors,
        ]
        for i, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.border = border_all
            cell.font = Font(name="Arial", color=BODY_COLOR, size=11)
            if (r - header_row) % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            if i in (4, 5, 11, 12, 13, 14):
                fmt_int(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i in (6, 7, 8, 10):
                fmt_money(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i == 9:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            elif i == 15:
                cell.alignment = Alignment(horizontal="left", wrap_text=True)
        r += 1

    total_row = r
    total_spend_e = sum(a["total_spend"] for a in equipment_aggregates.values())
    total_billed_e = sum(a["billed_revenue"] for a in equipment_aggregates.values())
    ws.cell(row=total_row, column=1, value="TOTAL")
    ws.cell(row=total_row, column=4, value=sum(len(a["po_set"]) for a in equipment_aggregates.values()))
    ws.cell(row=total_row, column=5, value=sum(a["total_qty"] for a in equipment_aggregates.values()))
    ws.cell(row=total_row, column=6, value=total_spend_e)
    ws.cell(row=total_row, column=7, value=total_billed_e)
    ws.cell(row=total_row, column=8, value=total_billed_e - total_spend_e)
    ws.cell(row=total_row, column=9, value=margin_pct(total_billed_e, total_spend_e))
    for site_key, col_idx in (("DE", 11), ("NV", 12), ("NJ", 13), ("MC", 14)):
        ws.cell(row=total_row, column=col_idx,
                value=sum(a["site_qty"].get(site_key, 0) for a in equipment_aggregates.values()))
    style_total_row(ws, total_row, len(cols))
    for c in (4, 5, 11, 12, 13, 14):
        fmt_int(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    for c in (6, 7, 8):
        fmt_money(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    ws.cell(row=total_row, column=9).number_format = "0.0%"
    ws.cell(row=total_row, column=9).alignment = Alignment(horizontal="right")

    widths = {1: 42, 2: 22, 3: 24, 4: 10, 5: 14, 6: 16, 7: 17, 8: 14, 9: 11, 10: 14,
              11: 9, 12: 9, 13: 9, 14: 9, 15: 36}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cols))}{total_row - 1}"


def build_site_summary(ws, site_aggregates, start, end):
    # "Top Equipment" column removed per Dave 2026-05-08 — site-level
    # equipment data lives on the Equipment Summary / per-vendor tabs.
    cols = ["Site", "# of POs", "Total Lines", "Total Quantity", "Total Spend",
            "Billed Revenue", "Margin $", "Margin %",
            "Top Vendor"]

    write_title(ws, "Sub-Rental Site Summary", len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    header_row = 4
    for i, h in enumerate(cols, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header_row(ws, header_row, len(cols))

    sorted_sites = sorted(site_aggregates.items(),
                          key=lambda kv: -kv[1]["total_spend"])

    r = header_row + 1
    for site, agg in sorted_sites:
        top_vendor = max(agg["vendor_spend"].items(), key=lambda kv: kv[1])[0] if agg["vendor_spend"] else ""
        billed = agg["billed_revenue"]
        margin_dollars = billed - agg["total_spend"]
        mp = margin_pct(billed, agg["total_spend"])
        row_vals = [site or "(no site)", agg["po_count"], agg["line_count"],
                    agg["total_qty"], agg["total_spend"], billed,
                    margin_dollars, mp, top_vendor]
        for i, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.border = border_all
            cell.font = Font(name="Arial", color=BODY_COLOR, size=11)
            if (r - header_row) % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            if i in (2, 3, 4):
                fmt_int(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i in (5, 6, 7):
                fmt_money(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i == 8:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
        r += 1

    total_row = r
    total_spend_s = sum(a["total_spend"] for a in site_aggregates.values())
    total_billed_s = sum(a["billed_revenue"] for a in site_aggregates.values())
    ws.cell(row=total_row, column=1, value="TOTAL")
    ws.cell(row=total_row, column=2, value=sum(a["po_count"] for a in site_aggregates.values()))
    ws.cell(row=total_row, column=3, value=sum(a["line_count"] for a in site_aggregates.values()))
    ws.cell(row=total_row, column=4, value=sum(a["total_qty"] for a in site_aggregates.values()))
    ws.cell(row=total_row, column=5, value=total_spend_s)
    ws.cell(row=total_row, column=6, value=total_billed_s)
    ws.cell(row=total_row, column=7, value=total_billed_s - total_spend_s)
    ws.cell(row=total_row, column=8, value=margin_pct(total_billed_s, total_spend_s))
    style_total_row(ws, total_row, len(cols))
    for c in (2, 3, 4):
        fmt_int(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    for c in (5, 6, 7):
        fmt_money(ws.cell(row=total_row, column=c))
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="right")
    ws.cell(row=total_row, column=8).number_format = "0.0%"
    ws.cell(row=total_row, column=8).alignment = Alignment(horizontal="right")

    widths = {1: 14, 2: 11, 3: 13, 4: 16, 5: 16, 6: 17, 7: 14, 8: 11, 9: 28}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cols))}{total_row - 1}"


def build_subrent_code_detail(ws, item_code, lines, start, end):
    """One tab per SUBRENT* ItemCode showing every PO line for that
    code in the window, plus a summary block."""
    # Header summary block
    cols = ["PO #", "PO Date", "Vendor", "Site", "Status", "Description",
            "Qty", "Unit Cost", "Line Cost", "Billed Rev", "Margin $",
            "Margin %", "Order #", "Auto?"]

    # Title — include master desc if any line has it
    master_desc = next((ln.get("item_master_desc") for ln in lines
                        if ln.get("item_master_desc")), None)
    title_text = f"{item_code}"
    if master_desc:
        title_text += f"  —  {master_desc}"
    write_title(ws, title_text, len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    # Row 3: "↩ Return to ItemCode Summary" link button
    ws.cell(row=3, column=1, value="↩ Return to ItemCode Summary")
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(cols))
    nav = ws.cell(row=3, column=1)
    nav.hyperlink = "#'ItemCode Summary'!A1"
    nav.font = Font(name="Arial", bold=True, size=11,
                    color=HYPERLINK_BLUE, underline="single")
    nav.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    nav.fill = PatternFill("solid", fgColor=LIGHT_YELLOW)
    nav.border = border_all
    ws.row_dimensions[3].height = 20

    # Aggregate stats
    total_qty = sum(ln["qty"] for ln in lines)
    total_cost = sum(ln["scaled_line_total"] for ln in lines)
    total_billed = sum(ln["billed"] for ln in lines)
    margin_total = total_billed - total_cost
    mp = margin_pct(total_billed, total_cost)
    distinct_pos = len({ln["po_number"] for ln in lines})
    distinct_vendors = len({ln["vendor_name"] for ln in lines})
    auto_matched_count = sum(1 for ln in lines if ln.get("auto_matched"))

    summary_rows = [
        ("# of POs", distinct_pos, fmt_int),
        ("# of Vendors", distinct_vendors, fmt_int),
        ("Total Qty", total_qty, fmt_int),
        ("Total Cost", total_cost, fmt_money),
        ("Billed Revenue", total_billed, fmt_money),
        ("Margin $", margin_total, fmt_money),
        ("Margin %", mp, "pct"),
        ("Auto-matched lines", auto_matched_count, fmt_int),
    ]
    r = 5
    for label, value, fmt in summary_rows:
        lbl_cell = ws.cell(row=r, column=1, value=label)
        lbl_cell.font = Font(name="Arial", bold=True, color=BODY_COLOR, size=11)
        lbl_cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        lbl_cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
        lbl_cell.border = border_all
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        # value spans 2 cells too
        v_cell = ws.cell(row=r, column=3, value=value if value is not None else "")
        v_cell.font = Font(name="Arial", bold=True, color=NAVY, size=11)
        v_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        v_cell.border = border_all
        if fmt == fmt_money:
            fmt_money(v_cell)
        elif fmt == fmt_int:
            fmt_int(v_cell)
        elif fmt == "pct":
            v_cell.number_format = "0.0%"
        r += 1

    # Line table — header
    table_header_row = r + 1
    for i, h in enumerate(cols, start=1):
        ws.cell(row=table_header_row, column=i, value=h)
    style_header_row(ws, table_header_row, len(cols))
    r = table_header_row + 1

    # Sort lines: PO date ascending, then PO number, then vendor
    sorted_lines = sorted(
        lines,
        key=lambda ln: (
            ln.get("po_date_str") or "",
            str(ln.get("po_number") or ""),
            ln.get("vendor_name") or "",
        ),
    )

    line_idx = 0
    for ln in sorted_lines:
        line_idx += 1
        margin_d = ln["billed"] - ln["scaled_line_total"]
        mp_line = margin_pct(ln["billed"], ln["scaled_line_total"])
        desc_first = (ln.get("line_description") or "").split("\n")[0].strip()
        row_vals = [
            ln.get("po_number") or "",
            ln.get("po_date_str") or "",
            ln.get("vendor_name") or "",
            ln.get("site_label") or "",
            ln.get("status_title") or "",
            desc_first,
            ln.get("qty"),
            ln.get("scaled_unit_cost"),
            ln.get("scaled_line_total"),
            ln.get("billed"),
            margin_d,
            mp_line,
            ln.get("rental_order_number") or "",
            "AUTO" if ln.get("auto_matched") else "",
        ]
        for i, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.border = border_all
            cell.font = Font(name="Arial", color=BODY_COLOR, size=10)
            if line_idx % 2 == 0:
                cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
            if i == 7:
                fmt_int(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i in (8, 9, 10, 11):
                fmt_money(cell)
                cell.alignment = Alignment(horizontal="right")
            elif i == 12:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right")
            elif i in (1, 2, 4, 5, 13, 14):
                cell.alignment = Alignment(horizontal="center")
            else:
                cell.alignment = Alignment(horizontal="left", wrap_text=True, vertical="center")
            # Hyperlink the PO# (column 1) into Rental Advantage
            if i == 1 and v:
                style_po_link(cell, ln.get("po_id"))
        r += 1

    # Total row
    ws.cell(row=r, column=6, value="TOTAL")
    ws.cell(row=r, column=7, value=total_qty)
    ws.cell(row=r, column=9, value=total_cost)
    ws.cell(row=r, column=10, value=total_billed)
    ws.cell(row=r, column=11, value=margin_total)
    ws.cell(row=r, column=12, value=mp)
    style_total_row(ws, r, len(cols))
    fmt_int(ws.cell(row=r, column=7))
    ws.cell(row=r, column=7).alignment = Alignment(horizontal="right")
    for c in (9, 10, 11):
        fmt_money(ws.cell(row=r, column=c))
        ws.cell(row=r, column=c).alignment = Alignment(horizontal="right")
    ws.cell(row=r, column=12).number_format = "0.0%"
    ws.cell(row=r, column=12).alignment = Alignment(horizontal="right")
    ws.cell(row=r, column=6).alignment = Alignment(horizontal="right")

    widths = {1: 9, 2: 12, 3: 32, 4: 6, 5: 14, 6: 38, 7: 7, 8: 12, 9: 13, 10: 13, 11: 12, 12: 9, 13: 11, 14: 7}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = f"A{table_header_row + 1}"


def build_vendor_detail(ws, vendor_name, vendor_pos, vendor_lines_by_po,
                        site_lookup, start, end, scaling_by_po=None, agg=None,
                        po_row_map=None):
    """One tab showing every PO + every line for a given vendor.

    Costs are scaled by the per-PO factor (header_subtotal / sum_line_totals)
    so per-line and per-PO costs reconcile to what we actually paid (handles
    header-level discounts and zeroed-header POs)."""
    if scaling_by_po is None:
        scaling_by_po = {}
    cols = ["PO #", "Sort", "Site", "ItemCode", "Description", "Category", "Make",
            "Qty", "Unit Cost", "Line Total", "Billed Rev", "Margin $"]

    write_title(ws, f"{vendor_name} — Sub-Rental Activity", len(cols), row=1)
    write_window(ws, start, end, len(cols), row=2)

    # Row 3: "↩ Return to Vendor Summary" link button
    ws.cell(row=3, column=1, value="↩ Return to Vendor Summary")
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(cols))
    nav = ws.cell(row=3, column=1)
    nav.hyperlink = "#'Vendor Summary'!A1"
    nav.font = Font(name="Arial", bold=True, size=11,
                    color=HYPERLINK_BLUE, underline="single")
    nav.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    nav.fill = PatternFill("solid", fgColor=LIGHT_YELLOW)
    nav.border = border_all
    ws.row_dimensions[3].height = 20

    # Row 4: Vendor total summary banner — pinned at top so it's visible
    # before the user has to scroll through PO blocks. Uses the same math
    # as Vendor Summary (cost basis = Total Paid).
    if agg is not None:
        v_paid = safe_float(agg.get("total_paid"))
        v_billed = safe_float(agg.get("billed_revenue"))
        v_margin = v_billed - v_paid
        v_mp = margin_pct(v_billed, v_paid)
        mp_str = f"{v_mp*100:.1f}%" if v_mp is not None else "n/a"
        banner = (
            f"VENDOR TOTAL — {agg.get('po_count', 0)} PO(s), "
            f"{agg.get('line_count', 0)} line item(s), "
            f"{agg.get('total_qty', 0):,} units, "
            f"Total Paid ${v_paid:,.2f}, "
            f"Billed ${v_billed:,.2f}, "
            f"Margin ${v_margin:,.2f} ({mp_str})"
        )
        ws.cell(row=4, column=1, value=banner)
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=len(cols))
        cell = ws.cell(row=4, column=1)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=12)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_all
        ws.row_dimensions[4].height = 26

    r = 6  # leave row 5 blank as visual separator
    vendor_total_pos = 0
    vendor_total_lines = 0
    vendor_total_qty = 0
    vendor_total_spend = 0.0
    vendor_total_billed = 0.0

    # Sort POs by date asc, then number
    sorted_pos = sorted(vendor_pos, key=lambda p: (p.get("po_date_str", ""), p.get("po_number", "")))

    for po in sorted_pos:
        po_id = po["po_id"]
        po_lines = vendor_lines_by_po.get(po_id, [])

        # Skip POs with no line items at all (rare, but possible for empty drafts)
        if not po_lines:
            continue

        # PO header band
        site_label = site_lookup.get(po.get("site_id"), "")
        scale_for_label = scaling_by_po.get(po_id, 1.0)
        scale_note = ""
        if scale_for_label == 0:
            if (po.get("status_title") or "").upper() == "CANCELED":
                scale_note = "    [⚠ CANCELED — cost shown as $0]"
            else:
                scale_note = "    [⚠ ZEROED HEADER — cost shown as $0]"
        else:
            # Surface header discount when present (raw line costs shown)
            disc_amt = safe_float(po.get("amount_discount"))
            disc_pct = safe_float(po.get("percentage_discount"))
            disc_parts = []
            if disc_amt > 0:
                disc_parts.append(f"$-{disc_amt:,.2f}")
            if disc_pct > 0:
                disc_parts.append(f"-{disc_pct:.0f}%")
            if disc_parts:
                scale_note = f"    [Header Discount: {' / '.join(disc_parts)}]"
        po_label = (
            f"PO #{po.get('po_number') or '(no #)'}    "
            f"Date: {po.get('po_date_str','')}    "
            f"Status: {po.get('status_title') or 'N/A'}    "
            f"Site: {site_label}    "
            f"Pickup: {po.get('pickup_str','')}    "
            f"Return: {po.get('return_str','')}    "
            f"Subtotal: ${safe_float(po.get('po_amount_subtotal')):,.2f}    "
            f"Tax: ${safe_float(po.get('po_amount_tax')):,.2f}    "
            f"Shipping: ${safe_float(po.get('po_amount_shipping')):,.2f}    "
            f"Total: ${safe_float(po.get('po_amount_total')):,.2f}"
            f"{scale_note}"
        )
        # Record this PO's header band row for PO Summary hyperlinks
        if po_row_map is not None:
            po_row_map[po_id] = (ws.title, r)
        ws.cell(row=r, column=1, value=po_label)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(cols))
        cell = ws.cell(row=r, column=1)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        cell.border = border_all
        ws.row_dimensions[r].height = 22
        # Make the PO header band itself clickable into RA
        url = ra_po_url(po_id)
        if url:
            cell.hyperlink = url
        if po.get("po_description"):
            r += 1
            desc_text = f"PO Description: {po.get('po_description','')}"
            ws.cell(row=r, column=1, value=desc_text)
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(cols))
            cell = ws.cell(row=r, column=1)
            cell.fill = PatternFill("solid", fgColor=LIGHT_YELLOW)
            cell.font = Font(name="Arial", italic=True, color=BODY_COLOR, size=10)
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
            # Dynamically scale row height to fit multi-line descriptions
            ws.row_dimensions[r].height = estimate_description_row_height(desc_text)
        r += 1

        # Column header for the line items
        for i, h in enumerate(cols, start=1):
            ws.cell(row=r, column=i, value=h)
        style_header_row(ws, r, len(cols))
        r += 1

        po_qty = 0
        po_spend = 0.0
        po_billed = 0.0
        line_idx = 0
        scale = scaling_by_po.get(po_id, 1.0)
        for ln in po_lines:
            line_idx += 1
            qty = safe_int(ln.get("qty_ordered"))
            # Scale unit + line cost so they reflect what we actually paid
            # (after any PO-header-level discount).
            unit = safe_float(ln.get("unit_cost")) * scale
            line_total = safe_float(ln.get("line_total")) * scale
            billed = safe_float(ln.get("rental_billed"))
            margin = billed - line_total
            desc_first = (ln.get("line_description") or "").split("\n")[0].strip()
            row_vals = [
                po.get("po_number") or "",
                ln.get("sort_order") or "",
                site_label,
                ln.get("item_code") or "",
                desc_first,
                ln.get("item_category") or "",
                ln.get("item_make") or "",
                qty,
                unit,
                line_total,
                billed,
                margin,
            ]
            for i, v in enumerate(row_vals, start=1):
                cell = ws.cell(row=r, column=i, value=v)
                cell.border = border_all
                cell.font = Font(name="Arial", color=BODY_COLOR, size=10)
                if line_idx % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor=LIGHT_BLUE)
                if i == 8:
                    fmt_int(cell)
                    cell.alignment = Alignment(horizontal="right")
                elif i in (9, 10, 11, 12):
                    fmt_money(cell)
                    cell.alignment = Alignment(horizontal="right")
                elif i in (1, 2, 3):
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.alignment = Alignment(horizontal="left", wrap_text=True, vertical="center")
                # Hyperlink the PO# (column 1) into Rental Advantage
                if i == 1 and v:
                    style_po_link(cell, po_id)
            po_qty += qty
            po_spend += line_total
            po_billed += billed
            r += 1

        # PO total row (column indices shifted +1 due to new PO# col)
        ws.cell(row=r, column=7, value="PO TOTAL")
        ws.cell(row=r, column=8, value=po_qty)
        ws.cell(row=r, column=10, value=po_spend)
        ws.cell(row=r, column=11, value=po_billed)
        ws.cell(row=r, column=12, value=po_billed - po_spend)
        style_total_row(ws, r, len(cols))
        for c in range(1, len(cols) + 1):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=DARK_GRAY)
        fmt_int(ws.cell(row=r, column=8))
        ws.cell(row=r, column=8).alignment = Alignment(horizontal="right")
        for c in (10, 11, 12):
            fmt_money(ws.cell(row=r, column=c))
            ws.cell(row=r, column=c).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=7).alignment = Alignment(horizontal="right")
        r += 2  # blank gap

        vendor_total_pos += 1
        vendor_total_lines += len(po_lines)
        vendor_total_qty += po_qty
        vendor_total_spend += po_spend
        vendor_total_billed += po_billed

    # (Bottom banner removed — vendor total is now pinned at the top in row 4.)

    widths = {1: 9, 2: 6, 3: 7, 4: 22, 5: 50, 6: 16, 7: 18, 8: 9, 9: 14, 10: 16, 11: 16, 12: 14}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    # Pin the title + window + return link + vendor-total banner at top
    ws.freeze_panes = "A6"


# ---------------------------------------------------------------------------
# Aggregation
# ---------------------------------------------------------------------------

def auto_resolve_billed(po_headers, po_lines, order_items):
    """For PO lines with NULL order_item_id, attempt to attribute billed
    revenue from the linked customer order's items by matching item_id
    and closest qty.

    Returns the count of lines auto-matched and the total $ attributed.
    Mutates `po_lines` in place: matched lines get `rental_billed`
    populated and `auto_matched=True` set."""
    if not order_items:
        return 0, 0.0
    # Build per-order index: order_id -> [order_item_dict, ...]
    items_by_order = defaultdict(list)
    for oi in order_items:
        items_by_order[oi["order_id"]].append(oi)
    # Build PO -> order_id lookup
    order_id_by_po = {h["po_id"]: h.get("order_id") for h in po_headers if h.get("order_id")}
    # Track which order_item_ids are already claimed (either explicitly
    # via poi.order_item_id or auto-matched by an earlier line).
    claimed = set()
    for ln in po_lines:
        if ln.get("order_item_id"):
            claimed.add(ln["order_item_id"])

    matched_count = 0
    matched_dollars = 0.0
    for ln in po_lines:
        if ln.get("order_item_id") or ln.get("rental_billed"):
            continue  # already linked
        po_id = ln["po_id"]
        order_id = order_id_by_po.get(po_id)
        if not order_id:
            continue
        item_id = ln.get("item_id")
        if not item_id:
            continue
        po_qty = safe_int(ln.get("qty_ordered"))
        # Look at all unclaimed order items on the same order with the
        # same item_id, pick the one with closest quantity.
        candidates = [oi for oi in items_by_order.get(order_id, [])
                      if oi.get("item_id") == item_id and oi["order_item_id"] not in claimed]
        if not candidates:
            continue
        best = min(candidates, key=lambda oi: abs(safe_int(oi.get("quantity")) - po_qty))
        # Attribute the billed amount to this line
        ln["rental_billed"] = safe_float(best.get("amount_total"))
        ln["order_item_id"] = best["order_item_id"]
        ln["auto_matched"] = True
        claimed.add(best["order_item_id"])
        matched_count += 1
        matched_dollars += safe_float(best.get("amount_total"))
    return matched_count, matched_dollars


def aggregate(po_headers, po_lines):
    # Index headers
    po_by_id = {}
    for h in po_headers:
        h["po_date_str"] = date_str(h.get("po_date"))
        h["pickup_str"] = date_str(h.get("date_subrent_pickup"))
        h["return_str"] = date_str(h.get("date_subrent_deliver"))
        po_by_id[h["po_id"]] = h

    # Identify CANCELED POs — per Dave 2026-04-27, canceled = $0 paid.
    # Their lines will be skipped from the line walk below; their header
    # financials (subtotal/tax/shipping/total_paid) are zeroed in the
    # vendor pass. They still appear on per-vendor detail tabs marked as
    # CANCELED.
    canceled_po_ids = {h["po_id"] for h in po_headers
                       if (h.get("status_title") or "").upper() == "CANCELED"}

    # Per-PO scaling factor — Option A logic (per Dave 2026-04-28):
    # - Use RAW line costs (= 1.0) for normal POs, including those with
    #   header-level discounts. Header discounts are surfaced at the PO
    #   header band on detail tabs but don't get spread into line costs.
    #   This matches what Rental Advantage shows on each line.
    # - Scale to 0 for CANCELED POs (we didn't pay).
    # - Scale to 0 for ZEROED-HEADER POs (header subtotal = 0 with non-
    #   zero line totals — the PO was abandoned but lines weren't deleted).
    line_sum_by_po = defaultdict(float)
    for ln in po_lines:
        line_sum_by_po[ln["po_id"]] += safe_float(ln.get("line_total"))
    scaling_by_po = {}
    for h in po_headers:
        po_id = h["po_id"]
        line_sum = line_sum_by_po.get(po_id, 0.0)
        sub = safe_float(h.get("po_amount_subtotal"))
        if po_id in canceled_po_ids:
            scaling_by_po[po_id] = 0.0   # canceled — didn't pay
        elif sub == 0.0 and line_sum > 0.0:
            scaling_by_po[po_id] = 0.0   # zeroed-header (abandoned PO)
        else:
            scaling_by_po[po_id] = 1.0   # raw line costs (matches RA)

    site_lookup = {}  # site_id -> "DE"/"NV"/"NJ"/"MC" (or fallback)
    for h in po_headers:
        sid = h.get("site_id")
        if sid is not None and sid not in site_lookup:
            site_lookup[sid] = (h.get("site_code") or "").strip() or f"site#{sid}"

    # Group lines by PO
    lines_by_po = defaultdict(list)
    for ln in po_lines:
        lines_by_po[ln["po_id"]].append(ln)

    # Vendor aggregates (one entry per vendor display name)
    vendor_aggregates = defaultdict(lambda: {
        "po_count": 0, "line_count": 0, "total_qty": 0,
        "subtotal": 0.0, "tax": 0.0, "shipping": 0.0, "total_paid": 0.0,
        "first_date": None, "last_date": None,
        "po_ids": set(),
        "headers": [],
        "line_cost": 0.0,        # sum of filtered line_total (post all filters)
        "billed_revenue": 0.0,   # sum of rental_billed for filtered lines
    })

    site_aggregates = defaultdict(lambda: {
        "po_count": 0, "line_count": 0, "total_qty": 0, "total_spend": 0.0,
        "billed_revenue": 0.0,
        "vendor_spend": defaultdict(float),
        "equip_qty": defaultdict(int),
        "po_ids": set(),
    })

    equipment_aggregates = defaultdict(lambda: {
        "display": "",
        "item_code_display": "",
        "category": "",
        "po_set": set(),
        "total_qty": 0,
        "total_spend": 0.0,
        "billed_revenue": 0.0,
        "site_qty": defaultdict(int),
        "vendors": set(),
    })

    # Pass 1 — Vendor aggregates (use full PO-header totals so vendor
    # spend reflects everything paid in the window, including excluded
    # categories and tax/shipping).
    # CANCELED POs are excluded entirely from this report — they don't
    # appear in po_count, in vendor detail tabs, or anywhere else.
    # Per Dave 2026-05-06.
    for h in po_headers:
        # Skip MLL inter-site transfers — not real third-party rentals
        if is_mll_vendor(h.get("vendor_code"), h.get("vendor_name")):
            continue
        # Skip canceled POs entirely — don't show them on the report
        if h["po_id"] in canceled_po_ids:
            continue
        vendor_name = (h.get("vendor_name") or h.get("vendor_code") or "(No Vendor)").strip()
        v = vendor_aggregates[vendor_name]
        v["po_count"] += 1
        v["po_ids"].add(h["po_id"])
        v["headers"].append(h)
        v["subtotal"] += safe_float(h.get("po_amount_subtotal"))
        v["tax"] += safe_float(h.get("po_amount_tax"))
        v["shipping"] += safe_float(h.get("po_amount_shipping"))
        v["total_paid"] += safe_float(h.get("po_amount_total"))
        d = h.get("po_date_str")
        if d:
            if not v["first_date"] or d < v["first_date"]:
                v["first_date"] = d
            if not v["last_date"] or d > v["last_date"]:
                v["last_date"] = d

    # Site aggregates intentionally NOT populated here — they're built
    # below from filtered lines so the Site Summary stays internally
    # consistent with the Equipment Summary.

    # Identify dropped vendors NOW so pass 2 can skip their lines too.
    # This keeps Equipment + Site + Vendor Summary internally consistent.
    dropped_vendors = {v for v, a in vendor_aggregates.items()
                       if a["total_paid"] < VENDOR_MIN_SPEND}

    # Pass 2 — Walk lines for line-level tallies. Site aggregates are
    # built here off the FILTERED line set (excluded categories AND
    # dropped vendors removed) so all summary tabs reconcile.
    # Filtered line list with full context — used by per-ItemCode detail tabs
    # and any other downstream consumer that wants the post-filter row set.
    filtered_lines = []

    site_po_ids_seen = defaultdict(set)
    for ln in po_lines:
        h = po_by_id.get(ln["po_id"])
        if not h:
            continue  # orphan line (shouldn't happen)
        # Skip lines from CANCELED POs entirely (per Dave 2026-04-27 —
        # canceled = $0 paid AND no associated revenue).
        if ln["po_id"] in canceled_po_ids:
            continue
        # Skip MLL inter-site sub-rentals — not third-party (per Dave 2026-04-28).
        if is_mll_vendor(h.get("vendor_code"), h.get("vendor_name")):
            continue
        # Skip lines whose item category is on the excluded list (per Dave),
        # UNLESS the ItemCode is on the bypass list (BLANKBLANK + SUBRENT*).
        item_code_upper = (ln.get("item_code") or "").strip().upper()
        bypass = is_bypass_code(item_code_upper)
        if is_category_excluded(ln.get("item_category")) and not bypass:
            continue
        vendor_name = (h.get("vendor_name") or h.get("vendor_code") or "(No Vendor)").strip()
        # Skip lines from vendors that fell below the spend floor.
        if vendor_name in dropped_vendors:
            continue
        # Drop $0-cost lines from summary tabs (they stay on detail tabs).
        # Per Dave 2026-04-27 — throw-ins / spare items are noise here.
        # EXCEPT: preserve lines that became $0 because of a 100% line
        # discount (these are real comps/spares that should still be
        # visible in the report). Per Dave 2026-05-06.
        raw_line_total = safe_float(ln.get("line_total"))
        pre_disc_total = safe_float(ln.get("line_pre_disc_total"))
        if raw_line_total == 0 and pre_disc_total == 0:
            continue
        # Apply per-PO scaling so summed line costs reconcile to the PO
        # header subtotal (handles header-level discounts and zeroed POs).
        # `line_total` from here on is the EFFECTIVE cost we attribute to
        # this line — what we actually paid for it.
        line_total = raw_line_total * scaling_by_po.get(ln["po_id"], 1.0)
        # Skip if the PO scaled to $0 (canceled / zeroed header) AND there's
        # no line-level pre-discount value to preserve. 100%-discount comp
        # lines pass through with $0 effective cost.
        if line_total == 0 and pre_disc_total == 0:
            continue
        site_label = site_lookup.get(h.get("site_id"), "(no site)")

        qty = safe_int(ln.get("qty_ordered"))
        billed = safe_float(ln.get("rental_billed"))

        v = vendor_aggregates[vendor_name]
        v["line_count"] += 1
        v["total_qty"] += qty
        v["line_cost"] += line_total
        v["billed_revenue"] += billed

        s = site_aggregates[site_label]
        s["line_count"] += 1
        s["total_qty"] += qty
        s["total_spend"] += line_total
        s["billed_revenue"] += billed
        s["vendor_spend"][vendor_name] += line_total
        site_po_ids_seen[site_label].add(ln["po_id"])

        # Equipment grouping
        code = (ln.get("item_code") or "").strip()
        master_desc = ln.get("item_master_desc")
        if bypass and master_desc:
            # SUBRENT* with a real master desc — group by ItemCode (so
            # SUBRENTS60 rows all roll up as "Arri S60C").
            key = code.upper()
        else:
            # BLANKBLANK / bare SUBRENT / non-bypass — use existing logic
            key = equipment_key(code, ln.get("line_description"))
        e = equipment_aggregates[key]
        if not e["display"]:
            if bypass and master_desc:
                e["display"] = f"{master_desc} ({code})"
                e["item_code_display"] = code
                e["category"] = "Sub-Rental Fixture"
            elif bypass and not master_desc:
                # Truly generic line — use line description + heuristic bucket
                e["display"] = (ln.get("line_description") or "").split("\n")[0].strip() or "(blank)"
                e["item_code_display"] = code or "(generic)"
                e["category"] = heuristic_bucket(ln.get("line_description"))
            else:
                # Normal path: real ItemCode with its real DB category
                e["display"] = equipment_display(
                    code, ln.get("line_description"), master_desc)
                e["item_code_display"] = code if not is_generic_code(code) else "(generic line)"
                e["category"] = ln.get("item_category") or ""
        e["po_set"].add(ln["po_id"])
        e["total_qty"] += qty
        e["total_spend"] += line_total
        e["billed_revenue"] += billed
        e["site_qty"][site_label] += qty
        e["vendors"].add(vendor_name)

        s["equip_qty"][e["display"]] += qty

        # Snapshot this line for downstream consumers (per-ItemCode tabs).
        filtered_lines.append({
            "po_id": ln["po_id"],
            "po_number": h.get("po_number"),
            "po_date_str": h.get("po_date_str"),
            "status_title": h.get("status_title"),
            "vendor_name": vendor_name,
            "site_label": site_label,
            "rental_order_number": ln.get("rental_order_number"),
            "item_code": (ln.get("item_code") or "").strip(),
            "item_code_upper": item_code_upper,
            "item_master_desc": ln.get("item_master_desc"),
            "line_description": ln.get("line_description") or "",
            "item_category": ln.get("item_category") or "",
            "item_make": ln.get("item_make") or "",
            "qty": qty,
            "raw_unit_cost": safe_float(ln.get("unit_cost")),
            "raw_line_total": raw_line_total,
            "scaled_unit_cost": safe_float(ln.get("unit_cost")) * scaling_by_po.get(ln["po_id"], 1.0),
            "scaled_line_total": line_total,
            "billed": billed,
            "auto_matched": bool(ln.get("auto_matched")),
        })

    # Backfill site po_count from the filtered pass.
    for site_label, po_ids in site_po_ids_seen.items():
        site_aggregates[site_label]["po_count"] = len(po_ids)
        site_aggregates[site_label]["po_ids"] = po_ids

    return (vendor_aggregates, equipment_aggregates, site_aggregates,
            lines_by_po, site_lookup, scaling_by_po, filtered_lines)


# ---------------------------------------------------------------------------
# Filename utilities
# ---------------------------------------------------------------------------

INVALID_TAB_CHARS = re.compile(r"[\\/*?:\[\]]")


def sanitize_tab_name(name, used):
    s = INVALID_TAB_CHARS.sub("-", name).strip() or "Vendor"
    s = s[:31]
    base = s
    i = 2
    while s in used:
        suffix = f" ({i})"
        s = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(s)
    return s


def archive_existing(output_path):
    out_dir = os.path.dirname(output_path)
    if not out_dir or not os.path.isdir(out_dir):
        return
    archive_dir = DEFAULT_ARCHIVE
    os.makedirs(archive_dir, exist_ok=True)
    pattern = os.path.join(out_dir, "Sub_Rentals_*.xlsx")
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    for old in glob.glob(pattern):
        if os.path.abspath(old) == os.path.abspath(output_path):
            continue
        base = os.path.basename(old)
        stem, ext = os.path.splitext(base)
        archived_name = f"{stem}_archived_{ts}{ext}"
        try:
            shutil.move(old, os.path.join(archive_dir, archived_name))
            print(f"[archive] {base} -> Archive/{archived_name}")
        except Exception as ex:
            print(f"[archive] failed to move {base}: {ex}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    global VENDOR_MIN_SPEND
    p = argparse.ArgumentParser()
    p.add_argument("--headers", required=True)
    p.add_argument("--lines", required=True)
    p.add_argument("--order-items", required=False,
                   help="Optional JSON of customer order items for "
                        "auto-resolving NULL order_item_id links")
    # Default window: YTD (Jan 1 of current year through today). Per Dave 2026-04-28.
    today = date.today()
    default_start = date(today.year, 1, 1).isoformat()
    default_end = today.isoformat()
    p.add_argument("--start", default=default_start,
                   help=f"Window start date YYYY-MM-DD (default: {default_start} — Jan 1 current year)")
    p.add_argument("--end", default=default_end,
                   help=f"Window end date YYYY-MM-DD (default: {default_end} — today)")
    p.add_argument("--output", required=False,
                   help="Output xlsx path (default: ~/claude/Current Reports/Sub_Rentals_<start>_to_<end>.xlsx)")
    p.add_argument("--vendor-min-spend", type=float, default=None,
                   help=f"Override standing vendor floor ${VENDOR_MIN_SPEND:,.0f}. "
                        f"Use 0 to include EVERY vendor as a detail tab.")
    args = p.parse_args()
    # Override standing vendor floor if user passed --vendor-min-spend
    if args.vendor_min_spend is not None:
        print(f"[override] vendor floor: ${VENDOR_MIN_SPEND:,.0f} -> ${args.vendor_min_spend:,.0f}")
        VENDOR_MIN_SPEND = args.vendor_min_spend
    # Default output filename when not provided
    if not args.output:
        args.output = os.path.join(
            DEFAULT_CURRENT_REPORTS,
            f"Sub_Rentals_{args.start}_to_{args.end}.xlsx",
        )

    with open(args.headers) as f:
        po_headers = json.load(f)
    with open(args.lines) as f:
        po_lines = json.load(f)

    print(f"[load] {len(po_headers)} PO headers, {len(po_lines)} line items")

    # Defensive demo-PO filter (per Dave 2026-05-08). The SQL query in the
    # skill already excludes these, but if cached JSON predates the filter
    # we still drop them here. POs with "--DEMO EQUIPMENT--" or
    # "**DEMO EQUIPMENT**" in the description are vendor demo loans
    # tracked as sub-rentals for inventory only — not real spend.
    def _is_demo_po(h):
        d = (h.get("po_description") or "")
        # Patterns expanded per Dave 2026-06-05 — some procurers use a
        # shorter "**DEMO**" marker without "EQUIPMENT". Also matches
        # "--DEMO--" for symmetry.
        return any(p in d for p in (
            "--DEMO EQUIPMENT--", "**DEMO EQUIPMENT**",
            "--DEMO--", "**DEMO**",
        ))
    demo_po_ids = {h["po_id"] for h in po_headers if _is_demo_po(h)}
    if demo_po_ids:
        po_headers = [h for h in po_headers if h["po_id"] not in demo_po_ids]
        po_lines = [ln for ln in po_lines if ln["po_id"] not in demo_po_ids]
        print(f"[demo-filter] dropped {len(demo_po_ids)} demo PO(s) "
              f"({len(po_headers)} headers / {len(po_lines)} lines remain)")

    # Apply line-level percentage discounts BEFORE any aggregation (per Dave
    # 2026-05-06, Option B). Mutates each line's unit_cost + line_total to
    # post-discount values. Original values preserved as line_pre_disc_*.
    line_disc_count, line_disc_total = apply_line_discounts(po_lines)
    if line_disc_count > 0:
        print(f"[line-discounts] {line_disc_count} line(s) had percentage_discount > 0; "
              f"reduced cost basis by ${line_disc_total:,.2f}")

    # Apply header-level amount_discount as a derived percentage to lines
    # on POs that don't have line-level discounts (per Dave 2026-05-06).
    hdr_disc_count, hdr_disc_total = apply_header_discounts(po_headers, po_lines)
    if hdr_disc_count > 0:
        print(f"[header-discounts] applied across {hdr_disc_count} line(s) on POs with "
              f"bottom-line amount_discount; reduced cost basis by ${hdr_disc_total:,.2f}")

    # Distribute tax + shipping proportionally across each PO's paid lines
    # (per Dave 2026-05-07). After this, line totals sum to total_paid, so
    # margin math is correct everywhere. Only $0+ lines pick up overhead.
    overhead_count, overhead_total = apply_tax_shipping_overhead(po_headers, po_lines)
    if overhead_count > 0:
        print(f"[tax-shipping] distributed ${overhead_total:,.2f} of tax+shipping "
              f"across {overhead_count} paid line(s)")

    if args.order_items:
        with open(args.order_items) as f:
            order_items = json.load(f)
        matched_count, matched_dollars = auto_resolve_billed(po_headers, po_lines, order_items)
        print(f"[auto-resolve] matched {matched_count} previously-unlinked PO line(s) "
              f"to customer order lines, attributing ${matched_dollars:,.2f} of billed revenue (pre-proportional)")
        # Per Dave 2026-04-28: scale each linked line's revenue down to the
        # share that the sub-rental actually supplied. Rest of the order line
        # revenue is internal MLL inventory revenue, not sub-rental revenue.
        apply_proportional_revenue(po_lines, order_items)
        full_billed = sum(ln.get("billed_full", 0) or 0 for ln in po_lines)
        prop_billed = sum(safe_float(ln.get("rental_billed")) for ln in po_lines)
        if full_billed > 0:
            print(f"[proportional] customer billed (full lines): ${full_billed:,.2f}; "
                  f"sub-rental-attributable (proportional): ${prop_billed:,.2f} "
                  f"({prop_billed/full_billed*100:.1f}% share)")

    vendor_aggs, equip_aggs, site_aggs, lines_by_po, site_lookup, scaling_by_po, filtered_lines = aggregate(po_headers, po_lines)

    # Move vendors whose window-total spend is below the floor into a
    # separate `below_threshold_aggs` dict. They appear in the Vendor
    # Summary's below-threshold section but don't get detail tabs and
    # don't contribute to the main TOTAL row (per Dave — floor lowered
    # to $1,000 on 2026-05-07).
    below_threshold_aggs = {}
    dropped_vendors = [v for v, a in vendor_aggs.items() if a["total_paid"] < VENDOR_MIN_SPEND]
    if dropped_vendors:
        for v in dropped_vendors:
            below_threshold_aggs[v] = vendor_aggs[v]
            del vendor_aggs[v]
        print(f"[filter] {len(dropped_vendors)} vendor(s) below ${VENDOR_MIN_SPEND:,.0f} "
              f"window-total — listed on Vendor Summary, no detail tabs")

    print(f"[aggregate] {len(vendor_aggs)} vendor(s) shown, "
          f"{len(equip_aggs)} equipment group(s), {len(site_aggs)} site(s); "
          f"excluded categories: {sorted(EXCLUDED_CATEGORIES)}")

    archive_existing(args.output)

    wb = openpyxl.Workbook()
    # Reserve Vendor Summary as the active sheet (will populate LAST so we
    # can include vendor→detail-tab hyperlinks once tab names are known).
    ws_vendor_sum = wb.active
    ws_vendor_sum.title = "Vendor Summary"
    ws_vendor_sum.sheet_properties.tabColor = TAB_COLOR_SUMMARY

    ws_equip = wb.create_sheet("Equipment Summary")
    ws_equip.sheet_properties.tabColor = TAB_COLOR_SUMMARY
    build_equipment_summary(ws_equip, equip_aggs, args.start, args.end, site_lookup)

    ws_site = wb.create_sheet("Site Summary")
    ws_site.sheet_properties.tabColor = TAB_COLOR_SUMMARY
    build_site_summary(ws_site, site_aggs, args.start, args.end)

    # Reserve ItemCode Summary tab at index 3 (will populate LAST so we
    # can include itemcode→detail-tab hyperlinks once tab names are known).
    ws_itemcode_sum = wb.create_sheet("ItemCode Summary")
    ws_itemcode_sum.sheet_properties.tabColor = TAB_COLOR_SUMMARY

    # Reserve PO Summary tab at index 4 (will populate LAST so we have
    # the per-vendor PO row positions for hyperlinks).
    ws_po_sum = wb.create_sheet("PO Summary")
    ws_po_sum.sheet_properties.tabColor = TAB_COLOR_SUMMARY

    # Per-site PO Summary tabs (per Dave 2026-05-08) — reserve right
    # after the main PO Summary so they appear consecutively in the
    # tab strip. One tab per distinct site_code present in po_headers.
    site_codes_in_pos = sorted({
        (h.get("site_code") or "").strip()
        for h in po_headers
        if (h.get("site_code") or "").strip()
    })
    per_site_po_summary_tabs = {}  # site_code -> ws
    for sc in site_codes_in_pos:
        tab_name = f"PO Summary - {sc}"
        ws_site_po = wb.create_sheet(tab_name)
        ws_site_po.sheet_properties.tabColor = TAB_COLOR_SUMMARY
        per_site_po_summary_tabs[sc] = ws_site_po

    used_tab_names = {ws_vendor_sum.title, ws_equip.title, ws_site.title,
                      ws_itemcode_sum.title, ws_po_sum.title}
    used_tab_names.update(ws.title for ws in per_site_po_summary_tabs.values())
    itemcode_entries = []  # collected entries for ItemCode Summary

    # Featured fixture tabs — high-interest moving lights pinned in front
    # of the SUBRENT* placeholder tabs. Order matches FEATURED_FIXTURES.
    # Per Dave 2026-04-28.
    #
    # Tuple shape: (canonical ItemCode, display label, [keyword fallbacks]).
    # The keyword fallback (per Dave 2026-05-08) pulls in BLANKBLANK and
    # SUBRENT* placeholder lines whose `line_description` (case-insensitive)
    # contains any of the listed keywords — useful when procurement enters
    # a real fixture under a generic placeholder code.
    FEATURED_FIXTURES = [
        ("AYRTONDIABLO-S",   "Diablo",          ["diablo"]),
        ("AYRTONRIVALEIP65", "Rivale",          ["rivale"]),
        ("CHAVCOLORSTRIKEM", "Strike M",        ["color strike m", "colorstrike m", "strike m"]),
        ("ROBEFOOTSIE1TW",   "Footsie 1",       ["footsie"]),
        ("MACAURAPXL",       "Mac Aura PXL",    ["aura pxl", "mac aura pxl"]),
        ("MACAURAXIP",       "Mac Aura XIP",    ["aura xip", "mac aura xip"]),
        ("ACMEPIXELLINE1000", "Acme Pixel Line", ["acme pixel", "pixel line"]),
        # Acme Tornado — canonical ItemCode renamed to ACMETORNADO by Dave
        # 2026-06-05 (was SUBRENTTORNADO). Procurement may still enter them
        # under BLANKBLANK or older SUBRENT* codes with "Tornado <vendor>"
        # descriptions, so the keyword fallback remains essential.
        ("ACMETORNADO",      "Acme Tornado",    ["tornado", "acme tornado"]),
    ]
    # Track which ItemCodes are already represented by featured tabs so we
    # don't create duplicate SUBRENT* tabs further down.
    featured_codes = {code.upper() for code, _, _ in FEATURED_FIXTURES}
    featured_count = 0
    fallback_total = 0
    for code, label, keywords in FEATURED_FIXTURES:
        code_upper = code.upper()
        # 1) Direct ItemCode match.
        code_lines = [ln for ln in filtered_lines if ln["item_code_upper"] == code_upper]
        seen_line_ids = {id(ln) for ln in code_lines}
        # 2) Description-keyword fallback — only on generic placeholder
        #    codes (BLANKBLANK + SUBRENT*) so we don't poach lines from
        #    other real ItemCodes whose name happens to share a keyword.
        kw_lower = [k.lower() for k in (keywords or [])]
        kw_added = 0
        if kw_lower:
            for ln in filtered_lines:
                if id(ln) in seen_line_ids:
                    continue
                ic = ln["item_code_upper"]
                if not (ic == "BLANKBLANK" or ic.startswith("SUBRENT")):
                    continue
                desc = (ln.get("line_description") or "").lower()
                if any(kw in desc for kw in kw_lower):
                    code_lines.append(ln)
                    seen_line_ids.add(id(ln))
                    kw_added += 1
        if not code_lines:
            continue
        if kw_added:
            print(f"[featured-tabs] {label}: +{kw_added} keyword-matched generic line(s)")
            fallback_total += kw_added
        tab_name = sanitize_tab_name(label, used_tab_names)
        ws_f = wb.create_sheet(tab_name)
        ws_f.sheet_properties.tabColor = TAB_COLOR_ITEMCODE
        build_subrent_code_detail(ws_f, code_upper, code_lines, args.start, args.end)
        master_desc = next((ln.get("item_master_desc") for ln in code_lines
                            if ln.get("item_master_desc")), None)
        itemcode_entries.append({
            "tab_label": label,
            "tab_name": tab_name,
            "item_code": code_upper,
            "master_desc": master_desc,
            "lines": code_lines,
        })
        featured_count += 1
    print(f"[featured-tabs] {featured_count} featured fixture tab(s) added "
          f"({fallback_total} keyword-fallback line(s) total)")

    # Per-SUBRENT* ItemCode tabs (placed AFTER featured fixtures, before vendor tabs).
    # Exclude any code already represented by a featured tab to avoid duplicates
    # (e.g., SUBRENTTORNADO is featured as "Acme Tornado", so don't also build a
    # SUBRENTTORNADO tab here). Per Dave 2026-05-08.
    subrent_codes = sorted({ln["item_code_upper"] for ln in filtered_lines
                            if ln["item_code_upper"].startswith("SUBRENT")
                            and ln["item_code_upper"] not in featured_codes})
    print(f"[subrent-tabs] {len(subrent_codes)} SUBRENT* ItemCode(s) get a detail tab")
    for code in subrent_codes:
        code_lines = [ln for ln in filtered_lines if ln["item_code_upper"] == code]
        if not code_lines:
            continue
        tab_name = sanitize_tab_name(code, used_tab_names)
        ws_sub = wb.create_sheet(tab_name)
        ws_sub.sheet_properties.tabColor = TAB_COLOR_ITEMCODE
        build_subrent_code_detail(ws_sub, code, code_lines, args.start, args.end)
        master_desc = next((ln.get("item_master_desc") for ln in code_lines
                            if ln.get("item_master_desc")), None)
        itemcode_entries.append({
            "tab_label": code,
            "tab_name": tab_name,
            "item_code": code,
            "master_desc": master_desc,
            "lines": code_lines,
        })

    # Vendor detail tabs (alphabetical) — track vendor->tab name and
    # po_id->(tab_name, header_band_row) for the Vendor Summary and PO
    # Summary hyperlinks.
    vendor_tab_map = {}
    po_row_map = {}
    for vendor_name in sorted(vendor_aggs.keys(), key=lambda s: s.upper()):
        agg = vendor_aggs[vendor_name]
        if not agg["headers"]:
            continue
        tab_name = sanitize_tab_name(vendor_name, used_tab_names)
        vendor_tab_map[vendor_name] = tab_name
        ws_v = wb.create_sheet(tab_name)
        ws_v.sheet_properties.tabColor = TAB_COLOR_VENDOR
        build_vendor_detail(ws_v, vendor_name, agg["headers"], lines_by_po,
                            site_lookup, args.start, args.end, scaling_by_po,
                            agg=agg, po_row_map=po_row_map)

    # Build the ItemCode Summary now that all ItemCode detail tab names are known
    build_itemcode_summary(ws_itemcode_sum, itemcode_entries, args.start, args.end)
    print(f"[itemcode-summary] {len(itemcode_entries)} ItemCode entries listed with hyperlinks")

    # Build PO Summary using the per-vendor PO row positions for hyperlinks.
    # Pass `filtered_lines` (NOT raw po_lines) so billed/line/qty totals
    # reconcile with Vendor / Equipment / Site / ItemCode summaries.
    canceled_po_ids = {h["po_id"] for h in po_headers
                       if (h.get("status_title") or "").upper() == "CANCELED"}
    build_po_summary(ws_po_sum, po_headers, filtered_lines, vendor_aggs,
                     canceled_po_ids, vendor_tab_map, po_row_map,
                     args.start, args.end)
    print(f"[po-summary] {len(po_row_map)} PO entries listed with hyperlinks")

    # Per-site PO Summary tabs (per Dave 2026-05-08). Populate using the
    # same logic as the main tab but with site_filter set.
    for sc, ws_site_po in per_site_po_summary_tabs.items():
        build_po_summary(ws_site_po, po_headers, filtered_lines, vendor_aggs,
                         canceled_po_ids, vendor_tab_map, po_row_map,
                         args.start, args.end, site_filter=sc)
        # Count rows for log line (header_row=4 + 1, so data starts at 5)
        n_rows = max(0, ws_site_po.max_row - 5)  # exclude header + TOTAL
        print(f"[po-summary-{sc}] {n_rows} PO entries on {ws_site_po.title}")

    # Build Vendor Summary LAST — vendor names link to their detail tabs.
    # Below-threshold vendors render in a separate section (no detail tabs).
    build_vendor_summary(ws_vendor_sum, vendor_aggs, args.start, args.end,
                         vendor_tab_map=vendor_tab_map,
                         below_threshold_aggs=below_threshold_aggs)

    out_dir = os.path.dirname(args.output)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(args.output)
    print(f"[save] {args.output}")


if __name__ == "__main__":
    main()
