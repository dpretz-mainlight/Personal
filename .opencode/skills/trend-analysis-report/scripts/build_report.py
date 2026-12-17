#!/usr/bin/env python3
"""
Trend Analysis Report builder — generates an Excel workbook with ROR and
utilization trends for a category or single ItemCode pulled from Rental
Advantage's mli_roi_rentals table.

Inputs are JSON files produced by the SKILL.md queries:
- items: list of items with id, title, description, purchase_cost,
         useful_life_months, replacement_markup_percent,
         category_markup_percent, category_title, category_id
- rentals: list of monthly rollup rows (item_id, site_id, year, month, days,
           average_owned_quantity, weeks_billed, owned_revenue_amount,
           replacement_cost_amount)
- current-qty: current active barcode count by item+site
- sites: active sites (id, title)
- targets: category ROR targets config

See SKILL.md for the full methodology, formulas, and workbook layout.
"""

import argparse
import json
import math
import sys
from collections import defaultdict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink


# ---------------------------------------------------------------------------
# Constants — color scheme matches the other Rental Advantage reports
# ---------------------------------------------------------------------------

NAVY = "1F3864"            # Title / primary headers
NAVY_MED = "305496"        # Section headers on item tabs (Overall / DE / NV / NJ / MC)
NAVY_LIGHT = "4472C4"      # Subsection headers (Annual Summary / Monthly ROR %, etc.)
ROW_ALT = "DCE6F1"         # Alternate-row fill
HEATMAP_LOW = "F8696B"     # Red (utilization heatmap low)
HEATMAP_MID = "FFEB84"     # Yellow (utilization heatmap mid)
HEATMAP_HIGH = "63BE7B"    # Green (utilization heatmap high)
GRAY_BORDER = "CCCCCC"
CROSS_SITE_FILL = "D9D9D9"
HYPERLINK_COLOR = "1155CC"

# Target status colors (for ROR vs target)
GOOD_FILL = "C6EFCE"
GOOD_FONT = "006100"
WARN_FILL = "FFEB9C"
WARN_FONT = "9C5700"
BAD_FILL = "FFC7CE"
BAD_FONT = "9C0006"

# Site title → display-name mapping (unknown codes fall back to the code itself)
SITE_DISPLAY = {
    "DE": "Delaware",
    "NV": "Nevada",
    "NJ": "New Jersey",
    "MC": "Corporate",
}

THIN = Side(style="thin", color=GRAY_BORDER)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NO_BORDER = Border()

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


# ---------------------------------------------------------------------------
# Targets lookup
# ---------------------------------------------------------------------------

def load_targets(path):
    with open(path) as f:
        cfg = json.load(f)
    return cfg


def resolve_target(targets_cfg, category_title):
    """Find the ROR target for a given category title.

    Match order: exact key (case-insensitive), alias substring match, default.
    Returns target as a decimal (0.40 for 40%).
    """
    if not category_title:
        return targets_cfg["targets"]["default"]
    title_upper = category_title.strip().upper()
    targets = targets_cfg["targets"]
    if title_upper in targets:
        return targets[title_upper]
    # Try aliases
    aliases = targets_cfg.get("_category_aliases", {})
    title_lower = category_title.strip().lower()
    for substr, key in aliases.items():
        if substr == "_comment":
            continue
        if substr.lower() in title_lower and key in targets:
            return targets[key]
    return targets["default"]


# ---------------------------------------------------------------------------
# Calculation helpers
# ---------------------------------------------------------------------------

def last_complete_month(today=None):
    """Return (year, month) of the most recently completed calendar month."""
    if today is None:
        today = datetime.now()
    year, month = today.year, today.month
    # Current month is NOT complete. Back up one.
    month -= 1
    if month == 0:
        month = 12
        year -= 1
    return year, month


def ttm_window(today=None):
    """Return (start_year, start_month, end_year, end_month) for TTM."""
    ey, em = last_complete_month(today)
    # 12 months ending with (ey, em), so start is (em+1, ey-1)
    sm = em + 1
    sy = ey - 1
    if sm == 13:
        sm = 1
        sy = ey
    return sy, sm, ey, em


def month_in_window(year, month, sy, sm, ey, em):
    """True if (year, month) falls within the inclusive (sy/sm) → (ey/em) window."""
    a = year * 12 + month
    lo = sy * 12 + sm
    hi = ey * 12 + em
    return lo <= a <= hi


def derived_replacement_cost(item):
    """Compute the replacement cost the way RA's ROR report does:
    `purchase_cost × (1 + markup%)`. This is NOT the same as the
    `replacement_cost_amount` column stored in `mli_roi_rentals` — that
    column appears to track a depreciated book value and doesn't match
    what RA's own ROR report uses as its denominator. Verified against
    the RA portal for LEXSPIDERBOX 2025: this formula matches Overall,
    NV, and NJ ROR to the decimal.

    Returns None if purchase_cost is 0/missing.
    """
    pc = float(item.get("purchase_cost") or 0)
    if pc <= 0:
        return None
    mk = item.get("replacement_markup_percent")
    if mk is None:
        mk = item.get("category_markup_percent")
    mk = float(mk or 0)
    return pc * (1 + mk / 100)


def aggregate_window(rows, include_zero_owned=True, replacement_cost=None):
    """Given a list of mli_roi_rentals rows (dicts) for a single item+site or
    item+overall, compute the aggregated ROR and utilization using RA's
    formulas.

    If include_zero_owned is False, rows with average_owned_quantity == 0 are
    excluded — this is used for per-site ROR where cross-site revenue should
    not count toward that site's ROR because that site owned no inventory.

    replacement_cost: if provided, used as the per-unit replacement cost for
    ROR. Must be the RA-matching value (`purchase_cost × (1+markup%)`) —
    callers should pass `derived_replacement_cost(item)`. If None, falls back
    to the latest `replacement_cost_amount` column from the rows (legacy;
    does NOT match RA's ROR report).

    Returns a dict with all the building blocks so callers can weight them.
    """
    if not rows:
        return None

    filtered = rows if include_zero_owned else [
        r for r in rows if float(r.get("average_owned_quantity", 0) or 0) > 0
    ]
    if not filtered:
        # All rows had zero owned — common for cross-site only sites
        total_revenue_cross = sum(float(r.get("owned_revenue_amount", 0) or 0) for r in rows)
        total_weeks_cross = sum(float(r.get("weeks_billed", 0) or 0) for r in rows)
        return {
            "num_months": 0,
            "owned_months": 0,
            "total_days": 0.0,
            "sum_avg_owned": 0.0,
            "avg_owned": 0.0,
            "ceiling_avg_owned": 0,
            "total_weeks_billed": total_weeks_cross,
            "total_revenue": total_revenue_cross,
            "annualized_revenue": 0.0,
            "replacement_cost": None,
            "total_replacement": 0.0,
            "weeks_owned": 0.0,
            "ror": None,
            "utilization": None,
            "cross_site_only": total_revenue_cross > 0 or total_weeks_cross > 0,
        }

    num_months = len(filtered)
    total_days = sum(float(r.get("days", 0) or 0) for r in filtered)
    sum_avg_owned = sum(float(r.get("average_owned_quantity", 0) or 0) for r in filtered)
    total_weeks_billed = sum(float(r.get("weeks_billed", 0) or 0) for r in filtered)
    total_revenue = sum(float(r.get("owned_revenue_amount", 0) or 0) for r in filtered)

    avg_owned = sum_avg_owned / num_months if num_months > 0 else 0
    ceiling_avg_owned = math.ceil(avg_owned) if avg_owned > 0 else 0

    # Replacement cost: use the caller-supplied value (RA-matching:
    # purchase_cost × (1+markup%)) when provided. Otherwise fall back to the
    # latest stored replacement_cost_amount — note that this legacy fallback
    # does NOT match RA's ROR report.
    if replacement_cost is None:
        latest = max(filtered, key=lambda r: (int(r["year"]), int(r["month"])))
        replacement_cost = float(latest.get("replacement_cost_amount", 0) or 0)

    annualized_revenue = (total_revenue / total_days * 365) if total_days > 0 else 0.0
    total_replacement = ceiling_avg_owned * replacement_cost
    ror = (annualized_revenue / total_replacement) if total_replacement > 0 else None

    weeks_owned = (avg_owned * total_days / 7) if total_days > 0 else 0
    utilization = (total_weeks_billed / weeks_owned) if weeks_owned > 0 else None

    return {
        "num_months": num_months,
        "owned_months": num_months,
        "total_days": total_days,
        "sum_avg_owned": sum_avg_owned,
        "avg_owned": avg_owned,
        "ceiling_avg_owned": ceiling_avg_owned,
        "total_weeks_billed": total_weeks_billed,
        "total_revenue": total_revenue,
        "annualized_revenue": annualized_revenue,
        "replacement_cost": replacement_cost,
        "total_replacement": total_replacement,
        "weeks_owned": weeks_owned,
        "ror": ror,
        "utilization": utilization,
        "cross_site_only": False,
    }


def compute_roa(agg, item):
    """Return ROA (Return on Actual) from an aggregate dict and item record.

    ROA = annualized_revenue / (ceiling_avg_owned × items.purchase_cost)

    Uses the actual per-unit purchase cost on the item record — the original
    transaction cost before any replacement-cost markup. Returns None when
    the item has no populated purchase_cost, or when the aggregate has no
    owned inventory in the window.
    """
    if agg is None:
        return None
    ceil_qty = agg.get("ceiling_avg_owned") or 0
    if ceil_qty <= 0:
        return None
    pc = float(item.get("purchase_cost") or 0)
    if pc <= 0:
        return None
    total_actual = ceil_qty * pc
    if total_actual <= 0:
        return None
    ann_rev = agg.get("annualized_revenue") or 0
    return ann_rev / total_actual


def month_metric_cells(rows, year, month, include_zero_owned=True, replacement_cost=None):
    """Compute metrics for a single (year, month). Returns dict with ror,
    utilization, revenue, avg_owned_qty, cross_site, or None if no data."""
    month_rows = [r for r in rows if int(r["year"]) == year and int(r["month"]) == month]
    if not month_rows:
        return None
    agg = aggregate_window(month_rows, include_zero_owned=include_zero_owned,
                           replacement_cost=replacement_cost)
    if agg is None:
        return None
    return {
        "ror": agg["ror"],
        "utilization": agg["utilization"],
        "revenue": agg["total_revenue"],
        "avg_owned_qty": agg["avg_owned"],
        "cross_site_only": agg["cross_site_only"],
    }


# ---------------------------------------------------------------------------
# Data organization
# ---------------------------------------------------------------------------

def group_rentals(rentals):
    """Return {(item_id, site_id_or_None): [rows...]}"""
    out = defaultdict(list)
    for r in rentals:
        key = (int(r["item_id"]), int(r["site_id"]) if r.get("site_id") is not None else None)
        out[key].append(r)
    return out


def group_current_qty(current_qty_rows):
    """Return {item_id: {'Overall': total, 'DE': n, ...}}"""
    out = defaultdict(lambda: defaultdict(int))
    for row in current_qty_rows:
        iid = int(row["item_id"])
        site = row.get("site") or "Unknown"
        out[iid][site] += int(row.get("qty", 0) or 0)
        out[iid]["Overall"] += int(row.get("qty", 0) or 0)
    return out


def years_with_data(rows, start_year=2021, start_month=3):
    """Return sorted list of years present in rows from (start_year, start_month) onward."""
    ys = set()
    for r in rows:
        y, m = int(r["year"]), int(r["month"])
        if y > start_year or (y == start_year and m >= start_month):
            ys.add(y)
    return sorted(ys)


# ---------------------------------------------------------------------------
# Styling helpers
# ---------------------------------------------------------------------------

def style_title(cell):
    cell.fill = PatternFill("solid", start_color=NAVY, end_color=NAVY)
    cell.font = Font(name="Arial", size=13, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="center", vertical="center")


def style_header(cell, color=NAVY):
    cell.fill = PatternFill("solid", start_color=color, end_color=color)
    cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


def style_section_header(cell, color=NAVY_MED):
    cell.fill = PatternFill("solid", start_color=color, end_color=color)
    cell.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def style_data(cell, row_idx=0, bold=False, align=None):
    cell.font = Font(name="Arial", size=10, bold=bold)
    cell.border = BORDER
    if row_idx and row_idx % 2 == 0:
        cell.fill = PatternFill("solid", start_color=ROW_ALT, end_color=ROW_ALT)

    # Alignment: caller may override via `align`; otherwise auto-detect.
    # Numbers center-aligned, text left-aligned with indent.
    if align is None:
        val = cell.value
        if isinstance(val, bool):
            align = Alignment(horizontal="left", vertical="center", indent=1)
        elif isinstance(val, (int, float)):
            align = Alignment(horizontal="center", vertical="center")
        else:
            align = Alignment(horizontal="left", vertical="center", indent=1)
    cell.alignment = align


def style_hyperlink(cell):
    cell.font = Font(name="Arial", size=10, color=HYPERLINK_COLOR, underline="single")
    # Hyperlinks are ItemCode text — left-justify
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def apply_ror_target_format(ws, cell_range, target_decimal):
    """Apply the three-color target-based format to ROR cells.

    Green: >= target
    Yellow: target - 5pts <= x < target
    Red: < target - 5pts
    """
    warn_threshold = max(0, target_decimal - 0.05)

    good_fill = PatternFill("solid", start_color=GOOD_FILL, end_color=GOOD_FILL)
    warn_fill = PatternFill("solid", start_color=WARN_FILL, end_color=WARN_FILL)
    bad_fill = PatternFill("solid", start_color=BAD_FILL, end_color=BAD_FILL)

    good_font = Font(name="Arial", size=10, color=GOOD_FONT, bold=True)
    warn_font = Font(name="Arial", size=10, color=WARN_FONT, bold=True)
    bad_font = Font(name="Arial", size=10, color=BAD_FONT, bold=True)

    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'AND(ISNUMBER(INDIRECT(ADDRESS(ROW(),COLUMN()))), INDIRECT(ADDRESS(ROW(),COLUMN()))>={target_decimal})'],
                    fill=good_fill, font=good_font, stopIfTrue=True)
    )
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'AND(ISNUMBER(INDIRECT(ADDRESS(ROW(),COLUMN()))), INDIRECT(ADDRESS(ROW(),COLUMN()))>={warn_threshold})'],
                    fill=warn_fill, font=warn_font, stopIfTrue=True)
    )
    ws.conditional_formatting.add(
        cell_range,
        FormulaRule(formula=[f'AND(ISNUMBER(INDIRECT(ADDRESS(ROW(),COLUMN()))), INDIRECT(ADDRESS(ROW(),COLUMN()))<{warn_threshold})'],
                    fill=bad_fill, font=bad_font, stopIfTrue=True)
    )


def apply_utilization_heatmap(ws, cell_range):
    """Red/yellow/green gradient: 0 → 50% → 100%+."""
    ws.conditional_formatting.add(
        cell_range,
        ColorScaleRule(
            start_type="num", start_value=0, start_color=HEATMAP_LOW,
            mid_type="num", mid_value=0.5, mid_color=HEATMAP_MID,
            end_type="num", end_value=1.0, end_color=HEATMAP_HIGH,
        )
    )


def apply_revenue_heatmap(ws, cell_range):
    """White → blue gradient, relative min/max."""
    ws.conditional_formatting.add(
        cell_range,
        ColorScaleRule(
            start_type="min", start_color="FFFFFF",
            end_type="max", end_color="5B9BD5",
        )
    )


def _estimate_display_length(cell):
    """Estimate how wide a cell's displayed content will be in characters."""
    val = cell.value
    if val is None:
        return 0
    if isinstance(val, str) and val.startswith("="):
        # Formula — we can't evaluate here. Assume a medium width.
        return 10
    if isinstance(val, bool):
        return 5
    if isinstance(val, (int, float)):
        nf = cell.number_format or ""
        if "$" in nf:
            return len(f"${val:,.2f}")
        if "%" in nf:
            # "0.0%" style
            return len(f"{val * 100:.1f}%") + 1
        if "," in nf:
            if "." in nf:
                return len(f"{val:,.1f}")
            return len(f"{val:,.0f}")
        if abs(val) < 1:
            return len(f"{val:.2f}")
        if float(val).is_integer():
            return len(str(int(val)))
        return len(f"{val:.1f}")
    return len(str(val))


def auto_adjust_column_widths(ws, min_width=6, max_width=50, padding=2):
    """Resize columns based on content. Multi-column merged anchors are
    ignored so a wide merged title doesn't stretch column A."""
    merged_non_anchor = set()
    merged_wide_anchors = set()
    for mr in ws.merged_cells.ranges:
        colspan = mr.max_col - mr.min_col + 1
        for row_i in range(mr.min_row, mr.max_row + 1):
            for col_i in range(mr.min_col, mr.max_col + 1):
                if row_i == mr.min_row and col_i == mr.min_col:
                    if colspan > 1:
                        merged_wide_anchors.add((row_i, col_i))
                else:
                    merged_non_anchor.add((row_i, col_i))

    col_widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            coord = (cell.row, cell.column)
            if coord in merged_non_anchor:
                continue
            if coord in merged_wide_anchors:
                continue
            text_len = _estimate_display_length(cell)
            if cell.font and getattr(cell.font, "bold", False):
                text_len = int(text_len * 1.08) + 1
            col_letter = get_column_letter(cell.column)
            if text_len > col_widths.get(col_letter, 0):
                col_widths[col_letter] = text_len

    for col_letter, width in col_widths.items():
        w = min(max_width, max(min_width, width + padding))
        ws.column_dimensions[col_letter].width = w


# ---------------------------------------------------------------------------
# Build: Category Rollup Tab
# ---------------------------------------------------------------------------

def build_rollup_tab(wb, items, rentals_by_key, current_qty, targets_cfg, sites, input_label,
                     ttm_start, ttm_end, prior_cy, cy_minus2):
    ws = wb.create_sheet("Rollup", 0)

    # Title
    ws.merge_cells("A1:Q1")
    ws["A1"] = f"{input_label} — ROR & Utilization Trend Analysis"
    style_title(ws["A1"])
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:Q2")
    ws["A2"] = (f"Generated {datetime.now().strftime('%m/%d/%Y %I:%M %p')}   |   "
                f"TTM window: {ttm_start[0]}-{ttm_start[1]:02d} → {ttm_end[0]}-{ttm_end[1]:02d}   |   "
                f"Data window: 2021-03 → {ttm_end[0]}-{ttm_end[1]:02d}")
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="595959")
    ws["A2"].alignment = Alignment(horizontal="center")

    # Headers — ROA TTM inserted after ROR TTM (col F). No target coloring on ROA.
    headers = [
        "ITEMCODE", "Description", "Current Qty", "Replacement Cost",
        "ROR TTM", "ROA TTM", f"ROR {prior_cy}", f"ROR {cy_minus2}", "YoY Δ ROR",
        "Util TTM", f"Util {prior_cy}", f"Util {cy_minus2}", "YoY Δ Util",
        "Target", "ROR vs Target", "First Data Month", "Category"
    ]
    header_row = 4
    for i, h in enumerate(headers, start=1):
        c = ws.cell(row=header_row, column=i, value=h)
        style_header(c)
    ws.row_dimensions[header_row].height = 32

    # Helper row numbers for totals row
    data_start = header_row + 1
    row = data_start

    for item in items:
        iid = int(item["id"])
        title = item["title"]
        desc = item.get("description") or ""
        cat_title = item.get("category_title") or ""
        target = resolve_target(targets_cfg, cat_title)

        overall_rows = rentals_by_key.get((iid, None), [])

        # First data month
        first_month_str = ""
        if overall_rows:
            sorted_rows = sorted(overall_rows, key=lambda r: (int(r["year"]), int(r["month"])))
            first_month_str = f"{sorted_rows[0]['year']}-{int(sorted_rows[0]['month']):02d}"

        # Replacement cost — RA-matching: purchase_cost × (1 + markup%).
        # If purchase_cost is 0, fall back to latest stored replacement_cost_amount
        # (just so the Replacement Cost column isn't blank), but ROR can't be
        # computed in that case and will show blank.
        replacement_cost = derived_replacement_cost(item)
        if replacement_cost is None and overall_rows:
            latest = max(overall_rows, key=lambda r: (int(r["year"]), int(r["month"])))
            rc = latest.get("replacement_cost_amount")
            if rc is not None and float(rc) > 0:
                replacement_cost = float(rc)

        # TTM window aggregation
        ttm_rows = [r for r in overall_rows if month_in_window(
            int(r["year"]), int(r["month"]), ttm_start[0], ttm_start[1], ttm_end[0], ttm_end[1])]
        ttm = aggregate_window(ttm_rows, replacement_cost=replacement_cost)

        # Prior CY
        cy_rows = [r for r in overall_rows if int(r["year"]) == prior_cy]
        cy = aggregate_window(cy_rows, replacement_cost=replacement_cost)

        # 2 CY back
        cy2_rows = [r for r in overall_rows if int(r["year"]) == cy_minus2]
        cy2 = aggregate_window(cy2_rows, replacement_cost=replacement_cost)

        # Current qty
        cur_qty = current_qty.get(iid, {}).get("Overall", 0)

        # Write the row
        ws.cell(row=row, column=1, value=title)
        ws.cell(row=row, column=1).hyperlink = (
            f"https://portal.mainlight.com/advantage/items/view/{iid}?title={title}&search.type=rent"
        )
        style_hyperlink(ws.cell(row=row, column=1))
        ws.cell(row=row, column=1).border = BORDER

        ws.cell(row=row, column=2, value=desc)
        ws.cell(row=row, column=3, value=cur_qty)
        ws.cell(row=row, column=4, value=replacement_cost)
        ws.cell(row=row, column=4).number_format = '"$"#,##0.00'

        # ROR TTM (E) and ROA TTM (F)
        ws.cell(row=row, column=5, value=ttm["ror"] if ttm and ttm["ror"] is not None else None)
        ws.cell(row=row, column=5).number_format = "0.0%"

        roa_ttm = compute_roa(ttm, item)
        ws.cell(row=row, column=6, value=roa_ttm if roa_ttm is not None else None)
        ws.cell(row=row, column=6).number_format = "0.0%"

        # ROR prior_cy (G) and cy_minus2 (H)
        ws.cell(row=row, column=7, value=cy["ror"] if cy and cy["ror"] is not None else None)
        ws.cell(row=row, column=8, value=cy2["ror"] if cy2 and cy2["ror"] is not None else None)
        for col in (7, 8):
            ws.cell(row=row, column=col).number_format = "0.0%"

        # YoY Δ ROR (I)
        if cy and cy2 and cy["ror"] is not None and cy2["ror"] is not None:
            ws.cell(row=row, column=9, value=cy["ror"] - cy2["ror"]).number_format = "+0.0%;-0.0%;—"
        else:
            ws.cell(row=row, column=9, value=None)

        # Util columns (J/K/L)
        ws.cell(row=row, column=10, value=ttm["utilization"] if ttm and ttm["utilization"] is not None else None)
        ws.cell(row=row, column=11, value=cy["utilization"] if cy and cy["utilization"] is not None else None)
        ws.cell(row=row, column=12, value=cy2["utilization"] if cy2 and cy2["utilization"] is not None else None)
        for col in (10, 11, 12):
            ws.cell(row=row, column=col).number_format = "0.0%"

        # YoY Δ Util (M)
        if cy and cy2 and cy["utilization"] is not None and cy2["utilization"] is not None:
            ws.cell(row=row, column=13, value=cy["utilization"] - cy2["utilization"]).number_format = "+0.0%;-0.0%;—"
        else:
            ws.cell(row=row, column=13, value=None)

        # Target (N) / ROR vs Target (O)
        ws.cell(row=row, column=14, value=target).number_format = "0.0%"
        if ttm and ttm["ror"] is not None:
            ws.cell(row=row, column=15, value=ttm["ror"] - target).number_format = "+0.0%;-0.0%;—"
        else:
            ws.cell(row=row, column=15, value=None)

        # First Data Month (P) / Category (Q)
        ws.cell(row=row, column=16, value=first_month_str)
        ws.cell(row=row, column=17, value=cat_title)

        # Apply base styling / alternating fill to cols 2-17
        for col in range(2, 18):
            c = ws.cell(row=row, column=col)
            style_data(c, row_idx=row)

        row += 1

    data_end = row - 1

    # Totals row — weighted averages using numerators/denominators.
    # We recompute them here for the TTM window only, since the totals row
    # represents the category-wide current-state number.
    sum_ann_rev = 0.0
    sum_tot_repl = 0.0
    sum_tot_actual = 0.0
    sum_weeks_billed = 0.0
    sum_weeks_owned = 0.0
    sum_current_qty = 0
    sum_replacement_value = 0.0
    for item in items:
        iid = int(item["id"])
        overall_rows = rentals_by_key.get((iid, None), [])
        # Use RA-matching replacement cost for the weighted ROR denominator.
        rc_item = derived_replacement_cost(item)
        if rc_item is None and overall_rows:
            latest = max(overall_rows, key=lambda r: (int(r["year"]), int(r["month"])))
            v = latest.get("replacement_cost_amount")
            if v is not None and float(v) > 0:
                rc_item = float(v)
        ttm_rows = [r for r in overall_rows if month_in_window(
            int(r["year"]), int(r["month"]), ttm_start[0], ttm_start[1], ttm_end[0], ttm_end[1])]
        ttm = aggregate_window(ttm_rows, replacement_cost=rc_item)
        if ttm:
            sum_ann_rev += ttm["annualized_revenue"] or 0
            sum_tot_repl += ttm["total_replacement"] or 0
            sum_weeks_billed += ttm["total_weeks_billed"] or 0
            sum_weeks_owned += ttm["weeks_owned"] or 0
            # Actual-cost total for ROA — only include items w/ populated purchase_cost
            ceil_q = ttm.get("ceiling_avg_owned") or 0
            pc = float(item.get("purchase_cost") or 0)
            if ceil_q > 0 and pc > 0:
                sum_tot_actual += ceil_q * pc
        cur = current_qty.get(iid, {}).get("Overall", 0)
        sum_current_qty += cur
        # Category-wide replacement-value rollup: prefer the derived RA-matching
        # cost; fall back to the stored replacement_cost_amount only if markup
        # data is missing.
        rc = rc_item
        if rc is None and overall_rows:
            latest = max(overall_rows, key=lambda r: (int(r["year"]), int(r["month"])))
            v = latest.get("replacement_cost_amount")
            if v is not None:
                rc = float(v)
        if rc is None:
            rc = 0.0
        sum_replacement_value += cur * rc

    totals_row = row
    ws.cell(row=totals_row, column=1, value="TOTALS / WEIGHTED")
    ws.cell(row=totals_row, column=1).font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    ws.cell(row=totals_row, column=1).fill = PatternFill("solid", start_color=NAVY_MED, end_color=NAVY_MED)
    ws.cell(row=totals_row, column=1).alignment = Alignment(horizontal="left", indent=1)

    ws.cell(row=totals_row, column=3, value=sum_current_qty)
    ws.cell(row=totals_row, column=4, value=(sum_replacement_value / sum_current_qty) if sum_current_qty else 0)
    ws.cell(row=totals_row, column=4).number_format = '"$"#,##0.00'

    # Weighted ROR (E) and weighted ROA (F)
    weighted_ror = (sum_ann_rev / sum_tot_repl) if sum_tot_repl > 0 else None
    ws.cell(row=totals_row, column=5, value=weighted_ror).number_format = "0.0%"
    weighted_roa = (sum_ann_rev / sum_tot_actual) if sum_tot_actual > 0 else None
    ws.cell(row=totals_row, column=6, value=weighted_roa).number_format = "0.0%"

    # Weighted utilization (J)
    weighted_util = (sum_weeks_billed / sum_weeks_owned) if sum_weeks_owned > 0 else None
    ws.cell(row=totals_row, column=10, value=weighted_util).number_format = "0.0%"

    # Category-level target (use the input-label category's target)
    cat_target = resolve_target(targets_cfg, input_label)
    ws.cell(row=totals_row, column=14, value=cat_target).number_format = "0.0%"
    if weighted_ror is not None:
        ws.cell(row=totals_row, column=15, value=weighted_ror - cat_target).number_format = "+0.0%;-0.0%;—"

    for col in range(2, 18):
        c = ws.cell(row=totals_row, column=col)
        c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", start_color=NAVY_MED, end_color=NAVY_MED)
        c.border = BORDER
        # Align totals row: description (B) and category (Q) left; rest center
        if col in (2, 17):
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        else:
            c.alignment = Alignment(horizontal="center", vertical="center")

    # Target-based conditional formatting — ROR columns only (E = ROR TTM,
    # G:H = ROR prior years). ROA (F) intentionally skipped — Dave only wants
    # target coloring on ROR, per his preference.
    apply_ror_target_format(ws, f"E{data_start}:E{data_end}", cat_target)
    apply_ror_target_format(ws, f"G{data_start}:H{data_end}", cat_target)

    # Utilization columns — no coloring (only ROR gets target bands)

    # Auto-size columns based on content (incl. totals row)
    auto_adjust_column_widths(ws, min_width=9, max_width=46)

    # Freeze panes so headers stay visible
    ws.freeze_panes = ws.cell(row=data_start, column=3)

    # Auto-filter spans A:Q (17 cols now that ROA was added)
    ws.auto_filter.ref = f"A{header_row}:Q{data_end}"

    return ws


# ---------------------------------------------------------------------------
# Build: Per-Item Tab
# ---------------------------------------------------------------------------

def build_item_tab(wb, item, rentals_by_key, current_qty, targets_cfg, sites,
                   ttm_start, ttm_end, years):
    iid = int(item["id"])
    title = item["title"]
    desc = item.get("description") or ""
    cat_title = item.get("category_title") or ""
    target = resolve_target(targets_cfg, cat_title)

    # RA-matching replacement cost used for ALL ROR figures on this tab.
    # Falls back to the latest stored replacement_cost_amount only when
    # purchase_cost is 0/missing (data-hygiene edge case).
    overall_rows_for_rc = rentals_by_key.get((iid, None), [])
    item_rc = derived_replacement_cost(item)
    if item_rc is None and overall_rows_for_rc:
        latest = max(overall_rows_for_rc, key=lambda r: (int(r["year"]), int(r["month"])))
        v = latest.get("replacement_cost_amount")
        if v is not None and float(v) > 0:
            item_rc = float(v)

    # Build tab name (max 31 chars)
    short_desc = desc[:15] if desc else ""
    tab_name = f"{title} - {short_desc}"[:31] if short_desc else title[:31]
    # Sanitize for Excel
    for ch in [":", "\\", "/", "?", "*", "[", "]"]:
        tab_name = tab_name.replace(ch, "-")
    ws = wb.create_sheet(tab_name)

    # Build the sections: Overall + each active site that has data
    sections = [("Overall", None, "Overall")]
    for s in sites:
        sid = int(s["id"])
        code = s["title"]
        display = SITE_DISPLAY.get(code, code)
        sections.append((display, sid, code))

    r = 1  # current row

    # Title
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    ws.cell(row=r, column=1, value=f"{title}  —  {desc}")
    style_title(ws.cell(row=r, column=1))
    ws.row_dimensions[r].height = 26
    r += 1

    # Subtitle
    cur_qty = current_qty.get(iid, {}).get("Overall", 0)
    target_pct = f"{target * 100:.0f}%"
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    ws.cell(row=r, column=1, value=(
        f"Category: {cat_title}   |   Target ROR: {target_pct}   |   "
        f"Current Qty: {cur_qty}   |   TTM window: "
        f"{ttm_start[0]}-{ttm_start[1]:02d} → {ttm_end[0]}-{ttm_end[1]:02d}"
    ))
    ws.cell(row=r, column=1).font = Font(name="Arial", size=10, italic=True, color="595959")
    ws.cell(row=r, column=1).alignment = Alignment(horizontal="center")
    r += 2

    for section_name, site_id, site_code in sections:
        rows_for_section = rentals_by_key.get((iid, site_id), [])

        # Skip per-site sections with no data at all
        if site_id is not None and not rows_for_section:
            continue

        # --- Section header band ---
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
        label = section_name
        if site_id is not None:
            qty_here = current_qty.get(iid, {}).get(site_code, 0)
            label = f"{section_name} ({site_code}) — Current Qty: {qty_here}"
        ws.cell(row=r, column=1, value=label)
        style_section_header(ws.cell(row=r, column=1), color=NAVY_MED)
        ws.row_dimensions[r].height = 22
        r += 1

        # --- Annual summary ---
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        ws.cell(row=r, column=1, value="Annual Summary")
        style_section_header(ws.cell(row=r, column=1), color=NAVY_LIGHT)
        r += 1

        # ROA column inserted between ROR and Utilization.
        annual_headers = ["Year", "Avg Owned", "Revenue", "Weeks Billed", "Annualized ROR",
                          "Annualized ROA", "Utilization", "vs Target", "Notes"]
        for i, h in enumerate(annual_headers, start=1):
            style_header(ws.cell(row=r, column=i, value=h))
        r += 1

        # Rows — each year + TTM
        year_rows = [("2021 (Mar-Dec)" if y == 2021 else str(y), y) for y in years]
        # Trim to only years where data for this section exists
        included = []
        for label_, y in year_rows:
            # For "overall" section we include all years with any data
            # For per-site, only include if the site has any row in that year
            y_rows = [x for x in rows_for_section if int(x["year"]) == y]
            if site_id is None:
                if y_rows:
                    included.append((label_, y, y_rows))
            else:
                if y_rows:
                    included.append((label_, y, y_rows))

        # For 2026 (current year), append "YTD" to label
        last_year = ttm_end[0]
        final_included = []
        for label_, y, y_rows in included:
            if y == last_year and ttm_end[1] < 12:
                label_ = f"{y} YTD (Jan-{MONTHS[ttm_end[1]-1]})"
            final_included.append((label_, y, y_rows))

        # TTM as the last summary row
        ttm_rows = [x for x in rows_for_section if month_in_window(
            int(x["year"]), int(x["month"]), ttm_start[0], ttm_start[1], ttm_end[0], ttm_end[1])]
        if ttm_rows:
            final_included.append(("TTM", None, ttm_rows))

        summary_data_start_row = r
        for label_, y, y_rows in final_included:
            # Annual Summary: include ALL rows (including zero-owned cross-site
            # months) so Utilization matches RA's portal exactly. ROR will also
            # include cross-site revenue in the numerator. A "N month(s)
            # cross-site only" note is added when some rows had no owned qty.
            agg = aggregate_window(y_rows, include_zero_owned=True,
                                   replacement_cost=item_rc)
            if agg is None:
                continue

            style_data(ws.cell(row=r, column=1, value=label_), row_idx=r, bold=(label_ == "TTM"))
            style_data(ws.cell(row=r, column=2, value=agg["avg_owned"] if agg["avg_owned"] else None), row_idx=r)
            ws.cell(row=r, column=2).number_format = "0.0"

            style_data(ws.cell(row=r, column=3, value=agg["total_revenue"] or 0), row_idx=r)
            ws.cell(row=r, column=3).number_format = '"$"#,##0;"$"(#,##0);"-"'

            style_data(ws.cell(row=r, column=4, value=agg["total_weeks_billed"] or 0), row_idx=r)
            ws.cell(row=r, column=4).number_format = "0.0"

            style_data(ws.cell(row=r, column=5, value=agg["ror"] if agg["ror"] is not None else None), row_idx=r)
            ws.cell(row=r, column=5).number_format = "0.0%"

            # ROA (col 6) — uses item.purchase_cost × ceiling_avg_owned as denominator
            roa_val = compute_roa(agg, item)
            style_data(ws.cell(row=r, column=6, value=roa_val if roa_val is not None else None), row_idx=r)
            ws.cell(row=r, column=6).number_format = "0.0%"

            # Utilization shifted to col 7
            style_data(ws.cell(row=r, column=7, value=agg["utilization"] if agg["utilization"] is not None else None), row_idx=r)
            ws.cell(row=r, column=7).number_format = "0.0%"

            # vs Target shifted to col 8
            if agg["ror"] is not None:
                style_data(ws.cell(row=r, column=8, value=agg["ror"] - target), row_idx=r)
                ws.cell(row=r, column=8).number_format = "+0.0%;-0.0%;—"

            notes = ""
            if site_id is not None:
                owned_row_count = sum(
                    1 for x in y_rows
                    if float(x.get("average_owned_quantity", 0) or 0) > 0
                )
                cross_site_row_count = len(y_rows) - owned_row_count
                if owned_row_count == 0 and cross_site_row_count > 0:
                    notes = "Cross-site revenue only"
                elif cross_site_row_count > 0:
                    notes = f"{cross_site_row_count} month(s) cross-site"
            style_data(ws.cell(row=r, column=9, value=notes), row_idx=r)

            # Target coloring on annualized ROR only (column 5 which is the ROR for annual)
            if agg["ror"] is not None:
                ror_val = agg["ror"]
                if ror_val >= target:
                    ws.cell(row=r, column=5).fill = PatternFill("solid", start_color=GOOD_FILL, end_color=GOOD_FILL)
                    ws.cell(row=r, column=5).font = Font(name="Arial", size=10, bold=True, color=GOOD_FONT)
                elif ror_val >= target - 0.05:
                    ws.cell(row=r, column=5).fill = PatternFill("solid", start_color=WARN_FILL, end_color=WARN_FILL)
                    ws.cell(row=r, column=5).font = Font(name="Arial", size=10, bold=True, color=WARN_FONT)
                else:
                    ws.cell(row=r, column=5).fill = PatternFill("solid", start_color=BAD_FILL, end_color=BAD_FILL)
                    ws.cell(row=r, column=5).font = Font(name="Arial", size=10, bold=True, color=BAD_FONT)

            r += 1

        r += 1  # gap

        # --- Monthly grids ---
        # Utilization has NO coloring per Dave's preference — only ROR gets
        # target-based coloring. Revenue still gets a heatmap for visual scale.
        for metric_key, metric_label, metric_format, heatmap_fn in [
            ("ror", "Monthly ROR % (annualized)", "0.0%", None),
            ("utilization", "Monthly Utilization %", "0.0%", None),
            ("revenue", "Monthly Revenue ($)", '"$"#,##0;"$"(#,##0);"-"', apply_revenue_heatmap),
            ("avg_owned_qty", "Monthly Avg Owned Qty", "0.0", None),
        ]:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
            ws.cell(row=r, column=1, value=metric_label)
            style_section_header(ws.cell(row=r, column=1), color=NAVY_LIGHT)
            r += 1

            # Header row: Year + 12 months + Seasonal Avg
            ws.cell(row=r, column=1, value="Year")
            style_header(ws.cell(row=r, column=1))
            for i, m in enumerate(MONTHS, start=2):
                style_header(ws.cell(row=r, column=i, value=m))
            style_header(ws.cell(row=r, column=14, value="Annual"))
            r += 1

            grid_start_row = r

            exclude_zero = (site_id is not None) and (metric_key in ("ror", "utilization"))

            for y in years:
                year_label = "2021 (Mar-)" if y == 2021 else str(y)
                if y == last_year and ttm_end[1] < 12:
                    year_label = f"{y} YTD"
                style_data(ws.cell(row=r, column=1, value=year_label), row_idx=r, bold=True)

                row_values = []
                for m_idx, _ in enumerate(MONTHS, start=1):
                    if y == 2021 and m_idx < 3:
                        style_data(ws.cell(row=r, column=m_idx + 1, value=None), row_idx=r)
                        row_values.append(None)
                        continue
                    if y == last_year and m_idx > ttm_end[1]:
                        style_data(ws.cell(row=r, column=m_idx + 1, value=None), row_idx=r)
                        row_values.append(None)
                        continue

                    metrics = month_metric_cells(rows_for_section, y, m_idx,
                                                 include_zero_owned=not exclude_zero,
                                                 replacement_cost=item_rc)
                    if metrics is None:
                        cell = ws.cell(row=r, column=m_idx + 1, value=None)
                        style_data(cell, row_idx=r)
                        row_values.append(None)
                        continue

                    val = metrics.get(metric_key)

                    if metric_key in ("ror", "utilization") and metrics.get("cross_site_only"):
                        # Cross-site month — show × marker
                        cell = ws.cell(row=r, column=m_idx + 1, value="×")
                        cell.fill = PatternFill("solid", start_color=CROSS_SITE_FILL, end_color=CROSS_SITE_FILL)
                        cell.font = Font(name="Arial", size=10, italic=True, color="7F7F7F")
                        cell.alignment = Alignment(horizontal="center")
                        cell.border = BORDER
                        cell.comment = Comment(
                            "Cross-site revenue — this site billed the rental but did "
                            "not own the inventory. Excluded from ROR and utilization.",
                            "Report")
                        row_values.append(None)
                        continue

                    if val is None:
                        cell = ws.cell(row=r, column=m_idx + 1, value=None)
                        style_data(cell, row_idx=r)
                    else:
                        cell = ws.cell(row=r, column=m_idx + 1, value=val)
                        cell.number_format = metric_format
                        style_data(cell, row_idx=r)
                    row_values.append(val)

                # Annual summary column (col 14) — recompute the aggregate for this year
                y_rows = [x for x in rows_for_section if int(x["year"]) == y]
                agg_y = aggregate_window(y_rows, include_zero_owned=not exclude_zero,
                                         replacement_cost=item_rc) if y_rows else None
                if agg_y:
                    if metric_key == "ror":
                        annual_val = agg_y["ror"]
                    elif metric_key == "utilization":
                        annual_val = agg_y["utilization"]
                    elif metric_key == "revenue":
                        annual_val = agg_y["total_revenue"]
                    else:
                        annual_val = agg_y["avg_owned"]
                else:
                    annual_val = None

                if annual_val is None:
                    cell = ws.cell(row=r, column=14, value=None)
                    style_data(cell, row_idx=r, bold=True)
                else:
                    cell = ws.cell(row=r, column=14, value=annual_val)
                    cell.number_format = metric_format
                    style_data(cell, row_idx=r, bold=True)

                r += 1

            # Seasonal average row
            style_data(ws.cell(row=r, column=1, value="Seasonal Avg"), row_idx=r, bold=True)
            ws.cell(row=r, column=1).font = Font(name="Arial", size=10, bold=True, italic=True)
            for m_idx in range(1, 13):
                col_letter = get_column_letter(m_idx + 1)
                rng = f"{col_letter}{grid_start_row}:{col_letter}{r - 1}"
                cell = ws.cell(row=r, column=m_idx + 1, value=f"=IFERROR(AVERAGE({rng}),\"\")")
                cell.number_format = metric_format
                cell.font = Font(name="Arial", size=10, bold=True, italic=True)
                cell.fill = PatternFill("solid", start_color=ROW_ALT, end_color=ROW_ALT)
                cell.border = BORDER
                cell.alignment = Alignment(horizontal="center", vertical="center")
            # Annual column on seasonal avg
            ann_rng = f"N{grid_start_row}:N{r - 1}"
            cell = ws.cell(row=r, column=14, value=f"=IFERROR(AVERAGE({ann_rng}),\"\")")
            cell.number_format = metric_format
            cell.font = Font(name="Arial", size=10, bold=True, italic=True)
            cell.fill = PatternFill("solid", start_color=ROW_ALT, end_color=ROW_ALT)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            r += 1

            # Conditional formatting
            if metric_key == "ror":
                grid_range = f"B{grid_start_row}:N{r - 2}"
                apply_ror_target_format(ws, grid_range, target)
            elif heatmap_fn is not None:
                grid_range = f"B{grid_start_row}:M{r - 2}"
                heatmap_fn(ws, grid_range)

            r += 1  # gap between metric grids

        r += 2  # extra gap between sections

    # Auto-fit columns based on content
    auto_adjust_column_widths(ws, min_width=8, max_width=40)

    # Row 1 bigger
    ws.row_dimensions[1].height = 26

    return ws


# ---------------------------------------------------------------------------
# Build: Methodology Tab
# ---------------------------------------------------------------------------

def build_methodology_tab(wb, targets_cfg, ttm_start, ttm_end, input_label, item_count):
    ws = wb.create_sheet("Methodology")

    ws.merge_cells("A1:D1")
    ws["A1"] = "Methodology & Notes"
    style_title(ws["A1"])
    ws.row_dimensions[1].height = 26

    r = 3
    content = [
        ("About this report", "bold", None),
        (f"Scope: {input_label}   |   Items analyzed: {item_count}", None, None),
        (f"Generated: {datetime.now().strftime('%m/%d/%Y %I:%M %p')}", None, None),
        (f"Data window: 2021-03 (hard earliest) → {ttm_end[0]}-{ttm_end[1]:02d} (last complete month)", None, None),
        (f"TTM window: {ttm_start[0]}-{ttm_start[1]:02d} → {ttm_end[0]}-{ttm_end[1]:02d} (rolling 12 months)", None, None),
        (f"Source database: mlidb   |   Source table: mli_roi_rentals (RA's precomputed monthly rollup)", None, None),
        ("", None, None),

        ("Formulas", "bold", None),
        ("The formulas below match Rental Advantage's own ROR and Utilization calculations exactly.", None, None),
        ("For any aggregation window (a calendar year, a single month, the trailing 12 months):", None, None),
        ("", None, None),
        ("  Avg Owned          = SUM(average_owned_quantity) / number_of_months", "mono", None),
        ("  Ceiling Avg Owned  = CEILING(Avg Owned)", "mono", None),
        ("  Revenue            = SUM(owned_revenue_amount)", "mono", None),
        ("  Annualized Revenue = Revenue / SUM(days) × 365", "mono", None),
        ("  Replacement Cost   = items.purchase_cost × (1 + markup%)", "mono", None),
        ("  Total Replacement  = Ceiling Avg Owned × Replacement Cost", "mono", None),
        ("  Annual ROR         = Annualized Revenue / Total Replacement", "mono", None),
        ("", None, None),
        ("  Note: RA's ROR report computes Replacement Cost as purchase_cost × (1 + markup%),", None, None),
        ("  NOT the `replacement_cost_amount` column stored on the mli_roi_rentals monthly", None, None),
        ("  rollup. That stored column tracks a depreciated book value and produces different", None, None),
        ("  (lower) ROR figures than the RA portal. This report uses the derived formula to", None, None),
        ("  match the portal. Markup comes from items.replacement_markup_percent (or the", None, None),
        ("  category default when that's blank).", None, None),
        ("", None, None),
        ("  Weeks Owned        = Avg Owned × SUM(days) / 7", "mono", None),
        ("  Utilization        = SUM(weeks_billed) / Weeks Owned", "mono", None),
        ("", None, None),

        ("Return on Actual (ROA)", "bold", None),
        ("ROA uses the actual per-unit purchase cost from the item record (the initial PO cost)", None, None),
        ("rather than the marked-up replacement cost used by ROR.", None, None),
        ("", None, None),
        ("  Total Actual       = Ceiling Avg Owned × items.purchase_cost", "mono", None),
        ("  ROA                = Annualized Revenue / Total Actual", "mono", None),
        ("", None, None),
        ("ROR answers 'what return are we earning against the cost of replacing these units today?'", None, None),
        ("ROA answers 'what return are we earning against the capital we actually invested?'", None, None),
        ("ROA is usually higher than ROR for mature fleets bought before price increases. Items", None, None),
        ("with a missing purchase_cost (0) show blank ROA — that's a data-cleanup flag.", None, None),
        ("Target bands apply only to ROR, not ROA.", None, None),
        ("", None, None),

        ("Monthly numbers", "bold", None),
        ("Each monthly cell uses the formulas above applied to that single month.", None, None),
        ("Revenue × 365 ÷ days annualizes the month to a yearly-equivalent run rate, which is", None, None),
        ("what makes month-to-month values comparable against the annual category ROR target.", None, None),
        ("", None, None),

        ("Cross-site revenue handling", "bold", None),
        ("RA sometimes records a rental's revenue against the site that billed it, even when", None, None),
        ("that site owns zero units of the item (cross-site shipments). On per-site sections,", None, None),
        ("those months are shown as × with a tooltip and are excluded from that site's ROR and", None, None),
        ("utilization so the numbers reflect only months where the site actually owned inventory.", None, None),
        ("", None, None),

        ("Category ROR targets", "bold", None),
    ]

    for text, style, _ in content:
        ws.cell(row=r, column=1, value=text)
        if style == "bold":
            ws.cell(row=r, column=1).font = Font(name="Arial", size=11, bold=True, color=NAVY)
        elif style == "mono":
            ws.cell(row=r, column=1).font = Font(name="Consolas", size=10)
        else:
            ws.cell(row=r, column=1).font = Font(name="Arial", size=10)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        r += 1

    # Targets table
    targets = targets_cfg["targets"]
    style_header(ws.cell(row=r, column=1, value="Category"))
    style_header(ws.cell(row=r, column=2, value="Target ROR"))
    r += 1
    for key, val in targets.items():
        if key.startswith("_"):
            continue
        c1 = ws.cell(row=r, column=1, value=key)
        c2 = ws.cell(row=r, column=2, value=val)
        c2.number_format = "0.0%"
        for c in (c1, c2):
            style_data(c, row_idx=r)
        r += 1

    r += 2
    ws.cell(row=r, column=1, value="Color scheme on ROR cells:").font = Font(name="Arial", size=11, bold=True)
    r += 1
    for label, fill_color, font_color in [
        ("At or above target", GOOD_FILL, GOOD_FONT),
        ("Within 5 points below target", WARN_FILL, WARN_FONT),
        ("More than 5 points below target", BAD_FILL, BAD_FONT),
    ]:
        c = ws.cell(row=r, column=1, value=label)
        c.fill = PatternFill("solid", start_color=fill_color, end_color=fill_color)
        c.font = Font(name="Arial", size=10, bold=True, color=font_color)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        r += 1

    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16

    return ws


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--items", required=True)
    ap.add_argument("--rentals", required=True)
    ap.add_argument("--current-qty", required=True)
    ap.add_argument("--sites", required=True)
    ap.add_argument("--targets", required=True)
    ap.add_argument("--input-label", required=True,
                    help="Category name or ItemCode (used in titles)")
    ap.add_argument("--input-type", required=True, choices=["category", "item"])
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    with open(args.items) as f:
        items = json.load(f)
    with open(args.rentals) as f:
        rentals = json.load(f)
    with open(args.current_qty) as f:
        current_qty_raw = json.load(f)
    with open(args.sites) as f:
        sites = json.load(f)

    targets_cfg = load_targets(args.targets)

    rentals_by_key = group_rentals(rentals)
    current_qty = group_current_qty(current_qty_raw)

    # TTM / year buckets
    ttm_sy, ttm_sm, ttm_ey, ttm_em = ttm_window()
    ttm_start = (ttm_sy, ttm_sm)
    ttm_end = (ttm_ey, ttm_em)

    # Most recent completed calendar year = the last year where we have Dec data
    # Simplest definition: if ttm_em == 12, prior_cy = ttm_ey; else prior_cy = ttm_ey - 1
    # Actually, the user wants "most recent completed calendar year" which is the last
    # full CY we have data for. If we're partway through 2026, the most recent completed
    # full year is 2025.
    today = datetime.now()
    if today.month == 1 and today.day == 1:
        prior_cy = today.year - 1  # rare edge
    else:
        prior_cy = today.year - 1  # 2025 when running in 2026
    cy_minus2 = prior_cy - 1      # 2024

    # All years to include in the monthly grids
    all_years = list(range(2021, today.year + 1))

    wb = Workbook()
    # Remove default sheet
    default = wb.active
    wb.remove(default)

    # Rollup tab (or Item Summary for single-item mode — same code path works)
    build_rollup_tab(wb, items, rentals_by_key, current_qty, targets_cfg, sites,
                     args.input_label, ttm_start, ttm_end, prior_cy, cy_minus2)

    # Per-item tabs
    # Sort items by description like the category-aging-report does
    items_sorted = sorted(items, key=lambda it: (it.get("description") or "", it.get("title") or ""))
    for item in items_sorted:
        build_item_tab(wb, item, rentals_by_key, current_qty, targets_cfg, sites,
                       ttm_start, ttm_end, all_years)

    # Methodology
    build_methodology_tab(wb, targets_cfg, ttm_start, ttm_end, args.input_label, len(items))

    wb.save(args.output)
    print(f"Saved: {args.output}")


if __name__ == "__main__":
    main()
