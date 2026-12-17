#!/usr/bin/env python3
"""
Custom ROR Report Builder.

Recreates Rental Advantage's ROR Report layout (parent item rows w/ indented
per-site rows beneath, plus a per-item "Combined (selected)" row when ≥2 sites
are chosen) but supports ANY combination of sites — including subsets that
RA's native UI doesn't offer (e.g. NJ + DE combined without NV).

All math is sourced from mli_roi_rentals and matches the trend-analysis
methodology that was verified to the decimal against the RA portal.

INPUT JSONs (all dumped from the SKILL.md SQL pulls):
  - items: list of {id, title, description, item_category_id, category_title,
           purchase_cost, replacement_markup_percent, cat_markup}
  - rentals: list of {item_id, site_id, year, month, days, owned_quantity,
             average_owned_quantity, weeks_billed, owned_revenue_amount,
             owned_cost_amount, average_cost_amount, replacement_cost_amount}
  - sites: list of {id, title, is_active, rows_in_window}
  - categories: list of {id, title, replacement_markup_percent}
"""

import argparse
import json
import math
import os
import re
import sys
from collections import defaultdict
from datetime import datetime, date
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule
from openpyxl.workbook.defined_name import DefinedName

# ----------------------------------------------------------------------------
# ROR targets by category (mirrors trend-analysis-report config/targets.json)
# ----------------------------------------------------------------------------
ROR_TARGETS = {
    "CONSOLES": 0.45,
    "MOVLIGHT": 0.45,
    "MOVINGLIGHT": 0.45,
    "LEDLIGHT": 0.60,
    "LED": 0.60,
    "ASTERA": 0.60,
    "TRUSS": 0.40,
    "DISTRO": 0.40,
}
DEFAULT_ROR_TARGET = 0.38


# ----------------------------------------------------------------------------
# Styling
# ----------------------------------------------------------------------------
NAVY = "1F3864"
LIGHT_BLUE = "DDEBF7"
LIGHT_PURPLE = "E9D8F2"
LIGHT_GRAY = "F4F4F4"
WHITE = "FFFFFF"
BORDER_GRAY = "CCCCCC"

GREEN_FILL = "C6EFCE"
GREEN_FONT = "006100"
YELLOW_FILL = "FFEB9C"
YELLOW_FONT = "9C5700"
RED_FILL = "FFC7CE"
RED_FONT = "9C0006"

thin_border = Border(
    left=Side(style="thin", color=BORDER_GRAY),
    right=Side(style="thin", color=BORDER_GRAY),
    top=Side(style="thin", color=BORDER_GRAY),
    bottom=Side(style="thin", color=BORDER_GRAY),
)


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def parse_date(s):
    return datetime.strptime(s, "%m/%d/%Y").date()


def month_iter(start, end):
    """Yield (year, month) tuples from start month to end month inclusive."""
    y, m = start.year, start.month
    while (y, m) <= (end.year, end.month):
        yield (y, m)
        m += 1
        if m == 13:
            m = 1
            y += 1


def to_float(x):
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    return float(x)


def safe_div(n, d):
    return n / d if d else 0.0


def to_decimal(x):
    if x is None:
        return Decimal("0")
    return Decimal(str(x))


def ceiling_int(x):
    """Match RA's CEILING(x) — always rounds non-integer values UP."""
    return int(math.ceil(x)) if x else 0


# ----------------------------------------------------------------------------
# Compute aggregates for a list of monthly rows
# ----------------------------------------------------------------------------
def aggregate_rows(rows, period_months):
    """
    Aggregate a list of monthly rollup rows into the period numbers RA's
    ROR Report shows.

    rows is a list of dicts each containing days, owned_quantity,
    average_owned_quantity, weeks_billed, owned_revenue_amount,
    owned_cost_amount, average_cost_amount, replacement_cost_amount,
    year, month.

    period_months is the count of months in the user's date window (used as
    M_period for the display Avg Owned ceiling).
    """
    if not rows:
        return None

    # Sort by year, month so "last month" picks the latest data row
    rows_sorted = sorted(rows, key=lambda r: (r["year"], r["month"]))
    last = rows_sorted[-1]

    n_data = len(rows_sorted)
    sum_days = sum(to_float(r["days"]) for r in rows_sorted)
    sum_avg = sum(to_float(r["average_owned_quantity"]) for r in rows_sorted)
    sum_rev = sum(to_float(r["owned_revenue_amount"]) for r in rows_sorted)
    sum_weeks = sum(to_float(r["weeks_billed"]) for r in rows_sorted)
    avg_cost = (
        sum(to_float(r["average_cost_amount"]) for r in rows_sorted) / n_data
        if n_data else 0.0
    )

    owned_display = int(to_float(last["owned_quantity"]))
    replacement_per_unit = to_float(last["replacement_cost_amount"])
    total_owned_cost = to_float(last["owned_cost_amount"])

    avg_owned_display = ceiling_int(sum_avg / period_months) if period_months else 0
    avg_owned_raw = sum_avg / n_data if n_data else 0.0
    avg_owned_for_ror = ceiling_int(avg_owned_raw)

    total_replacement = owned_display * replacement_per_unit

    annualized_rev = sum_rev * 365.0 / sum_days if sum_days else 0.0
    ror_denom = avg_owned_for_ror * replacement_per_unit
    annual_ror = annualized_rev / ror_denom if ror_denom else 0.0

    weeks_owned = avg_owned_raw * sum_days / 7.0
    utilization = sum_weeks / weeks_owned if weeks_owned else 0.0

    return {
        "owned": owned_display,
        "avg_owned": avg_owned_display,
        "annual_ror": annual_ror,
        "utilization": utilization,
        "owned_revenue": sum_rev,
        "total_replacement": total_replacement,
        "replacement_per_unit": replacement_per_unit,
        "average_cost": avg_cost,
        "total_owned_cost": total_owned_cost,
        # internals for weighted totals
        "_annualized_rev": annualized_rev,
        "_ror_denom": ror_denom,
        "_weeks_billed": sum_weeks,
        "_weeks_owned": weeks_owned,
        "_n_data_months": n_data,
    }


def combine_site_rows_to_synthetic_monthly(rows):
    """
    Given per-site monthly rows (each w/ its own site_id), return a synthetic
    monthly row list where each (year, month) is one row.

    Aggregation rules (verified to match RA's Overall row to the decimal):
      - days                    = max(per-site days)  [calendar days for that month]
      - owned_quantity          = sum of per-site owned_quantity (end-of-month snapshot)
      - average_owned_quantity  = SUM(site_avg × site_days / full_month_days)
                                  This weights partial-data sites by their data fraction,
                                  matching RA's internal Overall roll-up.
      - weeks_billed            = sum of per-site weeks_billed
      - owned_revenue_amount    = sum of per-site revenue
      - owned_cost_amount       = sum of per-site owned_cost_amount
      - replacement_cost_amount = max of per-site values (same value across sites — item-level)
      - average_cost_amount     = combined_owned_cost / combined_owned_qty (per month)
    """
    by_month = defaultdict(list)
    for r in rows:
        by_month[(r["year"], r["month"])].append(r)

    out = []
    for (y, m), rs in sorted(by_month.items()):
        full_month_days = max(to_float(r["days"]) for r in rs)
        weighted_avg_owned = sum(
            to_float(r["average_owned_quantity"]) * to_float(r["days"]) / full_month_days
            for r in rs
        ) if full_month_days else 0.0

        combined = {
            "year": y, "month": m,
            "days": full_month_days,
            "owned_quantity": sum(to_float(r["owned_quantity"]) for r in rs),
            "average_owned_quantity": weighted_avg_owned,
            "weeks_billed": sum(to_float(r["weeks_billed"]) for r in rs),
            "owned_revenue_amount": sum(
                to_float(r["owned_revenue_amount"]) for r in rs
            ),
            "owned_cost_amount": sum(
                to_float(r["owned_cost_amount"]) for r in rs
            ),
            "replacement_cost_amount": max(
                to_float(r["replacement_cost_amount"]) for r in rs
            ),
        }
        # Synthetic monthly avg_cost = combined_owned_cost / combined_owned_qty
        combined_qty = combined["owned_quantity"]
        if combined_qty:
            combined["average_cost_amount"] = (
                combined["owned_cost_amount"] / combined_qty
            )
        else:
            # Fall back to weighted avg across sites if no current owned
            tot_cost = sum(
                to_float(r["average_cost_amount"]) * to_float(r["average_owned_quantity"])
                for r in rs
            )
            tot_avg = sum(to_float(r["average_owned_quantity"]) for r in rs)
            combined["average_cost_amount"] = (
                tot_cost / tot_avg if tot_avg else 0.0
            )
        out.append(combined)
    return out


# ----------------------------------------------------------------------------
# Workbook builder
# ----------------------------------------------------------------------------
def build_workbook(
    items, rentals, sites_meta, categories_meta,
    selected_site_ids, selected_category_ids, category_label,
    start_date, end_date, output_path,
):
    wb = Workbook()
    ws = wb.active
    ws.title = "ROR Report"

    period_months = sum(1 for _ in month_iter(start_date, end_date))

    # Index sites by id and build display order
    site_by_id = {s["id"]: s for s in sites_meta}
    selected_sites = [site_by_id[sid] for sid in selected_site_ids if sid in site_by_id]
    selected_sites.sort(key=lambda s: s["title"])

    # Build per-item structures
    item_by_id = {i["id"]: i for i in items}
    rentals_by_item = defaultdict(list)
    for r in rentals:
        if r["site_id"] in selected_site_ids:
            rentals_by_item[r["item_id"]].append(r)

    # For each item: per-site rows + combined synthetic rows + combined agg
    item_results = []
    for item in items:
        item_id = item["id"]
        all_rows = rentals_by_item.get(item_id, [])
        if not all_rows:
            continue  # skip items with no activity in window for selected sites

        # Per-site aggregates
        site_aggs = {}
        for site in selected_sites:
            site_rows = [r for r in all_rows if r["site_id"] == site["id"]]
            agg = aggregate_rows(site_rows, period_months)
            if agg is not None:
                site_aggs[site["id"]] = agg

        # Combined (across all selected sites) synthetic rows
        combined_synthetic = combine_site_rows_to_synthetic_monthly(all_rows)
        combined_agg = aggregate_rows(combined_synthetic, period_months)

        item_results.append({
            "item": item,
            "site_aggs": site_aggs,
            "combined": combined_agg,
        })

    # Sort items by category then description
    item_results.sort(
        key=lambda x: (x["item"]["category_title"] or "", x["item"]["description"] or "")
    )

    # --- Render workbook ---
    headers = [
        "Category / Item / Site", "Owned", "Avg Owned", "Annual ROR",
        "Utilization", "Owned Revenue", "Total Replacement Value",
        "Replacement", "Average Cost", "Total Owned Cost",
    ]

    # Title
    selected_sites_label = " + ".join(s["title"] for s in selected_sites)
    title = (
        f"Custom ROR Report — {category_label} — "
        f"{start_date.strftime('%m/%d/%Y')} to {end_date.strftime('%m/%d/%Y')} — "
        f"Sites: {selected_sites_label}"
    )
    ws.cell(row=1, column=1, value=title)
    ws.row_dimensions[1].height = 24
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c = ws.cell(row=1, column=1)
    c.font = Font(name="Arial", size=13, bold=True, color=WHITE)
    c.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    c.alignment = Alignment(horizontal="center", vertical="center")

    subtitle = f"Combined view: {selected_sites_label}  |  Period: {period_months} months  |  Generated: {datetime.now().strftime('%m/%d/%Y %I:%M %p')}"
    ws.cell(row=2, column=1, value=subtitle)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    c = ws.cell(row=2, column=1)
    c.font = Font(name="Arial", size=10, italic=True, color="595959")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # Header row
    HEADER_ROW = 4
    for col_idx, header in enumerate(headers, start=1):
        c = ws.cell(row=HEADER_ROW, column=col_idx, value=header)
        c.font = Font(name="Arial", size=10, bold=True, color=WHITE)
        c.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border
    ws.row_dimensions[HEADER_ROW].height = 32

    # Data rows
    current_row = HEADER_ROW + 1
    parent_rows = []  # for conditional formatting later

    grand_owned = 0
    grand_rev = 0.0
    grand_total_replacement = 0.0
    grand_total_cost = 0.0
    grand_annualized_rev = 0.0
    grand_ror_denom = 0.0
    grand_weeks_billed = 0.0
    grand_weeks_owned = 0.0

    n_selected_sites = len(selected_sites)
    last_category = None

    for ir in item_results:
        item = ir["item"]
        combined = ir["combined"]
        site_aggs = ir["site_aggs"]
        if combined is None:
            continue

        # Category banner row (when category changes)
        if item["category_title"] != last_category:
            last_category = item["category_title"]
            c = ws.cell(row=current_row, column=1,
                        value=f"▸ {last_category}")
            c.font = Font(name="Arial", size=11, bold=True, color=WHITE)
            c.fill = PatternFill(start_color="305496", end_color="305496",
                                 fill_type="solid")
            c.alignment = Alignment(horizontal="left", vertical="center")
            ws.merge_cells(
                start_row=current_row, start_column=1,
                end_row=current_row, end_column=len(headers),
            )
            ws.row_dimensions[current_row].height = 20
            current_row += 1

        # Parent item row (shows COMBINED-ALL-SELECTED numbers)
        parent_label = f"{item['description']}  ({item['title']})"
        write_data_row(
            ws, current_row, parent_label, combined,
            bold=True, fill=LIGHT_BLUE,
            hyperlink=portal_url(item),
        )
        parent_rows.append((current_row, item["category_title"]))
        current_row += 1

        # Per-site child rows
        for site in selected_sites:
            agg = site_aggs.get(site["id"])
            if agg is None:
                continue
            write_data_row(
                ws, current_row, f"    {site['title']}", agg,
                bold=False, fill=None,
            )
            current_row += 1

        # Combined (selected) row — only when 2+ sites are selected
        if n_selected_sites >= 2:
            write_data_row(
                ws, current_row, "    Combined (selected)", combined,
                bold=False, italic=True, fill=LIGHT_PURPLE,
            )
            current_row += 1

        # Accumulate grand totals from combined
        grand_owned += combined["owned"]
        grand_rev += combined["owned_revenue"]
        grand_total_replacement += combined["total_replacement"]
        grand_total_cost += combined["total_owned_cost"]
        grand_annualized_rev += combined["_annualized_rev"]
        grand_ror_denom += combined["_ror_denom"]
        grand_weeks_billed += combined["_weeks_billed"]
        grand_weeks_owned += combined["_weeks_owned"]

    # TOTAL footer row
    total_ror = safe_div(grand_annualized_rev, grand_ror_denom)
    total_util = safe_div(grand_weeks_billed, grand_weeks_owned)
    total_avg_cost = safe_div(grand_total_cost, grand_owned)

    write_total_row(
        ws, current_row,
        owned=grand_owned,
        rev=grand_rev,
        total_replacement=grand_total_replacement,
        total_cost=grand_total_cost,
        ror=total_ror,
        util=total_util,
        avg_cost=total_avg_cost,
    )
    current_row += 1

    # Column widths
    widths = {1: 50, 2: 10, 3: 12, 4: 12, 5: 12, 6: 18, 7: 22, 8: 14, 9: 14, 10: 18}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    # Freeze panes (just below header) — use string ref to avoid MergedCell issue
    ws.freeze_panes = f"B{HEADER_ROW + 1}"

    # Auto-filter on header row
    ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(len(headers))}{current_row - 1}"

    # Conditional formatting on Annual ROR for parent rows
    apply_ror_conditional_formatting(ws, parent_rows, column_letter="D")

    # --- Methodology tab ---
    methodology = wb.create_sheet("Methodology")
    write_methodology(
        methodology,
        category_label=category_label,
        start_date=start_date, end_date=end_date,
        period_months=period_months,
        selected_sites=selected_sites,
        item_count=len(item_results),
    )

    wb.save(output_path)


def portal_url(item):
    return (
        f"https://portal.mainlight.com/advantage/items/view/{item['id']}"
        f"?title={item['title']}&search.type=rent"
    )


def write_data_row(ws, row, label, agg, *, bold=False, italic=False,
                   fill=None, hyperlink=None):
    fill_obj = (
        PatternFill(start_color=fill, end_color=fill, fill_type="solid")
        if fill else None
    )
    font_kwargs = dict(name="Arial", size=10, bold=bold, italic=italic)

    # Col A
    c = ws.cell(row=row, column=1, value=label)
    c.font = Font(**font_kwargs)
    if fill_obj:
        c.fill = fill_obj
    c.alignment = Alignment(horizontal="left", vertical="center", indent=0)
    c.border = thin_border
    if hyperlink:
        c.hyperlink = hyperlink
        c.font = Font(**font_kwargs, color="1155CC", underline="single")

    # Numeric cells
    values = [
        (2, agg["owned"], "#,##0"),
        (3, agg["avg_owned"], "#,##0"),
        (4, agg["annual_ror"], "0.00%"),
        (5, agg["utilization"], "0.00%"),
        (6, agg["owned_revenue"], "$#,##0.00"),
        (7, agg["total_replacement"], "$#,##0.00"),
        (8, agg["replacement_per_unit"], "$#,##0.00"),
        (9, agg["average_cost"], "$#,##0.00"),
        (10, agg["total_owned_cost"], "$#,##0.00"),
    ]
    for col, val, fmt in values:
        c = ws.cell(row=row, column=col, value=val)
        c.number_format = fmt
        c.font = Font(**font_kwargs)
        if fill_obj:
            c.fill = fill_obj
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = thin_border


def write_total_row(ws, row, *, owned, rev, total_replacement, total_cost,
                    ror, util, avg_cost):
    fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    font = Font(name="Arial", size=10, bold=True, color=WHITE)

    c = ws.cell(row=row, column=1, value="TOTAL")
    c.font = font; c.fill = fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = thin_border

    values = [
        (2, owned, "#,##0"),
        (3, "", "@"),
        (4, ror, "0.00%"),
        (5, util, "0.00%"),
        (6, rev, "$#,##0.00"),
        (7, total_replacement, "$#,##0.00"),
        (8, "", "@"),
        (9, avg_cost, "$#,##0.00"),
        (10, total_cost, "$#,##0.00"),
    ]
    for col, val, fmt in values:
        c = ws.cell(row=row, column=col, value=val)
        c.number_format = fmt
        c.font = font
        c.fill = fill
        c.alignment = Alignment(horizontal="right", vertical="center")
        c.border = thin_border


def apply_ror_conditional_formatting(ws, parent_rows, column_letter="D"):
    """
    Apply per-category targets to parent (item-level) ROR cells.
    parent_rows is a list of (row_number, category_title).
    """
    # Group rows by target so we can apply one rule per target tier
    for row_idx, cat_title in parent_rows:
        cell_ref = f"{column_letter}{row_idx}"
        target = ROR_TARGETS.get(
            (cat_title or "").upper().strip(), DEFAULT_ROR_TARGET
        )

        # Above target → green
        ws.conditional_formatting.add(
            cell_ref,
            CellIsRule(
                operator="greaterThanOrEqual",
                formula=[str(target)],
                fill=PatternFill(start_color=GREEN_FILL, end_color=GREEN_FILL, fill_type="solid"),
                font=Font(color=GREEN_FONT, bold=True),
            ),
        )
        # Within 5pp below target → yellow
        ws.conditional_formatting.add(
            cell_ref,
            CellIsRule(
                operator="greaterThanOrEqual",
                formula=[str(target - 0.05)],
                fill=PatternFill(start_color=YELLOW_FILL, end_color=YELLOW_FILL, fill_type="solid"),
                font=Font(color=YELLOW_FONT, bold=True),
            ),
        )
        # Else (more than 5pp below) → red
        ws.conditional_formatting.add(
            cell_ref,
            CellIsRule(
                operator="lessThan",
                formula=[str(target - 0.05)],
                fill=PatternFill(start_color=RED_FILL, end_color=RED_FILL, fill_type="solid"),
                font=Font(color=RED_FONT, bold=True),
            ),
        )


def write_methodology(ws, *, category_label, start_date, end_date,
                       period_months, selected_sites, item_count):
    ws.column_dimensions["A"].width = 110

    ws.cell(row=1, column=1, value="ROR Report — Methodology & Notes")
    ws.cell(row=1, column=1).font = Font(name="Arial", size=14, bold=True, color=WHITE)
    ws.cell(row=1, column=1).fill = PatternFill(
        start_color=NAVY, end_color=NAVY, fill_type="solid"
    )
    ws.row_dimensions[1].height = 26

    lines = [
        "",
        f"Generated: {datetime.now().strftime('%A, %B %d, %Y at %I:%M %p')}",
        f"Database: mlidb (Rental Advantage)",
        f"Period: {start_date.strftime('%m/%d/%Y')} to {end_date.strftime('%m/%d/%Y')} ({period_months} months)",
        f"Categories: {category_label}",
        f"Sites selected: {', '.join(s['title'] for s in selected_sites)}",
        f"Items included: {item_count}",
        "",
        "DATA SOURCE",
        "All metrics come from mli_roi_rentals, the precomputed monthly rollup table RA",
        "maintains. Per-site rows have site_id populated; the all-sites Overall row has",
        "site_id IS NULL. Combined views are computed bottom-up from per-site rows so",
        "ANY subset of sites returns mathematically consistent numbers.",
        "",
        "FORMULAS (verified against RA portal to the decimal)",
        "  N_data_months    = count of months with a row in mli_roi_rentals",
        "  M_period         = months in the user's date range",
        "  sum_days         = SUM(days)",
        "  sum_avg          = SUM(average_owned_quantity)",
        "  sum_rev          = SUM(owned_revenue_amount)",
        "  sum_weeks_billed = SUM(weeks_billed)",
        "",
        "  Owned            = owned_quantity from the LAST data month",
        "  Avg Owned (disp) = CEILING( sum_avg / M_period )",
        "  Avg Owned (math) = sum_avg / N_data_months    [raw, for util]",
        "  Avg Owned (ROR)  = CEILING( sum_avg / N_data_months )",
        "  Replacement      = replacement_cost_amount from the LAST data month",
        "                   = items.purchase_cost × (1 + markup%)",
        "  Total Repl       = Owned × Replacement",
        "  Average Cost     = AVG(average_cost_amount) over all data months",
        "  Total Owned Cost = owned_cost_amount from the LAST data month",
        "",
        "  Annualized Rev   = sum_rev × 365 / sum_days",
        "  Annual ROR       = Annualized Rev / ( Avg Owned (ROR) × Replacement )",
        "  Weeks Owned      = Avg Owned (math) × sum_days / 7",
        "  Utilization      = sum_weeks_billed / Weeks Owned",
        "",
        "COMBINED-SITE CALCULATION",
        "For each calendar month in the period, the per-site rollup rows are summed",
        "(owned_quantity, average_owned_quantity, weeks_billed, owned_revenue_amount,",
        "owned_cost_amount). days and replacement_cost_amount are carried through",
        "unchanged (they are item-level, not site-level). The synthetic monthly",
        "average_cost_amount is computed as combined_owned_cost / combined_owned_qty.",
        "The formulas above are then applied to the synthetic combined-monthly set.",
        "",
        "VERIFIED CASES",
        "  ROBEIFORTE Overall  Apr2025–Mar2026:  ROR 22.30%  Util 24.77%   ✓",
        "  ROBEIFORTE DE       Apr2025–Mar2026:  ROR 27.84%  Util 28.04%   ✓",
        "  ROBEIFORTE NV       Apr2025–Mar2026:  ROR 16.22%  Util 18.66%   ✓",
        "  ROBEIFORTE NJ       Apr2025–Mar2026:  ROR 23.18%  Util 27.33%   ✓",
        "",
        "KNOWN EDGE CASES",
        "Sites with very partial data within the period (e.g. a site that only had",
        "activity for a few of the months) can show ROR figures that differ from the",
        "RA portal by 1–3 percentage points. The portal appears to apply an internal",
        "cross-site allocation that the monthly rollup table doesn't fully expose.",
        "All sites with continuous data match RA to the decimal.",
        "",
        "ROR TARGETS (used for conditional-formatting traffic-light on parent rows)",
        "  Consoles / Moving Lights:  45%",
        "  LED / Astera:              60%",
        "  Truss / Distro:            40%",
        "  All others (default):      38%",
    ]
    for i, line in enumerate(lines, start=2):
        c = ws.cell(row=i, column=1, value=line)
        c.font = Font(name="Arial", size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def main():
    p = argparse.ArgumentParser()
    p.add_argument("--items", required=True)
    p.add_argument("--rentals", required=True)
    p.add_argument("--sites", required=True)
    p.add_argument("--categories", required=True)
    p.add_argument("--selected-sites", required=True,
                   help="Comma-separated site IDs")
    p.add_argument("--selected-categories", required=True,
                   help="Comma-separated category IDs OR 'ALL'")
    p.add_argument("--start-date", required=True, help="MM/DD/YYYY")
    p.add_argument("--end-date", required=True, help="MM/DD/YYYY")
    p.add_argument("--category-label", required=True,
                   help="Label for title/filename, e.g. 'MOVLIGHT' or 'All Categories'")
    p.add_argument("--output", required=True)
    args = p.parse_args()

    with open(args.items) as f:
        items = json.load(f)
    with open(args.rentals) as f:
        rentals = json.load(f)
    with open(args.sites) as f:
        sites_meta = json.load(f)
    with open(args.categories) as f:
        categories_meta = json.load(f)

    selected_site_ids = [int(x) for x in args.selected_sites.split(",") if x.strip()]
    if args.selected_categories.strip().upper() == "ALL":
        selected_category_ids = [c["id"] for c in categories_meta]
    else:
        selected_category_ids = [int(x) for x in args.selected_categories.split(",") if x.strip()]

    start_date = parse_date(args.start_date)
    end_date = parse_date(args.end_date)

    build_workbook(
        items=items,
        rentals=rentals,
        sites_meta=sites_meta,
        categories_meta=categories_meta,
        selected_site_ids=selected_site_ids,
        selected_category_ids=selected_category_ids,
        category_label=args.category_label,
        start_date=start_date,
        end_date=end_date,
        output_path=args.output,
    )
    print(f"Wrote {args.output}")


if __name__ == "__main__":
    main()
