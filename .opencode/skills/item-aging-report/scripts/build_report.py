#!/usr/bin/env python3
"""
Item Aging Report Builder
Generates a formatted Excel workbook for a single ItemCode, broken out into
rows for Overall, Delaware, Nevada, and New Jersey. Each row has its own
aging buckets, book values, ROR, utilization, and inventory counts.
"""

import argparse
import json
import math as _math
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter

# ── Parse arguments ──────────────────────────────────────────────────────────
parser = argparse.ArgumentParser(description="Build single-item aging report")
parser.add_argument("--barcodes", required=True, help="Path to barcodes JSON")
parser.add_argument("--item", required=True, help="Path to item JSON (single item dict)")
parser.add_argument("--po-data", required=True, help="Path to PO data JSON")
parser.add_argument("--ror-data", required=True, help="Path to ROR/utilization JSON (all sites + overall)")
parser.add_argument("--sites", required=True, help="Path to active sites JSON [{id, title}]")
parser.add_argument("--output", required=True, help="Output xlsx path")
parser.add_argument("--title", required=True, help="ItemCode title for report header")
args = parser.parse_args()

# ── Load data ────────────────────────────────────────────────────────────────
with open(args.barcodes) as f:
    barcodes = json.load(f)
with open(args.item) as f:
    item = json.load(f)
with open(args.po_data) as f:
    po_data_raw = json.load(f)
with open(args.ror_data) as f:
    ror_data_raw = json.load(f)

iid = item["id"]

# PO quantity for this item
po_qty = 0
for po in po_data_raw:
    if po["item_id"] == iid:
        po_qty = int(po.get("qty_on_po") or 0)
        break

# ── Load active sites and build dynamic site mapping ────────────────────────
with open(args.sites) as f:
    sites_raw = json.load(f)

# Display name mapping for known site codes; new sites use DB title as-is
DISPLAY_NAMES = {
    "DE": "Delaware",
    "NV": "Nevada",
    "NJ": "New Jersey",
    "FL": "Florida",
    "TN": "Tennessee",
    "MC": "MC",
}

# Build ordered list of (display_name, db_title, site_id)
SITE_LIST = []
for s in sites_raw:
    db_title = s["title"]
    display = DISPLAY_NAMES.get(db_title, db_title)
    SITE_LIST.append((display, db_title, s["id"]))

# SITE_ORDER for rows: Overall first, then each site
SITE_ORDER = ["Overall"] + [display for display, _, _ in SITE_LIST]

# Map site_id → display name (for ROR data)
ROR_SITE_MAP = {None: "Overall"}
for display, _, sid in SITE_LIST:
    ROR_SITE_MAP[sid] = display

# Reverse lookup: barcode site value (lowercase) → display name
SITE_MAP = {}
for display, db_title, _ in SITE_LIST:
    SITE_MAP[db_title.lower()] = display
    SITE_MAP[display.lower()] = display

def normalize_site(site_name):
    if not site_name:
        return "Unknown"
    name_lower = site_name.strip().lower()
    if name_lower in SITE_MAP:
        return SITE_MAP[name_lower]
    return site_name

# ── Process ROR/Utilization per site ─────────────────────────────────────────
ror_by_site = {}
for rec in ror_data_raw:
    sid = rec.get("site_id")
    site_label = ROR_SITE_MAP.get(sid)
    if site_label is None:
        continue

    total_revenue = float(rec.get("total_owned_revenue") or 0)
    total_days = float(rec.get("total_days") or 0)
    total_weeks_billed = float(rec.get("total_weeks_billed") or 0)
    sum_avg_owned = float(rec.get("sum_avg_owned") or 0)
    num_months = int(rec.get("num_months") or 0)
    replacement = float(rec.get("replacement_cost") or 0)

    avg_owned = sum_avg_owned / num_months if num_months > 0 else 0
    ceiling_avg_owned = _math.ceil(avg_owned) if avg_owned > 0 else 0
    annual_revenue = (total_revenue / total_days * 365) if total_days > 0 else 0
    total_avg_replacement = ceiling_avg_owned * replacement
    annual_ror = annual_revenue / total_avg_replacement if total_avg_replacement > 0 else 0
    weeks_owned = (avg_owned * total_days) / 7 if total_days > 0 else 0
    utilization = total_weeks_billed / weeks_owned if weeks_owned > 0 else 0

    ror_by_site[site_label] = {
        "annual_ror": annual_ror,
        "utilization": utilization,
        "avg_owned": round(avg_owned, 2),
    }

# ── Determine aging buckets ──────────────────────────────────────────────────
max_age = max((int(bc.get("age_months") or 0) for bc in barcodes), default=0)

buckets = []
for start in range(0, 36, 6):
    buckets.append((f"{start}+ Months Old", start, start + 5))
for year in range(3, 7):
    start = year * 12
    buckets.append((f"{year}+ Years Old", start, start + 11))
buckets.append(("7+ Years", 84, 999999))

# ── Aggregate barcodes per site ──────────────────────────────────────────────
class SiteAgg:
    def __init__(self):
        self.total = 0
        self.bucket_counts = {}
        self.bv_under_2yr = []
        self.bv_over_2yr = []
        self.last_received = None

site_aggs = {label: SiteAgg() for label in SITE_ORDER}

for bc in barcodes:
    age = int(bc.get("age_months") or 0)
    bv = float(bc.get("book_value") or 0)
    site = normalize_site(bc.get("site"))

    # Always add to Overall
    for target in ["Overall"]:
        a = site_aggs[target]
        a.total += 1
        for label, bmin, bmax in buckets:
            if bmin <= age <= bmax:
                a.bucket_counts[label] = a.bucket_counts.get(label, 0) + 1
                break
        else:
            if buckets:
                a.bucket_counts[buckets[-1][0]] = a.bucket_counts.get(buckets[-1][0], 0) + 1
        if age < 24:
            a.bv_under_2yr.append(bv)
        else:
            a.bv_over_2yr.append(bv)
        bc_date_str = bc.get("barcode_created")
        if bc_date_str:
            try:
                from datetime import date as _date
                bc_date = datetime.strptime(str(bc_date_str)[:10], "%Y-%m-%d").date()
                if a.last_received is None or bc_date > a.last_received:
                    a.last_received = bc_date
            except (ValueError, TypeError):
                pass

    # Add to specific site
    if site in site_aggs:
        a = site_aggs[site]
        a.total += 1
        for label, bmin, bmax in buckets:
            if bmin <= age <= bmax:
                a.bucket_counts[label] = a.bucket_counts.get(label, 0) + 1
                break
        else:
            if buckets:
                a.bucket_counts[buckets[-1][0]] = a.bucket_counts.get(buckets[-1][0], 0) + 1
        if age < 24:
            a.bv_under_2yr.append(bv)
        else:
            a.bv_over_2yr.append(bv)
        bc_date_str = bc.get("barcode_created")
        if bc_date_str:
            try:
                bc_date = datetime.strptime(str(bc_date_str)[:10], "%Y-%m-%d").date()
                if a.last_received is None or bc_date > a.last_received:
                    a.last_received = bc_date
            except (ValueError, TypeError):
                pass


# ── Colors & styles ──────────────────────────────────────────────────────────
NAV = "1F3864"
TEAL = "1F6B75"
WHT = "FFFFFF"
LT_BLUE = "DCE6F1"
SUMM_BG = "EAECF0"

def fill_color(hex_color):
    return PatternFill("solid", fgColor=hex_color)

thin = Side(style='thin', color='CCCCCC')
med = Side(style='medium', color='AAAAAA')
bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
summbdr = Border(left=med, right=med, top=med, bottom=med)
unlocked = Protection(locked=False)
locked = Protection(locked=True)
center_align = Alignment(horizontal='center', vertical='center', wrap_text=False)
left_align = Alignment(horizontal='left', vertical='center', wrap_text=False)
header_font = Font(name="Arial", bold=True, color=WHT, size=10)
data_font = Font(name="Arial", size=10)
link_font = Font(name="Arial", size=10, color="1155CC", underline="single")
title_font = Font(name="Arial", bold=True, size=13, color=WHT)
totals_font = Font(name="Arial", bold=True, size=10, color=NAV)

# ── Column definitions ───────────────────────────────────────────────────────
# No ITEMCODE or Description columns — replaced with "Site" label
# No Delaware/Nevada/NJ count columns — the rows ARE the sites
FIXED_COLS = [
    ("Site",                "site_label",     14),
    ("ROR (12mo)",          "ror",            11),
    ("Util (12mo)",         "utilization",    11),
    ("Avg Owned Qty",       "avg_owned",      14),
    ("Current Owned Qty",   "current_owned",  16),
    ("Purchase Cost",       "purchase_cost",  14),
    ("Replacement Cost",    "replacement_cost", 16),
    ("Last Purchase Date",  "last_received",  16),
    ("Currently On PO",     "on_po",          14),
    ("Avg BV (Under 2yrs)", "avg_bv_under",   18),
    ("Qty Under 2yrs",      "qty_under",      14),
    ("Avg BV (Over 2yrs)",  "avg_bv_over",    18),
    ("Qty Over 2yrs",       "qty_over",       14),
    ("Total Inventory",     "total",          14),
]

BUCKET_COL_WIDTH = 14
DIVIDER_KEY = "__divider__"

aging_cols = []
for i, b in enumerate(buckets):
    if b[0] == "24+ Months Old" and aging_cols:
        aging_cols.append(("", DIVIDER_KEY, 2))
    aging_cols.append((b[0], f"bucket_{i}", BUCKET_COL_WIDTH))

all_cols = FIXED_COLS + aging_cols
NCOLS = len(all_cols)

# ── Create workbook ──────────────────────────────────────────────────────────
wb = Workbook()
ws = wb.active
ws.title = args.title[:31]

now = datetime.now()

# Row 1: Title — show ItemCode + Description
item_title = item.get("title", args.title)
item_desc = item.get("description", "")
HDR_ROW = 3
DATA_ROW = 4

ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NCOLS)
tc = ws.cell(row=1, column=1,
    value=f"{item_title}  —  {item_desc}  |  Item Aging Report  |  {now.strftime('%-m/%-d/%Y %-I:%M %p')}")
tc.hyperlink = f"https://portal.mainlight.com/advantage/items/view/{iid}?title={item_title}&search.type=rent"
tc.font = Font(name="Arial", bold=True, size=13, color=WHT, underline="single")
tc.fill = fill_color(NAV)
tc.alignment = Alignment(horizontal='left', vertical='center')
ws.row_dimensions[1].height = 24

# Row 2: Summary stats
overall = site_aggs["Overall"]
total_units = overall.total

# Compute replacement cost for summary
pc = float(item.get("purchase_cost") or 0)
item_markup = item.get("replacement_markup_percent")
cat_markup = item.get("category_markup_percent")
markup = float(item_markup) if item_markup is not None else (float(cat_markup) if cat_markup is not None else 0)
replacement_cost = round(pc * (1 + markup / 100), 2) if markup > 0 else pc

def stat_block(ws, row, col_s, col_e, label, value, val_color="1F3864"):
    ws.merge_cells(start_row=row, start_column=col_s, end_row=row, end_column=col_e)
    c = ws.cell(row=row, column=col_s)
    c.value = f"{label}:  {value}"
    c.font = Font(name="Arial", bold=True, size=10, color=val_color)
    c.fill = fill_color(SUMM_BG)
    c.alignment = center_align
    c.border = summbdr
    ws.row_dimensions[row].height = 18

block_width = max(3, NCOLS // 4)
stat_block(ws, 2, 1, block_width, "Total Units", total_units)
stat_block(ws, 2, block_width + 1, block_width * 2, "On PO", po_qty)
stat_block(ws, 2, block_width * 2 + 1, block_width * 3, "Purchase Cost", f"${pc:,.2f}")
stat_block(ws, 2, block_width * 3 + 1, NCOLS, "Replacement Cost", f"${replacement_cost:,.2f}")

# Row 3: Column headers
for ci, (hdr, key, width) in enumerate(all_cols, start=1):
    c = ws.cell(row=HDR_ROW, column=ci)
    ws.column_dimensions[get_column_letter(ci)].width = width
    if key == DIVIDER_KEY:
        c.value = None
        c.fill = fill_color("000000")
        c.border = Border()
        c.protection = locked
        continue
    c.value = hdr
    c.font = header_font
    is_bucket = key.startswith("bucket_")
    c.fill = fill_color(TEAL if is_bucket else NAV)
    c.alignment = center_align
    c.border = bdr
    c.protection = unlocked
ws.row_dimensions[HDR_ROW].height = 18

# ── Data rows: one per site ──────────────────────────────────────────────────
for ri_offset, site_label in enumerate(SITE_ORDER):
    ri = DATA_ROW + ri_offset
    a = site_aggs[site_label]
    ror_rec = ror_by_site.get(site_label)
    row_bg = LT_BLUE if ri % 2 == 0 else WHT

    for ci, (hdr, key, _) in enumerate(all_cols, start=1):
        c = ws.cell(row=ri, column=ci)
        is_bucket_col = key.startswith("bucket_")

        if is_bucket_col:
            c.fill = fill_color("D9EEF1" if ri % 2 == 0 else "EBF7F9")
        else:
            c.fill = fill_color(row_bg)

        c.border = bdr
        c.font = data_font

        if key == DIVIDER_KEY:
            c.value = None
            c.fill = fill_color("000000")
            c.border = Border()
            c.protection = locked
            continue

        c.protection = unlocked

        if key == "site_label":
            c.value = site_label
            if site_label == "Overall":
                c.font = Font(name="Arial", bold=True, size=10)
            c.alignment = left_align

        elif key == "ror":
            c.value = ror_rec["annual_ror"] if ror_rec else 0
            c.number_format = '0.0%'
            c.alignment = center_align

        elif key == "utilization":
            c.value = ror_rec["utilization"] if ror_rec else 0
            c.number_format = '0.0%'
            c.alignment = center_align

        elif key == "avg_owned":
            c.value = ror_rec["avg_owned"] if ror_rec else 0
            c.number_format = '0.00'
            c.alignment = center_align

        elif key == "current_owned":
            c.value = a.total
            c.alignment = center_align

        elif key == "purchase_cost":
            c.value = pc
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "replacement_cost":
            c.value = replacement_cost
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "last_received":
            if a.last_received:
                c.value = a.last_received
                c.number_format = 'm/d/yyyy'
            else:
                c.value = ""
            c.alignment = center_align

        elif key == "on_po":
            # PO data is only at the overall level
            if site_label == "Overall":
                c.value = po_qty if po_qty > 0 else ""
            else:
                c.value = ""
            c.alignment = center_align

        elif key == "avg_bv_under":
            if a.bv_under_2yr:
                c.value = round(sum(a.bv_under_2yr) / len(a.bv_under_2yr), 2)
            else:
                c.value = 0
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "qty_under":
            c.value = len(a.bv_under_2yr)
            c.alignment = center_align

        elif key == "avg_bv_over":
            if a.bv_over_2yr:
                c.value = round(sum(a.bv_over_2yr) / len(a.bv_over_2yr), 2)
            else:
                c.value = 0
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "qty_over":
            c.value = len(a.bv_over_2yr)
            c.alignment = center_align

        elif key == "total":
            c.value = a.total
            c.alignment = center_align

        elif key.startswith("bucket_"):
            bucket_idx = int(key.split("_")[1])
            bucket_label = buckets[bucket_idx][0]
            count = a.bucket_counts.get(bucket_label, 0)
            c.value = count if count > 0 else ""
            c.alignment = center_align

# ── Freeze panes & auto-filter ───────────────────────────────────────────────
last_data_row = DATA_ROW + len(SITE_ORDER) - 1
ws.freeze_panes = f"B{DATA_ROW}"
ws.auto_filter.ref = f"A{HDR_ROW}:{get_column_letter(NCOLS)}{last_data_row}"

# ── Sheet protection (lock divider column only) ─────────────────────────────
ws.protection.sheet = True
# no password — protection just prevents accidental edits
ws.protection.formatCells = False
ws.protection.formatColumns = False
ws.protection.formatRows = False
ws.protection.sort = False
ws.protection.autoFilter = False

# ── Save ─────────────────────────────────────────────────────────────────────
wb.save(args.output)
print(f"Saved: {args.output}")
print(f"  Item: {item_title} — {item_desc}")
print(f"  Total units: {total_units}")
print(f"  Aging buckets: {len(buckets)}")
print(f"  Columns: {NCOLS}")
