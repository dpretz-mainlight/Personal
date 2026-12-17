#!/usr/bin/env python3
"""
Category Aging Report Builder
Generates a formatted Excel workbook with one row per ItemCode showing
inventory aging in bucketed columns, site breakdowns, book values, and PO data.
"""

import argparse
import json
import re
from datetime import datetime, date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter

# ── Parse arguments ──────────────────────────────────────────────────────────
parser = argparse.ArgumentParser(description="Build category aging report")
parser.add_argument("--barcodes", required=True, help="Path to barcodes JSON")
parser.add_argument("--items", required=True, help="Path to items JSON")
parser.add_argument("--po-data", required=True, help="Path to PO data JSON")
parser.add_argument("--ror-data", required=True, help="Path to ROR/utilization JSON")
parser.add_argument("--sites", required=True, help="Path to active sites JSON [{id, title}]")
parser.add_argument("--output", required=True, help="Output xlsx path")
parser.add_argument("--title", required=True, help="Report title (category or search)")
parser.add_argument("--item-tabs", action="store_true", default=True, help="Generate per-item site-breakdown tabs (default: always on)")
parser.add_argument("--no-item-tabs", action="store_true", help="Disable per-item site-breakdown tabs")
parser.add_argument("--item-ror-data", help="Path to per-site ROR JSON (required for item tabs)")
args = parser.parse_args()
# --no-item-tabs overrides the default-on --item-tabs
if args.no_item_tabs:
    args.item_tabs = False

# ── Load data ────────────────────────────────────────────────────────────────
with open(args.barcodes) as f:
    barcodes = json.load(f)
with open(args.items) as f:
    items_list = json.load(f)
with open(args.po_data) as f:
    po_data_raw = json.load(f)

# Build lookup dicts
items_by_id = {}
for item in items_list:
    iid = item["id"]
    items_by_id[iid] = item

po_by_item = {}
for po in po_data_raw:
    iid = po["item_id"]
    po_by_item[iid] = int(po.get("qty_on_po") or 0)

# Load ROR/utilization data (from mli_roi_rentals, aggregated by item)
# Each record has: item_id, total_owned_revenue, total_days, total_weeks_billed,
#                   sum_avg_owned, num_months, avg_replacement_cost
with open(args.ror_data) as f:
    ror_data_raw = json.load(f)

import math as _math

ror_by_item = {}
for rec in ror_data_raw:
    iid = rec["item_id"]
    total_revenue = float(rec.get("total_owned_revenue") or 0)
    total_days = float(rec.get("total_days") or 0)
    total_weeks_billed = float(rec.get("total_weeks_billed") or 0)
    sum_avg_owned = float(rec.get("sum_avg_owned") or 0)
    num_months = int(rec.get("num_months") or 0)
    replacement = float(rec.get("replacement_cost") or 0)

    avg_owned = sum_avg_owned / num_months if num_months > 0 else 0
    ceiling_avg_owned = _math.ceil(avg_owned) if avg_owned > 0 else 0

    # Annual Revenue = (Owned Revenue / Total Days) * 365
    annual_revenue = (total_revenue / total_days * 365) if total_days > 0 else 0

    # Annual ROR = Annual Revenue / (CEILING(Avg Owned) * Replacement)
    total_avg_replacement = ceiling_avg_owned * replacement
    annual_ror = annual_revenue / total_avg_replacement if total_avg_replacement > 0 else 0

    # Utilization = Weeks Billed / Weeks Owned
    weeks_owned = (avg_owned * total_days) / 7 if total_days > 0 else 0
    utilization = total_weeks_billed / weeks_owned if weeks_owned > 0 else 0

    ror_by_item[iid] = {
        "annual_ror": annual_ror,
        "utilization": utilization,
        "avg_owned": round(avg_owned, 2),
    }

# ── Determine aging buckets dynamically ──────────────────────────────────────
# 180-day (6-month) increments for first 3 years (0-36 months)
# 360-day (12-month) increments beyond that
max_age = 0
for bc in barcodes:
    age = int(bc.get("age_months") or 0)
    if age > max_age:
        max_age = age

# Build bucket definitions: (label, min_months, max_months)
buckets = []
# First 3 years: 6-month increments
for start in range(0, 36, 6):
    label = f"{start}+ Months Old"
    buckets.append((label, start, start + 5))

# 3–7 years: 12-month increments with "X+ Years Old" labels
for year in range(3, 7):
    start = year * 12
    buckets.append((f"{year}+ Years Old", start, start + 11))

# 7+ years: single catchall bucket (84 months and up)
buckets.append(("7+ Years", 84, 999999))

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

# Build ordered list of (display_name, db_title) for active sites
SITE_LIST = []  # [(display_name, db_title), ...]
for s in sites_raw:
    db_title = s["title"]
    display = DISPLAY_NAMES.get(db_title, db_title)
    SITE_LIST.append((display, db_title))

# Reverse lookup: barcode site value (lowercase) → display name
SITE_MAP = {}
for display, db_title in SITE_LIST:
    SITE_MAP[db_title.lower()] = display
    SITE_MAP[display.lower()] = display

def normalize_site(site_name):
    if not site_name:
        return "Unknown"
    name_lower = site_name.strip().lower()
    if name_lower in SITE_MAP:
        return SITE_MAP[name_lower]
    return site_name

class ItemAgg:
    def __init__(self):
        self.total = 0
        self.sites = {display: 0 for display, _ in SITE_LIST}
        self.bucket_counts = {}
        self.bv_under_2yr = []  # list of book values for barcodes < 24 months
        self.bv_over_2yr = []   # list of book values for barcodes >= 24 months
        self.last_received = None  # max barcode created date

agg = {}
for bc in barcodes:
    iid = bc["item_id"]
    if iid not in agg:
        agg[iid] = ItemAgg()
    a = agg[iid]
    a.total += 1

    site = normalize_site(bc.get("site"))
    if site in a.sites:
        a.sites[site] += 1

    age = int(bc.get("age_months") or 0)
    bv = float(bc.get("book_value") or 0)

    # Bucket assignment
    for label, bmin, bmax in buckets:
        if bmin <= age <= bmax:
            a.bucket_counts[label] = a.bucket_counts.get(label, 0) + 1
            break
    else:
        # Falls beyond all defined buckets — add to last bucket
        if buckets:
            last_label = buckets[-1][0]
            a.bucket_counts[last_label] = a.bucket_counts.get(last_label, 0) + 1

    # BV grouping by age
    if age < 24:
        a.bv_under_2yr.append(bv)
    else:
        a.bv_over_2yr.append(bv)

    # Last received date
    bc_date_str = bc.get("barcode_created")
    if bc_date_str:
        try:
            bc_date = datetime.strptime(str(bc_date_str)[:10], "%Y-%m-%d").date()
            if a.last_received is None or bc_date > a.last_received:
                a.last_received = bc_date
        except (ValueError, TypeError):
            pass


# ── Sorting logic: natural sort by description with numeric length awareness ─
def sort_key_desc(item):
    desc = (item.get("description") or "").strip()

    # Strategy: find all numeric values with length indicators (feet/ft) in the
    # description, and use that as the sort key within groups that share the same
    # base description. This handles patterns like:
    #   "Tyler Truss 12" 10' Black" → base="tyler truss 12" ... black", length=10
    #   "Tyler Truss 12" 2' Silver" → base="tyler truss 12" ... silver", length=2
    #   "Robe iForte 20ft"          → base="robe iforte", length=20

    # Find all length-like patterns: number followed by ' or ft (feet indicator)
    feet_matches = re.findall(r'(\d+(?:\.\d+)?)\s*(?:\'|ft)(?:\s|$)', desc, re.IGNORECASE)

    if feet_matches:
        # Use the feet value as sort number; remove it from description to form base
        # Use the LAST feet match (typically the length, not profile size)
        length_val = float(feet_matches[-1])
        # Build base by replacing the length portion with a placeholder for grouping
        base = re.sub(r'\d+(?:\.\d+)?\s*(?:\'|ft)(?=\s|$)', '___LEN___', desc, flags=re.IGNORECASE)
        base = base.strip().lower()
    else:
        # Fallback: look for any trailing number (handles "U-Torm 50", "U-Torm 100")
        match = re.match(r'^(.*?)\s*(\d+(?:\.\d+)?)\s*$', desc)
        if match:
            base = match.group(1).strip().lower()
            length_val = float(match.group(2))
        else:
            base = desc.lower()
            length_val = 0

    return (base, length_val, desc.lower())


# Build sorted item list — only items that have barcodes OR are in the items list
sorted_all = sorted(items_list, key=sort_key_desc)

# Separate SUB items (titles starting with "SUB") from main items
sorted_items = [i for i in sorted_all if not (i.get("title") or "").upper().startswith("SUB")]
sub_items = [i for i in sorted_all if (i.get("title") or "").upper().startswith("SUB")]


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

# ── Build column definitions ─────────────────────────────────────────────────
# Fixed columns A-L, then dynamic aging bucket columns
# Dynamically size ITEMCODE column: measure longest title + padding
max_code_len = max((len(item.get("title") or "") for item in items_list), default=10)
itemcode_width = max(12, min(max_code_len + 4, 40))  # min 12, max 40, +4 for padding

FIXED_COLS = [
    ("ITEMCODE",            "item_code",      itemcode_width),
    ("Description",         "description",    36),
    ("ROR (12mo)",          "ror",            11),
    ("Util (12mo)",         "utilization",    11),
    ("Avg Owned Qty",       "avg_owned",      14),
    ("Current Owned Qty",   "current_owned",  16),
    ("Purchase Cost",       "purchase_cost",  14),
    ("Replacement Cost",    "replacement_cost", 16),
    ("Last Purchase Date",  "last_received",  16),
    ("Currently On PO",     "on_po",          14),
    ("Qty Under 2yrs",      "qty_under",      14),
    ("Avg BV (Under 2yrs)", "avg_bv_under",   18),
    ("Qty Over 2yrs",       "qty_over",       14),
    ("Avg BV (Over 2yrs)",  "avg_bv_over",    18),
    ("Total Inventory",     "total",          14),
]

# Dynamically add site columns from the active sites list
SITE_DISPLAY_NAMES = [display for display, _ in SITE_LIST]
for display in SITE_DISPLAY_NAMES:
    col_width = max(10, len(display) + 2)
    FIXED_COLS.append((display, f"site_{display}", col_width))

BUCKET_COL_WIDTH = 14
DIVIDER_KEY = "__divider__"

# Build aging columns with a black divider before the 24+ Months Old column
aging_cols = []
for i, b in enumerate(buckets):
    # Insert divider before the "24+ Months Old" bucket (the 2-year mark)
    if b[0] == "24+ Months Old" and aging_cols:
        aging_cols.append(("", DIVIDER_KEY, 2))  # thin black divider column
    aging_cols.append((b[0], f"bucket_{i}", BUCKET_COL_WIDTH))

all_cols = FIXED_COLS + aging_cols
NCOLS = len(all_cols)

# ── Create workbook ──────────────────────────────────────────────────────────
wb = Workbook()
ws = wb.active
ws.title = args.title[:31]  # Excel sheet name max 31 chars

now = datetime.now()

# Row 1: Title
HDR_ROW = 3
DATA_ROW = 4

ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NCOLS)
tc = ws.cell(row=1, column=1,
    value=f"{args.title}  —  Category Aging Report  |  {now.strftime('%-m/%-d/%Y %-I:%M %p')}")
tc.font = title_font
tc.fill = fill_color(NAV)
tc.alignment = Alignment(horizontal='left', vertical='center')
ws.row_dimensions[1].height = 24

# Row 2: Summary stats
total_items = len(sorted_items)
total_units = sum(agg[item["id"]].total for item in sorted_items if item["id"] in agg)
total_on_po = sum(po_by_item.get(item["id"], 0) for item in sorted_items)

def stat_block(ws, row, col_s, col_e, label, value, val_color="1F3864"):
    ws.merge_cells(start_row=row, start_column=col_s, end_row=row, end_column=col_e)
    c = ws.cell(row=row, column=col_s)
    c.value = f"{label}:  {value}"
    c.font = Font(name="Arial", bold=True, size=10, color=val_color)
    c.fill = fill_color(SUMM_BG)
    c.alignment = center_align
    c.border = summbdr
    ws.row_dimensions[row].height = 18

block_width = max(3, NCOLS // 3)
stat_block(ws, 2, 1, block_width, "Item Codes", total_items)
stat_block(ws, 2, block_width + 1, block_width * 2, "Total Units", total_units)
stat_block(ws, 2, block_width * 2 + 1, NCOLS, "On PO", total_on_po)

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
    # Use teal for aging bucket headers to visually distinguish
    is_bucket = key.startswith("bucket_")
    c.fill = fill_color(TEAL if is_bucket else NAV)
    c.alignment = center_align
    c.border = bdr
    c.protection = unlocked
ws.row_dimensions[HDR_ROW].height = 18

# Data rows
for ri, item in enumerate(sorted_items, start=DATA_ROW):
    iid = item["id"]
    a = agg.get(iid)
    row_bg = LT_BLUE if ri % 2 == 0 else WHT

    for ci, (hdr, key, _) in enumerate(all_cols, start=1):
        c = ws.cell(row=ri, column=ci)
        is_bucket_col = key.startswith("bucket_")

        # Set fill
        if is_bucket_col:
            c.fill = fill_color("D9EEF1" if ri % 2 == 0 else "EBF7F9")
        else:
            c.fill = fill_color(row_bg)

        c.border = bdr
        c.font = data_font
        c.protection = unlocked

        if key == DIVIDER_KEY:
            c.value = None
            c.fill = fill_color("000000")
            c.border = Border()
            c.protection = locked
            continue

        if key == "item_code":
            val = item.get("title", "")
            c.value = val
            # Hyperlink
            item_id = item["id"]
            item_title = item.get("title", "")
            c.hyperlink = f"https://portal.mainlight.com/advantage/items/view/{item_id}?title={item_title}&search.type=rent"
            c.font = link_font
            c.alignment = left_align

        elif key == "ror":
            # Annual ROR from mli_roi_rentals precomputed data
            ror_rec = ror_by_item.get(iid)
            c.value = ror_rec["annual_ror"] if ror_rec else 0
            c.number_format = '0.0%'
            c.alignment = center_align

        elif key == "utilization":
            # Utilization from mli_roi_rentals precomputed data
            ror_rec = ror_by_item.get(iid)
            c.value = ror_rec["utilization"] if ror_rec else 0
            c.number_format = '0.0%'
            c.alignment = center_align

        elif key == "avg_owned":
            ror_rec = ror_by_item.get(iid)
            c.value = ror_rec["avg_owned"] if ror_rec else 0
            c.number_format = '0.00'
            c.alignment = center_align

        elif key == "current_owned":
            c.value = a.total if a else 0
            c.alignment = center_align

        elif key == "description":
            c.value = item.get("description", "")
            c.alignment = left_align

        elif key == "purchase_cost":
            c.value = float(item.get("purchase_cost") or 0)
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "replacement_cost":
            pc = float(item.get("purchase_cost") or 0)
            # Item-level markup takes priority; fall back to category markup
            item_markup = item.get("replacement_markup_percent")
            cat_markup = item.get("category_markup_percent")
            markup = float(item_markup) if item_markup is not None else (float(cat_markup) if cat_markup is not None else 0)
            c.value = round(pc * (1 + markup / 100), 2) if markup > 0 else pc
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "last_received":
            if a and a.last_received:
                c.value = a.last_received
                c.number_format = 'm/d/yyyy'
            else:
                c.value = ""
            c.alignment = center_align

        elif key == "on_po":
            qty = po_by_item.get(iid, 0)
            c.value = qty if qty > 0 else ""
            c.alignment = center_align

        elif key == "avg_bv_under":
            if a and a.bv_under_2yr:
                c.value = round(sum(a.bv_under_2yr) / len(a.bv_under_2yr), 2)
            else:
                c.value = 0
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "qty_under":
            c.value = len(a.bv_under_2yr) if a else 0
            c.alignment = center_align

        elif key == "avg_bv_over":
            if a and a.bv_over_2yr:
                c.value = round(sum(a.bv_over_2yr) / len(a.bv_over_2yr), 2)
            else:
                c.value = 0
            c.number_format = '$#,##0.00'
            c.alignment = center_align

        elif key == "qty_over":
            c.value = len(a.bv_over_2yr) if a else 0
            c.alignment = center_align

        elif key == "total":
            c.value = a.total if a else 0
            c.alignment = center_align

        elif key.startswith("site_"):
            site_display = key[5:]  # strip "site_" prefix
            c.value = a.sites.get(site_display, 0) if a else 0
            c.alignment = center_align

        elif key.startswith("bucket_"):
            bucket_idx = int(key.split("_")[1])
            bucket_label = buckets[bucket_idx][0]
            count = a.bucket_counts.get(bucket_label, 0) if a else 0
            c.value = count if count > 0 else ""
            c.alignment = center_align

# ── Totals row ───────────────────────────────────────────────────────────────
totals_row = DATA_ROW + len(sorted_items)
for ci, (hdr, key, _) in enumerate(all_cols, start=1):
    c = ws.cell(row=totals_row, column=ci)

    if key == DIVIDER_KEY:
        c.fill = fill_color("000000")
        c.border = Border()
        c.protection = locked
        continue

    c.border = Border(left=thin, right=thin, top=Side(style='medium', color='333333'), bottom=thin)
    c.font = totals_font
    c.alignment = center_align
    c.fill = fill_color(SUMM_BG)
    c.protection = unlocked

    col_letter = get_column_letter(ci)
    data_range = f"{col_letter}{DATA_ROW}:{col_letter}{totals_row - 1}"

    if key == "item_code":
        c.value = "TOTALS"
        c.alignment = left_align
    elif key in ("total", "qty_under", "qty_over", "current_owned") or key.startswith("bucket_") or key.startswith("site_"):
        c.value = f"=SUM({data_range})"
    elif key in ("avg_bv_under", "avg_bv_over"):
        c.value = f"=AVERAGE({data_range})"
        c.number_format = '$#,##0.00'
    elif key in ("ror", "utilization"):
        c.value = f"=AVERAGE({data_range})"
        c.number_format = '0.0%'
    elif key == "avg_owned":
        c.value = f"=SUM({data_range})"
        c.number_format = '0.00'
    elif key == "on_po":
        c.value = f"=SUM({data_range})"
    elif key in ("purchase_cost", "replacement_cost"):
        c.number_format = '$#,##0.00'

ws.row_dimensions[totals_row].height = 18

# ── Excluded SUB items section ──────────────────────────────────────────────
next_row = totals_row + 1
if sub_items:
    # Blank spacer row
    next_row += 1

    # Section header
    ws.merge_cells(start_row=next_row, start_column=1, end_row=next_row, end_column=NCOLS)
    hc = ws.cell(row=next_row, column=1,
        value=f"Excluded SUB Items ({len(sub_items)})")
    hc.font = Font(name="Arial", bold=True, size=11, color=WHT)
    hc.fill = fill_color(NAV)
    hc.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[next_row].height = 20
    next_row += 1

    # Column headers for SUB section (ITEMCODE + Description only)
    for ci, (lbl, width) in enumerate([("ITEMCODE", itemcode_width), ("Description", 36)], start=1):
        c = ws.cell(row=next_row, column=ci, value=lbl)
        c.font = header_font
        c.fill = fill_color(NAV)
        c.alignment = center_align
        c.border = bdr
    ws.row_dimensions[next_row].height = 18
    next_row += 1

    # SUB item rows
    for si, sub in enumerate(sub_items):
        row_bg = LT_BLUE if si % 2 == 0 else WHT

        # ITEMCODE with hyperlink
        c1 = ws.cell(row=next_row, column=1, value=sub.get("title", ""))
        c1.hyperlink = f"https://portal.mainlight.com/advantage/items/view/{sub['id']}?title={sub.get('title', '')}&search.type=rent"
        c1.font = link_font
        c1.fill = fill_color(row_bg)
        c1.border = bdr
        c1.alignment = left_align

        # Description
        c2 = ws.cell(row=next_row, column=2, value=sub.get("description", ""))
        c2.font = data_font
        c2.fill = fill_color(row_bg)
        c2.border = bdr
        c2.alignment = left_align

        ws.row_dimensions[next_row].height = 16
        next_row += 1

# ── Freeze panes & auto-filter ───────────────────────────────────────────────
ws.freeze_panes = f"C{DATA_ROW}"
ws.auto_filter.ref = f"A{HDR_ROW}:{get_column_letter(NCOLS)}{totals_row - 1}"

# ── Protect sheet (divider column locked, everything else editable) ──────────
ws.protection.sheet = True
# no password — protection just prevents accidental edits
ws.protection.formatCells = False      # allow formatting non-locked cells
ws.protection.formatColumns = False    # allow column resizing
ws.protection.formatRows = False       # allow row resizing
ws.protection.sort = False             # allow sorting
ws.protection.autoFilter = False       # allow filtering

# ── Item Detail Tabs (optional) ─────────────────────────────────────────────
item_tab_count = 0
if args.item_tabs:
    # Load per-site ROR data: [{item_id, site_id, total_owned_revenue, ...}, ...]
    with open(args.item_ror_data) as f:
        item_ror_raw = json.load(f)

    # Build nested dict: item_id → site_id → ror_record
    item_site_ror = {}
    for rec in item_ror_raw:
        rid = rec["item_id"]
        sid = rec.get("site_id")  # None = Overall
        if rid not in item_site_ror:
            item_site_ror[rid] = {}
        item_site_ror[rid][sid] = rec

    # Map site_id → display name (for ROR data)
    ROR_SITE_MAP = {None: "Overall"}
    for display, db_title in SITE_LIST:
        # Need site_id → we have it in sites_raw
        for s in sites_raw:
            if s["title"] == db_title:
                ROR_SITE_MAP[s["id"]] = display
                break

    # Site order for item tab rows
    ITEM_SITE_ORDER = ["Overall"] + [display for display, _ in SITE_LIST]

    # Group barcodes by item_id for efficient per-item lookup
    barcodes_by_item = {}
    for bc in barcodes:
        bid = bc["item_id"]
        if bid not in barcodes_by_item:
            barcodes_by_item[bid] = []
        barcodes_by_item[bid].append(bc)

    # Item tab column definitions (same as standalone item-aging-report)
    ITEM_FIXED_COLS = [
        ("Site",                "site_label",     14),
        ("ROR (12mo)",          "ror",            11),
        ("Util (12mo)",         "utilization",    11),
        ("Avg Owned Qty",       "avg_owned",      14),
        ("Current Owned Qty",   "current_owned",  16),
        ("Purchase Cost",       "purchase_cost",  14),
        ("Replacement Cost",    "replacement_cost", 16),
        ("Last Purchase Date",  "last_received",  16),
        ("Currently On PO",     "on_po",          14),
        ("Qty Under 2yrs",      "qty_under",      14),
        ("Avg BV (Under 2yrs)", "avg_bv_under",   18),
        ("Qty Over 2yrs",       "qty_over",       14),
        ("Avg BV (Over 2yrs)",  "avg_bv_over",    18),
        ("Total Inventory",     "total",          14),
    ]
    item_aging_cols = []
    for bi, bb in enumerate(buckets):
        if bb[0] == "24+ Months Old" and item_aging_cols:
            item_aging_cols.append(("", DIVIDER_KEY, 2))
        item_aging_cols.append((bb[0], f"bucket_{bi}", BUCKET_COL_WIDTH))

    item_all_cols = ITEM_FIXED_COLS + item_aging_cols
    item_ncols = len(item_all_cols)

    class SiteAgg:
        def __init__(self):
            self.total = 0
            self.bucket_counts = {}
            self.bv_under_2yr = []
            self.bv_over_2yr = []
            self.last_received = None

    for item_obj in sorted_items:
        iid = item_obj["id"]
        item_title_str = item_obj.get("title", "")
        item_desc_str = item_obj.get("description", "")

        # Skip items with no barcodes at all
        item_barcodes = barcodes_by_item.get(iid, [])
        if not item_barcodes:
            continue

        # Build tab name: "ITEMCODE - short desc" truncated to 31 chars
        raw_tab_name = f"{item_title_str} - {item_desc_str}"
        # Replace measurement symbols with readable text before stripping
        raw_tab_name = raw_tab_name.replace('"', 'in').replace("'", 'ft')
        # Excel forbids: \ / * ? : [ ]
        tab_name = re.sub(r'[\\/*?\[\]:]', '', raw_tab_name)
        # Collapse multiple spaces and trim
        tab_name = re.sub(r'\s+', ' ', tab_name).strip()[:31].rstrip()
        # Ensure uniqueness
        existing_names = [s.title for s in wb.worksheets]
        if tab_name in existing_names:
            tab_name = tab_name[:28] + f"_{item_tab_count}"

        iws = wb.create_sheet(title=tab_name)

        # Compute replacement cost for this item
        i_pc = float(item_obj.get("purchase_cost") or 0)
        i_item_markup = item_obj.get("replacement_markup_percent")
        i_cat_markup = item_obj.get("category_markup_percent")
        i_markup = float(i_item_markup) if i_item_markup is not None else (float(i_cat_markup) if i_cat_markup is not None else 0)
        i_replacement_cost = round(i_pc * (1 + i_markup / 100), 2) if i_markup > 0 else i_pc

        # Compute per-site ROR for this item
        i_ror_by_site = {}
        site_ror_data = item_site_ror.get(iid, {})
        for sid, rec in site_ror_data.items():
            site_label = ROR_SITE_MAP.get(sid)
            if site_label is None:
                continue
            total_revenue = float(rec.get("total_owned_revenue") or 0)
            total_days_v = float(rec.get("total_days") or 0)
            total_weeks_billed_v = float(rec.get("total_weeks_billed") or 0)
            sum_avg_owned_v = float(rec.get("sum_avg_owned") or 0)
            num_months_v = int(rec.get("num_months") or 0)
            replacement_v = float(rec.get("replacement_cost") or 0)

            i_avg_owned = sum_avg_owned_v / num_months_v if num_months_v > 0 else 0
            i_ceil_avg = _math.ceil(i_avg_owned) if i_avg_owned > 0 else 0
            i_ann_rev = (total_revenue / total_days_v * 365) if total_days_v > 0 else 0
            i_total_repl = i_ceil_avg * replacement_v
            i_ann_ror = i_ann_rev / i_total_repl if i_total_repl > 0 else 0
            i_wks_owned = (i_avg_owned * total_days_v) / 7 if total_days_v > 0 else 0
            i_util = total_weeks_billed_v / i_wks_owned if i_wks_owned > 0 else 0

            i_ror_by_site[site_label] = {
                "annual_ror": i_ann_ror,
                "utilization": i_util,
                "avg_owned": round(i_avg_owned, 2),
            }

        # Aggregate barcodes by site
        i_site_aggs = {label: SiteAgg() for label in ITEM_SITE_ORDER}
        for bc in item_barcodes:
            age = int(bc.get("age_months") or 0)
            bv = float(bc.get("book_value") or 0)
            site = normalize_site(bc.get("site"))

            # Always add to Overall
            oa = i_site_aggs["Overall"]
            oa.total += 1
            for label, bmin, bmax in buckets:
                if bmin <= age <= bmax:
                    oa.bucket_counts[label] = oa.bucket_counts.get(label, 0) + 1
                    break
            else:
                if buckets:
                    oa.bucket_counts[buckets[-1][0]] = oa.bucket_counts.get(buckets[-1][0], 0) + 1
            if age < 24:
                oa.bv_under_2yr.append(bv)
            else:
                oa.bv_over_2yr.append(bv)
            bc_date_str = bc.get("barcode_created")
            if bc_date_str:
                try:
                    bc_date = datetime.strptime(str(bc_date_str)[:10], "%Y-%m-%d").date()
                    if oa.last_received is None or bc_date > oa.last_received:
                        oa.last_received = bc_date
                except (ValueError, TypeError):
                    pass

            # Add to specific site
            if site in i_site_aggs:
                sa = i_site_aggs[site]
                sa.total += 1
                for label, bmin, bmax in buckets:
                    if bmin <= age <= bmax:
                        sa.bucket_counts[label] = sa.bucket_counts.get(label, 0) + 1
                        break
                else:
                    if buckets:
                        sa.bucket_counts[buckets[-1][0]] = sa.bucket_counts.get(buckets[-1][0], 0) + 1
                if age < 24:
                    sa.bv_under_2yr.append(bv)
                else:
                    sa.bv_over_2yr.append(bv)
                if bc_date_str:
                    try:
                        bc_date = datetime.strptime(str(bc_date_str)[:10], "%Y-%m-%d").date()
                        if sa.last_received is None or bc_date > sa.last_received:
                            sa.last_received = bc_date
                    except (ValueError, TypeError):
                        pass

        # PO quantity for this item
        i_po_qty = po_by_item.get(iid, 0)

        # ── Write item tab ──────────────────────────────────────────────────
        # Row 1: Title with hyperlink
        I_HDR_ROW = 3
        I_DATA_ROW = 4
        iws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=item_ncols)
        itc = iws.cell(row=1, column=1,
            value=f"{item_title_str}  —  {item_desc_str}  |  Item Aging Report  |  {now.strftime('%-m/%-d/%Y %-I:%M %p')}")
        itc.hyperlink = f"https://portal.mainlight.com/advantage/items/view/{iid}?title={item_title_str}&search.type=rent"
        itc.font = Font(name="Arial", bold=True, size=13, color=WHT, underline="single")
        itc.fill = fill_color(NAV)
        itc.alignment = Alignment(horizontal='left', vertical='center')
        iws.row_dimensions[1].height = 24

        # Row 2: Summary stats
        i_total_units = i_site_aggs["Overall"].total
        i_block_width = max(3, item_ncols // 4)
        def i_stat_block(ws_, row, col_s, col_e, label, value, val_color="1F3864"):
            ws_.merge_cells(start_row=row, start_column=col_s, end_row=row, end_column=col_e)
            sc = ws_.cell(row=row, column=col_s)
            sc.value = f"{label}:  {value}"
            sc.font = Font(name="Arial", bold=True, size=10, color=val_color)
            sc.fill = fill_color(SUMM_BG)
            sc.alignment = center_align
            sc.border = summbdr
            ws_.row_dimensions[row].height = 18

        i_stat_block(iws, 2, 1, i_block_width, "Total Units", i_total_units)
        i_stat_block(iws, 2, i_block_width + 1, i_block_width * 2, "On PO", i_po_qty)
        i_stat_block(iws, 2, i_block_width * 2 + 1, i_block_width * 3, "Purchase Cost", f"${i_pc:,.2f}")
        i_stat_block(iws, 2, i_block_width * 3 + 1, item_ncols, "Replacement Cost", f"${i_replacement_cost:,.2f}")

        # Row 3: Column headers
        for ci, (hdr, key, width) in enumerate(item_all_cols, start=1):
            c = iws.cell(row=I_HDR_ROW, column=ci)
            iws.column_dimensions[get_column_letter(ci)].width = width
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
        iws.row_dimensions[I_HDR_ROW].height = 18

        # Data rows: one per site
        for ri_offset, site_label in enumerate(ITEM_SITE_ORDER):
            ri = I_DATA_ROW + ri_offset
            sa = i_site_aggs[site_label]
            i_ror_rec = i_ror_by_site.get(site_label)
            row_bg = LT_BLUE if ri % 2 == 0 else WHT

            for ci, (hdr, key, _) in enumerate(item_all_cols, start=1):
                c = iws.cell(row=ri, column=ci)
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
                    c.value = i_ror_rec["annual_ror"] if i_ror_rec else 0
                    c.number_format = '0.0%'
                    c.alignment = center_align
                elif key == "utilization":
                    c.value = i_ror_rec["utilization"] if i_ror_rec else 0
                    c.number_format = '0.0%'
                    c.alignment = center_align
                elif key == "avg_owned":
                    c.value = i_ror_rec["avg_owned"] if i_ror_rec else 0
                    c.number_format = '0.00'
                    c.alignment = center_align
                elif key == "current_owned":
                    c.value = sa.total
                    c.alignment = center_align
                elif key == "purchase_cost":
                    c.value = i_pc
                    c.number_format = '$#,##0.00'
                    c.alignment = center_align
                elif key == "replacement_cost":
                    c.value = i_replacement_cost
                    c.number_format = '$#,##0.00'
                    c.alignment = center_align
                elif key == "last_received":
                    if sa.last_received:
                        c.value = sa.last_received
                        c.number_format = 'm/d/yyyy'
                    else:
                        c.value = ""
                    c.alignment = center_align
                elif key == "on_po":
                    if site_label == "Overall":
                        c.value = i_po_qty if i_po_qty > 0 else ""
                    else:
                        c.value = ""
                    c.alignment = center_align
                elif key == "avg_bv_under":
                    if sa.bv_under_2yr:
                        c.value = round(sum(sa.bv_under_2yr) / len(sa.bv_under_2yr), 2)
                    else:
                        c.value = 0
                    c.number_format = '$#,##0.00'
                    c.alignment = center_align
                elif key == "qty_under":
                    c.value = len(sa.bv_under_2yr)
                    c.alignment = center_align
                elif key == "avg_bv_over":
                    if sa.bv_over_2yr:
                        c.value = round(sum(sa.bv_over_2yr) / len(sa.bv_over_2yr), 2)
                    else:
                        c.value = 0
                    c.number_format = '$#,##0.00'
                    c.alignment = center_align
                elif key == "qty_over":
                    c.value = len(sa.bv_over_2yr)
                    c.alignment = center_align
                elif key == "total":
                    c.value = sa.total
                    c.alignment = center_align
                elif key.startswith("bucket_"):
                    bucket_idx = int(key.split("_")[1])
                    bucket_label = buckets[bucket_idx][0]
                    count = sa.bucket_counts.get(bucket_label, 0)
                    c.value = count if count > 0 else ""
                    c.alignment = center_align

        # Freeze panes & auto-filter
        i_last_data_row = I_DATA_ROW + len(ITEM_SITE_ORDER) - 1
        iws.freeze_panes = f"B{I_DATA_ROW}"
        iws.auto_filter.ref = f"A{I_HDR_ROW}:{get_column_letter(item_ncols)}{i_last_data_row}"

        # Sheet protection for this tab
        iws.protection.sheet = True
        iws.protection.formatCells = False
        iws.protection.formatColumns = False
        iws.protection.formatRows = False
        iws.protection.sort = False
        iws.protection.autoFilter = False

        item_tab_count += 1

# ── Save ─────────────────────────────────────────────────────────────────────
wb.save(args.output)
print(f"Saved: {args.output}")
print(f"  Items: {total_items}")
print(f"  Excluded SUB items: {len(sub_items)}")
print(f"  Total units: {total_units}")
print(f"  Aging buckets: {len(buckets)}")
print(f"  Columns: {NCOLS}")
if args.item_tabs:
    print(f"  Item detail tabs: {item_tab_count}")
