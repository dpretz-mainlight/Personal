import json
import os
from datetime import datetime, date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

with open('/tmp/overdue_sales_orders.json') as f:
    records = json.load(f)

# Permanently excluded orders (test/ignore orders)
EXCLUDED_INVOICES = {"222814"}
records = [r for r in records if r.get("sale_invoice_number") not in EXCLUDED_INVOICES]

def parse_date(val):
    if not val:
        return None
    try:
        return datetime.fromisoformat(val.replace('Z', '+00:00')).date()
    except Exception:
        return None

def fmt_date(val):
    d = parse_date(val)
    return d.strftime('%-m/%-d/%Y') if d else ''

def days_overdue(ship_str, req_str=None):
    today = date.today()
    req = parse_date(req_str)
    if req and req < today:
        return (today - req).days
    return 0

def sort_key(rec):
    days = days_overdue(rec.get("date_sales_ship"), rec.get("date_sales_required"))
    req  = parse_date(rec.get("date_sales_required")) or date.max
    inv  = rec.get("sale_invoice_number") or ""
    return (-days, req, inv)

now = datetime.now()
filename = f"Overdue Sales Orders {now.month}-{now.day}-{now.year}.xlsx"
tmp_path = f"/tmp/{filename}"

# ── colors ───────────────────────────────────────────────────────────────
NAV     = "1F3864"
TEAL    = "1F6B75"
WHT     = "FFFFFF"
LT_BLUE = "DCE6F1"
SUMM_BG = "EAECF0"

def fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)

thin   = Side(style='thin', color='CCCCCC')
med    = Side(style='medium', color='AAAAAA')
bdr    = Border(left=thin, right=thin, top=thin, bottom=thin)
summbdr = Border(left=med, right=med, top=med, bottom=med)
center = Alignment(horizontal='center', vertical='center', wrap_text=False)
left   = Alignment(horizontal='left',   vertical='center', wrap_text=False)

# ── column definitions ───────────────────────────────────────────────────
COLS = [
    ("Sales #",           "sale_invoice_number",     12, False),
    ("Days Overdue",      "_days_overdue",            11, False),
    ("Sale Date",         "date_sales_ship",          12, False),
    ("Required Date",     "date_sales_required",      12, False),
    ("Order Name",        "order_name",               28, False),
    ("Order Type",        "order_type",               10, False),
    ("Status",            "order_status",             11, False),
    ("Site",              "site",                      6, False),
    ("Customer",          "customer_company",         26, False),
    ("Salesperson",       "salesperson",              16, False),
    ("Confirmed Date",    "date_confirmed",           12, False),
    ("Invoiced?",         "is_invoiced",               9, False),
    ("Order Created",     "order_created",            12, False),
    ("Order Modified",    "order_modified",           12, False),
    ("PO Number",         "po_number",                12, False),
    ("PO Status",         "po_status",                14, False),
    ("PO Last Modified",  "po_last_modified",         16, False),
    ("PO Deliver By",     "po_deliver_by",            14, False),
]

PO_COL_INDICES = {15, 16, 17, 18}
NCOLS = len(COLS)

DATE_FIELDS = {"date_sales_ship", "date_sales_required", "date_confirmed",
               "order_created", "order_modified", "po_last_modified", "po_deliver_by"}

TABS = [
    ("All Sites",   None),
    ("Delaware",    "DE"),
    ("New Jersey",  "NJ"),
    ("Nevada",      "NV"),
]

# ── helper: write a merged summary stat block ────────────────────────────
def stat_block(ws, row, col_s, col_e, label, value, val_color="1F3864"):
    ws.merge_cells(start_row=row, start_column=col_s, end_row=row, end_column=col_e)
    c = ws.cell(row=row, column=col_s)
    c.value     = f"{label}:  {value}"
    c.font      = Font(name="Arial", bold=True, size=10, color=val_color)
    c.fill      = fill(SUMM_BG)
    c.alignment = center
    c.border    = summbdr
    ws.row_dimensions[row].height = 18

def write_sheet(ws, tab_title, tab_records, site_filter):
    sorted_recs = sorted(tab_records, key=sort_key)
    n = len(sorted_recs)

    # ── compute summary stats ────────────────────────────────────────────
    total     = n
    brown_n   = sum(1 for r in sorted_recs if 1  <= days_overdue(r.get("date_sales_ship"), r.get("date_sales_required")) <= 10)
    orange_n  = sum(1 for r in sorted_recs if 11 <= days_overdue(r.get("date_sales_ship"), r.get("date_sales_required")) <= 20)
    red_n     = sum(1 for r in sorted_recs if      days_overdue(r.get("date_sales_ship"), r.get("date_sales_required")) >= 21)
    conf_n    = sum(1 for r in sorted_recs if r.get("order_status") == "CONFIRMED")
    part_n    = sum(1 for r in sorted_recs if r.get("order_status") == "PART-SHIP")

    # site counts (unique orders, not rows — dedupe by sale_invoice_number)
    seen = set()
    site_counts = {"DE": 0, "NJ": 0, "NV": 0}
    for r in sorted_recs:
        key = r.get("sale_invoice_number")
        if key not in seen:
            seen.add(key)
            s = r.get("site")
            if s in site_counts:
                site_counts[s] += 1

    # ── row layout ───────────────────────────────────────────────────────
    # Row 1: title
    # Row 2: summary line 1  (total + overdue tiers)
    # Row 3: summary line 2  (status + site breakdown)
    # Row 4: column headers
    # Row 5+: data
    HDR_ROW  = 4
    DATA_ROW = 5

    # ── row 1: title ─────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=NCOLS)
    tc = ws.cell(row=1, column=1,
        value=f"{tab_title}  —  Overdue Sales Orders  |  Pulled {now.strftime('%-m/%-d/%Y %-I:%M %p')}")
    tc.font      = Font(name="Arial", bold=True, size=13, color=WHT)
    tc.fill      = fill(NAV)
    tc.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 22

    # ── row 2: summary line 1 ────────────────────────────────────────────
    # [Total Orders: N] [1-10 Days: N] [11-20 Days: N] [21+ Days: N] [blank]
    stat_block(ws, 2,  1,  4, "Total Orders", total,    "1F3864")
    stat_block(ws, 2,  5,  8, "1–10 Days",    brown_n,  "7B3F00")
    stat_block(ws, 2,  9, 12, "11–20 Days",   orange_n, "E06000")
    stat_block(ws, 2, 13, NCOLS, "21+ Days",  red_n,    "CC0000")

    # ── row 3: summary line 2 ────────────────────────────────────────────
    if site_filter is None:
        # All Sites: status + site breakdown
        stat_block(ws, 3,  1,  3, "Confirmed",  conf_n, "1F3864")
        stat_block(ws, 3,  4,  6, "Part-Ship",  part_n, "1F3864")
        stat_block(ws, 3,  7,  9, "Delaware",   site_counts["DE"], "1F3864")
        stat_block(ws, 3, 10, 13, "New Jersey", site_counts["NJ"], "1F3864")
        stat_block(ws, 3, 14, NCOLS, "Nevada",  site_counts["NV"], "1F3864")
    else:
        # Site-specific: just status breakdown
        stat_block(ws, 3,  1,  4, "Confirmed", conf_n, "1F3864")
        stat_block(ws, 3,  5,  8, "Part-Ship", part_n, "1F3864")
        # fill remainder with plain bg
        ws.merge_cells(start_row=3, start_column=9, end_row=3, end_column=NCOLS)
        ws.cell(row=3, column=9).fill = fill(SUMM_BG)
        ws.row_dimensions[3].height = 18

    # ── row 4: column headers ─────────────────────────────────────────────
    for ci, (hdr, _, width, _) in enumerate(COLS, start=1):
        c = ws.cell(row=HDR_ROW, column=ci, value=hdr)
        c.font      = Font(name="Arial", bold=True, color=WHT, size=10)
        c.fill      = fill(TEAL if ci in PO_COL_INDICES else NAV)
        c.alignment = center
        c.border    = bdr
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[HDR_ROW].height = 18

    # ── data rows ─────────────────────────────────────────────────────────
    for ri, rec in enumerate(sorted_recs, start=DATA_ROW):
        days = days_overdue(rec.get("date_sales_ship"), rec.get("date_sales_required"))
        row_bg = LT_BLUE if ri % 2 == 0 else WHT

        for ci, (_, key, _, is_num) in enumerate(COLS, start=1):
            if key == "_days_overdue":
                val = days
            elif key in DATE_FIELDS:
                val = fmt_date(rec.get(key))
            elif key == "is_invoiced":
                val = "Yes" if rec.get(key) else "No"
            elif is_num:
                raw = rec.get(key)
                val = float(raw) if raw is not None else None
            else:
                val = rec.get(key) or ""

            c = ws.cell(row=ri, column=ci, value=val)

            if ci in PO_COL_INDICES:
                bg = "D9EEF1" if ri % 2 == 0 else "EBF7F9"
            else:
                bg = row_bg

            c.fill      = fill(bg)
            c.border    = bdr
            c.alignment = left if key in ("order_name", "customer_company") else center

            if key == "sale_invoice_number" and val:
                c.hyperlink = f"https://portal.mainlight.com/advantage/sales/orders/view/{val}"
                c.font = Font(name="Arial", size=10, color="1155CC", underline="single")
                continue

            if key == "po_number" and val:
                c.hyperlink = f"https://portal.mainlight.com/advantage/purchase_orders/view/number:{val}"
                c.font = Font(name="Arial", size=10, color="1155CC", underline="single")
                continue

            if is_num and val is not None:
                c.number_format = '$#,##0.00'
            if key == "_days_overdue" and days >= 21:
                c.font = Font(name="Arial", bold=True, color="CC0000", size=10)
            elif key == "_days_overdue" and days >= 11:
                c.font = Font(name="Arial", bold=True, color="E06000", size=10)
            elif key == "_days_overdue" and days >= 1:
                c.font = Font(name="Arial", bold=True, color="7B3F00", size=10)
            elif key == "date_sales_ship" and val:
                c.font = Font(name="Arial", size=10)
            elif key == "date_sales_required" and val:
                d = parse_date(rec.get(key))
                if d and d < date.today():
                    c.font = Font(name="Arial", bold=True, color="CC0000", size=10)
                else:
                    c.font = Font(name="Arial", size=10)
            elif key == "po_deliver_by" and val:
                d = parse_date(rec.get(key))
                if d and d < date.today():
                    c.font = Font(name="Arial", bold=True, color="CC0000", size=10)
                else:
                    c.font = Font(name="Arial", size=10)
            else:
                c.font = Font(name="Arial", size=10)

        ws.row_dimensions[ri].height = 16

    # ── note row ──────────────────────────────────────────────────────────
    note_row = DATA_ROW + n
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=NCOLS)
    nc = ws.cell(row=note_row, column=1,
        value="* Days Overdue is calculated from the Required Date column.")
    nc.font      = Font(name="Arial", italic=True, bold=True, color="1F3864", size=9)
    nc.fill      = fill(SUMM_BG)
    nc.border    = summbdr
    nc.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[note_row].height = 16

    ws.freeze_panes = f"A{DATA_ROW}"
    ws.auto_filter.ref = f"A{HDR_ROW}:{get_column_letter(NCOLS)}{max(HDR_ROW, DATA_ROW + n - 1)}"

# ── build workbook ────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)

for tab_title, site_filter in TABS:
    tab_recs = records if site_filter is None else [r for r in records if r.get("site") == site_filter]
    ws = wb.create_sheet(title=tab_title)
    write_sheet(ws, tab_title, tab_recs, site_filter)
    print(f"  {tab_title}: {len(tab_recs)} rows")

wb.save(tmp_path)
print(f"Saved: {tmp_path}")
