"""
build_report.py  —  Rental Active Inventory Report builder
Usage:
    python build_report.py --data <json> --output <xlsx> --title <str>
                           --item-code <str> --useful-life <int>
"""
import argparse, json, math
from datetime import date, timedelta, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict

# ── CLI ────────────────────────────────────────────────────────────────────────
p = argparse.ArgumentParser()
p.add_argument("--data",         required=True)
p.add_argument("--output",       required=True)
p.add_argument("--title",        required=True)
p.add_argument("--item-code",    required=True, dest="item_code")
p.add_argument("--useful-life",  required=True, type=int, dest="useful_life")
args = p.parse_args()

# ── Load & clean data ──────────────────────────────────────────────────────────
with open(args.data) as f:
    data = json.load(f)

for r in data:
    r["creation_date"]           = r["creation_date"][:10]  if r["creation_date"]  else None
    r["last_return_date"]        = r["last_return_date"][:10] if r["last_return_date"] else None
    r["book_value"]              = float(r["book_value"])    if r["book_value"]     else 0.0
    r["age_months"]              = int(r["age_months"])      if r["age_months"]     else 0
    r["last_rental_order_number"] = r["last_rental_order_number"] or None

# ── Color-coding thresholds ────────────────────────────────────────────────────
cutoff_count = math.ceil(len(data) * 0.10)
sorted_ages  = sorted(set(r["age_months"] for r in data), reverse=True)
age_threshold = sorted_ages[0]
count = 0
for age in sorted_ages:
    count += sum(1 for r in data if r["age_months"] == age)
    if count >= cutoff_count:
        age_threshold = age
        break

non_green    = [r for r in data if r["age_months"] < age_threshold and r["creation_date"]]
yellow_start = min(date.fromisoformat(r["creation_date"]) for r in non_green) if non_green else None
yellow_end   = yellow_start + timedelta(days=30) if yellow_start else None

def row_fill_font(r):
    if r["age_months"] >= age_threshold:
        return GRN_FILL, GRN_FONT
    if yellow_start and r["creation_date"]:
        d = date.fromisoformat(r["creation_date"])
        if yellow_start <= d <= yellow_end:
            return YLW_FILL, BRN_FONT
    return WHT_FILL, BODY_FONT

# ── Styles ─────────────────────────────────────────────────────────────────────
HDR_FILL  = PatternFill("solid", start_color="1F4E79")
WHT_FILL  = PatternFill("solid", start_color="FFFFFF")
TOT_FILL  = PatternFill("solid", start_color="D6E4F0")
GRN_FILL  = PatternFill("solid", start_color="C6EFCE")
YLW_FILL  = PatternFill("solid", start_color="FFFF99")
HDR_FONT  = Font(name="Arial", bold=True,  color="FFFFFF", size=10)
TTL_FONT  = Font(name="Arial", bold=True,  color="1F4E79", size=13)
SUB_FONT  = Font(name="Arial", italic=True, color="595959", size=9)
BODY_FONT = Font(name="Arial", size=9)
TOT_FONT  = Font(name="Arial", bold=True,  size=9)
GRN_FONT  = Font(name="Arial", size=9, color="375623")
BRN_FONT  = Font(name="Arial", size=9, color="7B3F00")
CELL_BDR  = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

# ── Workbook ───────────────────────────────────────────────────────────────────
wb = Workbook()
ws = wb.active
ws.title = "Active Units"

# Title
ws.merge_cells("A1:I1")
ws["A1"] = f"{args.title}  —  Active Units (All Ages)"
ws["A1"].font = TTL_FONT
ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[1].height = 24

ws.merge_cells("A2:I2")
ws["A2"] = (f"Generated: {datetime.now().strftime('%B %d, %Y')}   |   "
            f"Item: {args.item_code}   |   "
            f"Depreciation: Straight-line, {args.useful_life}-month useful life, $0 salvage")
ws["A2"].font = SUB_FONT
ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[2].height = 16
ws.row_dimensions[3].height = 6

# Headers
headers    = ["Site", "Creation Date", "Barcode", "Serial Number",
              "Book Value ($)", "Last Rental Order #", "Last Return Date",
              "Current Status", "Age (Months)"]
col_widths = [8, 14, 13, 32, 14, 20, 17, 16, 14]

for ci, (hdr, width) in enumerate(zip(headers, col_widths), 1):
    c = ws.cell(row=4, column=ci, value=hdr)
    c.font = HDR_FONT
    c.fill = HDR_FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = Border(bottom=Side(style="medium", color="FFFFFF"),
                      top=Side(style="thin",   color="1F4E79"))
    ws.column_dimensions[get_column_letter(ci)].width = width
ws.row_dimensions[4].height = 28

# Data rows
for i, row in enumerate(data):
    rx = i + 5
    is_on_order = row["current_status"] == "On Order"
    fill, font  = row_fill_font(row)

    values = [
        row["site"],
        row["creation_date"],
        row["barcode"],
        row["serial_number"],
        row["book_value"],
        row["last_rental_order_number"] if is_on_order else None,
        row["last_return_date"]         if is_on_order else None,
        row["current_status"],
        row["age_months"],
    ]
    aligns = ["center","center","center","left","right","center","center","center","center"]

    for ci, (val, align) in enumerate(zip(values, aligns), 1):
        c = ws.cell(row=rx, column=ci, value=val)
        c.font      = font
        c.fill      = fill
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border    = CELL_BDR
        if ci == 5: c.number_format = '$#,##0.00'
        if ci == 9: c.number_format = '0'
    ws.row_dimensions[rx].height = 15

# Totals row
tr = len(data) + 5
for ci in range(1, 10):
    c = ws.cell(row=tr, column=ci)
    c.fill = TOT_FILL; c.font = TOT_FONT; c.border = CELL_BDR
ws.cell(row=tr, column=1, value="TOTALS").alignment = Alignment(horizontal="center", vertical="center")
ws.cell(row=tr, column=3, value=f"=COUNTA(C5:C{tr-1})").alignment = Alignment(horizontal="center")
c5 = ws.cell(row=tr, column=5, value=f"=SUM(E5:E{tr-1})")
c5.alignment = Alignment(horizontal="right"); c5.number_format = '$#,##0.00'
c9 = ws.cell(row=tr, column=9, value=f"=AVERAGE(I5:I{tr-1})")
c9.alignment = Alignment(horizontal="center"); c9.number_format = '0.0'
ws.row_dimensions[tr].height = 18

ws.freeze_panes = "A5"

# Legend
note_row = tr + 2
ws.merge_cells(f"A{note_row}:I{note_row}")
legend_parts = [f"Green = Oldest 10% of inventory (age ≥ {age_threshold} months)"]
if yellow_start:
    legend_parts.append(
        f"Yellow = Next receiving group ({yellow_start.strftime('%b %d, %Y')} – {yellow_end.strftime('%b %d, %Y')})"
    )
ws.cell(row=note_row, column=1, value="  ■  " + "   |   ".join(legend_parts))
ws.cell(row=note_row, column=1).font      = Font(name="Arial", size=8, italic=True, color="595959")
ws.cell(row=note_row, column=1).fill      = PatternFill("solid", start_color="F2F2F2")
ws.cell(row=note_row, column=1).alignment = Alignment(horizontal="left", vertical="center")
ws.row_dimensions[note_row].height = 14

# ── Summary sheet ──────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Summary")
ws2["A1"] = f"{args.title} — Active Units Summary"
ws2["A1"].font = Font(name="Arial", bold=True, size=12, color="1F4E79")
ws2.merge_cells("A1:F1")
ws2.row_dimensions[1].height = 22
ws2.row_dimensions[2].height = 6

sum_hdrs   = ["Site", "Available", "On Order", "Total Units", "Total Book Value ($)", "Avg Age (Months)"]
sum_widths = [10, 12, 12, 14, 22, 18]
for ci, (hdr, width) in enumerate(zip(sum_hdrs, sum_widths), 1):
    c = ws2.cell(row=3, column=ci, value=hdr)
    c.font = HDR_FONT; c.fill = HDR_FILL
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = CELL_BDR
    ws2.column_dimensions[get_column_letter(ci)].width = width
ws2.row_dimensions[3].height = 20

site_data = defaultdict(lambda: {"Available": 0, "On Order": 0, "book_values": [], "ages": []})
for r in data:
    site_data[r["site"]][r["current_status"]] += 1
    site_data[r["site"]]["book_values"].append(r["book_value"])
    site_data[r["site"]]["ages"].append(r["age_months"])

for i, site in enumerate(sorted(site_data)):
    sd    = site_data[site]
    row_r = i + 4
    vals  = [site, sd["Available"], sd["On Order"],
             sd["Available"] + sd["On Order"],
             sum(sd["book_values"]),
             round(sum(sd["ages"]) / len(sd["ages"]), 1)]
    fmts   = [None, '0', '0', '0', '$#,##0.00', '0.0']
    aligns = ["center","center","center","center","right","center"]
    for ci, (val, fmt, aln) in enumerate(zip(vals, fmts, aligns), 1):
        c = ws2.cell(row=row_r, column=ci, value=val)
        c.font = BODY_FONT; c.fill = WHT_FILL
        c.alignment = Alignment(horizontal=aln, vertical="center")
        c.border = CELL_BDR
        if fmt: c.number_format = fmt
    ws2.row_dimensions[row_r].height = 15

# Grand total
gtr = len(site_data) + 4
for ci in range(1, 7):
    c = ws2.cell(row=gtr, column=ci)
    c.fill = TOT_FILL; c.font = TOT_FONT; c.border = CELL_BDR
ws2.cell(row=gtr, column=1, value="TOTAL").alignment = Alignment(horizontal="center")
ws2.cell(row=gtr, column=2, value=f"=SUM(B4:B{gtr-1})").alignment = Alignment(horizontal="center")
ws2.cell(row=gtr, column=3, value=f"=SUM(C4:C{gtr-1})").alignment = Alignment(horizontal="center")
ws2.cell(row=gtr, column=4, value=f"=SUM(D4:D{gtr-1})").alignment = Alignment(horizontal="center")
c5g = ws2.cell(row=gtr, column=5, value=f"=SUM(E4:E{gtr-1})")
c5g.alignment = Alignment(horizontal="right"); c5g.number_format = '$#,##0.00'
c6g = ws2.cell(row=gtr, column=6, value=f"=AVERAGE(F4:F{gtr-1})")
c6g.alignment = Alignment(horizontal="center"); c6g.number_format = '0.0'
ws2.row_dimensions[gtr].height = 18

wb.save(args.output)
print(f"Saved: {args.output}")
