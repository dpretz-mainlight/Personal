---
name: "rental-inventory-count-sheets"
description: "Builds the Rental Inventory Barcodes + Hand Counts Excel workbook from Rental Advantage — all active rental items with qty owned > 0, company + DE/NJ/NV/MC tabs. No $0-cost highlighting."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "rental-inventory-count-sheets".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/rental-inventory-count-sheets/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Rental Inventory — Barcodes + Hand Counts

Use when Dave asks for the barcodes and hand counts spreadsheet, rental inventory count sheets, the full active rental inventory list, a quantity-owned list by location, or "rerun the inventory barcode/hand count report".

No input is needed. The output is one .xlsx with 11 tabs:
`Barcodes - All`, `Hand Counts - All`, then `Barcodes - <site>` / `Hand Counts - <site>` for DE, NJ, NV and MC, plus `Notes`.

Columns on every data tab: **ItemCode · Description · Category · Quantity · Current Purchase Cost · Vendor · Part Number · Extended Value** (an `=Qty*Cost` formula).
Row 3 holds SUBTOTAL totals that follow the autofilter (item count, units, ext. value).
Rows on the site tabs use the site's LOCATION_PALETTE pastel, and tab colours follow the palette too. **Do NOT highlight $0-cost items** (Dave, 2026-10-01). The script still prints the $0 counts, so they can be mentioned in the reply.

Dave's design decisions (2026-10-01):
- one row per ItemCode, not per barcode
- one workbook with tabs by site
- MC included
- Extended Value column added
- no highlighting of $0-cost rows
- FL excluded, TN off (standing site rule)

## Database Access
Use the Rental Advantage DB connector and resolve `mysql_query` at run time. Do not pin a connector tool name. On a connection or stale-socket error, retry once.

## Step 1 — Pull the data (one query)

```sql
SELECT q.kind, q.site_id, i.title itemcode, i.description, ic.title category, q.qty,
       i.purchase_cost, c.company vendor, i.part_number
FROM (
 SELECT 'BC' kind, b.item_id, b.site_id, COUNT(*) qty
 FROM mli_barcodes b JOIN mli_items i2 ON i2.id=b.item_id
 WHERE b.is_active=1 AND i2.is_active=1 AND i2.is_rent_item=1 AND b.site_id IN (1,3,5,7)
 GROUP BY b.item_id,b.site_id
 UNION ALL
 SELECT 'HC', ii.item_id, ii.site_id, SUM(ii.quantity)
 FROM mli_item_inventories ii JOIN mli_items i3 ON i3.id=ii.item_id
 WHERE i3.is_active=1 AND i3.is_rent_item=1 AND i3.is_barcoded=0 AND ii.site_id IN (1,3,5,7)
 GROUP BY ii.item_id,ii.site_id
) q
JOIN mli_items i ON i.id=q.item_id
LEFT JOIN mli_item_categories ic ON ic.id=i.item_category_id
LEFT JOIN mli_vendors v ON v.id=i.vendor_id
LEFT JOIN mli_contacts c ON c.id=v.contact_id
WHERE q.qty<>0
ORDER BY q.kind, i.title, q.site_id
```

The result is about 2,400 rows (around 700KB). It exceeds the tool's inline cap, so the harness saves it to a JSON file. Pass that file path straight to the script; there is no need to Read it.

**Data rules. Do not change these without asking Dave:**
- **Barcodes** = active barcodes (`mli_barcodes.is_active = 1`), counted at the barcode's CURRENT `site_id`.
- **Hand Counts** = non-barcoded items (`is_barcoded = 0`), quantity = `SUM(mli_item_inventories.quantity)` by site.
- **Never use `mli_items.rent_stock`.** It is stale: on 2026-10-01 it showed 211 items in stock against about 1,390 actually owned.
- Current Purchase Cost = `mli_items.purchase_cost`. Vendor = primary `vendor_id` → `mli_vendors.contact_id` → `mli_contacts.company`.
- Sites: 1 DE · 5 NJ · 3 NV · 7 MC. FL (2) is never included. TN (4) stays off unless Dave enables it.
- "Quantity owned > 0" is applied after aggregation: per site on the site tabs and summed on the All tabs.

## Step 2 — Build the workbook
Write the script below to `build_report.py` and run it:
`python3 build_report.py <result.json> Rental_Inventory_Barcodes_HandCounts_<YYYY-MM-DD>.xlsx <YYYY-MM-DD>`
Then run the xlsx skill's `recalc.py` on the output. Expect about 3,800 formulas and 0 errors. The script prints per-tab item, unit and $0 counts. Confirm that the site units sum to the All totals.

## Step 3 — Deliver
- Save to `~/Desktop/Claude/Current Reports/`.
- If a same-named file already exists, **move it to `~/Desktop/Claude/Archive/` first**, with `-archived-<YYYYMMDD-HHMM>` appended.
- In a cloud session: request folder access to `/Users/dpretz/Desktop/Claude`, use `mv -n` via device_bash, then SendUserFile → device_commit_files.
- In the reply, give a short summary table with items, units and ext. value for Barcodes and for Hand Counts, plus the number of $0-cost items. Don't recap the whole workbook.

Reference run (2026-10-01): Barcodes 1,095 items / 69,660 units / $49.93M, 93 at $0. Hand Counts 294 items / 78,133 units / $2.14M, 76 at $0. MC has 2 barcoded items and no hand counts.

## build_report.py

```python
#!/usr/bin/env python3
"""Build the Rental Inventory Barcodes + Hand Counts workbook.
Usage: python3 build_report.py <query_result.json> <output.xlsx> [YYYY-MM-DD]
Input: the RA connector result ({columns,rows,rowCount} or a bare list) of the skill's SQL,
columns: kind, site_id, itemcode, description, category, qty, purchase_cost, vendor, part_number."""
import json, sys, datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

src, out = sys.argv[1], sys.argv[2]
asof = sys.argv[3] if len(sys.argv) > 3 else datetime.date.today().isoformat()
raw = json.load(open(src))
rows = raw['rows'] if isinstance(raw, dict) else raw
df = pd.DataFrame(rows)
df['qty'] = pd.to_numeric(df.qty).fillna(0).astype(int)
df['site_id'] = pd.to_numeric(df.site_id).astype(int)
df['purchase_cost'] = pd.to_numeric(df.purchase_cost).fillna(0)
for c in ['itemcode', 'description', 'category', 'vendor', 'part_number']:
    df[c] = df[c].fillna('').astype(str).str.strip()

# LOCATION_PALETTE.md Excel variant (fill) + screen text hue (tab colour)
SITES = [(1, 'DE', 'Delaware', 'D8FEB0', '1F6B2A'), (5, 'NJ', 'New Jersey', 'DCE6F4', '00588D'),
         (3, 'NV', 'Nevada', 'E5DDED', '7C08C3'), (7, 'MC', 'Corporate', 'F5D6D3', '8F1D2B')]
F = 'Arial'
HDR = PatternFill('solid', fgColor='1F3864')
thin = Side(style='thin', color='BFBFBF')
HEAD = ['ItemCode', 'Description', 'Category', 'Quantity', 'Current Purchase Cost', 'Vendor', 'Part Number', 'Extended Value']
W = [22, 48, 18, 11, 14, 30, 26, 16]
asof_txt = datetime.date.fromisoformat(asof).strftime('%m-%d-%y')
wb = Workbook(); wb.remove(wb.active)

def agg(sub):
    g = sub.groupby(['itemcode', 'description', 'category', 'purchase_cost', 'vendor', 'part_number'],
                    as_index=False).qty.sum()
    return g[g.qty > 0].sort_values('itemcode', key=lambda s: s.str.upper())

def sheet(name, data, title, tab, fill=None):
    ws = wb.create_sheet(name); ws.sheet_properties.tabColor = tab
    ws['A1'] = title; ws['A1'].font = Font(name=F, bold=True, size=13)
    ws['A2'] = f"Active rental items, quantity owned > 0 · Rental Advantage, pulled {asof_txt} · FL excluded, TN off"
    ws['A2'].font = Font(name=F, italic=True, size=9, color='595959')
    n = len(data); first = 5; last = first + max(n, 1) - 1
    ws['A3'] = 'Totals'; ws['A3'].font = Font(name=F, bold=True)
    ws['C3'] = 'Items:'; ws['G3'] = 'Ext. Value:'
    for c in ('C3', 'G3'):
        ws[c].font = Font(name=F, bold=True); ws[c].alignment = Alignment(horizontal='right')
    ws['D3'] = f'=SUBTOTAL(103,A{first}:A{last})' if n else 0
    ws['E3'] = f'=SUBTOTAL(109,D{first}:D{last})' if n else 0
    ws['H3'] = f'=SUBTOTAL(109,H{first}:H{last})' if n else 0
    for c, fmt in (('D3', '#,##0'), ('E3', '#,##0" units"'), ('H3', '$#,##0.00')):
        ws[c].font = Font(name=F, bold=True); ws[c].number_format = fmt
    for j, h in enumerate(HEAD, 1):
        c = ws.cell(4, j, h); c.font = Font(name=F, bold=True, color='FFFFFF'); c.fill = HDR
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = W[j - 1]
    ws.row_dimensions[4].height = 30
    for i, r in enumerate(data.itertuples(index=False)):
        rr = first + i
        vals = [r.itemcode, r.description, r.category, r.qty, r.purchase_cost, r.vendor, r.part_number, f'=D{rr}*E{rr}']
        for j, v in enumerate(vals, 1):
            c = ws.cell(rr, j, v); c.font = Font(name=F, size=10); c.border = Border(bottom=thin)
            if fill: c.fill = fill
        ws.cell(rr, 4).number_format = '#,##0'
        ws.cell(rr, 5).number_format = '$#,##0.00'
        ws.cell(rr, 8).number_format = '$#,##0.00'
    if not n:
        ws.cell(first, 1, 'No items in this category at this location.').font = Font(name=F, italic=True, color='808080')
    ws.freeze_panes = 'B5'; ws.auto_filter.ref = f'A4:H{last}'

for kind, label in (('BC', 'Barcodes'), ('HC', 'Hand Counts')):
    sheet(f'{label} - All', agg(df[df.kind == kind]), f'{label} — All Locations (DE + NJ + NV + MC)', '1F3864')
for sid, code, nm, fill, tab in SITES:
    for kind, label in (('BC', 'Barcodes'), ('HC', 'Hand Counts')):
        sheet(f'{label} - {code}', agg(df[(df.kind == kind) & (df.site_id == sid)]),
              f'{label} — {nm} ({code})', tab, PatternFill('solid', fgColor=fill))

ws = wb.create_sheet('Notes'); ws.column_dimensions['A'].width = 110
notes = ['Notes / sources',
 'Scope: mli_items.is_active = 1 AND is_rent_item = 1, quantity owned > 0. Sites DE (1), NJ (5), NV (3), MC (7). FL excluded; TN off (standing rule).',
 "Barcodes tabs: quantity = count of ACTIVE barcodes (mli_barcodes.is_active = 1) at the barcode's current site.",
 'Hand Counts tabs: non-barcoded items (mli_items.is_barcoded = 0). Quantity = SUM(mli_item_inventories.quantity) by site.',
 'mli_items.rent_stock is NOT used: it is stale and badly undercounts owned inventory.',
 'Current Purchase Cost = mli_items.purchase_cost (item-level, same at every site). $0.00 = not set in RA.',
 'Vendor = primary vendor (mli_items.vendor_id → mli_vendors → mli_contacts.company). Blank = none set in RA.',
 'Extended Value = Quantity × Current Purchase Cost (formula). Row 3 totals use SUBTOTAL, so they follow the autofilter.',
 'All-location tabs sum each ItemCode across sites; site tabs show only what is at that site.']
for i, t in enumerate(notes, 1):
    c = ws.cell(i, 1, t); c.font = Font(name=F, bold=(i == 1), size=12 if i == 1 else 10)
    c.alignment = Alignment(wrap_text=True)
wb.save(out)

# Console summary for the reply
for kind, label in (('BC', 'Barcodes'), ('HC', 'Hand Counts')):
    a = agg(df[df.kind == kind])
    print(f"{label}: {len(a)} items, {a.qty.sum():,} units, ${(a.qty*a.purchase_cost).sum():,.2f}, {(a.purchase_cost==0).sum()} at $0")
    for sid, code, *_ in SITES:
        s = agg(df[(df.kind == kind) & (df.site_id == sid)])
        print(f"  {code}: {len(s)} items, {s.qty.sum():,} units, {(s.purchase_cost==0).sum()} at $0")
```