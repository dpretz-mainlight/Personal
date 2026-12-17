---
name: po-barcode-receiving-report
description: "Barcode-level receiving report for any PO — every barcode created against it with the dollar value assigned on its creation transaction, as a formatted Excel workbook."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "po-barcode-receiving-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/po-barcode-receiving-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# PO Barcode Receiving Report

Given a PO number, produce an Excel workbook listing every barcode created against
that PO and the receiving value each barcode was assigned on its creation
transaction.

**Required input:** the PO number (e.g. `730570`). If Dave hasn't given one, ask —
do not guess or default.

---

## Output Structure

**Tab 1 — `PO <number>`**

- Red banner: `PO <number> — Barcodes Received With Value`
- PO header block: Vendor, PO Date, Description, Site, PO Status, PO Line Total,
  PO Grand Total, Barcodes With Value, Total Receiving Value, Report Run
- **Summary by Item Code**: Item Code | Item Description | Barcodes | Unit Receiving
  Value | Extended Value, with a TOTAL row
- **Barcode Detail**: Barcode | Item Code | Item Description | Receiving Value |
  Created (ET) | Site | Transaction ID, with a TOTAL row, frozen header, autofilter

**Tab 2 — `Zero-Dollar Barcodes`**

- Same detail columns for barcodes created at $0.00 (kit components billed as
  "(Included)" on the PO). Excluded from all totals.
- Bottom table: **Received PO Lines That Create No Barcodes** — lines with received
  quantity but no barcode records at all (non-serialized accessories: clamps,
  spigots, eye bolts, jumpers).

Styling matches the other RA report skills: Main Light red `B70013` banners/headers
with white Arial bold, `F5D5D7` zebra rows, `C6EFCE` totals, `D9D9D9` borders.

---

## Database Access

Run all SQL through the **Rental Advantage DB** connector — whichever connected MCP
tool named `mysql_query` reaches the `mlidb` database. Do not hardcode a
connector's tool name; UUIDs in tool names change on reinstall. The SQL parameter
may be `sql` or `query`; results come back either as a bare JSON array or as
`{columns, rows, rowCount}` — normalize to a list of row dicts. Retry once on a
connection/stale-socket error.

### Schema notes (verified 2026-08-31)

This is the **newer RA schema** — it does NOT match the tables some older skills
reference. Confirmed shapes:

- `mli_purchase_orders` — PK `id` is a **char(36) UUID**; `number` is varchar;
  vendor is `vendor_id` → `mli_contacts.id` (NOT `contact_id`); status is
  `status_id` (12 = Received, 15 = Returned/Paid); `purchase_order_type_id`
  1 = equipment.
- `mli_purchase_order_items` — the PO lines (NOT `mli_purchase_order_lines`);
  `purchase_order_id` is the PO UUID; `amount` is unit price (decimal 12,4),
  `amount_total` the extended line.
- `mli_item_transactions` — `purchase_order_id` is the PO **UUID**; `po_number` is
  usually NULL; `cost_per_unit` is the **receiving value assigned at creation**;
  type 1 = `ADJUST` (the creation/receipt transaction); `note` reads
  "Creating barcode <n>".
- `mli_item_transaction_barcodes` — join table `item_transaction_id` → `barcode_id`.
  **This is the authoritative barcode link** — the barcode number in the transaction
  `note` is hand-typed and is sometimes wrong. Also carries `book_value_amount`
  (monthly) and `book_value_amount_annual`.
- `mli_barcodes` — PK `id` is the **varchar barcode number**; `serialnum`,
  `site_id`, `is_active`.

---

## Step 1 — Resolve the PO

```sql
SELECT po.id AS po_uuid, po.number, po.date, po.description,
       po.status_id, po.purchase_order_type_id, po.site_id,
       s.title AS site, v.company AS vendor,
       po.amount_items, po.amount_total
FROM mli_purchase_orders po
LEFT JOIN mli_sites s    ON s.id = po.site_id
LEFT JOIN mli_contacts v ON v.id = po.vendor_id
WHERE po.number = '<PO_NUMBER>'
```

If zero rows: tell Dave the PO number isn't in RA and stop. If more than one row,
show him the candidates and ask which. Map `status_id` via
`mli_purchase_order_statuses` (3 Approved, 7 Submitted, 9 Shipped, 11 Part-Received,
12 Received, 15 Returned/Paid).

## Step 2 — PO Lines

```sql
SELECT poi.id AS po_item_id, poi.sort_order,
       i.title AS item_code, i.description AS item_desc,
       poi.description AS line_desc,
       poi.quantity, poi.quantity_received,
       poi.amount, poi.amount_total
FROM mli_purchase_order_items poi
LEFT JOIN mli_items i ON i.id = poi.item_id
WHERE poi.purchase_order_id = '<PO_UUID>' AND poi.is_active = 1
ORDER BY poi.sort_order
```

Used for the PO header context and to derive the **no-barcode lines** table in
Step 4. Ignore `LINEITEMNOTE` rows (they're free-text notes, not items).

## Step 3 — Barcodes + Receiving Values

```sql
SELECT itb.barcode_id,
       i.title       AS item_code,
       i.description AS item_desc,
       it.cost_per_unit AS receiving_value,
       it.created    AS trans_created,
       s.title       AS site,
       it.id         AS trans_id,
       b.serialnum,
       itb.book_value_amount        AS bv_monthly,
       itb.book_value_amount_annual AS bv_annual
FROM mli_item_transactions it
JOIN mli_item_transaction_barcodes itb ON itb.item_transaction_id = it.id
LEFT JOIN mli_items   i ON i.id = it.item_id
LEFT JOIN mli_barcodes b ON b.id = itb.barcode_id
LEFT JOIN mli_sites   s ON s.id = it.site_id
WHERE (it.purchase_order_id = '<PO_UUID>' OR it.po_number = '<PO_NUMBER>')
  AND it.is_active = 1 AND itb.is_active = 1
ORDER BY i.title, itb.barcode_id
```

Split the rows: `receiving_value > 0` → **tab 1**; `receiving_value <= 0` → **tab 2**.

Default columns are Barcode / Item Code / Item Description / Receiving Value /
Created (ET) / Site / Transaction ID. `serialnum`, `bv_monthly` and `bv_annual` are
pulled but not written unless Dave asks — add them as columns if he does.

## Step 4 — No-Barcode Lines

From Step 2, any line with `quantity_received > 0` whose `item_code` never appears
in the Step 3 results → the "Received PO Lines That Create No Barcodes" table
(item_code, description, qty_received, unit amount).

---

## Step 5 — Build the Workbook

Write the data to `/tmp/po_<number>_barcodes.json` in this shape:

```json
{
  "po": {"number":"","date":"","description":"","vendor":"","site":"",
          "status":"","amount_items":0,"amount_total":0},
  "dollar_rows": [[barcode, item_code, item_desc, value, created_utc, site, trans_id]],
  "zero_rows":   [[barcode, item_code, item_desc, value, created_utc, site, trans_id]],
  "no_barcode_lines": [[item_code, description, qty_received, unit_amount]]
}
```

Then write the builder below to `/tmp/build_po_barcode_report.py` and run:

```bash
pip install openpyxl --break-system-packages -q
python3 /tmp/build_po_barcode_report.py \
  --data /tmp/po_<number>_barcodes.json \
  --output "<reports-dir>/PO_<number>_Barcode_Receiving_<YYYY-MM-DD>.xlsx"
```

Timestamps from RA are **UTC** — the builder converts them to Eastern for display.

```python
#!/usr/bin/env python3
"""Build the PO Barcode Receiving Excel report."""
import argparse, json
from datetime import datetime
from zoneinfo import ZoneInfo
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

RED = "B70013"
TITLE_FILL = PatternFill("solid", fgColor=RED)
HDR_FILL   = PatternFill("solid", fgColor=RED)
SUB_FILL   = PatternFill("solid", fgColor="F5F5F5")
ALT_FILL   = PatternFill("solid", fgColor="F5D5D7")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
TOTALS_FILL= PatternFill("solid", fgColor="C6EFCE")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '"$"#,##0.00'
UTC = ZoneInfo("UTC"); ET = ZoneInfo("America/New_York")

DETAIL_COLS = [("Barcode",16),("Item Code",22),("Item Description",42),
               ("Receiving Value",18),("Created (ET)",20),("Site",8),
               ("Transaction ID",16)]

def font(bold=False, color="333333", size=11):
    return Font(name="Arial", bold=bold, color=color, size=size)

def to_et(ts):
    if not ts: return ""
    ts = str(ts).replace("T"," ").replace("Z","").split(".")[0]
    return datetime.strptime(ts, "%Y-%m-%d %H:%M:%S").replace(tzinfo=UTC)\
                   .astimezone(ET).strftime("%m/%d/%Y %I:%M %p")

def banner(ws, row, text, width):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=width)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = TITLE_FILL; c.font = font(True, "FFFFFF", 14)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26
    return row + 1

def kv(ws, row, label, value, number_format=None):
    a = ws.cell(row=row, column=1, value=label)
    a.font = font(True); a.fill = SUB_FILL; a.border = BORDER
    b = ws.cell(row=row, column=2, value=value); b.font = font(); b.border = BORDER
    b.alignment = Alignment(horizontal="left")
    if number_format:
        b.number_format = number_format
        b.alignment = Alignment(horizontal="right")
    return row + 1

def write_table(ws, row, columns, rows, money_cols=(), totals_label=None,
                totals_col=None, zebra=True):
    for i, (title, _w) in enumerate(columns, start=1):
        c = ws.cell(row=row, column=i, value=title)
        c.fill = HDR_FILL; c.font = font(True, "FFFFFF"); c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22
    header_row = row; row += 1; first_data = row
    for n, data in enumerate(rows):
        fill = ALT_FILL if (zebra and n % 2) else WHITE_FILL
        for i, val in enumerate(data, start=1):
            c = ws.cell(row=row, column=i, value=val)
            c.fill = fill; c.font = font(); c.border = BORDER
            if i in money_cols:
                c.number_format = MONEY
                c.alignment = Alignment(horizontal="right")
            elif i == 1:
                c.alignment = Alignment(horizontal="left")
        row += 1
    last_data = row - 1
    if totals_label and rows:
        c = ws.cell(row=row, column=1, value=totals_label)
        c.font = font(True); c.fill = TOTALS_FILL; c.border = BORDER
        for i in range(2, len(columns) + 1):
            c = ws.cell(row=row, column=i)
            c.fill = TOTALS_FILL; c.border = BORDER; c.font = font(True)
        if totals_col:
            col = get_column_letter(totals_col)
            t = ws.cell(row=row, column=totals_col,
                        value=f"=SUM({col}{first_data}:{col}{last_data})")
            t.number_format = MONEY; t.font = font(True)
            t.fill = TOTALS_FILL; t.border = BORDER
            t.alignment = Alignment(horizontal="right")
        row += 1
    return row, header_row, first_data, last_data

def set_widths(ws, columns):
    for i, (_t, w) in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def build(data, output):
    po = data["po"]; dollar = data["dollar_rows"]
    zero = data.get("zero_rows", []); nb = data.get("no_barcode_lines", [])
    wb = Workbook(); ws = wb.active; ws.title = f"PO {po['number']}"
    ncols = len(DETAIL_COLS); set_widths(ws, DETAIL_COLS)
    r = banner(ws, 1, f"PO {po['number']} — Barcodes Received With Value", ncols) + 1
    r = kv(ws, r, "Vendor", po.get("vendor", ""))
    r = kv(ws, r, "PO Date", po.get("date", ""))
    r = kv(ws, r, "Description", po.get("description", ""))
    r = kv(ws, r, "Site", po.get("site", ""))
    r = kv(ws, r, "PO Status", po.get("status", ""))
    r = kv(ws, r, "PO Line Total", po.get("amount_items"), MONEY)
    r = kv(ws, r, "PO Grand Total", po.get("amount_total"), MONEY)
    r = kv(ws, r, "Barcodes With Value", len(dollar))
    r = kv(ws, r, "Total Receiving Value", round(sum(x[3] for x in dollar), 2), MONEY)
    r = kv(ws, r, "Report Run", datetime.now(ET).strftime("%m/%d/%Y %I:%M %p ET")) + 1
    rollup = {}
    for bc, code, desc, val, *_ in dollar:
        rollup[(code, desc, val)] = rollup.get((code, desc, val), 0) + 1
    rollup_rows = [[c_, d_, n, v_, round(n * v_, 2)]
                   for (c_, d_, v_), n in sorted(rollup.items())]
    rollup_cols = [("Item Code",22),("Item Description",42),("Barcodes",12),
                   ("Unit Receiving Value",20),("Extended Value",18)]
    r = banner(ws, r, "Summary by Item Code", ncols)
    r, _h, _f, _l = write_table(ws, r, rollup_cols, rollup_rows, money_cols=(4,5),
                                totals_label="TOTAL", totals_col=5, zebra=False)
    r += 1
    r = banner(ws, r, "Barcode Detail", ncols)
    detail_rows = [[bc, code, desc, val, to_et(ts), site, tid]
                   for bc, code, desc, val, ts, site, tid in dollar]
    r, hdr, first, last = write_table(ws, r, DETAIL_COLS, detail_rows,
                                      money_cols=(4,), totals_label="TOTAL", totals_col=4)
    ws.freeze_panes = ws.cell(row=hdr + 1, column=1)
    ws.auto_filter.ref = f"A{hdr}:{get_column_letter(ncols)}{last}"

    ws2 = wb.create_sheet("Zero-Dollar Barcodes"); set_widths(ws2, DETAIL_COLS)
    r = banner(ws2, 1, f"PO {po['number']} — Barcodes Received At $0.00 (excluded from totals)", ncols) + 1
    ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    c = ws2.cell(row=r, column=1, value=("These barcodes were created against this PO with no dollar "
         "value assigned — typically kit components billed as \"(Included)\" on the PO. They "
         "carry no receiving value and are not counted in the report totals."))
    c.font = font(size=10, color="555555")
    c.alignment = Alignment(wrap_text=True, vertical="top")
    ws2.row_dimensions[r].height = 32; r += 2
    zero_rows = [[bc, code, desc, val, to_et(ts), site, tid]
                 for bc, code, desc, val, ts, site, tid in zero]
    r, hdr2, _f2, last2 = write_table(ws2, r, DETAIL_COLS, zero_rows, money_cols=(4,))
    if zero_rows:
        ws2.freeze_panes = ws2.cell(row=hdr2 + 1, column=1)
        ws2.auto_filter.ref = f"A{hdr2}:{get_column_letter(ncols)}{last2}"
    r += 1
    if nb:
        r = banner(ws2, r, "Received PO Lines That Create No Barcodes", ncols)
        write_table(ws2, r, [("Item Code",22),("Description",42),
                             ("Qty Received",14),("Unit Amount",14)],
                    nb, money_cols=(4,), zebra=False)
    wb.save(output)
    print(f"wrote {output}  ({len(dollar)} valued barcodes, {len(zero)} zero-dollar)")

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", required=True)
    ap.add_argument("--output", required=True)
    a = ap.parse_args()
    build(json.load(open(a.data)), a.output)
```

---

## Step 6 — Archive and Save

Per Dave's standing rules: move any existing `PO_<number>_Barcode_Receiving*.xlsx`
to `~/claude/Archive` first, then save the new file to `~/claude/Current Reports`.
If that folder isn't reachable in the current session, build to `/tmp` and deliver
the file in the conversation, and say so.

Filename: `PO_<number>_Barcode_Receiving_<YYYY-MM-DD>.xlsx`

---

## Step 7 — Verify Before Reporting

Always run these checks and mention anything that fails:

1. **Count check** — valued barcodes per item code vs. `quantity_received` on that
   PO line. A shortfall means units were received but never barcoded.
2. **Dollar check** — sum of receiving values vs. the line `amount_total`. Small
   gaps are per-unit rounding (`amount` is 4-decimal, `cost_per_unit` is 2). A gap
   larger than `0.01 × barcode count` is a real discrepancy — flag it.
3. **Typo check** — RA lets a receiver hand-key the barcode number; bad entries show
   up as digits appended to `mli_barcodes.serialnum`, e.g. `038-1061901 (10320320300)`.
   Scan `serialnum` for a trailing parenthetical and report those barcodes so they
   can be cleaned up.
4. **Gap check** — note any break in an otherwise contiguous barcode run.

Report the headline numbers in chat (PO, vendor, barcode count, total receiving
value, barcode range) alongside the file — don't just hand over the workbook.