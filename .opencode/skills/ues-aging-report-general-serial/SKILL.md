---
name: "ues-aging-report-general-serial"
description: "Preferred version of the base UES aging report: use whenever Dave asks for a base aging, UES aging, or used (sale) aging report. Same RA 11-column export, with Serial Number as General text and a Case column."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "ues-aging-report-general-serial".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/ues-aging-report-general-serial/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# UES Aging Report (General Serial + Current Case column + Unshipped Used Sale highlight + UESCONFIRMED and Long-Term side tabs)

This is Dave's preferred version of the `base-ues-aging-report` skill. Use it INSTEAD of that skill for any base aging / UES aging / used (sale) aging request. It follows the original workflow exactly, plus these additions that run after the workbook is built: (1) the Serial Number column is a General-format text field, (2) a new **Current Case** column (L) shows the case from the current test tag, only for barcodes whose Status is "Tested", (3) any barcode currently scanned onto an **unshipped Used Sale order** shows that order number, "UES" in Returns, and the whole row in red, and (4) a final **side-tab step** moves those red rows onto an `ITEMCODE-UESCONFIRMED` tab (all UESCONFIRMED tabs sit at the far right of the workbook) and moves any line on a **long-term order** onto an `ITEMCODE-LNGTRM` tab, so neither appears on the main item tab.

## How to run

1. Load the `base-ues-aging-report` skill (installed alongside this one) and follow its workflow unchanged: resolve the item by exact `mli_items.title`, pull data with `scripts/query.sql` in 500-row keyset-paginated batches, build with its unmodified `scripts/build_report.py` (it lives in the BASE skill's `scripts/` folder, not in this skill's folder). Do not alter the rounding or BV logic. If the skill cannot be loaded, locate its scripts with `find / -type d -path '*base-ues-aging-report/scripts' 2>/dev/null`.
2. Notes carried over: `mli_items` has no `itemcode` column (`title` is the item code); exclude case/accessory items that share the search term (e.g. 4UNITSTRIKEM, 6UNITSTRIKEM); oversized MCP results are saved to a file, so parse it with Python (JSON object with a `rows` key, or a list whose first element's `text` field holds the JSON string). The builder and the serial fix read a BARE LIST of row objects, so unwrap `rows` before saving the data file. For multi-item requests, build one workbook per item (title each sheet with the item code), run steps 3 and 4 on each, then copy the sheets into one workbook (values, styles, widths, freeze panes, autofilter) and run steps 5 and 6 on the combined workbook (the scripts handle every sheet).

   **Sales-order requests ("run the report for SO 229804" / "the item codes on sales order 229830"):** find the order with `mli_orders.sale_invoice_number = '<number>'` (that is the sales/used-sale number Dave quotes; `mli_orders.id` is different and `rental_contract_number` is NULL for sales), then take its line items from `mli_order_sale_items` joined to `mli_items` (distinct `title`s, `is_active = 1`). Run the report for EVERY item code on the order that has active barcodes (skip boxes, pallets, cords and other no-barcode lines) and pool them into one workbook with one tab per item code, in the order the items appear on the order. Always pull fresh data for the run (the date or statuses may have changed since an earlier pull of the same item).
3. **Serial Number fix (REQUIRED, after every build):** the builder writes serials as numbers, so 16+ digit serials (e.g. Chauvet 030117990122003529) show in scientific notation and lose precision. Post-process the built xlsx so column C holds the raw serial text with the General format:

```python
import json, sys
from openpyxl import load_workbook
data_path, xlsx = sys.argv[1], sys.argv[2]   # the JSON given to the builder, and the built xlsx
serial = {str(r['barcode']): r['serialnum'] for r in json.load(open(data_path))}
wb = load_workbook(xlsx); ws = wb.active
for row in ws.iter_rows(min_row=2):
    raw = serial.get(str(row[0].value))      # column A = Barcode
    s = None if raw is None else str(raw).strip()
    row[2].value = s or None                 # column C = Serial Number (empty serials stay empty)
    row[2].number_format = 'General'
wb.save(xlsx)
```

   Verify column C has no numeric cells. Serials are kept verbatim (the old "(12345)" -> -12345 conversion no longer applies).

4. **Current Case column (REQUIRED, after the serial fix):** add a column L headed `Current Case`, to the right of Purchase Cost.

   **Rule (confirmed with Dave): the column carries information ONLY for barcodes whose Status (column H) is "Tested", i.e. whose latest event is the test.** For every other status (Shipped, Returned, Repairing, Repaired, Created) the cell is left blank. In particular, once a barcode is scanned out to an order it must show no case (it will be Shipped). For a Tested barcode, show the barcode of the case on its current test tag.

   **Run the case query IMMEDIATELY after the main query, in the same pass, never from an older pull.** Status and case must come from the same moment. (Bug found 10/13/2026: barcode 10571857 was tested and then scanned to order 184125 minutes later. The status data was older than the case lookup, so the report showed a case on a unit that was already on an order.) If a fixture's main data is reused or re-built later, re-run both queries. The case query below also excludes any barcode with an active scan-out or scan-in newer than its latest test, as a second safeguard.

   Definitions: a "test tag" is a `mli_testings` record; its case is the container pack on it (`mli_testings.container_pack_id` -> `mli_container_packs.barcode_id` = the case's own barcode; `mli_container_packs.item_id` = the case item, e.g. 4UNITSTRIKEM). The **current** test tag is the barcode's most recent test: the latest active `mli_tested_items` row for the barcode (highest id). If that test has no container pack, leave the cell blank (do NOT fall back to an older test). Some packs are item TESTTAG (id 8452, "Test Tag Container", used for cables and breakouts) with `barcode_id` NULL; they are not physical cases, so the cell stays blank. Show the case barcode only, as General-format text.

   Run once per fixture item (separate from the main query; do not edit the canonical SQL), substituting `{item_id}` (several items can share one run with `b.item_id IN (...)`); it returns only barcodes currently sitting on a test tag, so the result is small (parse an oversized result file as in step 2; if the tool returns rows inline, write them to a JSON file `{"rows": [...]}` before running the script; an empty result is `{"rows": []}`):

```sql
SELECT ti.barcode_id AS barcode, ti.testing_id, t.is_closed, t.container_pack_id,
       cp.barcode_id AS case_barcode, cp.item_id AS case_item_id
FROM mli_tested_items ti
JOIN mli_testings t ON t.id = ti.testing_id
JOIN mli_barcodes b ON b.id = ti.barcode_id
LEFT JOIN mli_container_packs cp ON cp.id = t.container_pack_id
WHERE b.item_id = {item_id} AND b.is_active = 1
  AND ti.is_active = 1 AND t.is_active = 1
  AND ti.id = (
    SELECT MAX(ti2.id) FROM mli_tested_items ti2
    JOIN mli_testings t2 ON t2.id = ti2.testing_id
    WHERE ti2.barcode_id = ti.barcode_id AND ti2.is_active = 1 AND t2.is_active = 1
  )
  AND NOT EXISTS (SELECT 1 FROM mli_scan_outs so
                  WHERE so.barcode_id = ti.barcode_id AND so.is_active = 1 AND so.created > ti.created)
  AND NOT EXISTS (SELECT 1 FROM mli_scan_ins si
                  WHERE si.barcode_id = ti.barcode_id AND si.is_active = 1 AND si.created > ti.created)
ORDER BY ti.barcode_id;
```

   Then add the column (case_json = the saved query result, xlsx = the built workbook):

```python
import json, sys, copy
from openpyxl import load_workbook
case_json, xlsx = sys.argv[1], sys.argv[2]
d = json.load(open(case_json))
rows = d['rows'] if isinstance(d, dict) else json.loads(d[0]['text'])
case = {str(r['barcode']): r['case_barcode'] for r in rows}
wb = load_workbook(xlsx); ws = wb.active
h = ws.cell(row=1, column=11)
c = ws.cell(row=1, column=12, value='Current Case')
c.font = copy.copy(h.font); c.fill = copy.copy(h.fill)
c.alignment = copy.copy(h.alignment); c.border = copy.copy(h.border)
ws.column_dimensions['L'].width = 16
for r in range(2, ws.max_row + 1):
    status = ws.cell(row=r, column=8).value          # column H = Status
    v = case.get(str(ws.cell(row=r, column=1).value)) if status == 'Tested' else None
    cell = ws.cell(row=r, column=12)
    cell.value = str(v) if v else None
    cell.number_format = 'General'
wb.save(xlsx)
```

   Verify: no non-Tested row has a value in column L. Mention in the summary how many Tested barcodes had a case filled in.

5. **Unshipped Used Sale highlight (REQUIRED, run on the finished workbook, after the serial fix and case column):** (confirmed with Dave 10/14/2026)

   **Rule:** if a barcode is currently scanned onto an UNSHIPPED Used Sale order, then (a) the **Order** column (D) shows that used sale's order number, (b) the **Returns** column (E) shows the text `UES`, and (c) the WHOLE row (columns A through L) gets red fill `FFC7CE` with dark-red font `9C0006` (Excel's "Bad" style, matching row 23 of the sheet Dave marked up). The Status column is NOT changed (it still reads Shipped, from the scan-out). This overrides the builder's normal behavior of showing Order/Returns only for Shipped barcodes. Dave may also hand-color rows green (`C6EFCE`) in his own copies; that is his own marking, the report never generates green. These red rows do not stay on the main tab: step 6 moves them to the UESCONFIRMED tab, keeping the red formatting.

   Definitions: a Used Sale is `mli_orders.order_type_id = 9` (USED). The number Dave quotes is `mli_orders.sale_invoice_number` (e.g. 229684); `rental_contract_number` is NULL for these, which is why the base query leaves Order blank for them. "Unshipped" means `order_status_id` is NOT in (1 CANCELED, 2 CLOSED, 8 RETURNED, 9 SHIPPED, 11 SHIP-RET); in practice the live statuses are 12 PART-STAGED and 13 STAGED. The barcode counts only if that order holds its latest active scan-out and there is no later active scan-in. Used sales that are already SHIPPED (status 9) are NOT flagged. A used sale that is only CONFIRMED (status 3) with nothing scanned yet flags nothing, so zero flagged rows is a normal result.

   Run this query in the same pass as the main and case queries (substitute the item ids; several items can share one run with `IN (...)`):

```sql
SELECT b.item_id, so.barcode_id AS barcode, o.id AS order_id, o.sale_invoice_number AS used_so,
       o.order_status_id, o.name, so.created
FROM mli_scan_outs so
JOIN mli_orders o ON o.id = so.order_id
JOIN mli_barcodes b ON b.id = so.barcode_id
WHERE b.item_id = {item_id} AND b.is_active = 1 AND so.is_active = 1
  AND o.order_type_id = 9 AND o.order_status_id NOT IN (1,2,8,9,11)
  AND so.created = (SELECT MAX(so2.created) FROM mli_scan_outs so2
                    WHERE so2.barcode_id = so.barcode_id AND so2.is_active = 1)
  AND NOT EXISTS (SELECT 1 FROM mli_scan_ins si
                  WHERE si.barcode_id = so.barcode_id AND si.is_active = 1 AND si.created > so.created)
ORDER BY b.item_id, so.barcode_id;
```

   Save the result as JSON (`{"rows": [...]}`, or the raw tool output; an empty result is `{"rows": []}`) and apply it to the workbook. The script runs on EVERY sheet, so run it once on a combined multi-tab workbook:

```python
import json, sys, copy
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
js, xlsx = sys.argv[1], sys.argv[2]
d = json.load(open(js)); rows = d['rows'] if isinstance(d, dict) else json.loads(d[0]['text'])
so = {str(r['barcode']): str(r['used_so']) for r in rows}
RED = PatternFill(fill_type='solid', fgColor='FFFFC7CE', bgColor='FFFFC7CE')
wb = load_workbook(xlsx); hit = 0
for ws in wb:
    for r in range(2, ws.max_row + 1):
        bc = str(ws.cell(r, 1).value)
        if bc not in so: continue
        v = so[bc]
        ws.cell(r, 4).value = int(v) if v.isdigit() else v
        ws.cell(r, 4).number_format = 'General'
        ws.cell(r, 5).value = 'UES'
        ws.cell(r, 5).number_format = 'General'
        for c in range(1, 13):
            cell = ws.cell(r, c)
            f = copy.copy(cell.font); f.color = 'FF9C0006'
            cell.font = f; cell.fill = copy.copy(RED)
        hit += 1
wb.save(xlsx); print('used-sale rows flagged:', hit, 'of', len(so))
```

   Verify: every barcode in the query result was flagged; each flagged row has Order = the used sale number, Returns = UES, red fill and red font on A:L. Report how many rows were flagged and which used sale order(s) they sit on. If a flagged row's Status is not Shipped, mention it to Dave.

6. **Side tabs: UESCONFIRMED and LNGTRM (REQUIRED, run LAST on the finished workbook, after the used-sale highlight):** (UESCONFIRMED confirmed with Dave 10/22/2026, with all UESCONFIRMED tabs at the far right confirmed the same day; long-term split confirmed 10/20/2026 with NO end date, it stays in force until Dave removes it; the 180642 order runs through 2027)

   **Rule A, UESCONFIRMED:** every row filled red in step 5 (Returns = `UES`, i.e. a barcode already scanned to an unshipped used sale) is MOVED OFF the main item tab onto a tab named `ITEMCODE-UESCONFIRMED` (the item code is the main tab's name, e.g. `ETCLUSTR3-UESCONFIRMED`). The red formatting and the used-sale order number in column D are KEPT on that tab, so it reads as the list of units already committed to a used sale. **All UESCONFIRMED tabs are placed at the FAR RIGHT of the workbook**, after every main tab and every LNGTRM tab, in the same item order as the main tabs (so a 3-item workbook reads: ITEM1, ITEM2, ITEM3, ITEM1-UESCONFIRMED, ITEM2-UESCONFIRMED, ITEM3-UESCONFIRMED).

   **Rule B, LNGTRM:** any line whose **Order column (D)** equals one of the long-term order numbers below is MOVED OFF the main item tab onto a tab named `ITEMCODE-LNGTRM` (e.g. `CHAVCOLORSTRIKEM-LNGTRM`), placed immediately after its main tab. Match on the value shown in column D, which is the **rental contract number** (`mli_orders.rental_contract_number`), NOT the internal `mli_orders.id` (for 178580 the internal id is 181514). Column D is only filled while a barcode's latest event is its scan-out to that order, so a unit that has since been returned, tested or repaired no longer shows the order and STAYS on the main tab. This is intended.

   **Current long-term orders (add new numbers to this list and to `LONGTERM` in the script, nothing else changes):**

   - 166439: 24-26 Season Lighting Rig Rental Version 2
   - 178580: Rollover/Hold #228155
   - 180642: Nets Only 26-27 Season Lighting Rig Rental (pencil when added; it matches nothing until units are scanned out)

   **Both rules:** each side tab gets the header row plus the matching lines only, with the same columns, formats, widths and freeze panes as the main tab. Those lines must NOT also appear on the main tab, so the main tab's row count, site counts and status counts exclude them. A side tab is created only for item codes that have at least one matching line (no empty tabs). A row can never match both rules (step 5 overwrites column D with the used sale number). Excel caps tab names at 31 characters, so the script trims the item-code part and always keeps the suffix (e.g. QUIKSPOTCHARGINGPLATE becomes QUIKSPOTCHARGINGPLA-UESCONFIRMED). For a SINGLE-item workbook the builder's one tab is titled `export-2`; pass the item code as the second argument and the script renames that tab to the item code (do this even if nothing moves, so the tab name is consistent). The script runs on every sheet, so run it once on the combined workbook.

```python
"""Usage: split_tabs.py workbook.xlsx [ITEMCODE]"""
import sys, copy
from openpyxl import load_workbook
LONGTERM = {'166439', '178580', '180642'}   # add order numbers here (no end date)
SUFFIXES = ('-LNGTRM', '-UESCONFIRMED')
xlsx = sys.argv[1]
wb = load_workbook(xlsx)
if len(wb.sheetnames) == 1 and wb.active.title == 'export-2' and len(sys.argv) > 2:
    wb.active.title = sys.argv[2]
def cp(src, dst):
    if src.has_style:
        dst.font = copy.copy(src.font); dst.fill = copy.copy(src.fill); dst.border = copy.copy(src.border)
        dst.alignment = copy.copy(src.alignment); dst.number_format = src.number_format
def title(code, suf): return code[:31 - len(suf)] + suf
def make_tab(ws, rows, suf, pos=None):
    ncol = max(12, ws.max_column)
    new = wb.create_sheet(title(ws.title, suf), pos)   # pos=None appends at the far right
    for c in range(1, ncol + 1):
        cp(ws.cell(1, c), new.cell(1, c)); new.cell(1, c).value = ws.cell(1, c).value
    for i, r in enumerate(rows, start=2):
        for c in range(1, ncol + 1):
            s = ws.cell(r, c); d = new.cell(i, c); d.value = s.value; cp(s, d)
    for col, dim in ws.column_dimensions.items(): new.column_dimensions[col].width = dim.width
    new.freeze_panes = ws.freeze_panes
    if ws.auto_filter.ref: new.auto_filter.ref = 'A1:L%d' % max(new.max_row, 2)
    return new
moved = {'LNGTRM': 0, 'UESCONFIRMED': 0}
for ws in list(wb.worksheets):
    if ws.title.endswith(SUFFIXES): continue
    ues = [r for r in range(2, ws.max_row + 1) if ws.cell(r, 5).value == 'UES']
    lt = [r for r in range(2, ws.max_row + 1) if r not in ues and str(ws.cell(r, 4).value).strip() in LONGTERM]
    if not ues and not lt: continue
    if lt:
        make_tab(ws, lt, '-LNGTRM', wb.worksheets.index(ws) + 1); moved['LNGTRM'] += len(lt)
    if ues:
        make_tab(ws, ues, '-UESCONFIRMED'); moved['UESCONFIRMED'] += len(ues)   # appended at the far right
    for r in sorted(lt + ues, reverse=True): ws.delete_rows(r)
    if ws.auto_filter.ref: ws.auto_filter.ref = 'A1:L%d' % max(ws.max_row, 2)
    print('%s: %d long-term, %d UES-confirmed moved (main now %d rows)' % (ws.title, len(lt), len(ues), ws.max_row - 1))
wb.save(xlsx); print('moved:', moved)
```

   Verify: no main tab has a red row or a long-term order number in column D; every UESCONFIRMED tab holds only red rows (Returns = UES) and every LNGTRM tab only long-term order numbers; main rows + side-tab rows = the original row count for that item; print `wb.sheetnames` and confirm every UESCONFIRMED tab is at the far right. In the summary, report the MAIN-tab counts (rows, sites, statuses) AND how many lines were moved to each side tab per item, with the used sale order number(s) for UESCONFIRMED and the long-term order numbers for LNGTRM.

7. **File name, archive, deliver.** (File-name rule confirmed with Dave 10/15/2026.) For a SALES-ORDER request, the file name is JUST the six-digit sales order number: `229804.xlsx`. No description, no suffix. For a request by fixture or item name (no sales order given), keep naming it from the item description (strip a trailing apostrophe). Archive any same-named file in the Aging Reports folder to Archive (timestamp suffix) before saving the new one, save to the Aging Reports folder, and give a one-line summary with row count, sites, and status counts computed from the data (main tab counts, plus the number of lines moved to the UESCONFIRMED and LNGTRM tabs).