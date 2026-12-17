---
name: "used-shipped-report"
description: "Generates a formatted Excel report of used items shipped over the last 7 days from the Rental Advantage (mlidb) database. Use this skill whenever Dave asks for a used shipped report, used items shipped, what used gear shipped this week, used sales shipped, used shipments, or any request involving used sale orders (order type USED, status SHIPPED) from the last 7 days — even phrased casually like \"run the used shipped report\", \"what used items went out this week\", \"pull used shipments\", or \"used sales that shipped\". No input required beyond the request itself. Always use this skill for used-items-shipped reporting tasks."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "used-shipped-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/used-shipped-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Used Items Shipped Report

Generates a multi-tab formatted Excel report of used items shipped in the last
7 days from Rental Advantage. Each warehouse gets its own tab, plus a consolidated
summary tab. Current inventory at each warehouse is included for every line item.

## Output Structure

- **Tab 1 — Summary:** All warehouses combined, sorted by category → item code → warehouse. Columns: Category, Item Code, Item Description, Warehouse, Qty Shipped, Current Inventory. Totals row at bottom.
- **Tab 2+ — Per-warehouse tabs (DE / NJ / NV):** Same data filtered to that warehouse (Warehouse column omitted since it's implicit). Tabs only created for warehouses that actually appear in the data.

**Current Inventory** = count of active barcodes (`mli_barcodes.is_active = 1`) at that warehouse for that item, independent of rental/repair status.

---

## Database Access

Run all SQL in this skill through the **Rental Advantage DB** connector — that is,
whichever connected MCP tool named `mysql_query` reaches the `mlidb` database.

**Do not hardcode a specific connector's tool name.** Connector tool names may
contain install-specific UUIDs (e.g. `mcp__<uuid>__mysql_query`) that change if the
connector is reinstalled or redeployed, which would silently break this skill.
Resolve the tool at run time instead.

Notes on portability between RA database connectors:

- The SQL parameter may be named either `sql` or `query` depending on the connector.
- Results come back either as a bare JSON array of row objects, or as
  `{columns, rows, rowCount}`. Normalize to a list of row dicts before processing.
- Some connectors gate `SHOW ...` statements behind a SQL parser. Prefer
  `performance_schema.global_variables` / `information_schema` equivalents, which
  work everywhere.

If more than one RA database connector is connected, use whichever responds. If a
query fails with a connection or stale-socket error, retry once before reporting
failure — the pooled connection may have been closed server-side after an idle period.

---

## Step 1 — Query the Database

Run the following SQL via the Rental Advantage DB connector (see **Database Access** above):

```sql
SELECT
    ic.title AS category,
    i.title AS item_code,
    i.description AS item_description,
    s.title AS warehouse,
    s.description AS warehouse_name,
    SUM(osi.quantity) AS qty_shipped,
    COALESCE(inv.current_inventory, 0) AS current_inventory
FROM mli_orders o
JOIN mli_order_sale_items osi ON osi.order_id = o.id AND osi.is_active = 1
JOIN mli_items i ON i.id = osi.item_id
JOIN mli_item_categories ic ON ic.id = i.item_category_id
JOIN mli_sites s ON s.id = o.site_id
LEFT JOIN (
    SELECT item_id, site_id, COUNT(*) AS current_inventory
    FROM mli_barcodes
    WHERE is_active = 1
    GROUP BY item_id, site_id
) inv ON inv.item_id = i.id AND inv.site_id = o.site_id
WHERE o.order_type_id = 9
  AND o.order_status_id = 9
  AND o.date_sales_ship >= CONVERT_TZ(
        DATE_ADD(
            DATE_SUB(CURDATE(), INTERVAL WEEKDAY(CURDATE()) + 7 DAY),
            INTERVAL 1 SECOND
        ), 'America/New_York', 'UTC')
  AND o.date_sales_ship < CONVERT_TZ(
        DATE_ADD(
            DATE_SUB(CURDATE(), INTERVAL WEEKDAY(CURDATE()) + 1 DAY),
            INTERVAL 1 DAY
        ), 'America/New_York', 'UTC')
  AND ic.title NOT IN ('ACCESSORIES', 'CABLEACCESSORIES', 'CASE', 'HARDWARE', 'SKIDS')
  AND i.title NOT IN ('BLANKBLANK', 'IECCORD')
  AND i.title NOT LIKE '%KIT'
  AND (i.description IS NULL OR i.description NOT LIKE '%Hand Count%')
GROUP BY ic.title, i.id, i.title, i.description, o.site_id, s.title, s.description, inv.current_inventory
ORDER BY ic.title, i.description, s.title
```

**Key filters:**
- `order_type_id = 9` → USED sale orders only
- `order_status_id = 9` → SHIPPED status only
- `date_sales_ship` range → previous full calendar week, Monday 12:01am through Sunday 11:59pm Eastern Time. The CONVERT_TZ calls handle EST/EDT automatically. Example: if today is Monday April 13, the window is April 6 12:01am ET – April 12 11:59pm ET.
- `ic.title NOT IN (...)` → excludes packaging/hardware categories by default (see below)

**Default category exclusions:** The following categories are excluded from every standard run: ACCESSORIES, CABLEACCESSORIES, CASE, HARDWARE, SKIDS. If Dave explicitly asks to include any of these, remove the relevant entries from the `NOT IN` list for that run.

**Default item code exclusions:** The following item codes are always excluded: BLANKBLANK (placeholder), IECCORD (Standard Power Cord). Any item code ending in "KIT" is also always excluded (these are bundled kit items, not individual trackable units). Do not include these unless Dave explicitly asks.

**Default description exclusions:** Any item whose description contains "Hand Count" is always excluded (these are hand-counted commodity items not worth tracking individually).

**Grouping logic:** Each unique combination of item + warehouse becomes one row, with quantities summed across all orders. The same item code appearing at two different warehouses produces two separate rows (intended).

> If the result set is very large and hits the MCP token limit, save the raw
> JSON to `/tmp/used_shipped_data.json` and read it back with Python.

---

## Step 2 — Save Data to JSON

Save the query results to a temp file:

```python
import json

records = [... ]  # results from Step 1

with open('/tmp/used_shipped_data.json', 'w') as f:
    json.dump(records, f, default=str)
```

---

## Step 3 — Build the Excel Workbook

Generate the filename using today's date in `M-D-YYYY` format (no leading zeros), and resolve the output directory to the user's selected folder:

```python
import glob, os
from datetime import datetime
now = datetime.now()
filename = f"Used Items Shipped {now.month}-{now.day}-{now.year}.xlsx"
candidates = glob.glob('/sessions/*/mnt/Current Reports/')
output_dir = candidates[0] if candidates else '/tmp/'
output_path = os.path.join(output_dir, filename)
```

Then build the workbook using the bundled script:

```bash
python3 <skill_dir>/scripts/build_report.py \
  --data /tmp/used_shipped_data.json \
  --output "<output_path from above>"
```

The script handles all formatting automatically:
- Dark navy header row with white bold text
- Alternating row shading (white / light blue)
- Summary tab sorted by: category → item description → warehouse
- Per-warehouse tabs for each warehouse found in the data
- TOTALS row with SUM formulas at the bottom of each tab
- Report generation timestamp in the subtitle banner

---

## Step 4 — Recalculate and Verify

```bash
.venv/bin/python tools/recalc.py "<output_path from Step 3>"
```

Confirm `total_errors` is 0 before delivering.

---

## Step 5 — Deliver

Move any previous versions from Current Reports to the Archive folder, then save the new file:

```python
import glob, os, shutil

candidates_archive = glob.glob('/sessions/*/mnt/Archive/')
archive_dir = candidates_archive[0] if candidates_archive else os.path.join(output_dir, 'Archive')
os.makedirs(archive_dir, exist_ok=True)

for old in glob.glob(os.path.join(output_dir, 'Used Items Shipped*.xlsx')):
    shutil.move(old, os.path.join(archive_dir, os.path.basename(old)))

shutil.copy(f'/tmp/{filename}', output_path)
print(f"Saved to: {output_path}")
```

Use `present_files` to share the file from `output_path`, followed by a one-line summary: total units shipped, count of line items, and breakdown by warehouse.

---

## Column Reference

| Column | Source |
|---|---|
| Category | `mli_item_categories.title` |
| Item Code | `mli_items.title` |
| Item Description | `mli_items.description` |
| Warehouse | `mli_sites.title` (order's site) |
| Qty Shipped | `SUM(mli_order_sale_items.quantity)` |
| Current Inventory | `COUNT(mli_barcodes)` where `is_active = 1` at that site |

