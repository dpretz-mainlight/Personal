---
name: "new-rental-received"
description: "Generates a formatted Excel report of new rental equipment received over the last 7 days from the Rental Advantage (mlidb) database. Use this skill whenever Dave asks for a new rental received report, new equipment received, new barcodes created, what new gear came in this week, new rental items, or any request involving newly received rental inventory from the last 7 days — even phrased casually like \"run the new received report\", \"what new rental equipment came in\", \"pull new items received\", \"new gear this week\", or \"new rental barcodes\". No input required beyond the request itself. Always use this skill for new-rental-equipment-received reporting tasks."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "new-rental-received".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/new-rental-received/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# New Rental Equipment Received Report

Generates a single-tab Excel report showing new rental barcodes created in the
last 7 days, broken out by warehouse (DE / NV / NJ), alongside the current total
active inventory at each warehouse for every item that received new units.

## Output Structure

Single worksheet named **"Week of MM-DD-YYYY"** (using the date 7 days before the
run date as the week-start reference).

**Columns:**

| Col | Header   | Content |
|-----|----------|---------|
| A   | Item     | `mli_items.description` |
| B   | New DE   | New barcodes created at DE in last 7 days |
| C   | New NV   | New barcodes created at NV in last 7 days |
| D   | New NJ   | New barcodes created at NJ in last 7 days |
| E   | *(sep)*  | Narrow empty separator column |
| F   | Total DE | Current active inventory at DE |
| G   | Total NV | Current active inventory at NV |
| H   | Total NJ | Current active inventory at NJ |
| I   | Total    | `=SUM(F:H)` formula — grand total active inventory |

**Formatting:** Dark navy header row with white bold text, alternating row shading
(light blue / white), green totals row with SUM formulas, separator column E is
~1 character wide with light grey fill. Matches the Used Items Shipped report style.

Cells showing zero new units are left blank (not "0") to keep the report clean.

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

Run the following SQL via the Rental Advantage DB connector (see **Database Access**
above). This single query returns one row per item that had new barcodes in the last
7 days, with pivoted columns for each site's new count and current inventory.

```sql
SELECT
    ic.title AS category,
    i.description AS item_description,
    SUM(CASE WHEN s.title = 'DE' AND b.created >= DATE_SUB(CURDATE(), INTERVAL 7 DAY) THEN 1 ELSE 0 END) AS new_DE,
    SUM(CASE WHEN s.title = 'NV' AND b.created >= DATE_SUB(CURDATE(), INTERVAL 7 DAY) THEN 1 ELSE 0 END) AS new_NV,
    SUM(CASE WHEN s.title = 'NJ' AND b.created >= DATE_SUB(CURDATE(), INTERVAL 7 DAY) THEN 1 ELSE 0 END) AS new_NJ,
    COALESCE(inv.total_DE, 0) AS total_DE,
    COALESCE(inv.total_NV, 0) AS total_NV,
    COALESCE(inv.total_NJ, 0) AS total_NJ
FROM mli_barcodes b
JOIN mli_items i ON i.id = b.item_id
JOIN mli_item_categories ic ON ic.id = i.item_category_id
JOIN mli_sites s ON s.id = b.site_id
LEFT JOIN (
    SELECT
        b2.item_id,
        SUM(CASE WHEN s2.title = 'DE' THEN 1 ELSE 0 END) AS total_DE,
        SUM(CASE WHEN s2.title = 'NV' THEN 1 ELSE 0 END) AS total_NV,
        SUM(CASE WHEN s2.title = 'NJ' THEN 1 ELSE 0 END) AS total_NJ
    FROM mli_barcodes b2
    JOIN mli_sites s2 ON s2.id = b2.site_id
    WHERE b2.is_active = 1
    GROUP BY b2.item_id
) inv ON inv.item_id = i.id
WHERE b.created >= DATE_SUB(CURDATE(), INTERVAL 7 DAY)
  AND b.is_active = 1
  AND ic.title NOT IN ('ACCESSORIES', 'CABLEACCESSORIES', 'CASE', 'HARDWARE', 'SKIDS')
GROUP BY ic.title, i.id, i.description, inv.total_DE, inv.total_NV, inv.total_NJ
ORDER BY ic.title, i.description
```

Final in-workbook sort is handled by the build script (natural sort on the
description so lengths sort numerically, e.g., 8' before 10' before 12').

**Key filters:**
- `b.created >= DATE_SUB(CURDATE(), INTERVAL 7 DAY)` — only items with new barcodes in last 7 days
- `b.is_active = 1` — only active barcodes
- Category exclusions: ACCESSORIES, CABLEACCESSORIES, CASE, HARDWARE, SKIDS

**Current Inventory** = count of ALL active barcodes (`is_active = 1`) at each site
for that item, regardless of when they were created. This provides context on how
the new units fit into the existing fleet.

If Dave explicitly asks to include any excluded categories, remove the relevant
entries from the `NOT IN` list for that run.

---

## Step 2 — Save Data to JSON

Save the query results to a temp file:

```python
import json

records = [...]  # results from Step 1

with open('/tmp/new_rental_received_data.json', 'w') as f:
    json.dump(records, f, default=str)
```

---

## Step 3 — Build the Excel Workbook

Generate the filename using today's date in `MM-DD-YYYY` format (zero-padded),
and resolve the output directory to the user's selected folder:

```python
import glob, os
from datetime import datetime
now = datetime.now()
filename = f"New Items Report {now.strftime('%m-%d-%Y')}.xlsx"
candidates = glob.glob('/sessions/*/mnt/Current Reports/')
output_dir = candidates[0] if candidates else '/tmp/'
output_path = os.path.join(output_dir, filename)
```

Then build the workbook using the bundled script:

```bash
python3 <skill_dir>/scripts/build_report.py \
  --data /tmp/new_rental_received_data.json \
  --output "<output_path from above>"
```

---

## Step 4 — Recalculate and Verify

```bash
.venv/bin/python tools/recalc.py "<output_path from Step 3>"
```

Confirm `total_errors` is 0 before delivering.

---

## Step 5 — Deliver

Move any previous versions from Current Reports to the Archive folder, then save
the new file:

```python
import glob, os, shutil

candidates_archive = glob.glob('/sessions/*/mnt/Archive/')
archive_dir = candidates_archive[0] if candidates_archive else '/tmp/'
os.makedirs(archive_dir, exist_ok=True)

# Use copy2 + remove instead of move to avoid cross-device link errors
for old in glob.glob(os.path.join(output_dir, 'New Items Report*.xlsx')):
    shutil.copy2(old, os.path.join(archive_dir, os.path.basename(old)))
    os.remove(old)

shutil.copy(f'/tmp/{filename}', output_path)
print(f"Saved to: {output_path}")
```

The Archive folder maps to `/Users/dpretz/Desktop/Claude/Archive` on the host.

Use `present_files` to share the file from `output_path`, followed by a one-line
summary: total new units received, count of line items, and breakdown by warehouse.

