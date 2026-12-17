---
name: "repair-orders-report"
description: "Generates a formatted Excel open repair orders report from the Rental Advantage (mlidb) database. Use this skill whenever Dave asks for a repair order report, open repairs report, repairs by site, what's in repair, units in repair, or any request involving current open repair orders from Rental Advantage — even phrased casually like \"pull the repair report\", \"what's open in repairs\", \"give me a repairs snapshot\", or \"run the repair orders report\". No input required beyond the request itself. Always use this skill for repair order reporting tasks."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "repair-orders-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/repair-orders-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Open Repair Orders Report

Generates a formatted Excel workbook of all currently open repair orders across
all Main Light sites (DE, NJ, NV), pulled live from the Rental Advantage (mlidb)
database.

## Output Structure

- **Tab 1 — All Open Repair Orders:** Every open RO across all sites, sorted by
  Days Old ascending. Includes a site summary (count by site) near the top.
- **Tab 2 — Delaware:** DE site only, sorted by Days Old ascending.
- **Tab 3 — New Jersey:** NJ site only, sorted by Days Old ascending.
- **Tab 4 — Nevada:** NV site only, sorted by Days Old ascending.

**Days Old formatting:** Any value > 20 days is displayed in **red, bold, italic**.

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
    r.id AS repair_id,
    r.date_received,
    DATEDIFF(NOW(), r.date_received) AS days_old,
    rs.description AS status_description,
    s.title AS site_title,
    ri.make,
    ri.model,
    ri.barcode_id,
    r.problem_description,
    r.action_taken_to_repair,
    r.comments,
    r.rental_repair,
    r.rental_contract_number,
    r.ra_number,
    r.ra_po_number,
    r.ra_ship_date,
    u.full_name AS creator_full_name,
    r.modified AS last_modified,
    mu.full_name AS modifier_full_name
FROM mli_repairs r
JOIN mli_repair_statuses rs ON r.repair_status_id = rs.id
LEFT JOIN mli_sites s ON r.site_id = s.id
LEFT JOIN mli_repair_items ri ON ri.repair_id = r.id
LEFT JOIN mli_users u ON r.creator_id = u.id
LEFT JOIN mli_users mu ON r.modifier_id = mu.id
WHERE rs.title NOT IN ('COMPLETE', 'UNECONOMICAL', 'NOPROBLEM', 'PREP')
    AND r.repair_completed = 0
ORDER BY DATEDIFF(NOW(), r.date_received) DESC
```

**Excluded statuses (closed):** Completed repair, Uneconomical to repair,
No problem found, Prep for sale.

> If the result set is very large and hits the MCP token limit, the result is
> persisted to a tool-result JSON file — load the records from there.

---

## Step 2 — Save Data to JSON

```python
import json, uuid
records = [...]  # results from Step 1
tmp_json = f"/tmp/repair_data_{uuid.uuid4().hex[:8]}.json"
with open(tmp_json, 'w') as f:
    json.dump(records, f, default=str)
```

---

## Step 3 — Build the Excel Workbook

```python
import glob, subprocess
from datetime import datetime

script_candidates = glob.glob('/sessions/*/mnt/.claude/skills/repair-orders-report/scripts/build_report.py')
script_path = script_candidates[0]

now = datetime.now()
filename = f"Open Repair Orders {now.month}-{now.day}-{now.year}.xlsx"
tmp_xlsx = f"/tmp/{filename}"

subprocess.run(['python3', script_path, '--data', tmp_json, '--output', tmp_xlsx], check=True)
```

The script handles all formatting (Days Old > 20 in red/bold/italic, TN site
excluded, tabs for All / Delaware / New Jersey / Nevada, site summary, pull date).

---

## Step 4 — Save to Current Reports, archive prior version

**CANONICAL SAVE LOCATION — DO NOT CHANGE. THIS IS THE MLL ASSET MANAGER PROJECT FOLDER:**
- Current Reports: `~/Desktop/Claude/Current Reports/` (host) → `/sessions/<session>/mnt/Desktop--Claude/Current Reports/` (bash)
- Archive:         `~/Desktop/Claude/Archive/`         (host) → `/sessions/<session>/mnt/Desktop--Claude/Archive/`         (bash)

NOT `~/Documents/Claude`. NOT `/tmp/`. NOT any `/sessions/*/mnt/Skills/`. NOT any top-level `/sessions/*/mnt/Current Reports/`.
The `~/Desktop/Claude` folder must be mounted in the session before saving. If `/sessions/*/mnt/Desktop--Claude/` doesn't
resolve, request it via `mcp__cowork__request_cowork_directory` with path `~/Desktop/Claude` and re-run. If the mount
cannot be obtained, ABORT with an error so the operator can re-run; never silently write the report somewhere else.

**Archive naming convention** (matches the rest of the project): rename the previous file to
`Open Repair Orders M-D-YYYY_archived_YYYYMMDD-HHMMSS.xlsx` when moving it to the Archive folder.

```python
import glob, os, shutil, sys
from datetime import datetime

candidates = sorted(glob.glob('/sessions/*/mnt/Desktop--Claude/'))
if not candidates:
    sys.exit("ERROR: ~/Desktop/Claude is not mounted. Request it with "
             "mcp__cowork__request_cowork_directory(path='~/Desktop/Claude') and re-run.")

claude_mount = candidates[0]
output_dir = os.path.join(claude_mount, 'Current Reports/')
archive_dir = os.path.join(claude_mount, 'Archive/')
os.makedirs(output_dir, exist_ok=True)
os.makedirs(archive_dir, exist_ok=True)

ts = datetime.now().strftime('%Y%m%d-%H%M%S')
for old in glob.glob(os.path.join(output_dir, 'Open Repair Orders *.xlsx')):
    base, ext = os.path.splitext(os.path.basename(old))
    archived_name = f"{base}_archived_{ts}{ext}"
    shutil.move(old, os.path.join(archive_dir, archived_name))
    print(f"Archived: {archived_name}")

now = datetime.now()
filename = f"Open Repair Orders {now.month}-{now.day}-{now.year}.xlsx"
final_path = os.path.join(output_dir, filename)
shutil.copy2(tmp_xlsx, final_path)
print(f"Saved to: {final_path}")
```

---

## Step 5 — Report

Output a one-line summary: total open RO count and breakdown by site
(DE / NJ / NV). Confirm the saved file path under `~/Desktop/Claude/Current Reports/`.

---

## Column Reference

| Column | Source |
|---|---|
| Repair ID | `mli_repairs.id` |
| Date Received | `mli_repairs.date_received` |
| Days Old | `DATEDIFF(NOW(), date_received)` — calculated |
| Status | `mli_repair_statuses.description` |
| Site | `mli_sites.title` |
| Make | `mli_repair_items.make` |
| Model | `mli_repair_items.model` |
| Barcode ID | `mli_repair_items.barcode_id` |
| Problem Description | `mli_repairs.problem_description` |
| Action Taken | `mli_repairs.action_taken_to_repair` |
| Comments | `mli_repairs.comments` |
| Rental Repair | `mli_repairs.rental_repair` |
| Contract # | `mli_repairs.rental_contract_number` |
| RA Number | `mli_repairs.ra_number` |
| RA PO Number | `mli_repairs.ra_po_number` |
| RA Ship Date | `mli_repairs.ra_ship_date` |
| Created By | `mli_users.full_name` |
| Last Modified | `mli_repairs.modified` |
| Last Modified By | `mli_users.full_name` (via `modifier_id`) |

---

## Future Filters (not yet active)

- Days Old threshold (e.g. only show ROs > 30 days old)
- Specific site(s) only
- Specific status(es) only

