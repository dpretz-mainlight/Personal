---
name: overdue-sales-report
description: >
  Generates a formatted Excel overdue sales orders report from the Rental Advantage (mlidb) database.
  Use this skill whenever Dave asks for an overdue sales report, overdue orders report, past-due sales
  orders, or any request involving sales orders that are overdue or past their required date — even
  phrased casually like "run the overdue sales report", "pull overdue orders", "what sales orders are
  past due", or "give me the overdue sales snapshot". No input required beyond the request itself.
  Always use this skill for overdue sales order reporting tasks.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "overdue-sales-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/overdue-sales-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Overdue Sales Orders Report

Generates a multi-tab formatted Excel report of overdue sales orders from Rental Advantage, with PO data joined, sorted by days overdue, and saved to the outputs folder.

## Step 1: Query the database

Run this SQL query via the `mlidb` MCP tool:

```sql
SELECT
    o.sale_invoice_number,
    o.name AS order_name,
    ot.title AS order_type,
    os2.title AS order_status,
    s.title AS site,
    u.full_name AS salesperson,
    c.company AS customer_company,
    o.date_sales_ship,
    o.date_sales_required,
    o.date_confirmed,
    o.is_invoiced,
    o.created AS order_created,
    o.modified AS order_modified,
    po.number AS po_number,
    CASE pos.id
        WHEN 1  THEN 'DRAFT'
        WHEN 2  THEN 'UNAPPROVED'
        WHEN 3  THEN 'APPROVED'
        WHEN 4  THEN 'SENT'
        WHEN 5  THEN 'CANCELED'
        WHEN 6  THEN 'CONFIRMED'
        WHEN 7  THEN 'PART-SHIPPED'
        WHEN 8  THEN 'SHIPPED'
        WHEN 9  THEN 'PART-RECEIVED'
        WHEN 10 THEN 'RECEIVED'
        WHEN 11 THEN 'PART-RECEIVED'
        WHEN 12 THEN 'RECEIVED'
        WHEN 13 THEN 'RETURNED'
        ELSE st.title
    END AS po_status,
    po.modified AS po_last_modified,
    po.date AS po_deliver_by
FROM mli_orders o
JOIN mli_order_types ot ON o.order_type_id = ot.id
JOIN mli_order_statuses os2 ON o.order_status_id = os2.id
JOIN mli_sites s ON o.site_id = s.id
LEFT JOIN mli_users u ON o.salesperson_user_id = u.id
LEFT JOIN mli_customers cust ON o.customer_id = cust.id
LEFT JOIN mli_contacts c ON cust.contact_id = c.id
LEFT JOIN mli_purchase_orders po ON po.order_id = o.id AND po.is_active = 1
LEFT JOIN mli_purchase_order_statuses pos ON po.status_id = pos.id
LEFT JOIN mli_statuses st ON pos.status_id = st.id
WHERE (ot.is_sale = 1 OR ot.title = 'USED')
  AND o.is_active = 1
  AND o.order_status_id IN (3, 6)
  AND (
    (o.date_sales_ship IS NOT NULL AND DATE(o.date_sales_ship) <= CURDATE())
    OR (o.date_sales_required IS NOT NULL AND DATE(o.date_sales_required) <= CURDATE())
  )
ORDER BY o.date_sales_ship ASC, o.id ASC, po.number ASC
```

**Important notes on the PO status CASE statement:** The `mli_statuses` table titles do not match what Rental Advantage's UI displays for PO statuses. The CASE above maps `pos.id` directly to the correct RA UI labels — do not replace it with a simple join to `mli_statuses.title`.

## Step 2: Save results to JSON

Save the query results as a JSON array to `/tmp/overdue_sales_orders.json`. Each record should be a dict with the field names exactly as returned by the query.

## Step 3: Run the build script

The build script is bundled at `scripts/build_report.py` (relative to this skill file). Run it with:

```bash
python3 <skill_dir>/scripts/build_report.py
```

The script reads `/tmp/overdue_sales_orders.json`, applies all filters and formatting, and saves the report to `/tmp/Overdue Sales Orders M-D-YYYY.xlsx`.

The script handles these things automatically:
- Permanently excludes invoice 222814 (test order)
- SQL handles all overdue filtering; no additional date filtering applied in Python
- Creates four tabs: All Sites, Delaware, New Jersey, Nevada
- Sorts each tab by Days Overdue DESC, Required Date ASC, Sales # ASC
- Applies all formatting (colors, hyperlinks, summary blocks, etc.)
- Columns include: Sales #, Days Overdue, Sale Date, Required Date, Order Name, Order Type, Status, Site, Customer, Salesperson, Confirmed Date, Invoiced?, Order Created, Order Modified, PO Number, PO Status, PO Last Modified, PO Deliver By

## Step 4: Move to outputs folder, archive old versions

Find the outputs and archive folders, move any previous version to Archive, then save the new report:

```python
import glob, os, shutil
from datetime import datetime

# Find the outputs folder (handles varying session IDs)
candidates = glob.glob('/sessions/*/mnt/Current Reports/')
output_dir = candidates[0] if candidates else '/tmp/'
os.makedirs(output_dir, exist_ok=True)

# Find the archive folder
archive_candidates = glob.glob('/sessions/*/mnt/Archive/')
archive_dir = archive_candidates[0] if archive_candidates else None
if archive_dir:
    os.makedirs(archive_dir, exist_ok=True)

# Move any previous overdue sales report to Archive (or delete if no archive)
for old in glob.glob(os.path.join(output_dir, 'Overdue Sales Orders*.xlsx')):
    if archive_dir:
        shutil.move(old, os.path.join(archive_dir, os.path.basename(old)))
        print(f"Archived: {os.path.basename(old)}")
    else:
        os.remove(old)

# Copy the new report
now = datetime.now()
filename = f"Overdue Sales Orders {now.month}-{now.day}-{now.year}.xlsx"
shutil.copy(f'/tmp/{filename}', os.path.join(output_dir, filename))
print(f"Saved to: {os.path.join(output_dir, filename)}")
```

## Step 5: Present the file

Use the `present_files` tool (if available) to show the user the completed report, or provide a `computer://` link to the file in the outputs folder.
