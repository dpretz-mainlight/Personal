---
name: "manufacturing-orders-report"
description: "Generates a formatted Excel monthly Manufacturing Orders report from the Rental Advantage (mlidb) database. Pulls every Manufacturing Order (mli_manufacturing_orders) for the target month plus the linked component Purchase Order, and lays them out side-by-side so Dave can see what was manufactured, what it cost internally, and what was paid to the vendor for the parts. Use this skill whenever Dave asks for a manufacturing orders report, MO report, monthly MO summary, manufacturing spend report, what was manufactured this month, MO + PO report — or any request involving \"new items that were on manufacturing orders.\" Output is broken out by location (Delaware / Nevada / New Jersey) with a Summary tab and per-item detail tabs. By default the report covers the prior complete month; Dave can override with a specific YYYY-MM. Always use this skill for monthly manufacturing-order / MO + PO reporting tasks."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "manufacturing-orders-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/manufacturing-orders-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Monthly Manufacturing Orders Report

Generates a multi-tab Excel workbook that pairs every Manufacturing Order
(MO) in the target month with its linked component Purchase Order (PO), so
Dave can see manufacturing cost vs. vendor purchase cost line-by-line.

## What Counts as a "Manufacturing Order"

In RA, MOs live in `mli_manufacturing_orders` (separate table from POs).
Each MO has:

- A header (`mo.number`, `mo.date`, `mo.site_id`, `mo.amount_cost`,
  `mo.status_id`).
- One or more line items (`mli_manufacturing_order_items`) with item, qty,
  unit cost, total cost.
- A `purchase_order_id` pointing to the linked component PO — the vendor PO
  that supplied the parts for this MO.

The linked PO is in `mli_purchase_orders` (typically with
`purchase_order_type_id = 13` for MANUFACTURING, but always trust the join,
not the type filter). It has its own line items matched to the MO by
`item_id`.

## Default Window

Prior complete month relative to today:

- Running on 2026-05-14 → April 2026 (2026-04-01 through 2026-04-30).
- Running on 2026-06-02 → May 2026.

If Dave specifies a YYYY-MM, use that instead.

## Output Structure

1. **Summary** — Site-level totals (# MOs, units, MO cost, PO cost,
   margin) plus a list of every MO with the linked PO snapshot.
2. **Delaware / Nevada / New Jersey** — One section per MO at that site,
   showing the line-item table with MO qty/unit cost/total side-by-side with
   PO qty/unit cost/line total, plus unit & line deltas and a MO-Total row.
   DE / NV / NJ tabs are always created even if a site has no MOs in the
   window.
3. **{ITEM_CODE}** — One detail tab per distinct item code that appears,
   showing every MO line for that item across the period.

**Theme** — Matches the standard Mainlight report theme:

- Title: Arial 14 bold, navy `#1F3864`.
- Column headers: navy fill `#1F3864`, white bold Arial 10.
- MO section bars: medium blue fill `#305496`, white bold Arial 11.
- Body: Arial 9, banded rows (white / `#DCE6F1` alternating).
- Totals: light blue fill `#B4C7E7`, Arial 9 bold.
- Currency: `_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)`.
- Per-tab freeze pane just below the header row.

---

## Step 1 — Resolve the Target Month

If Dave specified YYYY-MM, use it. Otherwise compute prior complete month.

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

## Step 2 — Query the Database

Run via the Rental Advantage DB connector (see **Database Access** above):

```sql
SELECT
    mo.number AS mo_number,
    DATE(mo.date) AS mo_date,
    mo.site_id,
    s.description AS site,
    mos_label.title AS mo_status,
    i.title AS item_code,
    COALESCE(i.description, poi.description) AS item_desc,
    moi.quantity AS mo_qty,
    moi.amount_cost AS mo_unit_cost,
    moi.amount_cost_total AS mo_total_cost,
    po.number AS po_number,
    DATE(po.date) AS po_date,
    c.company AS vendor,
    poi.quantity AS po_qty,
    poi.amount AS po_unit_cost,
    poi.amount_total AS po_line_total
FROM mli_manufacturing_orders mo
JOIN mli_manufacturing_order_items moi ON moi.manufacturing_order_id = mo.id
LEFT JOIN mli_items i ON i.id = moi.item_id
LEFT JOIN mli_sites s ON s.id = mo.site_id
LEFT JOIN mli_manufacturing_order_statuses mos ON mos.id = mo.status_id
LEFT JOIN mli_statuses mos_label ON mos_label.id = mos.status_id
LEFT JOIN mli_purchase_orders po ON po.id = mo.purchase_order_id
LEFT JOIN mli_vendors v ON v.id = po.vendor_id
LEFT JOIN mli_contacts c ON c.id = v.contact_id
LEFT JOIN mli_purchase_order_items poi
       ON poi.purchase_order_id = po.id
      AND poi.item_id = moi.item_id
WHERE mo.date >= '{first_of_month}'
  AND mo.date <= '{last_of_month}'
  AND moi.quantity_completed > 0     -- only MO lines actually completed
  AND poi.quantity_received > 0      -- and only matched PO lines actually received
ORDER BY mo.site_id, mo.number, moi.sort_order
```

**Key notes**

- The report **only includes lines where both `moi.quantity_completed > 0`
  AND `poi.quantity_received > 0`**. MO lines that were ordered but not yet
  built, and matched PO lines not yet received, are intentionally excluded —
  the report focuses on what actually shipped/built in the period.
- The PO link is on the MO directly (`mo.purchase_order_id`), not via the
  bridge tables.
- PO line items are matched to MO line items by `item_id`. Some POs include
  extra lines beyond what's on the MO — those are intentionally NOT
  pulled (the report is keyed off the MO).
- Vendor name comes from `mli_vendors → mli_contacts.company` (no name col
  directly on vendors).
- Site labels: `mli_sites.description` gives "Delaware", "Nevada", "New
  Jersey" (the `.title` column gives "DE", "NV", "NJ").

## Step 3 — Save Data to JSON

```python
import json
with open('/tmp/manufacturing_orders_data.json', 'w') as f:
    json.dump(records, f, default=str)
```

## Step 4 — Build the Excel Workbook

```bash
ROWS_JSON="$(cat /tmp/manufacturing_orders_data.json)" \
  python3 <skill_dir>/scripts/build_report.py YYYY-MM "<output_dir>"
```

The script picks the prior complete month if no YYYY-MM is given. Output
file: `Manufacturing Orders {Month} {Year}.xlsx`.

## Step 5 — Save / Archive

Final report path:

```
/sessions/*/mnt/Current Reports/Manufacturing Orders/Manufacturing Orders {Month} {Year}.xlsx
```

Before saving, move any prior version of the same-named file to the local
archive:

```
/sessions/*/mnt/Current Reports/Manufacturing Orders/Archive/
```

(Follows the same skill-local archive convention as the ROR Report skill.)

## Step 6 — Deliver

Use `present_files` to share the workbook and reply with a one-line summary:

> April 2026 — 2 MOs across DE + NJ, 138 units manufactured, $7,076.88 MO
> cost / $10,300.70 PO cost ($3,223.82 vendor margin).

