---
name: aging-report
description: >
  Generates a formatted Excel active-inventory aging report for any rental fixture
  type from the Rental Advantage (mlidb) database. Use this skill whenever the user
  asks for an aging report, active inventory report, active units report, active
  fixture report, or any request that involves pulling currently active rental
  equipment from the database and exporting to a spreadsheet — even if they just say
  something like "run an aging report on [fixture]", "pull all active [item] units",
  or "aging report for [fixture]". The only input required from the user is the
  fixture type (e.g. "Robe iForte", "Martin MAC", "Claypaky Sharpy"). Always use
  this skill for Rental Advantage aging and active inventory reporting tasks.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "aging-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/aging-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Rental Active Inventory Report

Generates a professional Excel workbook for all **active** barcodes of a given
fixture type, including book values, rental history, current status, site location,
and age-based color coding.

## What You Need From the User

Only one thing: **the fixture type** (e.g. "Robe iForte", "Martin MAC Encore",
"Claypaky Xtylos"). Everything else is derived from the database and the fixed
workflow below.

---

## Step 1 — Look Up the Item

Query `mli_items` to find the matching item. Search broadly on both `title` and
`description` so partial names work:

```sql
SELECT id, title, description, purchase_cost, useful_life_months, salvage_value
FROM mli_items
WHERE (title LIKE '%<search_term>%' OR description LIKE '%<search_term>%')
  AND is_rent_item = 1
ORDER BY title;
```

- If there is **one clear match**, proceed automatically.
- If there are **multiple matches**, show a short numbered list and ask the user
  to pick one before continuing.
- Capture `item_id`, `purchase_cost`, `useful_life_months`, and `salvage_value`
  — you will need these for book value calculations.

---

## Step 2 — Pull Active Barcodes

Run the main query. This pulls all barcodes that are active (not retired/inactive),
with their current status, last return date, last rental order, site, and age.

```sql
SELECT
    COALESCE(s.title, 'Unknown') AS site,
    DATE(b.created) AS creation_date,
    b.id AS barcode,
    b.serialnum AS serial_number,
    GREATEST(0, ROUND(
        i.purchase_cost * GREATEST(0,
            (i.useful_life_months - TIMESTAMPDIFF(MONTH, b.created, NOW()))
            / i.useful_life_months
        ), 2
    )) AS book_value,
    last_order.rental_contract_number AS last_rental_order_number,
    DATE(last_scan_in.last_return_date) AS last_return_date,
    CASE
        WHEN b.is_active = 0 THEN 'Inactive'
        WHEN latest_bi.is_inactive = 1 THEN 'Inactive'
        WHEN latest_bi.is_on_order IS NOT NULL
             AND latest_bi.is_on_order != 0 THEN 'On Order'
        ELSE 'Available'
    END AS current_status,
    TIMESTAMPDIFF(MONTH, b.created, NOW()) AS age_months
FROM mli_barcodes b
JOIN mli_items i ON b.item_id = i.id
LEFT JOIN mli_sites s ON b.site_id = s.id
LEFT JOIN (
    SELECT bi1.*
    FROM mli_barcode_inventories bi1
    INNER JOIN (
        SELECT barcode_id, MAX(id) AS max_id
        FROM mli_barcode_inventories
        GROUP BY barcode_id
    ) bi_max ON bi1.barcode_id = bi_max.barcode_id
           AND bi1.id = bi_max.max_id
) latest_bi ON latest_bi.barcode_id = b.id
LEFT JOIN (
    SELECT barcode_id, MAX(created) AS last_return_date
    FROM mli_scan_ins
    GROUP BY barcode_id
) last_scan_in ON last_scan_in.barcode_id = b.id
LEFT JOIN (
    SELECT DISTINCT si.barcode_id, o.rental_contract_number
    FROM mli_scan_ins si
    JOIN mli_orders o ON si.order_id = o.id
    INNER JOIN (
        SELECT barcode_id, MAX(created) AS max_created
        FROM mli_scan_ins
        GROUP BY barcode_id
    ) latest_si ON si.barcode_id = latest_si.barcode_id
              AND si.created = latest_si.max_created
) last_order ON last_order.barcode_id = b.id
WHERE
    i.id = <item_id>
    AND b.is_active = 1
    AND (latest_bi.is_inactive = 0 OR latest_bi.is_inactive IS NULL)
ORDER BY
    COALESCE(s.title, 'Unknown'),
    b.created,
    b.id;
```

> This query can be slow (10–30 s) on large fixture inventories — that is normal.
> If the result set exceeds the MCP token limit, save the raw JSON to a temp file
> and parse it with Python rather than reading it inline.

---

## Step 3 — Build the Excel Workbook

Use the script at `scripts/build_report.py`. It expects a JSON data file and
several parameters, and produces a finished `.xlsx`:

```bash
python scripts/build_report.py \
  --data   <path-to-data.json> \
  --output <output-path>.xlsx \
  --title  "<Fixture Name>" \
  --item-code "<ITEM_CODE>" \
  --useful-life <useful_life_months>
```

The script handles:
- All column layout, widths, fonts, and borders
- Book value formatting (`$#,##0.00`)
- **Last Rental Order # and Last Return Date are only shown for "On Order" units** — blank for all others
- Age-based color coding (see below)
- Totals row with `COUNTA`, `SUM`, and `AVERAGE` formulas
- A Summary sheet broken down by site (Available / On Order / Total / Book Value / Avg Age)
- A legend row at the bottom of the main sheet

### Color Coding Rules

| Condition | Fill | Font |
|-----------|------|------|
| Oldest 10% of inventory (by age_months) | Light green `#C6EFCE` | Dark green `#375623` |
| Next 30-day receiving window after oldest 10% | Pale yellow `#FFFF99` | Brown `#7B3F00` |
| Everything else | White | Black |

**Oldest 10%**: Sort all `age_months` values descending. Walk them in order,
accumulating unit counts, until you've covered ≥ 10% of the total. The age value
at that point is `age_threshold`. Any unit with `age_months >= age_threshold` gets
green.

**30-day window**: Among units NOT in the green group, find the oldest
`creation_date`. That is `yellow_start`. Any unit with `creation_date` between
`yellow_start` and `yellow_start + 30 days` (inclusive) gets yellow.

---

## Step 4 — Recalculate and Verify

After saving the workbook, recalculate formulas using LibreOffice to ensure the
totals and averages are populated with real values (not just formula strings):

```bash
.venv/bin/python tools/recalc.py \
  <output-path>.xlsx
```

Check that `total_errors` is 0. If there are any `#REF!` or `#DIV/0!` errors,
fix the offending formula before presenting the file.

---

## Step 5 — Deliver

Save to the Desktop/Claude folder with a descriptive name like `<FixtureName>_Active_Units.xlsx`:

```python
import glob, os, shutil

candidates = glob.glob('/sessions/*/mnt/Current Reports/')
output_dir = candidates[0] if candidates else '/tmp/'
os.makedirs(output_dir, exist_ok=True)

filename = "<FixtureName>_Active_Units.xlsx"
output_path = os.path.join(output_dir, filename)
shutil.copy(f'/tmp/{filename}', output_path)
print(f"Saved to: {output_path}")
```

Use `present_files` to share the file with a one-line summary: total unit count,
site breakdown, and how many are currently On Order vs Available.
