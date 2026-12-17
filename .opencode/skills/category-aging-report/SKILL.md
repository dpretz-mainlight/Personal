---
name: category-aging-report
description: >
  Generates a formatted Excel category-level aging report from the Rental Advantage
  (mlidb) database showing inventory counts by age bucket for multiple items at once.
  Use this skill whenever Dave asks for a category aging report, category inventory
  report, fleet aging summary, inventory aging by category, or any request that
  involves pulling aging data across multiple item codes within a category or item
  group — even phrased casually like "aging report on moving lights", "how old is
  our LED inventory", "pull aging data for all Robe fixtures", "category aging on
  CONVFIXT", or "show me the aging breakdown by item code". The user provides either
  an item category (e.g., MOVINGLIGHT, LEDLIGHT) or a search term (e.g., "Robe",
  "iForte") and the skill returns an Excel workbook with one row per ItemCode.
  Always use this skill for category-level or multi-item aging and inventory reports.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "category-aging-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/category-aging-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Category Aging Report

Generates a professional Excel workbook showing inventory aging across multiple
ItemCodes in a given category or search scope. Each row is one ItemCode with
counts bucketed by age, site breakdown, book values, PO status, and hyperlinks.

## What You Need From the User

One thing: **the category or search term**. Examples:
- A category name: `MOVINGLIGHT`, `LEDLIGHT`, `CONVFIXT`
- A search term: `Robe`, `iForte`, `Sharpy`, `MAC`

The skill auto-detects whether the input matches a category or item search.

---

## Step 1 — Resolve the Input

First, determine whether the user's input matches a category or is a search term.

### Check categories first:

```sql
SELECT id, title
FROM mli_item_categories
WHERE title LIKE '%<search_term>%'
ORDER BY title;
```

- If there is **one clear category match**, use it to pull all items in that category.
- If there are **multiple category matches**, show them and ask the user to pick.
- If there are **no category matches**, treat the input as a search term against items.

### For category match — pull items:

```sql
SELECT i.id, i.title, i.description, i.purchase_cost, i.useful_life_months,
       i.salvage_value, i.replacement_markup_percent,
       ic.replacement_markup_percent AS category_markup_percent
FROM mli_items i
LEFT JOIN mli_item_categories ic ON i.item_category_id = ic.id
WHERE i.item_category_id = <category_id>
  AND i.is_rent_item = 1
  AND i.is_active = 1
ORDER BY i.description, i.title;
```

### For search term — pull items:

```sql
SELECT i.id, i.title, i.description, i.purchase_cost, i.useful_life_months,
       i.salvage_value, i.replacement_markup_percent,
       ic.replacement_markup_percent AS category_markup_percent
FROM mli_items i
LEFT JOIN mli_item_categories ic ON i.item_category_id = ic.id
WHERE (i.title LIKE '%<search_term>%' OR i.description LIKE '%<search_term>%')
  AND i.is_rent_item = 1
  AND i.is_active = 1
ORDER BY i.description, i.title;
```

If the result set is very large (50+ items), confirm with the user before proceeding.
If no items are found, let the user know and suggest broadening the search.

Capture for each item: `id`, `title`, `description`, `purchase_cost`,
`useful_life_months`, `salvage_value`, `replacement_markup_percent`,
`category_markup_percent`.

**Replacement Cost logic**: Use the item's `replacement_markup_percent` first. If
that is NULL, fall back to the category's `replacement_markup_percent`. If both are
NULL, replacement cost equals purchase cost.

---

## Step 1.5 — Pull Active Sites

Query the active sites to pass to the build script. This makes the report
future-proof — any new site added to the system will automatically appear as a
column.

```sql
SELECT id, title FROM mli_sites WHERE is_active = 1 ORDER BY title;
```

Save the result as JSON to `/tmp/active_sites.json`. The build script maps known
short codes (DE → Delaware, NV → Nevada, NJ → New Jersey, etc.) to display
names; unknown codes are used as-is.

---

## Step 2 — Pull Barcode Aging Data

For all matched items, pull active barcode counts grouped by item and age bucket.
Run this query once for all item IDs (use an IN clause):

```sql
SELECT
    b.item_id,
    i.title AS item_code,
    i.description,
    i.purchase_cost,
    i.useful_life_months,
    i.replacement_markup_percent,
    COALESCE(s.title, 'Unknown') AS site,
    TIMESTAMPDIFF(MONTH, b.created, NOW()) AS age_months,
    GREATEST(0, ROUND(
        i.purchase_cost * GREATEST(0,
            (i.useful_life_months - TIMESTAMPDIFF(MONTH, b.created, NOW()))
            / i.useful_life_months
        ), 2
    )) AS book_value,
    DATE(b.created) AS barcode_created
FROM mli_barcodes b
JOIN mli_items i ON b.item_id = i.id
LEFT JOIN mli_barcode_inventories bi1 ON bi1.barcode_id = b.id
    AND bi1.id = (SELECT MAX(bi2.id) FROM mli_barcode_inventories bi2 WHERE bi2.barcode_id = b.id)
LEFT JOIN mli_sites s ON b.site_id = s.id
WHERE b.item_id IN (<item_ids>)
  AND b.is_active = 1
  AND (bi1.is_inactive = 0 OR bi1.is_inactive IS NULL)
ORDER BY b.item_id, b.created;
```

If the item list is large, batch the IN clause into groups of 50 IDs per query.

This query may be slow (10–30 s) for large inventories — that is normal. If the
result set exceeds the MCP token limit, save the raw JSON to a temp file and parse
it with Python rather than reading it inline.

---

## Step 3 — Pull Open PO Data

Find matching line items on open purchase orders of type XASSET (id=1).
"Open" means status is APPROVED or beyond but not CANCELED, CLOSED, or fully
RECEIVED/RETURNED. The qualifying PO statuses are: APPROVED (status_id=3),
SENT (status_id=6), CONFIRMED (status_id=8), PART-SHIPPED (status_id=9),
SHIPPED (status_id=10), PART-RECEIVED (status_id=11).

```sql
SELECT
    poi.item_id,
    SUM(poi.quantity - poi.quantity_received) AS qty_on_po
FROM mli_purchase_order_items poi
JOIN mli_purchase_orders po ON poi.purchase_order_id = po.id
WHERE poi.item_id IN (<item_ids>)
  AND po.purchase_order_type_id = 1
  AND po.status_id IN (3, 6, 8, 9, 10, 11)
  AND poi.is_active = 1
  AND po.is_active = 1
GROUP BY poi.item_id;
```

---

## Step 3.5 — Pull ROR & Utilization Data

ROR and Utilization are calculated from Rental Advantage's precomputed
`mli_roi_rentals` table, using the **rolling 12-month window** ending with the
most recent complete month. For example, if today is March 30, 2026, the window
is April 2025 through March 2026.

Use rows where `site_id IS NULL` (all-sites totals). The replacement cost must
come from the **latest month's** `replacement_cost_amount`, not an average.

```sql
SELECT
  r.item_id,
  SUM(r.owned_revenue_amount) AS total_owned_revenue,
  SUM(r.days) AS total_days,
  SUM(r.weeks_billed) AS total_weeks_billed,
  SUM(r.average_owned_quantity) AS sum_avg_owned,
  COUNT(*) AS num_months,
  (SELECT r2.replacement_cost_amount
   FROM mli_roi_rentals r2
   WHERE r2.item_id = r.item_id AND r2.site_id IS NULL
     AND ((r2.year = <start_year> AND r2.month >= <start_month>)
       OR (r2.year = <end_year> AND r2.month <= <end_month>))
   ORDER BY r2.year DESC, r2.month DESC LIMIT 1
  ) AS replacement_cost
FROM mli_roi_rentals r
WHERE r.site_id IS NULL
  AND r.item_id IN (<item_ids>)
  AND ((r.year = <start_year> AND r.month >= <start_month>)
    OR (r.year = <end_year> AND r.month <= <end_month>))
GROUP BY r.item_id;
```

**Date range**: Compute from today's date. If today is in month M of year Y, the
window is month (M) of year (Y-1) through month (M-1) of year Y. Handle the
January edge case (Dec of Y-2 through Nov of Y-1 would be wrong — just use
month 1–12 logic). For now, use the 12 months ending with the current month.

### ROR Formula (matches Rental Advantage exactly)

```
Avg Owned         = SUM(average_owned_quantity) / num_months
Ceiling Avg Owned = CEILING(Avg Owned)
Annual Revenue    = (SUM(owned_revenue_amount) / SUM(days)) × 365
Total Replacement = Ceiling Avg Owned × replacement_cost  (latest month only)
Annual ROR        = Annual Revenue / Total Replacement
```

### Utilization Formula (matches Rental Advantage exactly)

```
Avg Owned    = SUM(average_owned_quantity) / num_months
Weeks Owned  = (Avg Owned × SUM(days)) / 7
Utilization  = SUM(weeks_billed) / Weeks Owned
```

---

## Step 3.6 — Pull Per-Site ROR Data for Item Tabs

**This step is always required.** Item detail tabs are generated by default on
every category aging report. Pull per-site ROR data in a single query. This is
the same formula as Step 3.5 but grouped by `item_id` AND `site_id`, including
both overall (`site_id IS NULL`) and each active site.

```sql
SELECT
  r.item_id,
  r.site_id,
  SUM(r.owned_revenue_amount) AS total_owned_revenue,
  SUM(r.days) AS total_days,
  SUM(r.weeks_billed) AS total_weeks_billed,
  SUM(r.average_owned_quantity) AS sum_avg_owned,
  COUNT(*) AS num_months,
  (SELECT r2.replacement_cost_amount
   FROM mli_roi_rentals r2
   WHERE r2.item_id = r.item_id
     AND ((r2.site_id IS NULL AND r.site_id IS NULL) OR r2.site_id = r.site_id)
     AND ((r2.year = <start_year> AND r2.month >= <start_month>)
       OR (r2.year = <end_year> AND r2.month <= <end_month>))
   ORDER BY r2.year DESC, r2.month DESC LIMIT 1
  ) AS replacement_cost
FROM mli_roi_rentals r
WHERE r.item_id IN (<item_ids>)
  AND (r.site_id IS NULL OR r.site_id IN (<active_site_ids>))
  AND ((r.year = <start_year> AND r.month >= <start_month>)
    OR (r.year = <end_year> AND r.month <= <end_month>))
GROUP BY r.item_id, r.site_id;
```

Save this to `/tmp/item_site_ror.json`.

---

## Step 4 — Save Data and Build the Report

Save all query results to JSON temp files, then run the build script.

```bash
python <skill-path>/scripts/build_report.py \
  --barcodes /tmp/category_aging_barcodes.json \
  --items /tmp/category_aging_items.json \
  --po-data /tmp/category_aging_po.json \
  --ror-data /tmp/category_aging_ror.json \
  --sites /tmp/active_sites.json \
  --item-ror-data /tmp/item_site_ror.json \
  --output /tmp/<ReportName>.xlsx \
  --title "<Category or Search Term>"
```

**Item tabs are on by default.** The `--item-ror-data` argument is always
required. To disable item tabs in rare cases, pass `--no-item-tabs`.

The script generates a separate worksheet for each
ItemCode (skipping items with 0 barcodes). Each tab uses the item-aging-report
layout: one row per site (Overall + dynamic active sites), with site-specific
ROR, utilization, book values, and aging buckets. Tab names use the format
`ITEMCODE - Short Desc` truncated to 31 characters.

The `--ror-data` file contains the mli_roi_rentals query results as a JSON array.
Each record has: `item_id`, `total_owned_revenue`, `total_days`,
`total_weeks_billed`, `sum_avg_owned`, `num_months`, `replacement_cost`.

The script handles all of the following:

### SUB Item Exclusion

Any ItemCodes whose title starts with "SUB" are automatically excluded from the
main data table. They are listed in a separate section below the totals row
showing only ITEMCODE (hyperlinked to the portal) and Description.

### Column Layout (matches the reference spreadsheet)

| Col | Header              | Source |
|-----|---------------------|--------|
| Col | Header              | Source |
|-----|---------------------|--------|
| A   | ITEMCODE            | `i.title` — hyperlinked to portal |
| B   | Description         | `i.description` |
| C   | ROR (12mo)          | Annual ROR from `mli_roi_rentals` — see Step 3.5 formulas |
| D   | Util (12mo)         | Utilization from `mli_roi_rentals` — see Step 3.5 formulas |
| E   | Avg Owned Qty       | Rolling 12-month average owned quantity from `mli_roi_rentals` |
| F   | Current Owned Qty   | Current active barcode count (same as Total Inventory) |
| G   | Purchase Cost       | `i.purchase_cost` |
| H   | Replacement Cost    | `purchase_cost × (1 + markup / 100)` — item markup first, then category markup fallback |
| I   | Last Purchase Date  | `MAX(b.created)` for that item — the most recent barcode received |
| J   | Currently On PO     | Sum of `(quantity - quantity_received)` from open XASSET POs |
| K   | Avg BV (Under 2yrs) | Average book value of all barcodes < 24 months old |
| L   | Qty Under 2yrs      | Count of barcodes < 24 months old |
| M   | Avg BV (Over 2yrs)  | Average book value of all barcodes ≥ 24 months old |
| N   | Qty Over 2yrs       | Count of barcodes ≥ 24 months old |
| O   | Total Inventory     | Count of all active barcodes for that item |
| P   | Delaware            | Count of active barcodes at Delaware site |
| Q   | Nevada              | Count of active barcodes at Nevada site |
| R   | New Jersey          | Count of active barcodes at New Jersey site |
| —   | (black divider)     | Visual separator before 24+ Months aging buckets |
| S+  | Aging buckets       | See below |

### Aging Bucket Columns

180-day (6-month) increments for the first 3 years, then 360-day (12-month)
increments beyond. A black divider column is inserted before the 24+ Months
bucket to visually separate under/over 2-year inventory:

- **0+ Months Old** — 0 to 5 months
- **6+ Months Old** — 6 to 11 months
- **12+ Months Old** — 12 to 17 months
- **18+ Months Old** — 18 to 23 months
- *(black divider column)*
- **24+ Months Old** — 24 to 29 months
- **30+ Months Old** — 30 to 35 months
- **3+ Years Old** — 36 to 47 months
- **4+ Years Old** — 48 to 59 months
- **5+ Years Old** — 60 to 71 months
- **6+ Years Old** — 72 to 83 months
- **7+ Years** — 84 months and up (catchall for all older inventory)

Each cell contains the count of active barcodes for that ItemCode falling within
that age range.

### ITEMCODE Hyperlink Format

```
https://portal.mainlight.com/advantage/items/view/<item_id>?title=<item_title>&search.type=rent
```

### Sorting — Description with Numeric Length Awareness

Sort rows by description, but when descriptions contain a numeric length (like
"10ft", "20ft", "5'"), extract that number and sort numerically within each
description group. For example:
- "Robe iForte 5ft" → sorts before "Robe iForte 10ft" → sorts before "Robe iForte 20ft"

The script uses regex to detect trailing numeric values with length indicators
(ft, ', m, etc.) and applies natural/numeric sorting within groups that share the
same base description.

### Avg BV Calculations

For each ItemCode:
- **Avg BV (Under 2yrs)**: Sum of book values for all barcodes with age_months < 24,
  divided by count of those barcodes. Shows 0 if there are none.
- **Avg BV (Over 2yrs)**: Sum of book values for all barcodes with age_months >= 24,
  divided by count of those barcodes. Shows 0 if there are none.

### Formatting

- **Title row**: Navy background (#1F3864), white bold Arial 13pt, merged across all columns
- **Header row**: Navy background (#1F3864), white bold Arial 10pt, centered
- **Data rows**: Alternating white / light blue (#DCE6F1), Arial 10pt
- **Percentage columns** (C, D): `0.0%` format (ROR and Utilization)
- **Currency columns** (E, F, I, K): `$#,##0.00` format
- **Date column** (G): `m/d/yyyy` format
- **ITEMCODE column**: Blue underlined hyperlink font (#1155CC)
- **Borders**: Thin light gray (#CCCCCC) on all cells
- **Column widths**: Auto-sized to content with sensible minimums
- **Frozen panes**: Freeze at the data start row so headers stay visible
- **Auto-filter**: Applied to the header row
- **Totals row**: At the bottom with SUM formulas for inventory counts and aging
  columns, AVERAGE formulas for the BV columns

---

## Step 5 — Recalculate and Verify

After saving the workbook, recalculate formulas:

```bash
.venv/bin/python tools/recalc.py <output-path>.xlsx
```

Check that `total_errors` is 0.

---

## Step 6 — Deliver

Follow the standard report save workflow:

1. Check `/sessions/*/mnt/Current Reports/` for any pre-existing version of
   this report
2. If a previous version exists, move it to `/sessions/*/mnt/Archive/`
3. Save the new report to `/sessions/*/mnt/Current Reports/`

Name the file with the date appended in MM-DD-YYYY format, e.g.
`TRUSS_Category_Aging 3-30-2026.xlsx`. Use single-digit months/days (no leading
zeros).

Use `present_files` to share the file with a summary: total items, total units,
and category/search context.
