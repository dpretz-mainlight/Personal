---
name: item-aging-report
description: Generates a formatted Excel item-level aging report from the Rental Advantage (mlidb) database for a single ItemCode, broken out by site (Overall, Delaware, Nevada, New Jersey). Use this skill whenever Dave asks for an item aging report, single item breakdown, item-level aging, site breakdown for an item, or any request involving aging data for one specific ItemCode — even phrased casually like "aging report on TYGT10IND", "break out the iForte by site", "item aging for MAC Viper", or "show me site-level aging on that fixture". The user provides an ItemCode (e.g., TYGT10IND) or a fixture name to search for. Always use this skill for single-item, multi-site aging and inventory reports.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "item-aging-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/item-aging-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Item Aging Report

Generates a professional Excel workbook for a **single ItemCode**, broken into
four rows: Overall, Delaware, Nevada, and New Jersey. Each row shows its own
ROR, utilization, average owned, current owned, aging buckets, and book values.

## What You Need From the User

One thing: **the ItemCode or fixture name**. Examples:
- An exact ItemCode: `TYGT10IND`, `TY1210BLK`, `DANCETOWER`
- A fixture name to search: `iForte 10'`, `MAC Viper`

---

## Step 1 — Resolve the ItemCode

If the user provides an exact ItemCode, look it up directly:

```sql
SELECT i.id, i.title, i.description, i.purchase_cost, i.useful_life_months,
       i.salvage_value, i.replacement_markup_percent,
       ic.replacement_markup_percent AS category_markup_percent
FROM mli_items i
LEFT JOIN mli_item_categories ic ON i.item_category_id = ic.id
WHERE i.title = '<ITEMCODE>'
  AND i.is_rent_item = 1
  AND i.is_active = 1;
```

If searching by name, use LIKE against title and description. If multiple
matches, show them and ask the user to pick one.

**Replacement Cost logic**: Use the item's `replacement_markup_percent` first. If
NULL, fall back to the category's `replacement_markup_percent`. If both are NULL,
replacement cost equals purchase cost.

---

## Step 1.5 — Pull Active Sites

Query the active sites to pass to the build script. This makes the report
future-proof — any new site added to the system will automatically appear as a
row.

```sql
SELECT id, title FROM mli_sites WHERE is_active = 1 ORDER BY title;
```

Save the result as JSON to `/tmp/active_sites.json`. The build script maps known
short codes (DE → Delaware, NV → Nevada, NJ → New Jersey, etc.) to display
names; unknown codes are used as-is.

The ROR query in Step 3.5 should include these site IDs in the WHERE clause
(in addition to `site_id IS NULL` for the overall row).

---

## Step 2 — Pull Barcode Aging Data

Pull all active barcodes for the single item:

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
WHERE b.item_id = <item_id>
  AND b.is_active = 1
  AND (bi1.is_inactive = 0 OR bi1.is_inactive IS NULL)
ORDER BY b.created;
```

---

## Step 3 — Pull Open PO Data

```sql
SELECT
    poi.item_id,
    SUM(poi.quantity - poi.quantity_received) AS qty_on_po
FROM mli_purchase_order_items poi
JOIN mli_purchase_orders po ON poi.purchase_order_id = po.id
WHERE poi.item_id = <item_id>
  AND po.purchase_order_type_id = 1
  AND po.status_id IN (3, 6, 8, 9, 10, 11)
  AND poi.is_active = 1
  AND po.is_active = 1
GROUP BY poi.item_id;
```

---

## Step 3.5 — Pull ROR & Utilization Data (Per Site)

Pull from `mli_roi_rentals` for the rolling 12-month window, **grouped by
site_id** to get per-site ROR and utilization. Include both `site_id IS NULL`
(overall) and site_id IN (1, 3, 5) for Delaware, Nevada, New Jersey.

Site ID mapping: 1 = Delaware, 3 = Nevada, 5 = New Jersey, NULL = Overall.

```sql
SELECT
  r.site_id,
  SUM(r.owned_revenue_amount) AS total_owned_revenue,
  SUM(r.days) AS total_days,
  SUM(r.weeks_billed) AS total_weeks_billed,
  SUM(r.average_owned_quantity) AS sum_avg_owned,
  COUNT(*) AS num_months,
  (SELECT r2.replacement_cost_amount
   FROM mli_roi_rentals r2
   WHERE r2.item_id = <item_id>
     AND ((r2.site_id IS NULL AND r.site_id IS NULL) OR r2.site_id = r.site_id)
     AND ((r2.year = <start_year> AND r2.month >= <start_month>)
       OR (r2.year = <end_year> AND r2.month <= <end_month>))
   ORDER BY r2.year DESC, r2.month DESC LIMIT 1
  ) AS replacement_cost
FROM mli_roi_rentals r
WHERE r.item_id = <item_id>
  AND (r.site_id IS NULL OR r.site_id IN (1, 3, 5))
  AND ((r.year = <start_year> AND r.month >= <start_month>)
    OR (r.year = <end_year> AND r.month <= <end_month>))
GROUP BY r.site_id;
```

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

## Step 4 — Save Data and Build the Report

Save query results to JSON temp files, then run the build script:

```bash
python <skill-path>/scripts/build_report.py \
  --barcodes /tmp/item_aging_barcodes.json \
  --item /tmp/item_aging_item.json \
  --po-data /tmp/item_aging_po.json \
  --ror-data /tmp/item_aging_ror.json \
  --sites /tmp/active_sites.json \
  --output /tmp/<ItemCode>_Item_Aging.xlsx \
  --title "<ItemCode>"
```

The `--item` file is a single JSON object (not an array) with the item fields.
The `--ror-data` file is a JSON array with one record per site_id (including null
for overall). Each record has: `site_id`, `total_owned_revenue`, `total_days`,
`total_weeks_billed`, `sum_avg_owned`, `num_months`, `replacement_cost`.

### Row Layout

| Row | Site Label  | ROR/Util Source          |
|-----|-------------|--------------------------|
| 1   | Overall     | site_id IS NULL          |
| 2   | Delaware    | site_id = 1              |
| 3   | Nevada      | site_id = 3              |
| 4   | New Jersey  | site_id = 5              |

### Column Layout

| Col | Header              | Source |
|-----|---------------------|--------|
| A   | Site                | Row label: Overall / Delaware / Nevada / New Jersey |
| B   | ROR (12mo)          | Annual ROR from mli_roi_rentals per site |
| C   | Util (12mo)         | Utilization from mli_roi_rentals per site |
| D   | Avg Owned Qty       | Average owned quantity from mli_roi_rentals per site |
| E   | Current Owned Qty   | Current active barcode count per site |
| F   | Purchase Cost       | Item purchase cost (same all rows) |
| G   | Replacement Cost    | Item replacement cost (same all rows) |
| H   | Last Purchase Date  | Most recent barcode created date per site |
| I   | Currently On PO     | PO quantity (Overall row only) |
| J   | Avg BV (Under 2yrs) | Average book value of barcodes < 24 months per site |
| K   | Qty Under 2yrs      | Count of barcodes < 24 months per site |
| L   | Avg BV (Over 2yrs)  | Average book value of barcodes ≥ 24 months per site |
| M   | Qty Over 2yrs       | Count of barcodes ≥ 24 months per site |
| N   | Total Inventory     | Total active barcodes per site |
| —   | (black divider)     | Visual separator before 24+ Months aging buckets |
| O+  | Aging buckets       | See below |

### Aging Bucket Columns

Same as the category aging report — 6-month increments for first 3 years,
12-month increments beyond, with a black divider before 24+ Months:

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
- **7+ Years** — 84 months and up

### Title Row Hyperlink

The title row contains the ItemCode, description, and timestamp. The entire
merged row is hyperlinked to the item's portal page:

```
https://portal.mainlight.com/advantage/items/view/<item_id>?title=<item_title>&search.type=rent
```

### Formatting

- **Title row**: Navy background (#1F3864), white bold underlined Arial 13pt,
  merged across all columns, hyperlinked to portal
- **Header row**: Navy background (#1F3864), white bold Arial 10pt, centered
- **Data rows**: Alternating white / light blue (#DCE6F1), Arial 10pt
- **Percentage columns**: `0.0%` format (ROR and Utilization)
- **Currency columns**: `$#,##0.00` format (Purchase Cost, Replacement Cost, BV)
- **Date column**: `m/d/yyyy` format
- **Borders**: Thin light gray (#CCCCCC) on all cells
- **Frozen panes**: Freeze at the data start row so headers stay visible
- **Auto-filter**: Applied to the header row

---

## Step 5 — Recalculate and Verify

```bash
.venv/bin/python tools/recalc.py <output-path>.xlsx
```

Check that `total_errors` is 0.

---

## Step 6 — Deliver

Follow the standard report save workflow:

1. Check `/sessions/*/mnt/Current Reports/` for any pre-existing version
2. If a previous version exists, move it to `/sessions/*/mnt/Archive/`
3. Save the new report to `/sessions/*/mnt/Current Reports/`

Name the file: `<ITEMCODE>_Item_Aging <M-D-YYYY>.xlsx`

Use `present_files` to share the file with a summary: ItemCode, description,
total units, and site breakdown.
