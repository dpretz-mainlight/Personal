---
name: trend-analysis-report
description: >
  Generates a formatted Excel ROR, ROA, and Utilization trend-analysis
  workbook from the Rental Advantage (mlidb) database for a category or a
  single ItemCode. Use whenever Dave asks for a trend analysis, ROR trend,
  utilization trend, YoY comparison, seasonality analysis, monthly ROR
  breakdown, or any request about whether a rental item or category is
  hitting its ROR target over time — even phrased casually like "run the
  trend on DISTRO", "how has the iForte performed YoY", "monthly utilization
  for Consoles since 2022", "trend report on LED", or "pull the ROR history
  on TYGT10IND". The user provides either a category name (e.g., DISTRO,
  MOVINGLIGHT, LEDLIGHT) or a single ItemCode. Lookback starts March 2021
  (hard earliest) through the most recent complete month. Always use for
  trend, seasonality, and YoY ROR/utilization work.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "trend-analysis-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/trend-analysis-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Trend Analysis Report (ROR + Utilization, YoY + Monthly)

Generates a professional Excel workbook showing ROR and utilization trends
across years and months, for a single category or a single ItemCode. Compares
performance against Dave's per-category ROR targets:

- **Consoles**: 45%
- **Moving Lights**: 45%
- **LED**: 60%
- **Astera**: 60%
- **Truss**: 40%
- **Distro**: 40%
- **Default** (all other categories): 38%

Targets live in `config/targets.json` and are editable without touching code.

## What You Need From the User

Exactly one of:

- A category name (`DISTRO`, `MOVINGLIGHT`, `LEDLIGHT`, `TRUSS`, `CONSOLES`, etc.)
- A specific ItemCode (`LEX12208VS`, `TYGT10IND`, etc.)

Auto-detect by checking categories first, then items.

## Methodology — Where ROR, ROA, and Utilization Come From

All ROR, ROA, and utilization math comes from `mli_roi_rentals`, Rental
Advantage's precomputed monthly rollup table. This matches the exact numbers
RA shows in the portal and matches the methodology used in the
category-aging-report skill. Never recompute from raw orders — always
aggregate from `mli_roi_rentals`. ROA additionally uses the per-item
`purchase_cost` field from `mli_items`.

### Formulas (match Rental Advantage exactly)

For any set of months with overall (site_id IS NULL) rows:

```
Avg Owned         = SUM(average_owned_quantity) / num_months
Ceiling Avg Owned = CEILING(Avg Owned)
Revenue           = SUM(owned_revenue_amount)
Annualized Rev    = Revenue / SUM(days) × 365
Replacement Cost  = items.purchase_cost × (1 + markup%)    ← RA-matching
Total Replacement = Ceiling Avg Owned × Replacement Cost
Annual ROR        = Annualized Rev / Total Replacement

Total Actual      = Ceiling Avg Owned × items.purchase_cost
Annual ROA        = Annualized Rev / Total Actual

Weeks Owned       = Avg Owned × SUM(days) / 7
Utilization       = SUM(weeks_billed) / Weeks Owned
```

**ROR vs ROA.** ROR is the return against the cost to *replace* a unit today
(purchase cost × markup) — the "one more unit" ROI. ROA is the return against
the *actual* cash we spent originally per the PO. For mature fleets, ROA is
typically meaningfully higher than ROR because older inventory was bought at
historical prices below today's replacement cost. ROA answers "how has the
invested capital performed?"; ROR answers "is it worth adding another unit?".
Target bands apply only to ROR — ROA is a raw return figure.

If `items.purchase_cost` is zero/missing for an item, ROA shows blank — treat
this as a data-cleanup flag.

**Important — replacement cost source.** The `replacement_cost_amount` column
stored on each `mli_roi_rentals` row is *not* what Rental Advantage's ROR
report uses as its denominator. That stored column tracks a depreciated book
value and produces different (lower) ROR numbers than the portal. Always use
`items.purchase_cost × (1 + replacement_markup_percent / 100)` (falling back
to the category's `replacement_markup_percent` when the item-level markup is
null). Verified against LEXSPIDERBOX 2025 in the RA portal: Overall 13.88%,
NV 1.87%, NJ 25.96% all match the derived formula to the decimal.

For **calendar-year ROR/Util**: apply the formulas to all months in that year.
For **monthly ROR/Util**: treat that single month as its own window (the
annualization × 365/days still applies — this converts the month's run-rate
to an annual-equivalent figure so months are comparable against the yearly
category target).

### The Rolling TTM Window

"TTM" (trailing 12 months) = the 12 completed months ending with the most
recently completed month. If today is April 20, 2026, TTM = April 2025 →
March 2026. This matches the category-aging-report methodology.

### Per-Site Quirk — Cross-Site Revenue

Rental Advantage sometimes writes a rental's revenue to the site that billed
it even if that site has `average_owned_quantity = 0` (cross-site shipments).
This produces per-site rows with revenue but no inventory. To match RA's
portal Utilization numbers exactly, include those rows in per-site Annual
Summary totals — RA counts them in both the numerator (revenue, weeks
billed) and in the `num_months` denominator used for avg-owned. A "N
month(s) cross-site" note is added to the year's row in the Notes column so
the reader sees that some of the period's revenue was cross-site billing.

**Known DE ROR discrepancy.** On the LEXSPIDERBOX 2025 test, Overall / NV /
NJ per-site ROR match the RA portal to the decimal with the derived
replacement-cost formula. Delaware's ROR in RA (5.19%) is exactly half of
what `mli_roi_rentals` implies (10.38%), while Delaware's Utilization
matches exactly (21.18%). RA appears to apply an internal cross-site
allocation rule to DE's billed revenue that the monthly rollup table
doesn't expose. The rest of the numbers are exact — flag this as a known
edge case for sites that bill cross-site inventory they don't own.

On the monthly-grid cells (separate from the Annual Summary totals),
cross-site months still render as "×" with a tooltip to make the underlying
pattern visible at a glance.

---

## Step 1 — Resolve the Input

Determine whether the input is a category or an ItemCode.

```sql
-- Category first
SELECT id, title FROM mli_item_categories
WHERE title LIKE '%<input>%' ORDER BY title;

-- Then try items
SELECT i.id, i.title, i.description, i.item_category_id, ic.title AS category_title,
       i.purchase_cost, i.useful_life_months, i.replacement_markup_percent,
       ic.replacement_markup_percent AS category_markup_percent
FROM mli_items i
LEFT JOIN mli_item_categories ic ON i.item_category_id = ic.id
WHERE (i.title = '<input>' OR i.title LIKE '%<input>%' OR i.description LIKE '%<input>%')
  AND i.is_rent_item = 1 AND i.is_active = 1
ORDER BY i.title;
```

If the input matches a category: pull all active rental items in that category
(same query as the category-aging-report skill). Capture each item's
`id`, `title`, `description`, `purchase_cost`, `useful_life_months`,
`replacement_markup_percent`, `category_markup_percent`, `category_title`.

If the input matches a single item title exactly, use just that item.

**Include all active items even with no rental history** — the user wants
visibility into newly received SKUs.

---

## Step 2 — Pull Monthly Rollup Data

For all matched items, pull all monthly rows from `mli_roi_rentals` from the
start date forward. The hard earliest start is **March 2021** — do not pull
data older than that. The end date is the most recently completed month.

```sql
SELECT r.item_id, r.site_id, r.year, r.month,
       r.days, r.average_owned_quantity, r.weeks_billed,
       r.owned_revenue_amount, r.replacement_cost_amount
FROM mli_roi_rentals r
WHERE r.item_id IN (<item_ids>)
  AND (r.site_id IS NULL OR r.site_id IN (<active_site_ids>))
  AND ( (r.year = 2021 AND r.month >= 3) OR r.year > 2021 )
  AND NOT ( r.year = <current_year> AND r.month > <last_complete_month> )
ORDER BY r.item_id, r.site_id, r.year, r.month;
```

Save the results to `/tmp/trend_rentals.json`.

Also pull active sites (for dynamic site columns/grids):

```sql
SELECT id, title FROM mli_sites WHERE is_active = 1 ORDER BY title;
```

Save to `/tmp/active_sites.json`.

Also pull current active barcode counts per item/site (for reference context
on each item tab):

```sql
SELECT b.item_id, COALESCE(s.title, 'Unknown') AS site, COUNT(*) AS qty
FROM mli_barcodes b
LEFT JOIN mli_barcode_inventories bi1 ON bi1.barcode_id = b.id
  AND bi1.id = (SELECT MAX(bi2.id) FROM mli_barcode_inventories bi2 WHERE bi2.barcode_id = b.id)
LEFT JOIN mli_sites s ON b.site_id = s.id
WHERE b.item_id IN (<item_ids>)
  AND b.is_active = 1
  AND (bi1.is_inactive = 0 OR bi1.is_inactive IS NULL)
GROUP BY b.item_id, s.title;
```

Save to `/tmp/trend_current_qty.json`.

---

## Step 3 — Build the Report

Run the build script:

```bash
python <skill-path>/scripts/build_report.py \
  --items /tmp/trend_items.json \
  --rentals /tmp/trend_rentals.json \
  --current-qty /tmp/trend_current_qty.json \
  --sites /tmp/active_sites.json \
  --targets <skill-path>/config/targets.json \
  --input-label "DISTRO" \
  --input-type "category" \
  --output /tmp/DISTRO_Trend_Analysis.xlsx
```

`--input-type` is either `category` or `item`. If `category`, `--input-label`
should match a category title so the target lookup works (e.g. `DISTRO` →
40%). If `item`, `--input-label` can be the ItemCode and the script will pull
the target from the item's own category.

---

## Workbook Structure

### Tab 1 — Category Rollup (or "Item Summary" for single-item mode)

One row per ItemCode with the following columns:

| Col | Header                | Source |
|-----|-----------------------|--------|
| A   | ITEMCODE              | `i.title`, hyperlinked to portal |
| B   | Description           | `i.description` |
| C   | Current Qty           | Count of active barcodes |
| D   | Replacement Cost      | `purchase_cost × (1 + replacement_markup_percent/100)` — matches RA's ROR report (falls back to latest `replacement_cost_amount` only if item has no purchase_cost) |
| E   | ROR TTM               | Rolling 12-mo Annual ROR (matches category-aging-report) |
| F   | ROA TTM               | Rolling 12-mo Annual ROA (actual-cost return) |
| G   | ROR — Prior Full CY   | ROR for the most recent completed calendar year (e.g., 2025) |
| H   | ROR — 2 CY Back       | ROR for the calendar year before that (e.g., 2024) |
| I   | YoY Δ ROR             | G − H (percentage-point change) |
| J   | Util TTM              | Trailing 12-mo utilization |
| K   | Util — Prior Full CY  | Utilization for the most recent completed calendar year |
| L   | Util — 2 CY Back      | Utilization for the year before |
| M   | YoY Δ Util            | K − L |
| N   | Target                | ROR target from targets.json (category-resolved) |
| O   | ROR vs Target         | TTM ROR − target |
| P   | First Month of Data   | Earliest month the item appears in mli_roi_rentals |
| Q   | Category              | Category title |

**Totals row at the bottom**: category-wide weighted ROR, ROA, and utilization.
- Weighted ROR = Σ(annualized revenue) / Σ(total replacement)
- Weighted ROA = Σ(annualized revenue) / Σ(ceiling avg owned × items.purchase_cost) — items w/ zero purchase_cost are excluded from the denominator
- Weighted Utilization = Σ(weeks_billed) / Σ(weeks_owned)
Use SUMPRODUCT-style math, not a simple AVERAGE — averages of percentages
don't represent the real category ROR/ROA.

**Conditional formatting on the ROR columns (E, G, H only):**
- At or above target: fill `#C6EFCE` (green), font `#006100`
- Within 5 pts below target: fill `#FFEB9C` (yellow), font `#9C5700`
- More than 5 pts below target: fill `#FFC7CE` (red), font `#9C0006`

Target for each ItemCode is resolved from the item's category via `targets.json`.

### Tab 2+ — One Per ItemCode

Each item tab has **Overall + one section per active site** (DE, NJ, NV, MC).
For each section, two grids stacked:

**Grid 1 — Annual Summary**

| Year | Avg Owned Qty | Revenue | Weeks Billed | Annualized ROR | Annualized ROA | Utilization | vs Target | Notes |
|------|---------------|---------|--------------|----------------|----------------|-------------|-----------|-------|
| 2021* | ... | ... | ... | ... | ... | ... | ... | ... |
| 2022 | ... | ... | ... | ... | ... | ... | ... | ... |
| 2023 | ... | ... | ... | ... | ... | ... | ... | ... |
| 2024 | ... | ... | ... | ... | ... | ... | ... | ... |
| 2025 | ... | ... | ... | ... | ... | ... | ... | ... |
| 2026 YTD | ... | ... | ... | ... | ... | ... | ... | ... |
| TTM | ... | ... | ... | ... | ... | ... | ... | ... |

(*) 2021 shows "Mar–Dec" label since that's the hard earliest.

Years with zero data show blank cells (not 0%), so new items don't look like
catastrophic performers.

**Grid 2 — Monthly Detail**

Rows = years (2021–current). Columns = months (Jan–Dec). Each cell shows
the metric. Produce **four stacked monthly grids per section**, one per metric:
1. ROR %
2. Utilization %
3. Revenue ($)
4. Avg Owned Qty

Below each monthly grid, a **Seasonal Average** row showing the average of each
month across all years for that metric. This is what makes "when is this item
heavily utilized" visually obvious.

**Conditional formatting on monthly grids:**
- ROR cells: same target-based three-color scheme as the rollup tab
- Utilization cells: 3-color scale heatmap (red low → yellow mid → green high),
  min 0%, midpoint 50%, max 100%
- Revenue cells: 2-color scale (white → blue) relative to max for that item
- Avg Owned Qty cells: no conditional formatting (it's a count)

**Per-site quirk handling**: When a site has `avg_owned = 0` but non-zero
revenue in a month (cross-site billing), the monthly ROR cell shows the string
"×" with a light-gray background and a cell comment explaining "Cross-site
revenue — this site billed the rental but did not own the inventory." The
utilization cell in that case is blank, and the annual-summary row for that
site in that year skips those months when computing the annual ROR
(using only months where that site actually owned inventory).

### Tab N — Methodology

Last tab in the workbook. Contains:
- The formulas in plain English
- Definition of TTM
- The target table (pulled from `targets.json`)
- Notes on the 2021 data cutoff and cross-site-revenue handling
- Timestamp of when the report was generated + database the numbers came from

---

## Formatting Conventions (match the other reports)

- **Title row**: Navy background `#1F3864`, white bold Arial 13pt, merged
- **Header rows**: Navy `#1F3864`, white bold Arial 10pt, centered
- **Data rows on rollup tab**: Alternating white / light-blue `#DCE6F1`,
  Arial 10pt
- **Percentage cells**: `0.0%` format
- **Currency cells**: `$#,##0.00` format
- **Section headers on item tabs** (e.g., "Overall", "Delaware"):
  Light-navy `#305496` band, white bold, merged across the grid
- **Subsection headers** (e.g., "Annual Summary", "Monthly ROR %"):
  Medium-blue `#4472C4` band, white bold
- **Borders**: Thin light-gray `#CCCCCC` on all data cells
- **ITEMCODE hyperlinks**: Font `#1155CC` underlined, link format
  `https://portal.mainlight.com/advantage/items/view/<item_id>?title=<title>&search.type=rent`
- **Frozen panes**: On the rollup tab, freeze at the first data row. On item
  tabs, freeze the top left of each grid isn't practical — don't freeze
- **Auto-filter**: Applied to the rollup tab header row only
- **Column widths**: Auto-sized with sensible minimums

---

## Step 4 — Save and Deliver

Per Dave's global CLAUDE.md rules, reports live on his Mac at
`~/Desktop/Claude/Current Reports/` with prior versions archived to
`~/Desktop/Claude/Archive/`. In Cowork those mount at:

- VM: `/sessions/*/mnt/Current Reports/`
- VM: `/sessions/*/mnt/Archive/`

If these paths aren't mounted yet, use `request_cowork_directory` with
`path: "~/Desktop/Claude/Current Reports"` and `path: "~/Desktop/Claude/Archive"`
to mount them before saving.

Then:

1. Check `/sessions/*/mnt/Current Reports/` for any prior version of this report
2. If one exists, move it to `/sessions/*/mnt/Archive/`
3. Save the new workbook to `/sessions/*/mnt/Current Reports/`
4. Also save a copy to `/sessions/*/mnt/outputs/` so the `present_files` link
   works for Dave to download directly from the chat UI.

Filename format: `<INPUT>_Trend_Analysis MM-DD-YYYY.xlsx` (single-digit
months/days, no leading zeros). Examples:
- `DISTRO_Trend_Analysis 4-20-2026.xlsx`
- `LEX12208VS_Trend_Analysis 4-20-2026.xlsx`

After saving, recalculate formulas:

```bash
.venv/bin/python tools/recalc.py <output-path>.xlsx
```

Then use `present_files` with a succinct summary covering:
- Number of items analyzed
- Lookback window (e.g., "Mar 2021 – Mar 2026")
- TTM category ROR vs target (e.g., "DISTRO TTM ROR 38.4% vs 40% target")
- Count of items above / at / below target
- Any items flagged as "No History" (received but never rented)

---

## Future — PowerPoint Executive Version

Dave plans to extend this into a PowerPoint for executive review. When that
comes, the PPT should pull the same cached JSON data so numbers match the
xlsx exactly. Plan for a `--format pptx` flag on `build_report.py`, or a
separate `build_pptx.py` sharing the calculation module. Chart each item's
YoY ROR trend, one slide per item, with the target line overlaid.
