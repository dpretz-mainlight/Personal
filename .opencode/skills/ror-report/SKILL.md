---
name: ror-report
description: >
  Custom Return on Replacement (ROR) report from Rental Advantage (mlidb)
  with arbitrary site-combination support. Recreates the RA "ROR Report"
  layout (Owned / Avg Owned / Annual ROR / Utilization / Owned Revenue /
  Total Replacement Value / Replacement / Average Cost / Total Owned Cost)
  but lets Dave pick ANY combination of sites (e.g. DE+NJ together) instead
  of being stuck with All-Sites-or-One-Site like the native RA report.
  ALWAYS pop three questions before running: (1) date range MM/DD/YYYY
  start + end, (2) sites multi-select checkbox, (3) categories multi-select
  with "All Categories" option. Use whenever Dave asks for an ROR report,
  custom ROR, combined-site ROR, NJ+DE combined ROR, ROR by category, or
  anything that maps to "Return on Replacement" reporting in RA — phrased
  casually like "run an ROR report", "pull ROR for moving lights combined
  NJ+DE", "what's our combined East Coast ROR", "ROR report for [category]".
  Do not run silently — always confirm the three runtime inputs first.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "ror-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/ror-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Custom ROR Report (with arbitrary site combinations)

Recreates Rental Advantage's native "ROR Report" but lets Dave pick any
combination of sites — including viewing each isolated site PLUS a
combined view of the selected sites in the same workbook. Per-site math
matches RA's portal exactly (verified to the decimal against the
LEXSPIDERBOX and ROBEIFORTE rows of the published Apr 2025–Mar 2026
report). The combined view is computed bottom-up by aggregating per-site
monthly rows so any subset of sites — like NJ+DE alone, or DE+NV alone —
returns mathematically consistent numbers.

## Runtime — ALWAYS ASK Dave Three Questions First

Use the `AskUserQuestion` tool to collect these before doing any work:

1. **Date range** — Start date and End date in **MM/DD/YYYY** format.
   Both inclusive. The skill aligns to whole months: start snaps to the
   first of the start month, end snaps to the last day of the end month.
2. **Sites** — Multi-select checkbox. Default options are the four
   currently-active sites: **DE / NJ / NV / MC**. If the date range
   crosses periods when **TN** (closed in 2025) had activity, also offer
   TN as an option. Multiple sites can be selected.
3. **Categories** — Multi-select checkbox. Options are the rental
   categories (`MOVLIGHT`, `LEDLIGHT`, `CONSOLES`, `TRUSS`, `DISTRO`,
   `ASTERA`, `STROBES`, `CONVFIXT`, `SMKANDEFF`, `FOLLOWSPOT`,
   `SPECIALTY`, `LENSTUBES`, `SOURCE4`, `DIAGNOSTICS`, `GRIPGEAR`,
   `CABLE`, etc.) plus an **"All Categories"** option that grabs every
   active rental category.

Don't guess. If any of the three answers are missing, ask again.

## Methodology (Verified Against RA Portal)

All numbers come from `mli_roi_rentals` — the precomputed monthly rollup
table Rental Advantage maintains. For each (item, site, year, month) row
the table stores `owned_quantity`, `average_owned_quantity`, `days`,
`weeks_billed`, `owned_revenue_amount`, `owned_cost_amount`,
`average_cost_amount`, and `replacement_cost_amount`. Per-site rows have
`site_id` populated; the Overall (all-sites) row has `site_id IS NULL`.

### Period definitions

- **Period months** = whole calendar months between the user's start and
  end dates, inclusive. Always use full months — e.g. 4/1/2025 → 3/31/2026
  is 12 months.
- **N_data_months** for a given site (or site combination) = count of
  distinct (year, month) rows that have any data for that site within the
  period. May be less than the full period if the site didn't have
  inventory the whole time.

### Formulas — one number per (item, site_view) cell

Let `R` = mli_roi_rentals rows in the period for the (item, site_view).
For combined site views, sum per-site rows month-by-month first, then
treat the result as a single virtual site_view.

```
N_data_months      = count of distinct months in R
M_period           = count of months in the user's date range
sum_days           = SUM(days)               across R
sum_avg            = SUM(average_owned_quantity)  across R
sum_rev            = SUM(owned_revenue_amount)    across R
sum_weeks_billed   = SUM(weeks_billed)            across R

Owned (display)         = owned_quantity on the LAST month of R
Total Owned Cost        = owned_cost_amount on the LAST month of R
Replacement (per unit)  = replacement_cost_amount on the LAST month of R
                          (= items.purchase_cost × (1 + markup%))
Total Replacement Value = Owned (display) × Replacement
Average Cost            = AVG(average_cost_amount) over R (simple mean)

Avg Owned (display) = CEILING( sum_avg / M_period )
Avg Owned (math)    = sum_avg / N_data_months     # raw, no ceiling for util
Avg Owned (ROR)     = CEILING( sum_avg / N_data_months )

Annualized Revenue = sum_rev × 365 / sum_days
Annual ROR         = Annualized Revenue / ( Avg Owned (ROR) × Replacement )

Weeks Owned        = Avg Owned (math) × sum_days / 7
Utilization        = sum_weeks_billed / Weeks Owned
```

For the Combined view across multiple selected sites: build a synthetic
monthly row per month by summing `owned_quantity`, `average_owned_quantity`,
`weeks_billed`, `owned_revenue_amount`, `owned_cost_amount` across the
selected sites for that month; carry `days` and `replacement_cost_amount`
through unchanged (they're item-level, not site-level); compute
`average_cost_amount` for the combined-month as
`combined_owned_cost / combined_owned_qty`. Then apply the same formulas
above to the combined month-set.

### Known edge case

For sites with very partial data within the period (e.g. a site that
only had activity for 5 of the 12 months), RA's portal sometimes shows
ROR numbers that differ from the trend-analysis-verified formula by
1–3 percentage points. Verified to the decimal for sites with continuous
data (Overall, DE, NJ, NV for LEXSPIDERBOX and ROBEIFORTE Apr2025–Mar2026).
Document this in the methodology tab of the workbook.

## Step 1 — Resolve Active Sites and Categories

```sql
-- Active sites + any site that had any roi_rentals activity in the window
SELECT s.id, s.title, s.is_active,
       (SELECT COUNT(*) FROM mli_roi_rentals r
         WHERE r.site_id = s.id
           AND ( (r.year = <start_year> AND r.month >= <start_month>)
              OR (r.year > <start_year> AND r.year < <end_year>)
              OR (r.year = <end_year> AND r.month <= <end_month>) )
       ) AS rows_in_window
FROM mli_sites s
WHERE s.is_active = 1
   OR EXISTS ( SELECT 1 FROM mli_roi_rentals r
                WHERE r.site_id = s.id
                  AND ( (r.year = <start_year> AND r.month >= <start_month>)
                     OR (r.year > <start_year> AND r.year < <end_year>)
                     OR (r.year = <end_year> AND r.month <= <end_month>) ) )
ORDER BY s.is_active DESC, s.title;

-- Categories with at least one active rental item
SELECT ic.id, ic.title, ic.replacement_markup_percent
FROM mli_item_categories ic
WHERE EXISTS (SELECT 1 FROM mli_items i
              WHERE i.item_category_id = ic.id
                AND i.is_rent_item = 1 AND i.is_active = 1)
ORDER BY ic.title;
```

Save to `/tmp/ror_sites.json` and `/tmp/ror_categories.json`.

## Step 2 — Pull All Items and Their Monthly Rows

```sql
-- All active rental items in the chosen categories
SELECT i.id, i.title, i.description, i.item_category_id,
       ic.title AS category_title,
       i.purchase_cost, i.replacement_markup_percent,
       ic.replacement_markup_percent AS cat_markup
FROM mli_items i
JOIN mli_item_categories ic ON ic.id = i.item_category_id
WHERE i.is_rent_item = 1 AND i.is_active = 1
  AND ic.id IN (<chosen_category_ids>)
ORDER BY ic.title, i.description;
```

Save to `/tmp/ror_items.json`.

```sql
-- All monthly rollup rows for those items, for the selected sites, in the window
SELECT r.item_id, r.site_id, r.year, r.month,
       r.days, r.owned_quantity, r.average_owned_quantity,
       r.weeks_billed, r.owned_revenue_amount,
       r.owned_cost_amount, r.average_cost_amount,
       r.replacement_cost_amount
FROM mli_roi_rentals r
WHERE r.item_id IN (<item_ids>)
  AND r.site_id IN (<chosen_site_ids>)
  AND (  (r.year = <start_year> AND r.month >= <start_month>)
       OR (r.year >  <start_year> AND r.year <  <end_year>)
       OR (r.year = <end_year>   AND r.month <= <end_month>) )
ORDER BY r.item_id, r.site_id, r.year, r.month;
```

Save to `/tmp/ror_rentals.json`.

Skip the `site_id IS NULL` Overall rows — the script will rebuild the
Combined view by summing the per-site rows the user actually selected.
This is the whole point of the skill.

## Step 3 — Build the Report

```bash
python <skill-path>/scripts/build_report.py \
  --items /tmp/ror_items.json \
  --rentals /tmp/ror_rentals.json \
  --sites /tmp/ror_sites.json \
  --categories /tmp/ror_categories.json \
  --selected-sites "DE,NJ,NV,MC" \
  --selected-categories "MOVLIGHT,LEDLIGHT" \
  --start-date "04/01/2025" \
  --end-date "03/31/2026" \
  --output "/tmp/ror_output.xlsx"
```

`--selected-sites` is a comma-separated list of site IDs the user chose.
`--selected-categories` is a comma-separated list of category IDs (or the
literal token `ALL`).

## Workbook Structure (rollup only — no item detail tabs)

### Tab 1 — ROR Report

A single rollup tab matching the RA portal's "ROR Report" layout. One
parent item row per ItemCode, with indented per-site rows beneath, plus
a **"Combined (selected)"** row at the end of each item group.

Columns (left to right):

| Col | Header                  | Source |
|-----|-------------------------|--------|
| A   | Category / Item / Site  | Item description for parent; site title for child; "Combined (selected)" for the combined-row |
| B   | Owned                   | Last-month owned_quantity |
| C   | Avg Owned               | CEILING(sum_avg / M_period) |
| D   | Annual ROR              | Per the formula |
| E   | Utilization             | Per the formula |
| F   | Owned Revenue           | sum_rev |
| G   | Total Replacement Value | Owned (display) × Replacement |
| H   | Replacement             | Last-month replacement_cost_amount |
| I   | Average Cost            | AVG(average_cost_amount) |
| J   | Total Owned Cost        | Last-month owned_cost_amount |

**Section structure per ItemCode:**

1. Parent row — bold, indented level 0, shows the COMBINED-OF-ALL-SELECTED
   numbers (so the parent line by itself is "all selected sites together").
   Item title is hyperlinked to the portal.
2. One indented child row per selected site that had data (level 1).
3. If two or more sites are selected: one final **"Combined (selected)"
   row in italic** at the end of the item group (level 1). This row's
   numbers must equal the parent row by construction — it exists for
   visual clarity so Dave sees the combined-site math next to the
   per-site rows. Highlight it with a light-purple fill.

**TOTAL footer row**: weighted aggregates across all displayed items for
the COMBINED-OF-ALL-SELECTED column slice only:

- Owned = Σ Owned across items
- Owned Revenue = Σ rev
- Total Replacement Value = Σ (Owned × Replacement)
- Total Owned Cost = Σ Total Owned Cost
- Weighted ROR = Σ Annualized Rev / Σ (Avg Owned (ROR) × Replacement)
- Weighted Utilization = Σ weeks_billed / Σ Weeks Owned
- Avg Cost = Σ Total Owned Cost / Σ Owned (rough cost-weighted avg)

Use **SUMPRODUCT-style math** — don't average percentages.

### Tab 2 — Methodology

The full formulas in plain English, the period the user requested, the
sites they selected, the categories included, generated-on timestamp,
database (mlidb), and the known-edge-case note about short-data-window
sites. List the verified-against-portal rows.

## Formatting Conventions

- **Title block**: Navy `#1F3864`, white bold Arial 13pt, merged across
  all 10 columns. Includes "Custom ROR Report — <Category(ies)> —
  <MM/DD/YYYY> to <MM/DD/YYYY> — Sites: <list>".
- **Subtitle row** below the title: Italic gray, shows the Combined site
  set in bold, e.g. *Combined view: NJ + DE + NV.*
- **Header row**: Navy `#1F3864`, white bold Arial 10pt, centered.
- **Parent (item) rows**: Bold, light-blue `#DDEBF7` fill, font size 10pt.
  Item title hyperlinked to portal:
  `https://portal.mainlight.com/advantage/items/view/<item_id>?title=<title>&search.type=rent`
- **Per-site child rows**: White or alternating white/very-light-gray.
  Indented (column A) one tab.
- **Combined (selected) row** (italic): light-purple fill `#E9D8F2`,
  italic font, indented one tab. Only emitted when ≥ 2 sites are
  selected.
- **TOTAL footer row**: Bold, navy `#1F3864` background, white text, all
  caps "TOTAL".
- **Percent cells**: `0.00%` format.
- **Currency cells**: `$#,##0.00` format.
- **Borders**: Thin light-gray `#CCCCCC` on all data cells.
- **Conditional formatting on Annual ROR (col D) for parent rows only:**
  - At or above target (per-category target from the trend-analysis
    `config/targets.json`): fill `#C6EFCE` (green), font `#006100`
  - Within 5 pts below target: fill `#FFEB9C` (yellow), font `#9C5700`
  - More than 5 pts below target: fill `#FFC7CE` (red), font `#9C0006`
- **Frozen panes**: Freeze at row 4 (below title + subtitle + header) and
  column B (so col A is always visible).
- **Auto-filter**: Applied to the header row.
- **Column widths**: Col A 38, B-C 12, D-E 14, F-J 18.

## Step 4 — Save and Deliver

Per Dave's CLAUDE.md rules:
- Reports live in `/sessions/*/mnt/Claude/Current Reports/`
- Archive old versions to `/sessions/*/mnt/Claude/Archive/`

Filename format: `ROR Report - <Category(ies)> - <M-D-YYYY>.xlsx`
Examples:
- `ROR Report - MOVLIGHT - 5-11-2026.xlsx`
- `ROR Report - All Categories - 5-11-2026.xlsx`
- `ROR Report - MOVLIGHT+LEDLIGHT - 5-11-2026.xlsx`

1. Check `Current Reports/` for any file starting with `ROR Report -` and
   matching the same category/site/date combination.
2. If one exists, move it to `Archive/`.
3. Save the new workbook to `Current Reports/`.
4. Also save a copy to the outputs folder so `present_files` works.
5. Recalc formulas via the xlsx skill's recalc helper:
   ```bash
   .venv/bin/python tools/recalc.py <path>.xlsx
   ```
6. Use `present_files` with a 3-line summary: number of items, period,
   weighted Combined ROR vs targets.

## Validation Cases (don't break these)

| Item            | Site    | Period           | Expected ROR | Expected Util |
|-----------------|---------|------------------|--------------|---------------|
| ROBEIFORTE      | Overall | Apr2025–Mar2026  | 22.30%       | 24.77%        |
| ROBEIFORTE      | DE      | Apr2025–Mar2026  | 27.84%       | 28.04%        |
| ROBEIFORTE      | NV      | Apr2025–Mar2026  | 16.22%       | 18.66%        |
| ROBEIFORTE      | NJ      | Apr2025–Mar2026  | 23.18%       | 27.33%        |
| LEXSPIDERBOX    | Overall | CY2025           | 13.88%       | (verified)    |

If new test runs miss these values, do NOT ship — debug first.
