---
name: "rental-budget-vs-actual"
description: "Generates a formatted Excel Rental Revenue Budget vs Actual workbook (NET OF customer credits) from the Rental Advantage (mlidb) database for a full calendar year, broken out by month, by quarter (Q1–Q4), and full-year combined, with a per-site tab. Closed months show actual billed revenue net of credits; the current and future months show booked pipeline. Use this skill whenever Dave asks for a budget vs actual report, rental revenue vs budget, revenue attainment, budget variance, \"how are we tracking to budget\", monthly/quarterly revenue budget comparison, or any request comparing rental revenue against budget — even phrased casually like \"run the budget vs actual\", \"rental revenue report\", \"how's rental tracking to plan\", or \"budget variance report\". The only optional input is the calendar year (defaults to current year; in January defaults to the prior full year). Always use this skill for rental budget-vs-actual reporting."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "rental-budget-vs-actual".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/rental-budget-vs-actual/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Rental Revenue — Budget vs Actual (Net of Credits)

Compares rental revenue against budget for a full calendar year, **net of customer
credits**, broken out three ways: by month, by quarter (Q1–Q4), and full-year
combined. Closed months are shown at actual; not-yet-closed months use booked
pipeline. Built from RA `mli_site_budgets` (order_type_id = 1, RENT).

## Output Structure

One workbook **`Rental Budget vs Actual <YEAR>.xlsx`** with four tabs:

- **Summary** — "By Month & Quarter" table (12 months with a Q1–Q4 subtotal row
  after each quarter and a FULL YEAR total), a "Quarter Summary" table showing
  confirmed net plus tentative-hold upside, a **"Year-over-Year — Net Revenue vs
  prior year"** table (Q1–Q4 + Full Year), methodology notes, and a Budget-vs-Net
  bar chart.
- **By Site** — DE / NV / NJ each with 12 months + Q1–Q4 + full-year subtotals.
- **Prior Year `<YEAR-1>`** — the previous calendar year by quarter (Budget, Net
  Revenue, Attainment) with a Data Status flag on any quarter missing month-end
  actuals.
- **Data** — the raw source pull for both years (blue inputs), Net formula derivation.

**Key metric is NET REVENUE = Gross Billed (`end_billed`) − Customer Credits
(`end_credited`).** Variance ($) = Net − Budget. Attainment = Net ÷ Budget.

**YoY comparison is on NET ACTUALS, not budget.** For each quarter the script
compares current-year Net vs prior-year Net. It auto-detects prior-year months whose
month-end snapshot is missing (summed `end_billed` = 0 while budget > 0), flags any
quarter that contains one as INCOMPLETE on the Prior Year tab, and shows the YoY %
for that quarter as **n/a** (not comparable). Quarters where the current year has
not started yet also show n/a.

## Scope & Conventions

- Order type: **RENT only** (`order_type_id = 1`). Excludes Used Sales, Sub-Rental,
  Service, Production.
- Sites: **DE (1) + NV (3) + NJ (5)**. Corporate/MC (7) has no rental revenue;
  FL and TN (closed 2025-07-01) are not populated and are excluded.
- Closed months → **actual, net of credits**. Current + future months → **booked
  pipeline** (RA `projected`); no credits applied to pipeline. Tentative holds
  (`projected_unconfirmed`) are shown as upside in the Quarter Summary only.

---

## Step 1 — Determine target year and closed-through month

Get today's date (`date +%Y-%m-%d` via bash). Then:

- **If the current month is January (month = 1):** report the **entire previous
  calendar year**. Set `TARGET_YEAR = current_year − 1` and `CLOSED_THROUGH = 12`
  (all 12 months are closed/actual).
- **Otherwise:** report the **current calendar year**. Set
  `TARGET_YEAR = current_year` and `CLOSED_THROUGH = current_month − 1` (every month
  before the current month is closed/actual; the current month and all later months
  are booked pipeline).

If Dave explicitly names a year, use that year; treat it as fully closed
(`CLOSED_THROUGH = 12`) if it is a past year, otherwise apply the rule above.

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

## Step 2 — Query the database

Run via the Rental Advantage DB connector (see **Database Access** above). Pull BOTH the target year
and the prior year (for the comparison tab), substituting the years:

```sql
SELECT site_id, year, month, budget, end_billed, end_credited, projected, projected_unconfirmed
FROM mli_site_budgets
WHERE year IN (TARGET_YEAR, TARGET_YEAR-1) AND order_type_id = 1 AND site_id IN (1,3,5)
ORDER BY year, site_id, month;
```

This returns 72 rows (2 years × 3 sites × 12 months). `end_billed` = month-end final
billed revenue (actual). `end_credited` = customer credits to back out. `projected` =
confirmed booked pipeline. `projected_unconfirmed` = tentative/unconfirmed holds.

NOTE: prior-year month-end snapshots can be missing for some months (e.g. Feb–Apr
2025 are $0 across all sites). Do NOT patch these — the build script auto-detects
them, flags the affected quarters as INCOMPLETE on the Prior Year tab, and suppresses
their YoY %. Never substitute a budget-basis comparison for the gap.

---

## Step 3 — Assemble the JSON payload

Map site_id → code (1→DE, 3→NV, 5→NJ) and build a 12-element list per site
(index 0 = January) for BOTH years. Write `/tmp/rba_payload.json`:

```python
import json
sm={1:'DE',3:'NV',5:'NJ'}
data ={'DE':[None]*12,'NV':[None]*12,'NJ':[None]*12}   # target year (with pipeline)
pdata={'DE':[None]*12,'NV':[None]*12,'NJ':[None]*12}    # prior year (actuals only)
for row in rows:  # rows = query results from Step 2
    code=sm[row['site_id']]; i=row['month']-1
    if int(row['year'])==TARGET_YEAR:
        data[code][i]={'budget':float(row['budget']),'end_billed':float(row['end_billed']),
            'end_credited':float(row['end_credited']),'projected':float(row['projected']),
            'projected_unconfirmed':float(row['projected_unconfirmed'])}
    else:
        pdata[code][i]={'budget':float(row['budget']),'end_billed':float(row['end_billed']),
            'end_credited':float(row['end_credited'])}
json.dump({'target_year':TARGET_YEAR,'closed_through_month':CLOSED_THROUGH,'data':data,
           'prior_year':TARGET_YEAR-1,'prior_data':pdata}, open('/tmp/rba_payload.json','w'))
```

---

## Step 4 — Build the workbook

```python
import glob, os
script=glob.glob('/sessions/*/mnt/Claude/Skills/rental-budget-vs-actual/scripts/build_report.py')[0]
outdir=(glob.glob('/sessions/*/mnt/Claude/Current Reports/') or ['/tmp/'])[0]
output=os.path.join(outdir, f'Rental Budget vs Actual {TARGET_YEAR}.xlsx')
```

```bash
python3 <script> --data /tmp/rba_payload.json --output "<output>"
```

---

## Step 5 — Recalculate and verify

```bash
.venv/bin/python tools/recalc.py "<output>"
```

Confirm `total_errors` is 0 before delivering. Spot-check that each quarter's Net
ties to the sum of its three months and that FULL YEAR Net = sum of the 12 months.

---

## Step 6 — Deliver

Move any pre-existing same-year version to Archive first, then save:

```python
import glob, os, shutil
archive=(glob.glob('/sessions/*/mnt/Claude/Archive/') or ['/tmp/'])[0]
os.makedirs(archive, exist_ok=True)
from datetime import datetime
stamp=datetime.now().strftime('%Y%m%d-%H%M%S')
for old in glob.glob(os.path.join(outdir, f'Rental Budget vs Actual {TARGET_YEAR}.xlsx')):
    shutil.copy2(old, os.path.join(archive, f'Rental Budget vs Actual {TARGET_YEAR}_archived_{stamp}.xlsx'))
    os.remove(old)
# then the build in Step 4 writes the fresh file to <output>
```

(Current Reports → `/Users/dpretz/Desktop/Claude/Current Reports`; Archive →
`/Users/dpretz/Desktop/Claude/Archive`.)

Use `present_files` to share `<output>`, then a one-line summary: full-year and
each quarter's Net vs Budget and attainment %, noting which months are actual vs
pipeline.

