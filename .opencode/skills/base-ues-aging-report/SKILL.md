---
name: "base-ues-aging-report"
description: "Produces a pixel-perfect recreation of Rental Advantage's built-in Aging Report xlsx for any rental fixture — the same 11-column format (Barcode, Created, Serial, Order, Returns, Description, Site, Status, BV Monthly, BV Annual, Purchase Cost) RA exports natively, cent-accurate across 13 validated fixtures. Use this skill whenever Dave asks for the \"base aging report\", \"UES aging report\", \"base UES aging report\", the \"raw RA aging report\", the \"RA-matched aging export\", or simply \"aging report\" for a fixture in a Used Equipment Sales context — this is the canonical base every downstream UES barcode- selection workflow builds on. Also trigger on \"base aging on [fixture]\", \"pull the aging for [fixture]\", \"aging export for [fixture]\", or any request to replicate the RA Aging Report export. Not to be confused with the separate `aging-report` skill (active-inventory dashboard w/ color coding) — this one matches the literal RA UI export. Only input is the fixture name."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "base-ues-aging-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/base-ues-aging-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Base UES Aging Report

Recreates Rental Advantage's built-in Aging Report export — the xlsx Dave would
otherwise get by clicking "Aging Report" in RA's UI — barcode-for-barcode, cent-for-cent,
across every fixture type. Validated at 0 mismatches on 13 fixtures (5000+ barcodes).

This skill is the **base** for the UES (Used Equipment Sales) barcode-selection
workflow. The output is the clean canonical dataset we'll build highlighting,
candidate-scoring, and selection logic on top of.

---

## What You Need From Dave

Just the **fixture name** (e.g. "Robe iForte", "DMX5 cables", "Elation Fuze Max",
"Martin MAC Aura XIP"). Everything else is derived.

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

## Workflow

### Step 1 — Resolve the item

Search `mli_items` by title OR description:

```sql
SELECT id, itemcode, title, description, purchase_cost, useful_life_months
FROM mli_items
WHERE (title LIKE '%<term>%' OR description LIKE '%<term>%')
  AND is_rent_item = 1
ORDER BY title;
```

- One clear match → proceed.
- Multiple matches → show a short numbered list and ask Dave to pick.
- Capture `item_id` and `description`. You'll use `item_id` in the main query and
  `description` for the filename.

### Step 2 — Pull the data (paginated)

The canonical SQL lives at `scripts/query.sql`. It is parameterized by `{item_id}`
and uses keyset pagination on `b.id`. Run it in 500-row batches because the full
result set for large fixtures (>500 barcodes) exceeds the MCP output-size limit:

```python
# Pseudocode for the pagination loop
last_bc = 0
all_rows = []
while True:
    sql = query_template.format(item_id=<id>, last_bc=last_bc)
    batch = mysql_query(sql)  # via the Rental Advantage DB connector
    if not batch:
        break
    all_rows.extend(batch)
    last_bc = batch[-1]['barcode']
    if len(batch) < 500:
        break
# Save to a json file for the builder
json.dump(all_rows, open('<work>/<fixture>_data.json','w'))
```

Query the Rental Advantage DB connector (see **Database Access** above). Do
**not** use INTO OUTFILE — the MySQL user lacks FILE privileges.

### Step 3 — Build the xlsx

Run `scripts/build_report.py`:

```bash
python3 scripts/build_report.py \
  --data   <work>/<fixture>_data.json \
  --output <work>/<description>.xlsx
```

The builder produces a single-sheet workbook titled `export-2` with the exact
eleven-column RA format and RA's cent-accurate rounding. See `scripts/build_report.py`
for details — the rounding semantics are subtle (iterative per-month subtraction
of base/60 in IEEE 754 float, then ROUND_HALF_DOWN via `Decimal(str(x))`), and
that exact chain is what matches RA. Don't "optimize" it.

### Step 4 — Archive, deliver, confirm

1. **Archive** any existing `<description>.xlsx` in the Aging Reports folder to
   `/sessions/*/mnt/Archive/` before writing the new one (Dave's rule).
2. **Save** the new xlsx to `/sessions/*/mnt/Aging Reports/<description>.xlsx`.
   Strip any trailing apostrophe from the description for the filename
   (e.g. `Cable -- 5pin DMX -- 5'` → `Cable -- 5pin DMX -- 5.xlsx`) — filesystems
   are happier that way and it matches the existing back-catalog.
3. **Present** the file with a one-line summary: row count, sites represented,
   and a few high-level status counts (e.g. "1469 barcodes, 3 sites, 412 shipped,
   58 in repair").

---

## Column Spec (exactly what RA exports)

| # | Column | Source | Notes |
|---|---|---|---|
| A | Barcode | `b.id` | Stored as int when numeric |
| B | Created | `DATE(b.created)` | `mm-dd-yy` format |
| C | Serial Number | `b.serialnum` | Int if numeric; `(12345)` accounting format → `-12345` |
| D | Order | `latest_order.rental_contract_number` | Int |
| E | Returns | `DATE(latest_order.date_receive)` | `mm-dd-yy` |
| F | Description | `i.description` | |
| G | Site | `s.title` mapped NJ→New Jersey, NV→Nevada, DE→Delaware | |
| H | Status | Latest event type across scan_out/scan_in/tested/repair_open/repair_complete | See status rules |
| I | BV Monthly | Iterative `base - (base/60)` per month, HALF_DOWN | `$#,##0.00` |
| J | BV Annual | `base × (1 - stepped_annual_deprec)`, HALF_DOWN | `$#,##0.00` |
| K | Purchase Cost | `i.purchase_cost` | `$#,##0.00` |

### Status rules (see CLAUDE_LEARNINGS.md for confirmed details)

- Status = **latest event** by timestamp. Events: `scan_out` → Shipped,
  `scan_in` → Returned, `tested` → Tested, `repair_open` → Repairing,
  `repair_complete` → Repaired, no history → Created.
- **Voided scans excluded:** `mli_scan_outs.is_active=1` AND `mli_scan_ins.is_active=1`.
- **Repair-open branch only fires for `r.repair_completed=0`** — a completed repair
  surfaces only via repair_complete.
- Sort scans by `MAX(created)`, never by `MAX(id)` — `mli_scan_outs.id` is a UUID.
- `age_months = FLOOR(age_days × 12 / 365)`, derived in Python from `age_days`.
  Do NOT use MySQL `TIMESTAMPDIFF(MONTH, ...)`.

### Base cost rule

Base cost = first `mli_item_transactions.cost_per_unit > 0` row for the barcode
(MIN id among positive-cost transactions). NOT `mli_items.purchase_cost`.

### BV Monthly rule (critical)

Use **iterative subtraction**, not closed-form `base × retention`. The accumulated
IEEE 754 drift is what RA's rounding actually sees:

```python
def bv_monthly(base, age_m):
    if age_m < 12: return base
    if age_m >= 60: return base * 0.00001
    md = base / 60.0
    bv = base
    for _ in range(age_m):
        bv -= md
    return bv
bv_m = round_half_down(bv_monthly(base, age_m))
```

Any closed-form approach will miss at least one fixture at `.XX5` midpoints.

### Rounding helper

```python
from decimal import Decimal, ROUND_HALF_DOWN
def round_half_down(x):
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_DOWN))
```

Use `Decimal(str(x))`, NOT `Decimal.from_float(x)`. The shortest-repr string
behavior is what matches RA's drift handling at midpoints.

---

## Files

- `scripts/query.sql` — parameterized canonical SQL (see `{item_id}` and
  `{last_bc}` placeholders).
- `scripts/build_report.py` — the validated builder.

---

## Known Fixtures Already Passing (0 mismatches)

Robe iForte, Chauvet ColorStrike M, Ayrton Rivale, Astera Titan Tube 1M, Elation
Fuze Max Profile, Martin Mac Aura XIP, Mac Aura PXL, ETC S4 LED Series 2 Lustr,
ETC S4 LED Series 3 Lustr, Astera AX2-100 Batten, Astera Pixel Brick, Cable Multi
12Ga 100' 6-Circuit, Cable 5pin DMX 5'.

If a new fixture ever produces mismatches, read CLAUDE_LEARNINGS.md before
touching the rounding math — we burned a lot of context unifying those rules and
they're load-bearing.

