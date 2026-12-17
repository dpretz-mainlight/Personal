---
name: "sub-rentals-written"
description: "Sub-rentals report from Rental Advantage (mlidb). ALWAYS ASK Dave for the date window before running — do NOT default. Pulls every Sub Rental PO (purchase_order_type_id=4) with PO date in the specified window, regardless of status. Produces Vendor / Equipment / Site / ItemCode / PO Summary tabs, featured fixture detail tabs (Diablo, Rivale, Strike M, Footsie 1, Mac Aura PXL, Mac Aura XIP, Acme Pixel Line, Acme Tornado), per-SUBRENT* ItemCode tabs, and one detail tab per vendor. Tabs are color-coded: navy summaries / teal ItemCode / slate-purple vendors. Use whenever Dave asks for a sub-rental report, sub-rentals written, sub-rental spend, sub-rental analysis, who did we sub-rent from, what did we sub-rent, or sub-rental vendor breakdown — phrased casually like \"run the sub-rental report\", \"pull sub-rentals\", or \"sub rentals\". Build ONLY the requested window; do not auto-rebuild prior reports."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "sub-rentals-written".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/sub-rentals-written/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Sub-Rentals Written Excel Report

Generates a comprehensive **Sub-Rentals Written** workbook from Rental
Advantage (mlidb), filtered to all Sub Rental POs with a PO date inside a
user-specified window. Includes summary tabs (vendor, equipment, site) and
one detail tab per vendor showing every PO + line item.

This report answers: who are we sub-renting from, how much are we paying
each vendor, what equipment is being sub-rented, which site is sub-renting
the most, and what's on each individual PO.

---

## Inputs

**ALWAYS ASK FOR THE TIME FRAME FIRST** (per Dave 2026-05-08).
When Dave requests a sub-rentals report, ASK him what window he wants
before pulling any data. Do NOT assume YTD. Only run the window he
specifies. If he gives you the window in the same message ("Q1 2026",
"calendar 2025", "last 30 days", etc.), proceed without re-asking.

**Build ONLY the report he asked for** (per Dave 2026-05-08). Do not
auto-rebuild any other previously-generated sub-rentals report just
because the auto-archiver moved it. Leave prior reports in Archive
unless Dave explicitly asks to refresh them.

- **Start date** (required): inclusive lower bound on `po.date`,
  YYYY-MM-DD.
- **End date** (required): inclusive upper bound on `po.date`,
  YYYY-MM-DD.

The CLI still has YTD defaults for ad-hoc command-line use, but in
conversation Dave should always be asked.

---

## Workflow Overview

1. Run two SQL queries (PO headers + PO line items) for the date window
2. Pipe the JSON results into `scripts/build_report.py`
3. The script archives any prior `Sub_Rentals_*.xlsx` in Current Reports,
   then writes the new workbook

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

Run via the Rental Advantage DB connector (see **Database Access** above).

### Query A — PO Headers

Pulls every Sub Rental PO with `po.date` in the window. **No status
filter** — include drafts, approved, shipped, received, returned, paid,
canceled, etc. Cancelled POs are useful context (they reveal sub-rental
demand even if the order didn't proceed).

```sql
SELECT
    po.id            AS po_id,
    po.number        AS po_number,
    po.date          AS po_date,
    po.amount_total  AS po_amount_total,
    po.amount_subtotal AS po_amount_subtotal,
    po.amount_tax    AS po_amount_tax,
    po.amount_shipping AS po_amount_shipping,
    po.description   AS po_description,
    po.status_id     AS pos_id,
    po.site_id       AS site_id,
    po.date_subrent_pickup,
    po.date_subrent_deliver,
    po.order_id,                  -- needed by auto-resolver
    po.amount_discount,           -- header dollar-amount discount
    po.percentage_discount,       -- header percentage discount
    s.title          AS site_code,
    s.description    AS site_name,
    c.title          AS vendor_code,
    c.company        AS vendor_name,
    st.title         AS status_title,
    -- Order metadata for PO Summary hyperlinks + Order Status column
    -- (per Dave 2026-06-05, corrected). Note: orders use mli_order_statuses
    -- (NOT mli_statuses — different table with PART-RET, PART-SHIP, etc.).
    -- URL uses rental_contract_number, not UUID.
    o.rental_contract_number AS order_num_real,
    os.title         AS order_status
FROM mli_purchase_orders po
LEFT JOIN mli_vendors v ON v.id = po.vendor_id
LEFT JOIN mli_contacts c ON c.id = v.contact_id
LEFT JOIN mli_sites s ON s.id = po.site_id
LEFT JOIN mli_statuses st ON st.id = po.status_id   -- direct join: po.status_id references mli_statuses.id
LEFT JOIN mli_orders o ON o.id = po.order_id
LEFT JOIN mli_order_statuses os ON os.id = o.order_status_id   -- USE mli_order_statuses, not mli_statuses
WHERE po.purchase_order_type_id = 4   -- SUBRENTAL
  AND po.is_active = 1
  -- Date filter cascade (per Dave 2026-05-08): use Vendor Ships date if
  -- populated, fall back to We Receive, then to Deliver By (po.date is
  -- always populated and is labeled "Deliver By" in the RA UI).
  AND COALESCE(po.date_vendor_ship, po.date_vendor_receive, po.date) >= '<START_DATE>'
  AND COALESCE(po.date_vendor_ship, po.date_vendor_receive, po.date) <= '<END_DATE>'
  -- Demo equipment exclusion (per Dave 2026-05-08): drop POs where the
  -- description contains the demo marker. These are vendor demo loans
  -- tracked as sub-rentals for inventory purposes only — not real spend.
  AND (po.description IS NULL
       OR (po.description NOT LIKE '%--DEMO EQUIPMENT--%'
           AND po.description NOT LIKE '%**DEMO EQUIPMENT**%'
           AND po.description NOT LIKE '%--DEMO--%'
           AND po.description NOT LIKE '%**DEMO**%'))
ORDER BY c.company, po.date, po.number
```

Save to `/tmp/subrental_po_headers.json`.

### Query B — PO Line Items + Rental Revenue Link

Pulls every line item from those POs PLUS the linked customer rental
order line (when present) — so we can compute margin per sub-rental.

The link is `poi.order_item_id → mli_order_items.id`. For ~83% of
sub-rental lines this resolves to a billed amount; the rest stay null
(billed = 0 for margin math, but flagged so Dave knows coverage is
incomplete).

```sql
SELECT
    poi.id             AS line_id,
    poi.purchase_order_id AS po_id,
    poi.sort_order,
    poi.item_id,
    i.title            AS item_code,
    i.description      AS item_master_desc,
    ic.title           AS item_category,
    im.title           AS item_make,
    poi.description    AS line_description,
    poi.quantity       AS qty_ordered,
    poi.quantity_received,
    poi.quantity_subrent_pulled,
    poi.quantity_subrent_returned,
    poi.amount         AS unit_cost,
    poi.amount_total   AS line_total,
    poi.percentage_discount AS line_pct_disc,   -- per-line discount %
    poi.order_item_id,
    oi.amount_total    AS rental_billed,
    oi.amount_rate     AS rental_rate,
    oi.quantity        AS rental_qty,
    o.rental_contract_number AS rental_order_number
FROM mli_purchase_order_items poi
JOIN mli_purchase_orders po ON po.id = poi.purchase_order_id
LEFT JOIN mli_items i ON i.id = poi.item_id
LEFT JOIN mli_item_categories ic ON ic.id = i.item_category_id
LEFT JOIN mli_item_makes im ON im.id = i.item_make_id
LEFT JOIN mli_order_items oi ON oi.id = poi.order_item_id
LEFT JOIN mli_orders o ON o.id = po.order_id
WHERE po.purchase_order_type_id = 4
  AND po.is_active = 1
  AND poi.is_active = 1
  -- Same date cascade + demo exclusion as Query A (per Dave 2026-05-08)
  AND COALESCE(po.date_vendor_ship, po.date_vendor_receive, po.date) >= '<START_DATE>'
  AND COALESCE(po.date_vendor_ship, po.date_vendor_receive, po.date) <= '<END_DATE>'
  AND (po.description IS NULL
       OR (po.description NOT LIKE '%--DEMO EQUIPMENT--%'
           AND po.description NOT LIKE '%**DEMO EQUIPMENT**%'
           AND po.description NOT LIKE '%--DEMO--%'
           AND po.description NOT LIKE '%**DEMO**%'))
ORDER BY poi.purchase_order_id, poi.sort_order
```

Save to `/tmp/subrental_po_lines.json`.

### Query C — Customer Order Items (for auto-resolver)

For PO lines with NULL `order_item_id`, the auto-resolver attempts to
attribute billed revenue from the linked customer order. Pulls every
order line from any order that's tied to a sub-rental PO in the window.

```sql
SELECT
    oi.id AS order_item_id,
    oi.order_id,
    o.rental_contract_number AS order_num,
    oi.item_id,
    i.title AS item_code,
    oi.quantity,
    oi.amount_total
FROM mli_order_items oi
JOIN mli_orders o ON o.id = oi.order_id
LEFT JOIN mli_items i ON i.id = oi.item_id
WHERE oi.order_id IN (
    SELECT DISTINCT po.order_id
    FROM mli_purchase_orders po
    WHERE po.purchase_order_type_id = 4
      AND po.is_active = 1
      AND COALESCE(po.date_vendor_ship, po.date_vendor_receive, po.date)
          BETWEEN '<START_DATE>' AND '<END_DATE>'
      AND po.order_id IS NOT NULL
      AND (po.description IS NULL
           OR (po.description NOT LIKE '%--DEMO EQUIPMENT--%'
               AND po.description NOT LIKE '%**DEMO EQUIPMENT**%'
               AND po.description NOT LIKE '%--DEMO--%'
               AND po.description NOT LIKE '%**DEMO**%'))
)
AND oi.amount_total > 0
ORDER BY oi.order_id, oi.sort_order
```

Save to `/tmp/subrental_order_items.json`. Pass to the build script as
`--order-items`. The resolver matches PO lines (where order_item_id is
NULL) by item_id and closest quantity, claims each customer order item
once, and attributes its billed amount to the PO line. Auto-matched
revenue is included transparently in the margin math; without this
query, ~17% of PO lines stay at $0 billed and margin is understated.

---

**Margin math**: Margin $ = sum(rental_billed_proportional) − sum(scaled_line_cost).

**Proportional revenue (CRITICAL — added 2026-04-28)**: For each linked
PO line, scale the billed revenue down to the share the sub-rental
actually supplied:

  proportion = min(1.0, po_qty / oi_qty)
  rental_billed_proportional = oi.amount_total × proportion

The customer paid the full oi.amount_total for that order line. Of those
units, MLL supplied (oi_qty − po_qty) from owned inventory and the
sub-rental supplied po_qty. Only the sub-rented share of revenue is
attributable to this PO line; the rest is internal MLL inventory
revenue. Without this scaling, sub-rental margins are dramatically
inflated (we observed ~3-4x overstatement on the moving-light fixtures).

**MLL inter-site filter**: Sub-rental POs from MLL itself (vendor codes
starting `MLL` or company name starting "Main Light") are excluded
entirely — they're inventory transfers between our own sites, not
third-party sub-rentals. Currently rare in the data (1 PO total) but
the filter is in place.

**Tax + Shipping distribution (per Dave 2026-05-07)**: After all
discounts are applied, each PO's `tax + shipping` is distributed
proportionally across its paid lines (line_total > 0):

  ratio = (po.amount_tax + po.amount_shipping) / sum(paid line_total)
  effective_unit/line = post-discount × (1 + ratio)

After this step, summed per-line costs reconcile to `po.amount_total`
(what we actually wired to the vendor). All margin calculations across
all tabs (Vendor / Equipment / Site / ItemCode summaries, per-vendor
detail tabs, featured fixture / SUBRENT* tabs) now reflect this fully
loaded cost basis. $0-line throw-ins do NOT pick up overhead per
Dave's instruction.

Note: per-line "Unit Cost" displayed in detail tabs is the raw vendor
rate × discount × overhead-factor — slightly higher than what RA shows
on the line (since RA only displays raw rate). The PO header band
shows Subtotal / Tax / Shipping / Total explicitly so cost composition
is auditable.

**Header-level dollar discounts (per Dave 2026-05-06)**: When a PO has
`po.amount_discount > 0` (a bottom-line dollar discount) AND no line on
the PO has `poi.percentage_discount` set, the header discount is
distributed as a derived percentage across all paid (non-zero, non-tax)
lines:

  derived_pct = po.amount_discount / sum(non-tax paid line_totals)
  effective_unit/line_total = raw × (1 − derived_pct)

Example PO #729283: amount_discount = $7,083.30 across $13,080 of paid
non-tax line totals → derived 54.15% off applied to each paid line.
Sum of effective line totals reconciles to header subtotal of $5,996.70.

When ANY line on a PO already has `line_pct_disc > 0`, the header
amount_discount is treated as redundant (it's just the dollar
representation of the line-level discount) and the line-level path is
used.

**Line-level discounts (per Dave 2026-05-06, Option B)**: When a PO
line has `poi.percentage_discount > 0`, the discount is applied to the
line's `unit_cost` AND `line_total` BEFORE any aggregation. Math:

  effective_unit_cost  = poi.amount × (1 − pct_disc/100)
  effective_line_total = poi.amount_total × (1 − pct_disc/100)

This preserves the period multiplier built into `poi.amount_total`
(e.g., a 32-unit, 2-period line at $175 vendor rate with 25% line
discount: amount_total = $11,200 → effective = $8,400 = 32 × $175 ×
2 × 0.75). The discount is intentionally NOT extracted to a separate
field — it's baked into the per-line cost so margin and aggregate math
flow through correctly.

The pre-discount values are preserved on each line as
`line_pre_disc_unit` / `line_pre_disc_total` if needed for audit.

**Cost scaling — Option A (per Dave 2026-04-28)**: Line costs are
shown as RAW values (matching what Rental Advantage displays per line).
The per-PO scaling factor is now used only for two cases:

- **CANCELED POs** → scaling = 0 (cost dropped to $0; we didn't pay)
- **Zeroed-header POs** (subtotal == 0 with non-zero line totals) →
  scaling = 0 (PO was abandoned; we didn't pay)
- **All other POs** → scaling = 1.0 (raw line costs)

Header-level discounts (`po.amount_discount`, `po.percentage_discount`)
are NOT spread proportionally into per-line cost. Instead they're
surfaced at the PO header band on the per-vendor detail tabs as
`[Header Discount: $-X.XX / -Y%]` so the user can see them. The
trade-off vs the previous proportional approach: line totals on the
detail tab match RA exactly, but for POs with significant header
discounts (e.g., PO #729416 PRG: 50% off), the sum of line costs in
this report won't reconcile down to what we actually paid (the
discount is shown but not applied to per-line cost). The "Total Paid"
column on the Vendor Summary still reflects actual `po.amount_total`.

---

## Step 2 — Build the Workbook

Default invocation (YTD window, default output path):

```bash
python <skill-path>/scripts/build_report.py \
    --headers /tmp/subrental_po_headers.json \
    --lines   /tmp/subrental_po_lines.json \
    --order-items /tmp/subrental_order_items.json
```

Override the window if Dave asks for a different one:

```bash
python <skill-path>/scripts/build_report.py \
    --headers /tmp/subrental_po_headers.json \
    --lines   /tmp/subrental_po_lines.json \
    --order-items /tmp/subrental_order_items.json \
    --start   <START_DATE> \
    --end     <END_DATE> \
    --output  "<Current Reports>/Sub_Rentals_<START>_to_<END>.xlsx"
```

The `--order-items` flag is optional but strongly recommended — without
it, ~17% of PO lines have NULL `order_item_id` and contribute $0 to
billed revenue, dragging margin down by ~$78k on a typical YTD window.

The script automatically archives any prior `Sub_Rentals_*.xlsx` from
Current Reports → Archive (with timestamp suffix) before writing the new
file.

Filename convention: `Sub_Rentals_YYYY-MM-DD_to_YYYY-MM-DD.xlsx`.

---

## Report Structure

### Tab 1 — Vendor Summary

One row per vendor, sorted by total spend descending.

Columns: Vendor, # of POs, Total Lines, Total Quantity, Subtotal, Tax,
Shipping, **Total Paid**, Avg per PO, First PO Date, Last PO Date.

Total row (dark gray fill, white bold) at the bottom.

The **date range filter** shown in the title row (purple fill, white bold —
signals the user-overridable window).

### Tab 2 — Equipment Summary

One row per distinct piece of equipment sub-rented (keyed on a normalized
combination of ItemCode + line description).

Columns: Equipment, ItemCode, Category, # of POs, Total Quantity,
Total Spend, Avg Unit Cost, **Site Breakdown** (DE / NV / NJ / MC qty),
Vendors Used.

Sorted by total spend descending.

Generic placeholder ItemCodes like `SUBRENT`, `BLANKBLANK`, `SUBRENTS60`,
`SUBRENTSP3PIN`, etc. are bucketed as "Generic / Placeholder" in the
Category column when the line description is the canonical fixture name.

### Tab 3 — Site Summary

One row per site. Columns: Site, # of POs, Total Lines, Total Quantity,
Total Spend, Billed Revenue, Margin $, Margin %, Top Vendor.
(The "Top Equipment" column was removed per Dave 2026-05-08 — equipment
data lives on the Equipment Summary / per-vendor detail tabs.)

### Tab 4 — ItemCode Summary

One row per Featured-fixture / SUBRENT* ItemCode that has its own detail
tab. Columns: Tab, ItemCode, Master Desc, # of POs, Total Qty, Total
Spend, Total Billed, Margin $, Margin %. The `Tab` cell hyperlinks to
the corresponding detail tab. AutoFilter on every column.

### Tab 5 — PO Summary

One row per PO that survives the standard filters (above-threshold
vendor, not canceled, not MLL inter-site). Sorted by Total Paid
descending. Columns: PO #, PO Date, Vendor, Site, Status, Order #,
Pickup, Return, # Lines, Total Qty, Subtotal, Tax, Shipping, Total
Paid, Billed Revenue, Margin $, Margin %, Header Disc.

The PO# cell hyperlinks to the matching PO header band on the appropriate
per-vendor detail tab (lands on the row, not just the tab top). The
Vendor cell hyperlinks to the vendor tab top.

Column totals reconcile with Vendor Summary: PO Summary uses the same
filtered-line basis (excluded categories dropped, dropped vendors out)
plus PO header values for cost so the bottom-line numbers match
exactly.

AutoFilter on every column; freeze pane at row 5.

### Tabs 6+ — Per-Site PO Summary Tabs

One tab per distinct site_code in the window (e.g., `PO Summary - DE`,
`PO Summary - NJ`, `PO Summary - NV`). Same column structure and
hyperlinks as the main PO Summary tab, filtered to a single site. Per
Dave 2026-05-08. Title cell shows "PO Summary — {SITE} only" so the
window is unambiguous when the tab is shared/exported. Tabs colored
navy alongside the main summaries.

### Tabs N+ — Featured Fixture & SUBRENT* Tabs

One tab per featured moving-light fixture (Diablo, Rivale, Strike M,
Footsie 1, Mac Aura PXL, Mac Aura XIP, Acme Pixel Line, Acme Tornado)
plus one tab per SUBRENT*
placeholder ItemCode. Each tab shows every PO line for that fixture
across the window with site breakdown and vendor list.

### Per-Vendor Detail Tabs (after the summary/featured tabs)

One tab per vendor, sorted alphabetically. Tab name truncated to 31 chars
(Excel limit).

Tab structure:
- Title row: "[Vendor] — Sub-Rental Activity" (navy, bold, 13pt)
- Subtitle: window dates
- Per-PO blocks. For each PO:
  - PO header row: PO #, PO Date, Status, Site, Pickup Date, Return Date,
    PO Subtotal — navy fill, white bold
  - Line item table beneath the header: Sort, ItemCode, Description,
    Category, Make, Qty, Unit Cost, Line Total
  - Alt-row banding (light blue)
  - PO total row (dark gray, white bold)
- Vendor total row at bottom (navy, white bold): total POs / total lines /
  total quantity / total spend

---

## Theming (mirrors the other PO/asset reports)

| Token | Hex | Usage |
|-------|-----|-------|
| NAVY | #1F4E79 | Headers, titles, accent rows |
| LIGHT_BLUE | #D6E4F0 | Alt-row banding |
| DARK_GRAY | #4D4D4D | Total rows |
| LIGHT_YELLOW | #FFF2CC | Subtotal callout |
| PURPLE | #7030A0 | Date-range cells (user-editable signal) |
| BORDER | #B4C6D9 | Thin cell borders |
| BODY_TEXT | #333333 | Body cells |

Header style: navy fill, white bold 12pt Arial, centered, wrap, row
height 34. All money cells `"$"#,##0.00`; integer qty cells `#,##0`.
Freeze panes at row 5 on the Vendor / Equipment / Site summary tabs;
freeze at row 4 on vendor detail tabs.

---

## Filtering Conventions

- **PO type**: hardcoded `purchase_order_type_id = 4` (SUBRENTAL).
- **Status**: ALL statuses included on the report (per Dave — full-window
  picture including drafts and cancellations) — but **CANCELED POs
  contribute $0 cost** in summary tabs (they still appear in vendor
  detail tabs marked CANCELED).
- **Date basis**: COALESCE cascade — `date_vendor_ship` → `date_vendor_receive`
  → `po.date` (the "Deliver By" date in the RA UI). Per Dave 2026-05-08.
- **Vendor floor**: NO floor by default — every vendor gets a detail tab,
  including ones with very small spend. Per Dave 2026-05-08 (supersedes
  the prior $1k / $2.5k floors). The constant `VENDOR_MIN_SPEND = 0.0`
  in the script can be overridden per-run with `--vendor-min-spend N` if
  Dave ever wants a temporary floor (e.g., to focus on heavy-hitters
  only). When floor > 0, a "Below Threshold" section appears at the
  bottom of the Vendor Summary tab; with floor = 0 it does not.
- **Demo-equipment exclusion**: POs whose `po.description` contains
  `--DEMO EQUIPMENT--`, `**DEMO EQUIPMENT**`, `--DEMO--`, or `**DEMO**`
  are dropped entirely (patterns expanded per Dave 2026-06-05).
  These are vendor demo loans tracked as sub-rentals for inventory
  only. Per Dave 2026-05-08. Filtered at SQL AND defensively in the
  build script.
- **Excluded categories**: Lines whose item category is in
  `{ACCESSORIES, CASE, FLUID, HARDWARE, MARKETING, SALEITEMS}` are
  excluded from the Equipment Summary, Site Summary, and per-vendor
  line tables. Per Dave (standing default 2026-04-27). Constant
  `EXCLUDED_CATEGORIES` in the script. Vendor Summary still uses
  PO-header totals so vendor spend = full amount paid in the window.
- **Category-filter bypass** for placeholder ItemCodes: `BLANKBLANK`
  (exact) and any code starting with `SUBRENT` are kept in the
  Equipment / Site / line-walk aggregations even though they live under
  the excluded SALEITEMS category. They represent real sub-rental
  spend.
  - SUBRENT* codes WITH an item-master description (SUBRENTS60 →
    "Arri S60C", etc.) roll up by ItemCode under category
    `Sub-Rental Fixture`.
  - BLANKBLANK lines and bare SUBRENT lines (no master desc) get a
    heuristic sub-category from the line description: `Generic - Case`,
    `Generic - Rack`, `Generic - Cable`, `Generic - Lens`,
    `Generic - PSU/Power`, `Generic - Demo/Spare`, or
    `Generic - Other Fixture`. Each unique description is still its
    own row inside the bucket.
- **$0 lines**: dropped from the Equipment, Site, and Vendor Summary
  line/qty tallies (per Dave 2026-04-27 — throw-ins are noise). They
  remain visible on per-vendor detail tabs so you can still see what
  came along with each PO.
- **Inter-company sub-rentals** (vendor company "Main Light Tri-State" /
  "Main Light Industries" type entries — vendor codes like MLLNJ, MLLNV)
  are included but flagged with a note column. These reflect inter-site
  sub-rentals worth tracking separately.

---

## Suggestions for Future Enhancements

- **Subrent reason tracking**: `po.subrent_reason_id` exists but the
  `mli_subrent_reasons` table is currently empty. If reasons get
  populated later, add a reason breakdown tab.
- **Linked sales orders**: `po.order_id` ties a sub-rental to the
  customer order that drove it — could support a margin analysis (rental
  revenue minus sub-rental cost per job).
- **Vendor recurrence flag**: highlight vendors used 3+ times in the
  window — likely candidates for negotiated pricing or master
  agreements.
- **Lead-time analytics**: `date_subrent_pickup` − `po.date` shows how
  much lead time the sub-rental gave us; short windows may correlate
  with markup.

---

## Save Location

- New report → `~/claude/Current Reports/Sub_Rentals_<START>_to_<END>.xlsx`
- Old versions auto-archived to `~/claude/Archive/` with timestamp
  suffix, by the build script.

