---
name: "outstanding-po-report"
description: "Generates the formatted Outstanding POs Excel report from the Rental Advantage (mlidb) database showing all open equipment purchase orders, deferred POs, credit card POs, prepayments, and a full CapEx summary. Each vendor also gets its own tab with all current-year PO activity (open + received + paid). Use this skill whenever Dave asks for the outstanding PO report, outstanding PO spreadsheet, open POs report, open purchase orders, PO spreadsheet, CapEx committed report, what POs are outstanding/open, or any request involving open equipment purchase orders — even phrased casually like \"run the outstanding PO report\", \"pull open POs\", \"outstanding POs\", \"PO spreadsheet\", \"what's outstanding on POs\", or \"give me the PO report\". No inputs required beyond the request itself. Always use this skill for outstanding-PO / open-PO reporting tasks."
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "outstanding-po-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/outstanding-po-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Outstanding POs Excel Report

Generates a comprehensive **Outstanding Equipment POs** workbook from Rental
Advantage (mlidb). The report has a Summary tab with the main open-PO table, a
deferred-PO table, credit card and prepayment sub-tables, and a full CapEx summary
section. It also generates one tab per vendor showing all current-year PO activity.

This is a key weekly/bi-weekly deliverable for the National Asset Manager's CapEx
tracking workflow. The report answers: what equipment POs are open, how much is
committed, how much has been received YTD, and what's left in the budget.

---

## Workflow Overview

1. Query the database three times (open PO lines + all CY vendor lines + YTD received total)
2. Run the bundled `scripts/build_report.py` to generate the Excel workbook
3. Archive any existing Outstanding_POs*.xlsx files, then save the new one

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

Run these queries via the Rental Advantage DB connector (see **Database Access** above).

### Query A — Open PO Lines (main table data)

Pulls all currently-open XASSET equipment PO lines with vendor, payment terms, and
PO description (used for deferred detection). Key join: `mli_contacts` via
`po.contact_id` for the vendor name.

```sql
SELECT
    po.id          AS po_id,
    po.number      AS po_number,
    po.date        AS po_date,
    po.modified    AS po_modified,
    c.company      AS vendor,
    pos_h.title    AS header_status,
    po.purchase_order_status_id AS pos_id,
    po.purchase_order_type_id   AS po_type,
    po.description AS po_description,
    pt.title       AS payment_terms,
    pt.deposit     AS deposit_pct,
    pt.term_days   AS term_days,
    po.amount_total AS po_amount_total,
    pol.id          AS line_id,
    pol.sort_order,
    pol.description AS line_description,
    pol.quantity,
    pol.quantity_received,
    (pol.quantity - pol.quantity_received) AS qty_open,
    pol.unit_amount,
    (pol.quantity_received * pol.unit_amount) AS received_amount,
    pol.date_delivery_expected AS est_delivery
FROM mli_purchase_orders po
JOIN mli_purchase_order_lines pol ON pol.purchase_order_id = po.id AND pol.is_active = 1
JOIN mli_contacts c ON c.id = po.contact_id
LEFT JOIN mli_purchase_order_statuses pos_h ON pos_h.id = po.purchase_order_status_id
LEFT JOIN mli_payment_terms pt ON pt.id = po.payment_term_id
WHERE po.purchase_order_type_id = (
        SELECT id FROM mli_purchase_order_types WHERE title = 'XASSET' LIMIT 1
      )
  AND po.purchase_order_status_id IN (3, 7, 9, 11, 12)
  AND pol.unit_amount > 0.01
  AND (pol.quantity - pol.quantity_received) > 0
ORDER BY c.company, po.number, pol.sort_order
```

Save the rows to `/tmp/open_po_lines.json`.

**Filter notes:**
- `purchase_order_type_id` = XASSET (equipment POs only)
- Statuses included: 3 (Approved), 7 (Submitted), 9 (Shipped), 11 (Part-Received), 12 (Received)
- Lines with unit_amount ≤ $0.01 are excluded (included hardware/accessories)
- Lines with qty_open ≤ 0 are excluded

### Query B — All CY Vendor PO Activity (vendor tab data)

Pulls every XASSET PO line from the current calendar year regardless of open/closed
status, for building the per-vendor tabs.

```sql
SELECT
    c.company      AS vendor,
    po.number      AS po_number,
    po.date        AS po_date,
    po.purchase_order_status_id AS status_id,
    po.description AS po_description,
    i.title        AS item_code,
    pol.description AS line_description,
    pol.quantity    AS qty_ordered,
    pol.quantity_received AS qty_received,
    (pol.quantity - pol.quantity_received) AS qty_open,
    pol.unit_amount,
    (pol.quantity_received * pol.unit_amount) AS received_amount,
    ((pol.quantity - pol.quantity_received) * pol.unit_amount) AS open_amount,
    pt.title       AS payment_terms,
    pol.sort_order
FROM mli_purchase_orders po
JOIN mli_purchase_order_lines pol ON pol.purchase_order_id = po.id AND pol.is_active = 1
JOIN mli_contacts c ON c.id = po.contact_id
LEFT JOIN mli_items i ON i.id = pol.item_id
LEFT JOIN mli_payment_terms pt ON pt.id = po.payment_term_id
WHERE po.purchase_order_type_id = (
        SELECT id FROM mli_purchase_order_types WHERE title = 'XASSET' LIMIT 1
      )
  AND po.purchase_order_status_id IN (3, 7, 9, 11, 12, 15)
  AND po.date >= CONCAT(YEAR(CURDATE()), '-01-01')
ORDER BY c.company, po.number, pol.sort_order
```

Save the rows to `/tmp/all_cy_vendor_po_lines.json`.

**Note:** Includes status 15 (PAID) in addition to the main query's statuses, so
vendor tabs show the full picture including fully-received and paid POs.

### Query C — YTD Received Total

Gets the actual cost of all equipment received year-to-date. Uses the
`mli_item_transactions` table (ADJUST type) which captures the real PO line cost
at time of receipt, not the item-master price.

```sql
SELECT SUM(it.cost_per_unit * it.quantity) AS ytd_received
FROM mli_item_transactions it
JOIN mli_purchase_order_lines pol ON pol.id = it.purchase_order_line_id
JOIN mli_purchase_orders po ON po.id = pol.purchase_order_id
WHERE it.item_transaction_type_id = (
        SELECT id FROM mli_item_transaction_types WHERE title = 'ADJUST' LIMIT 1
      )
  AND po.purchase_order_type_id = (
        SELECT id FROM mli_purchase_order_types WHERE title = 'XASSET' LIMIT 1
      )
  AND it.created >= CONCAT(YEAR(CURDATE()), '-01-01')
  AND it.cost_per_unit > 0
```

**Why ADJUST?** The ADJUST transaction type captures the actual moment inventory
hits the books at the real PO line cost. Using item-master price would miss
negotiated or contract pricing.

---

## Step 2 — Build the Excel Workbook

Run the bundled script, passing it the paths to the JSON files and the YTD scalar:

```bash
python <skill-path>/scripts/build_report.py \
  --open-po /tmp/open_po_lines.json \
  --all-cy /tmp/all_cy_vendor_po_lines.json \
  --ytd-received <value from Query C> \
  --capex-budget 5000000 \
  --output "/sessions/zealous-brave-shannon/mnt/Claude/Current Reports/Outstanding_POs_<YYYY-MM-DD>.xlsx"
```

### Parameters

- **`--ytd-received`**: Use the scalar returned by Query C. Never hardcode.
- **`--capex-budget`**: Default `$5,000,000` per Dave's standing assumption
  ("assume $5M CY budget until told otherwise"). This cell is styled purple
  (#7030A0) with white bold text to signal it's a user-overridable input. Override
  only if Dave provides a different figure.
- **`--output`**: Filename convention is `Outstanding_POs_YYYY-MM-DD.xlsx`.

---

## Step 3 — Archive and Save

The build script handles archiving automatically: before writing the new file, it
moves any existing `Outstanding_POs*.xlsx` files from `~/claude/Current Reports/`
to `~/Claude/Archive/` with a timestamp suffix.

Per Dave's standing instructions:
- New reports → `/sessions/zealous-brave-shannon/mnt/Claude/Current Reports/`
- Old versions → `/sessions/zealous-brave-shannon/mnt/Claude/Archive/`

---

## Report Structure Reference

### Summary Tab (top-to-bottom)

1. **Title row** (row 1) — "Outstanding Equipment POs as of [date]" — 14pt bold navy, merged A1:J1
2. **Main table** (starts row 4) — All open, non-deferred PO lines
   - Columns: Vendor, PO #, Model/Description, Open Qty, Delivery By, Unit Cost,
     Ext. Open Cost, Terms, PO Status, Notes
   - Headers: navy fill (#1F4E79), white bold 12pt Arial, centered, row height 34
   - Alt-row banding in light blue (#D6E4F0)
   - Thin light-blue borders (#B4C6D9) on every cell
   - Terms column: blank when NET30; otherwise shows the term code
   - Total row: dark gray (#4D4D4D) fill, white bold, label **"Total Active POs"**
     centered in column F
3. **Deferred POs table** (below main, with gap)
   - Same columns/formatting as main
   - A PO is **deferred** when its PO description's first word starts with "defer"
     (case-insensitive, tolerates typos like "Deferrred")
   - Total row: light brown (#D2B48C) fill, label "Total Deferred POs"
4. **Credit Card POs sub-table**
   - Columns: Vendor, PO #, Model/Description, Open PO Total, Notes
   - Detected by payment_terms (uppercased) matching: CREDITCARD, CC, CREDIT CARD,
     VISA, AMEX, MASTERCARD
   - Total row: light gray (#D9D9D9) fill, navy text
5. **Prepayments sub-table**
   - Columns: Vendor, PO #, Terms, Deposit %, Open PO Total, Implied Prepay $, Notes
   - Detected via known prepay payment_terms or `deposit_pct > 0`
   - Total row: light yellow (#FFF2CC) fill
6. **SUMMARY section** (5 rows below prepayments)
   - Labels merged across columns E:F, right-aligned; values in column G; 14pt bold
   - Lines:
     - Total Received YTD [year]
     - Balance on Open POs (= active total + deferred total)
     - Less: Deferred POs (brown, negative of deferred total)
     - Less: Credit Card POs (gray, navy text, negative of CC total)
     - Less: Prepayments Already Paid (if any)
     - **Balance Left to Pay** (dark gray fill, white text)
     - *(2-row gap)*
     - Total CapEx Committed CY[year] (gray fill, dark green text #1B7A2B,
       = YTD Received + Balance on Open POs)
     - **CapEx Budget** — purple (#7030A0) fill, white bold text (user-editable)
     - Budget Remaining (light yellow, = budget − committed)
7. **Column widths**: A=30, D=10, E=20, F–I=16. Freeze panes at A5.

### Vendor Tabs — one per vendor

- Title: "[Vendor] — CY[year] Equipment PO Activity" — 13pt bold navy
- Subtitle: "As of [date] — includes all received & open POs"
- Columns: PO #, Model/Description, Status, Qty Ordered, Qty Received, Qty Open,
  Unit Cost, Received $, Open $
- Status labels: {1:DRAFT, 2:PENDING, 3:APPROVED, 6:CANCELLED, 7:SUBMITTED,
  9:SHIPPED, 11:PART-RECEIVED, 12:RECEIVED, 15:PAID}
- Skip $0 lines where received_amount and open_amount are both zero
- Totals row: dark gray fill, white bold
- Vendor summary box: Received CY / Open Balance / Combined CapEx Commitment
  (combined row gets navy fill + white bold text)
- Freeze panes at A5

### Color Palette

| Token | Hex | Usage |
|-------|-----|-------|
| NAVY | #1F4E79 | Headers, titles, accents |
| LIGHT_BLUE | #D6E4F0 | Alt-row banding |
| DARK_GRAY | #4D4D4D | Total rows, balance-left-to-pay |
| CC_GRAY | #D9D9D9 | CC sub-table, CapEx-committed row |
| LIGHT_BROWN | #D2B48C | Deferred PO cells |
| LIGHT_YELLOW | #FFF2CC | Prepay totals, budget remaining |
| PURPLE | #7030A0 | User-editable input cells (CapEx budget) |
| BORDER | #B4C6D9 | All cell borders (thin) |
| BODY_TEXT | #333333 | Data cell text |
| DARK_GREEN | #1B7A2B | CapEx committed text |

---

## Important Business Logic

- **Deferred PO detection**: Check the **PO description** field (not line
  description). If the first word starts with "defer" (case-insensitive), the
  entire PO is deferred. Using `startswith("defer")` tolerates typos like
  "Deferrred".

- **YTD Received valuation**: Always use actual PO line cost from
  `mli_item_transactions.cost_per_unit` on ADJUST transactions. Never use the
  item-master price.

- **CapEx Budget**: Standing assumption is $5M. Styled purple to signal it's
  user-overridable. If Dave provides a different figure during the session, pass
  that to `--capex-budget`.

- **$0 line filtering**:
  - Main table: skip lines where `qty_open × unit_amount ≤ 0`
  - Vendor tabs: skip lines where `received_amount == 0 AND open_amount == 0`

- **Tax line exclusion**: Skip lines whose description (stripped, lowercased) is
  "tax" / "sales tax" / "taxes", or starts with "tax -" or "tax:".

- **Terms display**: Only show payment terms in the main table's Terms column if
  NOT "NET30" — NET30 is the default and adds noise on every row.

- **Delivery By date**: Uses the PO header `date` field (not the line-level
  `date_delivery_expected`). Format: "Month D, YYYY" (e.g. "April 14 2026"). If
  the PO date is null, the cell is blank.

- **Credit Card PO detection**: Match `payment_terms` uppercased against:
  CREDITCARD, CC, CREDIT CARD, VISA, AMEX, MASTERCARD.

- **Manual PO exclusions**: The script supports a `MANUAL_PO_EXCLUSIONS` set for
  POs that need to be suppressed from the main table. Currently contains `"729454"`.

