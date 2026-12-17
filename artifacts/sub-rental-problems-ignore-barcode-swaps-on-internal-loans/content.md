# Sub-Rental Problems: Ignore Barcode Swaps on Internal Loans

Oct 15, 2026 · @Dave Pretz

## Summary

Internal sub-rentals between Main Light sites are barcode-agnostic: a loan owes NJ **N units of an item**, not N specific barcodes. The Sub-Rental Problems report treats a ship-back as complete only when the **same barcodes** that went out come back. So when the borrowing site returns the right quantity using some of its own barcodes, the report raises two false problems per item: `ship_back_missing` and `stock_mismatch`.

**Ask:** reconcile internal loans (order type 11, SUBRENT) by **quantity per loan + item**, not by barcode identity. A ship-back whose count equals the loaned count should close the loan and raise nothing, whichever barcodes were scanned. Real shortages and over-returns must still flag.

## What we saw

Both rows flagged on 10/15/2026 come from loans where every loaned unit was returned, but DE scanned some of its own barcodes on the ship-back. Each site's unit count is correct today.

|  | TITANTUBE1M | POWERCON5 |
| --- | --- | --- |
| Loan (NJ to DE) | 184036 (`mli_orders.id` 189042) | 184172 (189215) |
| Customer rental at DE | 184032 Harford Sound (189038) | 183770 Third Eye (188691) |
| Units loaned | 24, scanned out by NJ 9/29 | 6, scanned out by NJ 10/1 |
| Units shipped back | 24, by DE 10/8 (`is_subrent_return = 1`) | 6, by DE 10/12 |
| Loaned barcodes returned | 12 | 5 |
| DE-owned barcodes returned instead | 12 | 1 |
| Loaned barcodes still at DE | 12 (e.g. 10334211, 10334221) | 1 (10509571) |
| Net stock movement on the loan | 0 (24 in, 24 out) | 0 (6 in, 6 out) |
| Report says | ship-back missing 12; stock mismatch 12 | ship-back missing 1; stock mismatch 1 |

How it happened: the customer rental went out with NJ's loaned units mixed with DE's own (184032 shipped 64 tubes: 24 NJ, 40 DE). When the show came back, DE pulled the right *quantity* from the mixed pile and sent it to NJ. The substitute tubes are DE stock that had been on DE orders 182960, 183271 and 184032. NJ has already rented the substitute POWERCON5 (10547266) on order 184151 on 10/13.

The same loans also flag DMX100 and ETHERCON100 (loan 184172), plus ASTERABOX, ASTERAPOWERBOX, 8UNITTITANTUBE and others (loan 184036). Not every line was traced barcode by barcode.

## Why the report flags it

Working back from the data (we can't see the checker's code), the two checks compare barcodes, not counts:

- **`ship_back_missing`** — for each barcode the lender scanned out on the loan (`mli_scan_outs`, `is_subrent_return = 0`), it looks for the same `barcode_id` on a ship-back scan (`is_subrent_return = 1`) on that loan. Each loaned barcode without a match counts as missing, even when an equal number of other barcodes of the same item were shipped back.
- **`stock_mismatch`** — expected stock movement is derived from the loan's outstanding barcodes ("NJ should be down 12, DE up 12"). The actual `mli_item_transactions` (type 7 SITE, notes "Subrent Scan In" / "Subrent Scan Out") net to zero because 24 units moved each way. The two disagree by exactly the swapped quantity.
- **`barcode_wrong_site`** is the same issue seen from the barcode side: a loaned barcode recorded at the borrower when the loan expects it back at the lender. 11 open rows of this kind sit on swap loans.

Relevant tables: `mli_subrental_problems` (kind, `loan_order_id`, `parent_order_id`, `item_id`, lender and borrower site, `quantity`, `details` JSON), `mli_subrent_orders` (loan → parent rental), `mli_scan_outs.is_subrent_return`, `mli_scan_subrent_barcodes`, `mli_item_transactions`, and `mli_barcodes.site_id`. A barcode's `site_id` is its only site field, so there is no separate home or owner site to protect.

## Scale

About one in nine open `ship_back_missing` and `stock_mismatch` rows is a count-balanced swap: **295 rows covering 1,789 units**. That's 869 loan-items on 228 loans, shipped between 5/6/2024 and 10/2/2026. All open rows are tagged pre-go-live and were created by the first run at 1:42 AM on 10/15/2026.

| Class (open rows, per loan + item) | `ship_back_missing` | `stock_mismatch` |
| --- | --- | --- |
| Count-balanced swap: returned = loaned, some barcodes differ | 119 rows / 711 units | 176 rows / 1,078 units |
| Short: fewer ship-back scans than loaned | 189 / 1,371 | 622 / 5,815 |
| Fully matched by barcode, still flagged | 2 / 6 | 26 / 88 |
| Over-returned | 1 / 1 | 5 / 40 |
| No barcode scans on the loan | — | 1,506 / 34,959 |
| **All open** | **311** | **2,335** |

How these were classed: loaned = active `mli_scan_outs` rows on the loan with `is_subrent_return = 0`; returned = rows with `is_subrent_return = 1`; matched = loaned barcodes that also appear in a ship-back on the same loan. Ship-backs recorded through override tables (`mli_scan_subrent_override_outs`) aren't counted here, so some "short" rows may also turn out to be fine. The 1,506 rows with no barcode scans (mostly older loans, e.g. 151090) need their own review and are out of scope for this change.

## Requested logic change

For internal loans only (`mli_orders.order_type_id = 11`, linked through `mli_subrent_orders`), reconcile each **loan + item** by quantity:

1. **Loaned qty** = units the lender scanned out on the loan, including override scans.
2. **Shipped-back qty** = units the borrower scanned out as a subrent ship-back on that loan, any barcode of the same `item_id`, including overrides.
3. **Received qty** = units the lender scanned in on the loan.
4. Close the loan + item when shipped-back = loaned and received = shipped-back. Raise no `ship_back_missing`, `stock_mismatch` or `barcode_wrong_site` for it, whichever barcodes were used.
5. `stock_mismatch`: compare net site movement against what the loan still owes **by count** (loaned − shipped back). A balanced swap owes 0 and nets 0, so it passes.
6. When a swap closes a loan, record it rather than hide it: write an informational note (or a `barcode_swap` kind with `status = 'cleared'`) listing loaned barcodes kept by the borrower and borrower barcodes sent in their place. That keeps a trail if anyone asks where a serial went.

**Must still flag:**

- **Short:** shipped-back < loaned (`ship_back_missing` for the difference only).
- **Over-return:** shipped-back > loaned, or received > shipped-back (`receipt_above_ship_back`).
- **Not received:** lender hasn't scanned in what was shipped back after the return date (`not_received`).
- **Wrong item:** a different `item_id` returned in place of the loaned one. Swaps are allowed within an item code, never across.
- **Mismatched count:** item stock moved by a different count than the loan owes.
- **External sub-rentals** (vendor POs, `purchase_order_type_id = 4`) stay barcode-exact. A vendor wants its own serials back.

**Edge cases:**

- **Partial returns over several days:** compare running totals, and only judge the loan once it's closed or past its return date.
- **Several loans feeding one rental** (183770 has loans 183783 and 184172): reconcile each loan separately, never pooled across loans.
- **Kits and cases** (e.g. 12UNITUTILITYCASE, 8UNITTITANTUBE): same rule per container item code.
- **Serial-tracked items** (`has_serial_number = 1`, e.g. TITANTUBE1M): same rule. Business-wise, internal loans are barcode-agnostic for these too.

## Acceptance tests and cleanup

- [ ] Loan 184036, TITANTUBE1M (24 loaned, 24 back, 12 swapped): no open `ship_back_missing` or `stock_mismatch`; a swap note lists the 12 + 12 barcodes.
- [ ] Loan 184172, POWERCON5 (6 loaned, 6 back, 10509571 kept, 10547266 sent): no open problem rows.
- [ ] A loan with 24 loaned and 23 shipped back still raises `ship_back_missing` for 1.
- [ ] A loan where a different item code was returned still flags.
- [ ] External sub-rental POs behave exactly as today.
- [ ] Re-run over history: the 295 swap rows (119 `ship_back_missing`, 176 `stock_mismatch`) and the related `barcode_wrong_site` rows clear automatically, using `cleared_at` rather than `resolved_by_user_id`, so they're not counted as manual fixes.
- [ ] The "short" rows get a second look to confirm their ship-backs aren't sitting in the override tables.

Questions for the software team: is there an existing hook to write an informational swap note, and should cleared swap rows stay visible under a filter?
