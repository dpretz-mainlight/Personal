# Rental Advantage (RA) database — quick reference for the model

Database: **MySQL**, schema `mlidb`. Every table starts with `mli_`. Access is **read-only**.
Snapshot taken 2026-12-17 from the live database. Use `describe_table` if you need a column
that isn't listed here; never guess column names.

## Golden rules (read these first)

1. **Order numbers:** always show the number staff see in RA, never `mli_orders.id`.
   - Rental orders → `mli_orders.rental_contract_number`
   - Sale / used / service orders → `mli_orders.sale_invoice_number`
   - If the RA number is blank, say "RA number not found" — don't fall back to `id`.
2. **Big tables need filters.** `mli_scan_outs` (3.6M rows), `mli_scan_ins` (3.2M),
   `mli_tested_items` (2.9M), `mli_order_items` (1.4M), `mli_item_transactions` (1.2M),
   `mli_barcode_inventories` (700K). Always filter by `item_id`, `order_id`, `barcode_id`
   or a date range, and add `LIMIT` while exploring.
3. **Soft deletes:** most tables have `is_active`. Use `is_active = 1` unless told otherwise.
4. **Money and dates come back as text** (e.g. `"17.40"`, `"2026-12-17T11:16:44.000Z"`).
   Convert before doing math in Python.
5. **Use query_to_file for reports.** `mysql_query` returns at most 200 rows. For anything
   bigger, `query_to_file` saves every row to a JSON file that the report scripts can read.
6. **Never** run INSERT/UPDATE/DELETE etc. The connector blocks them anyway.

## Lookup values (these rarely change)

**Sites (`mli_sites`)**: 1 = DE (Delaware), 2 = FL (Florida), 3 = NV (Nevada),
4 = TN (Tennessee), 5 = NJ (New Jersey), 7 = MC (Corporate).
Active rental sites in practice: DE, NJ, NV (plus MC for corporate).

**Order types (`mli_order_types`, `mli_orders.order_type_id`)**:
1 RENT (Rental Contract) · 2 SALE · 4 SERV (Service) · 5 INST (Installation) ·
6 PROD (Production) · 7 EXTR (Extended Rental) · 8 XFER (Site Transfer – Rentals) ·
9 USED (Used Sale) · 10 MISSING (Lost/Missing) · 11 SUBRENT (SubRental) ·
12 LTRENT (Long-Term Rental) · 13 XFERS (Site Transfer – Sales) · 14 SERVICE (Service/RMA)
- Rental-type orders (`is_rent = 1`): 1, 7, 8, 11, 12, 14

**Order statuses (`mli_order_statuses`, `mli_orders.order_status_id`)**:
1 CANCELED · 2 CLOSED · 3 CONFIRMED · 4 MIXED · 5 PART-RET · 6 PART-SHIP · 7 QUOTE ·
8 RETURNED · 9 SHIPPED · 10 PENCIL · 11 SHIP-RET · 12 PART-STAGED · 13 STAGED ·
14 PART-STAGED-RET · 15 STAGED-RET

**Purchase order types (`mli_purchase_order_types`, `mli_purchase_orders.purchase_order_type_id`)**:
1 XASSET (Equipment / CapEx) · 2 SALE (Purchase for resale) · 3 SERVICE · 4 SUBRENTAL ·
5 SUPPLY · 6 REPAIRPART · 7 BuildingMaint · 8 Advertising · 9 Travel · 10 Taxes ·
11 Miscellaneous · 12 Utility · 13 MANUFACTURING · 14 MATERIAL

**Generic statuses (`mli_statuses`) — used by POs (`mli_purchase_orders.status_id`) and
manufacturing orders**: 1 DRAFT · 2 UNAPPROVED · 3 APPROVED · 4 QUOTE · 5 PENCIL · 6 SENT ·
7 CANCELED · 8 CONFIRMED · 9 PART-SHIPPED · 10 SHIPPED · 11 PART-RECEIVED · 12 RECEIVED ·
13 PART-RETURNED · 14 RETURNED · 15 CLOSED

**Repair statuses (`mli_repair_statuses`)**: 1 COMPLETE · 2 UNECONOMICAL · 3 NOPROBLEM ·
4 NOPARTS · 5 PREP (prep for sale) · 6 OTHER · 7 EXAMINED · 8 NEW · 9 SENTQC · 10 SENTRA ·
11 WAITPARTS · 12 RVCDPARTS · 13 BACKPARTS

**Item transaction types (`mli_item_transaction_types`)**: 1 ADJUST · 2 MISSING · 3 RETURN ·
4 RTRANSFER (rental→sales) · 5 SALE · 6 STRANSFER (sales→rental) · 7 SITE (site transfer) ·
8 USEDSALE

**Item types (`mli_item_types`)**: 1 STANDARD · 2 CONTAINER · 3 PACKAGE · 4 PART · 5 RACK ·
6 SALEPART · 7 SERVICE · 8 PERISHABLES · 9 SUBRENT

**Item categories (`mli_item_categories`, active ones)**: ACCESSORIES 11 · ASTERA 59 · CABLE 12 ·
CABLEACCESSORIES 48 · CABLEFEEDERPKG 49 · CASE 27 · CLEARANCE 51 · CONSOLES 25 · CONVFIXT 7 ·
DIAGNOSTICS 53 · DISTRO 16 · ENDOFLIFE 45 · FLUID 44 · FOLLOWSPOT 17 · GEL 28 · GOBO 2 ·
GRIPGEAR 50 · HARDWARE 18 · LADDER 19 · LAMPS 29 · LEDLIGHT 37 · LENSTUBES 56 · LIFTS 60 ·
MARKETING 43 · MATERIALS 54 · MOTORS 10 · MOVLIGHT 8 (Moving Lights) · NETWORKING 55 ·
OBSOLETE 57 · OFFICE 34 · PART 30 · PRODUCTION 3 · RETIRED 58 · RIGGINGHARDWARE 21 ·
SALEITEMS 41 · SKIDS 39 · SMKANDEFF 14 · SPECIALTY 38 · STROBES 13 · SUBRENT 61 · TAPE 42 ·
TRUSS 23 · TV-FILM 47

## Core tables and how they connect

```
mli_items (one row per product / "ItemCode")
  ├─< mli_barcodes            (one row per physical serialized unit; barcodes.item_id)
  │     ├─< mli_scan_outs     (unit scanned out onto an order; barcode_id, order_id)
  │     ├─< mli_scan_ins      (unit scanned back in; barcode_id, order_id)
  │     ├─< mli_barcode_inventories (status snapshots; latest row per barcode = current state)
  │     └─< mli_repair_items  (unit in a repair; barcode_id, repair_id)
  ├─< mli_order_items         (rental lines on orders; item_id, order_id)
  ├─< mli_order_sale_items    (sale / used lines on orders; item_id, order_id)
  ├─< mli_purchase_order_items(PO lines; item_id, purchase_order_id)
  ├─< mli_item_transactions   (stock movements, sales, transfers; item_id)
  └─< mli_roi_rentals         (monthly ROR/utilization rollup per site+item)
mli_orders ── customer_id → mli_customers ── contact_id → mli_contacts (names, company, address)
mli_purchase_orders ── vendor_id → mli_vendors ── contact_id → mli_contacts
mli_repairs ─< mli_repair_items
mli_manufacturing_orders ─< mli_manufacturing_order_items ; manufacturing_orders.purchase_order_id → POs
```

**Name lookups:** customers and vendors have no name column of their own — join to
`mli_contacts` and use `company` (or `first_name`/`last_name` for individuals).
Users (salespeople, technicians, creators) → `mli_users.full_name`.

### mli_items — products ("ItemCode" = `title`)
`id`, `title` (the ItemCode, e.g. "MAC-AURA-PXL"), `description` (human name),
`item_category_id`, `item_type_id`, `item_make_id` → mli_item_makes.title, `vendor_id`,
`is_rent_item`, `is_sale_item`, `is_used_item`, `is_rent_sale_item`, `is_manufacturing_item`,
`purchase_cost`, `average_purchase_cost`, `last_purchase_cost`, `acquisition_cost`, `value`,
`replacement_markup_percent`, `salvage_value`, `useful_life_months`,
`rent_stock`, `sale_stock`, `sale_price`, `used_price`, `list_price`, `dealer_price`,
`is_barcoded`, `has_serial_number`, `age_eligible_for_used_sale_months`, `site_id`, `is_active`, `created`

### mli_barcodes — physical units
`id` (the barcode, varchar — **the primary key**), `item_id`, `serialnum`, `site_id`,
`is_active`, `is_eligible_for_used_sale`, `is_used_sale_hold`, `note`, `created` (= date the
unit entered inventory; used for age), `modified`

### mli_barcode_inventories — current unit status
`barcode_id`, `item_id`, `site_id`, `is_on_order` (≠0 means out on an order), `is_inactive`,
`is_incorrect_site`, `created`. **Current status = the row with MAX(id) per barcode_id.**

### mli_orders — every order (rental, sale, used, transfer, sub-rent…)
Numbers: `rental_contract_number`, `sale_invoice_number` (see golden rule 1), `name` (job name),
`order_type_id`, `order_status_id`, `rental_order_status_id`, `sales_order_status_id`,
`customer_id`, `site_id`, `salesperson_user_id`, `po_number`.
Dates: `date_prep`, `date_ship`, `date_arrive`, `date_use_begin`, `date_use_end`,
`date_depart`, `date_receive` (return), `date_extended`, `date_billing_begin`,
`date_billing_end`, `date_sales_ship`, `date_sales_required`, `date_confirmed`, `created`.
Money: `amount_rental`, `amount_sales`, `amount_production`, `amount_subtotal`, `amount_tax`,
`amount_shipping`, `amount_total`, `amount_invoiced`, `amount_paid`, `amount_deposit`,
`amount_prepayment`, `value`. Flags: `is_paid`, `is_invoiced`, `is_customer_cancel`, `is_active`.

### mli_order_items — rental lines
`order_id`, `item_id`, `quantity`, `subrent_quantity`, `subrent_vendor_id`,
`subrent_purchase_order_id`, `rate_period`, `amount_rate`, `amount_subtotal`, `amount_total`,
`percentage_discount`, `date_ship`, `date_receive`, `parent_id` (package parent), `is_active`

### mli_order_sale_items — sale / used lines
`order_id`, `item_id`, `quantity`, `quantity_invoiced`, `purchase_cost`, `sale_price`,
`percentage_discount`, `amount_subtotal`, `amount_total`, `site_id`, `written_off_barcode_id`, `is_active`

### mli_scan_outs / mli_scan_ins — barcode movements
scan_outs: `barcode_id`, `order_id`, `item_id`, `scan_in_id` (null = still out), `is_missing`,
`is_lost`, `is_subrent_return`, `created`, `is_active`.
scan_ins: `barcode_id`, `order_id`, `item_id`, `created` (return time), `is_active`.

### mli_purchase_orders / mli_purchase_order_items
PO: `id` (uuid), `number` (the PO number staff see), `purchase_order_type_id`, `status_id`,
`vendor_id`, `date`, `date_invoice`, `date_payment_due`, `amount_items`, `amount_subtotal`,
`amount_tax`, `amount_shipping`, `amount_total`, `order_id` (linked customer order, for
sub-rentals), `repair_id`, `site_id`, `vendor_ref`, `description`, `is_active`,
sub-rent dates `date_subrent_pickup`, `date_subrent_deliver`, `date_vendor_return`.
PO lines: `purchase_order_id`, `item_id`, `description`, `quantity`, `quantity_received`,
`quantity_returned`, `amount` (unit), `amount_total`, `vendor_rate`, `vendor_rate_period`,
`date_delivery_expected`, `order_item_id`, `site_id`, `is_active`

### mli_item_transactions / mli_item_transaction_barcodes
Transactions: `item_transaction_type_id`, `item_id`, `site_id`, `quantity`, `is_reduction`,
`cost_per_unit`, `total`, `order_id`, `purchase_order_id`, `purchase_order_item_id`,
`po_number`, `invoice`, `is_rent_item`, `created`, `is_active`.
Barcode links: `item_transaction_id`, `barcode_id`, `book_value_amount`,
`book_value_amount_annual` — the dollar value assigned to a barcode when it was created/received.

### mli_roi_rentals — monthly return-on-rental rollup (used by ROR & trend reports)
`site_id`, `item_id`, `year`, `month`, `owned_quantity`, `average_owned_quantity`,
`owned_revenue_amount`, `internal_subrent_revenue_amount`, `vendor_quantity`,
`vendor_revenue_amount`, `vendor_cost_amount`, `average_cost_amount`, `owned_cost_amount`,
`replacement_cost_amount`, `days`, `weeks_billed`, `weeks_subrented_internal`, `weeks_subrented_vendor`

### mli_repairs / mli_repair_items
Repairs: `id`, `repair_status_id`, `is_customer_units`, `customer_id`, `problem_description`,
`date_received`, `date_promised`, `estimated_cost`, `assigned_technician_id` → mli_users,
`repair_completed`, `repair_completed_date`, `rental_repair`, `rental_contract_number`,
`sale_invoice_number`, `ra_number`/`ra_*` (vendor RMA fields), `site_id`, `created`.
Repair items: `repair_id`, `item_id`, `barcode_id`, `make`, `model`, `serial_number`

### mli_manufacturing_orders / _items
MO: `id`, `number`, `status_id` (mli_statuses), `purchase_order_id`, `description`, `date`,
`date_required`, `date_completed`, `amount_cost`, `assigned_technician_id`, `site_id`.
Items: `manufacturing_order_id`, `item_id`, `quantity`, `quantity_completed`, `amount_cost`, `amount_cost_total`

### mli_site_budgets — monthly budget vs billed per site & order type
`site_id`, `order_type_id`, `year`, `month`, `budget`, `breakeven`, `billed`, `credited`,
`projected`, `projected_unconfirmed` (+ `mid_*` and `end_*` snapshots)

### Others you may need
`mli_customers` (`contact_id`, `customer_category_id`, `payment_term_id`, `is_hold`, `is_active`) ·
`mli_contacts` (`company`, `first_name`, `last_name`, `email`, `phone`, `city`, `state`) ·
`mli_vendors` (`contact_id`, `payment_term_id`, `credit_limit`) · `mli_users` (`full_name`, `site_primary_id`) ·
`mli_payment_terms` (`title`, `term_days`) · `mli_credit_memos` / `mli_credit_memo_items` ·
`mli_invoice_payments` · `mli_subrent_orders` · `mli_lost_units` · `mli_container_packs` ·
`mli_testings` / `mli_tested_items` · `mli_item_inventories` / `mli_rental_inventories` (hand counts) ·
`mli_salespeople` (`user_id`) · `mli_item_makes` (`title` = manufacturer)

## Handy query patterns

**Find an item by name**
```sql
SELECT id, title, description, purchase_cost, useful_life_months
FROM mli_items
WHERE (title LIKE '%aura%' OR description LIKE '%aura%') AND is_rent_item = 1 AND is_active = 1;
```

**Units owned per site for one item**
```sql
SELECT s.title AS site, COUNT(*) AS units
FROM mli_barcodes b LEFT JOIN mli_sites s ON s.id = b.site_id
WHERE b.item_id = 1234 AND b.is_active = 1
GROUP BY s.title;
```

**Orders shipping tomorrow (with the right RA number)**
```sql
SELECT COALESCE(NULLIF(o.rental_contract_number,''), o.sale_invoice_number) AS ra_number,
       ot.title AS type, o.name AS job, c.company AS customer, s.title AS site, o.date_ship
FROM mli_orders o
JOIN mli_order_types ot ON ot.id = o.order_type_id
LEFT JOIN mli_customers cu ON cu.id = o.customer_id
LEFT JOIN mli_contacts c ON c.id = cu.contact_id
LEFT JOIN mli_sites s ON s.id = o.site_id
WHERE DATE(o.date_ship) = CURDATE() + INTERVAL 1 DAY
  AND o.order_status_id NOT IN (1, 7, 10)   -- not canceled / quote / pencil
  AND o.is_active = 1
ORDER BY s.title, ra_number;
```
(Each order has exactly one of the two numbers: rental types fill `rental_contract_number`,
SALE / USED / MISSING / XFERS fill `sale_invoice_number` — so the COALESCE above always
shows the right one.)

**Straight-line book value of a unit** (what the aging reports use)
```sql
GREATEST(0, ROUND(i.purchase_cost * GREATEST(0,
   (i.useful_life_months - TIMESTAMPDIFF(MONTH, b.created, NOW())) / i.useful_life_months), 2))
```
