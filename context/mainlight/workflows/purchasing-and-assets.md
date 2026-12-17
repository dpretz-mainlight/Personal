# Workflow — Purchasing & Asset Management

> **Status: starter scaffold.** Outlines how gear is bought and managed across its life.
> Fill in `TODO`s with Main Light's actual process in Rental Advantage (RA).

**Audience:** purchasing, warehouse/ops, repairs.

## What this covers

Purchase orders, adding gear to inventory, and the full asset lifecycle — purchase,
service, repair, and retirement.

## Typical flow

1. **Purchase order (PO)** — create a PO to buy gear or services from a vendor.
2. **Receive** — receive items against the PO and add them to inventory as **assets** (with
   barcodes).
3. **In service** — assets are available for rental and tracked through orders.
4. **Repair** — when gear is damaged or fails (often flagged at check-in), route it to
   repair and out of available inventory until fixed.
5. **Retirement** — when gear is no longer serviceable, retire it from inventory.

## Key concepts

- **Asset lifecycle** — every owned item moves through purchase → service → repair →
  retirement, and its status should be accurate at each stage.
- **Repairs link back to ops** — damage found on check-in feeds the repair flow.

## TODO — fill in

- PO approval thresholds and who authorizes purchases
- Receiving steps and how assets/barcodes are created in RA
- Repair tracking (vendor vs. in-house, cost, downtime) and retirement criteria
