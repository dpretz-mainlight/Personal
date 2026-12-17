# Workflow — Rental Operations

> **Status: starter scaffold.** Outlines the rental order lifecycle. Fill in `TODO`s with
> how Main Light actually runs each step in Rental Advantage (RA).

**Audience:** rental reps, warehouse/ops, shipping & receiving.

## What this covers

Order management, inventory, barcoding, and shipping/receiving — the path a rental order
takes from intake to return.

## Typical order lifecycle

1. **Intake** — a rental order is created for a customer and date range.
2. **Availability** — confirm we have (or can source) every item; flag shortfalls for
   sub-rental (see [`sub-rentals.md`](sub-rentals.md)).
3. **Pick / pack** — pull and prepare the items; scan barcodes to attach assets to the order.
4. **Ship** — send the gear out for the rental window.
5. **Return** — gear comes back at the end of the window.
6. **Check-in** — scan and inspect returned items; flag damage/repairs (see
   [`purchasing-and-assets.md`](purchasing-and-assets.md)); return good gear to inventory.

## Key concepts

- **Barcoding / scanning** keeps inventory and order records accurate at every handoff.
- **Inventory availability** drives whether an order is filled from stock or sub-rented.

## TODO — fill in

- Exact RA steps/screens and status codes for each stage above
- Barcoding rules and what to do when a scan/asset is missing or damaged
- Shipping & receiving conventions (carriers, labels, timing, cutoffs)
- Handling for late returns, partial returns, and damage on return
