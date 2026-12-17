"""Base UES Aging Report builder — recreates Rental Advantage's built-in
Aging Report export, cent-accurate, for any fixture.

Usage:
    python3 build_report.py --data <rows.json> --output <fixture>.xlsx

Input JSON schema (one dict per barcode):
    barcode, b_created, serialnum, order_num, returns, description, site,
    base_cost, purchase_cost, useful_life_months, age_days, status
"""
import argparse
import datetime
import json
from decimal import Decimal, ROUND_HALF_DOWN

from openpyxl import Workbook


def round_half_down(x: float) -> float:
    """Bank-style rounding that matches RA's observed behavior.

    Use Decimal(str(x)) — Python's shortest round-tripping repr. RA's rounding
    matches this exactly. When the float's drift is large enough to change the
    shortest repr (e.g. 592.9*0.45 → '266.80500000000006'), the drift is
    preserved and HALF_DOWN rounds UP; when the drift is sub-repr (e.g.
    28.05*0.5 → '14.025'), str collapses to the clean decimal and HALF_DOWN
    rounds the exact .5 case DOWN. Decimal.from_float breaks this — it keeps
    the 3.5e-16 drift in 14.025, rounding to 14.03 when RA says 14.02.
    """
    return float(Decimal(str(x)).quantize(Decimal('0.01'), rounding=ROUND_HALF_DOWN))


def bv_monthly(base: float, age_months: int) -> float:
    """BV Monthly = iterative float subtraction of base/60 per month.

    Mathematically equals base * (1 - age_m/60). The closed-form equivalent
    (base * retention_literal) does NOT match RA: it rounds wrong in opposite
    directions at different bases/ages. RA's actual implementation accumulates
    float drift through per-month subtraction. That drift is precisely what
    decides the HALF_DOWN result at .XX5 midpoints.

    Confirmed across DMX5 (41.90 × 15 → 31.42500000000004 → 31.43;
    28.05 × 30 → 14.02499999999998 → 14.02) and Multi 12/100
    (592.90 × 33 → 266.8050000000002 → 266.81; 645.36 × 15 → 484.02). Only
    iterative subtraction matches all four.

    Year 5 (am >= 60) uses a retention floor of 0.00001 so BV never hits 0.
    """
    if age_months < 12:
        return float(base)
    if age_months >= 60:
        return float(base) * 0.00001
    md = float(base) / 60.0
    bv = float(base)
    for _ in range(age_months):
        bv -= md
    return bv


def bv_annual_deprec(age_days: int) -> float:
    if age_days < 365:   return 0.0
    if age_days < 730:   return 0.20
    if age_days < 1095:  return 0.40
    if age_days < 1460:  return 0.60
    if age_days < 1825:  return 0.80
    return 0.99999


def parse_date(s):
    if s is None:
        return None
    return datetime.datetime.fromisoformat(s.replace('Z', '+00:00')).date()


def _coerce_barcode(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return v


def _coerce_serial(v):
    if v is None:
        return None
    try:
        return int(v)
    except (TypeError, ValueError):
        # Excel accounting/negative format "(12345)" → -12345
        s = str(v).strip()
        if len(s) >= 3 and s.startswith('(') and s.endswith(')') and s[1:-1].isdigit():
            return -int(s[1:-1])
        return v


def build(data_path: str, output_path: str) -> int:
    with open(data_path) as f:
        rows = json.load(f)

    # Sort by Created date, then Barcode
    rows.sort(key=lambda r: (r['b_created'] or '', int(r['barcode']) if str(r['barcode']).isdigit() else r['barcode']))

    wb = Workbook()
    ws = wb.active
    ws.title = 'export-2'

    ws.append(['Barcode', 'Created', 'Serial Number', 'Order', 'Returns',
               'Description', 'Site', 'Status',
               'BV Monthly', 'BV Annual', 'Purchase Cost'])

    for r in rows:
        base = float(r['base_cost']) if r['base_cost'] else 0.0
        age_d = int(r['age_days']) if r['age_days'] is not None else 0
        # RA derives age_months from days, not MySQL TIMESTAMPDIFF(MONTH).
        age_m = int(age_d * 12 // 365)
        bv_m = round_half_down(bv_monthly(base, age_m))
        bv_a = round_half_down(base * (1 - bv_annual_deprec(age_d)))
        purchase = float(r['purchase_cost']) if r['purchase_cost'] else 0.0

        status = r['status']
        # Only show Order and Returns for Shipped barcodes
        if status == 'Shipped':
            order_val = int(r['order_num']) if r['order_num'] else None
            returns_val = parse_date(r['returns'])
        else:
            order_val = None
            returns_val = None

        ws.append([
            _coerce_barcode(r['barcode']),
            parse_date(r['b_created']),
            _coerce_serial(r['serialnum']),
            order_val,
            returns_val,
            r['description'],
            r['site'],
            status,
            bv_m,
            bv_a,
            purchase,
        ])

    date_fmt, money_fmt = 'mm-dd-yy', '"$"#,##0.00'
    for row in ws.iter_rows(min_row=2):
        row[1].number_format = date_fmt
        row[4].number_format = date_fmt
        row[8].number_format = money_fmt
        row[9].number_format = money_fmt
        row[10].number_format = money_fmt

    widths = {'A': 12.16, 'B': 11.0, 'C': 26.83, 'D': 12.0, 'E': 13.16,
              'F': 30.0,  'G': 12.66, 'H': 11.83, 'I': 10.66, 'J': 10.83, 'K': 12.0}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    wb.save(output_path)
    return ws.max_row - 1


def main():
    ap = argparse.ArgumentParser(description='Build the Base UES Aging Report.')
    ap.add_argument('--data', required=True, help='Input JSON data file')
    ap.add_argument('--output', required=True, help='Output .xlsx path')
    args = ap.parse_args()
    n = build(args.data, args.output)
    print(f'Saved {args.output} ({n} data rows)')


if __name__ == '__main__':
    main()
