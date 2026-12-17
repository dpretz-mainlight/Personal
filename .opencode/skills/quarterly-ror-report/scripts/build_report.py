#!/usr/bin/env python3
"""
build_report.py — MLL ROR Report (quarterly trailing-12-month workbook)

Consolidates per-category CSVs exported from Rental Advantage's portal
into the canonical MLL ROR Report .xlsx with five tabs:

  1. 12m ROR Summary    — dept × site rollup with targets + variance
  2. 12m ROR Combined   — all sites, item + site sub-row detail
  3. 12m DE             — Delaware items only, sorted by ROR desc
  4. 12m NJ             — New Jersey items only, sorted by ROR desc
  5. 12m NV             — Nevada items only, sorted by ROR desc

Layout matches Dave's "Pretz Formatting" template:
  • Header on row 1 (no title row), dark red fill, white bold, repeats on print
  • Dept divider rows (col A = dept name) and dept Total rows are color-coded
    per site identity on the per-site tabs; dark green on Combined
  • Col A is BLANK on item rows and site sub-rows
  • Item rows yellow, site sub-rows colored by site on Combined
  • Dark gray spacer row between departments
  • Print: landscape, fit-to-height 100, header & footer
"""

import argparse, csv, json, os, re, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, Rule, DataBar, FormatObject

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

CSV_FILENAME_TO_DEPT = {
    "MovLights":      "Moving Lights",
    "LED Lights":     "LEDs",
    "Astera":         "Astera",
    "Consoles":       "Consoles",
    "Truss":          "Truss",
    "Motors":         "Motors",
    "Lifts":          "Lifts",
    "GripGear":       "GripGear",
    "Cable":          "Cable",
    "Distro":         "Distros",
    "Networking":     "Networking",
    "FollowSpots":    "FollowSpots",
    "Effects":        "Smoke/Effects",
    "Conventionals":  "Conventional Fixtures",
    "TV-Film":        "TV/Film",
    "Specialty":      "Specialty",
    "LensTubes":      "Lens Tubes",
    "Obsolete":       "Obsolete",
}

# Site sub-row colors used on the Combined tab
SITE_FILL_COMBINED = {
    "Delaware":   "D8FEB0",   # pastel green
    "Nevada":     "E5DDED",   # pastel lavender
    "New Jersey": "DCE6F4",   # pastel blue
    "Tennessee":  "FCE4D0",   # pastel peach
    "Corporate":  "D9D9D9",   # light gray
}

# Default order of sites in the toggle bar (Summary + Combined). May be
# narrowed at runtime via compute_active_sites(include_tn=...) — Tennessee
# is OMITTED unless the user explicitly opts in.
TOGGLE_BAR_SITES = ["Delaware", "Nevada", "Tennessee", "New Jersey", "Corporate"]


def compute_active_sites(include_tn=False):
    """Return the list of sites that should appear in the workbook.

    Tennessee is EXCLUDED by default — TN closed 2025-07-01 and most
    quarterly reports should drop it. The skill workflow ALWAYS asks Dave
    whether to include TN before running; this function accepts the
    answer as an explicit boolean.

    Pass include_tn=True only when Dave affirmatively asks for TN
    (e.g. for a historical comparison covering pre-closure periods)."""
    if include_tn:
        return list(TOGGLE_BAR_SITES)
    return [s for s in TOGGLE_BAR_SITES if s != "Tennessee"]

# Per-site tabs: (csv-site-name, tab-name, header-text-site, dept-divider-fill)
# Dept-divider colors match the pastel site palette used on the Summary.
SITE_TABS = [
    ("Delaware",   "12m DE", "Delaware",   "D8FEB0"),   # pastel green
    ("New Jersey", "12m NJ", "New Jersey", "DCE6F4"),   # pastel blue
    ("Nevada",     "12m NV", "Nevada",     "E5DDED"),   # pastel lavender
]

ALL_SITES = ["Delaware", "Nevada", "Tennessee", "New Jersey"]

# Fills
HEADER_FILL_COLOR    = "963634"   # dark red — header row 1 on data tabs
HEADER_FONT_COLOR    = "FFFFFF"
DEPT_COMBINED_FILL   = "00652F"   # dark green dept divider on Combined
DEPT_COMBINED_FONT   = "FFFFFF"   # white text on dark green
ITEM_FILL            = "FFFF00"   # yellow
SPACER_FILL          = "595959"   # dark gray spacer row between depts

# Summary tab fills
FILL_SUM_DEPT = "FFFF00"
FILL_SUM_SITE = "D9E1F2"
FILL_INPUT    = "9F86C0"   # lighter purple — user-editable cells (Dave's convention)
INPUT_FONT_COLOR = "FFFFFF"

# Default ROR targets per department (from Dave's RA portal config screenshot).
# Util target defaults to 0.40 for every department; Dave can override per-row
# in the input table on the right of the Summary tab.
DEFAULT_ROR_TARGETS = {
    "Astera":                  0.70,
    "Cable":                   0.52,
    "Consoles":                0.50,
    "Conventional Fixtures":   0.38,
    "Distros":                 0.40,
    "FollowSpots":             0.40,
    "GripGear":                0.40,
    "LEDs":                    0.60,
    "Lens Tubes":              0.38,
    "Lifts":                   0.47,
    "Motors":                  0.47,
    "Moving Lights":           0.40,
    "Networking":              0.40,
    "Obsolete":                0.25,
    "Smoke/Effects":           0.45,
    "Specialty":               0.38,
    "Truss":                   0.47,
    "TV/Film":                 0.42,
}
DEFAULT_UTIL_TARGET = 0.40

FMT_INT         = "General"
FMT_MONEY_ACC   = '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'
FMT_MONEY_PLAIN = '"$"#,##0.00'
FMT_PCT         = "0.00%"
FMT_TARGET      = "0%"
FMT_VARIANCE    = "0.0%"

# IMPORTANT: H = Utilization, I = Annual ROA (swapped from RA's CSV order)
HEADERS_DATA = [
    "Department", "Site", "Category",
    "Owned", "Avg \nOwned", "Owned Revenue",
    "Annual ROR", "Utilization", "Annual ROA",
    "Total Replacement Value", "Total Owned Cost",
    "Total Owned Replacement", "Replacement",
    "Total Avg \nReplacement", "Average Cost",
]
COL_LETTERS = list("ABCDEFGHIJKLMNO")

DATA_COL_TO_CSV = {
    "D": "Owned",
    "E": "Avg Owned",
    "F": "Owned Revenue",
    "G": "Annual ROR",
    "H": "Utilization",            # swapped to H
    "I": "Annual ROA",             # swapped to I
    "J": "Total Replacement Value",
    "K": "Total Owned Cost",
    "L": "Total Owned Replacement",
    "M": "Replacement",
    "N": "Total Avg Replacement",
    "O": "Average Cost",
}

COL_FORMATS = {
    "D": FMT_INT,        "E": FMT_INT,
    "F": FMT_MONEY_ACC,
    "G": FMT_PCT,        "H": FMT_PCT,       "I": FMT_PCT,
    "J": FMT_MONEY_PLAIN,
    "K": FMT_MONEY_ACC,  "L": FMT_MONEY_ACC,
    "M": FMT_MONEY_ACC,  "N": FMT_MONEY_ACC, "O": FMT_MONEY_ACC,
}

COL_WIDTHS_COMBINED = {
    "A": 21.16, "B": 16.16, "C": 57.33, "D": 12.66, "E": 11.33,
    "F": 18.66, "G": 16.33, "H": 16.66, "I": 16.66, "J": 20.16,
    "K": 20.66, "L": 18.16, "M": 17.33, "N": 20.66, "O": 17.66,
}
COL_WIDTHS_SITE = dict(COL_WIDTHS_COMBINED, A=33.33)

FONT_DEFAULT = Font(name="Aptos Narrow", size=11)
FONT_BOLD    = Font(name="Aptos Narrow", size=11, bold=True)
FONT_HEADER  = Font(name="Aptos Narrow", size=11, bold=True,
                    color=HEADER_FONT_COLOR)
FONT_DEPT_WHITE = Font(name="Aptos Narrow", size=11, bold=True,
                       color=DEPT_COMBINED_FONT)


def F(rgb): return PatternFill("solid", fgColor=rgb)


def add_site_toggle_bar(ws, anchor_row=1, sites=None):
    """Vertical site-toggle card anchored at (anchor_row, col A).

    Layout (anchor_row = 1):
      A1: "Show Sites:" header
      A2 / B2: "Delaware" / ☑
      A3 / B3: "Nevada"   / ☑
      A4 / B4: "Tennessee"/ ☑
      A5 / B5: "New Jersey"/ ☑
      A6 / B6: "Corporate"/ ☑

    The toggle cells (col B) hold 1 (checked) or 0 (unchecked). They use a
    custom number format `"☑";;"☐"` so they render as visual checkboxes in
    every Excel version (no VBA, no x14 extensions needed). Data validation
    restricts the value to 1 or 0 so users can pick from a dropdown if they
    don't want to type. Conditional formatting turns the cell green when
    checked, gray when unchecked.

    Returns {site_name: absolute_cell_address} (e.g. {'Delaware': '$B$2', ...}).
    """
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import CellIsRule
    medium_b = Side(border_style="medium", color="000000")

    # Header label
    h = ws.cell(row=anchor_row, column=1, value="Show Sites:")
    h.font = Font(name="Aptos Narrow", size=11, bold=True)
    h.alignment = Alignment(horizontal="left", vertical="center")
    h.border = Border(top=medium_b, bottom=medium_b, left=medium_b, right=medium_b)
    bh = ws.cell(row=anchor_row, column=2)   # blank but bordered
    bh.border = Border(top=medium_b, bottom=medium_b, left=medium_b, right=medium_b)

    dv = DataValidation(type="list", formula1='"YES,NO"', allow_blank=False)
    ws.add_data_validation(dv)

    sites_to_render = sites if sites is not None else TOGGLE_BAR_SITES
    toggles = {}
    for i, site in enumerate(sites_to_render):
        rr = anchor_row + 1 + i
        # Site name cell (col A)
        a = ws.cell(row=rr, column=1, value=site)
        a.font = Font(name="Aptos Narrow", size=11)
        a.alignment = Alignment(horizontal="left", indent=1)
        a.border = Border(top=medium_b, bottom=medium_b, left=medium_b, right=medium_b)
        # Toggle cell (col B) — YES (default, on) or NO (off)
        b = ws.cell(row=rr, column=2, value="YES")
        b.font = Font(name="Aptos Narrow", size=11, bold=True)
        b.alignment = Alignment(horizontal="center", vertical="center")
        b.fill = F("D8FEB0")    # default green when YES
        b.border = Border(top=medium_b, bottom=medium_b, left=medium_b, right=medium_b)
        dv.add(b)
        toggles[site] = f"$B${rr}"
        # CF: red-ish fill when NO
        ws.conditional_formatting.add(
            b.coordinate,
            CellIsRule(operator="equal", formula=['"NO"'],
                       fill=PatternFill("solid", fgColor="F2DCDB")),
        )
        ws.row_dimensions[rr].height = 18

    # Column widths so the card sits nicely
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 18)
    ws.column_dimensions["B"].width = 6

    return toggles


def toggle_card_height(sites=None):
    """Number of rows the toggle card occupies (label + 1 per site)."""
    return 1 + len(sites if sites is not None else TOGGLE_BAR_SITES)


def _apply_site_toggle_cf(ws, first_data_row, last_data_row, site_col_letter, toggle_refs):
    """For rows whose `site_col_letter` value equals a site and that site's
    toggle = "NO", make the row visually invisible (white fill, white font)."""
    from openpyxl.formatting.rule import FormulaRule
    rng = f"A{first_data_row}:O{last_data_row}"
    for site, addr in toggle_refs.items():
        formula = (
            f'AND(${site_col_letter}{first_data_row}="{site}",'
            f'{addr}="NO")'
        )
        rule = FormulaRule(
            formula=[formula],
            stopIfTrue=True,
            fill=PatternFill("solid", fgColor="FFFFFF"),
            font=Font(color="FFFFFF"),
        )
        ws.conditional_formatting.add(rng, rule)


def toggle_addrs_absolute(toggles):
    """add_site_toggle_bar already returns absolute addresses — pass through."""
    return dict(toggles)


def compute_summary_toggle_refs(num_depts, sheet_name="12m ROR Summary", sites=None):
    """Predict where the Summary tab's toggle card will sit so OTHER tabs can
    bake cross-sheet references into their formulas before Summary is built.

    The Summary toggle card sits at the bottom of the sheet, immediately to
    the left of the target table. Layout (same as build_summary_tab):
      row 1: header band ('12 Month ROR' / '12 Month Util' merged)
      row 2: column headers
      rows 3..(2 + 5*N): main data (N depts × 5 rows each)
      row (5N + 5): blank
      row (5N + 5): target table header + toggle card 'Show Sites:'  ← anchor
      rows (5N + 6)..(5N + 10): 5 toggle rows (one per site)
    """
    sites_to_render = sites if sites is not None else TOGGLE_BAR_SITES
    rows_per_dept = 1 + len(sites_to_render) - 1  # dept + (sites - 1: Corporate doesn't get a Summary row)
    # Actually: Summary main table has dept row + 1 row per site that
    # appears under the dept (excludes Corporate — see ALL_SITES handling).
    # Recompute based on dept_row_count = 1 + #site rows under each dept.
    summary_site_count = len([s for s in sites_to_render if s != "Corporate"])
    main_data_start = 3
    main_data_end = main_data_start + (1 + summary_site_count) * num_depts - 1
    toggle_anchor = main_data_end + 3
    refs = {}
    for i, site in enumerate(sites_to_render):
        rr = toggle_anchor + 1 + i
        refs[site] = f"'{sheet_name}'!$B${rr}"
    return refs


def autofit_columns(ws, skip=("A",), min_w=8, max_w=60, padding=2):
    """Auto-size column widths based on cell content.

    - Skips columns named in `skip`.
    - Numeric/percent/currency values are measured by their *formatted*
      length (e.g. "$1,234,567.89") not the raw float string.
    - Formula cells (string starts with "=") are SKIPPED — their on-screen
      rendering is the computed numeric, not the formula text. We don't
      have the computed value (openpyxl can't recalc), so we let bestFit
      handle them on first open.
    """
    from openpyxl.utils import get_column_letter
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        if letter in skip: continue
        max_len = 0
        for row in range(1, ws.max_row + 1):
            c = ws.cell(row=row, column=col_idx)
            v = c.value
            if v is None: continue
            if isinstance(v, str) and v.startswith("="):
                continue  # formula — width determined by Excel on open
            if isinstance(v, (int, float)):
                nf = c.number_format or ""
                if "%" in nf:
                    s = f"{v*100:,.2f}%"
                elif "$" in nf:
                    s = f"${abs(v):,.2f}"
                else:
                    s = f"{v:,}" if isinstance(v, int) else f"{v}"
            else:
                s = str(v)
            longest = max((len(line) for line in s.split("\n")), default=0)
            if longest > max_len: max_len = longest
        width = min(max(max_len + padding, min_w), max_w)
        ws.column_dimensions[letter].width = width
        ws.column_dimensions[letter].bestFit = True


# ---------------------------------------------------------------------------
# CSV parsing
# ---------------------------------------------------------------------------

def parse_money(v):
    if v is None: return None
    v = str(v).strip()
    if v == "" or v in ("∞", "INF", "inf"): return None
    neg = v.startswith("(") and v.endswith(")")
    v = v.strip("()").replace("$", "").replace(",", "").strip()
    try:
        n = float(v); return -n if neg else n
    except ValueError:
        return None

def parse_pct(v):
    if v is None: return None
    v = str(v).strip()
    if v == "" or v in ("∞", "INF", "inf"): return None
    if v.endswith("%"):
        try: return float(v[:-1]) / 100.0
        except ValueError: return None
    try: return float(v)
    except ValueError: return None

def parse_int(v):
    if v is None: return None
    v = str(v).strip()
    try: return int(v)
    except ValueError:
        try: return float(v)
        except ValueError: return None

def coerce(col, raw):
    if col in ("Owned", "Avg Owned"):
        return parse_int(raw)
    if col in ("Annual ROR", "Annual ROA", "Utilization"):
        return parse_pct(raw)
    if col in ("Owned Revenue", "Total Replacement Value", "Total Owned Cost",
               "Total Owned Replacement", "Replacement",
               "Total Avg Replacement", "Average Cost"):
        return parse_money(raw)
    return raw


def load_csv(path):
    items = []; cur = None
    with open(path, encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            site = (row.get("Site") or "").strip()
            cat  = (row.get("Category") or "").strip()
            if not cat: continue
            data = {k: coerce(k, row.get(k)) for k in row if k not in ("Site", "Category")}
            if site == "":
                if cur is not None: items.append(cur)
                cur = (cat, data, [])
            else:
                if cur is None: continue
                cur[2].append((site, data))
    if cur is not None: items.append(cur)
    return items


# ---------------------------------------------------------------------------
# Sort logic
# ---------------------------------------------------------------------------

def natural_key(s):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", s)]

def sort_cable(items):
    return sorted(items, key=lambda it: (len(it[0]), natural_key(it[0])))

def sort_truss(items):
    silver, black, other = [], [], []
    for it in items:
        d = it[0].lower()
        if "silver" in d: silver.append(it)
        elif "black" in d: black.append(it)
        else: other.append(it)
    key = lambda it: (len(it[0]), natural_key(it[0]))
    return sorted(silver, key=key) + sorted(black, key=key) + sorted(other, key=key)


# ---------------------------------------------------------------------------
# Row helpers
# ---------------------------------------------------------------------------

def apply_row_format(ws, row, fill_color, font=None, bold=False):
    """Apply consistent fill + font + number formats to a full row A:O."""
    f = font or (FONT_BOLD if bold else FONT_DEFAULT)
    fill = F(fill_color) if fill_color else PatternFill(fill_type=None)
    for col_idx in range(1, 16):
        c = ws.cell(row=row, column=col_idx)
        c.fill = fill
        c.font = f
        letter = COL_LETTERS[col_idx - 1]
        if letter in COL_FORMATS:
            c.number_format = COL_FORMATS[letter]


def write_data_row(ws, row, *, fill_color=None, site=None, category=None, data=None, bold=False):
    """Write a data row (item row or site sub-row). Col A always BLANK."""
    apply_row_format(ws, row, fill_color, bold=bold)
    if site is not None:     ws.cell(row=row, column=2).value = site
    if category is not None: ws.cell(row=row, column=3).value = category
    for letter, csv_key in DATA_COL_TO_CSV.items():
        col_idx = COL_LETTERS.index(letter) + 1
        c = ws.cell(row=row, column=col_idx)
        if data is not None:
            v = data.get(csv_key)
            if v is not None: c.value = v
        if letter in ("D", "E", "G", "H", "I"):
            c.alignment = Alignment(horizontal="center")
        elif letter in ("F", "J", "K", "L", "M", "N", "O"):
            c.alignment = Alignment(horizontal="right")


def write_dept_marker_row(ws, row, label, fill_color, font_color):
    """Dept divider OR dept total — col A = label, full row uses dept fill."""
    apply_row_format(ws, row, fill_color,
                     font=Font(name="Aptos Narrow", size=11, bold=True, color=font_color))
    ws.cell(row=row, column=1).value = label


def write_spacer_row(ws, row):
    apply_row_format(ws, row, SPACER_FILL)


# ---------------------------------------------------------------------------
# Header + page setup
# ---------------------------------------------------------------------------

def setup_data_tab_header(ws, header_label, col_a_width, header_row=1):
    """Write the dark-red data-header row at `header_row` (default 1 — set
    to 2 when there is a toggle bar above it). Set print/header/footer
    options for the tab."""
    for i, h in enumerate(HEADERS_DATA, start=1):
        c = ws.cell(row=header_row, column=i, value=h)
        c.fill = F(HEADER_FILL_COLOR)
        c.font = FONT_HEADER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 34.0

    ws.column_dimensions["A"].width = col_a_width

    # Page setup — repeat the header row(s) on print
    if header_row == 1:
        ws.print_title_rows = "1:1"
    else:
        ws.print_title_rows = f"1:{header_row}"

    # Freeze panes so the header row stays visible while scrolling
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1).coordinate

    # Fit-to-page: 1 wide × 1000 tall (one column-strip per page,
    # effectively unlimited vertical pages)
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 1000
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.top    = 1.0
    ws.page_margins.bottom = 1.0
    ws.page_margins.left   = 0.75
    ws.page_margins.right  = 0.75

    ws.oddHeader.center.text = f"{header_label}\n&F"
    ws.oddHeader.center.size = 11
    ws.oddFooter.left.text   = "&P / &N"
    ws.oddFooter.right.text  = "&F\n&D — &T"


def write_dept_total_formulas(ws, r, ref_rows):
    """Per-site tab dept-total formulas. Same per-item aggregation math as
    the Combined tab so numbers match the artifact / RA portal.
    ROR = SUMPRODUCT(G_i * E_i * M_i) / SUMPRODUCT(E_i * M_i)
    ROA = SUMPRODUCT(I_i * D_i * M_i) / SUMPRODUCT(D_i * M_i)"""
    if not ref_rows: return
    f_sum = "+".join(f"F{x}" for x in ref_rows)
    j_sum = "+".join(f"J{x}" for x in ref_rows)
    num_ror = "+".join(f"G{x}*E{x}*M{x}" for x in ref_rows)
    den_ror = "+".join(f"E{x}*M{x}" for x in ref_rows)
    num_roa = "+".join(f"I{x}*D{x}*M{x}" for x in ref_rows)
    den_roa = "+".join(f"D{x}*M{x}" for x in ref_rows)
    ws.cell(row=r, column=6).value  = f"={f_sum}"
    ws.cell(row=r, column=10).value = f"={j_sum}"
    ws.cell(row=r, column=7).value  = f"=IFERROR(({num_ror})/({den_ror}),\"\")"
    ws.cell(row=r, column=9).value  = f"=IFERROR(({num_roa})/({den_roa}),\"\")"


def write_dept_total_formulas_toggled(ws, r, data_start, data_end, toggle_refs, item_agg_rows=None):
    """Dept-total formulas that match the artifact's per-item aggregation math.

    Key insight: the artifact computes dept-level ROR/ROA using PER-ITEM
    aggregates (annRev_i = ROR_i × avgOwned_i × replacement_i), summed
    across items — NOT by summing across per-site sub-rows. Per-site sums
    give a slightly-off answer because per-site ceiling of avgOwned adds up
    differently than ceiling-of-per-item-sumAvg.

    Formulas emitted:
      F (Revenue)  = SUM over item-agg F values
      J (ReplVal)  = SUM over item-agg J values
      G (ROR)      = SUMPRODUCT(G_i * E_i * M_i) / SUMPRODUCT(E_i * M_i)
                     where i iterates the item-agg rows
      I (ROA)      = SUMPRODUCT(I_i * D_i * M_i) / SUMPRODUCT(D_i * M_i)

    The `toggle_refs` param is retained for signature compatibility but no
    longer alters the totals (dept totals reflect all sites as exported
    from the artifact). If you want per-site slice numbers, re-export the
    JSON from the artifact with only the sites you want selected."""
    if not item_agg_rows:
        return

    # Build cell references for item-agg rows only (skip site sub-rows).
    def col_terms(letter):
        return ",".join(f"{letter}{r_}" for r_ in item_agg_rows)

    f_sum = "+".join(f"F{r_}" for r_ in item_agg_rows)
    j_sum = "+".join(f"J{r_}" for r_ in item_agg_rows)

    ws.cell(row=r, column=6).value  = f"={f_sum}"
    ws.cell(row=r, column=10).value = f"={j_sum}"

    # Multi-row SUMPRODUCT: pack the items into (G, E, M) triples via
    # arithmetic inside a helper array. Since Excel doesn't accept
    # discontiguous ranges directly in SUMPRODUCT, we expand into an
    # explicit sum of per-item G*E*M / per-item E*M.
    num_ror = "+".join(f"G{r_}*E{r_}*M{r_}" for r_ in item_agg_rows)
    den_ror = "+".join(f"E{r_}*M{r_}" for r_ in item_agg_rows)
    num_roa = "+".join(f"I{r_}*D{r_}*M{r_}" for r_ in item_agg_rows)
    den_roa = "+".join(f"D{r_}*M{r_}" for r_ in item_agg_rows)

    ws.cell(row=r, column=7).value  = f"=IFERROR(({num_ror})/({den_ror}),\"\")"
    ws.cell(row=r, column=9).value  = f"=IFERROR(({num_roa})/({den_roa}),\"\")"


# ---------------------------------------------------------------------------
# Combined tab builder
# ---------------------------------------------------------------------------

def build_combined_tab(ws, dept_blocks, toggle_refs, active_sites=None):
    """Build the Combined tab. Site sub-rows whose name isn't in
    `active_sites` are filtered out — used to drop Tennessee from reports
    whose window starts after TN's effective cutoff."""
    if active_sites is None:
        active_sites = list(TOGGLE_BAR_SITES)
    active_set = set(active_sites)
    header_row = 1
    setup_data_tab_header(ws, "MLL Combined 12month Rolling ROR",
                          col_a_width=21.16, header_row=header_row)
    r = header_row + 1
    first = True
    sections = {}
    for dept, items in dept_blocks:
        if not items: continue
        if not first:
            write_spacer_row(ws, r); r += 1
        first = False
        divider_row = r
        write_dept_marker_row(ws, r, dept, DEPT_COMBINED_FILL, DEPT_COMBINED_FONT); r += 1
        data_start = r
        item_agg_rows = []   # track the item-aggregate rows for the dept total math
        for desc, agg, sites in items:
            write_data_row(ws, r, fill_color=ITEM_FILL, category=desc, data=agg, bold=True)
            item_agg_rows.append(r)
            r += 1
            for site_name, sdata in sites:
                if site_name not in active_set:
                    continue   # site dropped from this report (e.g. TN past cutoff)
                fill = SITE_FILL_COMBINED.get(site_name) or None
                write_data_row(ws, r, fill_color=fill, site=site_name, data=sdata)
                r += 1
        data_end = r - 1
        total_row = r
        write_dept_marker_row(ws, r, f"{dept} Total", DEPT_COMBINED_FILL, DEPT_COMBINED_FONT)
        # Dept totals use PER-ITEM math (matches the artifact / RA portal
        # cent-for-cent). Toggles no longer recompute the numbers — they
        # only hide site sub-rows visually. Re-export the JSON with a
        # different site selection if you need slice-specific totals.
        write_dept_total_formulas_toggled(ws, r, data_start, data_end,
                                          toggle_refs, item_agg_rows=item_agg_rows)
        r += 1
        sections[dept] = {
            "divider_row": divider_row,
            "data_start": data_start,
            "data_end": data_end,
            "total_row": total_row,
        }

    # Site sub-row visual-hide CF (white-on-white when toggle = "NO")
    last_row = r - 1
    if last_row >= header_row + 1:
        _apply_site_toggle_cf(ws, first_data_row=header_row + 1, last_data_row=last_row,
                              site_col_letter="B", toggle_refs=toggle_refs)

    autofit_columns(ws, skip=("A",))
    return sections


# ---------------------------------------------------------------------------
# Per-site tab builder
# ---------------------------------------------------------------------------

def build_site_tab(ws, dept_blocks, site_filter, header_label, dept_fill):
    """Returns {dept: divider_row} so the Summary can hyperlink to it."""
    setup_data_tab_header(ws, header_label, col_a_width=33.33)
    r = 2
    first = True
    divider_rows = {}
    for dept, items in dept_blocks:
        rows_for_site = []
        for desc, agg, sites in items:
            for s_name, s_data in sites:
                if s_name == site_filter:
                    rows_for_site.append((desc, s_data))
                    break
        if not rows_for_site: continue
        rows_for_site.sort(key=lambda x: -(x[1].get("Annual ROR") or 0.0))

        if not first:
            write_spacer_row(ws, r); r += 1
        first = False

        divider_rows[dept] = r
        write_dept_marker_row(ws, r, dept, dept_fill, "000000"); r += 1
        item_rows = []
        for desc, sdata in rows_for_site:
            write_data_row(ws, r, fill_color=None, site=site_filter, category=desc, data=sdata, bold=True)
            item_rows.append(r); r += 1
        write_dept_marker_row(ws, r, f"{dept} Total", dept_fill, "000000")
        write_dept_total_formulas(ws, r, item_rows)
        r += 1

    autofit_columns(ws, skip=("A",))
    return divider_rows


# ---------------------------------------------------------------------------
# Summary tab
# ---------------------------------------------------------------------------

def _combined_actual_ror(dept_section, site_or_none):
    """Build an Excel formula that computes Actual ROR for a (dept, site)
    cell on the Summary tab by reading the dept's section on Combined."""
    s, e = dept_section["data_start"], dept_section["data_end"]
    total_row = dept_section["total_row"]
    if site_or_none is None:
        return f"=IFERROR('12m ROR Combined'!G{total_row},\"\")"
    return (
        "=IFERROR("
        f"SUMIFS('12m ROR Combined'!F{s}:F{e},'12m ROR Combined'!B{s}:B{e},\"{site_or_none}\")/"
        f"SUMIFS('12m ROR Combined'!N{s}:N{e},'12m ROR Combined'!B{s}:B{e},\"{site_or_none}\")"
        ",\"\")"
    )


def _combined_actual_util(dept_section, site_or_none):
    """Weighted Utilization formula. Weights H by N (Total Avg Replacement)."""
    s, e = dept_section["data_start"], dept_section["data_end"]
    if site_or_none is None:
        # All sites combined — use item-aggregate rows (col B blank, col C filled).
        return (
            "=IFERROR("
            f"SUMPRODUCT(('12m ROR Combined'!B{s}:B{e}=\"\")*"
            f"('12m ROR Combined'!C{s}:C{e}<>\"\")*"
            f"'12m ROR Combined'!H{s}:H{e}*'12m ROR Combined'!N{s}:N{e})/"
            f"SUMIFS('12m ROR Combined'!N{s}:N{e},"
            f"'12m ROR Combined'!B{s}:B{e},\"\","
            f"'12m ROR Combined'!C{s}:C{e},\"<>\")"
            ",\"\")"
        )
    return (
        "=IFERROR("
        f"SUMPRODUCT(('12m ROR Combined'!B{s}:B{e}=\"{site_or_none}\")*"
        f"'12m ROR Combined'!H{s}:H{e}*'12m ROR Combined'!N{s}:N{e})/"
        f"SUMIFS('12m ROR Combined'!N{s}:N{e},'12m ROR Combined'!B{s}:B{e},\"{site_or_none}\")"
        ",\"\")"
    )


def build_summary_tab(ws, dept_blocks, combined_sections, site_tab_dividers, active_sites=None):
    """Build the Summary tab.

    Layout:
      - Cols A-I: main Summary table (dept rows + 4 site rows per dept)
      - Cols B and F are GAP columns (no fill, no border)
      - Each dept block (dept row + 4 site rows) is bordered in thin black
      - After main table: 2-row gap, then the user-editable Target table
        at cols A-C (Category / Target ROR / Target Util), purple cells

    The main table pulls Target ROR/Util via direct references to the target
    table below. It pulls Actual ROR/Util by referencing the Combined tab.
    Variance columns use =(actual-target)/target and get a data-bar
    conditional format (red negative / green positive, midpoint axis).

    Hyperlinks: clicking a category name jumps to that dept on Combined.
    Site rows are not hyperlinked.

    `site_tab_dividers` = {"Delaware": {dept: divider_row}, ...} — kept for
    backward compat (no longer used now that site hyperlinks are removed).
    """
    # ---- Layout ----
    # Row 1: header band  (merged 'C1:E1' / 'G1:I1')
    # Row 2: column headers
    # Rows 3..(2 + 5*N): main data
    # Then 2 blank rows.
    # Rows (5N+5)..(5N+5+N): target table at cols C-E
    # Rows (5N+5)..(5N+10):  toggle card at cols A-B (alongside target table)
    band_row = 1
    cols_header_row = 2
    main_data_start = 3

    # active_sites controls the toggle card AND which site sub-rows appear on
    # Summary. The Summary doesn't have a Corporate row per dept (Corporate
    # only shows on Combined), so the per-dept site list excludes Corporate.
    if active_sites is None:
        active_sites = list(TOGGLE_BAR_SITES)
    summary_sites = [s for s in active_sites
                     if s in ALL_SITES]  # ALL_SITES = DE/NV/TN/NJ

    num_depts = len(dept_blocks)
    rows_per_dept = 1 + len(summary_sites)   # dept row + 1 per site row
    main_data_end = main_data_start + rows_per_dept * num_depts - 1
    target_header_row = main_data_end + 3
    target_data_start = target_header_row + 1
    target_row_for_dept = {d: target_data_start + i for i, (d, _) in enumerate(dept_blocks)}

    # Build the toggle card now so the rest of the build can reference its
    # cells in formulas + CF. The toggle card uses active_sites (5 toggles
    # normally, 4 if TN dropped).
    toggles = add_site_toggle_bar(ws, anchor_row=target_header_row, sites=active_sites)
    toggle_refs = toggle_addrs_absolute(toggles)

    # ---- Header band ----
    ws.merge_cells(start_row=band_row, start_column=3, end_row=band_row, end_column=5)
    ws.cell(row=band_row, column=3, value="12 Month ROR").font = FONT_BOLD
    ws.cell(row=band_row, column=3).alignment = Alignment(horizontal="center")
    ws.merge_cells(start_row=band_row, start_column=7, end_row=band_row, end_column=9)
    ws.cell(row=band_row, column=7, value="12 Month Utilization").font = FONT_BOLD
    ws.cell(row=band_row, column=7).alignment = Alignment(horizontal="center")

    # Column headers row
    cols_headers = ["Category", "", "Actual ROR", "ROR Target", "Actual vs Target",
                    "", "Actual Utilization", "Target", "Actual vs Target"]
    for i, h in enumerate(cols_headers, start=1):
        c = ws.cell(row=cols_header_row, column=i, value=h)
        c.font = FONT_BOLD; c.alignment = Alignment(horizontal="center")

    # Freeze panes so the header band + col headers stay visible while scrolling
    ws.freeze_panes = ws.cell(row=cols_header_row + 1, column=1).coordinate

    # Print settings — landscape, fit 1 wide × 1000 tall, top 2 rows repeat
    # on every printed page, header + footer to match the other tabs.
    ws.print_title_rows = f"1:{cols_header_row}"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 1000
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.top    = 1.0
    ws.page_margins.bottom = 1.0
    ws.page_margins.left   = 0.75
    ws.page_margins.right  = 0.75
    ws.oddHeader.center.text = "MLL Summary 12month Rolling ROR\n&F"
    ws.oddHeader.center.size = 11
    ws.oddFooter.left.text   = "&P / &N"
    ws.oddFooter.right.text  = "&F\n&D — &T"

    # ---- Main Summary table ----
    r = main_data_start
    summary_dept_block_start = r
    for dept, _ in dept_blocks:
        sec = combined_sections.get(dept)
        tr = target_row_for_dept[dept]

        # Dept row (yellow, bold). Skip cols B(2) and F(6) — gap columns,
        # no fill per Dave's preferred Summary layout.
        for col in range(1, 10):
            if col in (2, 6): continue
            c = ws.cell(row=r, column=col)
            c.fill = F(FILL_SUM_DEPT); c.font = FONT_BOLD
            c.alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=1).value = dept
        # Hyperlink: clicking the dept name jumps to its Combined section.
        # NOTE: don't apply the "Hyperlink" named style — it overwrites the
        # row's fill. Set hyperlink + a hyperlink-looking font manually.
        if sec:
            ws.cell(row=r, column=1).hyperlink = f"#'12m ROR Combined'!A{sec['divider_row']}"
            ws.cell(row=r, column=1).font = Font(name="Aptos Narrow", size=11, bold=True,
                                                  color="0000FF", underline="single")
        # Actual ROR / Util — formulas referencing Combined
        if sec:
            ws.cell(row=r, column=3).value = _combined_actual_ror(sec, None)
            ws.cell(row=r, column=7).value = _combined_actual_util(sec, None)
        # Target ROR / Util — reference input table
        ws.cell(row=r, column=4).value = f"=$D${tr}"
        ws.cell(row=r, column=8).value = f"=$E${tr}"
        # Variances
        ws.cell(row=r, column=5).value = f"=IFERROR((C{r}-D{r})/D{r},\"\")"
        ws.cell(row=r, column=9).value = f"=IFERROR((G{r}-H{r})/H{r},\"\")"
        # Number formats
        ws.cell(row=r, column=3).number_format = FMT_PCT
        ws.cell(row=r, column=4).number_format = FMT_TARGET
        ws.cell(row=r, column=5).number_format = FMT_VARIANCE
        ws.cell(row=r, column=7).number_format = FMT_PCT
        ws.cell(row=r, column=8).number_format = FMT_TARGET
        ws.cell(row=r, column=9).number_format = FMT_VARIANCE
        r += 1

        # Site sub-rows for this dept — colored by site to match Combined.
        # Cols B(2) and F(6) stay un-filled (Summary gap columns).
        for site in summary_sites:
            site_fill = SITE_FILL_COMBINED.get(site, FILL_SUM_SITE)
            for col in range(1, 10):
                if col in (2, 6): continue
                c = ws.cell(row=r, column=col)
                c.fill = F(site_fill); c.font = FONT_DEFAULT
                c.alignment = Alignment(horizontal="center")
            # Indent site name in col A so it sits visibly under its dept
            ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", indent=4)
            ws.cell(row=r, column=1).value = site
            # Site rows are NOT hyperlinked (per Dave's preference) — only the
            # dept header above is linked to the Combined section.

            # Formulas
            if sec:
                ws.cell(row=r, column=3).value = _combined_actual_ror(sec, site)
                ws.cell(row=r, column=7).value = _combined_actual_util(sec, site)
            ws.cell(row=r, column=4).value = f"=$D${tr}"
            ws.cell(row=r, column=8).value = f"=$E${tr}"
            ws.cell(row=r, column=5).value = f"=IFERROR((C{r}-D{r})/D{r},\"\")"
            ws.cell(row=r, column=9).value = f"=IFERROR((G{r}-H{r})/H{r},\"\")"
            ws.cell(row=r, column=3).number_format = FMT_PCT
            ws.cell(row=r, column=4).number_format = FMT_TARGET
            ws.cell(row=r, column=5).number_format = FMT_VARIANCE
            ws.cell(row=r, column=7).number_format = FMT_PCT
            ws.cell(row=r, column=8).number_format = FMT_TARGET
            ws.cell(row=r, column=9).number_format = FMT_VARIANCE
            r += 1
    summary_dept_block_end = r - 1

    # (Total row removed per Dave's preference — overall rollup not shown.)

    # ---- Conditional formatting on variance columns E and I ----
    # Data bars with axis at midpoint: positive variance fills green to the
    # right, negative variance fills red to the left. Value remains visible.
    def make_variance_databar():
        return Rule(
            type="dataBar",
            dataBar=DataBar(
                cfvo=[
                    FormatObject(type="num", val=-1),
                    FormatObject(type="num", val=1),
                ],
                color="FF63BE7B",                # green for positive
                showValue=True,
                minLength=0,
                maxLength=100,
            ),
        )
    # Apply negative red fill via raw attrs (openpyxl's DataBar doesn't
    # expose negativeFillColor as a kwarg in older versions).
    def add_databar_with_negatives(ws, rng):
        rule = make_variance_databar()
        # Attempt to set negative color + midpoint axis if supported
        try:
            rule.dataBar.negativeFillColor = "FFF8696B"
            rule.dataBar.negativeBorderColor = "FFF8696B"
            rule.dataBar.axisPosition = "middle"
            rule.dataBar.axisColor = "FF000000"
        except Exception:
            pass
        ws.conditional_formatting.add(rng, rule)

    rng_e = f"E{summary_dept_block_start}:E{summary_dept_block_end}"
    rng_i = f"I{summary_dept_block_start}:I{summary_dept_block_end}"
    add_databar_with_negatives(ws, rng_e)
    add_databar_with_negatives(ws, rng_i)

    # ---- Site toggle visual-hide CF ----
    if summary_dept_block_end >= summary_dept_block_start:
        _apply_site_toggle_cf(ws, first_data_row=summary_dept_block_start,
                              last_data_row=summary_dept_block_end,
                              site_col_letter="A", toggle_refs=toggle_refs)

    # ---- Borders on main table ----
    # Medium black outline around each dept block (no internal cell borders,
    # no thin grid). The outline spans across the gap cols B and F so the
    # block reads as a single bordered region.
    medium = Side(border_style="medium", color="000000")

    def outline_region(top_row, bottom_row, left_col, right_col):
        """Draw a medium rectangle border around the rectangular region."""
        for r_ in range(top_row, bottom_row + 1):
            for col in range(left_col, right_col + 1):
                c = ws.cell(row=r_, column=col)
                cur = c.border
                c.border = Border(
                    top=medium    if r_ == top_row    else cur.top,
                    bottom=medium if r_ == bottom_row else cur.bottom,
                    left=medium   if col == left_col  else cur.left,
                    right=medium  if col == right_col else cur.right,
                )

    # Header bands: outline rows (band_row, cols_header_row) over cols 3-5
    # and 7-9 so each titled band reads as a single section.
    outline_region(band_row, cols_header_row, 3, 5)
    outline_region(band_row, cols_header_row, 7, 9)
    outline_region(cols_header_row, cols_header_row, 1, 1)  # "Category" header cell

    for i in range(num_depts):
        block_top = main_data_start + i * rows_per_dept
        block_bottom = block_top + rows_per_dept - 1
        outline_region(block_top, block_bottom, 1, 9)

    # ---- Build the Target table at cols C, D, E ----
    # (Toggle card at cols A-B was already built earlier and lives in rows
    # target_header_row..target_header_row+5, alongside the first 6 target rows.)
    target_headers = ["Category", "Target ROR", "Target Util"]
    for offset, h in enumerate(target_headers):
        col_idx = 3 + offset   # C, D, E
        c = ws.cell(row=target_header_row, column=col_idx, value=h)
        c.fill = F(HEADER_FILL_COLOR)
        c.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[target_header_row].height = 22

    target_data_end = target_data_start + len(dept_blocks) - 1
    for i, (dept, _) in enumerate(dept_blocks):
        rr = target_data_start + i
        # Col C — category name (left-aligned, white bold)
        c_name = ws.cell(row=rr, column=3, value=dept)
        c_name.fill = F(FILL_INPUT)
        c_name.font = Font(name="Aptos Narrow", size=11, bold=True, color=INPUT_FONT_COLOR)
        c_name.alignment = Alignment(horizontal="left")
        # Col D — Target ROR (editable, center, %)
        c_ror = ws.cell(row=rr, column=4,
                        value=DEFAULT_ROR_TARGETS.get(dept, DEFAULT_UTIL_TARGET))
        c_ror.fill = F(FILL_INPUT)
        c_ror.font = Font(name="Aptos Narrow", size=11, bold=True, color=INPUT_FONT_COLOR)
        c_ror.alignment = Alignment(horizontal="center")
        c_ror.number_format = FMT_TARGET
        # Col E — Target Util (editable, center, %)
        c_util = ws.cell(row=rr, column=5, value=DEFAULT_UTIL_TARGET)
        c_util.fill = F(FILL_INPUT)
        c_util.font = Font(name="Aptos Narrow", size=11, bold=True, color=INPUT_FONT_COLOR)
        c_util.alignment = Alignment(horizontal="center")
        c_util.number_format = FMT_TARGET

    # Medium outline around the whole target table (header + data rows)
    outline_region(target_header_row, target_data_end, 3, 5)

    # ---- Column widths ----
    # B is the toggle column (narrow) AND the main-table gap (narrow) — works
    # for both. C is shared between main "Actual ROR" and target table
    # "Category" — needs to fit "Conventional Fixtures" (21 chars).
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 6
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 2.5
    ws.column_dimensions["G"].width = 21.9
    ws.column_dimensions["H"].width = 16.4
    ws.column_dimensions["I"].width = 20.9


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def load_dept_data_from_csv_dir(csv_dir):
    """Load all CSVs in a directory into the {dept: [(desc, agg, sites), ...]}
    structure expected by the build pipeline."""
    dept_data = {}
    for fname in sorted(os.listdir(csv_dir)):
        if not fname.lower().endswith(".csv"): continue
        base = os.path.splitext(fname)[0]
        if base not in CSV_FILENAME_TO_DEPT:
            print(f"WARN: CSV '{fname}' has no department mapping — skipping",
                  file=sys.stderr)
            continue
        dept = CSV_FILENAME_TO_DEPT[base]
        items = load_csv(os.path.join(csv_dir, fname))
        if dept == "Cable":
            items = sort_cable(items)
        elif dept == "Truss":
            items = sort_truss(items)
        dept_data[dept] = items
    return dept_data


def load_dept_data_from_json(json_path):
    """Load the ROR Report artifact's JSON bridge format into the standard
    {dept: [(desc, agg, [(site, data), ...]), ...]} structure.

    Expected JSON shape:
      {
        "period_label":  "...",
        "year_label":    "...",
        "quarter_label": "...",
        "depts": {
            "<dept_name>": [
                [
                    "<item_description>",
                    {<item-aggregate data: Owned, Avg Owned, ...>},
                    [
                        ["<site_name>", {<site data>}],
                        ...
                    ]
                ],
                ...
            ],
            ...
        }
      }

    Returns (dept_data, period_label, year_label, quarter_label). The latter
    three are None unless the JSON includes them — callers can fall back to
    --period-label / --year-label / --quarter-label CLI args.
    """
    with open(json_path) as fh:
        bundle = json.load(fh)

    period_label  = bundle.get("period_label")
    year_label    = bundle.get("year_label")
    quarter_label = bundle.get("quarter_label")
    if year_label is not None:
        year_label = str(year_label)

    dept_data = {}
    for dept, items in (bundle.get("depts") or {}).items():
        out = []
        for entry in items:
            desc = entry[0]
            agg  = entry[1]
            site_list = entry[2]
            sites = [(s[0], s[1]) for s in site_list]
            out.append((desc, agg, sites))
        if dept == "Cable":
            out = sort_cable(out)
        elif dept == "Truss":
            out = sort_truss(out)
        dept_data[dept] = out
    return dept_data, period_label, year_label, quarter_label


def main():
    ap = argparse.ArgumentParser()
    src = ap.add_mutually_exclusive_group(required=True)
    src.add_argument("--csv-dir",
                     help="Folder containing per-category CSVs (RA portal export).")
    src.add_argument("--json-input",
                     help="Single bridge-JSON file produced by the ROR Report "
                          "artifact (contains all depts + items + sites).")
    ap.add_argument("--period-label",
                    help='e.g. "Jun 2025 - May 2026". Overrides any value in '
                         'the JSON. Required when using --csv-dir.')
    ap.add_argument("--year-label",
                    help='e.g. "2026". Overrides JSON. Required when '
                         'using --csv-dir.')
    ap.add_argument("--quarter-label",
                    help='e.g. "Q2 2026". Overrides JSON. Required when '
                         'using --csv-dir.')
    ap.add_argument("--targets-json", default=None,
                    help="Optional override of per-dept ROR/Util targets.")
    ap.add_argument("--include-tn", action="store_true", default=False,
                    help="Include Tennessee in the report. OFF by default —"
                         " the skill should set this only when Dave"
                         " affirmatively requests TN inclusion.")
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    targets = {}
    if args.targets_json and os.path.exists(args.targets_json):
        with open(args.targets_json) as fh:
            targets = json.load(fh)

    # Source: CSV directory or JSON bundle
    json_period = json_year = json_quarter = None
    if args.json_input:
        dept_data, json_period, json_year, json_quarter = \
            load_dept_data_from_json(args.json_input)
    else:
        dept_data = load_dept_data_from_csv_dir(args.csv_dir)

    # Period / year / quarter labels: CLI args win, else JSON, else error.
    period_label  = args.period_label  or json_period
    year_label    = args.year_label    or json_year
    quarter_label = args.quarter_label or json_quarter
    missing = [name for name, val in
               (("--period-label", period_label),
                ("--year-label", year_label),
                ("--quarter-label", quarter_label)) if not val]
    if missing:
        ap.error(f"Missing required label(s): {', '.join(missing)} "
                 "(supply via CLI or via the JSON bundle's "
                 "'period_label' / 'year_label' / 'quarter_label' fields)")

    # Expose resolved labels back to the rest of the function under
    # the same names the build code already uses.
    class _Args: pass
    args.period_label = period_label
    args.year_label   = year_label
    args.quarter_label = quarter_label

    # Alphabetical EXCEPT this fixed tail of low-priority categories — they
    # always go to the bottom in this exact order (Dave's preference).
    LOW_PRIORITY_TAIL = [
        "Conventional Fixtures",
        "GripGear",
        "Networking",
        "Obsolete",
        "Specialty",
        "Lens Tubes",
        "Cable",
    ]
    head = sorted(
        (d for d in dept_data.keys() if d not in LOW_PRIORITY_TAIL),
        key=str.lower,
    )
    tail = [d for d in LOW_PRIORITY_TAIL if d in dept_data]
    ordered_depts = head + tail
    dept_blocks = [(d, dept_data[d]) for d in ordered_depts]

    wb = Workbook()
    # Reserve the Summary as the first tab but populate it LAST,
    # after Combined and per-site tabs report their dept row ranges.
    ws_sum = wb.active
    ws_sum.title = "12m ROR Summary"

    # Determine which sites are active. TN is OFF by default — only ON if
    # Dave explicitly asked for it via --include-tn at runtime.
    active_sites = compute_active_sites(include_tn=args.include_tn)
    print(f"Active sites for this run: {active_sites} "
          f"(include_tn={args.include_tn})", file=sys.stderr)

    summary_toggle_refs = compute_summary_toggle_refs(
        len(dept_blocks), sites=active_sites)

    ws_comb = wb.create_sheet("12m ROR Combined")
    combined_sections = build_combined_tab(
        ws_comb, dept_blocks, summary_toggle_refs, active_sites=active_sites)

    site_tab_dividers = {}
    for site_name, tab_name, scope_text, dept_fill in SITE_TABS:
        ws = wb.create_sheet(tab_name)
        header = f"MLL {scope_text} 12month Rolling ROR"
        site_tab_dividers[site_name] = build_site_tab(ws, dept_blocks, site_name, header, dept_fill)

    build_summary_tab(ws_sum, dept_blocks, combined_sections, site_tab_dividers,
                      active_sites=active_sites)

    wb.save(args.output)

    # Post-process: openpyxl writes basic data bars but doesn't serialize
    # extended attributes (negativeFillColor, axisPosition). Patch the
    # Summary sheet's XML so Excel renders red bars for negative variance
    # and places the axis at midpoint.
    _patch_databar_negatives(args.output, summary_sheet_name="12m ROR Summary")

    print(f"Saved: {args.output}")


def _patch_databar_negatives(xlsx_path, summary_sheet_name):
    """Patch the saved XLSX so the Summary's data bars get negativeFillColor
    + midpoint axis via the Excel 2010+ extension list (x14 namespace).

    This injects, for each existing <dataBar> element in the target sheet:
      - <extLst><ext><x14:id>{guid}</x14:id></ext></extLst> inside the rule
      - A matching <x14:conditionalFormattings> block on the sheet that
        defines the extended data bar with negativeFillColor and axis.
    """
    import zipfile, shutil, uuid, os, re, tempfile
    from xml.etree import ElementTree as ET

    NS = {
        "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "x14":  "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
        "xm":   "http://schemas.microsoft.com/office/excel/2006/main",
        "mc":   "http://schemas.openxmlformats.org/markup-compatibility/2006",
        "x14ac":"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac",
    }
    for prefix, uri in NS.items():
        ET.register_namespace("" if prefix == "main" else prefix, uri)

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        names = zin.namelist()

    # Find which sheet file the Summary tab corresponds to via workbook.xml + rels
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = zin.read("xl/workbook.xml").decode("utf-8")
        wb_rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")

    # Map sheet name → r:id (use [^>] not [^/] — URL attrs contain /)
    m = re.findall(r'<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wb_xml)
    sheet_to_rid = dict(m)
    rid = sheet_to_rid.get(summary_sheet_name)
    if not rid:
        return
    rel_match = re.search(rf'Id="{rid}"[^>]*?Target="([^"]+)"', wb_rels)
    if not rel_match:
        rel_match = re.search(rf'Target="([^"]+)"[^>]*?Id="{rid}"', wb_rels)
        if not rel_match:
            return
    target = rel_match.group(1)
    # Resolve target — strip "/xl/" prefix or leading slash
    if target.startswith("/"):
        sheet_path = target.lstrip("/")
    elif target.startswith("xl/") or target.startswith("worksheets/"):
        sheet_path = "xl/" + target.split("xl/", 1)[-1] if "xl/" in target else "xl/" + target
    else:
        sheet_path = "xl/" + target

    # Read the sheet XML
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        sheet_xml = zin.read(sheet_path).decode("utf-8")

    # For each <dataBar> in the sheet, mint a guid, inject extLst inside its
    # parent <cfRule type="dataBar">, and assemble an x14:cfRule with extended attrs.
    databar_count = sheet_xml.count("<dataBar")
    if databar_count == 0:
        return

    guids = ["{" + str(uuid.uuid4()).upper() + "}" for _ in range(databar_count)]

    # Capture each <cfRule type="dataBar">...</cfRule> with its sqref (from parent)
    cf_pattern = re.compile(
        r'(<conditionalFormatting\s+sqref="([^"]+)"\s*>)(.*?)(</conditionalFormatting>)',
        re.DOTALL,
    )

    x14_cf_blocks = []
    guid_iter = iter(guids)

    def replace_cf(m_):
        open_tag, sqref, inner, close_tag = m_.group(1), m_.group(2), m_.group(3), m_.group(4)
        if "<dataBar" not in inner:
            return m_.group(0)
        guid = next(guid_iter)
        # Insert <extLst> just before </cfRule>
        inner_new = re.sub(
            r'(</cfRule>)',
            (
                '<extLst>'
                '<ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" '
                'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
                f'<x14:id>{guid}</x14:id>'
                '</ext>'
                '</extLst>\\1'
            ),
            inner, count=1,
        )
        # Mirror xlsxwriter's known-good x14:dataBar shape exactly: no
        # <x14:fillColor> element (only borderColor), negativeBarBorder...
        # SameAsPositive="0", and negativeBorderColor specified.
        x14_cf_blocks.append(
            f'<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            f'<x14:cfRule type="dataBar" id="{guid}">'
            f'<x14:dataBar minLength="0" maxLength="100" border="1" '
            f'negativeBarBorderColorSameAsPositive="0" axisPosition="middle">'
            f'<x14:cfvo type="num"><xm:f>-1</xm:f></x14:cfvo>'
            f'<x14:cfvo type="num"><xm:f>1</xm:f></x14:cfvo>'
            f'<x14:borderColor rgb="FF63BE7B"/>'
            f'<x14:negativeFillColor rgb="FFF8696B"/>'
            f'<x14:negativeBorderColor rgb="FFF8696B"/>'
            f'<x14:axisColor rgb="FF000000"/>'
            f'</x14:dataBar>'
            f'</x14:cfRule>'
            f'<xm:sqref>{sqref}</xm:sqref>'
            f'</x14:conditionalFormatting>'
        )
        return open_tag + inner_new + close_tag

    new_sheet_xml = cf_pattern.sub(replace_cf, sheet_xml)
    if not x14_cf_blocks:
        return

    # Add x14:conditionalFormattings inside <extLst> at sheet level (before </worksheet>)
    x14_ext_block = (
        '<extLst>'
        '<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" '
        'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        '<x14:conditionalFormattings>'
        + "".join(x14_cf_blocks) +
        '</x14:conditionalFormattings>'
        '</ext>'
        '</extLst>'
    )
    if "</worksheet>" in new_sheet_xml:
        new_sheet_xml = new_sheet_xml.replace("</worksheet>", x14_ext_block + "</worksheet>")

    # Ensure the worksheet ROOT declares x14 + xm + mc namespaces and marks
    # x14ac as Ignorable. Check the root <worksheet ...> element only,
    # not the whole document.
    root_match = re.search(r'<worksheet\b[^>]*>', new_sheet_xml)
    if root_match:
        root_tag = root_match.group(0)
        attrs_to_add = []
        if 'xmlns:x14=' not in root_tag:
            attrs_to_add.append(
                ' xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
            )
        if 'xmlns:xm=' not in root_tag:
            attrs_to_add.append(
                ' xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
            )
        if 'xmlns:mc=' not in root_tag:
            attrs_to_add.append(
                ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
            )
        if 'xmlns:x14ac=' not in root_tag:
            attrs_to_add.append(
                ' xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"'
            )
        if 'mc:Ignorable=' not in root_tag:
            attrs_to_add.append(' mc:Ignorable="x14ac"')
        if attrs_to_add:
            new_root_tag = root_tag.rstrip(">") + "".join(attrs_to_add) + ">"
            new_sheet_xml = new_sheet_xml.replace(root_tag, new_root_tag, 1)

    # Write back to the zip
    tmp_path = xlsx_path + ".tmp"
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_path:
                data = new_sheet_xml.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp_path, xlsx_path)


if __name__ == "__main__":
    main()
