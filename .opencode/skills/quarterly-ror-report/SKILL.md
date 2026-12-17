---
name: quarterly-ror-report
description: >
  Build the MLL Quarterly ROR Report (trailing-12-month) workbook from EITHER
  a single bridge-JSON exported from the MLL ROR Report artifact, OR a folder
  of per-category CSVs exported from Rental Advantage's portal. Produces a
  5-tab .xlsx — Summary with site-toggle controls, editable per-category
  target table, and data bars for variance; Combined view with per-site
  sub-rows colored by site; and three per-site tabs (DE / NJ / NV). ALWAYS
  ASK Dave to (1) upload either the JSON or the per-category CSVs and (2)
  confirm the reporting period (or accept the values embedded in the JSON)
  before running. Handle a varying number of categories — not every category
  will be provided every quarter; only categories present in the input
  appear in the workbook. Use whenever Dave asks for the "quarterly ROR
  report", "MLL ROR report", "Q1/Q2/Q3/Q4 ROR", "12 month rolling ROR",
  "trailing 12-month ROR", or similar.
---

<!-- PORTED FOR LOCAL USE (OpenCode / Pi on Dave's Mac). Original: Claude plugin "quarterly-ror-report".
     The notes below override anything later in this file that assumes the Claude app. -->
> **Running locally — read first**
> - **Database tool:** "mysql_query" below means the Rental Advantage MCP tool. In OpenCode it is
>   `ra_mysql_query` (max 200 rows back). For any result you will feed to a script, use
>   **`ra_query_to_file`** instead — it saves every row as a JSON array and returns the path.
>   Never copy large results by hand into a file.
>   (If OpenCode is using Main Light's hosted connector instead — Plan A — the tool is
>   `ra_remote_mysql_query` and there is no file tool; for big reports ask Dave to switch to Plan B.)
> - **Scripts:** paths like `scripts/build_report.py` are inside this skill's folder:
>   `.opencode/skills/quarterly-ror-report/scripts/`. Run every Python command as **`.venv/bin/python`** from the
>   project folder (it has openpyxl + pytz); wherever this file says `python` or `python3`, use that.
> - **Folders:** any `/sessions/*/mnt/<Folder>/`, `/sessions/*/mnt/Desktop--Claude/<Folder>/` or
>   `outputs` path means **`~/Desktop/Claude/<Folder>/`** on this Mac (e.g. `~/Desktop/Claude/Current Reports/`,
>   `~/Desktop/Claude/Archive/`). Create the folder if it is missing. Uploaded files are in `~/Desktop/Claude/uploads/`.
> - **Recalc step:** use `.venv/bin/python tools/recalc.py <file.xlsx>` (needs LibreOffice; if it is not installed,
>   skip this step and say so — Excel recalculates formulas when the file is opened).
> - **present_files / computer:// links:** not available. Instead, tell Dave the full path and run
>   `open "<path>"` so the workbook opens in Excel.
> - Show RA order numbers (rental_contract_number / sale_invoice_number), never mli_orders.id.

# Quarterly ROR Report

Builds the MLL ROR Report .xlsx that Dave reviews each quarter. The report
consolidates per-category ROR / ROA / Utilization data exported from Rental
Advantage's portal (one CSV per equipment category) into a five-tab workbook
matching Dave's canonical Pretz formatting.

## Workflow — ALWAYS ask Dave first

### Step 1 — Confirm input

Use `AskUserQuestion` before doing any work. Dave can supply data in two
forms — ask which he's using:

> "How would you like to supply the data for this run?"
> Options:
>   • "A single JSON bundle (from the MLL ROR Report artifact)"
>   • "A folder of per-category CSVs (from RA's portal)"
>   • "Hold on — I'll upload it first"

#### Option A — JSON bundle (preferred when available)

The MLL ROR Report artifact emits a single JSON file that already contains
every dept, item, site row, and the period/year/quarter labels. Dave drops
it in the uploads folder and the build runs in one command. The JSON shape
is described under "JSON bridge format" below — the script handles whatever
subset of departments are present.

#### Option B — Per-category CSVs (legacy / RA portal direct)

If Dave hasn't generated a JSON bundle, accept per-category CSV files
exported directly from RA's portal. The script processes whichever
recognized filenames it finds — unknown filenames are skipped with a WARN.

The uploads land in the session's uploads folder, typically
`/Users/<user>/Library/Application Support/Claude/local-agent-mode-sessions/<sess>/<sub>/uploads`,
shown in bash as `/sessions/<session>/mnt/uploads/`.

Recognized CSV filenames (each maps to a workbook category):

| CSV filename       | Dept name in workbook    |
|--------------------|--------------------------|
| `Astera.csv`       | Astera                   |
| `Cable.csv`        | Cable                    |
| `Consoles.csv`     | Consoles                 |
| `Conventionals.csv`| Conventional Fixtures    |
| `Distro.csv`       | Distros                  |
| `Effects.csv`      | Smoke/Effects            |
| `FollowSpots.csv`  | FollowSpots              |
| `GripGear.csv`     | GripGear                 |
| `LED Lights.csv`   | LEDs                     |
| `LensTubes.csv`    | Lens Tubes               |
| `Lifts.csv`        | Lifts                    |
| `Motors.csv`       | Motors                   |
| `MovLights.csv`    | Moving Lights            |
| `Networking.csv`   | Networking               |
| `Obsolete.csv`     | Obsolete                 |
| `Specialty.csv`    | Specialty                |
| `TV-Film.csv`      | TV/Film                  |
| `Truss.csv`        | Truss                    |

Each CSV must have exactly this header row (RA's standard ROR export shape):

```
Site,Category,Owned,Avg Owned,Owned Revenue,Annual ROR,Annual ROA,
Utilization,Total Replacement Value,Total Owned Cost,Total Owned Replacement,
Replacement,Total Avg Replacement,Average Cost
```

If a CSV file Dave uploads doesn't match a known dept name, the script
prints a `WARN: CSV '...' has no department mapping — skipping`. That's
fine; only known categories make it into the workbook.

## JSON bridge format

The MLL ROR Report artifact can export a single JSON file containing
everything the build script needs. Shape:

```json
{
  "period_label":  "Jun 2025 - May 2026",
  "year_label":    "2026",
  "quarter_label": "Q2 2026",
  "depts": {
    "Astera": [
      [
        "Astera AX5 The Perfect Par",
        {
          "Owned": 0, "Avg Owned": 86, "Owned Revenue": 52336.06,
          "Annual ROR": 0.7593, "Annual ROA": 0.9415, "Utilization": 0.4653,
          "Total Replacement Value": 0, "Total Owned Cost": 0,
          "Total Owned Replacement": 0, "Replacement": 817.07,
          "Total Avg Replacement": 70268.02, "Average Cost": 665.20
        },
        [
          ["Delaware",   {"Owned": 0, "Avg Owned": 28, ...}],
          ["Nevada",     {"Owned": 0, "Avg Owned": 10, ...}],
          ["New Jersey", {"Owned": 0, "Avg Owned": 50, ...}],
          ["Tennessee",  {"Owned": 0, "Avg Owned":  8, ...}]
        ]
      ],
      ...
    ],
    "Cable": [...],
    ...
  }
}
```

Each item-aggregate row has the same 12 numeric fields the CSV provides
(Owned, Avg Owned, Owned Revenue, Annual ROR, Annual ROA, Utilization,
Total Replacement Value, Total Owned Cost, Total Owned Replacement,
Replacement, Total Avg Replacement, Average Cost). The site sub-rows have
the same shape, one per site the item appears at.

The top-level `period_label` / `year_label` / `quarter_label` are optional —
if absent, the build script requires them via CLI args. Dept names must
match the canonical names shown in the CSV-to-dept table above.

### Step 2 — ALWAYS ask whether to include Tennessee

Tennessee closed 2025-07-01. Dave's standing rule: **always prompt before
running, default to NO if the user doesn't answer.** Use AskUserQuestion:

> "Include Tennessee in this report?"
> Options:
>   • "No — exclude TN (default, recommended)"
>   • "Yes — include TN"

If the user picks YES → add `--include-tn` to the build command.
If the user picks NO, doesn't answer, or skips the question → DO NOT add
the flag. The script defaults to excluding TN.

When TN is excluded: the toggle card has 4 toggles instead of 5, Summary
per-dept rows show 3 site rows instead of 4 (DE/NV/NJ — no TN row),
Combined drops any TN site sub-rows, and dept-total toggle formulas omit
the TN term entirely.

### Step 3 — Collect period labels

If Dave supplied a JSON bundle and it contains `period_label`,
`year_label`, and `quarter_label` fields, the script reads them
automatically — no prompting needed.

Otherwise (CSV input, or JSON bundle missing those fields) ask Dave:

- **Quarter label** (e.g. `Q1 2026`) — used in the output filename
- **Period label** (e.g. `Apr 2025 - Mar 2026`) — appears in tab titles
- **Year label** (e.g. `2026`) — appears at the start of tab titles

If Dave doesn't volunteer them, propose defaults based on today's date:

- Q1 (Apr–Mar) ending year X → `Q1 X` / `Apr (X-1) - Mar X` / `X`
- Q2 (Jul–Jun) → `Q2 X` / `Jul (X-1) - Jun X` / `X`
- Q3 (Oct–Sep) → `Q3 X` / `Oct (X-1) - Sep X` / `X`
- Q4 (Jan–Dec) → `Q4 X` / `Jan X - Dec X` / `X`

### Step 4 — Archive prior version

Per Dave's standing rule for ROR Reports:

- Save current/new file to
  `/Users/dpretz/Desktop/Claude/Current Reports/MLL ROR Report/`
- Archive any pre-existing file matching `MLL ROR Report - *.xlsx` to
  `/Users/dpretz/Desktop/Claude/Current Reports/MLL ROR Report/Archive/`
  BEFORE saving the new build.

### Step 5 — Run the build

For JSON input (period/year/quarter labels are picked up automatically
from the JSON itself; CLI flags override if Dave supplied different ones):

```bash
python <skill-path>/scripts/build_report.py \
  --json-input <uploads_dir>/<bridge>.json \
  --output "/Users/dpretz/Desktop/Claude/Current Reports/MLL ROR Report/MLL ROR Report - <quarter>.xlsx"
```

For CSV input (labels are required as CLI args):

```bash
python <skill-path>/scripts/build_report.py \
  --csv-dir <uploads_dir> \
  --period-label "<period>" \
  --year-label "<year>" \
  --quarter-label "<quarter>" \
  --output "/Users/dpretz/Desktop/Claude/Current Reports/MLL ROR Report/MLL ROR Report - <quarter>.xlsx"
```

`--csv-dir` and `--json-input` are mutually exclusive — pick one.

The output filename pattern is `MLL ROR Report - <quarter>.xlsx`,
e.g. `MLL ROR Report - Q2 2026.xlsx`.

### Step 6 — Present the result

Use `present_files` with a concise summary: the period, the number of
departments included, and a note that the Summary tab has live toggles +
editable targets at the bottom.

## Workbook structure (what the script produces)

Five tabs in this order:

1. **12m ROR Summary** — dept × site rollup
   - Toggle card top-left (rows 1-6, cols A-B): vertical YES/NO dropdowns
     per site (Delaware / Nevada / Tennessee / New Jersey / Corporate).
     Defaults to YES.
   - Header band (row 8) + column headers (row 9). Data from row 10.
   - One dept row + 4 site sub-rows per included category (alphabetical
     except `Conventional Fixtures, GripGear, Networking, Obsolete,
     Specialty, Lens Tubes, Cable` always pinned to the bottom in that
     order).
   - Actual ROR / Util cells pull from the Combined tab via SUMIFS/
     SUMPRODUCT formulas. Target ROR / Util cells pull from the editable
     target table at the bottom of the sheet.
   - Variance columns E and I get data bars (red negative / green
     positive, axis at midpoint) — written via openpyxl + post-processed
     XML so Excel renders the negative-red correctly.
   - Editable target table at cols C-E below the main table (purple
     fill, white bold). Dept names + Target ROR + Target Util.

2. **12m ROR Combined** — full detail
   - Same toggle card at top-left.
   - Data tab header (row 8): dark red `#963634`, white bold, repeats on
     print via `print_title_rows`.
   - Per dept: dark green divider row → yellow item rows → site sub-rows
     colored by site → dark green dept-Total row.
   - Dept-Total formulas use `IF($B$row="YES", SUMIFS(...), 0) + ...` so
     toggling a site to NO excludes its revenue/replacement contribution.

3. **12m DE** — Delaware items only, sorted by Annual ROR descending.
4. **12m NJ** — New Jersey items only.
5. **12m NV** — Nevada items only.

Site palette (used on Combined site sub-rows AND on the matching per-site
tab's dept dividers):

- Delaware: `#D8FEB0` (pastel green)
- Nevada: `#E5DDED` (pastel lavender)
- New Jersey: `#DCE6F4` (pastel blue)
- Tennessee: `#FCE4D0` (pastel peach)
- Corporate: `#D9D9D9` (light gray) — Combined only; no Corporate tab

Print settings (Combined + each per-site tab): landscape, fit-to-height
100, margins 1.0 / 1.0 / 0.75 / 0.75, page header
`MLL [Scope] 12month Rolling ROR / &F`, footer `&P/&N` left and
`&F / &D — &T` right.

Cable sort: by description length ascending (natural tiebreaker — so 5'
sorts before 10').
Truss sort: three groups — Silver first, then Black, then Other; each
group sorted by length, natural tiebreaker within ties.

## Default ROR targets (built in)

Hardcoded from RA portal config. Dave can override any of these in the
target table at the bottom of the Summary; the main table cells reference
those target cells, so edits cascade.

| Category               | ROR target |
|------------------------|-----------:|
| Astera                 | 70%        |
| Cable                  | 52%        |
| Consoles               | 50%        |
| Conventional Fixtures  | 38%        |
| Distros                | 40%        |
| FollowSpots            | 40%        |
| GripGear               | 40%        |
| LEDs                   | 60%        |
| Lens Tubes             | 38%        |
| Lifts                  | 47%        |
| Motors                 | 47%        |
| Moving Lights          | 40%        |
| Networking             | 40%        |
| Obsolete               | 25%        |
| Smoke/Effects          | 45%        |
| Specialty              | 38%        |
| Truss                  | 47%        |
| TV/Film                | 42%        |

Utilization target defaults to 40% across the board.

## Validation after build

Sanity-check the output before delivering:

- `12m ROR Combined` has one dept block per included category — each block
  is a divider + item rows + site sub-rows + dept-Total. Confirm the
  dept-Total row's F cell has an IF/SUMIFS formula referencing the toggle
  cells `$B$2..$B$6`.
- `12m ROR Summary` data starts at row 10 (after the toggle card +
  spacer + band + col headers). The target table sits below the main
  table, starting around row `10 + 5 * N + 3` where N = dept count.
- Variance columns E and I on the Summary should have a `<x14:dataBar>`
  element in the underlying XML with `negativeFillColor="FFF8696B"` and
  `axisPosition="middle"` — that's what gives the red-negative / green-
  positive split with midpoint axis.

If any of those structural checks fail, do NOT deliver — debug first.

## Tennessee inclusion (standing rule)

TN closed 2025-07-01. **The skill ALWAYS asks Dave whether to include TN
before running**, and defaults to EXCLUDED if he doesn't answer (see
Step 2 above).

Mechanically: `compute_active_sites(include_tn=...)` takes a boolean.
`build_report.py` exposes `--include-tn` as a CLI flag (default False —
TN dropped from toggle card, Summary site rows, Combined sub-rows, and
dept-total formulas). The skill sets this flag only when Dave
affirmatively requests TN inclusion.

## Notes for future iteration

- True row hiding (vs the white-on-white "invisible" trick) would require
  VBA, which I can't generate from a Python build. Today's behavior is
  "appears hidden + dept totals exclude". Document this if Dave asks.
- The per-site tabs (DE / NJ / NV) do NOT have toggle cards. They're
  fixed-site views.
