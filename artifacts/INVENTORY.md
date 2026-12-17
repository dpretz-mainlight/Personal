# Artifact inventory

Backup of 35 claude.ai artifacts owned by the user (shared artifacts such as "Outreach Compass" skipped). Snapshot taken 2026-12-17. Each folder has `meta.json` (title, slug, url, version, updated_at, kind). Web pages are saved byte-for-byte as `index.html`.

Types: **static** = opens as a plain local HTML file; **live-RA** = queries Rental Advantage (`Rental Advantage DB` connector, tool `mysql_query`) at runtime via the claude.ai artifact runtime; **live-other** = also/instead uses artifact database, assets, user identity or other connectors; **doc/sheet** = Claude Docs / Sheets type.

| Title | Folder | Type | Last updated | What it needs to run locally |
|---|---|---|---|---|
| MLL Sales Hub — BETA | [`mll-sales-hub-beta/`](mll-sales-hub-beta/) | live-RA | 2026-11-25 | RA mysql_query bridge (8 embedded modules in srcdoc iframes share parent window.claude) + downloads; CDN Chart.js/xlsx — ~231 SELECTs over 39 mli_* tables |
| MLL Accounting Hub — BETA | [`mll-accounting-hub-beta/`](mll-accounting-hub-beta/) | live-RA (+ live-other) | 2026-12-09 | RA mysql_query bridge (7 embedded modules) + artifact db (`runs` collection) + assets + downloads; Reports tab fires a scheduled task via Claude Code Remote `fire_trigger` — ~176 SELECTs over 31 mli_* tables |
| MLL Operations Hub — BETA | [`mll-operations-hub-beta/`](mll-operations-hub-beta/) | live-RA | 2026-12-11 | RA mysql_query bridge (7 embedded modules in srcdoc iframes) + downloads — ~115 SELECTs over 37 mli_* tables |
| MLL Item Map | [`mll-item-map/`](mll-item-map/) | live-RA (+ live-other) | 2026-12-16 | RA mysql_query bridge + artifact db (`map/baseline` doc etc., realtime onSnapshot) + `user` capability (canEdit) + downloads — ~37 SELECTs over 20 mli_* tables |
| Overdue Rentals | [`overdue-rentals/`](overdue-rentals/) | live-RA | 2026-12-11 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~36 SELECTs over 16 mli_* tables |
| CapEX Report | [`capex-report/`](capex-report/) | live-RA (+ live-other) | 2026-12-09 | RA mysql_query bridge + artifact db (`settings/capex` budget doc) + downloads — ~14 SELECTs over 9 mli_* tables |
| Strike X 2027 PO Payment Schedule | [`strike-x-2027-po-payment-schedule/`](strike-x-2027-po-payment-schedule/) | doc/sheet | 2026-12-01 | Nothing - cell values/formulas reconstructed in `sheet-cells.json` + `batches-values.csv`; live original is a Claude Sheet |
| Certification Report | [`certification-report/`](certification-report/) | live-RA | 2026-11-25 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~15 SELECTs over 10 mli_* tables |
| External Sub-Rentals | [`external-sub-rentals/`](external-sub-rentals/) | live-RA | 2026-11-25 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~10 SELECTs over 12 mli_* tables |
| Manufacturing Report | [`manufacturing-report/`](manufacturing-report/) | live-RA | 2026-11-25 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~20 SELECTs over 10 mli_* tables |
| Overdue Sales Orders | [`overdue-sales-orders/`](overdue-sales-orders/) | live-RA | 2026-11-25 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~5 SELECTs over 10 mli_* tables |
| ROR Report | [`ror-report/`](ror-report/) | live-RA | 2026-11-25 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~92 SELECTs over 23 mli_* tables |
| Used Sales Report | [`used-sales-report/`](used-sales-report/) | live-RA | 2026-11-25 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~11 SELECTs over 13 mli_* tables |
| Open Repair Orders | [`open-repair-orders/`](open-repair-orders/) | live-RA | 2026-11-23 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~12 SELECTs over 9 mli_* tables |
| MLL UES Aging Report | [`mll-ues-aging-report/`](mll-ues-aging-report/) | live-RA | 2026-11-19 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~41 SELECTs over 16 mli_* tables |
| Stop Development -- Gear List Intake | [`stop-development-gear-list-intake/`](stop-development-gear-list-intake/) | live-RA | 2026-11-17 | RA mysql_query bridge for item lookups; CDN pdf.js + xlsx for parsing uploaded gear lists — ~11 SELECTs over 7 mli_* tables |
| AI Market Risk and 60-90 Day Recession Outlook - Prepared November 16, 2026 | [`ai-market-risk-and-60-90-day-recession-outlook-prepared-november-16-2026/`](ai-market-risk-and-60-90-day-recession-outlook-prepared-november-16-2026/) | doc/sheet | 2026-11-16 | Nothing - exported Markdown (`content.md`); live original is a Claude Doc |
| Customer Trends | [`customer-trends/`](customer-trends/) | live-RA | 2026-11-11 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~24 SELECTs over 9 mli_* tables |
| Customer YoY | [`customer-yoy/`](customer-yoy/) | live-RA | 2026-11-11 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~17 SELECTs over 8 mli_* tables |
| MLL Availability Outlook | [`mll-availability-outlook/`](mll-availability-outlook/) | live-RA | 2026-11-11 | RA mysql_query bridge + downloads; CDN xlsx — ~20 SELECTs over 17 mli_* tables |
| MLL Order Pull Status | [`mll-order-pull-status/`](mll-order-pull-status/) | live-RA | 2026-11-11 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~30 SELECTs over 16 mli_* tables |
| Rental Agents | [`rental-agents/`](rental-agents/) | live-RA | 2026-11-11 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~24 SELECTs over 10 mli_* tables |
| CapEx Receiving Calendar | [`capex-receiving-calendar/`](capex-receiving-calendar/) | live-RA | 2026-11-03 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~4 SELECTs over 8 mli_* tables |
| Internal Sub-Rentals | [`internal-sub-rentals/`](internal-sub-rentals/) | live-RA | 2026-10-15 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~8 SELECTs over 9 mli_* tables |
| PO Receiving Report | [`po-receiving-report/`](po-receiving-report/) | live-RA | 2026-10-15 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~15 SELECTs over 14 mli_* tables |
| Sub-Rental Problems: Ignore Barcode Swaps on Internal Loans | [`sub-rental-problems-ignore-barcode-swaps-on-internal-loans/`](sub-rental-problems-ignore-barcode-swaps-on-internal-loans/) | doc/sheet | 2026-10-15 | Nothing - exported Markdown (`content.md`); live original is a Claude Doc |
| RA Connector Outage #5 — Note for IT (2026-10-05) | [`ra-connector-outage-5-note-for-it-2026-10-05/`](ra-connector-outage-5-note-for-it-2026-10-05/) | doc/sheet | 2026-10-05 | Nothing - exported Markdown (`content.md`); live original is a Claude Doc |
| Report Runner | [`report-runner/`](report-runner/) | live-other (+ RA) | 2026-10-05 | Claude Code Remote connector (`fire_trigger`, `list_triggers`) to run report skills; RA mysql_query only for ROR category list — ~14 SELECTs over 2 mli_* tables |
| Connector Path Probe | [`connector-path-probe/`](connector-path-probe/) | live-RA | 2026-09-21 | Diagnostic page: RA mysql_query bridge (tests window.claude.use("mcp") incl. from an iframe); not useful locally — ~3 SELECTs over 0 mli_* tables |
| MLL Location Palette | [`mll-location-palette/`](mll-location-palette/) | static | 2026-09-16 | Nothing - opens as a plain HTML file (Google Fonts optional) |
| MLL Sub-Rental Dashboard | [`mll-sub-rental-dashboard/`](mll-sub-rental-dashboard/) | live-RA | 2026-09-16 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~4 SELECTs over 7 mli_* tables |
| RA Connector Probe | [`ra-connector-probe/`](ra-connector-probe/) | live-RA | 2026-09-15 | Diagnostic page: RA mysql_query bridge; not useful locally — ~20 SELECTs over 17 mli_* tables |
| Revenue YoY Report | [`revenue-yoy-report/`](revenue-yoy-report/) | live-RA | 2026-09-14 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~9 SELECTs over 4 mli_* tables |
| PO 730261 Reconciliation | [`po-730261-reconciliation/`](po-730261-reconciliation/) | static | 2026-09-09 | Nothing - data embedded inline (Google Fonts optional) |
| Main Light — Weekly New Items | [`main-light-weekly-new-items/`](main-light-weekly-new-items/) | live-RA | 2026-08-27 | RA mysql_query bridge (window.claude.use("mcp")) + downloads capability for XLSX export — ~6 SELECTs over 4 mli_* tables |

Counts: doc/sheet: 4, live-RA: 28, live-other: 1, static: 2

## How the live pages could run locally

Every live page talks to the outside world only through the claude.ai artifact runtime object `window.claude`. None of them use `fetch()` to an external API, `claude.complete`/`sendPrompt`, or embedded credentials. (The hubs' `fetch()` calls are same-origin asset loads, or a local `.fetch()` method on a snapshot task.) The one pattern to shim is:

```js
const mcp = await window.claude.use("mcp");          // capability namespace, or null outside claude.ai
const result = await mcp.callTool(
  "Rental Advantage DB",       // connector DISPLAY name (constant DB_SERVER / RA_SERVER in most pages)
  "mysql_query",               // tool name (DB_TOOL_NAME / RA_TOOL)
  { query: "SELECT ... FROM mli_orders ..." },   // raw MySQL (RA `mlidb` schema, tables mli_*)
  { cache: false }
);
```

**Result shape the pages accept** (see `extractRows()` in e.g. `open-repair-orders/index.html`). They accept any of the following: an array of row objects; `{payload}`; `{structuredContent}`; an MCP `{content:[{type:"text", text:"<JSON>"}]}` result; or a JSON string. The JSON may be an array or an object with `rows` / `result`. `result.isError === true` with `content[0].text` is treated as an error. Thrown errors with `e.code` in `needs_reauth`, `server_not_connected`, `not_granted`, etc. are treated as fatal. Pages also add a 30 s timeout and up to 3 retries, appending a `-- retry:<ts>` SQL comment.

**Other capabilities in use** (all through `window.claude.use(name)`):
- `"downloads"`: `dl.save({filename, data})` for XLSX/CSV exports. Most pages fall back to a normal browser download when this capability is null.
- `"db"`: Firestore-like API: `db.doc("settings/capex").get()/.set(obj)`, `db.doc("map/baseline").onSnapshot(cb)`, `db.collection("runs").orderBy("created","desc").limit(25).onSnapshot(cb)`. It's used by CapEX Report, MLL Item Map and the Accounting Hub.
- `"user"`: `u.canEdit()` (MLL Item Map).
- `"assets"`: `as.delete(asset_id)` (Accounting Hub report runs).
- `mcp.callTool("Claude Code Remote", "fire_trigger", {trigger_id, text}, {cache:false})`. It's used by Report Runner and the Accounting Hub "Reports" tab to start report-skill sessions, and it has no local equivalent.

**Hub architecture:** the three hubs embed their sub-reports as JSON-encoded HTML in `<script type="application/json" id="src-…">` blocks. They mount these in `srcdoc` iframes that inherit the parent's `window.claude`. A shim injected into the hub's top window therefore covers all embedded modules.

**Local shim sketch:** define `window.claude = { use: async (name) => ({ mcp: { callTool: (server, tool, input) => fetch("http://localhost:PORT/query", {method:"POST", body: JSON.stringify(input)}).then(r => r.json()) }, downloads: null, db: <localStorage-backed stub>, user: { canEdit: async () => true } }[name] ?? null) }` before the page's scripts run. Back it with a small local server that runs the SQL read-only against `mlidb`, or proxies to the existing MCP endpoint, and returns `{rows:[...]}`. Pages that load Chart.js / xlsx / pdf.js from cdnjs need internet access or vendored copies.

## Running these locally (built)

`tools/artifact_viewer.py` + `tools/artifact_shim.js` implement the shim described above:

```bash
cd ~/local-ai && uv run tools/artifact_viewer.py     # then open http://127.0.0.1:8765
```

- `mcp.callTool("Rental Advantage DB", "mysql_query", {query})` → answered by the local viewer
  through the same read-only guard and database login as `ra-mcp` (Plan B). Returns both
  `structuredContent` and MCP `content[0].text`, so every page's `extractRows()` accepts it.
- `downloads.save()` → normal browser download. `db` → Firestore-like store in the browser's
  localStorage (per artifact). `user.canEdit()` → true. `assets` → no-op.
- Not available locally: `Claude Code Remote / fire_trigger` (Report Runner, Accounting Hub "Reports" tab).
- Tested 2026-12-17 in headless Chromium: the viewer lists 31 pages; Open Repair Orders and the
  Sales Hub (including its embedded modules) load with the shim and send their RA queries to the
  local server with no page errors. (Not yet tested against the live RA database — that needs
  Dave's Plan B login.)
