# Local AI on your MacBook Pro — step-by-step walkthrough

**For:** Dave · **Machine:** MacBook Pro, M5 Pro, 64 GB · **Prepared:** December 17, 2026
**Model:** Qwen4-35B-A3B (Alibaba's newest open model, released Dec 4, 2026) running in **LM Studio**
**Interface:** **OpenCode** (Pi / Oh-My-Pi optional, Appendix A) · **Data:** Rental Advantage, read-only

---

## What you're building

```
 You type in Terminal ──► OpenCode ──► Qwen4 model (LM Studio, on your Mac)
                            │
                            ├──► Rental Advantage connector (read-only) ──► RA database
                            ├──► Your 18 report skills (.opencode/skills) ──► Excel files on your Desktop
                            └──► (optional, off by default) Claude in the cloud with YOUR personal key
```

- **Private:** the model runs entirely on your laptop. Questions, answers and RA data stay on the Mac
  unless you deliberately switch to the cloud model (Part 8).
- **No Cannon Nevada tokens:** nothing here uses the company's Claude account.
- **Read-only:** the RA connection can only look, never change. It is blocked three ways (read-only
  database login, a query filter, and a read-only database session).

**Time needed:** about 1–1½ hours of hands-on time plus a ~32 GB download (let it run while you do
other steps). **Disk space needed:** about 45 GB free.

**One honest expectation:** Qwen4 is very capable for a model that fits on a laptop, but it is not
Claude. It will be slower on big reports and will sometimes need a nudge ("use the
outstanding-po-report skill", "use ra_query_to_file for that"). Check important numbers.

### Terminal basics (2 minutes)
- Open Terminal: press **⌘ Space**, type **Terminal**, press **Return**.
- Each grey box below is a command. Click the copy icon (or select it and press ⌘C), click in Terminal,
  press **⌘V**, then **Return**.
- If Terminal asks for your **Mac password**, type it (nothing appears as you type — that's normal)
  and press Return.
- ✅ **Check** lines tell you what you should see. If you see something else, jump to
  **Part 10 — Troubleshooting**.

---

## Part 1 — Before you start (5 min)

1. **Update macOS:**  → System Settings → General → Software Update. Install anything offered.
2. **Plug in power.** The model download and first load are heavy.
3. **Check free space:**  → System Settings → General → Storage. You want **45 GB+** free.
4. **Know whether you need the VPN.** Ask Ben whether the RA database (or Main Light's connector)
   can be reached from home, or only on the office network / VPN. (See Appendix C.)

---

## Part 2 — Install the basic tools (15 min)

### Step 2.1 — Apple's developer tools (gives you `git`)
```bash
xcode-select --install
```
A window pops up → click **Install** → **Agree**. Takes ~5 minutes.
✅ Check: running `git --version` prints something like `git version 2.x`.
(If it says the tools are "already installed", you're fine — move on.)

### Step 2.2 — Homebrew (the Mac's app installer for command-line tools)
```bash
/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
```
Press **Return** when asked, type your Mac password when asked. At the end it prints **"Next steps"**
with two or three commands — **copy and run those too** (they add Homebrew to your PATH).
Then close Terminal and open a fresh one.

✅ Check:
```bash
brew --version
```
prints `Homebrew 4.x` (or newer).

> **If the install fails with `RPC failed; curl 18 Transferred a partial file`, `early EOF` or
> `Connection reset by peer`:** the network is cutting off the big download (common on office
> Wi-Fi or a VPN). Press **Control-C** to stop it, then try these in order:
> 1. Run `git config --global http.version HTTP/1.1`, turn off the VPN or switch to home Wi-Fi or
>    your phone's hotspot, and run the installer command again.
> 2. Or skip the big download: in Safari go to **github.com/Homebrew/brew/releases/latest**,
>    download **Homebrew-x.y.z.pkg** under *Assets*, and double-click it to install like any Mac app.
>    It's fine if the failed attempt already created `/opt/homebrew`.
>
> Either way, then run these three lines one at a time so Terminal can find `brew`:
> ```bash
> echo >> ~/.zprofile
> ```
> ```bash
> echo 'eval "$(/opt/homebrew/bin/brew shellenv)"' >> ~/.zprofile
> ```
> ```bash
> eval "$(/opt/homebrew/bin/brew shellenv)"
> ```
> Then do the ✅ check above.

### Step 2.3 — GitHub command-line tool, and download this project
The project lives in your private GitHub repo **dpretz-mainlight/personal**.
```bash
brew install gh
```
```bash
gh auth login
```
Answer: **GitHub.com** → **HTTPS** → **Yes** (authenticate Git) → **Login with a web browser**.
Copy the 8-character code it shows, press Return, paste the code in the browser page, approve.

Now download the project into a folder called `local-ai` in your home folder:
```bash
gh repo clone dpretz-mainlight/personal ~/local-ai
```
✅ Check:
```bash
ls ~/local-ai
```
shows `AGENTS.md  README.md  artifacts  context  docs  opencode.jsonc  ra-mcp  scripts  tools …`

---

## Part 3 — LM Studio and the Qwen4 model (30–60 min, mostly download time)

### Step 3.1 — Install LM Studio
1. Go to **https://lmstudio.ai/download** and download the **macOS (Apple Silicon)** version.
2. Open the downloaded file and drag **LM Studio** into **Applications**.
3. Open LM Studio from Applications. If macOS asks "Are you sure you want to open it?", click **Open**.
4. If it shows a welcome / onboarding screen, you can **skip** downloading the starter model it suggests.

### Step 3.2 — Make sure LM Studio is version 0.4.31 or newer ⚠️
Version 0.4.30 had a bug where Qwen4 couldn't use tools properly on Macs. It was fixed in 0.4.31.
- Menu bar: **LM Studio → Check for Updates…** and install any update.
- Also: press **⌘ ,** (Settings) → look for **Runtime / Engines** and update the **MLX** engine if offered.

### Step 3.3 — Download Qwen4-35B-A3B (4-bit, MLX)
1. Click the **Discover** tab (magnifying glass, or press **⌘ 2**).
2. Search for: **`qwen4 35b a3b`**
3. Pick **Qwen4 35B A3B** with the **MLX** format and **4-bit** quantization (about **32 GB**).
   - Why 4-bit: it leaves plenty of your 64 GB free for long conversations and your other apps.
     The 6-bit (~46 GB) is possible but tight; **don't** use the 8-bit (~60 GB) — it won't fit well.
   - Prefer the version from **lmstudio-community** or **Qwen** if several are listed.
   - Look for the small **hammer 🔨 icon** = "tool use supported". You need that.
4. Click **Download**. Go do Part 4 while it downloads.

### Step 3.4 — Turn on the `lms` command and LM Studio's local server
After LM Studio has been opened once, run:
```bash
echo 'export PATH="$HOME/.lmstudio/bin:$PATH"' >> ~/.zprofile && source ~/.zprofile
```
✅ Check: `lms version` prints a version. (If "command not found": open LM Studio once more, wait
10 seconds, and retry. Still missing? see Troubleshooting.)

Turn on the server so OpenCode can talk to the model:
- In LM Studio click the **Developer** tab (the `>_` icon) → switch **Status: Running** on
  (or "Start server"). It should say it's reachable at **http://127.0.0.1:1234**.
- Press **⌘ ,** (Settings) and tick **"Run the LLM server on login"** so it's always ready.
- In **Developer → Server Settings**, leave **Just-in-Time model loading** on.
- **Settings → Chat:** set automatic chat naming to **Never** (avoids a known Qwen4 error in
  LM Studio's own chat window).

### Step 3.5 — Find the model's exact name and load it with a big enough memory window
When the download finishes:
```bash
lms ls
```
✅ Check: you see a line with **qwen4-35b-a3b**. Note the exact key on the left — most likely
`qwen/qwen4-35b-a3b`.

> **If your key is different** (for example `lmstudio-community/qwen4-35b-a3b-mlx`), open
> `~/local-ai/opencode.jsonc` (Step 4 shows how) and replace `qwen/qwen4-35b-a3b` in the
> `"modelID"` line with your key. Do the same in `~/local-ai/pi/models.json` if you'll try Pi.

Load it with a 64K-token "context window" (how much text it can keep in mind at once — OpenCode
needs a lot):
```bash
lms load qwen/qwen4-35b-a3b --context-length 65536 --gpu max
```
(Use your exact key from `lms ls` if it differs.) The first load takes a minute.

✅ Check the server answers:
```bash
curl -s http://127.0.0.1:1234/v1/models
```
prints some JSON that includes `qwen4-35b-a3b`.

✅ Quick sanity test in LM Studio: click the **Chat** tab, choose Qwen4 at the top, type
"Say hello in five words." You should get an answer within a few seconds.

> Want a longer memory? `--context-length 131072` works on 64 GB too (uses more RAM). If you
> change it, also change `"context": 65536` in `opencode.jsonc` to the same number.

---

## Part 4 — Run the setup script (5 min)

This installs OpenCode and `uv` (which runs the Python tools), creates the Python environment for
your Excel reports, creates `~/Desktop/Claude/` report folders, and prepares the RA connector.
```bash
cd ~/local-ai && ./scripts/setup-mac.sh
```
✅ Check: it ends with **"Setup finished."** and step 4 printed **"guard self-test: PASSED"**.

**How to open a file for editing** (you'll need this): `open -e <file>` opens it in TextEdit. Example:
```bash
open -e ~/local-ai/opencode.jsonc
```
In TextEdit, use **Format → Make Plain Text** if offered, edit, then **⌘S** to save.

---

## Part 5 — Connect to Rental Advantage

There are two ways. **Ask Ben which one** (questions in Appendix C).

| | **Plan A — Main Light's hosted connector** | **Plan B — direct read-only database login (default)** |
|---|---|---|
| What it is | The same connector the claude.ai "Rental Advantage DB" uses (`beta.mainlight.com/mcp/mysql`) | The small connector in this repo (`ra-mcp/`) talking straight to the RA MySQL database |
| Needs from Ben | Confirmation it accepts clients other than Claude, and how it signs in | A **read-only** MySQL user, host name, and whether VPN/SSL is needed |
| Big reports | Limited — results come back inline only | ✅ Full support (`ra_query_to_file` saves every row for the Excel scripts) |
| Your local artifacts (Part 7) | ❌ | ✅ |

**Recommendation:** Plan B for everything (it's what the reports and artifact viewer use). Plan A is a
handy fallback if IT prefers not to issue a database login.

### Plan B (default) — step by step
1. **Get from Ben:** host name, port (usually 3306), database name (`mlidb`), a **read-only**
   username and password, and whether SSL and/or VPN is required.
   Ben can create the user with: `GRANT SELECT ON mlidb.* TO 'dave_ro'@'%';` (SELECT only — nothing else).
2. **Fill in the settings file** (no password in it):
   ```bash
   open -e ~/.config/ra-mcp/ra.env
   ```
   Fill in `RA_DB_HOST=`, `RA_DB_USER=` (and `RA_DB_PORT`, `RA_DB_SSL=true` if Ben says so). Save (⌘S).
3. **Store the password in your Mac's Keychain** (encrypted; never in a file). Replace `dave_ro`
   with your RA database username:
   ```bash
   security add-generic-password -s ra-mcp -a dave_ro -w
   ```
   It asks for the password twice (nothing shows as you type). macOS may later ask
   "uv wants to use your keychain" — click **Always Allow**.
4. **Test the connection** (connect to the VPN first if Ben said so):
   ```bash
   cd ~/local-ai && uv run ra-mcp/ra_mcp.py --selftest --db
   ```
   ✅ Check: `guard self-test: PASSED` then `database connection: OK — {'items': 8426}` (or similar count).

### Plan A (Main Light's hosted connector) — if Ben says yes
1. Open the config: `open -e ~/local-ai/opencode.jsonc`
2. In the `"mcp"` section: on the `"ra"` block add `"disabled": true,` and on the `"ra_remote"` block
   change `"disabled": true` to `"disabled": false`. Save.
3. If Ben gives you an access key instead of a sign-in, add to the `ra_remote` block:
   `"oauth": false, "headers": { "Authorization": "Bearer {env:RA_MCP_TOKEN}" }` and before starting
   OpenCode run `export RA_MCP_TOKEN=...` (or ask me to wire it into Keychain).
4. Start OpenCode (Part 6), type **/mcps**, select **ra_remote**, and sign in if asked.

---

## Part 6 — First run of OpenCode (10 min)

```bash
cd ~/local-ai && opencode
```
OpenCode opens full-screen in Terminal. Always start it **from the `~/local-ai` folder** — that's
where your skills, settings and database connector live.

### 6.1 — Check everything is connected
Type these (each one, then Return):
- **`/models`** → the selected model should be **Qwen4 35B A3B (local)**. Press Esc to close.
- **`/mcps`** → **ra — connected** ✅ (ra_remote shows "disabled", which is correct for Plan B).

### 6.2 — First questions
Try, one at a time:
1. `How many active rental items do we have per site?`
2. `Which rental orders ship tomorrow? Show the RA contract numbers.`
3. `What are the open repair orders at NJ, oldest first?`

You'll see the model call **ra_mysql_query** — that's it querying RA. Database lookups don't ask
permission (they're read-only). Anything that **runs a command, edits a file, or saves outside the
project** asks first: OpenCode shows the request and you choose **Allow once / Always / Deny**.

### 6.3 — Run a report
```
Run the repair orders report.
```
or `Run the aging report for Robe iForte`, `Run the outstanding PO report`, etc.
The model loads the matching skill, pulls the data with `ra_query_to_file`, runs the Python
builder, and saves the Excel file to **~/Desktop/Claude/Current Reports/**, then opens it.
Approve the prompts it asks for (saving to your Desktop folder counts as "outside the project").

**Your ported reports:** aging-report · base-ues-aging-report · ues-aging-report-general-serial ·
category-aging-report · item-aging-report · manufacturing-orders-report · new-rental-received ·
outstanding-po-report · overdue-sales-report · po-barcode-receiving-report · quarterly-ror-report ·
rental-budget-vs-actual · rental-inventory-count-sheets · repair-orders-report · ror-report ·
sub-rentals-written · trend-analysis-report · used-shipped-report — plus Main Light's **ml-radb**
and **ml-help**. If the model doesn't pick the right one, name it: `use the ror-report skill`.

### 6.4 — Handy OpenCode keys and commands
| Type / press | Does |
|---|---|
| `/new` | Start a fresh conversation (do this between unrelated tasks — keeps the model sharp) |
| `/models` | Switch model (local ↔ cloud, Part 8) |
| `/mcps` | See / reconnect the RA connector |
| **Shift + Tab** | Switch between **build** (can act) and **plan** (talk only, no edits) |
| **Esc** | Stop the current answer |
| **Ctrl + D** (or Ctrl + C on an empty prompt) | Quit OpenCode |

---

## Part 7 — Your artifacts, running locally

All 35 of your claude.ai artifacts were backed up into `~/local-ai/artifacts/` (see
`artifacts/INVENTORY.md`). 28 of them pull live RA data; a small local viewer lets them run in
Safari/Chrome using your Plan B database login — **no claude.ai involved**.

```bash
cd ~/local-ai && uv run tools/artifact_viewer.py
```
Then open **http://127.0.0.1:8765** in your browser and click any artifact (the Sales, Accounting
and Operations Hubs included). Leave the Terminal window open while you use them; **Ctrl + C** stops it.

What works and what doesn't:
- ✅ All RA queries, tables, charts, filters; **Excel/CSV downloads** go to your Downloads folder.
- ✅ Settings a page saves (CapEx budget, Item Map baseline) are kept **in that browser only**.
- ❌ The Accounting Hub "Reports" tab and **Report Runner** start Claude cloud tasks — not
  available locally (use OpenCode + your report skills instead).
- ⚠️ Charts and Excel export load small libraries from the internet (cdnjs), so be online.
- These are **snapshots** of the artifacts as of Dec 17. If you change an artifact in claude.ai,
  ask me (or the local model) to refresh the copy.

---

## Part 8 — Cloud fallback (optional, OFF by default)

For the occasional task the local model struggles with, you can switch one conversation to Claude
using **your own personal** Anthropic account — not Cannon Nevada's.

**Privacy note:** while a conversation uses the cloud model, what you type and the RA data it reads
are sent to Anthropic for that conversation. Check that this is OK under Main Light's policies first.

**One-time setup**
1. Create a personal API account at **https://console.anthropic.com** (separate from the company
   Claude plan). Add a payment method and set a **monthly spend limit** (e.g. $20) under *Limits*.
2. Create an API key (*API Keys → Create Key*) and copy it.
3. In OpenCode type **`/connect`** → choose **Anthropic** → paste the key. It's stored locally by
   OpenCode, not in the repo.

**Using it**
- `/models` → choose a Claude model (e.g. **Claude Sonnet 5.5**) → ask your question.
- `/models` → **Qwen4 35B A3B (local)** to go back. `/models` only affects the current session;
  new sessions always start local.

**Turning it off completely**
```bash
opencode auth logout anthropic
```

---

## Part 9 — Everyday use and updates

**Daily:** LM Studio starts its server at login. Open Terminal →
```bash
cd ~/local-ai && opencode
```
(If the model isn't loaded, LM Studio loads it on the first question — that first reply takes
~30–60 s. To pre-load with the right memory window: `lms load qwen/qwen4-35b-a3b --context-length 65536`.)

**Updates (monthly is fine):**
```bash
cd ~/local-ai && git pull
```
```bash
brew upgrade anomalyco/tap/opencode-v2 uv
```
LM Studio: menu **LM Studio → Check for Updates…**. New Qwen versions: check LM Studio's Discover tab.

**When you change a report skill in Claude:** ask me to re-port it into this repo, or copy the new
SKILL.md into `.opencode/skills/<name>/` and keep the "Running locally" note at the top.

---

## Part 10 — Troubleshooting

| Problem | Fix |
|---|---|
| `command not found: brew` | Re-run the "Next steps" commands Homebrew printed in Step 2.2, then open a new Terminal. |
| `command not found: lms` | Open LM Studio once, then redo Step 3.4. Still missing: `~/.lmstudio/bin/lms bootstrap` (older versions) or `npx lmstudio install-cli`. |
| OpenCode says it **can't reach the model** / connection refused | LM Studio → Developer tab → make sure the server is **Running** on port **1234**. Test: `curl -s http://127.0.0.1:1234/v1/models` |
| OpenCode error **model not found** | The `modelID` in `opencode.jsonc` must match `lms ls` exactly (Step 3.5). |
| The model prints `<tool_call>` text instead of using tools | Update LM Studio to **0.4.31+** and the MLX engine (Step 3.2). Workaround: download the **GGUF** 4-bit version instead of MLX. |
| Error mentioning **"Conflicting thinking settings"** | Known LM Studio + Qwen4 issue: set LM Studio chat naming to **Never** (Step 3.4). If it appears in OpenCode, tell me and I'll adjust the config. |
| Answers get cut off / "context length exceeded" | Run `/new` for a fresh conversation, or load with a bigger window (`--context-length 131072`) and update `"context"` in `opencode.jsonc` to match. |
| `/mcps` shows **ra failed** | Run `cd ~/local-ai && uv run ra-mcp/ra_mcp.py --selftest --db` and read the error: wrong host/user → fix `~/.config/ra-mcp/ra.env`; "Access denied" → re-save the Keychain password (Part 5 step 3, use `-U` to update); timeout → connect the VPN. |
| Changed `ra.env` or the password but OpenCode still uses the old one | OpenCode keeps a background service running. Restart it: `opencode service restart` |
| Report: "No module named openpyxl" | The model used the wrong Python. Tell it: "use .venv/bin/python". Or re-run `./scripts/setup-mac.sh`. |
| Mail tools say **macOS blocked access to Mail** | System Settings → Privacy & Security → Automation → turn on Mail for Terminal / opencode, then `opencode service restart` |
| Mail tools say **Mail isn't running** or time out | Open Mail and let it finish syncing |
| Report recalc step says **skipped** | LibreOffice isn't installed — fine, Excel calculates on open. Optional: `brew install --cask libreoffice` |
| The model picks the wrong report or invents a table name | Name the skill explicitly ("use the outstanding-po-report skill"), and start a `/new` session for each report. |
| Mac gets hot / slow | Normal during long answers. Close other big apps; unload when done: `lms unload --all` |
| Artifact viewer page says "RA database user is not configured" | Plan B isn't set up yet (Part 5). |

---

## Part 11 — Email connector (read + draft only) (20 min)

The `mail` connector lets the model **read** your email in the Mac's **Mail** app, save reply
**drafts** for you to send yourself, put emails on a **"needs review" list** with a Mac
notification, and **read** approval spreadsheets in one OneDrive folder. It cannot send, delete,
move, forward or mark email as read: those tools don't exist, and OpenCode blocks the
workarounds. First use: barcode (BC) approval request emails.

**Safeguards built in**

| Risk | What stops it |
|---|---|
| Model sends or deletes mail | No send/delete/move/forward tool; the Mail scripts contain no such command (tested) |
| A tricky email tells the model what to do | Email text is labelled untrusted; AGENTS.md says only you give instructions |
| Draft to an outsider | Drafts only to `mainlight.com` addresses, max 10 recipients, no attachments |
| Runaway drafting | Every draft and review notice asks you first; max 20 drafts a session |
| Model scripts Mail directly | `osascript`, Shortcuts and mail commands are blocked in OpenCode |
| Reads the wrong mail or files | Only the accounts, mailboxes and spreadsheet folders you list |
| No record of what it did | Every action is logged in `~/Library/Logs/local-ai/mail-mcp.log` (no email text) |

### Step 11.1 — Add your work email to Mail
1. Open **Mail** (Applications). If your Main Light account isn't there: **Mail → Add Account →
   Microsoft Exchange**, sign in with your work email. If sign-in is blocked, ask Ben: company
   policy may need to allow it.
2. Wait until the Inbox has finished downloading.
3. Note the account's name exactly as it appears in **Mail → Settings → Accounts** (for example
   `Exchange` or `Main Light`).

### Step 11.2 — Get the update and fill in the settings
```bash
cd ~/local-ai && git pull && ./scripts/setup-mac.sh
```
```bash
open -e ~/.config/mail-mcp/mail.env
```
- `MAIL_ACCOUNTS=` the account name from 11.1.
- `MAIL_MAILBOXES=Inbox` (leave as is).
- `SPREADSHEET_DIRS=` the OneDrive folder with the BC approval sheet. In Finder, right-click
  the folder, hold **Option**, choose **Copy "…" as Pathname**, paste it here. Leave blank until
  you know it.
- Save with **⌘S**.

### Step 11.3 — Allow Terminal and OpenCode to use Mail
```bash
cd ~/local-ai && uv run mail-mcp/mail_mcp.py --selftest --mail
```
macOS asks **"Terminal wants to control Mail"** → click **Allow**. You should see
`mail connector self-test: PASSED` and `Mail connection: OK` with your newest subjects.
If you clicked Don't Allow: **System Settings → Privacy & Security → Automation → Terminal →
turn on Mail**. Then restart OpenCode's background service:
```bash
opencode service restart
```

### Step 11.4 — Try it
Start `opencode` in `~/local-ai`, type `/mcps` (you should see **mail — connected**), then:
- `List BC approval emails from the last 3 days.`
- `Read the newest one and check its barcodes against the approval sheet.`
- `Draft a reply saying they're approved.` → OpenCode asks first → the draft appears in
  Mail's **Drafts**. Read it there and send it yourself.
- `Put the ones that aren't on the sheet on my review list.` → a Mac notification, and
  `~/Desktop/Claude/Mail Review/needs-review.md` lists them.

If macOS asks **"opencode wants to control Mail"** the first time, click **Allow**.

---

## Appendix A — Pi and Oh-My-Pi (optional alternatives to OpenCode)

**Pi** is a minimal, very hackable terminal agent; **Oh-My-Pi (`omp`)** is a "batteries-included"
fork of it. Both work with the same model, skills (`.agents/skills` → same folder) and RA connector.
The setup script already wrote Pi's config to `~/.pi/agent/` (`models.json` + `mcp.json`).

**Pi**
```bash
curl -fsSL https://pi.dev/install.sh | sh
```
```bash
cd ~/local-ai && pi
```
In Pi: type `/model` and choose **Qwen4 35B A3B**, press **Ctrl+S** to make it the default.
`/mcp` should show **ra**. Force a report with `/skill:repair-orders-report`.

**Oh-My-Pi**
```bash
brew install can1357/tap/omp
```
It reads `.agents/skills` and MCP settings automatically; its model file is YAML
(`~/.omp/agent/models.yml`) — same values as `pi/models.json`. Ask me if you want this set up fully.

**Which to use?** Start with OpenCode (most polished, permission prompts built in). Try Pi later if
Ben's team standardizes on it.

## Appendix B — What's in the repo (`~/local-ai`)

| Path | What it is |
|---|---|
| `opencode.jsonc` | OpenCode settings: local model, RA connector, safety rules, cloud off |
| `AGENTS.md` | Standing instructions the model reads every session |
| `context/ra-schema.md` | RA database cheat-sheet (tables, joins, status codes, golden rules) |
| `context/mainlight/` | Main Light shared context (company overview, glossary, workflows) |
| `.opencode/skills/` | Your 18 report skills + ml-radb / ml-help, ported (`.agents/skills` points here for Pi) |
| `ra-mcp/ra_mcp.py` | The read-only Rental Advantage connector (Plan B) |
| `mail-mcp/` | Email connector: read + draft only, approval spreadsheets (Part 11) |
| `tools/recalc.py` | Excel formula check (LibreOffice, optional) |
| `tools/artifact_viewer.py` + `artifact_shim.js` | Runs your saved artifacts locally |
| `artifacts/` | Backups of all 35 artifacts + `INVENTORY.md` |
| `pi/` | Pi / Oh-My-Pi config templates |
| `scripts/setup-mac.sh` | The one-time setup script |

**Never in the repo:** passwords, API keys, query results. Your DB password lives in Keychain; your
connection settings in `~/.config/ra-mcp/ra.env`.

## Appendix C — Questions to ask Ben

1. **Plan A:** Can OpenCode (a non-Claude MCP client) connect to `https://beta.mainlight.com/mcp/mysql`?
   How does it authenticate — OAuth sign-in, or an access token/header? Is it reachable off-network?
2. **Plan B:** Can IT create a **read-only** MySQL user for me (`GRANT SELECT ON mlidb.*` only)?
   What host/port, is **SSL** required, and do I need the **VPN**?
3. Is there a **read replica** I should point at instead of the production database (kinder to RA)?
4. Any company policy on using a **personal** Anthropic API key with RA data (Part 8)?
5. Is the team standardizing on **OpenCode** or **Pi/OMP**?
