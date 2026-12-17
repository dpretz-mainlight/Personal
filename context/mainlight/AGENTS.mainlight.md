# Main Light — Agent Instructions (`AGENTS.md`)

This is the **canonical, vendor-neutral** instruction set for AI agents working anywhere in
the Main Light organization. It is read by Codex directly and by Claude via `CLAUDE.md`, and
is meant to apply to **any** AI-assisted workflow — engineering and non-engineering alike.

Keep this file vendor-neutral. Do **not** add MCP servers, vendor-specific tool definitions,
or Claude/OpenAI-specific configuration here. Claude-only startup behavior belongs in
`CLAUDE.md`.

---

## Working on this repo: Claude + Codex parity (read before adding anything)

**This repo exists to be usable in *both* Claude and Codex** — and on the Claude side, that
means the **desktop app, the web app, and Claude Code**, not just the CLI. That is its whole
point. So there is one hard rule for any agent or person modifying it:

> **Every addition must work in both Claude and Codex.** If the two tools share a mechanism,
> use the shared one. If they don't, add the equivalent for **each** tool and keep them in
> sync. Never ship something that works in only one.

When you add or change anything, follow this procedure:

1. **Look for a shared mechanism first** — one artifact both tools read. Prefer it. (Most
   content qualifies: plain Markdown referenced from `AGENTS.md`, which both tools load.)
2. **If there's no shared mechanism, add it for both tools** using the homes in the table
   below, and make the two copies behaviorally identical.
3. **Make the pairing obvious** — in each tool-specific file, leave a short comment pointing to
   its counterpart and naming the source of truth (e.g. "keep in sync with …").
4. **Document it** — note the Claude + Codex pairing in `README.md` so the next person sees both.

### Where each kind of artifact lives

| What you're adding | Shared? | Claude (desktop, web & Code) | Codex |
|---|---|---|---|
| Context, instructions, reference docs | ✅ Shared | `AGENTS.md` + the `context/*.md` it links | same `AGENTS.md` + `context/*.md` |
| Repo-wide agent instructions | ✅ Shared | `AGENTS.md` (read via `CLAUDE.md`'s `@AGENTS.md` import) | `AGENTS.md` |
| Invokable command / skill | ⚠️ Near-shared (both use `SKILL.md`) | **skill:** `skills/<name>/SKILL.md` — works in the desktop app, web app, **and** Claude Code (`/mainlight:<name>`); the `.claude-plugin/` packages it | `.agents/skills/<name>/SKILL.md` |
| Tool-only startup behavior | ⚠️ Rare | `CLAUDE.md` | `AGENTS.md` / `~/.codex` — keep out of shared docs |

> ⚠️ **Use a skill, not a plugin command, for anything invokable.** Claude Code plugin commands
> (`commands/*.md`) work **only** in Claude Code — the Claude desktop and web apps silently
> ignore them, so a command would never reach most of the company. A skill (`SKILL.md`) reaches
> every surface and is also the closest thing to a shared mechanism with Codex (both use
> `SKILL.md`; only the folder differs).

If you introduce an artifact type that isn't in this table, work out the Claude home **and**
the Codex home, add both, and **add a row here** so the next agent inherits the pairing.

### Still out of scope (both tools)

No MCP servers, no vendor-specific tool definitions, and no secrets or customer/financial data
— in any file. Keep `AGENTS.md` and `context/` vendor-neutral; confine per-tool wiring to the
command/skill homes above.

### Before you commit

- [ ] Works in **Claude** *and* **Codex** — a shared mechanism, or an equivalent in each.
- [ ] Paired files are in sync and cross-reference each other.
- [ ] New artifact type → added a row to the table above.
- [ ] No MCP / vendor tool config, no secrets.

---

## For everyone (all roles)

Main Light is a **dry-hire entertainment & event lighting rental company**. The primary
platform for daily work is **Rental Advantage (RA)**, a custom rental-management SaaS.

New here, or helping someone who is? Run the **`ml-help`** skill for a plain-language
orientation to using AI at Main Light — just ask "how do I use AI here?" (it auto-runs), or in
Claude Code call `/mainlight:ml-help`. The routine lives in `skills/ml-help/SKILL.md` (Codex
copy: `.agents/skills/ml-help/SKILL.md`).

Before acting, ground yourself in the shared context:

- Company overview → `context/company-overview.md`
- Terminology / glossary → `context/glossary.md`
- Tools & platforms → `context/tools-and-platforms.md`
- Workflows by area → `context/workflows/`

Working norms:

- **Be accurate over confident.** If a fact isn't in these docs, say so rather than guess —
  agents across the company are grounded on this material.
- **Protect sensitive data.** Never expose customer, financial, or credential information
  outside approved tools, and never paste it into this repo.
- **Use the right terms.** Follow `context/glossary.md` so guidance is consistent across roles.
- **Use the official resources.** Main Light has canonical web resources — the website, the
  Rental Advantage (RA) portal, and the RA user manual. Point users to them and search or
  fetch them on demand to answer questions, rather than guessing or copying their contents
  here. See **Key web resources** in `context/tools-and-platforms.md`.
<!-- TODO (everyone): add company-specific norms — tone, business hours, escalation paths,
     what agents may do autonomously vs. what needs human approval. -->

---

<!-- =======================================================================
     AUDIENCE SECTIONS
     Everything below is scaffolding. Fill in role-specific instructions, or
     link to the matching doc under context/workflows/. Delete what a team
     doesn't need. Keep it broadly applicable — repo/tool-specific detail
     belongs in the consuming repo, not here.
     ======================================================================= -->

## Developers / Engineering

<!-- TODO (engineering):
     - Repositories and tech stacks; where Rental Advantage (RA) lives
     - Build / test / lint / deploy commands
     - Branching, review, and release conventions
     - How bugs and feature requests arrive (see Support) and where they're tracked
-->
See also: `context/tools-and-platforms.md`.

## Rental Operations

<!-- TODO (rental ops):
     - Order lifecycle: intake → pick/pack → ship → return → check-in
     - Inventory and barcoding/scanning rules
     - Shipping & receiving conventions and carriers
-->
See also: `context/workflows/rental-operations.md`.

## Sub-Rentals

<!-- TODO (sub-rentals):
     - When to sub-rent vs. decline/substitute
     - Preferred vendors and how cost is tracked against the order
     - Outbound/return logistics for borrowed gear
-->
See also: `context/workflows/sub-rentals.md`.

## Purchasing & Asset Management

<!-- TODO (purchasing):
     - Purchase order (PO) process and approvals
     - Receiving and adding assets to inventory
     - Asset lifecycle: purchase → service → repair → retirement
-->
See also: `context/workflows/purchasing-and-assets.md`.

## Accounting

<!-- TODO (accounting):
     - QuickBooks sync: what syncs, in which direction, how often
     - Invoicing, prepayments/deposits, and sales tax handling
     - Reconciliation and month-end conventions
-->
See also: `context/workflows/accounting.md`.

## Support / Helpdesk

<!-- TODO (support):
     - Intake channels and how requests are logged
     - Triage and severity definitions
     - Routing: bug vs. feature request vs. how-to; who owns each
-->
See also: `context/workflows/support.md`.
