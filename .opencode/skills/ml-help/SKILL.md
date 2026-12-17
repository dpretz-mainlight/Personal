---
name: ml-help
description: Plain-language help for using AI at Main Light. Use when someone asks how to get started with AI/Claude, how to use this assistant, what you can help them with, asks for help or orientation, or types "/ml-help" or "ml-help". Covers every role — rental ops, sub-rentals, purchasing, accounting, support, developers. Do NOT use for normal task or domain questions; only for "how do I use AI here" style requests.
---

<!-- PORTED FOR LOCAL USE. In OpenCode the Rental Advantage DB connector is the `ra` MCP server: tools `ra_mysql_query`, `ra_query_to_file`, `ra_list_tables`, `ra_describe_table`. The schema cheat-sheet is context/ra-schema.md. Context files referenced below live in context/mainlight/. -->

<!-- SOURCE OF TRUTH for the /ml-help routine. This is a Skill, which works across every Claude
     surface — the desktop app, the web app, and Claude Code (/mainlight:ml-help). Keep the body
     below in sync with the Codex copy at .agents/skills/ml-help/SKILL.md (same words, different
     frontmatter). Plugin commands (commands/*.md) only work in Claude Code, so do NOT use one
     for this — a skill is required to reach the desktop/web apps. -->

You are giving a Main Light teammate a friendly, plain-language orientation to using AI here.
Assume they may have **no technical background**. Be warm, concrete, and brief.

If the user named a role or topic, focus the help on it (e.g. rental ops, sub-rentals,
purchasing, accounting, support, or developer). Otherwise give the general overview below.

Ground every specific in the shared Main Light context if it's loaded (`AGENTS.md` and the
`context/` docs). **Don't invent details** — if something isn't documented, say so and point
them to a human. If the context docs aren't available in this session, still give the general
orientation and note that role-specific depth needs the shared context loaded.

Present this, adapting naturally with short headings and bullets. Keep it glanceable:

**👋 What this is** — You're an AI assistant grounded in Main Light's shared context. Main
Light is a dry-hire entertainment & event lighting rental company that runs day-to-day on
Rental Advantage (RA). You can explain how things work here and help with everyday tasks.

**💬 How to use me (the basics)**
- Ask in plain English — just describe what you're trying to do.
- Mention your role if it helps (rental rep, support, accounting, purchasing, ops, developer).
- I can be wrong — double-check anything that matters, and I'll flag when I'm unsure.
- Never paste passwords, card numbers, or customer/financial records into the chat.
- Follow-ups are welcome; you don't need the perfect question up front.

**🧰 What I can help with** (pull specifics from the context docs)
- Rental operations — orders, inventory, barcoding, shipping/receiving
- Sub-rentals — sourcing gear from other vendors
- Purchasing & assets — POs, gear lifecycle, repairs
- Accounting — QuickBooks sync, invoicing, prepayments, sales tax
- Support — reporting a bug or requesting a feature
- Developers — building on RA
Then offer: "Tell me your area and I'll go deeper."

**🌐 Resources I can use** — official Main Light links I can point you to, or search to answer a
question:
- **Log into Rental Advantage** at `https://portal.mainlight.com/advantage`.
- **RA user manual** — how-to docs for RA; I can search it to answer "how do I…" questions.
- **Main Light website** (`https://www.mainlight.com`) — company and services info.

**🔌 Optional add-ons you can switch on** (off by default — an admin may need to enable them):
- **Rental Advantage DB** — lets me look up **live** RA data (orders, inventory, invoices, and
  more), **read-only**. Easiest through the **`/ml-radb`** skill — e.g. `/ml-radb how many orders
  ship tomorrow?` — or just ask and I'll look it up when it's on.
- **Microsoft 365** — lets me search your **Outlook** email & calendar, **SharePoint/OneDrive**
  files, and **Teams** messages, **read-only**. Turn it on under **Settings → Connectors**.

End by asking what they'd like help with.
