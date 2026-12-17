# Main Light — Tools & Platforms

> **Status: starter content.** Lists the systems used across the company so agents know
> where work happens. Fill in `TODO`s and add tools as needed. Do **not** put credentials,
> URLs to internal-only systems with secrets, or API keys in this repo.

## Key web resources

Canonical Main Light URLs. Agents may **point users to these** and may **search or fetch
them on demand** to answer a question — but do **not** copy their contents into this repo.
Treat the live sites as the source of truth; they change over time, so read the current page
rather than relying on a cached summary, and cite the page you used.

| Resource | URL | Use it to… |
|----------|-----|-----------|
| **Main Light website** | `https://www.mainlight.com` | Answer general questions about the company and its services — search or fetch it for public-facing info. |
| **Rental Advantage (RA)** | `https://portal.mainlight.com/advantage` | Log in to RA for day-to-day work — direct users here to sign in. |
| **RA user manual** | `https://portal.mainlight.com/advantage/manual/` | Answer "how do I…" questions about using RA — search or fetch the relevant manual page. |

Rule of thumb: questions about *how to do something in RA* → the **RA user manual**;
questions about *the company or its services* → the **website**; needing to *get into RA* →
the **portal**.

## Rental Advantage (RA) — primary platform

A custom rental-management SaaS built and run by Main Light. It is the system of record for
most day-to-day work and spans:

- Rental operations — order management, inventory, barcoding, shipping/receiving
- Sub-rentals — sourcing gear from outside vendors
- Purchasing & asset management — POs, gear lifecycle, repairs
- Accounting — syncs with QuickBooks; invoicing, prepayments, sales tax
- Support — internal helpdesk, bug triage, feature requests

<!-- TODO (engineering): tech stack, repos, environments (prod/staging), and how RA is
     deployed. Keep secrets and environment-specific config out of this repo. -->

### Rental Advantage DB — read-only database access (optional)

Users can **toggle on** an optional integration named **Rental Advantage DB** that connects
**read-only** to the live RA database, letting the agent run **queries directly against it**.
When it's enabled, prefer querying the database for precise, current data (counts, order
details, inventory status, etc.) instead of guessing or relying on summaries.

The **`/ml-radb`** skill is the easy front door to this: ask it in plain English (e.g.
`/ml-radb how many orders ship tomorrow?`) and it queries on the user's behalf, or run it bare
for a non-technical explanation and example asks.

Treat it carefully:

- **Availability isn't guaranteed.** It's off unless the user has switched it on. If a query
  capability against RA isn't present, say so and fall back to the [RA user
  manual](#key-web-resources) or pointing the user into RA — don't claim DB access you don't
  have.
- **Read-only — never assume writes.** It cannot change data; don't tell users it can.
- **Live production data.** Results may include customer, financial, or other sensitive
  records. Apply the **Protect sensitive data** norm: share only what the user is entitled to
  and never paste query results into this repo.

> Connection details, credentials, and how the integration is wired up live in each tool's
> own configuration — **never** in this repo. This section only documents that the capability
> exists and how to use it responsibly.

## QuickBooks — accounting

The accounting system RA syncs financial data with (invoicing, payments, sales tax, etc.).
See [`workflows/accounting.md`](workflows/accounting.md).

<!-- TODO: confirm QuickBooks edition (Online/Desktop) and what syncs in which direction. -->

## Microsoft 365 — email, SharePoint, and more (optional)

Users can **toggle on** an optional **Microsoft 365** integration that gives the agent
**read-only** access to their own Microsoft 365 — **Outlook** email and calendar,
**SharePoint** and **OneDrive** documents, and **Teams** messages. When it's on, the agent can
search and summarize that content (find an email thread, pull a document, summarize a meeting),
but only data the signed-in user already has permission to see — it **cannot** send, edit, or
delete anything.

### Connecting / signing in

It uses each user's own Microsoft 365 sign-in (OAuth); there's nothing to copy into this repo.

- **In the Claude apps (desktop & web):** open **Settings → Connectors** (under *Customize*),
  find **Microsoft 365**, click **Connect**, and sign in with your Microsoft 365 credentials
  when prompted. Official steps:
  `https://support.claude.com/en/articles/15183774-connect-to-microsoft-365`
- **In other agent tools:** enable Microsoft 365 from that tool's connector/integration
  settings and complete the same Microsoft sign-in.

Requirements and gotchas to relay to users:

- **A work/school Microsoft 365 account** on a Microsoft Entra tenant is required. **Personal**
  accounts (`@outlook.com`, `@hotmail.com`, `@live.com`) won't work.
- **An admin enables it first.** A one-time tenant consent from a Microsoft Entra Global
  Administrator (and, on Team/Enterprise Claude plans, the Claude org Owner) is required before
  anyone can connect. If Microsoft 365 isn't listed or the user hits an "approval required"
  error, send them to their admin rather than troubleshooting credentials.

Treat it like the RA DB access above: **availability isn't guaranteed** (off unless switched
on), it's **read-only**, and results are **live data** — apply the **Protect sensitive data**
norm and never paste content into this repo.

## Other tools

<!-- TODO: list the rest of the company's tooling and what each is used for, e.g.:
     - Helpdesk / ticketing system (support intake)
     - Shipping carriers / labels
     - Email, chat, and document storage
     - Issue tracker for bugs and feature requests
     Keep this vendor-neutral and free of secrets. -->
