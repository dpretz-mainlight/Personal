# RA Connector Outage #5 — Note for IT

Oct 5, 2026 · @Dave Pretz

## Summary

Every live Rental Advantage report is down again (outage #5) with `HTTP 400 — Invalid or missing session`, and **reconnecting the connector did not fix it**. The database is healthy. The fault is in the connector service at `beta.mainlight.com/mcp/mysql`, and we need IT to restart that service today and check its logs. The permanent fix is the one-line change requested on Sept 29: return HTTP 404, not 400, for a session id the server doesn't recognise.

## Today's incident

Dave reported the hubs dead on the morning of Monday, Oct 5. He disconnected and reconnected "Rental Advantage DB" in claude.ai Settings, and the hubs still fail every call.

| Check (Oct 5, UTC) | Result |
| --- | --- |
| Symptom in artifacts | `HTTP 400 {"error":"Invalid or missing session"}` on every call |
| Disconnect + reconnect connector, then reload | **No change** — still fails |
| `SELECT 1` from a Claude session, 12:30–12:53 | **Success**, every time |
| MySQL uptime at 12:53 | 1,194,209 s (13 d 20 h) — no restart since Sept 21 |
| `Threads_connected` | **1** (our probe) — nothing from any hub reaches MySQL |
| `Max_used_connections` | 286 of 500 |
| `wait_timeout` | 600 (still not raised) |

The database is fully available. Requests from the hubs are being rejected before they reach it.

## Why reconnecting didn't help

A reconnect makes the claude.ai broker start a brand-new MCP session. If the server still answers 400, the problem is not an old session id stuck on our side. The server is either **refusing to create new sessions** or **creating them and then not recognising them** on the next request.

The second case fits what we saw on Sept 21: two hub tabs opened minutes apart, same user, same app — one worked and the other failed every call. That is what happens when the service runs as more than one instance (or worker) behind a load balancer, each with its own in-memory session list and no sticky routing. A session created on one instance is unknown to the others.

This is a working hypothesis, not confirmed. The server logs in the last section will settle it in one look. Reconnect has now failed to help twice (Sept 21 and Oct 5); on Sept 21 the outage ended only after IT restarted services on the host.

## Timing

Five outages in five weeks, with no fixed weekday: only two fell on a Monday. The gap since the last one shrank to 6 days, down from the 8–10 days seen before.

| # | Date | Day | Days since previous | Reconnect fixed it? |
| --- | --- | --- | --- | --- |
| 5 | Oct 5 | Monday | 6 | **No** |
| 4 | Sept 29 | Tuesday | 8 | Yes |
| 3 | Sept 21 | Monday | 10 | **No** — recovered after IT restarted services |
| 2 | Sept 11 | Friday | 9 | Yes |
| 1 | Sept 2 | Wednesday | — | Yes |

MySQL has not restarted since Sept 21, so a database restart did not cause today's outage. A restart or deploy of the connector service itself remains possible; we can't see it from outside.

## Asks for IT

1. **Today: restart the connector service** on `beta.mainlight.com` (`/mcp/mysql`). Dave will then reconnect and reload the hubs.
2. **Return HTTP 404 for an unrecognised `Mcp-Session-Id`.** Keep 400 only for a request with no session header. Clients then recover on their own after every restart or expiry.
3. **If the service runs more than one instance or worker:** share the session store between them (e.g. Redis) or turn on sticky routing by `Mcp-Session-Id`.
4. **Find what kills sessions** every 6–10 days: a session TTL, a token lifetime, or process restarts. Compare the restart log against the five dates above.
5. **Raise and persist `wait_timeout`** in `my.cnf` (still 600 since Aug 25).
6. **Add a 5-minute synthetic check** through the MCP endpoint that alerts on non-200, so IT hears about this before Dave does.

## Logs to pull

Pull the connector-service and reverse-proxy logs for `POST /mcp/mysql` on **Oct 5, 11:00–14:00 UTC**, covering Dave's reconnect. For each request, list:

- JSON-RPC method (`initialize` vs `tools/call`)
- The `Mcp-Session-Id` sent, and the one returned by `initialize`
- HTTP status and response body
- Which instance or worker handled it

If `initialize` succeeds and the very next `tools/call` with that new id gets 400 from a different instance, the hypothesis above is confirmed. If `initialize` itself is rejected, the server is refusing new sessions.

Background and the full history are in *RA Connector Failures — Consolidated Analysis* (Sept 29).
