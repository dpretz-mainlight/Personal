# Local AI workspace — Qwen4 + OpenCode + Rental Advantage

Dave's private setup for running an AI model **locally on a MacBook Pro (M5 Pro, 64 GB)** and using
it with Main Light's **Rental Advantage** data — no cloud model, no company tokens.

**Start here → [docs/WALKTHROUGH.md](docs/WALKTHROUGH.md)** (step-by-step install, connect, first run).

| Piece | Choice |
|---|---|
| Model | **Qwen4-35B-A3B**, MLX 4-bit (~32 GB) |
| Model runner | **LM Studio** 0.4.31+ (local server on 127.0.0.1:1234) |
| Interface | **OpenCode** v2 (`opencode.jsonc`) — Pi / Oh-My-Pi optional (`pi/`) |
| RA connection | `ra-mcp/` read-only MCP server (Plan B) · Main Light's hosted connector (Plan A, off) |
| Email | `mail-mcp/` read + draft only (Mac Mail app) + read-only approval spreadsheets (walkthrough Part 11) |
| Reports | 18 ported report skills in `.opencode/skills/` |
| Artifacts | 35 backed up in `artifacts/`; live ones run via `tools/artifact_viewer.py` |
| Cloud fallback | Off. Optional personal Anthropic key via `/connect` (walkthrough Part 8) |

Quick start once installed:

```bash
cd ~/local-ai && opencode
```

No passwords, keys or query results are stored in this repo (see `.gitignore`).
