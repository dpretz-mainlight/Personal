# Pi / Oh-My-Pi (optional alternative to OpenCode)

`scripts/setup-mac.sh` copies these two files to `~/.pi/agent/` (filling in the repo path):

- `models.json` — tells Pi about the Qwen4 model in LM Studio.
- `mcp.json` — gives Pi the same read-only Rental Advantage connector. In Pi the tools are named
  `mcp__ra__mysql_query`, `mcp__ra__query_to_file`, etc.

Skills: Pi reads `.agents/skills/` in this repo, which points at the same skills OpenCode uses.
Instructions: Pi reads `AGENTS.md` here, just like OpenCode.

See docs/WALKTHROUGH.md, Appendix A, for install steps. Oh-My-Pi (`omp`) uses YAML instead:
`~/.omp/agent/models.yml` with the same fields as models.json.
