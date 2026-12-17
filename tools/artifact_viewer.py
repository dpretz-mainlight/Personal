# /// script
# requires-python = ">=3.10"
# dependencies = ["pymysql>=1.1"]
# ///
"""
Local artifact viewer — opens Dave's backed-up claude.ai artifacts (artifacts/) in a normal
browser on this Mac, with live Rental Advantage data and no claude.ai involved.

How it works: the saved pages call `window.claude.use("mcp").callTool("Rental Advantage DB",
"mysql_query", {query})`. This server injects a small stand-in for `window.claude`
(tools/artifact_shim.js) into every page and answers those queries itself, read-only, using the
same database login as the ra-mcp connector (~/.config/ra-mcp/ra.env + Keychain).

Run:   uv run tools/artifact_viewer.py            then open http://127.0.0.1:8765
Stop:  Ctrl+C
Only listens on 127.0.0.1 (this Mac). Nothing is sent to the internet except the chart / Excel
libraries some pages load from cdnjs.cloudflare.com.
"""
from __future__ import annotations

import html
import json
import sys
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ART = ROOT / "artifacts"
SHIM = (Path(__file__).resolve().parent / "artifact_shim.js").read_text()
sys.path.insert(0, str(ROOT / "ra-mcp"))
import ra_mcp  # noqa: E402  (reuses the read-only guard + DB connection)

PORT = 8765
MAX_ROWS = 100_000


def index_page() -> bytes:
    rows = []
    for d in sorted(p for p in ART.iterdir() if p.is_dir()):
        meta = {}
        if (d / "meta.json").exists():
            meta = json.loads((d / "meta.json").read_text())
        title = html.escape(meta.get("title", d.name))
        if (d / "index.html").exists():
            link = f'<a href="/{d.name}/index.html">{title}</a>'
        else:
            link = f'{title} <small>(document — open the files in the folder)</small>'
        rows.append(f"<li>{link} <small>{html.escape(meta.get('updated_at', '')[:10])}</small></li>")
    return f"""<!doctype html><meta charset="utf-8"><title>Local artifacts</title>
<style>body{{font:15px -apple-system,system-ui,sans-serif;max-width:760px;margin:40px auto;padding:0 16px;color:#1d1d1f}}
li{{margin:6px 0}} small{{color:#888}} code{{background:#f2f2f2;padding:2px 4px;border-radius:4px}}</style>
<h1>Dave's artifacts — running locally</h1>
<p>Live Rental Advantage data comes straight from the database (read-only).
Settings that pages save are kept in this browser only. See <code>artifacts/INVENTORY.md</code>
for what works locally.</p><ul>{''.join(rows)}</ul>""".encode()


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=str(ART), **kw)

    def log_message(self, fmt, *args):  # quieter console
        if "/__ra/" in (args[0] if args else ""):
            return
        sys.stderr.write("  " + (fmt % args) + "\n")

    def _bytes(self, code: int, body: bytes, ctype: str):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        path = self.path.split("?", 1)[0]
        if path in ("/", "/index.html"):
            return self._bytes(200, index_page(), "text/html; charset=utf-8")
        if path == "/__shim.js":
            return self._bytes(200, SHIM.encode(), "application/javascript")
        if path.endswith(".html"):
            f = (ART / path.lstrip("/")).resolve()
            if ART in f.parents and f.exists():
                text = f.read_text(encoding="utf-8", errors="replace")
                tag = '<script src="/__shim.js"></script>'
                low = text[:5000].lower()
                i = low.find("<head")
                if i != -1:
                    j = text.find(">", i) + 1
                    text = text[:j] + tag + text[j:]
                else:
                    text = tag + text
                return self._bytes(200, text.encode("utf-8"), "text/html; charset=utf-8")
        return super().do_GET()

    def do_POST(self):
        if self.path != "/__ra/query":
            return self._bytes(404, b"{}", "application/json")
        # Only accept calls from pages served by this viewer
        origin = self.headers.get("Origin", "")
        if origin and origin not in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}", "null"):
            return self._bytes(403, b'{"error":"forbidden origin"}', "application/json")
        try:
            body = json.loads(self.rfile.read(int(self.headers.get("Content-Length", 0))) or b"{}")
            columns, rows, truncated = ra_mcp.run_query(body.get("query", ""), MAX_ROWS)
            out = {"columns": columns, "rows": rows, "rowCount": len(rows)}
            if truncated:
                out["truncated"] = True
        except Exception as e:  # send the error back to the page
            out = {"error": str(e)}
        return self._bytes(200, json.dumps(out).encode(), "application/json")


def main():
    if not ART.exists():
        sys.exit("artifacts/ folder not found")
    srv = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    print(f"Local artifact viewer running:  http://127.0.0.1:{PORT}   (Ctrl+C to stop)")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
