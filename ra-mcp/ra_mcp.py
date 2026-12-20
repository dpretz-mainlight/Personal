# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "mcp>=1.2",
#   "pymysql>=1.1",
# ]
# ///
"""
Rental Advantage (RA) read-only MCP server — local "Plan B" connector.

Lets a local model (via OpenCode, Pi, or any MCP client) query the RA MySQL
database READ-ONLY, the same way the claude.ai "Rental Advantage DB" connector does.

Tools exposed (names mirror the claude.ai connector so the ported skills work as-is):
  mysql_query(query)                      -> rows inline (capped), same JSON shape as the connector
  query_to_file(query, filename, ...)     -> runs the query and writes ALL rows to a file;
                                             returns the path + a 5-row preview (use for reports)
  list_tables(like)                       -> table names + approx row counts
  describe_table(table)                   -> column names and types

Safety layers (defense in depth):
  1. Use a MySQL account that only has SELECT grants (ask Ben / IT for one).
  2. This server only accepts a single SELECT / SHOW / DESCRIBE / EXPLAIN / WITH statement.
  3. Every session is set to READ ONLY with a query timeout.

Credentials are never stored in this repo. They come from (first match wins):
  - environment variables  RA_DB_HOST, RA_DB_PORT, RA_DB_NAME, RA_DB_USER, RA_DB_PASSWORD
  - the file ~/.config/ra-mcp/ra.env  (KEY=VALUE lines, chmod 600)
  - for the password only: macOS Keychain item  service "ra-mcp", account = RA_DB_USER

Run:  uv run ra_mcp.py           (uv installs the two dependencies automatically)
Test: uv run ra_mcp.py --selftest
"""
from __future__ import annotations

import csv
import datetime as dt
import decimal
import json
import os
import re
import subprocess
import sys
from pathlib import Path

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

CONFIG_FILE = Path(os.path.expanduser("~/.config/ra-mcp/ra.env"))


def _load_env_file(path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if path.exists():
        for line in path.read_text().splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            values[k.strip()] = v.strip().strip('"').strip("'")
    return values


_FILE_CFG = _load_env_file(CONFIG_FILE)


def cfg(key: str, default: str | None = None) -> str | None:
    return os.environ.get(key) or _FILE_CFG.get(key) or default


def _keychain_password(user: str) -> str | None:
    if sys.platform != "darwin" or not user:
        return None
    try:
        out = subprocess.run(
            ["security", "find-generic-password", "-s", "ra-mcp", "-a", user, "-w"],
            capture_output=True, text=True, timeout=10,
        )
        return out.stdout.strip() or None if out.returncode == 0 else None
    except Exception:
        return None


DB_HOST = cfg("RA_DB_HOST", "127.0.0.1")
DB_PORT = int(cfg("RA_DB_PORT", "3306"))
DB_NAME = cfg("RA_DB_NAME", "mlidb")
DB_USER = cfg("RA_DB_USER", "")
DB_SSL = (cfg("RA_DB_SSL", "auto") or "auto").lower()          # auto | true | false
MAX_INLINE_ROWS = int(cfg("RA_MAX_INLINE_ROWS", "200"))      # rows returned straight to the model
MAX_FILE_ROWS = int(cfg("RA_MAX_FILE_ROWS", "500000"))       # hard cap for query_to_file
QUERY_TIMEOUT_MS = int(cfg("RA_QUERY_TIMEOUT_MS", "120000"))  # 2 minutes
EXPORT_DIR = Path(os.path.expanduser(cfg("RA_EXPORT_DIR", "~/Desktop/Claude/data")))


def _password() -> str:
    return cfg("RA_DB_PASSWORD") or _keychain_password(DB_USER) or ""


# ---------------------------------------------------------------------------
# Read-only SQL guard
# ---------------------------------------------------------------------------

ALLOWED_FIRST_WORDS = {"select", "show", "describe", "desc", "explain", "with"}
FORBIDDEN_PATTERNS = [
    r"\binto\s+outfile\b", r"\binto\s+dumpfile\b", r"\bfor\s+update\b",
    r"\block\s+in\s+share\s+mode\b", r"\bload_file\s*\(", r"\bsleep\s*\(",
    r"\bbenchmark\s*\(", r"\bget_lock\s*\(",
    r"\b(insert|update|delete|replace|drop|alter|create|truncate|rename|grant|revoke|"
    r"call|handler|load|lock|unlock|set|use|kill|flush|reset|purge|install|uninstall)\b\s",
]


def _strip_sql_comments_and_strings(sql: str) -> str:
    """Remove comments and quoted strings so keyword checks don't trip on data values."""
    sql = re.sub(r"/\*.*?\*/", " ", sql, flags=re.S)
    sql = re.sub(r"(--[^\n]*|#[^\n]*)", " ", sql)
    sql = re.sub(r"'(?:\\.|''|[^'\\])*'", "''", sql)
    sql = re.sub(r'"(?:\\.|""|[^"\\])*"', '""', sql)
    sql = re.sub(r"`[^`]*`", "``", sql)
    return sql


def check_read_only(sql: str) -> str:
    """Return the cleaned query or raise ValueError if it is not a single read-only statement."""
    if not sql or not sql.strip():
        raise ValueError("Empty query.")
    query = sql.strip().rstrip(";").strip()
    bare = _strip_sql_comments_and_strings(query)
    if ";" in bare:
        raise ValueError("Only one statement per call is allowed (remove the extra ';').")
    first = bare.strip().split(None, 1)[0].lower() if bare.strip() else ""
    if first not in ALLOWED_FIRST_WORDS:
        raise ValueError(
            f"Read-only connector: statements must start with SELECT, SHOW, DESCRIBE, EXPLAIN "
            f"or WITH (got '{first.upper()}')."
        )
    low = bare.lower()
    # 'set' / 'replace' etc. are legitimate inside SELECT as functions or column names only
    # when followed by '(' or used as identifiers; our regex requires a following space.
    for pat in FORBIDDEN_PATTERNS:
        m = re.search(pat, low)
        if m:
            word = m.group(0).strip()
            # allow REPLACE(...) the string function and column names like `is_lock`
            if word.startswith("replace") and re.search(r"\breplace\s*\(", low):
                continue
            raise ValueError(f"Read-only connector: '{word}' is not allowed.")
    return query


# ---------------------------------------------------------------------------
# Database access
# ---------------------------------------------------------------------------

def _connect():
    import pymysql
    import pymysql.cursors

    if not DB_USER:
        raise RuntimeError(
            "RA database user is not configured. Put RA_DB_HOST, RA_DB_USER etc. in "
            f"{CONFIG_FILE} (see docs/WALKTHROUGH.md, Part 5)."
        )
    if "://" in DB_HOST or "/" in DB_HOST or "\\" in DB_HOST:
        raise RuntimeError(
            f"RA_DB_HOST in {CONFIG_FILE} is '{DB_HOST}', which looks like a web address. "
            "It must be the MySQL database server's bare host name or IP address from IT "
            "(for example db.example.com or 10.0.0.5): no https://, no slashes, no path. "
            "The RA website address is not the database server."
        )
    kwargs = dict(
        host=DB_HOST, port=DB_PORT, user=DB_USER, password=_password(), database=DB_NAME,
        charset="utf8mb4", cursorclass=pymysql.cursors.DictCursor,
        connect_timeout=15, read_timeout=max(30, QUERY_TIMEOUT_MS // 1000 + 15),
        autocommit=True,
    )
    if DB_SSL == "true":
        kwargs["ssl"] = {"ssl": {}}
    conn = pymysql.connect(**kwargs)
    with conn.cursor() as cur:
        try:
            cur.execute("SET SESSION TRANSACTION READ ONLY")
        except Exception:
            pass
        try:
            cur.execute(f"SET SESSION MAX_EXECUTION_TIME = {int(QUERY_TIMEOUT_MS)}")
        except Exception:
            pass  # MariaDB / older MySQL: ignore
    return conn


def _to_json_value(v):
    """Match the claude.ai connector's output: decimals as strings, datetimes as ISO-8601 'Z'."""
    if v is None:
        return None
    if isinstance(v, decimal.Decimal):
        return str(v)
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%dT%H:%M:%S.") + f"{v.microsecond // 1000:03d}Z"
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%dT00:00:00.000Z")
    if isinstance(v, dt.timedelta):  # MySQL TIME columns
        total = int(v.total_seconds())
        sign = "-" if total < 0 else ""
        total = abs(total)
        return f"{sign}{total // 3600:02d}:{(total % 3600) // 60:02d}:{total % 60:02d}"
    if isinstance(v, (bytes, bytearray)):
        try:
            return v.decode("utf-8")
        except UnicodeDecodeError:
            return v.hex()
    if isinstance(v, set):
        return ",".join(sorted(v))
    return v


def run_query(sql: str, max_rows: int) -> tuple[list[str], list[dict], bool]:
    query = check_read_only(sql)
    conn = _connect()
    try:
        with conn.cursor() as cur:
            cur.execute(query)
            columns = [d[0] for d in (cur.description or [])]
            rows = cur.fetchmany(max_rows + 1)
            truncated = len(rows) > max_rows
            rows = rows[:max_rows]
    finally:
        conn.close()
    clean = [{k: _to_json_value(v) for k, v in r.items()} for r in rows]
    return columns, clean, truncated


# ---------------------------------------------------------------------------
# MCP server
# ---------------------------------------------------------------------------

def build_server():
    try:  # MCP Python SDK 2.x
        from mcp.server.mcpserver import MCPServer as _Server
    except ImportError:  # MCP Python SDK 1.x
        from mcp.server.fastmcp import FastMCP as _Server

    mcp = _Server(
        "rental-advantage",
        instructions=(
            "Read-only access to Main Light's Rental Advantage (RA) MySQL database (schema mlidb; "
            "all tables are prefixed mli_). Use mysql_query for quick lookups (results are capped). "
            "Use query_to_file whenever a report needs more than a few dozen rows; it saves every "
            "row to a JSON/CSV file and returns the path. Never try to modify data."
        ),
    )

    @mcp.tool()
    def mysql_query(query: str) -> str:
        """Execute a read-only SQL query against the Rental Advantage database. Supports SELECT,
        SHOW, DESCRIBE, EXPLAIN and WITH. All tables are prefixed with mli_ (e.g. mli_orders).
        Returns JSON {columns, rows, rowCount}. Results are capped; if 'truncated' is true, use
        query_to_file instead to get every row."""
        try:
            columns, rows, truncated = run_query(query, MAX_INLINE_ROWS)
        except Exception as e:  # report errors to the model in plain text
            return json.dumps({"error": str(e)})
        out = {"columns": columns, "rows": rows, "rowCount": len(rows)}
        if truncated:
            out["truncated"] = True
            out["note"] = (
                f"Only the first {MAX_INLINE_ROWS} rows are shown. Re-run with query_to_file to "
                "save the full result to a file for a report."
            )
        return json.dumps(out, ensure_ascii=False)

    @mcp.tool()
    def query_to_file(query: str, filename: str, format: str = "json",
                      first_row_only: bool = False) -> str:
        """Run a read-only SQL query and save ALL rows to a file (for reports / build_report.py
        scripts). format: 'json' (a plain JSON array of row objects — what the report scripts
        expect) or 'csv'. first_row_only=true saves just the first row as a single JSON object
        (for scripts that take one item). filename: a plain file name like 'aging_rows.json'
        (saved in the RA export folder) or an absolute path. Returns the saved path, row count,
        column names and a 5-row preview."""
        try:
            columns, rows, truncated = run_query(query, MAX_FILE_ROWS)
            path = Path(os.path.expanduser(filename))
            if not path.is_absolute():
                path = EXPORT_DIR / path.name
            path.parent.mkdir(parents=True, exist_ok=True)
            fmt = (format or "json").lower()
            if fmt == "csv":
                with path.open("w", newline="", encoding="utf-8") as fh:
                    w = csv.DictWriter(fh, fieldnames=columns)
                    w.writeheader()
                    w.writerows(rows)
            else:
                payload = (rows[0] if rows else {}) if first_row_only else rows
                path.write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")
        except Exception as e:
            return json.dumps({"error": str(e)})
        return json.dumps({
            "saved_to": str(path),
            "rowCount": len(rows),
            "truncated": truncated,
            "columns": columns,
            "preview": rows[:5],
        }, ensure_ascii=False)

    @mcp.tool()
    def list_tables(like: str = "") -> str:
        """List RA tables (optionally filtered, e.g. like='order') with approximate row counts."""
        pattern = f"%{like}%" if like else "%"
        sql = (
            "SELECT table_name AS table_name, table_rows AS approx_rows "
            "FROM information_schema.tables WHERE table_schema = DATABASE() "
            f"AND table_name LIKE '{pattern.replace(chr(39), '')}' ORDER BY table_name"
        )
        try:
            columns, rows, _ = run_query(sql, 1000)
        except Exception as e:
            return json.dumps({"error": str(e)})
        return json.dumps({"tables": rows}, ensure_ascii=False)

    @mcp.tool()
    def describe_table(table: str) -> str:
        """Show the columns (name, type, key) of one RA table, e.g. 'mli_orders'."""
        name = re.sub(r"[^A-Za-z0-9_]", "", table)
        sql = (
            "SELECT column_name, column_type, column_key FROM information_schema.columns "
            f"WHERE table_schema = DATABASE() AND table_name = '{name}' ORDER BY ordinal_position"
        )
        try:
            columns, rows, _ = run_query(sql, 1000)
        except Exception as e:
            return json.dumps({"error": str(e)})
        return json.dumps({"table": name, "columns": rows}, ensure_ascii=False)

    return mcp


# ---------------------------------------------------------------------------
# Self-test (no database needed for the guard tests)
# ---------------------------------------------------------------------------

def _selftest() -> int:
    ok_queries = [
        "SELECT * FROM mli_orders LIMIT 1",
        "  select id from mli_items where title like '%drop table%';",
        "WITH x AS (SELECT 1) SELECT * FROM x",
        "SHOW TABLES",
        "DESCRIBE mli_orders",
        "SELECT REPLACE(title,'a','b') FROM mli_items",
        "SELECT is_lock_flag, updated_at FROM t",
    ]
    bad_queries = [
        "DELETE FROM mli_orders",
        "UPDATE mli_orders SET name='x'",
        "SELECT 1; DROP TABLE mli_orders",
        "SELECT * FROM mli_orders INTO OUTFILE '/tmp/x'",
        "SELECT * FROM mli_orders FOR UPDATE",
        "SET GLOBAL read_only=0",
        "SELECT SLEEP(100)",
        "",
    ]
    failures = 0
    for q in ok_queries:
        try:
            check_read_only(q)
        except ValueError as e:
            failures += 1
            print(f"FAIL (should allow): {q!r}: {e}")
    for q in bad_queries:
        try:
            check_read_only(q)
            failures += 1
            print(f"FAIL (should block): {q!r}")
        except ValueError:
            pass
    assert _to_json_value(decimal.Decimal("17.40")) == "17.40"
    assert _to_json_value(dt.datetime(2012, 12, 17, 11, 16, 44)) == "2012-12-17T11:16:44.000Z"
    assert _to_json_value(dt.date(2012, 12, 17)) == "2012-12-17T00:00:00.000Z"
    print("guard self-test:", "PASSED" if failures == 0 else f"{failures} FAILURE(S)")
    if "--db" in sys.argv:
        cols, rows, _ = run_query("SELECT COUNT(*) AS items FROM mli_items", 1)
        print("database connection: OK —", rows[0])
    return 1 if failures else 0


if __name__ == "__main__":
    if "--selftest" in sys.argv:
        sys.exit(_selftest())
    build_server().run()  # stdio transport
