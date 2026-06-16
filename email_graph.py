#!/usr/bin/env python3
"""
Email Knowledge Graph — Email search & relationship graph with SQLite FTS5.

Parses Obsidian-markdown or .eml files exported from Outlook/Thunderbird,
builds a full-text searchable database, and exposes it via:
  - HTTP server with search UI (port 8100 by default)
  - MCP protocol (/mcp endpoint) for AI assistants
  - CLI for batch operations

No external dependencies — uses only Python stdlib + SQLite FTS5.
"""

import os, json, sqlite3, email, re
from email import policy
from email.parser import BytesParser
from pathlib import Path
from datetime import datetime
from http.server import HTTPServer, BaseHTTPRequestHandler
import urllib.parse
import sys
import threading
import html

# ============================================================
# CONFIGURATION — override via environment variables
# ============================================================
EMAIL_DIR = Path(os.environ.get("EMAIL_GRAPH_DIR", "emails"))
DATA_DIR = Path(os.environ.get("EMAIL_GRAPH_DATA", "data"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "emails.db"
MCP_PORT = int(os.environ.get("EMAIL_GRAPH_PORT", "8100"))

# ============================================================
# DATABASE
# ============================================================
def init_db():
    conn = sqlite3.connect(str(DB_PATH))
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=ON")

    conn.executescript("""
        CREATE TABLE IF NOT EXISTS emails (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            message_id TEXT UNIQUE,
            sender TEXT,
            sender_name TEXT,
            sender_email TEXT,
            recipients TEXT,
            cc TEXT,
            subject TEXT,
            date TEXT,
            date_ts INTEGER,
            body TEXT,
            body_text TEXT,
            file_path TEXT,
            ingested_at TEXT DEFAULT (datetime('now'))
        );

        CREATE VIRTUAL TABLE IF NOT EXISTS emails_fts
        USING fts5(sender, subject, body_text, content=emails, content_rowid=id);

        CREATE TABLE IF NOT EXISTS persons (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            email TEXT UNIQUE,
            domain TEXT
        );

        CREATE TABLE IF NOT EXISTS edges (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sender_email TEXT,
            recipient_email TEXT,
            email_id INTEGER,
            direction TEXT,  -- to, cc
            timestamp INTEGER,
            subject TEXT
        );

        CREATE INDEX IF NOT EXISTS idx_edges_sender ON edges(sender_email);
        CREATE INDEX IF NOT EXISTS idx_edges_recipient ON edges(recipient_email);
        CREATE INDEX IF NOT EXISTS idx_edges_email ON edges(email_id);
        CREATE INDEX IF NOT EXISTS idx_emails_date ON emails(date_ts);
        CREATE INDEX IF NOT EXISTS idx_emails_sender ON emails(sender);
    """)

    conn.commit()
    return conn


# ============================================================
# PARSING
# ============================================================
def parse_md_email(filepath):
    """Parse Obsidian-markdown email export with YAML frontmatter."""
    content = filepath.read_text("utf-8", errors="replace")

    metadata = {}
    body_start = 0
    if content.startswith("---"):
        end = content.find("---", 3)
        if end != -1:
            yaml_block = content[3:end].strip()
            for line in yaml_block.split("\n"):
                m = re.match(r'^(\w+):\s*(.*)', line)
                if m:
                    key = m.group(1)
                    val = m.group(2).strip().strip('"').strip("'")
                    metadata[key] = val
            body_start = end + 3

    body_raw = content[body_start:].strip()

    subject = ""
    m = re.search(r'^#\s+(.+)$', body_raw, re.MULTILINE)
    if m:
        subject = m.group(1).strip()

    recipients = ""
    cc = ""

    m_to = re.search(r'(?:Кому|To|Кому:):\s*(.+)', body_raw)
    if m_to:
        recipients = m_to.group(1).strip()
        recipients = re.sub(r';\s*$', '', recipients)

    m_cc = re.search(r'(?:Копия|Cc|Копия:):\s*(.+)', body_raw)
    if m_cc:
        cc = m_cc.group(1).strip()
        cc = re.sub(r';\s*$', '', cc)

    date_str = metadata.get("date", "")
    date_ts = 0
    if date_str:
        try:
            dt = datetime.fromisoformat(date_str)
            date_ts = int(dt.timestamp())
        except:
            date_ts = int(filepath.stat().st_mtime)
    else:
        date_ts = int(filepath.stat().st_mtime)

    sender = metadata.get("sender", "")
    sender_email = metadata.get("email", "")
    sender_name = sender

    body_lines = []
    skip_prefixes = ("**From:**", "**Date:**", "---", "# ")
    for line in body_raw.split("\n"):
        stripped = line.strip()
        if any(stripped.startswith(p) for p in skip_prefixes):
            continue
        if re.match(r'^(Кому|Копия|To|Cc|Тема):', stripped):
            continue
        body_lines.append(line)

    body_text = "\n".join(body_lines).strip()
    body_text = re.sub(r'\n{3,}', '\n\n', body_text)

    if not sender_email or sender_email.startswith("/O="):
        m = re.search(r'([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})', body_raw)
        if m:
            sender_email = m.group(1)

    return {
        "message_id": str(filepath),
        "sender": sender,
        "sender_name": sender_name or sender_email.split('@')[0],
        "sender_email": sender_email,
        "recipients": recipients,
        "cc": cc,
        "subject": subject[:500],
        "date": date_str,
        "date_ts": date_ts,
        "body": body_text[:100000] if body_text else "",
        "body_text": body_text[:50000] if body_text else "",
        "file_path": str(filepath)
    }


def parse_eml(filepath):
    """Parse standard .eml file."""
    with open(filepath, "rb") as f:
        msg = BytesParser(policy=policy.default).parse(f)

    subject = str(msg.get("subject", "") or "")
    sender = str(msg.get("from", "") or "")
    recipients = str(msg.get("to", "") or "")
    cc = str(msg.get("cc", "") or "")
    date_str = str(msg.get("date", "") or "")
    msg_id = str(msg.get("message-id", "") or str(filepath))

    date_ts = 0
    try:
        from email.utils import parsedate_to_datetime
        dt = parsedate_to_datetime(date_str)
        if dt:
            date_ts = int(dt.timestamp())
    except:
        date_ts = int(filepath.stat().st_mtime)

    body = ""
    body_text = ""

    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            if ctype == "text/plain":
                payload = part.get_content()
                body_text = str(payload) if payload else ""
                body = body_text
                break
        if not body_text:
            for part in msg.walk():
                ctype = part.get_content_type()
                if ctype == "text/html":
                    payload = part.get_content()
                    html_content = str(payload) if payload else ""
                    body = html_content
                    body_text = re.sub(r'<[^>]+>', '', html_content)
                    body_text = re.sub(r'\s+', ' ', body_text).strip()
                    break
    else:
        payload = msg.get_content()
        body = str(payload) if payload else ""
        body_text = body

    body_text = body_text[:50000] if body_text else ""

    sender_name, sender_email = parse_contact(sender)

    return {
        "message_id": msg_id,
        "sender": sender,
        "sender_name": sender_name,
        "sender_email": sender_email,
        "recipients": recipients,
        "cc": cc,
        "subject": subject[:500],
        "date": date_str,
        "date_ts": date_ts,
        "body": body[:100000] if body else "",
        "body_text": body_text,
        "file_path": str(filepath)
    }


def parse_contact(contact_str):
    """Parse 'Name <email@domain>' into (name, email)."""
    m = re.search(r'<?([^<>\s]+@[^<>\s]+)>?', contact_str)
    email_addr = m.group(1) if m else contact_str.strip()
    name = re.sub(r'\s*<[^>]+>', '', contact_str).strip()
    name = re.sub(r'^"|"$', '', name)
    if not name or name == email_addr:
        name = email_addr.split('@')[0]
    return name, email_addr


def extract_emails(text):
    """Extract all email addresses from a contacts string."""
    return re.findall(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', text)


# ============================================================
# INGESTION
# ============================================================
def ingest_emails(conn, force=False):
    cursor = conn.cursor()

    ingested = set()
    if not force:
        for row in cursor.execute("SELECT file_path FROM emails"):
            ingested.add(row[0])

    email_files = list(EMAIL_DIR.rglob("*.eml")) + list(EMAIL_DIR.rglob("*.md"))
    new_count = 0

    for filepath in email_files:
        if str(filepath) in ingested:
            continue

        if filepath.suffix.lower() == ".eml":
            email_data = parse_eml(filepath)
        else:
            try:
                first_line = filepath.read_text("utf-8", errors="replace")[:100]
                if "type: email" not in first_line and "type:mail" not in first_line:
                    continue
            except:
                continue
            email_data = parse_md_email(filepath)

        if not email_data["body_text"] and not email_data["subject"]:
            continue

        try:
            cursor.execute("""
                INSERT OR IGNORE INTO emails
                (message_id, sender, sender_name, sender_email, recipients, cc,
                 subject, date, date_ts, body, body_text, file_path)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """, (
                email_data["message_id"],
                email_data["sender"],
                email_data["sender_name"],
                email_data["sender_email"],
                email_data["recipients"],
                email_data["cc"],
                email_data["subject"],
                email_data["date"],
                email_data["date_ts"],
                email_data["body"],
                email_data["body_text"],
                email_data["file_path"]
            ))

            email_id = cursor.lastrowid
            if email_id:
                cursor.execute("""
                    INSERT INTO emails_fts(rowid, sender, subject, body_text)
                    VALUES (?,?,?,?)
                """, (email_id, email_data["sender"], email_data["subject"], email_data["body_text"]))

                if email_data["sender_email"]:
                    domain = email_data["sender_email"].split('@')[1] if '@' in email_data["sender_email"] else ""
                    cursor.execute("""
                        INSERT OR IGNORE INTO persons (name, email, domain) VALUES (?,?,?)
                    """, (email_data["sender_name"], email_data["sender_email"], domain))

                all_recipients = extract_emails(email_data["recipients"]) + extract_emails(email_data["cc"])
                for recip in set(all_recipients):
                    cursor.execute("""
                        INSERT INTO edges (sender_email, recipient_email, email_id, direction, timestamp, subject)
                        VALUES (?,?,?,?,?,?)
                    """, (
                        email_data["sender_email"], recip, email_id,
                        "cc" if recip in extract_emails(email_data["cc"]) else "to",
                        email_data["date_ts"], email_data["subject"]
                    ))

                    cursor.execute("""
                        INSERT OR IGNORE INTO persons (email, domain) VALUES (?,?)
                    """, (recip, recip.split('@')[1] if '@' in recip else ""))

            new_count += 1

            if new_count % 100 == 0:
                conn.commit()
                print(f"  Ingested: {new_count}")

        except Exception as e:
            print(f"  Error: {filepath.name}: {e}")

    conn.commit()
    return new_count


# ============================================================
# SEARCH
# ============================================================
def search_emails(conn, query, limit=10):
    cursor = conn.cursor()

    words = [w for w in query.split() if len(w) > 1]
    fts_query = ' OR '.join(f'"{w}"' for w in words)
    if not fts_query:
        fts_query = query

    try:
        cursor.execute("""
            SELECT e.id, e.subject, e.sender_name, e.sender_email, e.date,
                   snippet(emails_fts, 2, '[', ']', '...', 15)
            FROM emails_fts f
            JOIN emails e ON e.id = f.rowid
            WHERE emails_fts MATCH ?
            ORDER BY bm25(emails_fts)
            LIMIT ?
        """, (fts_query, limit))
    except sqlite3.OperationalError:
        cursor.execute("""
            SELECT e.id, e.subject, e.sender_name, e.sender_email, e.date, e.body_text
            FROM emails e
            WHERE e.subject LIKE ? OR e.body_text LIKE ?
            LIMIT ?
        """, (f'%{query}%', f'%{query}%', limit))

    return cursor.fetchall()


def search_by_person(conn, person_email):
    cursor = conn.cursor()
    cursor.execute("""
        SELECT e.id, e.subject, e.sender_name, e.date
        FROM emails e
        WHERE e.sender_email = ? OR e.recipients LIKE ?
        ORDER BY e.date_ts DESC LIMIT 20
    """, (person_email, f'%{person_email}%'))
    return cursor.fetchall()


def get_person_network(conn, person_email, depth=1):
    cursor = conn.cursor()
    cursor.execute("""
        SELECT sender_email, recipient_email, COUNT(*) as cnt
        FROM edges
        WHERE sender_email = ? OR recipient_email = ?
        GROUP BY sender_email, recipient_email
        ORDER BY cnt DESC LIMIT 30
    """, (person_email, person_email))
    return cursor.fetchall()


def get_stats(conn):
    emails_count = conn.execute("SELECT COUNT(*) FROM emails").fetchone()[0]
    persons_count = conn.execute("SELECT COUNT(*) FROM persons").fetchone()[0]
    edges_count = conn.execute("SELECT COUNT(*) FROM edges").fetchone()[0]
    return emails_count, persons_count, edges_count


# ============================================================
# MCP-COMPATIBLE HTTP SERVER
# ============================================================
SEARCH_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Email Knowledge Graph</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;background:#f5f5f5;color:#222;padding:16px;max-width:800px;margin:0 auto}
h1{font-size:1.3em;margin-bottom:12px;color:#555}
.search{display:flex;gap:6px;margin-bottom:16px}
.search input{flex:1;padding:10px 14px;border:1px solid #ddd;border-radius:8px;font-size:14px;outline:0}
.search input:focus{border-color:#6c8}
.search button{padding:10px 18px;background:#6c8;color:#fff;border:none;border-radius:8px;font-size:14px;cursor:pointer}
.search button:hover{background:#5b7}
.stats{font-size:12px;color:#999;margin-bottom:12px}
.card{background:#fff;border-radius:8px;padding:12px 14px;margin-bottom:8px;box-shadow:0 1px 3px rgba(0,0,0,.08)}
.card h3{font-size:14px;margin-bottom:4px;color:#333}
.card .meta{font-size:12px;color:#888;margin-bottom:6px}
.card .snippet{font-size:13px;color:#555;line-height:1.4}
.card .snippet em{background:#ffd;font-style:normal;padding:0 2px}
.person{display:inline-block;background:#e8f5e9;color:#388e3c;border-radius:4px;padding:2px 8px;font-size:11px;margin:2px;cursor:pointer}
.person:hover{background:#c8e6c9}
.empty{color:#999;text-align:center;padding:32px}
.footer{text-align:center;font-size:11px;color:#bbb;margin-top:24px}
</style>
</head>
<body>
<h1>&#x1F4E8; Email Knowledge Graph</h1>
<div class="search"><input id="q" placeholder="Search emails..." autofocus><button onclick="search()">Search</button></div>
<div id="stats" class="stats"></div>
<div id="results"></div>
<div class="footer">Email Knowledge Graph &mdash; SQLite FTS5 &mdash; MCP-enabled</div>
<script>
let allResults = [];
async function loadStats(){let r=await fetch('/stats');let d=await r.json();document.getElementById('stats').textContent='Emails: '+d.emails+' | Contacts: '+d.persons+' | Connections: '+d.edges}
async function search(){const q=document.getElementById('q').value.trim();if(!q)return;const r=await fetch('/search/'+encodeURIComponent(q));const d=await r.json();allResults=d.results||[];render()}
function render(){const el=document.getElementById('results');if(!allResults.length){el.innerHTML='<div class="empty">Nothing found</div>';return}
el.innerHTML=allResults.map(r=>'<div class="card"><h3>'+esc(r.subject)+'</h3><div class="meta">'+esc(r.from)+' &middot; '+esc(r.date)+'</div><div class="snippet">'+hl(r.snippet||'')+'</div></div>').join('')}
function esc(s){const d=document.createElement('div');d.textContent=s||'';return d.innerHTML}
function hl(s){return esc(s).replace(/\[([^\]]+)\]/g,'<em>$1</em>')}
document.getElementById('q').addEventListener('keydown',e=>{if(e.key==='Enter')search()});
loadStats();
</script>
</body>
</html>"""


class MCPHandler(BaseHTTPRequestHandler):
    conn = None

    def do_POST(self):
        length = int(self.headers.get("Content-Length", 0))
        body = self.rfile.read(length) if length else b"{}"
        data = json.loads(body) if body else {}

        path = urllib.parse.urlparse(self.path).path
        result = {"error": "unknown method"}

        try:
            if path == "/mcp":
                method = data.get("method", "")
                params = data.get("params", {})
                result = self.handle_mcp(method, params)
            else:
                result = self.handle_legacy(path, data)
        except Exception as e:
            result = {"error": str(e)}

        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(json.dumps(result, ensure_ascii=False, indent=2).encode())

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        result = {"error": "unknown"}

        try:
            if path in ("/", "/index.html"):
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(SEARCH_HTML.encode("utf-8"))
                return
            elif path == "/mcp/tools":
                result = {"tools": self.get_tools()}
            elif path == "/health":
                result = {"status": "ok"}
            elif path == "/stats":
                emails, persons, edges = get_stats(self.conn)
                result = {"emails": emails, "persons": persons, "edges": edges}
            elif path.startswith("/search/"):
                q = urllib.parse.unquote(path[8:])
                rows = search_emails(self.conn, q)
                result = {"results": [{
                    "id": r[0], "subject": r[1], "from": f"{r[2]} <{r[3]}>",
                    "date": r[4], "snippet": r[5][:200] if r[5] else ""
                } for r in rows]}
            elif path.startswith("/person/"):
                email = urllib.parse.unquote(path[8:])
                rows = get_person_network(self.conn, email)
                nodes = set()
                edges = []
                for s, r, c in rows:
                    nodes.add(s); nodes.add(r)
                    edges.append({"from": s, "to": r, "weight": c})
                result = {"nodes": list(nodes), "edges": edges}
        except Exception as e:
            result = {"error": str(e)}

        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(json.dumps(result, ensure_ascii=False, indent=2).encode())

    def handle_mcp(self, method, params):
        tools = self.get_tools()

        if method == "tools/list":
            return {"tools": tools}

        elif method == "tools/call":
            name = params.get("name", "")
            args = params.get("arguments", {})

            if name == "search_emails":
                rows = search_emails(self.conn, args.get("query", ""), args.get("limit", 10))
                return {"content": [{"type": "text", "text": json.dumps([{
                    "id": r[0], "subject": r[1], "from": f"{r[2]} <{r[3]}>",
                    "date": r[4], "snippet": r[5][:300] if r[5] else ""
                } for r in rows], ensure_ascii=False)}]}

            elif name == "get_person_network":
                rows = get_person_network(self.conn, args.get("email", ""))
                return {"content": [{"type": "text", "text": json.dumps([{
                    "from": r[0], "to": r[1], "count": r[2]
                } for r in rows], ensure_ascii=False)}]}

            elif name == "get_stats":
                emails, persons, edges = get_stats(self.conn)
                return {"content": [{"type": "text", "text": json.dumps(
                    {"emails": emails, "persons": persons, "edges": edges}
                )}]}

            return {"error": f"unknown tool: {name}"}

        return {"error": f"unknown method: {method}"}

    def get_tools(self):
        return [
            {
                "name": "search_emails",
                "description": "Full-text search across ingested emails",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "query": {"type": "string", "description": "search query"},
                        "limit": {"type": "integer", "default": 10}
                    },
                    "required": ["query"]
                }
            },
            {
                "name": "get_person_network",
                "description": "Get relationship graph for a person by email",
                "inputSchema": {
                    "type": "object",
                    "properties": {
                        "email": {"type": "string", "description": "email address"}
                    },
                    "required": ["email"]
                }
            },
            {
                "name": "get_stats",
                "description": "Database statistics",
                "inputSchema": {"type": "object", "properties": {}}
            }
        ]

    def handle_legacy(self, path, data):
        if path == "/remember":
            text = data.get("text", "")
            dataset = data.get("dataset", "default")
            conn = self.conn
            conn.execute("INSERT INTO emails (subject, body_text) VALUES (?,?)",
                         (f"manual: {text[:50]}", text))
            conn.commit()
            return {"status": "ok", "id": conn.lastrowid}

        elif path == "/recall":
            rows = search_emails(self.conn, data.get("query", ""))
            return {"results": [{"subject": r[1], "from": r[2], "snippet": r[5][:200]} for r in rows]}

        return {"error": "unknown endpoint"}

    def log_message(self, format, *args):
        pass


def run_server(conn, port=MCP_PORT):
    MCPHandler.conn = conn
    server = HTTPServer(("0.0.0.0", port), MCPHandler)
    print(f"MCP server running on port {port}")
    print(f"  API:     http://localhost:{port}/mcp")
    print(f"  Search:  http://localhost:{port}/search/<query>")
    print(f"  Graph:   http://localhost:{port}/person/<email>")
    print(f"  Stats:   http://localhost:{port}/stats")
    print(f"  UI:      http://localhost:{port}/")
    server.serve_forever()


# ============================================================
# STDIO MCP TRANSPORT (for opencode --type stdio)
# ============================================================
def handle_mcp_stdio(conn):
    import sys

    def read_msg():
        length = 0
        while True:
            line = sys.stdin.buffer.readline()
            if not line:
                return None
            if line.strip() == b"":
                break
            if line.lower().startswith(b"content-length:"):
                length = int(line.split(b":")[1].strip())
        if length == 0:
            return None
        raw = sys.stdin.buffer.read(length)
        return json.loads(raw.decode("utf-8"))

    def send_msg(data):
        payload = json.dumps(data, ensure_ascii=False)
        raw = payload.encode("utf-8")
        sys.stdout.buffer.write(f"Content-Length: {len(raw)}\r\n\r\n".encode())
        sys.stdout.buffer.write(raw)
        sys.stdout.buffer.flush()

    send_msg({"jsonrpc": "2.0", "result": {"serverInfo": {"name": "email-knowledge-graph"}}, "id": 0})

    while True:
        msg = read_msg()
        if msg is None:
            break

        msg_id = msg.get("id")
        method = msg.get("method", "")
        params = msg.get("params", {})

        if method == "tools/list":
            send_msg({"jsonrpc": "2.0", "result": {"tools": MCPHandler.get_tools(None)}, "id": msg_id})

        elif method == "tools/call":
            name = params.get("name", "")
            args = params.get("arguments", {})
            result = {"error": f"unknown tool: {name}"}

            if name == "search_emails":
                rows = search_emails(conn, args.get("query", ""), args.get("limit", 10))
                result = {"content": [{"type": "text", "text": json.dumps([{
                    "id": r[0], "subject": r[1], "from": f"{r[2]} <{r[3]}>",
                    "date": r[4], "snippet": r[5][:300] if r[5] else ""
                } for r in rows], ensure_ascii=False)}]}

            elif name == "get_person_network":
                rows = get_person_network(conn, args.get("email", ""))
                result = {"content": [{"type": "text", "text": json.dumps([{
                    "from": r[0], "to": r[1], "count": r[2]
                } for r in rows], ensure_ascii=False)}]}

            elif name == "get_stats":
                emails, persons, edges = get_stats(conn)
                result = {"content": [{"type": "text", "text": json.dumps(
                    {"emails": emails, "persons": persons, "edges": edges}
                )}]}

            send_msg({"jsonrpc": "2.0", "result": result, "id": msg_id})

        else:
            send_msg({"jsonrpc": "2.0", "result": {}, "id": msg_id})


# ============================================================
# CLI
# ============================================================
def print_results(rows, title):
    print(f"\n=== {title} ===")
    for r in rows:
        print(f"  [{r[3]}] {r[1]}")
        print(f"       {r[2]}")


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Email Knowledge Graph — search + graph + MCP")
    parser.add_argument("--ingest", action="store_true", help="Ingest emails from EMAIL_DIR")
    parser.add_argument("--force", action="store_true", help="Re-index all emails")
    parser.add_argument("--search", type=str, help="Search emails by query")
    parser.add_argument("--person", type=str, help="Get relationship graph for person")
    parser.add_argument("--stats", action="store_true", help="Show database statistics")
    parser.add_argument("--serve", action="store_true", help="Start HTTP MCP server")
    parser.add_argument("--stdio", action="store_true", help="Start stdio MCP server (for opencode)")
    parser.add_argument("--port", type=int, default=MCP_PORT, help="Server port")

    args = parser.parse_args()

    conn = init_db()

    if args.stdio:
        handle_mcp_stdio(conn)
    elif args.ingest:
        print(f"Ingesting emails from {EMAIL_DIR}...")
        count = ingest_emails(conn, force=args.force)
        emails, persons, edges = get_stats(conn)
        print(f"\nNew emails: {count}")
        print(f"Total: {emails} emails, {persons} contacts, {edges} connections")

    elif args.search:
        rows = search_emails(conn, args.search)
        print_results(rows, f"Search: {args.search}")

    elif args.person:
        rows = get_person_network(conn, args.person)
        print(f"\nConnections for {args.person}:")
        for s, r, c in rows:
            print(f"  {s}  \u2194  {r}  ({c} messages)")

    elif args.stats:
        emails, persons, edges = get_stats(conn)
        print(f"\nStatistics:")
        print(f"  Emails:      {emails}")
        print(f"  Contacts:    {persons}")
        print(f"  Connections: {edges}")

    elif args.serve:
        run_server(conn, port=args.port)

    else:
        parser.print_help()

    conn.close()
