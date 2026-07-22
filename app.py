"""
SRL Time Tracker — a tiny self-regulated-learning companion.

Three phases of Zimmerman's SRL cycle, three screens:
  - Track   (Performance / monitoring): a timer that records sessions
  - Reflect (Self-reflection): planned-vs-actual + a short memory note, each week
  - Plan    (Forethought): set target minutes per category for the coming week

This whole app uses ONLY Python's standard library — nothing to install.
Run it with:   python3 app.py
Then open:      http://localhost:8765

Data lives on YOUR computer in the ./data folder:
  - data/srl.db                  (the database — the source of truth)
  - data/mastered-time-log.xlsx  (a fresh Excel export, rewritten on every save)
"""

import http.server
import socketserver
import socket
import sqlite3
import json
import os
import zipfile
import datetime
from urllib.parse import urlparse, parse_qs

# ---------------------------------------------------------------------------
# Paths and configuration
# ---------------------------------------------------------------------------
HERE = os.path.dirname(os.path.abspath(__file__))

# Two settings can be overridden by environment variables so the exact same code
# runs unchanged in a Docker container on a NAS or server. If the variables
# aren't set (which is the case when you just type `python3 app.py`), the
# defaults below apply and nothing changes.
#   SRL_DATA_DIR — where srl.db and the Excel export live   (default: ./data)
#   PORT         — which port to listen on                  (default: 8765)
DATA_DIR = os.environ.get("SRL_DATA_DIR") or os.path.join(HERE, "data")
DB_PATH = os.path.join(DATA_DIR, "srl.db")
XLSX_PATH = os.path.join(DATA_DIR, "mastered-time-log.xlsx")
INDEX_PATH = os.path.join(HERE, "index.html")
# an uncommon default port, chosen so it rarely clashes with other local dev servers
PORT = int(os.environ.get("PORT") or 8765)

# A starting set of categories — feel free to change these. You can add more
# from the app's Plan screen at any time.
DEFAULT_CATEGORIES = [
    "Journaling",
    "Mind mapping",
    "Learning with AI",
    "Building and maintaining Agents",
    "Reading / literature",
    "Writing / synthesis",
    "Learning to code",
    "Journaling with AI",
    "Active imagination",
]

# ---------------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------------
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = get_db()
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS categories (
            name TEXT PRIMARY KEY,
            sort INTEGER,
            active INTEGER DEFAULT 1
        )""")
    c.execute("""
        CREATE TABLE IF NOT EXISTS sessions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category TEXT,
            start_iso TEXT,
            end_iso TEXT,
            duration_sec INTEGER,
            intention TEXT,
            note TEXT,
            local_date TEXT,
            iso_week TEXT,
            created_at TEXT
        )""")
    c.execute("""
        CREATE TABLE IF NOT EXISTS plans (
            iso_week TEXT,
            category TEXT,
            target_min INTEGER,
            PRIMARY KEY (iso_week, category)
        )""")
    c.execute("""
        CREATE TABLE IF NOT EXISTS reflections (
            iso_week TEXT PRIMARY KEY,
            note TEXT,
            updated_at TEXT
        )""")
    # Seed default categories only the first time.
    existing = c.execute("SELECT COUNT(*) FROM categories").fetchone()[0]
    if existing == 0:
        for i, name in enumerate(DEFAULT_CATEGORIES):
            c.execute("INSERT INTO categories (name, sort, active) VALUES (?,?,1)", (name, i))
    conn.commit()
    conn.close()


# ---------------------------------------------------------------------------
# Minimal .xlsx writer (no external libraries)
# An .xlsx file is just a ZIP of XML files. We build the few required parts.
# ---------------------------------------------------------------------------
def _xml_escape(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _col_letter(idx):
    # 0 -> A, 1 -> B, ... 26 -> AA
    letters = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _sheet_xml(headers, rows):
    """Build one worksheet's XML from a header row + data rows."""
    sheet_rows = []
    for r_i, row in enumerate([headers] + rows):
        cells = []
        for c_i, value in enumerate(row):
            ref = f"{_col_letter(c_i)}{r_i + 1}"
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cells.append(f'<c r="{ref}"><v>{value}</v></c>')
            else:
                cells.append(
                    f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">'
                    f'{_xml_escape(value)}</t></is></c>'
                )
        sheet_rows.append(f'<row r="{r_i + 1}">{"".join(cells)}</row>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(sheet_rows)}</sheetData></worksheet>'
    )


def write_workbook(path, sheets):
    """sheets: list of (name, headers, rows). Writes a multi-sheet .xlsx."""
    overrides, wb_sheets, wb_rels = [], [], []
    for i, (name, _headers, _rows) in enumerate(sheets, start=1):
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        wb_sheets.append(f'<sheet name="{_xml_escape(name)}" sheetId="{i}" r:id="rId{i}"/>')
        wb_rels.append(
            f'<Relationship Id="rId{i}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>')

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + "".join(overrides) + '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{"".join(wb_sheets)}</sheets></workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels) + '</Relationships>'
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        for i, (_name, headers, rows) in enumerate(sheets, start=1):
            z.writestr(f"xl/worksheets/sheet{i}.xml", _sheet_xml(headers, rows))


def _week_start(iso_week):
    """'2026-W25' -> '2026-06-15' (the Monday). Blank on any parse problem."""
    try:
        year, wk = int(iso_week[:4]), int(iso_week[6:])
        return datetime.date.fromisocalendar(year, wk, 1).isoformat()
    except Exception:
        return ""


def _status(planned, actual):
    if planned > 0 and actual >= planned:
        return "On/over target"
    if planned > 0 and 0 < actual < planned:
        return "Under target"
    if planned > 0 and actual == 0:
        return "Missed (no time logged)"
    if planned == 0 and actual > 0:
        return "Unplanned time"
    return ""


def regenerate_xlsx():
    """Rewrite the master Excel workbook from the database.
    Sheet 1 'Sessions' = raw log. Sheet 2 'Weekly Plan vs Actual' = tidy,
    one row per week x category, built for easy machine + human reading."""
    conn = get_db()
    sess = conn.execute(
        "SELECT local_date, iso_week, category, start_iso, end_iso, "
        "duration_sec, intention, note FROM sessions ORDER BY start_iso").fetchall()
    plan_rows = conn.execute("SELECT iso_week, category, target_min FROM plans").fetchall()
    act_rows = conn.execute(
        "SELECT iso_week, category, SUM(duration_sec) AS s FROM sessions "
        "GROUP BY iso_week, category").fetchall()
    note_rows = conn.execute("SELECT iso_week, note FROM reflections").fetchall()
    cat_order = [r["name"] for r in conn.execute(
        "SELECT name FROM categories ORDER BY sort, name")]
    conn.close()

    # --- Sheet 1: raw session log ---
    log_headers = ["Date", "ISO Week", "Category", "Start", "End",
                   "Duration (min)", "Intention", "Note"]
    log_rows = [[
        r["local_date"] or "", r["iso_week"] or "", r["category"] or "",
        r["start_iso"] or "", r["end_iso"] or "",
        round((r["duration_sec"] or 0) / 60, 1),
        r["intention"] or "", r["note"] or "",
    ] for r in sess]

    # --- Sheet 2: planned vs actual, tidy long format ---
    planned = {(r["iso_week"], r["category"]): int(r["target_min"] or 0) for r in plan_rows}
    actual = {(r["iso_week"], r["category"]): round((r["s"] or 0) / 60) for r in act_rows}
    notes = {r["iso_week"]: (r["note"] or "") for r in note_rows}

    weeks = sorted({w for (w, _c) in planned} | {w for (w, _c) in actual})
    cmp_headers = ["ISO Week", "Week Start (Mon)", "Category", "Planned (min)",
                   "Actual (min)", "Delta (min)", "Achieved (%)", "Status", "Weekly note"]
    cmp_rows = []
    for w in weeks:
        cats_here = [c for c in cat_order if (w, c) in planned or (w, c) in actual]
        extra = [c for (ww, c) in list(planned) + list(actual)
                 if ww == w and c not in cats_here]
        tot_p = tot_a = 0
        for c in cats_here + list(dict.fromkeys(extra)):
            p = planned.get((w, c), 0)
            a = actual.get((w, c), 0)
            tot_p += p
            tot_a += a
            cmp_rows.append([
                w, _week_start(w), c, p, a, a - p,
                (round(100 * a / p) if p > 0 else ""),
                _status(p, a), notes.get(w, ""),
            ])
        # One totals row per week. Marked "ALL (week total)" in the Category
        # column so an agent can filter it in or out with a single test.
        cmp_rows.append([
            w, _week_start(w), "ALL (week total)", tot_p, tot_a, tot_a - tot_p,
            (round(100 * tot_a / tot_p) if tot_p > 0 else ""),
            _status(tot_p, tot_a), notes.get(w, ""),
        ])

    write_workbook(XLSX_PATH, [
        ("Sessions", log_headers, log_rows),
        ("Weekly Plan vs Actual", cmp_headers, cmp_rows),
    ])


# ---------------------------------------------------------------------------
# HTTP request handler
# ---------------------------------------------------------------------------
class Handler(http.server.BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass  # keep the terminal quiet

    def _send_json(self, obj, status=200):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        length = int(self.headers.get("Content-Length", 0))
        if length == 0:
            return {}
        return json.loads(self.rfile.read(length).decode("utf-8"))

    # ----- GET -----
    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        if path == "/" or path == "/index.html":
            return self._serve_index()
        if path == "/api/bootstrap":
            return self._bootstrap()
        if path == "/api/sessions":
            return self._get_sessions(qs.get("week", [""])[0])
        if path == "/api/plan":
            return self._get_plan(qs.get("week", [""])[0])
        if path == "/api/reflection":
            return self._get_reflection(qs.get("week", [""])[0])
        if path == "/api/summary":
            return self._get_summary(qs.get("week", [""])[0])
        if path == "/download":
            return self._download_xlsx()
        self.send_error(404, "Not found")

    # ----- POST -----
    def do_POST(self):
        path = urlparse(self.path).path
        try:
            data = self._read_json()
        except Exception:
            return self._send_json({"error": "bad json"}, 400)

        if path == "/api/sessions":
            return self._post_session(data)
        if path == "/api/plan":
            return self._post_plan(data)
        if path == "/api/reflection":
            return self._post_reflection(data)
        if path == "/api/categories":
            return self._post_category(data)
        self.send_error(404, "Not found")

    # ----- handlers -----
    def _serve_index(self):
        with open(INDEX_PATH, "rb") as f:
            body = f.read()
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _bootstrap(self):
        conn = get_db()
        cats = [r["name"] for r in conn.execute(
            "SELECT name FROM categories WHERE active=1 ORDER BY sort, name")]
        conn.close()
        self._send_json({"categories": cats})

    def _post_category(self, data):
        name = (data.get("name") or "").strip()
        if not name:
            return self._send_json({"error": "empty"}, 400)
        conn = get_db()
        nxt = conn.execute("SELECT COALESCE(MAX(sort),-1)+1 FROM categories").fetchone()[0]
        conn.execute("INSERT OR IGNORE INTO categories (name, sort, active) VALUES (?,?,1)",
                     (name, nxt))
        conn.commit()
        cats = [r["name"] for r in conn.execute(
            "SELECT name FROM categories WHERE active=1 ORDER BY sort, name")]
        conn.close()
        self._send_json({"categories": cats})

    def _post_session(self, d):
        conn = get_db()
        conn.execute(
            "INSERT INTO sessions (category, start_iso, end_iso, duration_sec, "
            "intention, note, local_date, iso_week, created_at) "
            "VALUES (?,?,?,?,?,?,?,?,?)",
            (d.get("category"), d.get("start"), d.get("end"),
             int(d.get("durationSec", 0)), d.get("intention", ""), d.get("note", ""),
             d.get("localDate"), d.get("isoWeek"),
             datetime.datetime.now().isoformat(timespec="seconds")))
        conn.commit()
        conn.close()
        regenerate_xlsx()
        self._send_json({"ok": True})

    def _get_sessions(self, week):
        conn = get_db()
        if week:
            rows = conn.execute(
                "SELECT * FROM sessions WHERE iso_week=? ORDER BY start_iso DESC",
                (week,)).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM sessions ORDER BY start_iso DESC LIMIT 50").fetchall()
        conn.close()
        self._send_json({"sessions": [dict(r) for r in rows]})

    def _get_plan(self, week):
        conn = get_db()
        rows = conn.execute(
            "SELECT category, target_min FROM plans WHERE iso_week=?", (week,)).fetchall()
        conn.close()
        self._send_json({"targets": {r["category"]: r["target_min"] for r in rows}})

    def _post_plan(self, d):
        week = d.get("week")
        targets = d.get("targets", {})
        conn = get_db()
        conn.execute("DELETE FROM plans WHERE iso_week=?", (week,))
        for cat, mins in targets.items():
            try:
                mins = int(mins)
            except (TypeError, ValueError):
                mins = 0
            if mins > 0:
                conn.execute(
                    "INSERT INTO plans (iso_week, category, target_min) VALUES (?,?,?)",
                    (week, cat, mins))
        conn.commit()
        conn.close()
        regenerate_xlsx()  # keep the Excel comparison sheet current
        self._send_json({"ok": True})

    def _get_reflection(self, week):
        conn = get_db()
        row = conn.execute(
            "SELECT note FROM reflections WHERE iso_week=?", (week,)).fetchone()
        conn.close()
        self._send_json({"note": row["note"] if row else ""})

    def _post_reflection(self, d):
        week = d.get("week")
        note = d.get("note", "")
        conn = get_db()
        conn.execute(
            "INSERT INTO reflections (iso_week, note, updated_at) VALUES (?,?,?) "
            "ON CONFLICT(iso_week) DO UPDATE SET note=excluded.note, updated_at=excluded.updated_at",
            (week, note, datetime.datetime.now().isoformat(timespec="seconds")))
        conn.commit()
        conn.close()
        regenerate_xlsx()  # weekly note flows into the Excel comparison sheet
        self._send_json({"ok": True})

    def _get_summary(self, week):
        """Planned vs actual minutes per category for one ISO week."""
        conn = get_db()
        cats = [r["name"] for r in conn.execute(
            "SELECT name FROM categories WHERE active=1 ORDER BY sort, name")]
        planned = {r["category"]: r["target_min"] for r in conn.execute(
            "SELECT category, target_min FROM plans WHERE iso_week=?", (week,))}
        actual_rows = conn.execute(
            "SELECT category, SUM(duration_sec) AS s FROM sessions "
            "WHERE iso_week=? GROUP BY category", (week,)).fetchall()
        conn.close()
        actual = {r["category"]: round((r["s"] or 0) / 60) for r in actual_rows}
        # include any planned/actual category even if not in the active list
        names = list(dict.fromkeys(cats + list(planned) + list(actual)))
        summary = [{"category": n,
                    "plannedMin": int(planned.get(n, 0)),
                    "actualMin": int(actual.get(n, 0))} for n in names]
        self._send_json({"week": week, "summary": summary})

    def _download_xlsx(self):
        if not os.path.exists(XLSX_PATH):
            regenerate_xlsx()
        with open(XLSX_PATH, "rb") as f:
            body = f.read()
        self.send_response(200)
        self.send_header(
            "Content-Type",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition",
                         'attachment; filename="mastered-time-log.xlsx"')
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def get_lan_ip():
    """Best-effort local network IP of this Mac, so we can print a phone link.
    Opening a UDP socket toward a public address reveals which local IP the
    machine would use — no data is actually sent."""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except Exception:
        ip = None
    finally:
        s.close()
    return ip


def main():
    init_db()
    regenerate_xlsx()
    ip = get_lan_ip()
    # 0.0.0.0 makes it reachable from your phone on the same Wi-Fi.
    with socketserver.ThreadingTCPServer(("0.0.0.0", PORT), Handler) as httpd:
        print("SRL Time Tracker running.")
        print(f"  On this Mac:     http://localhost:{PORT}")
        if ip:
            print(f"  From your phone: http://{ip}:{PORT}   (same Wi-Fi — just type this)")
        else:
            print(f"  From your phone: http://<this-mac-ip>:{PORT}   (couldn't detect IP — check Wi-Fi)")
        print("Press Ctrl+C to stop.")
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\nStopped.")


if __name__ == "__main__":
    main()
