import json
import os
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
import urllib.parse
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

import sync_data

HOST = "127.0.0.1"
PORT = 8765
REPO_DIR = os.path.dirname(os.path.abspath(__file__))

VALID_SYNC_SCOPES = {"all", "ims", "known_products", "sec_mom", "sec_apps", "patents"}

sync_lock = threading.Lock()
sync_state = {
    "running": False,
    "scope": "all",
    "stage": "Idle",
    "percent": 0,
    "startedAt": None,
    "result": None,
    "error": None,
}


def _run_sync_worker(scope="all"):
    def on_progress(msg, pct=None):
        with sync_lock:
            sync_state["stage"] = msg
            if pct is not None:
                sync_state["percent"] = max(0, min(100, int(pct)))

    try:
        summary = sync_data.run_sync(progress_cb=on_progress, scope=scope)
        with sync_lock:
            sync_state["running"] = False
            sync_state["stage"] = "Done"
            sync_state["percent"] = 100
            sync_state["result"] = summary
            sync_state["error"] = None
    except Exception as exc:
        with sync_lock:
            sync_state["running"] = False
            sync_state["stage"] = "Error"
            sync_state["error"] = str(exc)


def get_molecule_report(molecule):
    if not os.path.exists(sync_data.REPORT_DB_PATH):
        return None
    conn = sqlite3.connect(sync_data.REPORT_DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT payload FROM mol_reports WHERE molecule = ?", (molecule,))
    row = cur.fetchone()
    conn.close()
    if not row:
        return None
    return json.loads(row[0])


def create_outlook_draft(subject, html_body):
    fd, html_path = tempfile.mkstemp(suffix=".html", prefix="sec_report_")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(html_body)

        ps_script = (
            "$ErrorActionPreference = 'Stop'; "
            "$html = Get-Content -LiteralPath $env:SEC_HTML_PATH -Raw -Encoding UTF8; "
            "$outlook = New-Object -ComObject Outlook.Application; "
            "$mail = $outlook.CreateItem(0); "
            "$mail.Subject = $env:SEC_SUBJECT; "
            "$mail.HTMLBody = $html; "
            "$mail.Display();"
        )
        env = os.environ.copy()
        env["SEC_HTML_PATH"] = html_path
        env["SEC_SUBJECT"] = subject
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            env=env,
            timeout=25,
        )
        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "Unknown Outlook COM error").strip()
            raise RuntimeError(err)
    finally:
        try:
            os.remove(html_path)
        except OSError:
            pass


class ScreenerHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=REPO_DIR, **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Access-Control-Allow-Private-Network", "true")
        if self.path.startswith(("/data.js", "/patents.js", "/sec_apps.js", "/sec_mom.js", "/api/")):
            self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def _send_json(self, payload, status=200):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/health":
            self._send_json(
                {
                    "ok": True,
                    "mode": "local-sync",
                    "hasReportCache": os.path.exists(sync_data.REPORT_DB_PATH),
                }
            )
            return

        if path == "/api/report":
            qs = urllib.parse.parse_qs(parsed.query)
            mol = (qs.get("molecule") or [""])[0].strip()
            if not mol:
                self._send_json({"error": "Missing molecule parameter"}, status=400)
                return
            report = get_molecule_report(mol)
            if not report:
                self._send_json({"error": "Report not found in cache. Click Sync Data first."}, status=404)
                return
            self._send_json(report)
            return

        if path == "/api/sync/status":
            with sync_lock:
                elapsed = (
                    round(time.time() - sync_state["startedAt"], 1)
                    if sync_state["running"] and sync_state["startedAt"]
                    else (sync_state["result"]["elapsedSec"] if sync_state["result"] else 0.0)
                )
                payload = {
                    "running": sync_state["running"],
                    "scope": sync_state["scope"],
                    "stage": sync_state["stage"],
                    "percent": sync_state["percent"],
                    "elapsedSec": elapsed,
                    "result": sync_state["result"],
                    "error": sync_state["error"],
                }
            self._send_json(payload)
            return

        super().do_GET()

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/sync":
            qs = urllib.parse.parse_qs(parsed.query)
            scope = (qs.get("scope") or [""])[0].strip().lower()
            if not scope:
                try:
                    length = int(self.headers.get("Content-Length", "0"))
                    if length > 0:
                        raw = self.rfile.read(length).decode("utf-8")
                        body = json.loads(raw)
                        scope = str(body.get("scope") or "").strip().lower()
                except Exception:
                    scope = ""
            if scope not in VALID_SYNC_SCOPES:
                scope = "all"

            with sync_lock:
                if sync_state["running"]:
                    self._send_json({"started": False, "alreadyRunning": True, "scope": sync_state["scope"]})
                    return
                sync_state["running"] = True
                sync_state["scope"] = scope
                sync_state["stage"] = "Starting sync..."
                sync_state["percent"] = 2
                sync_state["startedAt"] = time.time()
                sync_state["result"] = None
                sync_state["error"] = None
            t = threading.Thread(target=_run_sync_worker, args=(scope,), daemon=True)
            t.start()
            self._send_json({"started": True, "scope": scope})
            return

        if path == "/api/outlook-draft":
            try:
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length).decode("utf-8")
                body = json.loads(raw)
                subject = body.get("subject", "Molecule Report")
                html_body = body.get("htmlBody", "")
                if not html_body:
                    self._send_json({"error": "Empty HTML body"}, status=400)
                    return
                create_outlook_draft(subject, html_body)
                self._send_json({"ok": True})
            except Exception as exc:
                self._send_json({"error": str(exc)}, status=500)
            return

        self._send_json({"error": "Not found"}, status=404)

    def log_message(self, format, *args):
        try:
            if args and str(args[0]).startswith(("POST /api/", "GET /api/health", "GET /api/report")):
                super().log_message(format, *args)
        except Exception:
            pass


class LocalHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = False


def main():
    no_browser = "--no-browser" in sys.argv
    url = f"http://{HOST}:{PORT}/"
    try:
        server = LocalHTTPServer((HOST, PORT), ScreenerHandler)
    except OSError:
        print(f"Screener server is already running at {url}")
        if not no_browser:
            webbrowser.open(url)
        return

    print(f"SEC Opportunity Screener running at {url}")
    print("Press Ctrl+C to stop.")
    if not no_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping server...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
