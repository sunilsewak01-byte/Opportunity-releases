import json
import os
import sys
import threading
import time
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

import sync_data

HOST = "127.0.0.1"
PORT = 8765
REPO_DIR = os.path.dirname(os.path.abspath(__file__))

sync_lock = threading.Lock()
sync_state = {
    "running": False,
    "stage": "Idle",
    "startedAt": None,
    "result": None,
    "error": None,
}


def _run_sync_worker():
    def on_progress(msg):
        with sync_lock:
            sync_state["stage"] = msg

    try:
        summary = sync_data.run_sync(progress_cb=on_progress)
        with sync_lock:
            sync_state["running"] = False
            sync_state["stage"] = "Done"
            sync_state["result"] = summary
            sync_state["error"] = None
    except Exception as exc:
        with sync_lock:
            sync_state["running"] = False
            sync_state["stage"] = "Error"
            sync_state["error"] = str(exc)


class ScreenerHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=REPO_DIR, **kwargs)

    def end_headers(self):
        # Prevent stale caching of data.js after a sync
        if self.path.startswith("/data.js") or self.path.startswith("/api/"):
            self.send_header("Cache-Control", "no-store, no-cache, must-revalidate")
        super().end_headers()

    def _send_json(self, payload, status=200):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path == "/api/health":
            self._send_json({"ok": True, "mode": "local-sync"})
            return

        if self.path == "/api/sync/status":
            with sync_lock:
                elapsed = (
                    round(time.time() - sync_state["startedAt"], 1)
                    if sync_state["running"] and sync_state["startedAt"]
                    else (sync_state["result"]["elapsedSec"] if sync_state["result"] else 0.0)
                )
                payload = {
                    "running": sync_state["running"],
                    "stage": sync_state["stage"],
                    "elapsedSec": elapsed,
                    "result": sync_state["result"],
                    "error": sync_state["error"],
                }
            self._send_json(payload)
            return

        super().do_GET()

    def do_POST(self):
        if self.path == "/api/sync":
            with sync_lock:
                if sync_state["running"]:
                    self._send_json({"started": False, "alreadyRunning": True})
                    return
                sync_state["running"] = True
                sync_state["stage"] = "Starting sync..."
                sync_state["startedAt"] = time.time()
                sync_state["result"] = None
                sync_state["error"] = None
            t = threading.Thread(target=_run_sync_worker, daemon=True)
            t.start()
            self._send_json({"started": True})
            return

        self._send_json({"error": "Not found"}, status=404)

    def log_message(self, format, *args):
        # Keep console output clean
        if args and str(args[0]).startswith(("POST /api/sync", "GET /api/health")):
            super().log_message(format, *args)


def main():
    no_browser = "--no-browser" in sys.argv
    url = f"http://{HOST}:{PORT}/"
    try:
        server = ThreadingHTTPServer((HOST, PORT), ScreenerHandler)
    except OSError:
        # Server already running on PORT — just open browser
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
