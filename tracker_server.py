#!/usr/bin/env python3
"""
tracker_server.py — local launcher for the Work Activity Tracker.

Serves the tracker UI and adds a "Run ingest" endpoint, so the app's Run
button can pull your sent mail for a chosen day without dropping to a terminal.

Run:
    python tracker_server.py

It serves the app at http://localhost:8765 and opens your browser there.
Leave the window open while you use the app; Ctrl+C to stop.

Needs, in the SAME folder:
    - sent_activity_ingest.py   (the ingest logic; imported, not re-run)
    - work-activity-tracker.html

Same prerequisites as the script: CLASSIC Outlook open, Ollama running with the
model pulled, and `pip install pywin32 requests`. Launch this from a NON-elevated
terminal (it must match Outlook's integrity level, same as the script).
"""

import json
import threading
import webbrowser
import datetime as dt
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

import sent_activity_ingest as ingest   # imported only; its main() does not run

HERE = Path(__file__).resolve().parent
HTML_FILE = HERE / "work-activity-tracker.html"
PORT = 8765

# Ingests touch shared module state (the active type list) and external apps
# (Outlook, Ollama), so run them one at a time.
INGEST_LOCK = threading.Lock()


def _schema_for(types):
    """JSON schema constraining output to the given activity types."""
    return {
        "type": "object",
        "properties": {
            "records": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "type": {"type": "string", "enum": types},
                        "notes": {"type": "string"},
                    },
                    "required": ["type", "notes"],
                },
            }
        },
        "required": ["records"],
    }


def run_ingest(date_str, types=None):
    """Pull a day's sent mail and classify it, using the app's live type list."""
    # If the app supplied its current types, make the whole ingest use them.
    if types:
        ingest.ACTIVITY_TYPES = types
        ingest.RESPONSE_SCHEMA = _schema_for(types)

    target = dt.date.fromisoformat(date_str)
    sent = ingest.get_sent_items_for_date(target)
    records = ingest.classify_in_batches(target, sent) if sent else []
    return {"date": date_str, "emailCount": len(sent), "records": records}


class Handler(BaseHTTPRequestHandler):
    def _send_json(self, obj, status=200):
        body = json.dumps(obj).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        path = urlparse(self.path).path
        if path in ("/", "/index.html", "/work-activity-tracker.html"):
            try:
                html = HTML_FILE.read_bytes()
            except FileNotFoundError:
                self.send_error(404, "work-activity-tracker.html not found next to this script")
                return
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(html)))
            self.end_headers()
            self.wfile.write(html)
            return
        self.send_error(404)

    def do_POST(self):
        if urlparse(self.path).path != "/api/ingest":
            self.send_error(404)
            return
        try:
            length = int(self.headers.get("Content-Length", 0))
            payload = json.loads(self.rfile.read(length) or b"{}")
        except Exception:
            self._send_json({"error": "Bad request body"}, 400)
            return

        date_str = payload.get("date", "")
        types = payload.get("types") or None
        try:
            dt.date.fromisoformat(date_str)
        except ValueError:
            self._send_json({"error": "Provide a valid date (YYYY-MM-DD)"}, 400)
            return

        try:
            with INGEST_LOCK:
                self._send_json(run_ingest(date_str, types))
        except Exception as e:
            # Surfaces the script's own helpful messages (Outlook/Ollama issues).
            self._send_json({"error": str(e)}, 500)

    def log_message(self, *args):
        pass   # keep the console quiet


def main():
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    url = f"http://localhost:{PORT}/"
    print(f"Work Activity Tracker running at {url}")
    print("Leave this window open while you use the app. Press Ctrl+C to stop.")
    threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")


if __name__ == "__main__":
    main()
