#!/usr/bin/env python3
"""
tracker_app.py — Work Activity Tracker as a native desktop app (pywebview).

Opens the tracker in its own window. The "Run ingest" button calls Python
directly (no browser, no localhost), pulling a chosen day's sent mail from
Classic Outlook and classifying it with your local Ollama model.

Run:
    python tracker_app.py

Needs, in the SAME folder:
    - sent_activity_ingest.py     (ingest logic; imported, not re-run)
    - work-activity-tracker.html

Prerequisites:
    pip install pywebview pywin32 requests
    Classic Outlook open, Ollama running with the model pulled.
On Windows this uses the Edge WebView2 runtime (preinstalled on current Windows;
if the window never appears, install the Evergreen WebView2 Runtime from Microsoft).
Launch from a NON-elevated terminal (must match Outlook's integrity level).
"""

import threading
import datetime as dt
from pathlib import Path

import webview
import sent_activity_ingest as ingest   # imported only; its main() does not run

HERE = Path(__file__).resolve().parent
HTML_FILE = HERE / "work-activity-tracker.html"

# Ingests touch shared module state (the active type list) and external apps
# (Outlook, Ollama), so run them one at a time.
_INGEST_LOCK = threading.Lock()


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


class Api:
    """Methods here are callable from the page as window.pywebview.api.<name>()."""

    def run_ingest(self, params):
        params = params or {}
        date_str = params.get("date", "")
        types = params.get("types") or None
        try:
            dt.date.fromisoformat(date_str)
        except ValueError:
            return {"error": "Provide a valid date (YYYY-MM-DD)"}

        try:
            with _INGEST_LOCK:
                # Make the whole ingest use the app's live type list.
                if types:
                    ingest.ACTIVITY_TYPES = types
                    ingest.RESPONSE_SCHEMA = _schema_for(types)
                target = dt.date.fromisoformat(date_str)
                sent = ingest.get_sent_items_for_date(target)
                records = ingest.classify_in_batches(target, sent) if sent else []
                result = {"date": date_str, "emailCount": len(sent), "records": records}
            return result
        except Exception as e:
            # Surfaces the script's own helpful messages (Outlook/Ollama issues).
            return {"error": str(e)}


def main():
    if not HTML_FILE.exists():
        raise SystemExit(
            f"work-activity-tracker.html not found next to this script ({HERE})"
        )

    webview.create_window(
        "Work Activity Tracker",
        url=HTML_FILE.as_uri(),
        js_api=Api(),
        width=900,
        height=820,
        min_size=(560, 600),
    )
    # private_mode=False is REQUIRED so localStorage (your saved records) persists
    # between runs; storage_path keeps that profile in a stable, known location.
    webview.start(
        private_mode=False,
        storage_path=str(Path.home() / ".work-activity-tracker"),
    )


if __name__ == "__main__":
    main()
