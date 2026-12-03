#!/usr/bin/env python3
"""
tracker_app.py — Work Activity Tracker desktop app (pywebview).

Native window around the tracker UI, with Python-side services the page calls
through the pywebview bridge:

  - run_ingest        pull a day's SENT Outlook mail and classify it (local Ollama)
  - start/stop_memo   record a voice memo, transcribe it locally (faster-whisper),
                      classify the transcript into activity records
  - get_status        Ollama supervisor state (started/pulled automatically)
  - dash_*            interaction dashboard: scan Inbox/Sent/Calendar for a
                      window, categorize interactions, persist manual edits
                      (engine lives in dashboard.py)
  - report_*          FSE Weekly Status Report: AI draft for a week, edit,
                      write into the user's template (status_report.py)

On launch, a background supervisor makes Ollama "just work": it starts the
server if it isn't running and pulls the model if it's missing, with progress
surfaced in the app. The user installs Ollama once; everything else is managed.

Run (from source):
    python tracker_app.py

Needs, in the SAME folder: sent_activity_ingest.py, dashboard.py,
status_report.py, work-activity-tracker.html. Prereqs: pip install -r requirements.txt,
Classic Outlook open (for ingest), a microphone (for memos). Launch from a
NON-elevated terminal. Windows renders via the Edge WebView2 runtime.
"""

import os
import sys
import json
import time
import shutil
import threading
import subprocess
import datetime as dt
from pathlib import Path

import requests
import webview

import sent_activity_ingest as ingest   # imported only; its main() does not run
import dashboard
import status_report

# ----------------------------------------------------------------------
# Paths (source checkout vs frozen PyInstaller build)
# ----------------------------------------------------------------------
if getattr(sys, "frozen", False):
    BASE = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
else:
    BASE = Path(__file__).resolve().parent

HTML_FILE = BASE / "work-activity-tracker.html"

OLLAMA_BASE = "http://localhost:11434"
WHISPER_MODEL = "small"        # faster-whisper size: tiny/base/small/medium
SAMPLE_RATE = 16000

# Ingest/classify calls touch shared module state (the active type list) and
# external apps (Outlook, Ollama), so they run one at a time.
_INGEST_LOCK = threading.Lock()

# ----------------------------------------------------------------------
# Ollama supervisor — start the server / pull the model automatically
# ----------------------------------------------------------------------
STATUS = {"stage": "checking", "detail": "", "progress": None}
_status_lock = threading.Lock()


def _set_status(stage, detail="", progress=None):
    with _status_lock:
        STATUS.update({"stage": stage, "detail": detail, "progress": progress})


def _ollama_up():
    try:
        return requests.get(OLLAMA_BASE, timeout=2).status_code == 200
    except Exception:
        return False


def _try_start_ollama():
    """Start the Ollama server quietly if we can find its binary."""
    candidates = []
    found = shutil.which("ollama")
    if found:
        candidates.append([found, "serve"])
    localapp = os.environ.get("LOCALAPPDATA")
    if localapp:
        exe = Path(localapp) / "Programs" / "Ollama" / "ollama.exe"
        if exe.exists():
            candidates.append([str(exe), "serve"])
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    for cmd in candidates:
        try:
            subprocess.Popen(cmd, creationflags=flags,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return True
        except Exception:
            continue
    return False


def _model_present():
    try:
        tags = requests.get(OLLAMA_BASE + "/api/tags", timeout=5).json()
        names = [m.get("name", "") for m in tags.get("models", [])]
        return any(n == ingest.MODEL or n.startswith(ingest.MODEL) for n in names)
    except Exception:
        return False


def _pull_model():
    _set_status("pulling", f"downloading {ingest.MODEL}", 0)
    with requests.post(OLLAMA_BASE + "/api/pull",
                       json={"model": ingest.MODEL}, stream=True, timeout=None) as r:
        for line in r.iter_lines():
            if not line:
                continue
            try:
                d = json.loads(line)
            except ValueError:
                continue
            if d.get("error"):
                _set_status("error", f"Model download failed: {d['error']}")
                return False
            total, done = d.get("total"), d.get("completed")
            if total and done:
                _set_status("pulling", f"downloading {ingest.MODEL}",
                            int(100 * done / total))
    return _model_present()


def _supervisor():
    _set_status("checking", "checking for Ollama")
    if not _ollama_up():
        _set_status("starting", "starting Ollama")
        _try_start_ollama()
        for _ in range(30):
            if _ollama_up():
                break
            time.sleep(1)
    if not _ollama_up():
        _set_status("error",
                    "Ollama isn't running and couldn't be started. Install it once "
                    "from ollama.com, then restart this app.")
        return
    if not _model_present():
        try:
            if not _pull_model():
                if STATUS["stage"] != "error":
                    _set_status("error", f"Couldn't download {ingest.MODEL}.")
                return
        except Exception as e:
            _set_status("error", f"Model download failed: {e}")
            return
    _set_status("ready", "ready")


# ----------------------------------------------------------------------
# Shared helpers
# ----------------------------------------------------------------------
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


def _memo_messages(date_str, transcript):
    """Prompt for turning a spoken memo transcript into activity records."""
    type_list = "\n".join(f"- {t}" for t in ingest.ACTIVITY_TYPES)
    system = (
        "You turn a person's spoken work memo into activity records. The memo is a "
        "casual, first-person voice note describing work they did. Create one record "
        "per distinct activity mentioned. Choose the best-fitting activity type for "
        "each, and write the 'notes' field as a short, specific one-line description "
        "of what was done — clean it up, drop filler words, keep concrete details "
        "like names, products, and outcomes.\n\n"
        f"Valid activity types (use these EXACT strings):\n{type_list}\n\n"
        'Respond with ONLY a JSON object: '
        '{"records": [{"type": "<exact type>", "notes": "<short description>"}]}'
    )
    user = f"Date: {date_str}\nTranscribed voice memo:\n{transcript}"
    return [{"role": "system", "content": system},
            {"role": "user", "content": user}]


def _chat_json(messages, schema):
    """Small tolerant Ollama chat call with a custom JSON schema."""
    payload = {
        "model": ingest.MODEL,
        "messages": messages,
        "format": schema,
        "options": {"temperature": 0, "num_ctx": 16384},
        "stream": False,
    }
    resp = requests.post(ingest.OLLAMA_URL, json=payload, timeout=300)
    resp.raise_for_status()
    content = (resp.json().get("message") or {}).get("content", "") or ""
    text = content.strip()
    if text.startswith("```"):
        text = text.strip("`")
        if text.lstrip().lower().startswith("json"):
            text = text.lstrip()[4:]
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end > start:
        text = text[start:end + 1]
    return json.loads(text)


# ----------------------------------------------------------------------
# Interaction dashboard engine (scans run in a background thread; the page
# polls dash_status). The model is used only once the supervisor says ready;
# until then interactions get keyword-based categories, upgraded on next scan.
# ----------------------------------------------------------------------
_DASH = dashboard.DashboardEngine(
    chat_fn=_chat_json,
    ai_lock=_INGEST_LOCK,
    ai_ready=lambda: STATUS.get("stage") == "ready",
)


_REPORT = status_report.StatusReporter(_DASH)


def _dialog(kind, file_types=()):
    """Native open-file / pick-folder dialog; returns a path or ''."""
    win = webview.windows[0] if webview.windows else None
    if win is None:
        return ""
    fd = getattr(webview, "FileDialog", None)          # pywebview >= 5
    if kind == "folder":
        mode = fd.FOLDER if fd else webview.FOLDER_DIALOG
        res = win.create_file_dialog(mode)
    else:
        mode = fd.OPEN if fd else webview.OPEN_DIALOG
        res = win.create_file_dialog(mode, file_types=file_types)
    if not res:
        return ""
    return res[0] if isinstance(res, (list, tuple)) else str(res)


def _dates(params):
    """Validate {start, end} ISO dates from the page."""
    start, end = (params or {}).get("start", ""), (params or {}).get("end", "")
    dt.date.fromisoformat(start)
    dt.date.fromisoformat(end)
    return start, end


# ----------------------------------------------------------------------
# Voice memo state
# ----------------------------------------------------------------------
_memo_lock = threading.Lock()
_memo_stream = None
_memo_chunks = []
_whisper = None


def _get_whisper():
    """Lazy-load the transcription model (first call downloads it)."""
    global _whisper
    if _whisper is None:
        from faster_whisper import WhisperModel
        _whisper = WhisperModel(WHISPER_MODEL, device="cpu", compute_type="int8")
    return _whisper


# ----------------------------------------------------------------------
# The JS bridge
# ----------------------------------------------------------------------
class Api:
    """Methods here are callable from the page as window.pywebview.api.<name>()."""

    def get_status(self):
        with _status_lock:
            return dict(STATUS)

    # ---- Sent-mail ingest -------------------------------------------------
    def run_ingest(self, params):
        params = params or {}
        date_str = params.get("date", "")
        types = params.get("types") or None
        try:
            dt.date.fromisoformat(date_str)
        except ValueError:
            return {"error": "Provide a valid date (YYYY-MM-DD)"}
        # Meeting notes for the day come through the dashboard engine (it reads
        # and caches the notes folder). Done before taking _INGEST_LOCK: the
        # engine uses that lock for its own model calls.
        notes, notes_error = [], ""
        try:
            notes = _DASH.notes_for_day(date_str)
        except Exception as e:
            notes_error = str(e)
        try:
            with _INGEST_LOCK:
                if types:
                    ingest.ACTIVITY_TYPES = types
                    ingest.RESPONSE_SCHEMA = _schema_for(types)
                target = dt.date.fromisoformat(date_str)
                sent = ingest.get_sent_items_for_date(target)
                records = ingest.classify_in_batches(target, sent) if sent else []
                if notes:
                    records += ingest.classify_notes(target, notes)
                result = {"date": date_str, "emailCount": len(sent), "noteCount": len(notes),
                          "records": records}
                if notes_error:
                    result["notesError"] = notes_error
            return result
        except Exception as e:
            return {"error": str(e)}

    # ---- Voice memo -------------------------------------------------------
    def start_memo(self, params=None):
        global _memo_stream, _memo_chunks
        try:
            import sounddevice as sd
        except ImportError:
            return {"error": "Voice memos need extra packages: "
                             "pip install sounddevice faster-whisper"}
        with _memo_lock:
            if _memo_stream is not None:
                return {"error": "Already recording"}
            _memo_chunks = []

            def _cb(indata, frames, t, status):
                _memo_chunks.append(indata.copy())

            try:
                stream = sd.InputStream(samplerate=SAMPLE_RATE, channels=1,
                                        dtype="float32", callback=_cb)
                stream.start()
            except Exception as e:
                return {"error": f"Couldn't open the microphone: {e}"}
            _memo_stream = stream
        return {"ok": True}

    def stop_memo(self, params):
        global _memo_stream, _memo_chunks
        params = params or {}
        date_str = params.get("date") or dt.date.today().isoformat()
        types = params.get("types") or None

        with _memo_lock:
            if _memo_stream is None:
                return {"error": "Not recording"}
            try:
                _memo_stream.stop()
                _memo_stream.close()
            finally:
                _memo_stream = None
            chunks, _memo_chunks = _memo_chunks, []

        import numpy as np
        if not chunks:
            return {"error": "No audio was captured"}
        audio = np.concatenate(chunks).flatten().astype("float32")
        seconds = len(audio) / SAMPLE_RATE
        if seconds < 1.0:
            return {"error": "Recording was too short"}

        # Transcribe locally. The audio stays in memory and is never written to disk.
        try:
            model = _get_whisper()
            segments, _info = model.transcribe(audio, language="en",
                                               vad_filter=True, beam_size=5)
            transcript = " ".join(s.text.strip() for s in segments).strip()
        except Exception as e:
            return {"error": f"Transcription failed: {e}"}
        if not transcript:
            return {"error": "Couldn't make out any speech in that recording"}

        # Classify the transcript into activity records with the local model.
        try:
            with _INGEST_LOCK:
                if types:
                    ingest.ACTIVITY_TYPES = types
                    ingest.RESPONSE_SCHEMA = _schema_for(types)
                records = ingest.classify_with_ollama(
                    _memo_messages(date_str, transcript))
        except Exception as e:
            return {"error": f"Classification failed: {e}", "transcript": transcript}

        return {"transcript": transcript,
                "seconds": int(round(seconds)),
                "records": records}

    # ---- Interaction dashboard -------------------------------------------
    # Every method returns {"error": "..."} instead of raising, so the page
    # can show the message.
    def dash_start_scan(self, params):
        try:
            start, end = _dates(params)
            return _DASH.start_scan(start, end, force=bool((params or {}).get("force")))
        except Exception as e:
            return {"error": str(e)}

    def dash_status(self, params=None):
        return _DASH.status()

    def dash_get_data(self, params):
        try:
            start, end = _dates(params)
            return _DASH.get_data(start, end)
        except Exception as e:
            return {"error": str(e)}

    def dash_save_override(self, params):
        params = params or {}
        try:
            if not params.get("id"):
                return {"error": "Missing item id"}
            return {"override": _DASH.store.set_override(params["id"], params.get("patch") or {})}
        except Exception as e:
            return {"error": str(e)}

    def dash_save_manual(self, params):
        try:
            return {"item": _DASH.store.upsert_manual((params or {}).get("item"))}
        except Exception as e:
            return {"error": str(e)}

    def dash_delete_manual(self, params):
        try:
            return {"deleted": _DASH.store.delete_manual((params or {}).get("id", ""))}
        except Exception as e:
            return {"error": str(e)}

    def dash_set_company_name(self, params):
        params = params or {}
        try:
            _DASH.store.set_alias(params.get("keys") or [], params.get("name", ""))
            return {"ok": True}
        except Exception as e:
            return {"error": str(e)}

    def dash_ignore(self, params):
        try:
            return {"settings": _DASH.store.add_ignored((params or {}).get("values") or [])}
        except Exception as e:
            return {"error": str(e)}

    def dash_get_settings(self, params=None):
        return _DASH.store.settings()

    def dash_save_settings(self, params):
        try:
            return {"settings": _DASH.store.save_settings((params or {}).get("settings") or {})}
        except Exception as e:
            return {"error": str(e)}

    # ---- FSE Weekly Status Report -----------------------------------------
    def report_get(self, params):
        try:
            return _REPORT.get((params or {}).get("week") or dt.date.today().isoformat())
        except Exception as e:
            return {"error": str(e)}

    def report_draft(self, params):
        """Start the AI draft in the background; poll report_status."""
        params = params or {}
        try:
            return _REPORT.start_draft(params.get("week") or dt.date.today().isoformat(),
                                       params.get("log_entries") or [])
        except Exception as e:
            return {"error": str(e)}

    def report_status(self, params=None):
        return _REPORT.status()

    def report_save_draft(self, params):
        try:
            return {"draft": _REPORT.save_draft((params or {})["draft"])}
        except Exception as e:
            return {"error": str(e)}

    def report_save_settings(self, params):
        try:
            return {"settings": _REPORT.save_settings((params or {}).get("settings") or {})}
        except Exception as e:
            return {"error": str(e)}

    def report_pick_template(self, params=None):
        path = _dialog("file", ("Excel workbook (*.xlsx)",))
        if not path:
            return {"cancelled": True}
        problem = status_report.check_template(path)
        if problem:
            return {"error": problem}
        return {"settings": _REPORT.save_settings({"template_path": path}),
                "regions": status_report.template_regions(path)}

    def report_pick_folder(self, params=None):
        path = _dialog("folder")
        if not path:
            return {"cancelled": True}
        return {"settings": _REPORT.save_settings({"save_folder": path})}

    def report_generate(self, params):
        try:
            path = _REPORT.generate((params or {})["draft"])
        except PermissionError:
            return {"error": "Couldn't write the file — is a report with that name open in Excel?"}
        except Exception as e:
            return {"error": str(e)}
        try:
            if os.name == "nt":
                os.startfile(path)   # open it in Excel
        except Exception:
            pass
        return {"path": path}


# ----------------------------------------------------------------------
def main():
    if not HTML_FILE.exists():
        raise SystemExit(
            f"work-activity-tracker.html not found ({HTML_FILE})")

    threading.Thread(target=_supervisor, daemon=True).start()

    webview.create_window(
        "Work Activity Tracker",
        url=HTML_FILE.as_uri(),
        js_api=Api(),
        width=900,
        height=860,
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
