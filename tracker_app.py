#!/usr/bin/env python3
"""
tracker_app.py — Work Activity Tracker desktop app (pywebview).

Native window around the tracker UI, with Python-side services the page calls
through the pywebview bridge:

  - run_ingest        pull a day's SENT Outlook mail and classify it (local Ollama)
  - start/stop_memo   record a voice memo, transcribe it locally (faster-whisper),
                      classify the transcript into activity records
  - generate_report   build a DMP-format weekly report (.xlsx) from the week's records
  - get_status        Ollama supervisor state (started/pulled automatically)

On launch, a background supervisor makes Ollama "just work": it starts the
server if it isn't running and pulls the model if it's missing, with progress
surfaced in the app. The user installs Ollama once; everything else is managed.

Run (from source):
    python tracker_app.py

Needs, in the SAME folder: sent_activity_ingest.py, weekly_report.py,
work-activity-tracker.html. Prereqs: pip install -r requirements.txt,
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
import weekly_report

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


# Schema + prompt for picking each day's "main event" for the weekly report.
DAYS_SCHEMA = {
    "type": "object",
    "properties": {
        "days": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "date": {"type": "string"},
                    "event": {"type": "string"},
                },
                "required": ["date", "event"],
            },
        }
    },
    "required": ["days"],
}


def _day_pick_messages(day_buckets):
    """day_buckets: {iso_date: [entries]} for weekdays that have records."""
    blocks = []
    for day in sorted(day_buckets):
        lines = "\n".join(f"- [{e.get('type', '')}] {e.get('notes', '')}"
                          for e in day_buckets[day])
        blocks.append(f"Date {day}:\n{lines}")
    system = (
        "You pick the single most significant work item from each day's activity "
        "log for a VP-level weekly report. For each date below, choose the ONE "
        "record that best represents that day's most important work and rewrite "
        "it as a single concise line (at most ~20 words) suitable for an "
        "executive summary. Cover every date listed, exactly once each.\n\n"
        'Respond with ONLY a JSON object: '
        '{"days": [{"date": "YYYY-MM-DD", "event": "<one line>"}]}'
    )
    user = "Daily activity logs:\n\n" + "\n\n".join(blocks)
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
        try:
            with _INGEST_LOCK:
                if types:
                    ingest.ACTIVITY_TYPES = types
                    ingest.RESPONSE_SCHEMA = _schema_for(types)
                target = dt.date.fromisoformat(date_str)
                sent = ingest.get_sent_items_for_date(target)
                records = ingest.classify_in_batches(target, sent) if sent else []
                result = {"date": date_str, "emailCount": len(sent), "records": records}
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

    # ---- Weekly report ----------------------------------------------------
    def preview_report(self, params):
        """Suggested highlights sentence + per-day main events for user editing."""
        params = params or {}
        entries = params.get("entries") or []
        week_start = params.get("week_start") or dt.date.today().isoformat()
        try:
            monday = dt.date.fromisoformat(week_start)
        except ValueError:
            return {"error": "Provide a valid week_start (YYYY-MM-DD)"}
        monday = monday - dt.timedelta(days=monday.weekday())

        # Exact counts, deterministic phrasing — the model never touches numbers.
        highlights = weekly_report.summarize_counts(entries)

        labels = ["Mon", "Tues", "Wed", "Thurs", "Fri"]
        days = []
        buckets = {}
        for i in range(5):
            iso = (monday + dt.timedelta(days=i)).isoformat()
            todays = [e for e in entries if e.get("date") == iso]
            if todays:
                buckets[iso] = todays
            days.append({"date": iso,
                         "label": f"{labels[i]} {iso[5:7]}/{iso[8:10]}",
                         "event": ""})

        note = ""
        picked = {}
        if buckets:
            try:
                with _INGEST_LOCK:
                    out = _chat_json(_day_pick_messages(buckets), DAYS_SCHEMA)
                for d in out.get("days", []):
                    if d.get("date") in buckets and d.get("event"):
                        picked[d["date"]] = d["event"].strip()
            except Exception:
                note = ("Model suggestions unavailable — using each day's most "
                        "detailed record instead. Edit freely.")
            # Heuristic fallback for any day the model didn't cover.
            for iso, todays in buckets.items():
                if iso not in picked:
                    best = max(todays, key=lambda e: len(e.get("notes", "") or ""))
                    txt = f"{best.get('type', '')} — {best.get('notes', '')}".strip(" —")
                    picked[iso] = txt[:160]
        for d in days:
            d["event"] = picked.get(d["date"], "")

        return {"highlights": highlights, "days": days, "note": note}

    def generate_report(self, params):
        params = params or {}
        entries = params.get("entries") or []
        week_start = params.get("week_start") or dt.date.today().isoformat()
        employee = params.get("employee") or ""
        highlights = params.get("highlights") or ""
        day_events = params.get("day_events")
        try:
            path = weekly_report.build_report(
                entries, week_start, employee=employee,
                highlights=highlights, day_events=day_events)
        except Exception as e:
            return {"error": f"Report generation failed: {e}"}
        try:
            if os.name == "nt":
                os.startfile(path)   # pop it open in Excel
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
