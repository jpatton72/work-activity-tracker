#!/usr/bin/env python3
"""
sent_activity_ingest.py

Reads a day's SENT mail from Classic Outlook (Windows), builds a digest of what
you actually sent, runs it through a local LLM (Ollama) in batches to PROPOSE
activity records, and writes a CSV in the tracker's import format for review.

Nothing leaves the machine: Outlook is read locally through its object model
(the same mechanism a VBA macro uses), and the LLM runs locally via Ollama.

Requirements:
    pip install pywin32 requests
    Ollama running, model pulled:   ollama pull gemma4:12b
    CLASSIC Outlook (Win32). This will NOT work on "New Outlook".

Run it from a NON-elevated terminal (not "Run as administrator"), with
Classic Outlook open and finished loading.

Usage:
    python sent_activity_ingest.py              # today
    python sent_activity_ingest.py 2026-06-10   # a specific day (backfill)
"""

import sys
import csv
import json
import datetime as dt
from pathlib import Path

import requests
import win32com.client
import pythoncom
import pywintypes

# ----------------------------------------------------------------------
# CONFIG  — edit to taste
# ----------------------------------------------------------------------

# MUST match the activity types in your tracker, including any custom ones
# you've added in the app, so the model classifies into the same set.
ACTIVITY_TYPES = [
    "Vertical Markets minor issues",
    "Vertical Markets major/complex issues",
    "Vertical Markets sales assistance",
    "Recurring Project Calls",
    "Other Webinars",
    "Regional issues",
]

OLLAMA_URL = "http://localhost:11434/api/chat"
MODEL = "gemma4:12b"                     # or "gemma4:12b-it-qat"
OUTPUT_DIR = Path.home() / "activity-ingest"
BODY_MAX_CHARS = 1500                    # truncate each body fed to the model
BATCH_SIZE = 10                          # emails per LLM call (keeps each prompt small)

OL_FOLDER_SENT_MAIL = 5                  # OlDefaultFolders.olFolderSentMail
OL_CLASS_MAIL = 43                       # OlObjectClass.olMail

# Where a reply's quoted history usually starts — we cut here so the model
# sees what YOU wrote, not the entire thread. Heuristic; tune as needed.
QUOTE_MARKERS = [
    "\r\n-----Original Message-----",
    "\r\n________________________________",
    "\r\nFrom:",
    "\nFrom:",
]

# ----------------------------------------------------------------------


def clean_body(body: str) -> str:
    if not body:
        return ""
    cut = len(body)
    for marker in QUOTE_MARKERS:
        idx = body.find(marker)
        if idx != -1:
            cut = min(cut, idx)
    text = body[:cut].strip()
    if len(text) > BODY_MAX_CHARS:
        text = text[:BODY_MAX_CHARS].rstrip() + " […]"
    return text


def get_sent_items_for_date(target: dt.date):
    """Return a list of dicts for mail SENT on `target`."""
    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        ns = outlook.GetNamespace("MAPI")
        sent = ns.GetDefaultFolder(OL_FOLDER_SENT_MAIL)
    except pywintypes.com_error as e:
        raise RuntimeError(
            "Couldn't connect to Outlook through COM. Most common fixes:\n"
            "  - Open CLASSIC Outlook (not 'New Outlook') and let it finish loading.\n"
            "  - Run this from a NON-elevated terminal (not 'Run as administrator');\n"
            "    it has to match Outlook's integrity level.\n"
            f"  (COM error: {e})"
        ) from e

    items = sent.Items
    items.Sort("[SentOn]", True)         # newest first

    results = []
    for item in items:
        try:
            if getattr(item, "Class", None) != OL_CLASS_MAIL:
                continue                 # skip meeting responses, receipts, etc.
            sent_on = item.SentOn        # local time, pywintypes datetime
            sent_date = dt.date(sent_on.year, sent_on.month, sent_on.day)
            if sent_date > target:
                continue                 # future-dated (only when backfilling)
            if sent_date < target:
                break                    # sorted desc — past the target day, stop
            results.append({
                "time": f"{sent_on.hour:02d}:{sent_on.minute:02d}",
                "to": str(getattr(item, "To", "") or ""),
                "cc": str(getattr(item, "CC", "") or ""),
                "subject": str(getattr(item, "Subject", "") or ""),
                "body": clean_body(str(getattr(item, "Body", "") or "")),
            })
        except Exception as e:
            print(f"  (skipped one item: {e})")
            continue

    return results


def build_messages(target: dt.date, sent):
    type_list = "\n".join(f"- {t}" for t in ACTIVITY_TYPES)
    emails = "\n\n".join(
        f"[{i+1}] {e['time']} | To: {e['to']} | Subject: {e['subject']}\n{e['body']}"
        for i, e in enumerate(sent)
    )
    system = (
        "You categorize a person's SENT work emails into activity records. "
        "Each email they sent that fits one of the activity types below becomes "
        "one record. Use the recipients, subject, and body to decide the type. "
        "Skip emails that don't correspond to any activity type (pure internal "
        "logistics, scheduling, personal notes). Write each 'notes' field as a "
        "short, specific one-line description of what they did — not a summary of "
        "the whole thread.\n\n"
        f"Valid activity types (use these EXACT strings):\n{type_list}\n\n"
        'Respond with ONLY a JSON object: '
        '{"records": [{"type": "<exact type>", "notes": "<short description>"}]}'
    )
    user = (
        f"Date: {target.isoformat()}\n"
        f"Emails I sent that day:\n\n{emails}"
    )
    return [
        {"role": "system", "content": system},
        {"role": "user", "content": user},
    ]


def build_notes_messages(target: dt.date, notes):
    """Prompt for the day's meetings, as summarized by an AI notetaker.
    `notes` comes from the dashboard engine (DashboardEngine.notes_for_day)."""
    type_list = "\n".join(f"- {t}" for t in ACTIVITY_TYPES)
    lines = []
    for i, n in enumerate(notes, 1):
        acts = "; ".join((a.get("owner") + ": " if a.get("owner") else "") + a.get("task", "")
                         for a in n.get("action_items", [])[:4])
        lines.append(
            f"[{i}] {n.get('time', '')} | Meeting: {n.get('title', '')}"
            + (f" | With: {n['with']}" if n.get("with") else "")
            + (f"\nSummary: {n['summary']}" if n.get("summary") else "")
            + (f"\nOutcome: {n['outcome']}" if n.get("outcome") else "")
            + (f"\nAction items: {acts}" if acts else ""))
    system = (
        "You categorize a person's work MEETINGS into activity records, using the "
        "notes an AI notetaker took. Each meeting that fits one of the activity "
        "types below becomes one record. Skip meetings that don't correspond to "
        "any activity type. Write each 'notes' field as a short, specific one-line "
        "description of what they did in the meeting (who with, what about).\n\n"
        f"Valid activity types (use these EXACT strings):\n{type_list}\n\n"
        'Respond with ONLY a JSON object: '
        '{"records": [{"type": "<exact type>", "notes": "<short description>"}]}'
    )
    user = f"Date: {target.isoformat()}\nMeetings that day:\n\n" + "\n\n".join(lines)
    return [{"role": "system", "content": system}, {"role": "user", "content": user}]


def classify_notes(target, notes):
    """Records proposed from the day's meeting notes ([] if the call fails)."""
    out = []
    for batch in chunk(notes, BATCH_SIZE):
        try:
            out.extend(classify_with_ollama(build_notes_messages(target, batch)))
        except Exception as e:
            print(f"  meeting notes batch FAILED: {e}")
    return out


# JSON schema so Ollama can constrain output structure at the token level.
RESPONSE_SCHEMA = {
    "type": "object",
    "properties": {
        "records": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "type": {"type": "string", "enum": ACTIVITY_TYPES},
                    "notes": {"type": "string"},
                },
                "required": ["type", "notes"],
            },
        }
    },
    "required": ["records"],
}


def classify_with_ollama(messages):
    payload = {
        "model": MODEL,
        "messages": messages,
        "format": RESPONSE_SCHEMA,       # schema first; see the empty-content note below
        "options": {"temperature": 0, "num_ctx": 16384},
        "stream": False,
    }
    resp = requests.post(OLLAMA_URL, json=payload, timeout=600)
    resp.raise_for_status()

    # 1) Parse the HTTP envelope Ollama returns
    try:
        data = resp.json()
    except ValueError:
        raise RuntimeError(
            "Ollama returned a non-JSON HTTP body. First 500 chars:\n"
            + resp.text[:500]
        )

    # 2) Pull out the model's text
    content = (data.get("message") or {}).get("content", "") or ""
    if not content.strip():
        raise RuntimeError(
            "Model returned EMPTY content. Full envelope:\n"
            + json.dumps(data, indent=2)[:1000]
            + '\n\n(If you hit this, change "format": RESPONSE_SCHEMA to '
              '"format": "json" in this function and re-run.)'
        )

    # 3) Tolerate markdown fences / stray prose around the JSON
    text = content.strip()
    if text.startswith("```"):
        text = text.strip("`")
        if text.lstrip().lower().startswith("json"):
            text = text.lstrip()[4:]
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end > start:
        text = text[start:end + 1]

    # 4) Parse, and keep only records with a valid activity type
    try:
        records = json.loads(text).get("records", [])
    except ValueError as e:
        raise RuntimeError(
            f"Couldn't parse model output as JSON ({e}).\n"
            f"Raw model output:\n{content[:1000]}"
        )
    return [r for r in records if r.get("type") in ACTIVITY_TYPES]


def chunk(seq, size):
    """Yield successive `size`-length slices of seq."""
    for i in range(0, len(seq), size):
        yield seq[i:i + size]


def classify_in_batches(target, sent):
    """Classify the day's emails in batches of BATCH_SIZE and combine records."""
    batches = list(chunk(sent, BATCH_SIZE))
    all_records = []
    failures = 0
    for idx, batch in enumerate(batches, 1):
        print(f"  batch {idx}/{len(batches)} ({len(batch)} emails) …", end=" ", flush=True)
        try:
            recs = classify_with_ollama(build_messages(target, batch))
            all_records.extend(recs)
            print(f"{len(recs)} record(s)")
        except requests.exceptions.ConnectionError:
            print("FAILED: can't reach Ollama at localhost:11434")
            failures += 1
            break                        # Ollama is down; later batches will fail too
        except Exception as e:
            print("FAILED")
            print(f"    {e}")
            failures += 1
            continue
    if failures:
        print(f"\n  WARNING: {failures} batch(es) failed — proposals may be incomplete.")
    return all_records


def main():
    if len(sys.argv) > 1:
        target = dt.date.fromisoformat(sys.argv[1])
    else:
        target = dt.date.today()

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    print(f"Reading Sent Items for {target.isoformat()} …")

    try:
        sent = get_sent_items_for_date(target)
    except RuntimeError as e:
        print(f"\n{e}")
        return
    print(f"  found {len(sent)} sent email(s)")

    # Always save the raw digest (full day — source data / audit / debugging).
    digest_path = OUTPUT_DIR / f"sent-{target.isoformat()}.json"
    digest_path.write_text(json.dumps(sent, indent=2), encoding="utf-8")
    print(f"  digest  -> {digest_path}")

    if not sent:
        print("Nothing sent that day. Done.")
        return

    print(f"Classifying with {MODEL} in batches of {BATCH_SIZE} …")
    records = classify_in_batches(target, sent)

    print(f"\n  proposed {len(records)} activity record(s) total")
    for r in records:
        print(f"    - [{r.get('type', '?')}] {r.get('notes', '')}")

    # CSV in the tracker's import format: Date, Activity Type, Notes
    csv_path = OUTPUT_DIR / f"proposed-{target.isoformat()}.csv"
    with csv_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Date", "Activity Type", "Notes"])
        for r in records:
            w.writerow([target.isoformat(), r.get("type", ""), r.get("notes", "")])
    print(f"  records -> {csv_path}")
    print("\nReview these in the tracker, edit as needed, then save.")


if __name__ == "__main__":
    main()
