#!/usr/bin/env python3
"""
meeting_notes.py — text helpers for AI-notetaker emails.

AI notetakers (Fireflies, Otter, Read.ai, Fathom, tl;dv, Zoom AI Companion,
Copilot recaps, …) email a summary after each recorded meeting. The user files
those emails into an Outlook folder (default: Inbox/Meeting Notes); the
dashboard engine reads that folder and uses these helpers to:

  * clean the email text and pull text out of attached .txt/.md/.vtt/.docx/.pdf
  * clean the subject into a meeting title and compare titles
  * parse the note without a model (headings, bullets, owners, due dates)
  * recognize notetaker bots so they never count as a customer or attendee
  * normalize organization names so they can be matched to known companies

Everything here is pure (no Outlook, no model, no category knowledge), so it is
testable on any OS. The model prompt, matching to calendar meetings and the
categories live in dashboard.py.
"""

import datetime as dt
import html
import io
import re
import zipfile

NOTE_TEXT_MAX = 12000           # characters of note text kept per email
ATTACHMENT_TYPES = {".txt", ".md", ".vtt", ".srt", ".docx", ".pdf"}
ATTACHMENT_MAX_BYTES = 8 * 1024 * 1024

# Senders / meeting bots of common notetakers. Matched on the registrable
# domain of an email address, or on a display name.
NOTETAKER_DOMAINS = {
    "fireflies.ai", "otter.ai", "read.ai", "fathom.video", "fathom.ai", "tldv.io",
    "meetgeek.ai", "sembly.ai", "supernormal.com", "notta.ai", "airgram.io",
    "krisp.ai", "granola.so", "granola.ai", "plaud.ai", "bluedothq.com",
    "avoma.com", "tactiq.io", "circleback.ai", "fellow.app", "jamie.ai",
}
NOTETAKER_NAME = re.compile(
    r"note ?taker|otter ?pilot|otter\.ai|fireflies|read\.ai|\bfathom\b|tl;?dv|"
    r"meetgeek|sembly|supernormal|\bnotta\b|airgram|krisp|granola|\bplaud\b|"
    r"bluedot|avoma|tactiq|circleback|\bmeeting recorder\b|\brecorder bot\b", re.I)


def _registrable(domain):
    parts = [p for p in (domain or "").lower().split(".") if p]
    if len(parts) > 2 and len(parts[-1]) == 2 and parts[-2] in {"co", "com", "org", "net"}:
        return ".".join(parts[-3:])
    return ".".join(parts[-2:])


def is_notetaker(person):
    """True for a notetaker sender or the bot it adds to meeting invites."""
    email = (person.get("email") or "").strip().lower()
    if "@" in email and _registrable(email.split("@", 1)[1]) in NOTETAKER_DOMAINS:
        return True
    return bool(NOTETAKER_NAME.search(person.get("name") or ""))


# ----------------------------------------------------------------------
# Cleaning text
# ----------------------------------------------------------------------
_URL = re.compile(r"<?https?://[^\s>]+>?")
_FOOTER_LINE = re.compile(
    r"unsubscribe|manage (your )?(email|notification|subscription)s?|privacy policy|"
    r"terms of (service|use)|you('re| are) receiving this|this email was sent|"
    r"powered by|view (it )?(in|on) (your )?(browser|the web|app)|open in (the )?app|"
    r"download the app|©|copyright \d{4}|all rights reserved|was this (summary|recap) helpful|"
    r"rate (this|these) (notes|summary)|share feedback", re.I)


def clean_note_text(text, limit=NOTE_TEXT_MAX):
    """Plain-text note: links, footers and the full transcript removed."""
    if not text:
        return ""
    t = text.replace("\r\n", "\n").replace("\r", "\n")
    t = re.sub(r"[​-‏  ﻿]", "", t).replace("\xa0", " ")
    t = _URL.sub("", t)
    lines = []
    for line in t.split("\n"):
        s = re.sub(r"[ \t]+", " ", line).strip()
        if s and _FOOTER_LINE.search(s) and len(s) < 200:
            continue
        lines.append(s)
    t = "\n".join(lines)
    # A full transcript after the summary is long and adds little; keep the
    # summary part. (Only when there's enough above it to be the notes.)
    m = re.search(r"\n\W*(full )?transcript\W*\n", t, re.I)
    if m and m.start() >= 150:
        t = t[:m.start()]
    t = re.sub(r"\n{3,}", "\n\n", t).strip()
    return t[:limit]


def docx_text(data):
    """Text from a .docx (it's a zip of XML) — no extra packages needed."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        xml = z.read("word/document.xml").decode("utf-8", "replace")
    xml = re.sub(r"</w:p>", "\n", xml)
    xml = re.sub(r"<w:tab/>", "\t", xml)
    xml = re.sub(r"<w:br/>", "\n", xml)
    return html.unescape(re.sub(r"<[^>]+>", "", xml))


def _caption_text(text):
    """WebVTT/SRT captions -> spoken lines only."""
    out = []
    for line in text.splitlines():
        s = line.strip()
        if not s or s.upper().startswith("WEBVTT") or s.isdigit() or "-->" in s:
            continue
        out.append(s)
    return "\n".join(out)


def attachment_text(filename, data):
    """Text from an attached notes file, or '' if the type isn't supported."""
    ext = ("." + filename.rsplit(".", 1)[-1].lower()) if "." in (filename or "") else ""
    try:
        if ext in (".txt", ".md"):
            return data.decode("utf-8", "replace")
        if ext in (".vtt", ".srt"):
            return _caption_text(data.decode("utf-8", "replace"))
        if ext == ".docx":
            return docx_text(data)
        if ext == ".pdf":
            try:
                from pypdf import PdfReader
            except ImportError:
                return ""
            reader = PdfReader(io.BytesIO(data))
            return "\n".join((p.extract_text() or "") for p in reader.pages[:20])
    except Exception:
        return ""
    return ""


# ----------------------------------------------------------------------
# Titles
# ----------------------------------------------------------------------
_TITLE_PREFIX = re.compile(
    r"^\s*(?:(?:re|fw|fwd)\s*:\s*)*"
    r"(?:(?:your|new|the)\s+)?(?:ai\s+)?(?:meeting\s+)?"
    r"(?:notes?|recap|summary|minutes|highlights|report|action items)"
    r"(?:(?:\s+(?:is|are))?\s+ready)?(?:\s+(?:for|from|of|on))?\s*[:\-–—|]?\s*", re.I)
_TITLE_SUFFIX = re.compile(
    r"\s*[\-–—|]\s*(?:fireflies(?:\.ai)?|otter(?:\.ai)?|read\.ai|fathom|tl;?dv|zoom|"
    r"(?:microsoft )?teams|copilot|ai notes?|meeting notes?|notes|recap|summary)\s*$", re.I)
_TITLE_DATE = re.compile(
    r"[\s\-–—|,(]*\b(?:(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*,?\s+)?"
    r"(?:[a-z]{3,9}\.?\s+\d{1,2}(?:st|nd|rd|th)?,?\s+\d{4}|\d{1,2}/\d{1,2}(?:/\d{2,4})?|"
    r"\d{4}-\d{2}-\d{2})(?:\s+(?:at\s+)?\d{1,2}:\d{2}\s*(?:[ap]\.?m\.?)?)?\)?\s*$", re.I)


def clean_note_title(subject):
    """'Meeting notes: "Acme — VK demo" - Fireflies' -> 'Acme — VK demo'."""
    s = (subject or "").strip()
    for _ in range(2):
        s = _TITLE_PREFIX.sub("", s, count=1)
        s = _TITLE_SUFFIX.sub("", s)
        s = _TITLE_DATE.sub("", s)
    s = s.strip(" \"'“”‘’:-–—|").strip()
    if NOTETAKER_NAME.search(s) and len(title_tokens(s)) <= 2:
        return ""                       # just the vendor's name, e.g. "Otter.ai"
    return s


_TITLE_STOP = {
    "the", "a", "an", "and", "or", "of", "for", "with", "to", "on", "in", "at", "re",
    "fw", "fwd", "meeting", "call", "notes", "note", "recap", "summary", "teams",
    "zoom", "sync", "chat", "connect", "touch", "base", "quick", "w", "vs",
}


def title_tokens(s):
    return {t for t in re.findall(r"[a-z0-9]+", (s or "").lower())
            if len(t) > 1 and t not in _TITLE_STOP}


def title_similarity(a, b):
    """Shared meaningful words over the shorter title (0..1)."""
    ta, tb = title_tokens(a), title_tokens(b)
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / min(len(ta), len(tb))


# ----------------------------------------------------------------------
# Organizations
# ----------------------------------------------------------------------
_ORG_SUFFIX = {"inc", "llc", "ltd", "co", "corp", "corporation", "company", "the",
               "and", "plc", "lp", "llp", "pllc", "pc", "incorporated", "limited"}


def org_tokens(name):
    """'Acme Security Systems, Inc.' -> ['acme', 'security', 'systems']"""
    return [t for t in re.findall(r"[a-z0-9]+", (name or "").lower().replace("&", " "))
            if t not in _ORG_SUFFIX]


# ----------------------------------------------------------------------
# Parsing a note without a model
# ----------------------------------------------------------------------
_HEADINGS = [
    ("transcript", r"(full )?transcript"),
    ("actions", r"(ai[- ]suggested )?(action items?|next steps?|to-?dos?|tasks|"
                r"follow[- ]?ups?|assignments|action plan)"),
    ("attendees", r"(attendees|participants|invitees|who attended|speakers)"),
    ("decisions", r"(key )?(decisions?( made)?|agreements|outcomes?)"),
    ("summary", r"(meeting |ai |quick |short )?(summary|overview|recap|gist|tl;?dr|abstract|"
                r"key (takeaways|points|highlights|topics)|highlights|takeaways|notes|outline|"
                r"topics( discussed)?|discussion( points)?)"),
]
_BULLET = re.compile(r"^\s*(?:[-*•·◦▪–—>]|\d{1,2}[.)]|\[\s?[xX✓ ]?\s?\]|[☐☑✅□✓])\s*")
_GREETING = re.compile(r"^(hi|hello|hey|here('s| is| are)|your (meeting|notes|recap)|"
                       r"(meeting )?notes (are|is) ready|thanks|thank you)\b", re.I)
_GENERIC_OWNER = {"note", "notes", "next", "action", "follow", "todo", "task", "tasks",
                  "summary", "owner", "due", "decision", "the", "we", "team", "all",
                  "everyone", "dmp", "pricing", "agenda", "update", "status", "topic"}
_MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def heading_of(line):
    s = re.sub(r"^[\W_]+|[\s*_:=\-–—|]+$", "", line or "")
    s = re.sub(r"\s*\(\d+\)$", "", s).strip()
    if not s or len(s) > 40:
        return None
    for name, rx in _HEADINGS:
        if re.fullmatch(rx, s, re.I):
            return name
    return None


def split_sections(text):
    """{'_pre': [...], 'summary': [...], 'actions': [...], ...} of non-empty lines."""
    out, cur = {"_pre": []}, "_pre"
    for line in (text or "").split("\n"):
        s = line.strip()
        if not s:
            continue
        h = heading_of(s)
        if h:
            cur = h
            out.setdefault(cur, [])
            continue
        out.setdefault(cur, []).append(s)
    return out


def strip_bullet(line):
    return _BULLET.sub("", line or "").strip()


def first_name_tokens(name):
    """'Kane, Robert' / 'Robert Kane' -> ('robert', 'kane')"""
    s = re.sub(r"\(.*?\)", " ", name or "")
    if "," in s:
        last, first = s.split(",", 1)
        s = f"{first} {last}"
    toks = re.findall(r"[a-z][a-z'\-]+", s.lower())
    return (toks[0], toks[-1] if len(toks) > 1 else "") if toks else ("", "")


def same_person(a, b):
    """'Rob' ~ 'Robert Kane'; 'Rob K.' ~ 'Kane, Robert'; first names
    match when one is a prefix of the other (3+ letters)."""
    fa, la = first_name_tokens(a)
    fb, lb = first_name_tokens(b)
    if not fa or not fb:
        return False
    first_ok = fa == fb or (min(len(fa), len(fb)) >= 3 and (fa.startswith(fb) or fb.startswith(fa)))
    if not first_ok:
        return False
    if la and lb:
        return la == lb or (len(la) == 1 and lb.startswith(la)) or (len(lb) == 1 and la.startswith(lb))
    return True


_OWNER_PATTERNS = [
    re.compile(r"^@?(?P<o>[A-Z][\w.'-]*(?:\s+[A-Z][\w.'-]*){0,2})\s*[:–—]\s+(?P<t>.+)$"),
    re.compile(r"^(?P<o>[A-Z][\w.'-]*(?:\s+[A-Z][\w.'-]*){0,2})\s+-\s+(?P<t>.+)$"),
    re.compile(r"^(?P<t>.+?)\s*[(\[]\s*(?:owner:\s*)?@?(?P<o>[A-Z][\w.'-]*(?:\s+[A-Z][\w.'-]*){0,2})\s*[)\]]\s*$"),
    re.compile(r"^@(?P<o>[A-Za-z][\w.'-]*)\s+(?P<t>.+)$"),
    re.compile(r"^(?P<o>[A-Z][\w.'-]*(?:\s+[A-Z][\w.'-]*){0,2})\s+(?:will|to|should|needs? to|"
               r"is going to|agreed to|owns|takes)\s+(?P<t>.+)$"),
]


def parse_owner(line, known_names=()):
    """'Rob to send the quote by 12/5' -> ('Rob', 'send the quote by 12/5').
    An owner must look like a person: a known name, or First Last."""
    s = strip_bullet(line)
    for rx in _OWNER_PATTERNS:
        m = rx.match(s)
        if not m:
            continue
        owner, task = m.group("o").strip(" .@"), m.group("t").strip()
        toks = owner.split()
        if toks[0].lower() in _GENERIC_OWNER:
            continue
        known = any(same_person(owner, k) for k in known_names if k)
        if known or (len(toks) >= 2 and all(t[:1].isupper() for t in toks)):
            return owner, task
    return "", s


def parse_due(text, ref_date):
    """First explicit date in the text as YYYY-MM-DD (year inferred), or ''."""
    t = text or ""
    m = re.search(r"\b(20\d{2})-(\d{1,2})-(\d{1,2})\b", t)
    try:
        if m:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        m = re.search(r"\b(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?\b", t)
        if m:
            y = int(m.group(3)) if m.group(3) else ref_date.year
            y = y + 2000 if y < 100 else y
            d = dt.date(y, int(m.group(1)), int(m.group(2)))
        else:
            m = re.search(r"\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+"
                          r"(\d{1,2})(?:st|nd|rd|th)?\b(?:,?\s+(20\d{2}))?", t, re.I)
            if not m:
                return ""
            y = int(m.group(3)) if m.group(3) else ref_date.year
            d = dt.date(y, _MONTHS[m.group(1).lower()[:3]], int(m.group(2)))
        if not (m.lastindex and m.lastindex >= 3 and m.group(3)) and d < ref_date - dt.timedelta(days=60):
            d = d.replace(year=d.year + 1)        # "1/15" written in December
        return d.isoformat()
    except ValueError:
        return ""


_EMAIL = re.compile(r"[\w.+'-]+@[\w-]+(?:\.[\w-]+)+")


# Notetaker mail that isn't notes from a meeting (account/marketing mail).
_NOT_NOTES = re.compile(
    r"\b(digest|newsletter|your (free )?trial|upgrade (your|to)|billing|invoice|receipt|"
    r"password|verify your|welcome to|usage (report|summary)|you recorded)\b", re.I)


def heuristic_extract(subject, text, received_iso, known_names=()):
    """Best-effort structure from a note's headings and bullets (no model).
    Returns the same fields as the model extraction, except 'type'."""
    secs = split_sections(text)
    ref = dt.date.fromisoformat(received_iso[:10])

    # Attendees: names/emails listed under an attendees heading.
    attendees, names = [], []
    for line in secs.get("attendees", [])[:20]:
        for part in re.split(r"[,;]|\band\b", strip_bullet(line)):
            part = part.strip()
            em = _EMAIL.search(part)
            nm = _EMAIL.sub("", part).strip(" <>")
            org = ""
            po = re.fullmatch(r"(.+?)\s*\(([^()]+)\)", nm)      # "Pat Kim (Guardian Alarm)"
            if po:
                nm, org = po.group(1).strip(), po.group(2).strip()
            nm = nm.strip(" ()")
            if em or (nm and len(nm.split()) <= 4):
                attendees.append({"name": nm, "email": em.group(0).lower() if em else "",
                                  "organization": org})
                names.append(nm)
    known = list(known_names) + names

    summary = ""
    for line in secs.get("summary", []) + secs.get("_pre", []):
        s = strip_bullet(line)
        if len(s) >= 25 and not _GREETING.match(s) and not heading_of(s):
            summary = s
            break

    action_items = []
    for line in secs.get("actions", [])[:15]:
        owner, task = parse_owner(line, known)
        if len(task) < 4:
            continue
        action_items.append({"owner": owner, "task": task[:200], "due": parse_due(task, ref)})

    outcome = ""
    for line in secs.get("decisions", []):
        outcome = strip_bullet(line)
        break
    if not outcome and action_items:
        a = action_items[0]
        outcome = (f"{a['owner']}: " if a["owner"] else "") + a["task"]

    return {
        "is_meeting_notes": not _NOT_NOTES.search(subject or ""),
        "title": clean_note_title(subject),
        "meeting_date": "",          # unknown without a model; the received date is used
        "start_time": "",
        "attendees": attendees,
        "organizations": list(dict.fromkeys(a["organization"] for a in attendees
                                            if a["organization"]))[:8],
        "summary": summary[:240],
        "outcome": outcome[:160],
        "action_items": action_items,
        "follow_ups": [],
    }
