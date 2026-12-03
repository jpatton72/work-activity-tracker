#!/usr/bin/env python3
"""
dashboard.py — interaction dashboard engine for the Work Activity Tracker.

Reads a date window of Classic Outlook data (Inbox + subfolders, Sent Items,
Calendar, and the AI-notetaker "Meeting Notes" folder) through the local COM
object model, groups it into *interactions*, attributes each interaction to the
people/companies involved, and asks the local model (Ollama) to categorize it.
Nothing leaves the machine.

Units of counting
-----------------
  * Every EMAIL MESSAGE inside the window is ONE interaction when you sent
    it, or someone sent it to you with you on the To line (not just CC) and
    it isn't bulk/automated. Messages are grouped by thread (Outlook
    ConversationID) only so the model categorizes each conversation once;
    every message inherits its thread's category.
  * Each MEETING occurrence (recurrences expanded) is ONE interaction, unless
    you declined it, it was canceled, or it hasn't started yet.
  * MEETING NOTES (emails an AI notetaker files into the notes folder) are not
    email interactions. Each note is read once by the model (summary, Type,
    outcome, action items, follow-ups, attendees, organizations) and linked to
    the calendar meeting it belongs to, which then takes its category and
    summary from the notes. A note that matches no calendar meeting (an ad hoc
    call) becomes a meeting interaction of its own.

Attribution ("which bars does this interaction count toward?")
---------------------------------------------------------------
  * Customer bars — one per external company (keyed by email domain; free-mail
    addresses like gmail.com are keyed per address). Anyone on From/To/CC or on
    the invite counts. Interactions touching more than `max_companies` companies
    (mass mailings, webinars) are left unassigned.
  * Tracked-person bars (e.g. your RSMs) and "Other - Internal" — internal
    people count ONLY when directly addressed:
        - mail you sent:      people on the To line (not CC/BCC)
        - mail you received:  the sender, if you were on the To line
        - meetings:           organizer + REQUIRED attendees (not optional),
                              and only when the meeting has at most
                              `max_meeting_attendees` people
    Distribution lists never count as a person.

Each interaction gets one category — the Type list from the FSE Weekly Status
Report (Demo, Design Review, Discovery, Dealer Training, POC, Internal, Other) —
shared by every bar it counts toward. The UI layers manual overrides and manual
items on top; those live in dashboard.json so they survive rescans.

Notetaker bots on invites and notetaker senders never count as people.

Files (in ~/.work-activity-tracker/):
    dashboard.json        settings, overrides, manual items, company names
    dashboard-cache.json  extracted Outlook metadata + model classifications
"""

import os
import re
import json
import uuid
import hashlib
import threading
import datetime as dt
import tempfile
from pathlib import Path

import meeting_notes as N

# ----------------------------------------------------------------------
# Constants
# ----------------------------------------------------------------------
# Categories match the "Type" list on the FSE Weekly Status Report, so one
# categorization feeds both the dashboard and the report. Labels are the exact
# strings the report's Type dropdown expects.
CATEGORIES = ["demo", "design_review", "discovery", "dealer_training", "poc", "internal", "other"]
CATEGORY_LABELS = {
    "demo": "Demo",
    "design_review": "Design Review",
    "discovery": "Discovery",
    "dealer_training": "Dealer Training",
    "poc": "POC",
    "internal": "Internal",
    "other": "Other",
}
LABEL_TO_CATEGORY = {v.lower(): k for k, v in CATEGORY_LABELS.items()}
# Categories from earlier versions of this app, mapped onto the report's.
LEGACY_CATEGORIES = {"troubleshooting": "other", "proposal": "design_review"}
CLASS_VERSION = 2               # bump when the category set changes -> reclassify
TASK_CATEGORY = "task"          # used only by "Other Tasks" manual items

# What each Type means — shared by every model prompt so they agree.
TYPE_GUIDE = (
    "- Demo: product demonstrations, walkthroughs, or presentations showing what "
    "products do (including setting one up).\n"
    "- Design Review: system design and proposal/specification help — quotes, "
    "BOMs, part selection, drawings, A&E/consultant specs, submittals, bids/RFPs.\n"
    "- Discovery: early-stage needs assessment — first conversations about a new "
    "opportunity, site walks/surveys, gathering requirements.\n"
    "- Dealer Training: training a dealer's or customer's staff on products, "
    "programming, or installation.\n"
    "- POC: proof of concept — pilots, trials, evaluation units, test installs.\n"
    "- Internal: DMP-internal work not tied to a customer activity — internal "
    "meetings, planning, coordination, admin.\n"
    "- Other: a real work interaction that fits none of the above, including "
    "technical support and troubleshooting."
)


def is_category(c):
    c = (c or "").strip()
    return c in CATEGORIES or c in LEGACY_CATEGORIES or c.lower() in LABEL_TO_CATEGORY


def normalize_category(c):
    """Accept keys, report labels, or legacy keys; unknown -> 'other'."""
    c = (c or "").strip()
    if c in CATEGORIES or c == TASK_CATEGORY:
        return c
    if c in LEGACY_CATEGORIES:
        return LEGACY_CATEGORIES[c]
    return LABEL_TO_CATEGORY.get(c.lower(), "other")


OTHER_INTERNAL = "int:_other"   # entity key for the "Other - Internal" bar
OTHER_TASKS = "task:other"      # entity key for the "Other Tasks" bar

DATA_DIR = Path.home() / ".work-activity-tracker"
STORE_FILE = DATA_DIR / "dashboard.json"
CACHE_FILE = DATA_DIR / "dashboard-cache.json"

BODY_MAX_CHARS = 700            # per message kept in the cache
MAX_RECIPIENTS = 40             # beyond this a message is "mass" and not expanded
CLASSIFY_BATCH = 5              # interactions per model call
CACHE_KEEP_DAYS = 400           # extracted items older than this are pruned

DEFAULT_SETTINGS = {
    "internal_domains": ["dmp.com"],
    # People who get their own bar (e.g. your RSMs). Added in the Settings
    # dialog — kept out of the code because the repo is public.
    "tracked_people": [],
    # Domains (acme.com) or full addresses (bob@gmail.com) that never count.
    "ignored": [
        "linkedin.com", "facebookmail.com", "docusign.net",
        "email.teams.microsoft.com", "teams.mail.microsoft",
    ],
    "max_meeting_attendees": 10,
    "max_companies": 4,
    "include_inbox_subfolders": True,
    # Inbox subfolder your AI notetaker's emails are filed into ("/" for
    # nested folders). Empty = don't use meeting notes.
    "notes_folder": "Meeting Notes",
}

FREEMAIL = {
    "gmail.com", "googlemail.com", "yahoo.com", "ymail.com", "hotmail.com",
    "outlook.com", "live.com", "msn.com", "aol.com", "icloud.com", "me.com",
    "mac.com", "comcast.net", "att.net", "sbcglobal.net", "verizon.net",
    "bellsouth.net", "charter.net", "cox.net", "protonmail.com", "proton.me",
    "gmx.com", "mail.com", "zoho.com", "yandex.com", "rr.com", "frontier.com",
    "earthlink.net", "windstream.net", "centurylink.net", "q.com",
}

# Second-level labels that make a 3-label registrable domain (acme.co.uk).
_SLD = {"co", "com", "org", "net", "gov", "ac", "edu"}

# Automated / no-human senders.
NOISE_LOCAL = re.compile(
    r"^(no-?reply|do-?not-?reply|donotreply|notifications?|notify|"
    r"mailer-daemon|postmaster|bounces?|alerts?|newsletters?|marketing|"
    r"automated|system|calendar-notification)([-+._].*)?$", re.I)

NOISE_SUBJECT = re.compile(
    r"^\s*(automatic reply|auto(matic)?[- ]?reply|out of (the )?office|"
    r"undeliverable|delivery (status )?notification|read:|"
    r"recall:|accepted:|declined:|tentative:|canceled:|cancelled:)", re.I)

SUBJECT_PREFIX = re.compile(
    r"^\s*((re|fw|fwd|aw|wg|sv)\s*(\[\d+\])?\s*:\s*|\[external\]\s*|"
    r"external:\s*|\*\*\s*external\s*\*\*\s*)+", re.I)

QUOTE_CUTS = [
    re.compile(r"\r?\n-{3,}\s*Original Message", re.I),
    re.compile(r"\r?\n_{10,}"),
    re.compile(r"\r?\nFrom:\s", re.I),
    re.compile(r"\r?\nOn .{5,160}wrote:", re.I),
    re.compile(r"\r?\nSent from my ", re.I),
]
ONLINE_MEETING = re.compile(
    r"teams\.microsoft\.com|microsoft teams|zoom\.us|zoom meeting|webex|"
    r"meet\.google\.com|gotomeeting|goto\.com/meeting|skype", re.I)
MEETING_CUTS = [
    re.compile(r"_{20,}"),
    re.compile(r"Microsoft Teams (meeting|Need help)", re.I),
    re.compile(r"Join (on your computer|the meeting now|Zoom Meeting)", re.I),
    re.compile(r"Click here to join the meeting", re.I),
]

# ----------------------------------------------------------------------
# Small helpers (pure)
# ----------------------------------------------------------------------


def _norm_email(e):
    return (e or "").strip().lower()


def domain_of(email):
    email = _norm_email(email)
    return email.split("@", 1)[1] if "@" in email else ""


def registrable(domain):
    """mail.acme.com -> acme.com ; sales.acme.co.uk -> acme.co.uk"""
    parts = [p for p in (domain or "").lower().split(".") if p]
    if len(parts) <= 2:
        return ".".join(parts)
    if len(parts[-1]) == 2 and parts[-2] in _SLD:
        return ".".join(parts[-3:])
    return ".".join(parts[-2:])


def name_key(name):
    """'Doe, Jane R. (DMP)' -> ('jane', 'doe'). None if unusable."""
    if not name or "@" in name:
        return None
    s = re.sub(r"\(.*?\)|\[.*?\]", " ", name)
    if "," in s:
        last, first = s.split(",", 1)
        s = f"{first} {last}"
    toks = [t for t in re.split(r"[^a-z'\-]+", s.lower()) if len(t) > 1]
    if len(toks) < 2:
        return None
    return (toks[0], toks[-1])


def clean_subject(s):
    return SUBJECT_PREFIX.sub("", s or "").strip()


def clean_body(body, cuts=QUOTE_CUTS, limit=BODY_MAX_CHARS):
    """Keep only what was written in this message (drop quoted history)."""
    if not body:
        return ""
    cut = len(body)
    for rx in cuts:
        m = rx.search(body)
        if m:
            cut = min(cut, m.start())
    text = re.sub(r"[ \t ]+", " ", body[:cut])
    text = re.sub(r"\s*\n\s*", "\n", text).strip()
    if len(text) > limit:
        text = text[:limit].rstrip() + " […]"
    return text


def _hash(*parts):
    h = hashlib.sha1()
    for p in parts:
        h.update(str(p).encode("utf-8", "replace"))
        h.update(b"\x00")
    return h.hexdigest()[:16]


def merge_settings(saved):
    """Defaults overlaid with saved values, with light type-sanitizing."""
    s = json.loads(json.dumps(DEFAULT_SETTINGS))
    if not isinstance(saved, dict):
        return s
    for k in ("internal_domains", "ignored"):
        if isinstance(saved.get(k), list):
            s[k] = [str(x).strip().lower() for x in saved[k] if str(x).strip()]
    if isinstance(saved.get("tracked_people"), list):
        people = []
        for p in saved["tracked_people"]:
            if isinstance(p, dict) and str(p.get("name", "")).strip():
                people.append({
                    "name": str(p["name"]).strip(),
                    "emails": [_norm_email(e) for e in (p.get("emails") or [])
                               if _norm_email(e)],
                })
        s["tracked_people"] = people
    for k in ("max_meeting_attendees", "max_companies"):
        try:
            s[k] = max(1, int(saved.get(k, s[k])))
        except (TypeError, ValueError):
            pass
    if "include_inbox_subfolders" in saved:
        s["include_inbox_subfolders"] = bool(saved["include_inbox_subfolders"])
    if "notes_folder" in saved:
        s["notes_folder"] = re.sub(r"\s*[\\/]+\s*", "/", str(saved["notes_folder"] or "")).strip(" /")
    return s


# ----------------------------------------------------------------------
# Who is this person? (pure, settings-driven)
# ----------------------------------------------------------------------
class People:
    """Classifies a {name, email} as me / internal / external / noise."""

    def __init__(self, settings, me, extra_ignored=()):
        self.s = settings
        self.my_name = (me or {}).get("name", "")
        self.my_emails = {_norm_email(e) for e in (me or {}).get("emails", []) if e}
        self.my_key = name_key((me or {}).get("name", ""))
        self.internal = [d.lower() for d in settings["internal_domains"]]
        # Our own domain is always internal, even if settings forgot it.
        for e in self.my_emails:
            d = domain_of(e)
            if d and d not in FREEMAIL and d not in self.internal:
                self.internal.append(d)
        self.ignored = {x.lower() for x in settings["ignored"]} | {x.lower() for x in extra_ignored}
        self.tracked = []
        for t in settings["tracked_people"]:
            self.tracked.append({
                "name": t["name"],
                "key": name_key(t["name"]),
                "emails": {_norm_email(e) for e in t.get("emails", [])},
            })

    def is_me(self, p):
        email = _norm_email(p.get("email"))
        if email and email in self.my_emails:
            return True
        return bool(not email and self.my_key and name_key(p.get("name")) == self.my_key)

    def is_internal_domain(self, domain):
        return any(domain == d or domain.endswith("." + d) for d in self.internal)

    def is_ignored(self, email):
        if not email:
            return False
        d = domain_of(email)
        if email in self.ignored or d in self.ignored or registrable(d) in self.ignored:
            return True
        return any(d.endswith("." + x) for x in self.ignored if "@" not in x)

    def is_noise(self, email):
        local = email.split("@", 1)[0] if "@" in email else ""
        return bool(NOISE_LOCAL.match(local)) or self.is_ignored(email)

    def tracked_for(self, p):
        email = _norm_email(p.get("email"))
        nk = name_key(p.get("name"))
        local = email.split("@", 1)[0] if email else ""
        for t in self.tracked:
            if email and email in t["emails"]:
                return t["name"]
            if nk and t["key"] and nk == t["key"]:
                return t["name"]
            if local and t["key"] and self.is_internal_domain(domain_of(email)):
                f, l = t["key"]
                if local in {f"{f}.{l}", f"{f}{l}", f"{f[0]}{l}", f"{f[0]}.{l}", f"{f}_{l}"}:
                    return t["name"]
        return None

    def classify(self, p):
        """-> (kind, entity_key) ; kind in me|internal|external|skip"""
        if self.is_me(p):
            return "me", None
        if N.is_notetaker(p):
            return "skip", None
        email = _norm_email(p.get("email"))
        if not email:
            # Unresolvable address: only trust a name match against tracked people.
            t = self.tracked_for(p)
            return ("internal", "int:" + t) if t else ("skip", None)
        if self.is_noise(email):
            return "skip", None
        if self.is_internal_domain(domain_of(email)):
            if p.get("dl"):
                return "skip", None
            t = self.tracked_for(p)
            return "internal", ("int:" + t) if t else OTHER_INTERNAL
        return "external", "cust:" + company_key(email)


def company_key(email):
    d = domain_of(email)
    if d in FREEMAIL:
        return _norm_email(email)
    return registrable(d)


def derived_company_name(key, person_name=""):
    """Best-effort display name before the model or the user names it."""
    if key.startswith("manual:"):
        return key[7:]
    if "@" in key:   # free-mail address -> the person's name
        if person_name and "@" not in person_name:
            return f"{person_name} (personal email)"
        return key
    label = key.split(".")[0]
    return re.sub(r"[-_]+", " ", label).title()


# ----------------------------------------------------------------------
# Interaction builder (pure)
# ----------------------------------------------------------------------
_ROLE_RANK = {"org": 0, "req": 1, "opt": 2}


def _person_label(p):
    return (p.get("name") or p.get("email") or "").strip()


def _thread_key(m):
    if m.get("conv"):
        return m["conv"]
    s = clean_subject(m.get("subject")).lower()
    if s:
        return "subj:" + s
    # No conversation id and no subject: treat the message as its own thread.
    who_ = (m.get("from") or {}).get("email", "") + ",".join(
        r.get("email", "") for r in m.get("to", []))
    return "msg:" + _hash(m.get("time"), who_)


def build_interactions(mails, meetings, settings, me, now=None, notes=None,
                       window=None, resolve_org=None):
    """
    mails:    extracted mail dicts (see OutlookReader._extract_mail); 'eid'
              (the cache key) is added by the engine
    meetings: extracted meeting dicts (see OutlookReader._extract_meeting)
    now:      meetings that haven't started by this time are left out
    notes:    meeting-note dicts (see OutlookReader._extract_note) with 'id'
              and 'ext' (the extraction) added by the engine
    window:   (start_iso, end_iso) — meetings outside it are only used to
              link notes (e.g. last night's meeting, notes this morning)
    resolve_org: organization name -> company key ('' = ignore); see
              make_org_resolver
    Returns a list of interaction dicts. Each carries '_input' (classifier
    text), '_tents' (entity keys across its thread) and 'ckey' (hash of
    '_input'); the engine strips the underscore fields before the UI.

    Every qualifying EMAIL MESSAGE is its own interaction. Messages are still
    grouped into threads, but only so the model categorizes the conversation
    once; each message inherits its thread's category.
    """
    notes = [n for n in (notes or []) if (n.get("ext") or {}).get("is_meeting_notes", True)]
    who = People(settings, me, extra_ignored=_notetaker_senders(notes, settings, me))
    max_cos = settings["max_companies"]
    max_att = settings["max_meeting_attendees"]
    now_iso = (now or dt.datetime.now()).isoformat(timespec="minutes")
    resolve_org = resolve_org or make_org_resolver({}, settings["internal_domains"])
    out = []

    def in_window(iso):
        return window is None or window[0] <= iso < window[1]

    def direct_to_me(m):
        return any(who.is_me(r) for r in m.get("to", []))

    # ---------------- email: one interaction per message ----------------
    threads = {}
    for m in mails:
        if NOISE_SUBJECT.match(m.get("subject") or ""):
            continue
        threads.setdefault(_thread_key(m), []).append(m)

    for tkey, msgs in threads.items():
        msgs.sort(key=lambda m: m["time"])
        live = [m for m in msgs if not m.get("bulk")]
        if not live:
            continue

        # A message counts if you sent it, or it was sent to you on the To line
        # (a copy of your own mail landing in the Inbox is not counted twice).
        qualifying = []
        for m in live:
            if m["dir"] == "out":
                qualifying.append(m)
            elif not m.get("mass") and direct_to_me(m):
                s_kind, _ = who.classify(m.get("from") or {})
                if s_kind not in ("skip", "me"):
                    qualifying.append(m)
        if not qualifying:
            continue

        thread_ents = {}
        items = []
        for m in qualifying:
            customers, people = {}, {}
            parties = ([m.get("from") or {}] if m["dir"] == "in" else []) + \
                m.get("to", []) + m.get("cc", [])
            for p in parties:
                kind, ek = who.classify(p)
                if kind == "external":
                    customers.setdefault(ek, set()).add(_person_label(p))
            # Internal people: direct address only (To line you wrote to, or
            # the sender of mail addressed To you).
            if not m.get("mass"):
                direct = m.get("to", []) if m["dir"] == "out" else [m.get("from") or {}]
                for p in direct:
                    kind, ek = who.classify(p)
                    if kind == "internal":
                        people.setdefault(ek, set()).add(_person_label(p))
            note = ""
            if len(customers) > max_cos:
                note = (f"{len(customers)} companies on this message — over the limit "
                        f"of {max_cos}, so not counted per company")
                customers = {}
            entities = {**customers, **people}
            for k, v in entities.items():
                thread_ents.setdefault(k, set()).update(v)

            body = re.sub(r"\s+", " ", m.get("body") or "").strip()
            items.append({
                "id": "mail:" + _hash(m.get("msgid") or m.get("eid") or (m["time"] + m.get("subject", "")),
                                      m["dir"]),
                "kind": "email",
                "dir": "sent" if m["dir"] == "out" else "received",
                "date": m["time"][:10],
                "time": m["time"][11:16],
                "subject": clean_subject(m.get("subject")) or "(no subject)",
                "thread": len(live),
                "tid": _hash(tkey),
                "detail": body[:160] + ("…" if len(body) > 160 else ""),
                "entities": sorted(entities),
                "people": {k: sorted(v) for k, v in entities.items()},
                "note": note,
            })

        # One classification per thread, shared by its messages.
        lines = []
        for m in live[-5:]:
            frm = "me" if m["dir"] == "out" else _person_label(m.get("from") or {})
            to = ", ".join(_person_label(r) for r in m.get("to", [])[:4]) or "?"
            lines.append(f"[{m['time'][5:16].replace('T', ' ')}] {frm} -> {to}: "
                         f"{(m.get('body') or '')[:400]}")
        view = {"subject": clean_subject(qualifying[-1].get("subject")) or "(no subject)",
                "entities": sorted(thread_ents),
                "people": {k: sorted(v) for k, v in thread_ents.items()}}
        text = _classifier_text(view, f"Email thread, {len(live)} message(s):\n" + "\n".join(lines))
        ckey = _hash(text)
        for it in items:
            it["_input"], it["_tents"], it["ckey"] = text, view["entities"], ckey
        out.extend(items)

    # ---------------- meetings (with their meeting notes) ----------------
    slots = [mt for mt in meetings
             if not NOISE_SUBJECT.match(mt.get("subject") or "") and mt["time"] <= now_iso]
    links = match_notes(slots, notes, who)
    notes_by_slot = {}
    for ni, si in links.items():
        notes_by_slot.setdefault(si, []).append(notes[ni])

    for si, mt in enumerate(slots):
        if not in_window(mt["time"]):
            continue            # here only so its notes could be linked
        mnotes = notes_by_slot.get(si, [])
        org = mt.get("organizer") or {}
        attendees = {}
        for p, role in ([(org, "org")] + [(r, "req") for r in mt.get("required", [])]
                        + [(r, "opt") for r in mt.get("optional", [])]):
            if not (p.get("email") or p.get("name")) or N.is_notetaker(p):
                continue
            ident = _norm_email(p.get("email")) or (p.get("name") or "").lower()
            if ident in attendees:
                # Same person listed twice (e.g. organizer is also a required
                # attendee): keep the strongest role, org > req > opt.
                if _ROLE_RANK[role] < _ROLE_RANK[attendees[ident][1]]:
                    attendees[ident][1] = role
                continue
            attendees[ident] = [p, role]
        others = [(p, role) for p, role in attendees.values() if not who.is_me(p)]
        if not others and not mnotes:
            continue            # a solo calendar block, and no notes say otherwise

        customers, people = {}, {}
        for p, role in others:
            kind, ek = who.classify(p)
            if kind == "external":
                customers.setdefault(ek, set()).add(_person_label(p))
            elif kind == "internal" and role in ("org", "req") and not p.get("dl"):
                people.setdefault(ek, set()).add(_person_label(p))

        nt = merge_notes(mnotes) if mnotes else None
        if nt:
            # The invite may only list DMP people (customer joined by link):
            # the notes say who the meeting was with.
            if not customers:
                customers = _note_customers(nt, who, resolve_org)
            if not others:
                people = _note_people(nt, who)

        flags = []
        size = max(len(others), len(nt["attendees"]) if nt else 0) + 1
        if size > max_att and people:
            flags.append(f"{size} attendees — over {max_att}, so internal people aren't counted")
            people = {}
        if len(customers) > max_cos:
            flags.append(f"{len(customers)} companies — over {max_cos}, so not counted per company")
            customers = {}
        entities = {**customers, **people}

        start = mt["time"]
        mins = mt.get("minutes") or 0
        item = {
            "id": "mtg:" + _hash(mt["id"]),
            "kind": "meeting",
            "date": start[:10],
            "time": start[11:16],
            "subject": clean_subject(mt.get("subject")) or "(no subject)",
            "minutes": mins,
            "attendees": size,
            "entities": sorted(entities),
            "people": {k: sorted(v) for k, v in entities.items()},
            "note": "; ".join(flags),
        }
        if nt:
            item["notes"] = nt
        body = (mt.get("body") or "")[:900]
        loc = mt.get("location") or ""
        item["_input"] = _classifier_text(
            item, f"Meeting, {mins} min, {size} attendees"
                  + (f", location: {loc}" if loc else "")
                  + (f"\nAgenda/notes: {body}" if body else "")
                  + _notes_detail(nt))
        item["_tents"] = item["entities"]
        item["ckey"] = _hash(item["_input"])
        out.append(item)

    # ---------------- meetings known only from their notes ----------------
    # (ad hoc calls that weren't on the calendar)
    for ni, n in enumerate(notes):
        if ni in links:
            continue
        nt = merge_notes([n])
        when = f"{nt['date']}T{nt['time']}"
        if not in_window(when) or when > now_iso:
            continue
        customers = _note_customers(nt, who, resolve_org)
        people = _note_people(nt, who)
        named = [a for a in nt["attendees"]
                 if not N.same_person(a.get("name", ""), who.my_name)
                 and not who.is_me({"name": a.get("name", ""), "email": a.get("email", "")})]
        size = len(named) + 1 if named else len(customers) + len(people) + 1
        flags = ["From meeting notes — this meeting wasn't on your calendar"]
        if size > max_att and people:
            flags.append(f"{size} attendees — over {max_att}, so internal people aren't counted")
            people = {}
        if len(customers) > max_cos:
            flags.append(f"{len(customers)} companies — over {max_cos}, so not counted per company")
            customers = {}
        entities = {**customers, **people}
        item = {
            "id": "note:" + n["id"],
            "kind": "meeting",
            "from_notes": True,
            "date": nt["date"],
            "time": nt["time"],
            "subject": nt["title"] or clean_subject(n.get("subject")) or "(meeting notes)",
            "minutes": 0,
            "attendees": size,
            "entities": sorted(entities),
            "people": {k: sorted(v) for k, v in entities.items()},
            "note": "; ".join(flags),
            "notes": nt,
        }
        item["_input"] = _classifier_text(item, "Meeting (from AI meeting notes)" + _notes_detail(nt))
        item["_tents"] = item["entities"]
        item["ckey"] = _hash(item["_input"])
        out.append(item)

    out.sort(key=lambda i: (i["date"], i["time"]), reverse=True)
    return out


def _classifier_text(item, detail):
    cos = [k[5:] for k in item["entities"] if k.startswith("cust:")]
    internal = [k[4:] for k in item["entities"] if k.startswith("int:") and k != OTHER_INTERNAL]
    other = item["people"].get(OTHER_INTERNAL, [])
    parts = [f"Subject: {item['subject']}"]
    if cos:
        parts.append("Company keys: " + "; ".join(
            f"{k} ({', '.join(item['people'].get('cust:' + k, [])[:4])})" for k in cos))
    if internal or other:
        parts.append("DMP colleagues: " + ", ".join(internal + other[:5]))
    parts.append(detail)
    return "\n".join(parts)[:2200]


# ----------------------------------------------------------------------
# Meeting notes (pure) — linking notes to meetings, attribution from notes
# ----------------------------------------------------------------------
def _dt(iso):
    return dt.datetime.fromisoformat(iso[:16])


def _notetaker_senders(notes, settings, me):
    """External addresses that send meeting notes, so their mail and invites
    never count: known notetakers, automated senders, or anyone who sent two
    or more notes. (A colleague's or customer's one-off forward isn't.)"""
    base = People(settings, me)
    counts = {}
    for n in notes:
        e = _norm_email((n.get("from") or {}).get("email"))
        if e and e not in base.my_emails and not base.is_internal_domain(domain_of(e)):
            counts[e] = counts.get(e, 0) + 1
    out = set()
    for e, c in counts.items():
        local = e.split("@", 1)[0]
        if c >= 2 or N.is_notetaker({"email": e}) or NOISE_LOCAL.match(local):
            out.add(e)
    return out


def _attendee_people(mt):
    return [p for p in [mt.get("organizer") or {}] + mt.get("required", []) + mt.get("optional", [])
            if (p.get("email") or p.get("name")) and not N.is_notetaker(p)]


def match_notes(meetings, notes, who):
    """
    Link each note to the calendar meeting it belongs to -> {note index: meeting index}.
    Evidence, strongest first:
      * the start time the notes state is within 45 min of the meeting's start
      * the note's title shares most of its meaningful words with the subject
      * the people named in the notes are on the invite, and the note arrived
        within 2 h of the meeting ending
    Notes normally arrive just after the meeting, so a meeting must have
    started before the note arrived and ended at most 18 h earlier.
    A note with no usable title or names goes to the one meeting that ended
    within 2 h before it arrived. Several notes may share one meeting (some
    notetakers send summary and action items separately).
    """
    links = {}
    for ni, n in enumerate(notes):
        ext = n.get("ext") or {}
        recv = _dt(n["time"])
        md, stt = ext.get("meeting_date") or "", ext.get("start_time") or ""
        est = _dt(f"{md}T{stt}") if md and stt else None
        title = ext.get("title") or N.clean_note_title(n.get("subject"))
        n_names = [a.get("name", "") for a in ext.get("attendees", []) if a.get("name")]
        n_emails = {_norm_email(a.get("email")) for a in ext.get("attendees", []) if a.get("email")}
        best = None
        for si, mt in enumerate(meetings):
            ms = _dt(mt["time"])
            me_ = ms + dt.timedelta(minutes=mt.get("minutes") or 0)
            if est is not None:
                gap = abs((ms - est).total_seconds())
                if gap > 45 * 60:
                    continue
                tscore, short = 1 - gap / (45 * 60), gap <= 15 * 60
            else:
                if (md and mt["time"][:10] != md) or ms > recv:
                    continue
                gap = max(0.0, (recv - me_).total_seconds())
                if gap > 18 * 3600:
                    continue
                tscore, short = 1 - gap / (18 * 3600), gap <= 2 * 3600
            tsim = N.title_similarity(title, mt.get("subject"))
            psim = 0.0
            invited = [p for p in _attendee_people(mt) if not who.is_me(p)]
            if invited and (n_names or n_emails):
                hits = sum(1 for p in invited
                           if _norm_email(p.get("email")) in n_emails
                           or any(N.same_person(p.get("name", ""), nm) for nm in n_names))
                psim = hits / min(len(invited), max(len(n_names), len(n_emails)))
            ok = tsim >= 0.5 or (psim >= 0.5 and short) or (est is not None and short)
            if ok:
                score = 2 * tsim + psim + tscore
                if best is None or score > best[0]:
                    best = (score, si)
        if best:
            links[ni] = best[1]

    taken = set(links.values())
    for ni, n in enumerate(notes):
        ext = n.get("ext") or {}
        title = ext.get("title") or N.clean_note_title(n.get("subject"))
        if ni in links or N.title_tokens(title) or ext.get("attendees"):
            continue
        recv = _dt(n["time"])
        cands = [si for si, mt in enumerate(meetings)
                 if _dt(mt["time"]) <= recv <= _dt(mt["time"])
                 + dt.timedelta(minutes=(mt.get("minutes") or 0) + 120)]
        if len(cands) == 1 and cands[0] not in taken:
            links[ni] = cands[0]
            taken.add(cands[0])
    return links


def merge_notes(notes):
    """One or more notes for the same meeting -> the dict the UI and report use."""
    first_n = notes[0]
    first = first_n.get("ext") or {}

    def uniq(values, key=lambda v: v):
        seen, out = set(), []
        for v in values:
            k = key(v)
            if k and k not in seen:
                seen.add(k)
                out.append(v)
        return out

    exts = [n.get("ext") or {} for n in notes]
    llm = [e for n, e in zip(notes, exts) if n.get("ext_src") == "llm"]
    md = first.get("meeting_date") or first_n["time"][:10]
    tm = (first.get("start_time") if first.get("meeting_date") else "") or first_n["time"][11:16]
    return {
        "ids": [n["id"] for n in notes],
        "subject": first_n.get("subject", ""),
        "title": first.get("title") or N.clean_note_title(first_n.get("subject")),
        "summary": " / ".join(uniq([e.get("summary", "") for e in exts], str.lower))[:400],
        "outcome": next((e["outcome"] for e in exts if e.get("outcome")), ""),
        "action_items": uniq([a for e in exts for a in e.get("action_items", [])],
                             lambda a: (a.get("task") or "").lower())[:15],
        "follow_ups": uniq([f for e in exts for f in e.get("follow_ups", [])],
                           lambda f: ((f.get("date") or "") + (f.get("what") or "")).lower())[:6],
        "attendees": uniq([a for e in exts for a in e.get("attendees", [])],
                          lambda a: (a.get("email") or a.get("name") or "").lower())[:30],
        "organizations": uniq([o for e in exts for o in e.get("organizations", [])], str.lower)[:8],
        "type": (llm[0] if llm else first).get("type") or "Other",
        "src": "llm" if llm else "heuristic",
        "date": md,
        "time": tm,
        "received": first_n["time"],
        "files": uniq([f for n in notes for f in n.get("files", [])]),
    }


def _note_customers(nt, who, resolve_org):
    """Companies a meeting was with, per its notes: attendee emails, then the
    organizations named (resolved to known companies where possible)."""
    out = {}
    for a in nt["attendees"]:
        if a.get("email"):
            kind, ek = who.classify({"name": a.get("name", ""), "email": a["email"]})
            if kind == "external":
                out.setdefault(ek, set()).add(a.get("name") or a["email"])
    for org in nt["organizations"]:
        key = resolve_org(org)
        if key:
            names = {a["name"] for a in nt["attendees"]
                     if a.get("name") and N.org_tokens(a.get("organization")) == N.org_tokens(org)}
            out.setdefault("cust:" + key, set()).update(names or {org})
    return out


def _note_people(nt, who):
    """DMP people in the notes: tracked people by name, others by email."""
    out = {}
    for a in nt["attendees"]:
        p = {"name": a.get("name", ""), "email": a.get("email", "")}
        if who.is_me(p) or N.same_person(p["name"], who.my_name) or N.is_notetaker(p):
            continue
        kind, ek = who.classify(p)
        if kind == "internal":
            out.setdefault(ek, set()).add(p["name"] or p["email"])
    return out


def _notes_detail(nt):
    if not nt:
        return ""
    parts = []
    if nt.get("summary"):
        parts.append(f"Meeting notes summary: {nt['summary']}")
    if nt.get("outcome"):
        parts.append(f"Outcome: {nt['outcome']}")
    return ("\n" + "\n".join(parts)) if parts else ""


def make_org_resolver(names_by_key, internal_domains):
    """
    Organization name from notes -> company key. Exact name or domain-label
    match first, then same first word with one name's words inside the
    other's ("Acme Security" ~ "Acme Security Systems"). Unknown names get a
    'manual:' key (their own bar, which the user can rename/merge). DMP itself
    ("DMP", "Digital Monitoring Products") returns ''.
    """
    labels = {d.split(".")[0].lower() for d in internal_domains if d}
    index = []
    for key, name in names_by_key.items():
        if "@" in key:
            continue
        toks = N.org_tokens(name)
        label = re.sub(r"[^a-z0-9]", "", key[7:].lower() if key.startswith("manual:")
                       else key.split(".")[0].lower())
        if toks:
            index.append((set(toks), toks[0], "".join(toks), label, key))

    def resolve(org):
        toks = N.org_tokens(org)
        if not toks:
            return ""
        joined, initials = "".join(toks), "".join(t[0] for t in toks)
        if joined in labels or (len(toks) >= 2 and initials in labels):
            return ""
        for tset, first, j, label, key in index:
            if joined in (j, label):
                return key
        for tset, first, j, label, key in index:
            if toks[0] == first and (set(toks) <= tset or tset <= set(toks)):
                return key
        for tset, first, j, label, key in index:
            if len(joined) >= 6 and len(label) >= 6 and (joined.startswith(label) or label.startswith(joined)):
                return key
        return "manual:" + " ".join(org.split())[:60]
    return resolve


# ----------------------------------------------------------------------
# Classification (model + keyword fallback)
# ----------------------------------------------------------------------
_KEYWORDS = {
    "demo": r"\bdemo\b|demos\b|demonstrat|walk-?through|showcase|presentation|"
            r"show (you|them|how)|overview of",
    "design_review": r"proposal|quot(e|ation)|\bspec|specification|\bbom\b|"
                     r"bill of materials|pricing|\bbid\b|\brfp\b|design|layout|"
                     r"part number|submittal|\ba&e\b|architect|drawings?\b|"
                     r"takeoff|scope of work|riser",
    "discovery": r"discovery|site (walk|survey|visit)|needs assessment|requirements|"
                 r"kick-?off|introduc|initial (call|meeting)|new opportunit|"
                 r"getting started|exploring",
    "dealer_training": r"training|certification|\bclass\b|course|onboarding|"
                       r"lunch (and|&) learn|webinar",
    "poc": r"\bpoc\b|proof of concept|pilot|\btrial\b|evaluation|eval unit|"
           r"demo unit|beta|test install",
    "internal": r"\binternal\b|1:1|one-on-one|team (meeting|call)|staff meeting|"
                r"stand-?up|forecast|pipeline review|planning",
}


def heuristic_category(text, internal_only=False):
    """
    Keyword scoring (subject weighted 3x). Interactions with only DMP people
    lean 'internal' unless a stronger keyword match says otherwise;
    support/troubleshooting and anything unmatched fall to 'other'.
    """
    text = text or ""
    subject = text.split("\n", 1)[0]
    best, best_score = ("internal", 1) if internal_only else ("other", 0)
    for cat, rx in _KEYWORDS.items():
        r = re.compile(rx, re.I)
        score = 3 * len(r.findall(subject)) + len(r.findall(text))
        if score > best_score:
            best, best_score = cat, score
    return best


def _internal_only(entity_keys):
    keys = list(entity_keys or [])
    return bool(keys) and not any(k.startswith("cust:") for k in keys)


CLASSIFY_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "category": {"type": "string",
                                 "enum": list(CATEGORY_LABELS.values()) + ["ignore"]},
                    "summary": {"type": "string"},
                    "companies": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {"key": {"type": "string"},
                                           "name": {"type": "string"}},
                            "required": ["key", "name"],
                        },
                    },
                },
                "required": ["id", "category", "summary"],
            },
        }
    },
    "required": ["items"],
}


def classify_messages(batch):
    """batch: list of interaction dicts (with '_input')."""
    system = (
        "You review a sales engineer's work interactions (email threads and "
        "meetings) at DMP (Digital Monitoring Products), a manufacturer of "
        "intrusion, access control, and video security systems sold through "
        "security dealers. For each numbered interaction choose ONE category, "
        "using these exact names:\n" + TYPE_GUIDE + "\n"
        "- ignore: not a real interaction — automated notifications, "
        "marketing/newsletters, mass announcements, out-of-office, personal.\n\n"
        "Also write 'summary': ONE specific line, at most ~15 words, saying what "
        "the interaction was about (products, sites, problems, outcomes). Don't "
        "restate the category name.\n"
        "For every company key listed, return 'companies' with the company's "
        "proper name as best you can tell from signatures, context, or the "
        "domain (e.g. key 'acmesecurity.com' -> 'Acme Security Systems').\n\n"
        'Respond with ONLY JSON: {"items": [{"id": 1, "category": "...", '
        '"summary": "...", "companies": [{"key": "...", "name": "..."}]}]}'
    )
    user = "\n\n".join(f"### Interaction {i + 1}\n{it['_input']}"
                       for i, it in enumerate(batch))
    return [{"role": "system", "content": system},
            {"role": "user", "content": user}]


# ---- reading one meeting note with the model ----
NOTE_EXT_VERSION = 1            # bump when the extraction changes -> re-read notes
NOTE_MODEL_CHARS = 9000         # note text sent to the model

_PERSON = {"type": "object",
           "properties": {"name": {"type": "string"}, "email": {"type": "string"},
                          "organization": {"type": "string"}},
           "required": ["name"]}
NOTE_SCHEMA = {
    "type": "object",
    "properties": {
        "is_meeting_notes": {"type": "boolean"},
        "title": {"type": "string"},
        "meeting_date": {"type": "string"},
        "start_time": {"type": "string"},
        "attendees": {"type": "array", "items": _PERSON},
        "organizations": {"type": "array", "items": {"type": "string"}},
        "type": {"type": "string", "enum": list(CATEGORY_LABELS.values())},
        "summary": {"type": "string"},
        "outcome": {"type": "string"},
        "action_items": {"type": "array", "items": {
            "type": "object",
            "properties": {"owner": {"type": "string"}, "task": {"type": "string"},
                           "due": {"type": "string"}},
            "required": ["owner", "task", "due"]}},
        "follow_ups": {"type": "array", "items": {
            "type": "object",
            "properties": {"date": {"type": "string"}, "what": {"type": "string"}},
            "required": ["date", "what"]}},
    },
    "required": ["is_meeting_notes", "title", "type", "summary", "outcome",
                 "action_items", "attendees", "organizations"],
}


def note_messages(note, me_name):
    sent = _dt(note["time"])
    system = (
        "You read the notes an AI notetaker wrote for one meeting of a DMP sales "
        f"engineer ({me_name or 'the user'}). DMP makes intrusion, access control "
        "and video security systems sold through security dealers. Extract:\n"
        "- is_meeting_notes: false if this email isn't notes from a meeting "
        "(a product update, usage digest, invitation, marketing).\n"
        "- title: the meeting's name.\n"
        "- meeting_date, start_time: when the meeting happened (YYYY-MM-DD, 24-hour "
        "HH:MM) — only if the notes state it, otherwise empty strings.\n"
        "- attendees: people who took part (name; email and organization if shown). "
        "Leave out the notetaker bot.\n"
        "- organizations: the external organizations involved — security dealers, "
        "end users, consultants, partners. Never DMP itself.\n"
        "- type: exactly one of:\n" + TYPE_GUIDE + "\n"
        "- summary: one specific sentence (max ~25 words): products, sites, problems.\n"
        "- outcome: the result or agreed next step, one line (max ~15 words).\n"
        "- action_items: every task assigned — owner (the person's name as written, "
        "or empty), task (short), due (YYYY-MM-DD or empty).\n"
        "- follow_ups: meetings or visits scheduled for a specific date (date, what).\n"
        "Resolve relative dates (\"next Tuesday\") from the date the notes were sent.\n"
        "Respond with ONLY JSON."
    )
    who = (note.get("from") or {}).get("name") or (note.get("from") or {}).get("email") or "?"
    user = (f"Notes email subject: {note.get('subject', '')}\n"
            f"Sent: {sent.strftime('%A')} {note['time'][:10]} {note['time'][11:16]} by {who}\n\n"
            + (note.get("text") or "")[:NOTE_MODEL_CHARS])
    return [{"role": "system", "content": system}, {"role": "user", "content": user}]


def _clip(v, n):
    return re.sub(r"\s+", " ", str(v or "")).strip()[:n]


def _date_or_blank(v):
    try:
        return dt.date.fromisoformat(str(v or "")[:10]).isoformat()
    except ValueError:
        return ""


def _time_or_blank(v):
    m = re.match(r"^\s*(\d{1,2}):(\d{2})", str(v or ""))
    if m and int(m.group(1)) < 24 and int(m.group(2)) < 60:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    return ""


def normalize_note(out, note):
    """Sanitize the model's extraction (types, lengths, dates, list sizes)."""
    out = out if isinstance(out, dict) else {}

    def dicts(key, limit):
        return [x for x in (out.get(key) or []) if isinstance(x, dict)][:limit]

    md = _date_or_blank(out.get("meeting_date"))
    label = _clip(out.get("type"), 40)
    return {
        "is_meeting_notes": out.get("is_meeting_notes") is not False,
        "title": _clip(out.get("title"), 160) or N.clean_note_title(note.get("subject")),
        "meeting_date": md,
        "start_time": _time_or_blank(out.get("start_time")) if md else "",
        "attendees": [{"name": _clip(a.get("name"), 80),
                       "email": _clip(a.get("email"), 120).lower() if "@" in str(a.get("email") or "") else "",
                       "organization": _clip(a.get("organization"), 80)}
                      for a in dicts("attendees", 30) if a.get("name") or a.get("email")],
        "organizations": [o for o in dict.fromkeys(_clip(o, 80) for o in (out.get("organizations") or [])
                                                    if isinstance(o, str)) if o][:8],
        "type": CATEGORY_LABELS[normalize_category(label)] if is_category(label) else "Other",
        "summary": _clip(out.get("summary"), 300),
        "outcome": _clip(out.get("outcome"), 200),
        "action_items": [{"owner": _clip(a.get("owner"), 60), "task": _clip(a.get("task"), 200),
                          "due": _date_or_blank(a.get("due"))}
                         for a in dicts("action_items", 15) if _clip(a.get("task"), 200)],
        "follow_ups": [{"date": _date_or_blank(f.get("date")), "what": _clip(f.get("what"), 160)}
                       for f in dicts("follow_ups", 5) if _date_or_blank(f.get("date"))],
    }


def heuristic_note(note, known_names=()):
    """No-model extraction: headings and bullets, plus keyword Type."""
    ext = N.heuristic_extract(note.get("subject"), note.get("text") or "", note["time"], known_names)
    cat = heuristic_category(f"{ext['title']}\n{ext['summary']}\n{(note.get('text') or '')[:3000]}")
    ext["type"] = CATEGORY_LABELS[cat]
    return ext


# ----------------------------------------------------------------------
# Persistence
# ----------------------------------------------------------------------
def _read_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def _write_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, separators=(",", ":"))
    os.replace(tmp, path)


class Store:
    """User-owned state (dashboard.json) + rebuildable cache (dashboard-cache.json)."""

    def __init__(self, store_file=STORE_FILE, cache_file=CACHE_FILE):
        self.store_file = Path(store_file)
        self.cache_file = Path(cache_file)
        self.lock = threading.RLock()
        self.data = _read_json(self.store_file, {})
        self.data.setdefault("settings", {})
        self.data.setdefault("overrides", {})
        self.data.setdefault("manual", [])
        self.data.setdefault("aliases", {})
        self.data.setdefault("report", {})
        self.data.setdefault("report_drafts", {})
        # Earlier versions used demo/troubleshooting/proposal/other.
        for ov in self.data["overrides"].values():
            if "category" in ov:
                ov["category"] = normalize_category(ov["category"])
        for m in self.data["manual"]:
            m["category"] = normalize_category(m.get("category"))
        self.cache = _read_json(self.cache_file, {})
        for k in ("mails", "meetings", "notes", "classes", "names"):
            self.cache.setdefault(k, {})
        self.cache.setdefault("scans", [])
        self.cache.setdefault("me", {})

    def save(self):
        with self.lock:
            _write_json(self.store_file, self.data)

    def save_cache(self):
        with self.lock:
            _write_json(self.cache_file, self.cache)

    # ---- settings ----
    def settings(self):
        return merge_settings(self.data.get("settings"))

    def save_settings(self, s):
        with self.lock:
            self.data["settings"] = merge_settings(s)
            self.save()
            return self.data["settings"]

    # ---- overrides on auto-detected interactions ----
    def set_override(self, item_id, patch):
        allowed = {"category", "summary", "qty", "hidden", "entities"}
        with self.lock:
            ov = dict(self.data["overrides"].get(item_id, {}))
            ov.pop("at", None)
            for k, v in (patch or {}).items():
                if k not in allowed:
                    continue
                if v is None:
                    ov.pop(k, None)
                elif k == "qty":
                    ov[k] = int(v)
                elif k == "hidden":
                    ov[k] = bool(v)
                elif k == "entities":
                    ov[k] = [str(e) for e in v]
                elif k == "category":
                    if is_category(v):
                        ov[k] = normalize_category(v)
                else:
                    ov[k] = str(v)
            if ov:
                ov["at"] = dt.datetime.now().isoformat(timespec="seconds")
                self.data["overrides"][item_id] = ov
            else:
                self.data["overrides"].pop(item_id, None)
            self.save()
            return ov

    # ---- manual items ----
    def upsert_manual(self, item):
        item = dict(item or {})
        try:
            dt.date.fromisoformat(item.get("date", ""))
        except ValueError:
            raise ValueError("Manual items need a valid date (YYYY-MM-DD)")
        cat = normalize_category(item.get("category") or "other")
        clean = {
            "id": item.get("id") or ("man:" + uuid.uuid4().hex[:12]),
            "kind": "manual",
            "date": item["date"],
            "category": cat,
            "qty": int(item.get("qty", 1)),
            "summary": str(item.get("summary", "")).strip(),
            "entities": [str(e) for e in (item.get("entities") or [])],
            "adjustment": bool(item.get("adjustment")),
        }
        with self.lock:
            lst = self.data["manual"]
            for i, m in enumerate(lst):
                if m.get("id") == clean["id"]:
                    lst[i] = clean
                    break
            else:
                lst.append(clean)
            self.save()
        return clean

    def delete_manual(self, item_id):
        with self.lock:
            before = len(self.data["manual"])
            self.data["manual"] = [m for m in self.data["manual"] if m.get("id") != item_id]
            self.save()
            return before != len(self.data["manual"])

    # ---- companies ----
    def set_alias(self, keys, name):
        name = (name or "").strip()
        with self.lock:
            for k in keys or []:
                if name:
                    self.data["aliases"][k] = name
                else:
                    self.data["aliases"].pop(k, None)
            self.save()

    def add_ignored(self, values):
        with self.lock:
            s = self.settings()
            for v in values or []:
                v = str(v).strip().lower()
                if v and v not in s["ignored"]:
                    s["ignored"].append(v)
            self.data["settings"] = s
            self.save()
            return s


# ----------------------------------------------------------------------
# Outlook reader (Windows / Classic Outlook only)
# ----------------------------------------------------------------------
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PR_HEADERS = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"
PR_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"   # Internet Message-ID
EXTRACT_VERSION = 3             # bump to force re-extraction of cached items
NOTE_EXTRACT_VERSION = 1        # same, for meeting notes read from Outlook

OL_FOLDER_SENT = 5
OL_FOLDER_INBOX = 6
OL_FOLDER_CALENDAR = 9
OL_CLASS_MAIL = 43
OL_CLASS_APPOINTMENT = 26
OL_MAIL_FOLDER = 0              # MAPIFolder.DefaultItemType for mail folders
OL_TO, OL_CC = 1, 2             # MailItem recipient types
OL_REQUIRED, OL_OPTIONAL, OL_RESOURCE = 1, 2, 3   # meeting recipient types
DL_USER_TYPES = {1, 11}         # Exchange DL, Outlook contact-group DL
MAX_WALK = 20000                # safety cap on items per folder


def _naive(t):
    """pywintypes/COM datetime -> naive local datetime (Outlook gives local)."""
    return dt.datetime(t.year, t.month, t.day, t.hour, t.minute, t.second)


def _iso(t):
    return _naive(t).isoformat(timespec="minutes")


def _ol_date(d):
    """Outlook Restrict() wants locale-formatted dates (US format here)."""
    return d.strftime("%m/%d/%Y %I:%M %p")


def _iter_coll(coll):
    try:
        n = coll.Count
    except Exception:
        return
    for i in range(1, n + 1):
        try:
            yield coll.Item(i)
        except Exception:
            continue


class OutlookReader:
    """Pulls a date window of mail + meetings, reusing cached extractions."""

    def __init__(self, progress=None):
        self.progress = progress or (lambda **kw: None)
        self._addr_cache = {}

    # ---- connection ----
    def connect(self):
        import pythoncom
        import pywintypes
        import win32com.client
        pythoncom.CoInitialize()
        try:
            self.app = win32com.client.Dispatch("Outlook.Application")
            self.ns = self.app.GetNamespace("MAPI")
        except pywintypes.com_error as e:
            raise RuntimeError(
                "Couldn't connect to Outlook. Open CLASSIC Outlook (not 'New "
                "Outlook'), let it finish loading, and run this app without "
                f"'Run as administrator'. (COM error: {e})") from e

    def close(self):
        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass

    def me(self):
        name, emails = "", set()
        try:
            cu = self.ns.CurrentUser
            name = cu.Name or ""
            smtp, _ = self._resolve(cu.AddressEntry, getattr(cu, "Address", ""))
            if smtp:
                emails.add(smtp)
        except Exception:
            pass
        try:
            for acct in _iter_coll(self.ns.Accounts):
                a = _norm_email(getattr(acct, "SmtpAddress", ""))
                if a:
                    emails.add(a)
        except Exception:
            pass
        return {"name": name, "emails": sorted(emails)}

    # ---- address resolution (Exchange users show up as X500 paths) ----
    def _resolve(self, ae, raw=""):
        """AddressEntry -> (smtp, is_dl). Cached by the raw address."""
        key = raw or (getattr(ae, "Address", "") if ae is not None else "")
        if key and key in self._addr_cache:
            return self._addr_cache[key]
        smtp, is_dl = "", False
        if ae is not None:
            try:
                is_dl = ae.AddressEntryUserType in DL_USER_TYPES
            except Exception:
                pass
            try:
                etype = (ae.Type or "").upper()
            except Exception:
                etype = ""
            if etype == "EX":
                for getter in (
                    lambda: ae.GetExchangeUser().PrimarySmtpAddress,
                    lambda: ae.GetExchangeDistributionList().PrimarySmtpAddress,
                    lambda: ae.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS),
                ):
                    try:
                        smtp = getter() or ""
                    except Exception:
                        smtp = ""
                    if smtp:
                        break
            else:
                try:
                    smtp = ae.Address or ""
                except Exception:
                    smtp = ""
        if not smtp and "@" in (raw or ""):
            smtp = raw
        smtp = _norm_email(smtp) if "@" in smtp else ""
        result = (smtp, is_dl)
        if key:
            self._addr_cache[key] = result
        return result

    def _recipient(self, r):
        name = getattr(r, "Name", "") or ""
        raw = getattr(r, "Address", "") or ""
        if raw in self._addr_cache:
            smtp, is_dl = self._addr_cache[raw]
        else:
            smtp = ""
            try:   # fastest path: the recipient row already carries SMTP
                smtp = r.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) or ""
            except Exception:
                pass
            ae = None
            try:
                ae = r.AddressEntry
            except Exception:
                pass
            if smtp and "@" in smtp:
                is_dl = False
                try:
                    is_dl = ae.AddressEntryUserType in DL_USER_TYPES if ae is not None else False
                except Exception:
                    pass
                smtp = _norm_email(smtp)
                if raw:
                    self._addr_cache[raw] = (smtp, is_dl)
            else:
                smtp, is_dl = self._resolve(ae, raw)
        rec = {"name": name, "email": smtp}
        if is_dl:
            rec["dl"] = True
        return rec

    def _sender(self, item):
        name = getattr(item, "SenderName", "") or ""
        smtp = ""
        try:
            smtp = item.PropertyAccessor.GetProperty(PR_SENDER_SMTP) or ""
        except Exception:
            pass
        if "@" not in smtp:
            try:
                if (item.SenderEmailType or "").upper() == "EX":
                    smtp, _ = self._resolve(item.Sender, item.SenderEmailAddress or "")
                else:
                    smtp = item.SenderEmailAddress or ""
            except Exception:
                smtp = ""
        return {"name": name, "email": _norm_email(smtp) if "@" in smtp else ""}

    def _is_bulk(self, item):
        try:
            h = (item.PropertyAccessor.GetProperty(PR_HEADERS) or "").lower()
        except Exception:
            return False
        if not h:
            return False
        return ("\nlist-unsubscribe:" in h or "\nlist-id:" in h
                or re.search(r"\nprecedence:\s*(bulk|list|junk)", h) is not None
                or re.search(r"\nauto-submitted:\s*auto-", h) is not None)

    # ---- mail ----
    def _extract_mail(self, item, direction, when):
        rec = {"kind": "mail", "dir": direction, "time": _iso(when),
               "subject": str(getattr(item, "Subject", "") or "")}
        try:
            rec["conv"] = str(item.ConversationID or "")
        except Exception:
            rec["conv"] = ""
        # Message-ID survives moves between folders (EntryID doesn't), so
        # per-message edits stay attached when mail gets filed.
        try:
            rec["msgid"] = str(item.PropertyAccessor.GetProperty(PR_MESSAGE_ID) or "")
        except Exception:
            rec["msgid"] = ""
        rec["v"] = EXTRACT_VERSION
        rec["from"] = self._sender(item) if direction == "in" else {}
        to, cc = [], []
        try:
            recips = item.Recipients
            if recips.Count > MAX_RECIPIENTS:
                rec["mass"] = True
            else:
                for r in _iter_coll(recips):
                    t = getattr(r, "Type", OL_TO)
                    if t == OL_TO:
                        to.append(self._recipient(r))
                    elif t == OL_CC:
                        cc.append(self._recipient(r))
        except Exception:
            pass
        rec["to"], rec["cc"] = to, cc
        rec["bulk"] = direction == "in" and self._is_bulk(item)
        try:
            rec["body"] = clean_body(str(item.Body or ""))
        except Exception:
            rec["body"] = ""
        return rec

    def _walk_mail_folder(self, folder, direction, start, end, cache, seen, label):
        items = folder.Items
        field = "[SentOn]" if direction == "out" else "[ReceivedTime]"
        items.Sort(field, True)                 # newest first
        item = items.GetFirst()
        walked = 0
        while item is not None and walked < MAX_WALK:
            walked += 1
            try:
                when = item.SentOn if direction == "out" else item.ReceivedTime
                when_dt = _naive(when)
                if when_dt < start:
                    break                       # sorted desc: past the window
                if when_dt < end and item.Class == OL_CLASS_MAIL and \
                        str(getattr(item, "MessageClass", "IPM.Note")).startswith("IPM.Note"):
                    eid = item.EntryID
                    lm = _iso(item.LastModificationTime)
                    hit = cache.get(eid)
                    if hit is None or hit.get("lm") != lm or hit.get("dir") != direction \
                            or hit.get("v") != EXTRACT_VERSION:
                        hit = self._extract_mail(item, direction, when)
                        hit["lm"] = lm
                        cache[eid] = hit
                    seen.add(eid)
                    if len(seen) % 25 == 0:
                        self.progress(message=f"Reading mail — {label}", done=len(seen))
            except Exception:
                pass
            item = items.GetNext()

    def scan_mail(self, start, end, cache, include_subfolders=True, exclude=()):
        """Update `cache` (EntryID -> record) for [start, end). Returns seen IDs.
        Folders whose EntryID is in `exclude` (the meeting-notes folder) and
        their subfolders are skipped."""
        seen = set()
        inbox = self.ns.GetDefaultFolder(OL_FOLDER_INBOX)
        folders = [(inbox, "in", "Inbox")]
        if include_subfolders:
            stack = list(_iter_coll(inbox.Folders))
            while stack:
                f = stack.pop()
                try:
                    if getattr(f, "EntryID", None) in exclude:
                        continue
                    if f.DefaultItemType == OL_MAIL_FOLDER:
                        folders.append((f, "in", f.Name))
                        stack.extend(_iter_coll(f.Folders))
                except Exception:
                    continue
        folders.append((self.ns.GetDefaultFolder(OL_FOLDER_SENT), "out", "Sent Items"))
        for i, (f, direction, label) in enumerate(folders, 1):
            self.progress(message=f"Reading mail — {label} ({i}/{len(folders)})")
            try:
                self._walk_mail_folder(f, direction, start, end, cache, seen, label)
            except Exception:
                continue
        return seen

    # ---- meeting notes ----
    def find_folder(self, path):
        """'Meeting Notes' or 'Inbox/Clients/Notes' -> MAPIFolder or None.
        Looked up under the Inbox, then the mailbox's top level, then (for a
        bare name) anywhere under the Inbox."""
        parts = [p.strip() for p in re.split(r"[\\/]+", path or "") if p.strip()]
        if not parts:
            return None
        inbox = self.ns.GetDefaultFolder(OL_FOLDER_INBOX)
        roots = [inbox]
        if parts[0].lower() == "inbox":
            parts = parts[1:]
        else:
            try:
                roots.append(inbox.Parent)
            except Exception:
                pass
        if not parts:
            return None                     # the Inbox itself can't be the notes folder

        def child(folder, name):
            for c in _iter_coll(folder.Folders):
                try:
                    if (c.Name or "").strip().lower() == name.lower():
                        return c
                except Exception:
                    continue
            return None

        for root in roots:
            f = root
            for part in parts:
                f = child(f, part) if f is not None else None
            if f is not None:
                return f
        if len(parts) == 1:
            stack = list(_iter_coll(inbox.Folders))
            while stack:
                f = stack.pop(0)
                try:
                    if (f.Name or "").strip().lower() == parts[0].lower():
                        return f
                    stack.extend(_iter_coll(f.Folders))
                except Exception:
                    continue
        return None

    @staticmethod
    def folder_tree(folder):
        out, stack = [], [folder]
        while stack:
            f = stack.pop()
            out.append(f)
            stack.extend(_iter_coll(f.Folders))
        return out

    def _note_files(self, item, budget):
        """Text of attached notes files (.txt/.md/.vtt/.srt/.docx/.pdf)."""
        texts, names = [], []
        try:
            atts = list(_iter_coll(item.Attachments))
        except Exception:
            return texts, names
        for a in atts:
            if budget <= 0:
                break
            try:
                name = str(a.FileName or "")
                ext = os.path.splitext(name)[1].lower()
                if ext not in N.ATTACHMENT_TYPES or (getattr(a, "Size", 0) or 0) > N.ATTACHMENT_MAX_BYTES:
                    continue
                d = tempfile.mkdtemp(prefix="wat-note-")
                path = os.path.join(d, "attachment" + ext)
                try:
                    a.SaveAsFile(path)
                    with open(path, "rb") as fh:
                        data = fh.read()
                finally:
                    try:
                        os.remove(path)
                        os.rmdir(d)
                    except OSError:
                        pass
                text = N.clean_note_text(N.attachment_text(name, data), budget)
                if text:
                    texts.append(f"[Attached file: {name}]\n{text}")
                    names.append(name)
                    budget -= len(text)
            except Exception:
                continue
        return texts, names

    def _extract_note(self, item, when):
        rec = {"kind": "note", "time": _iso(when),
               "subject": str(getattr(item, "Subject", "") or ""),
               "from": self._sender(item), "v": NOTE_EXTRACT_VERSION}
        try:
            rec["msgid"] = str(item.PropertyAccessor.GetProperty(PR_MESSAGE_ID) or "")
        except Exception:
            rec["msgid"] = ""
        try:
            body = N.clean_note_text(str(item.Body or ""))
        except Exception:
            body = ""
        files, names = self._note_files(item, N.NOTE_TEXT_MAX - len(body))
        rec["text"] = "\n\n".join([body] + files)[:N.NOTE_TEXT_MAX]
        rec["files"] = names
        return rec

    def scan_notes(self, start, end, cache, folder):
        """Notes received in [start, end) in `folder` and its subfolders.
        Updates `cache` (EntryID -> record); returns the IDs seen."""
        seen = set()
        for f in self.folder_tree(folder):
            self.progress(message=f"Reading meeting notes — {getattr(f, 'Name', '')}")
            try:
                items = f.Items
                items.Sort("[ReceivedTime]", True)
                item = items.GetFirst()
            except Exception:
                continue
            walked = 0
            while item is not None and walked < MAX_WALK:
                walked += 1
                try:
                    when = item.ReceivedTime
                    when_dt = _naive(when)
                    if when_dt < start:
                        break
                    if when_dt < end and item.Class == OL_CLASS_MAIL:
                        eid = item.EntryID
                        lm = _iso(item.LastModificationTime)
                        hit = cache.get(eid)
                        if hit is None or hit.get("lm") != lm or hit.get("v") != NOTE_EXTRACT_VERSION:
                            hit = self._extract_note(item, when)
                            hit["lm"] = lm
                            cache[eid] = hit
                        seen.add(eid)
                except Exception:
                    pass
                item = items.GetNext()
        return seen

    # ---- calendar ----
    def _extract_meeting(self, appt, start_t, end_t):
        rec = {"kind": "meeting", "time": _iso(start_t),
               "minutes": int((_naive(end_t) - _naive(start_t)).total_seconds() // 60),
               "subject": str(getattr(appt, "Subject", "") or ""),
               "location": str(getattr(appt, "Location", "") or "")}
        org = {"name": str(getattr(appt, "Organizer", "") or ""), "email": ""}
        try:
            oae = appt.GetOrganizer()
            if oae is not None:
                org["name"] = oae.Name or org["name"]
                org["email"], _ = self._resolve(oae, getattr(oae, "Address", ""))
        except Exception:
            pass
        rec["organizer"] = org
        req, opt = [], []
        try:
            recips = appt.Recipients
            if recips.Count <= MAX_RECIPIENTS * 3:
                for r in _iter_coll(recips):
                    t = getattr(r, "Type", OL_REQUIRED)
                    if t == OL_REQUIRED:
                        req.append(self._recipient(r))
                    elif t == OL_OPTIONAL:
                        opt.append(self._recipient(r))
            else:
                rec["mass"] = True
        except Exception:
            pass
        rec["required"], rec["optional"] = req, opt
        try:
            raw = str(appt.Body or "")
        except Exception:
            raw = ""
        rec["body"] = clean_body(raw, MEETING_CUTS, 900)
        rec["online"] = bool(ONLINE_MEETING.search(raw) or ONLINE_MEETING.search(rec["location"]))
        rec["v"] = EXTRACT_VERSION
        return rec

    def scan_calendar(self, start, end, cache):
        self.progress(message="Reading calendar")
        seen = set()
        cal = self.ns.GetDefaultFolder(OL_FOLDER_CALENDAR)
        items = cal.Items
        items.Sort("[Start]")
        items.IncludeRecurrences = True
        found = items.Restrict(f"[Start] < '{_ol_date(end)}' AND [End] > '{_ol_date(start)}'")
        appt = found.GetFirst()
        walked = 0
        while appt is not None and walked < 3000:
            walked += 1
            try:
                st, en = appt.Start, appt.End
                st_dt = _naive(st)
                if st_dt >= end:
                    break
                if (st_dt >= start and appt.Class == OL_CLASS_APPOINTMENT
                        and not appt.AllDayEvent
                        and appt.MeetingStatus not in (0, 5, 7)     # non-meeting / canceled
                        and appt.ResponseStatus != 4):               # declined
                    try:
                        gid = appt.GlobalAppointmentID or appt.EntryID
                    except Exception:
                        gid = appt.EntryID
                    occ = f"{gid}|{_iso(st)}"
                    lm = _iso(appt.LastModificationTime)
                    hit = cache.get(occ)
                    if hit is None or hit.get("lm") != lm or hit.get("v") != EXTRACT_VERSION:
                        hit = self._extract_meeting(appt, st, en)
                        hit["lm"] = lm
                        hit["id"] = occ
                        cache[occ] = hit
                    seen.add(occ)
            except Exception:
                pass
            appt = found.GetNext()
        return seen


# ----------------------------------------------------------------------
# Engine — background scans, classification, data for the UI
# ----------------------------------------------------------------------
class DashboardEngine:
    def __init__(self, store=None, chat_fn=None, ai_lock=None,
                 ai_ready=None, reader_factory=OutlookReader):
        self.store = store or Store()
        self.chat_fn = chat_fn               # (messages, schema) -> dict
        self.ai_lock = ai_lock or threading.Lock()
        self.ai_ready = ai_ready or (lambda: chat_fn is not None)
        self.reader_factory = reader_factory
        self._status = {"state": "idle"}
        self._slock = threading.Lock()
        self._thread = None
        self.now = dt.datetime.now           # overridable in tests
        self._scan_mutex = threading.Lock()  # one Outlook scan at a time

    # ---- status ----
    def _set(self, **kw):
        with self._slock:
            self._status.update(kw)

    def status(self):
        with self._slock:
            return dict(self._status)

    # ---- scanning ----
    def start_scan(self, start_iso, end_iso, force=False):
        start, end = _window(start_iso, end_iso)
        with self._slock:
            if self._thread and self._thread.is_alive():
                return {"busy": True, "status": dict(self._status)}
            self._status = {"state": "running", "message": "Connecting to Outlook…",
                            "start": start_iso, "end": end_iso,
                            "done": None, "total": None}
            self._thread = threading.Thread(
                target=self._run_scan, args=(start, end, start_iso, end_iso, force),
                daemon=True)
            self._thread.start()
        return {"ok": True}

    def scan_blocking(self, start_iso, end_iso, force=False):
        """Run a scan on the calling thread (used by the status-report job)."""
        start, end = _window(start_iso, end_iso)
        self._set(state="running", message="Reading Outlook…", start=start_iso, end=end_iso,
                  done=None, total=None)
        self._run_scan(start, end, start_iso, end_iso, force)
        s = self.status()
        if s.get("state") == "error":
            raise RuntimeError(s.get("message") or "Outlook scan failed")
        return s

    def _run_scan(self, start, end, start_iso, end_iso, force):
        with self._scan_mutex:
            self._run_scan_locked(start, end, start_iso, end_iso, force)

    def _run_scan_locked(self, start, end, start_iso, end_iso, force):
        st = self.store
        s_iso, e_iso = start.isoformat(timespec="minutes"), end.isoformat(timespec="minutes")
        try:
            # Notes for the window's last meetings can arrive the next day, and
            # this window's first notes may belong to the evening before.
            n_end = end + dt.timedelta(days=1)
            n_e_iso = n_end.isoformat(timespec="minutes")
            c_start = start - dt.timedelta(days=1)
            c_iso = c_start.isoformat(timespec="minutes")
            reader = self.reader_factory(progress=lambda **kw: self._set(**kw))
            reader.connect()
            try:
                me = reader.me()
                settings = st.settings()
                folder_name = settings["notes_folder"]
                nfolder = reader.find_folder(folder_name) if folder_name else None
                exclude = ({getattr(f, "EntryID", None) for f in reader.folder_tree(nfolder)}
                           if nfolder is not None else set())
                with st.lock:
                    mails, meets = dict(st.cache["mails"]), dict(st.cache["meetings"])
                    notes = dict(st.cache["notes"])
                if force:
                    # Re-extract everything in the window; keep the rest of the cache.
                    mails = {k: v for k, v in mails.items() if not (s_iso <= v["time"] < e_iso)}
                    meets = {k: v for k, v in meets.items() if not (c_iso <= v["time"] < e_iso)}
                    notes = {k: v for k, v in notes.items() if not (s_iso <= v["time"] < n_e_iso)}
                seen_m = reader.scan_mail(start, end, mails,
                                          settings["include_inbox_subfolders"], exclude)
                seen_c = reader.scan_calendar(c_start, end, meets)
                seen_n = reader.scan_notes(start, n_end, notes, nfolder) if nfolder is not None else None
            finally:
                reader.close()

            cutoff = (dt.datetime.now() - dt.timedelta(days=CACHE_KEEP_DAYS)).isoformat()
            # Drop window items that no longer exist (deleted/moved), and old ones.
            mails = {k: v for k, v in mails.items()
                     if v["time"] >= cutoff and (k in seen_m or not (s_iso <= v["time"] < e_iso))}
            meets = {k: v for k, v in meets.items()
                     if v["time"] >= cutoff and (k in seen_c or not (c_iso <= v["time"] < e_iso))}
            if seen_n is not None:
                notes = {k: v for k, v in notes.items()
                         if v["time"] >= cutoff and (k in seen_n or not (s_iso <= v["time"] < n_e_iso))}
            with st.lock:
                st.cache["mails"], st.cache["meetings"] = mails, meets
                st.cache["notes"] = notes
                st.cache["notes_folder"] = {"name": folder_name, "found": nfolder is not None}
                if me.get("emails") or me.get("name"):
                    st.cache["me"] = me
                st.cache["scans"] = (st.cache["scans"] + [{
                    "start": start_iso, "end": end_iso,
                    "at": dt.datetime.now().isoformat(timespec="seconds")}])[-60:]
                st.save_cache()

            warn = self._extract_notes(start, n_end, force)
            self._classify_window(start, end, force)
            if folder_name and nfolder is None:
                warn = (f"Meeting notes folder “{folder_name}” wasn't found under your "
                        "Inbox — check dashboard Settings")
            self._set(state="done", message=warn, done=None, total=None,
                      finished=dt.datetime.now().isoformat(timespec="seconds"))
        except Exception as e:
            self._set(state="error", message=str(e))

    def _known_names(self, settings, me):
        """Names a heuristic note parser can trust as action-item owners."""
        return [me.get("name", "")] + [p["name"] for p in settings["tracked_people"]]

    def _extract_notes(self, start, end, force=False):
        """Read new/changed notes received in [start, end) with the model
        (keyword parsing without it). Returns a warning message or ''."""
        st = self.store
        s_iso, e_iso = start.isoformat(timespec="minutes"), end.isoformat(timespec="minutes")
        use_ai = bool(self.chat_fn) and self.ai_ready()
        with st.lock:
            me = dict(st.cache.get("me") or {})
            todo = [k for k, v in st.cache["notes"].items()
                    if s_iso <= v["time"] < e_iso and (
                        force or v.get("ext_v") != NOTE_EXT_VERSION
                        or (use_ai and v.get("ext_src") != "llm"))]
        if not todo:
            return ""
        known = self._known_names(st.settings(), me)
        me_name = display_name(me.get("name", ""))
        failed = 0
        for n, key in enumerate(todo, 1):
            with st.lock:
                note = dict(st.cache["notes"].get(key) or {})
            if not note:
                continue
            ext, src = None, "heuristic"
            if use_ai:
                self._set(message=f"Reading meeting notes with the local model — {n}/{len(todo)}",
                          done=n - 1, total=len(todo))
                try:
                    with self.ai_lock:
                        out = self.chat_fn(note_messages(note, me_name), NOTE_SCHEMA)
                    ext, src = normalize_note(out, note), "llm"
                except Exception:
                    failed += 1
            if ext is None:
                ext = heuristic_note(note, known)
            with st.lock:
                rec = st.cache["notes"].get(key)
                if rec is not None:
                    rec.update(ext=ext, ext_src=src, ext_v=NOTE_EXT_VERSION)
                st.save_cache()               # model calls are slow: keep progress
        if failed:
            return f"{failed} meeting note(s) couldn't be read by the model — keyword parsing used"
        return ""

    def _company_names(self, mails, meets, settings, me, aliases, ai_names):
        """Known companies (key -> display name) for resolving names in notes."""
        who = People(settings, me)
        keys = set(aliases) | set(ai_names)
        for m in mails:
            for p in [m.get("from") or {}] + m.get("to", []) + m.get("cc", []):
                kind, ek = who.classify(p)
                if kind == "external":
                    keys.add(ek[5:])
        for mt in meets:
            for p in _attendee_people(mt):
                kind, ek = who.classify(p)
                if kind == "external":
                    keys.add(ek[5:])
        return {k: aliases.get(k) or ai_names.get(k) or derived_company_name(k) for k in keys}

    def _window_items(self, start, end):
        st = self.store
        s_iso, e_iso = start.isoformat(timespec="minutes"), end.isoformat(timespec="minutes")
        ctx = (start - dt.timedelta(days=1)).isoformat(timespec="minutes")
        n_end = (end + dt.timedelta(days=1)).isoformat(timespec="minutes")
        settings = st.settings()
        with st.lock:
            mails = [dict(v, eid=k) for k, v in st.cache["mails"].items() if s_iso <= v["time"] < e_iso]
            # The day before is included only so this morning's notes can be
            # linked to last night's meeting instead of becoming a new one.
            meets = [v for v in st.cache["meetings"].values() if ctx <= v["time"] < e_iso]
            notes = [dict(v, eid=k, id=_hash(v.get("msgid") or k))
                     for k, v in st.cache["notes"].items() if s_iso <= v["time"] < n_end]
            me = dict(st.cache.get("me") or {})
            aliases, ai_names = dict(st.data["aliases"]), dict(st.cache["names"])
        if not settings["notes_folder"]:
            notes = []
        known = self._known_names(settings, me)
        for n in notes:
            if not n.get("ext"):            # not read yet: parse it on the fly
                n["ext"], n["ext_src"] = heuristic_note(n, known), "heuristic"
        resolve = make_org_resolver(self._company_names(mails, meets, settings, me, aliases, ai_names),
                                    settings["internal_domains"])
        return build_interactions(mails, meets, settings, me, now=self.now(), notes=notes,
                                  window=(s_iso, e_iso), resolve_org=resolve)

    def _classify_window(self, start, end, force=False):
        st = self.store
        items = self._window_items(start, end)
        use_ai = bool(self.chat_fn) and self.ai_ready()
        todo, queued = [], set()
        for it in items:
            # Messages in one thread share a ckey: classify each thread once.
            # Unassigned-only threads aren't worth a model call.
            if not it["_tents"] or it["ckey"] in queued:
                continue
            if (it.get("notes") or {}).get("src") == "llm":
                continue        # the model already categorized it from its notes
            c = st.cache["classes"].get(it["ckey"])
            stale = c is None or c.get("cv") != CLASS_VERSION
            if force or stale or (use_ai and c.get("src") != "llm"):
                todo.append(it)
                queued.add(it["ckey"])
        if not todo:
            return
        if not use_ai:
            with st.lock:
                for it in todo:
                    st.cache["classes"][it["ckey"]] = self._heuristic(it)
                st.save_cache()
            return

        batches = [todo[i:i + CLASSIFY_BATCH] for i in range(0, len(todo), CLASSIFY_BATCH)]
        failed = 0
        for n, batch in enumerate(batches, 1):
            self._set(message=f"Categorizing with the local model — batch {n}/{len(batches)}",
                      done=n - 1, total=len(batches))
            results = {}
            try:
                with self.ai_lock:
                    out = self.chat_fn(classify_messages(batch), CLASSIFY_SCHEMA)
                for r in (out or {}).get("items", []):
                    try:
                        results[int(r.get("id")) - 1] = r
                    except (TypeError, ValueError):
                        continue
            except Exception:
                failed += 1
            now = dt.datetime.now().isoformat(timespec="seconds")
            with st.lock:
                for i, it in enumerate(batch):
                    r = results.get(i)
                    label = str((r or {}).get("category") or "").strip()
                    if r and (label == "ignore" or is_category(label)):
                        st.cache["classes"][it["ckey"]] = {
                            "category": "ignore" if label == "ignore" else normalize_category(label),
                            "summary": str(r.get("summary") or "").strip()[:200],
                            "src": "llm", "cv": CLASS_VERSION, "at": now}
                        for c in r.get("companies") or []:
                            k = str(c.get("key", "")).strip().lower()
                            nm = str(c.get("name", "")).strip()
                            if k and nm and k not in st.cache["names"] and \
                                    ("cust:" + k) in it["_tents"]:
                                st.cache["names"][k] = nm[:80]
                    elif (st.cache["classes"].get(it["ckey"]) or {}).get("cv") != CLASS_VERSION:
                        st.cache["classes"][it["ckey"]] = self._heuristic(it)
                self._prune_classes()
                st.save_cache()
        if failed:
            self._set(message=f"{failed} model batch(es) failed — keyword fallback used for those")

    @staticmethod
    def _heuristic(it):
        return {"category": heuristic_category(it["_input"], _internal_only(it["_tents"])),
                "summary": "", "src": "heuristic", "cv": CLASS_VERSION,
                "at": dt.datetime.now().isoformat(timespec="seconds")}

    def _prune_classes(self, keep=6000):
        c = self.store.cache["classes"]
        if len(c) > keep:
            for k, _ in sorted(c.items(), key=lambda kv: kv[1].get("at", ""))[:len(c) - keep]:
                c.pop(k, None)

    # ---- data for the UI ----
    def get_data(self, start_iso, end_iso):
        start, end = _window(start_iso, end_iso)
        st = self.store
        items = self._window_items(start, end)
        with st.lock:
            classes = st.cache["classes"]
            ai_names = dict(st.cache["names"])
            aliases = dict(st.data["aliases"])
            overrides = st.data["overrides"]
            manual = [dict(m) for m in st.data["manual"]
                      if start_iso <= m.get("date", "") <= end_iso]
            scans = list(st.cache["scans"])
            me = dict(st.cache.get("me") or {})

        out_items, keys, person_for_key = [], set(), {}
        for it in items:
            c = classes.get(it["ckey"])
            if c:
                cat = c["category"]
                it["category"] = "other" if cat == "ignore" else normalize_category(cat)
                it["auto_hidden"] = cat == "ignore"
                it["summary"] = c.get("summary") or ""
                # Categorized under an older category set: shown mapped until
                # the next refresh re-runs it.
                it["src"] = c.get("src", "") if c.get("cv") == CLASS_VERSION else "pending"
            else:
                it["category"] = heuristic_category(it["_input"], _internal_only(it["_tents"]))
                it["auto_hidden"] = False
                it["summary"] = ""
                it["src"] = "pending" if it["_tents"] else "heuristic"
            nt = it.get("notes")
            if nt:
                # Meeting notes describe a meeting better than its invite.
                if nt.get("src") == "llm":
                    it["category"] = normalize_category(nt.get("type"))
                    it["auto_hidden"] = False
                    it["src"] = "notes"
                if nt.get("summary"):
                    it["summary"] = nt["summary"]
            it.pop("_input", None)
            it.pop("_tents", None)
            for k in it["entities"]:
                if k.startswith("cust:"):
                    keys.add(k[5:])
                    names = it["people"].get(k) or []
                    if names and k[5:] not in person_for_key:
                        person_for_key[k[5:]] = names[0]
            out_items.append(it)

        for m in manual:
            for k in m.get("entities", []):
                if k.startswith("cust:"):
                    keys.add(k[5:])
        for ov in overrides.values():
            for k in ov.get("entities", []) or []:
                if k.startswith("cust:"):
                    keys.add(k[5:])

        companies = {}
        for k in keys | set(aliases):
            if k in aliases:
                companies[k] = {"name": aliases[k], "src": "alias"}
            elif k in ai_names:
                companies[k] = {"name": ai_names[k], "src": "ai"}
            else:
                companies[k] = {"name": derived_company_name(k, person_for_key.get(k, "")),
                                "src": "derived"}

        ids = {it["id"] for it in out_items}
        covered = [s for s in scans if s["start"] <= start_iso and s["end"] >= end_iso]
        settings = st.settings()
        with st.lock:
            nf = dict(st.cache.get("notes_folder") or {})
        with_notes = [it for it in out_items if it.get("notes")]
        notes_info = {
            "folder": settings["notes_folder"],
            "found": nf.get("found") if nf.get("name") == settings["notes_folder"] else None,
            "linked": sum(1 for it in with_notes if not it.get("from_notes")),
            "standalone": sum(1 for it in with_notes if it.get("from_notes")),
            "keyword": sum(1 for it in with_notes if it["notes"].get("src") != "llm"),
        }
        return {
            "start": start_iso, "end": end_iso,
            "items": out_items,
            "manual": manual,
            "overrides": {k: v for k, v in overrides.items() if k in ids},
            "companies": companies,
            "settings": settings,
            "notes_info": notes_info,
            "me": me,
            "scanned_at": covered[-1]["at"] if covered else None,
            "ai_ready": bool(self.chat_fn) and self.ai_ready(),
            "categories": CATEGORIES,
            "category_labels": CATEGORY_LABELS,
        }

    # ---- meeting notes for one day, for the Log entry ingest ----
    def notes_for_day(self, day_iso):
        """Scan Outlook for the day and return its meetings that have notes
        (dashboard edits applied; hidden ones left out)."""
        if not self.store.settings()["notes_folder"]:
            return []
        self.scan_blocking(day_iso, day_iso)
        data = self.get_data(day_iso, day_iso)
        out = []
        for e in effective_items(data):
            nt = e.get("notes")
            if not nt or e["hidden"]:
                continue
            names = []
            for k in e["entities"]:
                if k.startswith("cust:"):
                    names.append((data["companies"].get(k[5:]) or {}).get("name") or derived_company_name(k[5:]))
                elif k.startswith("int:"):
                    names += [display_name(n) for n in e["people"].get(k, [])] if k == OTHER_INTERNAL else [k[4:]]
            out.append({"time": e.get("time", ""), "title": e["subject"],
                        "summary": e.get("summary") or nt.get("summary", ""),
                        "outcome": nt.get("outcome", ""),
                        "action_items": nt.get("action_items", [])[:6],
                        "with": ", ".join(dict.fromkeys(names))[:200],
                        "type": CATEGORY_LABELS.get(e["category"], "Other")})
        return out

    # ---- booked meetings, for the status report's planning sections ----
    def planned(self, start_iso, end_iso):
        """Meetings booked in a (future) window, attributed like the dashboard."""
        start, end = _window(start_iso, end_iso)
        st = self.store
        s_iso, e_iso = start.isoformat(timespec="minutes"), end.isoformat(timespec="minutes")
        with st.lock:
            meets = [v for v in st.cache["meetings"].values() if s_iso <= v["time"] < e_iso]
            me = dict(st.cache.get("me") or {})
        items = build_interactions([], meets, st.settings(), me, now=end)
        raw = {"mtg:" + _hash(m["id"]): m for m in meets}
        for it in items:
            m = raw.get(it["id"], {})
            it["location"] = m.get("location", "")
            it["online"] = bool(m.get("online"))
            it["agenda"] = (m.get("body") or "")[:300]
            it.pop("_input", None)
            it.pop("_tents", None)
        return items



def _window(start_iso, end_iso):
    """Inclusive date strings -> [start 00:00, day-after-end 00:00)."""
    s = dt.date.fromisoformat(start_iso)
    e = dt.date.fromisoformat(end_iso)
    if e < s:
        s, e = e, s
    return (dt.datetime(s.year, s.month, s.day),
            dt.datetime(e.year, e.month, e.day) + dt.timedelta(days=1))


# ----------------------------------------------------------------------
# Helpers shared with status_report.py
# ----------------------------------------------------------------------
def display_name(name):
    """'Doe, Jane' -> 'Jane Doe' (Outlook's Last, First form)."""
    name = re.sub(r"\(.*?\)", "", name or "").strip()
    if "," in name:
        last, first = name.split(",", 1)
        name = f"{first.strip()} {last.strip()}"
    return name


def effective_items(data):
    """
    Apply the user's overrides and add manual items — the Python twin of the
    page's dashEffItems(), so the report counts exactly what the chart shows.
    Hidden items are kept but flagged; callers filter on 'hidden'.
    """
    out = []
    for it in data["items"]:
        ov = data["overrides"].get(it["id"], {})
        e = dict(it)
        e["category"] = normalize_category(ov.get("category") or it["category"])
        if "summary" in ov:
            e["summary"] = ov["summary"]
        e["qty"] = int(ov.get("qty", 1))
        e["hidden"] = bool(ov.get("hidden", it.get("auto_hidden", False)))
        e["entities"] = list(ov.get("entities", it["entities"]))
        e["auto"] = True
        out.append(e)
    for m in data["manual"]:
        e = dict(m)
        e.update(auto=False, hidden=False, kind="adjustment" if m.get("adjustment") else "manual")
        out.append(e)
    return out
