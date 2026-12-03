#!/usr/bin/env python3
"""
status_report.py — drafts and writes the FSE Weekly Status Report.

Two halves:

1. DRAFTING (StatusReporter.start_draft) — for a chosen week (Monday–Sunday):
     * reads Outlook through the dashboard engine (this week + the next two),
     * This Week's Recap: turns the week's interactions (email threads,
       meetings, manual items, logged notes) into at most 12 rows. The local
       model merges duplicates, drops trivia, picks the Type and writes the
       outcome; account names and the Sales contact come from the data, not
       the model (contact = tracked people such as your RSMs, else any other
       DMP person on it),
     * Next Week / 2 Weeks Out: booked meetings, with Travel inferred from
       the location (address -> Y, Teams/Zoom -> N, otherwise TBD),
     * Risks / Follow-ups: suggested from meeting-note action items and from
       threads waiting on you or on someone else — off by default until you
       tick them,
     * meeting notes also feed the recap (summary, outcome, action items) and
       add dated follow-ups they mention to Next Week / 2 Weeks Out (unticked),
     * a one-sentence summary.
   Without the model it still drafts, using keyword rules.

2. WRITING (fill_template) — fills a copy of the user's template file:
   header cells are found by their labels and table columns by their headers,
   so small template revisions keep working. Tables grow by inserting rows
   when there are more rows than the template has; tables, dropdowns,
   formulas, print area and row heights below are shifted to match. Existing
   formulas (the gray "Numbers" cells) are never overwritten.

The template itself is NOT part of this repo — the user picks it once.
"""

import copy
import datetime as dt
import os
import re
import threading
import uuid
from pathlib import Path

import dashboard as D
import meeting_notes as N

TYPES = [D.CATEGORY_LABELS[c] for c in D.CATEGORIES]     # report "Type" strings
TRAVEL = ["Y", "N", "TBD"]
MAX_RECAP_ROWS = 12
MAX_CANDIDATES = 60
MAX_RISK_CANDIDATES = 15
MAX_NOTE_RISKS = 10
DRAFTS_KEPT = 30

# Table name in the template -> draft section, and header (prefix match,
# case-insensitive) -> draft field.
TABLES = {"Activities": "recap", "NextWeek": "next", "TwoWeeksOut": "two", "Risks": "risks"}
COLUMNS = {
    "recap": [("date", "date"), ("dealer / account", "account"), ("type", "type"),
              ("sales contact", "contact"), ("outcome", "outcome")],
    "plan": [("date", "date"), ("planned activity", "activity"), ("type", "type"),
             ("dealer / account", "account"), ("notes", "notes"), ("travel", "travel")],
    "risks": [("raised", "raised"), ("item", "item"), ("owner", "owner"),
              ("due", "due"), ("ask", "ask")],
}
DATE_FIELDS = {"date", "raised", "due"}


# ----------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------
def monday_of(day):
    if isinstance(day, str):
        day = dt.date.fromisoformat(day)
    return day - dt.timedelta(days=day.weekday())


def _rid():
    return uuid.uuid4().hex[:8]


def _iso_date(s):
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except ValueError:
        return None


ADDRESS = re.compile(
    r"\b\d{1,6}\s+(?:[A-Za-z0-9.'-]+\s+){0,4}(?:st|street|ave|avenue|rd|road|blvd|"
    r"boulevard|dr|drive|ln|lane|way|pkwy|parkway|hwy|highway|ct|court|pl|place|"
    r"cir|circle|ter|terrace|pike)\b\.?", re.I)
CITY_STATE = re.compile(
    r"\b[A-Z][a-zA-Z.'-]+(?:\s[A-Z][a-zA-Z.'-]+)*,\s*(?:A[LKZR]|C[AOT]|D[EC]|FL|GA|HI|"
    r"I[ADLN]|K[SY]|LA|M[ADEINOST]|N[CDEHJMVY]|O[HKR]|PA|RI|S[CD]|T[NX]|UT|V[AT]|"
    r"W[AIVY])\b")
ONLINE_WORDS = re.compile(r"\b(teams|zoom|webex|online|virtual|phone|call|bridge)\b|https?://", re.I)


def infer_travel(location, online=False):
    """Physical address/city -> Y; online meeting -> N; anything else -> TBD."""
    loc = (location or "").strip()
    if ADDRESS.search(loc) or CITY_STATE.search(loc):
        return "Y"
    if online or D.ONLINE_MEETING.search(loc) or ONLINE_WORDS.search(loc):
        return "N"
    return "TBD"


def _people_for(item, tracked):
    """(tracked names in settings order, other DMP names) on an item."""
    keys = item.get("entities", [])
    rsms = [n for n in tracked if ("int:" + n) in keys]
    others = []
    for k in keys:
        if k == D.OTHER_INTERNAL:
            others += [D.display_name(n) for n in item.get("people", {}).get(k, [])]
        elif k.startswith("int:") and k[4:] not in tracked:
            others.append(k[4:])
    return rsms, others


def _join_unique(names, limit=3):
    seen, out = set(), []
    for n in names:
        if n and n.lower() not in seen:
            seen.add(n.lower())
            out.append(n)
    return ", ".join(out[:limit])


# ----------------------------------------------------------------------
# Drafting: candidates -> rows
# ----------------------------------------------------------------------
def build_candidates(data, settings, log_entries, week_start, week_end):
    """
    Everything that might deserve a recap row. Email messages are regrouped
    into their threads (one candidate per conversation); meetings, manual
    items and logged notes are one candidate each.
    """
    tracked = [p["name"] for p in settings["tracked_people"]]
    companies = data.get("companies", {})

    def cname(key):
        return (companies.get(key) or {}).get("name") or D.derived_company_name(key)

    def accounts_of(entities):
        return [cname(k[5:]) for k in entities if k.startswith("cust:")]

    items = [e for e in D.effective_items(data)
             if not e["hidden"] and e.get("qty", 1) > 0 and e.get("kind") != "adjustment"
             and week_start <= e["date"] <= week_end]

    threads, out = {}, []
    for e in items:
        if e.get("kind") == "email":
            if e["entities"]:
                threads.setdefault(e.get("tid") or e["id"], []).append(e)
            continue
        rsms, others = _people_for(e, tracked)
        nt = e.get("notes") or {}
        weight = 20
        if e.get("kind") == "meeting":
            if not e["entities"]:
                continue
            if e.get("from_notes"):
                kind = "meeting (from its AI meeting notes; not on the calendar)"
            else:
                kind = (f"meeting, {e.get('minutes', 0)} min, {e.get('attendees', 0)} people"
                        + (", with AI meeting notes" if nt else ""))
            text = f"{e['subject']} — {e['summary']}" if e.get("summary") else e["subject"]
            if nt.get("outcome"):
                text += f"; outcome: {nt['outcome']}"
            acts = [(a["owner"] + ": " if a.get("owner") else "") + a["task"]
                    for a in nt.get("action_items", [])[:3]]
            if acts:
                text += "; action items: " + " | ".join(acts)
            weight = 110 if nt else 100
        else:
            kind = "task" if D.OTHER_TASKS in e["entities"] else "manual entry"
            text = e.get("summary") or ""
        out.append({"kind": kind, "date": e["date"], "accounts": accounts_of(e["entities"]),
                    "rsms": rsms, "others": others,
                    "type": D.CATEGORY_LABELS.get(e["category"], "Other"), "text": text,
                    "outcome": nt.get("outcome", ""), "weight": weight, "ids": [e["id"]]})

    for msgs in threads.values():
        msgs.sort(key=lambda m: (m["date"], m.get("time", "")))
        ents, rsms, others = [], [], []
        for m in msgs:
            ents += [k for k in m["entities"] if k not in ents]
            r, o = _people_for(m, tracked)
            rsms += r
            others += o
        last = msgs[-1]
        text = last.get("summary") or last["subject"]
        if last.get("summary"):
            text = f"{last['subject']} — {last['summary']}"
        sample = next((m.get("detail") for m in reversed(msgs) if m.get("detail")), "")
        if sample:
            text += f' (e.g. "{sample[:120]}")'
        out.append({"kind": f"email thread, {len(msgs)} message(s) this week",
                    "date": last["date"], "first": msgs[0]["date"],
                    "accounts": accounts_of(ents),
                    "rsms": [n for n in tracked if n in rsms], "others": others,
                    "type": D.CATEGORY_LABELS.get(last["category"], "Other"),
                    "text": text, "weight": 10 + len(msgs), "ids": [m["id"] for m in msgs]})

    for le in log_entries or []:
        d = str(le.get("date", ""))
        if week_start <= d <= week_end and (le.get("notes") or le.get("type")):
            out.append({"kind": f"logged note ({le.get('type', '')})", "date": d,
                        "accounts": [], "rsms": [], "others": [], "type": "",
                        "text": le.get("notes", ""), "weight": 30, "ids": []})

    out.sort(key=lambda c: (-c["weight"], c["date"]))
    out = out[:MAX_CANDIDATES]
    out.sort(key=lambda c: (c["date"], -c["weight"]))
    for i, c in enumerate(out, 1):
        c["n"] = i
    return out


RECAP_SCHEMA = {
    "type": "object",
    "properties": {
        "summary": {"type": "string"},
        "rows": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "sources": {"type": "array", "items": {"type": "integer"}},
                    "date": {"type": "string"},
                    "account": {"type": "string"},
                    "type": {"type": "string", "enum": TYPES},
                    "outcome": {"type": "string"},
                },
                "required": ["sources", "type", "outcome"],
            },
        },
    },
    "required": ["summary", "rows"],
}


def _candidate_line(c):
    when = c["date"] if not c.get("first") or c["first"] == c["date"] else f"{c['first']}..{c['date']}"
    dmp = _join_unique(c["rsms"] + c["others"], 4) or "—"
    acct = ", ".join(c["accounts"]) or "—"
    typ = f" · current type: {c['type']}" if c["type"] else ""
    return f"[{c['n']}] {when} · {c['kind']} · account: {acct} · DMP: {dmp}{typ} · {c['text'][:420]}"


def recap_messages(candidates, week_start):
    system = (
        "You prepare the \"This Week's Recap\" table of a DMP Field Sales Engineer's "
        "weekly status report (DMP makes intrusion, access control and video "
        "security systems). Below are numbered candidate activities from the "
        f"engineer's email, calendar and notes for the week of {week_start}.\n\n"
        f"Produce AT MOST {MAX_RECAP_ROWS} rows, one per real activity:\n"
        "- Merge candidates that are the same activity (same account and topic) "
        "into one row and list every merged candidate number in 'sources'.\n"
        "- Meetings with a customer or a DMP sales manager normally get their own row.\n"
        "- Skip trivial items: scheduling only, FYIs, thank-yous, automated mail.\n"
        "- 'account': the customer organization's name as given (it may be a "
        "dealer or an end user); empty string for purely internal work.\n"
        "- 'type': exactly one of these:\n" + D.TYPE_GUIDE + "\n"
        "- 'outcome': the outcome or next step, one concrete line (max ~15 words).\n"
        "- 'date': YYYY-MM-DD — the meeting date, or the key day of a thread.\n"
        "Also write 'summary': ONE sentence (max ~30 words) on the week for "
        "leadership — concrete accounts and results, no filler.\n\n"
        'Respond with ONLY JSON: {"summary": "...", "rows": [{"sources": [1, 4], '
        '"date": "YYYY-MM-DD", "account": "...", "type": "Demo", "outcome": "..."}]}'
    )
    user = "Candidates:\n" + "\n".join(_candidate_line(c) for c in candidates)
    return [{"role": "system", "content": system}, {"role": "user", "content": user}]


def _recap_row(cands, date, account, typ, outcome):
    rsms = [n for c in cands for n in c["rsms"]]
    others = [n for c in cands for n in c["others"]]
    return {"id": _rid(), "include": True, "date": date, "account": account,
            "type": typ if typ in TYPES else "Other",
            "contact": _join_unique(rsms) or _join_unique(others),
            "outcome": outcome, "sources": [i for c in cands for i in c["ids"]]}


def recap_from_model(out, candidates, week_start, week_end):
    by_n = {c["n"]: c for c in candidates}
    rows = []
    for r in (out or {}).get("rows", [])[:MAX_RECAP_ROWS]:
        cands = [by_n[n] for n in r.get("sources") or [] if isinstance(n, int) and n in by_n]
        date = str(r.get("date") or "")[:10]
        if not (_iso_date(date) and week_start <= date <= week_end):
            date = max((c["date"] for c in cands), default=week_start)
        account = str(r.get("account") or "").strip()
        if not account and cands:
            accts = [a for c in cands for a in c["accounts"]]
            account = accts[0] if accts else ""
        outcome = str(r.get("outcome") or "").strip() or \
            next((c["outcome"] for c in cands if c.get("outcome")), "")
        rows.append(_recap_row(cands, date, account, r.get("type"), outcome))
    rows.sort(key=lambda r: r["date"])
    return rows, str((out or {}).get("summary") or "").strip()


def recap_fallback(candidates):
    """No model: meetings first, then the busiest threads, up to the cap."""
    picked = sorted((c for c in candidates
                     if c["accounts"] or c["rsms"] or c["others"] or c["kind"].startswith("logged")),
                    key=lambda c: -c["weight"])[:MAX_RECAP_ROWS]
    rows = [_recap_row([c], c["date"], c["accounts"][0] if c["accounts"] else "",
                       c["type"] or "Other", c.get("outcome") or c["text"][:140]) for c in picked]
    rows.sort(key=lambda r: r["date"])
    return rows


PLURALS = {
    "Demo": ("demo", "demos"), "Design Review": ("design review", "design reviews"),
    "Discovery": ("discovery call", "discovery calls"),
    "Dealer Training": ("dealer training", "dealer trainings"), "POC": ("POC", "POCs"),
    "Internal": ("internal item", "internal items"), "Other": ("other activity", "other activities"),
}


def summary_fallback(rows):
    if not rows:
        return ""
    accounts = {r["account"] for r in rows if r["account"]}
    counts = {}
    for r in rows:
        counts[r["type"]] = counts.get(r["type"], 0) + 1
    parts = [f"{n} {PLURALS.get(t, ('activity', 'activities'))[0 if n == 1 else 1]}"
             for t, n in sorted(counts.items(), key=lambda kv: -kv[1])]
    return (f"{len(rows)} activities across {len(accounts)} account"
            f"{'' if len(accounts) == 1 else 's'} this week: " + ", ".join(parts) + ".")


# ---- planned weeks ----
PLAN_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "type": {"type": "string", "enum": TYPES},
                    "activity": {"type": "string"},
                    "notes": {"type": "string"},
                },
                "required": ["id", "type", "activity"],
            },
        }
    },
    "required": ["items"],
}


def plan_messages(meetings):
    system = (
        "These are upcoming meetings on a DMP Field Sales Engineer's calendar. "
        "For each numbered meeting return: 'type' — exactly one of:\n" + D.TYPE_GUIDE +
        "\n'activity' — a short name for the planned activity (max ~8 words); "
        "'notes' — purpose or prep in a few words (may be empty).\n"
        'Respond with ONLY JSON: {"items": [{"id": 1, "type": "Demo", '
        '"activity": "...", "notes": "..."}]}'
    )
    lines = []
    for i, m in enumerate(meetings, 1):
        acct = ", ".join(m["_accounts"]) or "—"
        lines.append(f"[{i}] {m['date']} {m.get('time', '')} · {m['subject']} · account: {acct}"
                     f" · {m.get('attendees', 0)} people"
                     + (f" · agenda: {m['agenda'][:200]}" if m.get("agenda") else ""))
    return [{"role": "system", "content": system},
            {"role": "user", "content": "\n".join(lines)}]


def plan_rows(meetings, settings, companies, model_out=None):
    tracked = [p["name"] for p in settings["tracked_people"]]
    by_id = {}
    for r in (model_out or {}).get("items", []):
        try:
            by_id[int(r.get("id"))] = r
        except (TypeError, ValueError):
            continue
    rows = []
    for i, m in enumerate(meetings, 1):
        r = by_id.get(i, {})
        rsms, others = _people_for(m, tracked)
        who = _join_unique(rsms) or _join_unique(others)
        typ = r.get("type") if r.get("type") in TYPES else \
            D.CATEGORY_LABELS[D.heuristic_category(
                f"{m['subject']}\n{m.get('agenda', '')}", D._internal_only(m["entities"]))]
        notes = str(r.get("notes") or "").strip()
        if who and who.lower() not in notes.lower():
            notes = (notes + "; " if notes else "") + f"with {who}"
        travel = infer_travel(m.get("location"), m.get("online"))
        if travel == "Y" and m.get("location") and m["location"] not in notes:
            notes = (notes + "; " if notes else "") + m["location"]
        rows.append({"id": _rid(), "include": True, "date": m["date"],
                     "activity": str(r.get("activity") or m["subject"]).strip()[:120],
                     "type": typ, "account": ", ".join(m["_accounts"]),
                     "notes": notes[:200], "travel": travel})
    return rows


# ---- risks / follow-ups ----
RISK_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "source": {"type": "integer"},
                    "item": {"type": "string"},
                    "owner": {"type": "string"},
                    "due": {"type": "string"},
                    "ask": {"type": "string"},
                },
                "required": ["source", "item", "owner", "due", "ask"],
            },
        }
    },
    "required": ["items"],
}


def risk_candidates(mails, settings, me, now, fse_name):
    """
    Threads that look unresolved:
      * the last message came TO you (To line), from a person, >1 day ago
      * the last message is yours, asks a question, and >2 days passed
    """
    who = D.People(settings, me)
    threads = {}
    for m in mails:
        if D.NOISE_SUBJECT.match(m.get("subject") or "") or m.get("bulk"):
            continue
        threads.setdefault(D._thread_key(m), []).append(m)
    out = []
    now_iso = now.isoformat(timespec="minutes")
    day_ago = (now - dt.timedelta(days=1)).isoformat(timespec="minutes")
    two_days = (now - dt.timedelta(days=2)).isoformat(timespec="minutes")
    for msgs in threads.values():
        msgs.sort(key=lambda m: m["time"])
        last = msgs[-1]
        if last["time"] > now_iso:
            continue
        subject = D.clean_subject(last.get("subject")) or "(no subject)"
        if last["dir"] == "in":
            sender = last.get("from") or {}
            kind, _ = who.classify(sender)
            if kind in ("skip", "me") or last.get("mass") or last["time"] > day_ago:
                continue
            if not any(who.is_me(r) for r in last.get("to", [])):
                continue
            name = D.display_name(sender.get("name") or sender.get("email", ""))
            out.append({"waiting_on": fse_name or "me", "other": name, "subject": subject,
                        "date": last["time"][:10], "body": last.get("body", "")[:300],
                        "fallback": f"Reply to {name} re: {subject}"})
        elif "?" in (last.get("body") or "") and last["time"] <= two_days:
            people = [p for p in last.get("to", []) if who.classify(p)[0] in ("external", "internal")]
            if not people:
                continue
            name = _join_unique([D.display_name(p.get("name") or p.get("email", "")) for p in people], 2)
            out.append({"waiting_on": name, "other": name, "subject": subject,
                        "date": last["time"][:10], "body": last.get("body", "")[:300],
                        "fallback": f"Waiting on {name} re: {subject}"})
    out.sort(key=lambda c: c["date"], reverse=True)
    out = out[:MAX_RISK_CANDIDATES]
    for i, c in enumerate(out, 1):
        c["n"] = i
    return out


def risk_messages(cands, fse_name):
    system = (
        "These email threads look unresolved for a DMP Field Sales Engineer "
        f"named {fse_name or 'the engineer'}. List ONLY real open issues or "
        "follow-ups worth tracking on a weekly report (skip pleasantries and "
        "anything already handled). For each: 'source' — its number; 'item' — the "
        "issue in a few words; 'owner' — who must act (the engineer's name if it's "
        "on them, else the other person); 'due' — YYYY-MM-DD if a date was "
        "requested or promised, otherwise \"none\"; 'ask' — who you need and what "
        "(max ~15 words). Return an empty list if nothing qualifies.\n"
        'Respond with ONLY JSON: {"items": [{"source": 1, "item": "...", '
        '"owner": "...", "due": "none", "ask": "..."}]}'
    )
    lines = [f"[{c['n']}] {c['date']} · waiting on: {c['waiting_on']} · subject: {c['subject']}"
             f" · last message: {c['body'][:240]}" for c in cands]
    return [{"role": "system", "content": system},
            {"role": "user", "content": "\n".join(lines)}]


def risk_rows(cands, model_out=None):
    by_n = {c["n"]: c for c in cands}
    rows = []
    if model_out is not None:
        for r in model_out.get("items", []):
            c = by_n.get(r.get("source"))
            if not c:
                continue
            due = str(r.get("due") or "none").strip()
            rows.append({"id": _rid(), "include": False, "raised": c["date"],
                         "item": str(r.get("item") or c["fallback"]).strip()[:160],
                         "owner": str(r.get("owner") or c["waiting_on"]).strip(),
                         "due": due if _iso_date(due) else "none",
                         "ask": str(r.get("ask") or "").strip()[:160]})
        return rows
    return [{"id": _rid(), "include": False, "raised": c["date"], "item": c["fallback"],
             "owner": c["waiting_on"], "due": "none", "ask": ""} for c in cands]


# ---- from meeting notes ----
def _account_of(e, companies):
    for k in e["entities"]:
        if k.startswith("cust:"):
            return (companies.get(k[5:]) or {}).get("name") or D.derived_company_name(k[5:])
    return ""


def note_risk_rows(data, week_start, week_end, fse_name, my_names):
    """The week's meeting-note action items as Risks / Follow-ups suggestions
    (unticked). Your own items are owned by you with no ask; others' items
    become an ask of that person."""
    companies = data.get("companies", {})
    rows = []
    items = [e for e in D.effective_items(data)
             if e.get("notes") and not e["hidden"] and week_start <= e["date"] <= week_end]
    items.sort(key=lambda e: (e["date"], e.get("time", "")), reverse=True)
    for e in items:
        acct = _account_of(e, companies)
        for a in e["notes"].get("action_items", []):
            owner, task = (a.get("owner") or "").strip(), a["task"]
            mine = bool(owner) and any(N.same_person(owner, m) for m in my_names if m)
            rows.append({"id": _rid(), "include": False, "raised": e["date"],
                         "item": (f"{acct}: {task}" if acct else task)[:160],
                         "owner": (fse_name or owner) if mine else owner,
                         "due": a.get("due") or "none",
                         "ask": "" if mine or not owner else f"{owner}: {task}"[:160]})
    return rows[:MAX_NOTE_RISKS]


def note_followups(data, week_start, week_end):
    """Dated follow-ups mentioned in the week's meeting notes."""
    companies = data.get("companies", {})
    out = []
    for e in D.effective_items(data):
        nt = e.get("notes")
        if not nt or e["hidden"] or not (week_start <= e["date"] <= week_end):
            continue
        for f in nt.get("follow_ups", []):
            if _iso_date(f.get("date")) and f.get("what"):
                out.append({"date": f["date"], "what": f["what"], "account": _account_of(e, companies),
                            "subject": e["subject"]})
    return out


def add_followup_rows(rows, followups, start, end):
    """Append follow-ups dated in [start, end] (unticked) unless the calendar
    already has that account on that day."""
    for f in followups:
        if not (start <= f["date"] <= end):
            continue
        dup = any(r["date"] == f["date"] and (not f["account"] or
                                              r.get("account", "").lower() == f["account"].lower())
                  for r in rows)
        if dup:
            continue
        rows.append({"id": _rid(), "include": False, "date": f["date"], "activity": f["what"][:120],
                     "type": D.CATEGORY_LABELS[D.heuristic_category(f["what"])],
                     "account": f["account"], "notes": f"From meeting notes: {f['subject']}"[:200],
                     "travel": "TBD"})
    rows.sort(key=lambda r: r["date"])
    return rows


# ----------------------------------------------------------------------
# Writing the workbook
# ----------------------------------------------------------------------
def _openpyxl():
    import openpyxl
    from openpyxl.utils.cell import range_boundaries, get_column_letter
    from openpyxl.worksheet.cell_range import MultiCellRange
    return openpyxl, range_boundaries, get_column_letter, MultiCellRange


def _ref(b):
    from openpyxl.utils.cell import get_column_letter
    return f"{get_column_letter(b[0])}{b[1]}:{get_column_letter(b[2])}{b[3]}"


def _shift(b, at, n, grow=True):
    """Bounds after inserting n rows at row `at`. Ranges that end on the row
    just above the insertion point grow with it (that's the table/dropdown
    being extended); ranges entirely below move down."""
    min_col, min_row, max_col, max_row = b
    if min_row >= at:
        return (min_col, min_row + n, max_col, max_row + n)
    if grow and max_row >= at - 1:
        return (min_col, min_row, max_col, max_row + n)
    return b


_A1 = re.compile(r"(?<![A-Za-z_\[\]!.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(A-Za-z_])")


def shift_formula(formula, at, n):
    """Move same-sheet A1 references at/below row `at` down by n rows.
    Text in quotes and structured references (Table[Col]) are left alone."""
    parts = re.split(r'("(?:[^"]|"")*")', formula)
    for i in range(0, len(parts), 2):
        parts[i] = _A1.sub(
            lambda m: f"{m.group(1)}{m.group(2)}{m.group(3)}"
                      f"{int(m.group(4)) + n if int(m.group(4)) >= at else m.group(4)}",
            parts[i])
    return "".join(parts)


def insert_rows(ws, at, n, style_row):
    """Insert n styled rows at row `at`, keeping everything below consistent."""
    openpyxl, range_boundaries, get_column_letter, MultiCellRange = _openpyxl()
    from openpyxl.formatting.formatting import ConditionalFormattingList

    # Merged ranges below the insertion point: unmerge now, re-merge shifted.
    moved_merges = []
    for mcr in list(ws.merged_cells.ranges):
        if mcr.min_row >= at:
            moved_merges.append(_shift(mcr.bounds, at, n, grow=False))
            ws.unmerge_cells(str(mcr))
    heights = {r: d.height for r, d in ws.row_dimensions.items() if d.height is not None}

    ws.insert_rows(at, n)

    for b in moved_merges:
        ws.merge_cells(_ref(b))
    for r in list(ws.row_dimensions.keys()):
        if r >= at:
            ws.row_dimensions[r].height = None
    for r, h in heights.items():
        ws.row_dimensions[r + n if r >= at else r].height = h
    for r in range(at, at + n):
        ws.row_dimensions[r].height = heights.get(style_row)
        for c in range(1, ws.max_column + 1):
            src = ws.cell(style_row, c)
            if src.has_style:
                ws.cell(r, c)._style = copy.copy(src._style)

    for t in ws.tables.values():
        t.ref = _ref(_shift(range_boundaries(t.ref), at, n))
        if t.autoFilter is not None:
            t.autoFilter.ref = t.ref
    for dv in ws.data_validations.dataValidation:
        dv.sqref = MultiCellRange(" ".join(
            _ref(_shift(range_boundaries(str(cr)), at, n)) for cr in dv.sqref.ranges))
    old_cf = ws.conditional_formatting
    new_cf = ConditionalFormattingList()
    for cf in old_cf:
        rng = " ".join(_ref(_shift(range_boundaries(str(cr)), at, n)) for cr in cf.sqref.ranges)
        for rule in cf.rules:
            new_cf.add(rng, rule)
    ws.conditional_formatting = new_cf
    if ws.print_area:
        areas = []
        for a in ws.print_area if isinstance(ws.print_area, list) else str(ws.print_area).split(","):
            rng = a.split("!")[-1].replace("$", "")
            areas.append(_ref(_shift(range_boundaries(rng), at, n)))
        ws.print_area = areas[0] if len(areas) == 1 else areas
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.value = shift_formula(cell.value, at, n)
    for img in getattr(ws, "_images", []):
        anchor = img.anchor
        frm = getattr(anchor, "_from", None)
        if frm is not None and frm.row + 1 >= at:
            frm.row += n
            to = getattr(anchor, "to", None)
            if to is not None:
                to.row += n


def _report_sheet(wb):
    for ws in wb.worksheets:
        if "Activities" in ws.tables:
            return ws
    raise ValueError("This template has no 'Activities' table — is it the FSE status report template?")


def _find_label(ws, label, max_row=15):
    for row in ws.iter_rows(min_row=1, max_row=max_row):
        for c in row:
            if isinstance(c.value, str) and c.value.strip().lower() == label.lower():
                return c
    return None


def _value_cell_right(ws, label_cell):
    """First cell to the right of a label (merged ranges resolve to their anchor)."""
    target = ws.cell(label_cell.row, label_cell.column + 1)
    for mcr in ws.merged_cells.ranges:
        if target.coordinate in mcr:
            return ws.cell(mcr.min_row, mcr.min_col)
    return target


def list_validation_items(ws, coordinate):
    for dv in ws.data_validations.dataValidation:
        if dv.type == "list" and coordinate in dv.sqref and dv.formula1 and dv.formula1.startswith('"'):
            return dv, [x.strip() for x in dv.formula1.strip('"').split(",") if x.strip()]
    return None, []


def check_template(path):
    """None if `path` is a usable report template, else a message."""
    openpyxl = _openpyxl()[0]
    try:
        wb = openpyxl.load_workbook(path)
    except Exception:
        return "Couldn't open that file as an Excel workbook (.xlsx)."
    try:
        ws = _report_sheet(wb)
    except ValueError as e:
        return str(e)
    missing = [n for n in TABLES if n not in ws.tables]
    if missing:
        return "The template is missing these tables: " + ", ".join(missing)
    return None


def template_regions(path):
    """Region choices from the template's dropdown (for the UI)."""
    openpyxl = _openpyxl()[0]
    try:
        wb = openpyxl.load_workbook(path)
        ws = _report_sheet(wb)
        label = _find_label(ws, "Region")
        if not label:
            return []
        return list_validation_items(ws, _value_cell_right(ws, label).coordinate)[1]
    except Exception:
        return []


def _write_row(ws, row_idx, colmap, values):
    for col, field in colmap:
        v = values.get(field, "")
        if field in DATE_FIELDS:
            d = _iso_date(v)
            v = d if d else (str(v).strip() or None)
        else:
            v = str(v).strip() if v not in (None, "") else None
        ws.cell(row_idx, col).value = v


def fill_template(template_path, out_path, header, sections):
    """
    header:   {week_of: date, fse, region, summary, se_requests_open}
    sections: {recap|next|two|risks: [row dicts]} — only included rows.
    """
    openpyxl, range_boundaries, _, _ = _openpyxl()
    wb = openpyxl.load_workbook(template_path)
    ws = _report_sheet(wb)

    # ---- header (found by label text) ----
    for label, key in (("Week of", "week_of"), ("FSE", "fse"), ("Region", "region"),
                       ("Summary", "summary")):
        lc = _find_label(ws, label)
        if lc is None or header.get(key) in (None, ""):
            continue
        cell = _value_cell_right(ws, lc)
        cell.value = header[key]
        if key == "region":
            dv, items = list_validation_items(ws, cell.coordinate)
            if dv is not None and header[key] not in items:
                # e.g. a new region not yet in the template's dropdown
                joined = ",".join(items + [header[key]])
                if len(joined) <= 253:
                    dv.formula1 = f'"{joined}"'
    se = str(header.get("se_requests_open", "")).strip()
    lc = _find_label(ws, "SE requests open")
    if lc is not None and se.isdigit():
        ws.cell(lc.row + 1, lc.column).value = int(se)

    # ---- tables, top to bottom (growing one shifts the ones below) ----
    order = sorted((n for n in ws.tables if n in TABLES),
                   key=lambda n: range_boundaries(ws.tables[n].ref)[1])
    for name in order:
        section = TABLES[name]
        rows = sections.get(section) or []
        t = ws.tables[name]
        min_col, min_row, max_col, max_row = range_boundaries(t.ref)
        spec = COLUMNS["plan" if section in ("next", "two") else section]
        colmap = []
        for c in range(min_col, max_col + 1):
            head = str(ws.cell(min_row, c).value or "").strip().lower()
            for prefix, field in spec:
                if head.startswith(prefix):
                    colmap.append((c, field))
                    break
        capacity = max_row - min_row
        if len(rows) > capacity:
            insert_rows(ws, max_row + 1, len(rows) - capacity, style_row=max_row)
            min_col, min_row, max_col, max_row = range_boundaries(ws.tables[name].ref)
        for i in range(max_row - min_row):
            _write_row(ws, min_row + 1 + i, colmap, rows[i] if i < len(rows) else {})

    wb.calculation.fullCalcOnLoad = True     # Excel recomputes the gray counts on open
    Path(out_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return str(out_path)


def report_path(folder, fse, week_of, today=None):
    """<folder>/<YYYY>/FSEStatusReport_<FSE>_Week-<Monday>_v<N>_<saved>.xlsx,
    with N one higher than any existing version for that week."""
    today = today or dt.date.today()
    compact = re.sub(r"[^A-Za-z0-9]+", "", fse or "") or "FSE"
    stem = f"FSEStatusReport_{compact}_Week-{week_of.isoformat()}"
    year_dir = Path(folder) / str(week_of.year)
    versions = []
    if year_dir.is_dir():
        for p in year_dir.iterdir():
            m = re.match(re.escape(stem) + r"_v(\d+)_", p.name)
            if m:
                versions.append(int(m.group(1)))
    return year_dir / f"{stem}_v{max(versions, default=0) + 1}_{today.isoformat()}.xlsx"


# ----------------------------------------------------------------------
# The job runner the app talks to
# ----------------------------------------------------------------------
class StatusReporter:
    def __init__(self, engine):
        self.engine = engine
        self.store = engine.store
        self._status = {"state": "idle"}
        self._lock = threading.Lock()
        self._thread = None

    # ---- settings & drafts ----
    def settings(self):
        r = dict(self.store.data.get("report") or {})
        me = self.store.cache.get("me") or {}
        r.setdefault("fse_name", D.display_name(me.get("name", "")))
        r.setdefault("region", "")
        r.setdefault("template_path", "")
        r.setdefault("save_folder", "")
        return r

    def save_settings(self, patch):
        allowed = {"fse_name", "region", "template_path", "save_folder"}
        with self.store.lock:
            r = self.settings()
            for k, v in (patch or {}).items():
                if k in allowed:
                    r[k] = str(v or "").strip()
            self.store.data["report"] = r
            self.store.save()
        return r

    def get(self, week):
        monday = monday_of(week).isoformat()
        s = self.settings()
        regions = template_regions(s["template_path"]) if s["template_path"] else []
        return {"week": monday, "settings": s,
                "draft": self.store.data["report_drafts"].get(monday),
                "regions": regions, "types": TYPES, "travel": TRAVEL,
                "template_ok": bool(s["template_path"]) and Path(s["template_path"]).is_file()}

    def save_draft(self, draft):
        monday = monday_of(draft["week"]).isoformat()
        draft["week"] = monday
        with self.store.lock:
            drafts = self.store.data["report_drafts"]
            drafts[monday] = draft
            for old in sorted(drafts)[:-DRAFTS_KEPT]:
                drafts.pop(old, None)
            self.store.save()
        return draft

    # ---- background drafting ----
    def status(self):
        with self._lock:
            return dict(self._status)

    def _set(self, **kw):
        with self._lock:
            self._status.update(kw)

    def start_draft(self, week, log_entries=None):
        monday = monday_of(week)
        with self._lock:
            if self._thread and self._thread.is_alive():
                return {"busy": True}
            self._status = {"state": "running", "message": "Reading Outlook…", "week": monday.isoformat()}
            self._thread = threading.Thread(target=self._run, args=(monday, log_entries or []),
                                            daemon=True)
            self._thread.start()
        return {"ok": True}

    def _chat(self, messages, schema):
        eng = self.engine
        if not (eng.chat_fn and eng.ai_ready()):
            return None
        try:
            with eng.ai_lock:
                return eng.chat_fn(messages, schema)
        except Exception:
            return None

    def _run(self, monday, log_entries):
        try:
            self.save_draft(self.draft(monday, log_entries))
            self._set(state="done", message="")
        except Exception as e:
            self._set(state="error", message=str(e))

    def draft(self, monday, log_entries=None, scan=True):
        """Build a draft for the week starting `monday` (also callable directly)."""
        eng = self.engine
        sunday = monday + dt.timedelta(days=6)
        w_start, w_end = monday.isoformat(), sunday.isoformat()
        if scan:
            self._set(message="Reading Outlook for this week…")
            eng.scan_blocking(w_start, w_end)
            self._set(message="Reading your calendar for the next two weeks…")
            eng.scan_blocking((monday + dt.timedelta(days=7)).isoformat(),
                              (monday + dt.timedelta(days=20)).isoformat())
        settings = self.store.settings()
        rs = self.settings()
        data = eng.get_data(w_start, w_end)
        notes = []

        # This week's recap + summary
        self._set(message="Drafting This Week's Recap…")
        cands = build_candidates(data, settings, log_entries, w_start, w_end)
        out = self._chat(recap_messages(cands, w_start), RECAP_SCHEMA) if cands else None
        if out is not None:
            recap, summary = recap_from_model(out, cands, w_start, w_end)
        else:
            recap, summary = recap_fallback(cands), ""
            if cands:
                notes.append("local model unavailable — recap drafted with keyword rules")
        summary = summary or summary_fallback(recap)

        # Next week / two weeks out
        self._set(message="Drafting the next two weeks…")
        followups = note_followups(data, w_start, w_end)
        plans = {}
        for key, offset in (("next", 7), ("two", 14)):
            s = monday + dt.timedelta(days=offset)
            meetings = [m for m in eng.planned(s.isoformat(), (s + dt.timedelta(days=6)).isoformat())
                        if m["entities"]]
            for m in meetings:
                m["_accounts"] = [(data["companies"].get(k[5:]) or {}).get("name")
                                  or D.derived_company_name(k[5:])
                                  for k in m["entities"] if k.startswith("cust:")]
            meetings.sort(key=lambda m: (m["date"], m.get("time", "")))
            plan_out = self._chat(plan_messages(meetings), PLAN_SCHEMA) if meetings else None
            plans[key] = add_followup_rows(plan_rows(meetings, settings, data["companies"], plan_out),
                                           followups, s.isoformat(),
                                           (s + dt.timedelta(days=6)).isoformat())

        # Risks / follow-ups (suggestions, unticked)
        self._set(message="Looking for open follow-ups…")
        now = eng.now()
        lookback = (monday - dt.timedelta(days=7)).isoformat()
        with self.store.lock:
            mails = [dict(v, eid=k) for k, v in self.store.cache["mails"].items()
                     if lookback <= v["time"][:10] <= w_end]
            me = dict(self.store.cache.get("me") or {})
        rc = risk_candidates(mails, settings, me, min(now, dt.datetime.combine(sunday, dt.time(23, 59))),
                             rs["fse_name"])
        risk_out = self._chat(risk_messages(rc, rs["fse_name"]), RISK_SCHEMA) if rc else None
        risks = note_risk_rows(data, w_start, w_end, rs["fse_name"], [rs["fse_name"], me.get("name", "")]) \
            + risk_rows(rc, risk_out)

        return {"week": w_start, "summary": summary, "se_requests_open": "",
                "recap": recap, "next": plans["next"], "two": plans["two"], "risks": risks,
                "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
                "ai": out is not None, "note": "; ".join(notes)}

    # ---- writing ----
    def generate(self, draft):
        s = self.settings()
        if not s["template_path"] or not Path(s["template_path"]).is_file():
            raise ValueError("Choose the report template file first (Report settings).")
        if not s["save_folder"]:
            raise ValueError("Choose a folder to save reports in (Report settings).")
        if not s["fse_name"]:
            raise ValueError("Enter your name for the report header (Report settings).")
        monday = monday_of(draft["week"])
        header = {"week_of": monday, "fse": s["fse_name"], "region": s["region"],
                  "summary": draft.get("summary", ""),
                  "se_requests_open": draft.get("se_requests_open", "")}
        sections = {k: [r for r in draft.get(k, []) if r.get("include", True)]
                    for k in ("recap", "next", "two", "risks")}
        path = report_path(s["save_folder"], s["fse_name"], monday)
        return fill_template(s["template_path"], path, header, sections)
