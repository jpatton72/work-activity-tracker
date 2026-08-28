#!/usr/bin/env python3
"""
weekly_report.py — generates a DMP-format weekly report (.xlsx) from tracker records.

Replicates the layout of the "Weekly Report" tab: Arial 10, bold+underlined
section headers, label column A / wide wrapped notes column C.

VP-level content model:
  - "Highlights" holds ONE summary sentence built from exact per-category
    counts (see summarize_counts) — editable in the app before generation.
  - "This Week" Mon–Fri rows each hold one "main event" line, suggested by
    the app and edited by the user before generation.
  - Lowlights / Other Activity / Next Week / Two Weeks Out are laid out as
    in the template for manual completion in Excel.

Custom activity categories are handled everywhere: known default categories
get natural phrasing in the summary sentence; any other category falls back
to a clean generic form ("logged 3 <Category> entries").
"""

import datetime as dt
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

FONT = "Arial"
SZ = 10

F_PLAIN = Font(name=FONT, size=SZ)
F_BOLD = Font(name=FONT, size=SZ, bold=True)
F_HEADER = Font(name=FONT, size=SZ, bold=True, underline="single")

WRAP_TOP = Alignment(wrap_text=True, vertical="top")
WRAP_LEFT = Alignment(wrap_text=True, horizontal="left", vertical="top")
CENTER = Alignment(horizontal="center")
RIGHT = Alignment(horizontal="right")

COL_A_WIDTH = 34.5    # label column      (template: 8832/256)
COL_B_WIDTH = 2.5     # spacer            (template: 640/256)
COL_C_WIDTH = 91.8    # notes column      (template: 23509/256)

CHARS_PER_LINE = 88   # rough wrap estimate for row-height calculation

# Default categories that get natural phrasing in the summary sentence.
T_MAJOR = "Vertical Markets major/complex issues"
T_MINOR = "Vertical Markets minor issues"
T_SALES = "Vertical Markets sales assistance"
T_CALLS = "Recurring Project Calls"
T_WEBINARS = "Other Webinars"
T_REGIONAL = "Regional issues"


def _plural(n, singular, plural=None):
    return singular if n == 1 else (plural or singular + "s")


def summarize_counts(entries):
    """One VP-level sentence from exact per-category counts.

    Known default categories get natural phrasing; any custom category is
    appended generically, so user-created types are always reflected.
    """
    counts = {}
    for e in entries:
        t = (e.get("type") or "").strip()
        if t:
            counts[t] = counts.get(t, 0) + 1
    if not counts:
        return ""

    clauses = []

    maj = counts.pop(T_MAJOR, 0)
    minr = counts.pop(T_MINOR, 0)
    if maj and minr:
        clauses.append(f"addressed {maj} major/complex {_plural(maj, 'issue')} "
                       f"and {minr} minor {'one' if minr == 1 else 'ones'}")
    elif maj:
        clauses.append(f"addressed {maj} major/complex {_plural(maj, 'issue')}")
    elif minr:
        clauses.append(f"addressed {minr} minor {_plural(minr, 'issue')}")

    sales = counts.pop(T_SALES, 0)
    if sales:
        clauses.append(f"assisted the sales team on {sales} {_plural(sales, 'project')}")

    calls = counts.pop(T_CALLS, 0)
    webs = counts.pop(T_WEBINARS, 0)
    if calls and webs:
        clauses.append(f"attended {calls} recurring project {_plural(calls, 'call')} "
                       f"and {webs} {_plural(webs, 'webinar')}")
    elif calls:
        clauses.append(f"attended {calls} recurring project {_plural(calls, 'call')}")
    elif webs:
        clauses.append(f"attended {webs} {_plural(webs, 'webinar')}")

    reg = counts.pop(T_REGIONAL, 0)
    if reg:
        clauses.append(f"handled {reg} regional {_plural(reg, 'issue')}")

    # Anything left is a custom category — reflect it generically.
    for t in sorted(counts):
        n = counts[t]
        clauses.append(f"logged {n} {t} {_plural(n, 'entry', 'entries')}")

    text = ", ".join(clauses)
    return text[0].upper() + text[1:] + "."


def _est_height(text, chars_per_line=CHARS_PER_LINE):
    """Estimate a row height (points) for wrapped text."""
    if not text:
        return 14
    lines = 0
    for para in str(text).split("\n"):
        lines += max(1, -(-len(para) // chars_per_line))   # ceil division
    return max(14, int(lines * 13.5) + 2)


def _monday_of(date_iso):
    d = dt.date.fromisoformat(date_iso)
    return d - dt.timedelta(days=d.weekday())


def build_report(entries, week_start_iso, employee="",
                 highlights="", day_events=None, out_dir=None):
    """
    entries:        list of {date, type, notes} for the week (used for the
                    count line, and as fallback content).
    week_start_iso: any date in the target week (normalized to its Monday).
    highlights:     the (possibly user-edited) summary sentence. If empty,
                    it's built from the entries via summarize_counts.
    day_events:     list of 5 strings (Mon..Fri) — the user-approved "main
                    event" per day. If None, falls back to joining each
                    day's records.
    Returns the path of the written .xlsx.
    """
    monday = _monday_of(week_start_iso)
    sunday = monday + dt.timedelta(days=6)

    week = [e for e in entries
            if e.get("date") and monday.isoformat() <= e["date"] <= sunday.isoformat()]
    week.sort(key=lambda e: (e.get("date", ""), e.get("type", "")))

    if not highlights:
        highlights = summarize_counts(week)

    wb = Workbook()
    ws = wb.active
    ws.title = "Weekly Report"
    ws.column_dimensions["A"].width = COL_A_WIDTH
    ws.column_dimensions["B"].width = COL_B_WIDTH
    ws.column_dimensions["C"].width = COL_C_WIDTH

    r = 1

    def put(row, col, value, font=F_PLAIN, align=None, height=None):
        c = ws.cell(row=row, column=col, value=value)
        c.font = font
        if align:
            c.alignment = align
        if height:
            ws.row_dimensions[row].height = max(
                ws.row_dimensions[row].height or 0, height)

    # --- Header ---
    put(r, 3, monday.strftime("%m/%d/%Y"), F_HEADER, CENTER); r += 1
    put(r, 1, "Employee:", F_BOLD, RIGHT)
    put(r, 3, employee or "", F_HEADER); r += 2

    # --- Dealer Meetings / week-at-a-glance count line ---
    put(r, 1, "Dealer Meetings", F_HEADER)
    put(r, 3, "Activity / Status / Key Notes", F_HEADER, CENTER); r += 1

    counts = {}
    for e in week:
        counts[e.get("type", "")] = counts.get(e.get("type", ""), 0) + 1
    count_line = ", ".join(f"{t} ({n})" for t, n in sorted(counts.items())) if counts else ""
    put(r, 3, count_line, F_PLAIN, WRAP_TOP, _est_height(count_line)); r += 1
    r += 3

    # --- Highlights: one VP-level summary sentence ---
    put(r, 1, "Highlights", F_HEADER); r += 1
    put(r, 3, highlights, F_PLAIN, WRAP_TOP, _est_height(highlights)); r += 1
    r += 1

    # --- Lowlights (skeleton for manual notes) ---
    put(r, 1, "Lowlights", F_HEADER); r += 3
    r += 1

    # --- Other Activity (skeleton) ---
    put(r, 1, "Other Activity:", F_HEADER); r += 1
    put(r, 1, "Dealer Reviews", F_BOLD); r += 5
    r += 1
    put(r, 1, "New Dealer Prospects", F_HEADER); r += 5
    r += 1

    # --- Schedules ---
    day_names = ["Mon:", "Tues:", "Wed:", "Thurs:", "Fri:"]

    put(r, 1, "This Week", F_HEADER); r += 1
    for i, name in enumerate(day_names):
        if day_events is not None and i < len(day_events):
            text = (day_events[i] or "").strip()
        else:
            day = (monday + dt.timedelta(days=i)).isoformat()
            day_entries = [e for e in week if e.get("date") == day]
            text = "; ".join(
                f"{e.get('type','')} — {e.get('notes','')}" if e.get("notes")
                else e.get("type", "")
                for e in day_entries)
        put(r, 1, name, F_BOLD, RIGHT)
        put(r, 3, text, F_PLAIN, WRAP_TOP, _est_height(text))
        r += 1

    for section in ("Next Week", "Two Weeks Out"):
        put(r, 1, section, F_HEADER); r += 1
        for name in day_names:
            put(r, 1, name, F_BOLD, RIGHT)
            ws.row_dimensions[r].height = 14
            r += 1

    out_dir = Path(out_dir) if out_dir else (Path.home() / "activity-reports")
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / f"Weekly_Report_{monday.isoformat()}.xlsx"
    wb.save(path)
    return str(path)


if __name__ == "__main__":
    sample = [
        {"date": "2026-06-15", "type": T_MINOR, "notes": "Provided technical clarification on buffering and license keys."},
        {"date": "2026-06-15", "type": T_SALES, "notes": "Confirmed TMSentry compatibility with Entre."},
        {"date": "2026-06-16", "type": T_MAJOR, "notes": "Coordinated engineering review for FNB issues."},
        {"date": "2026-06-16", "type": T_MINOR, "notes": "Advised on mounting options for 714Ns."},
        {"date": "2026-06-17", "type": T_CALLS, "notes": "Weekly credit union rollout sync — 14 of 22 sites online."},
        {"date": "2026-06-18", "type": T_WEBINARS, "notes": "VUE camera analytics webinar, 31 attendees."},
        {"date": "2026-06-19", "type": "Church Security Consults", "notes": "Site walk for First Baptist expansion."},
    ]
    print("sentence:", summarize_counts(sample))
    p = build_report(
        sample, "2026-06-17", employee="Jon Patton",
        day_events=[
            "Confirmed TMSentry/Entre compatibility for a key sales project.",
            "Coordinated engineering review for FNB firmware issues.",
            "Credit union rollout sync — 14 of 22 sites now online.",
            "Delivered VUE camera analytics webinar to 31 dealer attendees.",
            "Site walk for First Baptist expansion (church security consult).",
        ],
        out_dir=".")
    print("wrote", p)
