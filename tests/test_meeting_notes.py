"""
Tests for meeting notes (meeting_notes.py + the notes paths in dashboard.py,
status_report.py and the Log entry ingest). Run from the repo root:

    python -m unittest discover -s tests -v

Notes come from a fake "Meeting Notes" Inbox subfolder; a stub stands in for
the model's note extraction.
"""

import datetime as dt
import io
import sys
import types
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import dashboard as D                      # noqa: E402
import fake_outlook as F                   # noqa: E402
import meeting_notes as N                  # noqa: E402
import status_report as S                  # noqa: E402
import test_dashboard as TD                # noqa: E402
import test_status_report as TSR           # noqa: E402

T = dt.datetime
BOT = F.AddressEntry("Fireflies.ai Notetaker", "fred@fireflies.ai", exchange=False)
PAT = F.AddressEntry("Pat Kim", "pat@guardianalarm.com", exchange=False)

ACME_NOTE = """Hi Casey, here are your meeting notes.

Overview
Walked Acme Security through Virtual Keypad app setup and doorbell options.

Action Items
- Casey Rowe: send XV gateway quote by 10/24
- Bob Jones to confirm site count for Lakeview HS

Full transcript
""" + "Bob: hello there. " * 60 + "\nUnsubscribe from these emails <https://fireflies.ai/x>"

GUARDIAN_NOTE = """Attendees
Pat Kim (Guardian Alarm), Sam Ortiz, Casey Rowe

Summary
Discussed project pricing for a 40-door access control job.

Next steps
- Sam Ortiz: send revised pricing
"""


def docx_bytes(text):
    body = "".join(f"<w:p><w:r><w:t>{line}</w:t></w:r></w:p>" for line in text.split("\n"))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("word/document.xml",
                   f'<?xml version="1.0"?><w:document xmlns:w="x"><w:body>{body}</w:body></w:document>')
    return buf.getvalue()


# What the stub "model" returns for each note, keyed by a subject fragment.
EXTRACTS = {          # checked in order: most specific first
    "Evening": {"is_meeting_notes": True, "title": "Evening call with Acme", "type": "Discovery",
                "summary": "Evening intro call.", "outcome": "", "action_items": [],
                "attendees": [], "organizations": []},
    "Acme": {
        "is_meeting_notes": True, "title": "Acme — VK demo",
        "meeting_date": "2026-10-21", "start_time": "13:00",
        "attendees": [{"name": "Bob Jones", "email": "bob@acmesecurity.com",
                       "organization": "Acme Security Systems"},
                      {"name": "Dana Hollis", "email": "", "organization": "DMP"}],
        "organizations": ["Acme Security Systems", "DMP"],
        "type": "Demo", "summary": "Walked Acme through Virtual Keypad and doorbells.",
        "outcome": "Acme wants an XV gateway quote",
        "action_items": [{"owner": "Casey Rowe", "task": "Send XV gateway quote", "due": "2026-10-24"},
                         {"owner": "Bob Jones", "task": "Confirm Lakeview HS site count", "due": ""}],
        "follow_ups": [{"date": "2026-11-03", "what": "On-site demo at Lakeview HS"}],
    },
    "Guardian": {
        "is_meeting_notes": True, "title": "Guardian Alarm pricing call",
        "meeting_date": "", "start_time": "",
        "attendees": [{"name": "Pat Kim", "email": "", "organization": "Guardian Alarm"},
                      {"name": "Sam Ortiz", "email": "", "organization": "DMP"}],
        "organizations": ["Guardian Alarm"],
        "type": "Design Review", "summary": "Pricing for a 40-door access job.",
        "outcome": "Revised pricing to follow",
        "action_items": [{"owner": "Sam Ortiz", "task": "Send revised pricing", "due": ""}],
        "follow_ups": [],
    },
    "digest": {"is_meeting_notes": False, "title": "Weekly digest", "type": "Other",
               "summary": "", "outcome": "", "action_items": [], "attendees": [],
               "organizations": []},
}


class Stub:
    """Model stub: note extraction from EXTRACTS, everything else delegated."""

    def __init__(self):
        self.note_prompts = []

    def __call__(self, messages, schema):
        if schema is D.NOTE_SCHEMA:
            user = messages[1]["content"]
            self.note_prompts.append(user)
            subject = user.split("\n", 1)[0]
            for key, ext in EXTRACTS.items():
                if key in subject:
                    return ext
            if "riser diagram" in user:            # the .docx-only note
                return {"is_meeting_notes": True, "title": "", "type": "Design Review",
                        "summary": "Reviewed the riser diagram.", "outcome": "BOM update",
                        "action_items": [], "attendees": [], "organizations": []}
            return {"is_meeting_notes": True, "title": "", "type": "Other", "summary": "",
                    "outcome": "", "action_items": [], "attendees": [], "organizations": []}
        return TSR.fake_report_chat(messages, schema)


def add_notes(ns, folder_name="Meeting Notes"):
    inbox = ns.GetDefaultFolder(D.OL_FOLDER_INBOX)
    notes = F.Folder(folder_name, [
        F.Mail(T(2026, 10, 21, 14, 10), 'Meeting notes: "Acme — VK demo" - Fireflies', BOT,
               to=[TD.ME], body=ACME_NOTE),
        F.Mail(T(2026, 10, 23, 16, 50), "Recap: Guardian Alarm pricing call", BOT,
               to=[TD.ME], body=GUARDIAN_NOTE),
        F.Mail(T(2026, 10, 22, 15, 20), "Meeting notes ready", BOT, to=[TD.ME],
               body="Your notes are attached.",
               attachments=[("notes.docx", docx_bytes(
                   "Summary\nReviewed riser diagram for Lakeview HS.\nAction items\n"
                   "- Casey Rowe to update BOM")),
                   ("logo.png", b"\x89PNG....")]),
        F.Mail(T(2026, 10, 24, 9, 0), "Your weekly Fireflies digest", BOT, to=[TD.ME],
               body="You recorded 4 meetings this week."),
        F.Mail(T(2026, 10, 21, 8, 0), "Notes: Evening call with Acme", BOT, to=[TD.ME],
               body="Summary\nEvening intro call with Acme about a new branch."),
    ])
    notes.Parent = inbox
    inbox.Folders._items.append(notes)
    cal = ns.GetDefaultFolder(D.OL_FOLDER_CALENDAR)
    demo = next(a for a in cal._items if a.Subject == "Acme — VK demo")
    demo.Recipients._items.append(F.Recipient(BOT, D.OL_REQUIRED))      # bot on the invite
    cal._items += [
        F.Appt(T(2026, 10, 22, 14, 0), 60, "Lakeview HS design review", TD.ME,
               required=[TD.BOB, TD.SEAN]),
        F.Appt(T(2026, 10, 20, 17, 0), 30, "Evening call with Acme", TD.ME, required=[TD.BOB]),
    ]
    return notes


class Helpers(unittest.TestCase):
    def test_titles(self):
        self.assertEqual(N.clean_note_title('Meeting notes: "Acme — VK demo" - Fireflies'),
                         "Acme — VK demo")
        self.assertEqual(N.clean_note_title("Your meeting notes are ready: Lakeview HS review"),
                         "Lakeview HS review")
        self.assertEqual(N.clean_note_title("RE: Notes for Weekly 1:1 (12/02/2026)"), "Weekly 1:1")
        self.assertEqual(N.clean_note_title("Meeting notes ready"), "")
        self.assertEqual(N.clean_note_title("Summary | Otter.ai"), "")
        self.assertEqual(N.title_similarity("Acme VK demo", "Acme — VK demo (Teams)"), 1.0)
        self.assertEqual(N.title_similarity("XR550 pricing", "Weekly 1:1"), 0.0)

    def test_clean_text(self):
        t = N.clean_note_text(ACME_NOTE)
        self.assertIn("Action Items", t)
        self.assertNotIn("hello there", t)            # transcript dropped
        self.assertNotIn("Unsubscribe", t)
        self.assertNotIn("https://", t)

    def test_owners_and_dates(self):
        self.assertEqual(N.parse_owner("- Casey Rowe: send quote"), ("Casey Rowe", "send quote"))
        self.assertEqual(N.parse_owner("Rob to send the quote", ["Kane, Robert"]),
                         ("Rob", "send the quote"))
        self.assertEqual(N.parse_owner("[ ] Update BOM (Sam Ortiz)"), ("Sam Ortiz", "Update BOM"))
        self.assertEqual(N.parse_owner("Pricing: needs review")[0], "")
        self.assertEqual(N.parse_owner("Send to Bob the quote")[0], "")
        ref = dt.date(2026, 12, 2)
        self.assertEqual(N.parse_due("by 12/5", ref), "2026-12-05")
        self.assertEqual(N.parse_due("by Jan 5", ref), "2027-01-05")
        self.assertEqual(N.parse_due("24/7 support", ref), "")
        self.assertTrue(N.same_person("Rob", "Kane, Robert"))
        self.assertFalse(N.same_person("Jim", "Robert Kane"))

    def test_heuristic_extract(self):
        ext = N.heuristic_extract("Recap: Guardian Alarm pricing call", GUARDIAN_NOTE,
                                  "2026-10-23T16:50", ["Rowe, Casey"])
        self.assertEqual(ext["title"], "Guardian Alarm pricing call")
        self.assertEqual(ext["summary"], "Discussed project pricing for a 40-door access control job.")
        self.assertEqual(ext["action_items"], [{"owner": "Sam Ortiz", "task": "send revised pricing",
                                                "due": ""}])
        self.assertEqual([(a["name"], a["organization"]) for a in ext["attendees"]],
                         [("Pat Kim", "Guardian Alarm"), ("Sam Ortiz", ""), ("Casey Rowe", "")])
        self.assertEqual(ext["organizations"], ["Guardian Alarm"])
        self.assertTrue(ext["is_meeting_notes"])
        self.assertFalse(N.heuristic_extract("Your weekly Fireflies digest", "You recorded 4 meetings",
                                             "2026-10-24T09:00")["is_meeting_notes"])

    def test_attachments(self):
        self.assertIn("riser diagram", N.attachment_text("n.docx", docx_bytes("riser diagram")))
        vtt = b"WEBVTT\n\n1\n00:00:01.000 --> 00:00:02.000\nHello Bob\n"
        self.assertEqual(N.attachment_text("t.vtt", vtt), "Hello Bob")
        self.assertEqual(N.attachment_text("x.png", b"..."), "")

    def test_notetaker_and_orgs(self):
        self.assertTrue(N.is_notetaker({"email": "fred@fireflies.ai"}))
        self.assertTrue(N.is_notetaker({"name": "Otter.ai Notetaker"}))
        self.assertFalse(N.is_notetaker({"name": "Dana Hollis", "email": "dhollis@dmp.com"}))
        resolve = D.make_org_resolver({"acmesecurity.com": "Acme Security Systems",
                                       "guardianalarm.com": "Guardianalarm"}, ["dmp.com"])
        self.assertEqual(resolve("Acme Security"), "acmesecurity.com")
        self.assertEqual(resolve("ACME SECURITY SYSTEMS, INC."), "acmesecurity.com")
        self.assertEqual(resolve("Guardian Alarm"), "guardianalarm.com")       # domain label
        self.assertEqual(resolve("Digital Monitoring Products"), "")           # DMP itself
        self.assertEqual(resolve("DMP"), "")
        self.assertEqual(resolve("Lakeview City Schools"), "manual:Lakeview City Schools")


class NotesInDashboard(TD.Base):
    def setUp(self):
        super().setUp()
        add_notes(self.ns)
        self.stub = Stub()
        self.engine = self.make_engine(self.stub)

    def test_notes_link_to_meetings_and_stand_alone(self):
        data = self.scan()
        subjects = [i["subject"] for i in data["items"]]
        # Notes aren't email interactions, and the bot never becomes a customer.
        self.assertFalse(any("Fireflies" in s or "notes ready" in s.lower() for s in subjects))
        self.assertNotIn("fireflies.ai", data["companies"])
        self.assertFalse(any(k.startswith("cust:fireflies") for i in data["items"] for k in i["entities"]))

        [demo] = self.by_subject(data, "VK demo")
        self.assertEqual(demo["src"], "notes")
        self.assertEqual(demo["category"], "demo")
        self.assertEqual(demo["summary"], "Walked Acme through Virtual Keypad and doorbells.")
        self.assertEqual(demo["attendees"], 4)                 # Bob, Jim, Alice, me — not the bot
        self.assertEqual(demo["notes"]["action_items"][0]["task"], "Send XV gateway quote")

        # The .docx-only note has no title: linked to the meeting that just ended.
        [review] = self.by_subject(data, "Lakeview HS design review")
        self.assertEqual(review["notes"]["summary"], "Reviewed the riser diagram.")
        self.assertTrue(any("riser diagram" in p for p in self.stub.note_prompts))
        self.assertFalse(any("PNG" in p for p in self.stub.note_prompts))

        # An ad hoc call known only from its notes.
        [call] = self.by_subject(data, "Guardian Alarm pricing call")
        self.assertTrue(call["from_notes"])
        self.assertEqual((call["date"], call["time"]), ("2026-10-23", "16:50"))
        self.assertEqual(call["entities"], ["cust:manual:Guardian Alarm", "int:Sam Ortiz"])
        self.assertEqual(call["category"], "design_review")
        self.assertEqual(data["companies"]["manual:Guardian Alarm"]["name"], "Guardian Alarm")

        # Not meeting notes -> ignored entirely. Last night's meeting's notes
        # (received this window) don't create a second meeting.
        self.assertEqual(self.by_subject(data, "digest"), [])
        self.assertEqual(self.by_subject(data, "Evening call"), [])
        self.assertEqual(data["notes_info"],
                         {"folder": "Meeting Notes", "found": True, "linked": 2,
                          "standalone": 1, "keyword": 0})

    def test_previous_window_gets_next_mornings_notes(self):
        data = self.scan("2026-10-19", "2026-10-20")
        [ev] = self.by_subject(data, "Evening call")
        self.assertEqual(ev["summary"], "Evening intro call.")
        self.assertEqual(ev["category"], "discovery")

    def test_customer_comes_from_notes_when_invite_is_internal_only(self):
        cal = self.ns.GetDefaultFolder(D.OL_FOLDER_CALENDAR)
        demo = next(a for a in cal._items if a.Subject == "Acme — VK demo")
        demo.Recipients._items = [r for r in demo.Recipients._items if r.Name != TD.BOB.Name]
        data = self.scan()
        [d] = self.by_subject(data, "VK demo")
        self.assertIn("cust:acmesecurity.com", d["entities"])   # resolved to the known company

    def test_without_model(self):
        self.engine = self.make_engine(None)
        data = self.scan()
        [demo] = self.by_subject(data, "VK demo")                # linked by title
        self.assertEqual(demo["notes"]["src"], "heuristic")
        self.assertEqual(demo["summary"],
                         "Walked Acme Security through Virtual Keypad app setup and doorbell options.")
        self.assertEqual([a["owner"] for a in demo["notes"]["action_items"]], ["Casey Rowe", "Bob Jones"])
        self.assertEqual(demo["notes"]["action_items"][0]["due"], "2026-10-24")
        [call] = self.by_subject(data, "Guardian Alarm pricing call")
        # The company comes from the "(Guardian Alarm)" next to an attendee.
        self.assertEqual(call["entities"], ["cust:manual:Guardian Alarm", "int:Sam Ortiz"])
        self.assertEqual(self.by_subject(data, "digest"), [])
        # Linked by title to last night's meeting (previous window), not a new one.
        self.assertEqual(self.by_subject(data, "Evening call"), [])
        self.assertEqual(data["notes_info"]["keyword"], 3)
        # Model becomes available: notes are re-read on the next refresh.
        self.engine = self.make_engine(self.stub)
        data = self.scan()
        self.assertEqual(self.by_subject(data, "VK demo")[0]["src"], "notes")

    def test_folder_settings(self):
        s = self.store.settings()
        s["notes_folder"] = "Inbox/Meeting Notes"
        self.store.save_settings(s)
        self.assertTrue(self.scan()["notes_info"]["found"])
        s["notes_folder"] = "Nope"
        self.store.save_settings(s)
        self.engine.start_scan("2026-10-21", "2026-10-27")
        self.engine._thread.join(10)
        self.assertIn("wasn't found", self.engine.status()["message"])
        data = self.engine.get_data("2026-10-21", "2026-10-27")
        self.assertFalse(data["notes_info"]["found"])
        # Off: no notes used; notetaker mail still never counts as email.
        s["notes_folder"] = ""
        self.store.save_settings(s)
        data = self.scan()
        self.assertFalse(any(i.get("notes") for i in data["items"]))
        self.assertFalse(any("notes" in i["subject"].lower() and i["kind"] == "email"
                             for i in data["items"]))

    def test_edits_stick_to_note_meetings(self):
        data = self.scan()
        [call] = self.by_subject(data, "Guardian Alarm pricing call")
        self.store.set_override(call["id"], {"hidden": True})
        data = self.scan(force=True)
        [call2] = self.by_subject(data, "Guardian Alarm pricing call")
        self.assertEqual(call2["id"], call["id"])
        self.assertTrue(data["overrides"][call["id"]]["hidden"])


class NotesInReportAndIngest(TD.Base):
    def setUp(self):
        super().setUp()
        add_notes(self.ns)
        self.engine = self.make_engine(Stub())
        self.rep = S.StatusReporter(self.engine)
        self.rep.save_settings({"fse_name": "Casey Rowe"})

    def test_report_draft_uses_notes(self):
        sent = []
        stub = self.engine.chat_fn

        def spy(messages, schema):
            if schema is S.RECAP_SCHEMA:
                sent.append(messages[1]["content"])
            return stub(messages, schema)
        self.engine.chat_fn = spy
        d = self.rep.draft(dt.date(2026, 10, 19))
        recap_prompt = sent[0]
        self.assertIn("with AI meeting notes", recap_prompt)
        self.assertIn("action items: Casey Rowe: Send XV gateway quote", recap_prompt)
        self.assertIn("from its AI meeting notes; not on the calendar", recap_prompt)
        risks = {r["item"]: r for r in d["risks"]}
        mine = risks["Acme Security Systems: Send XV gateway quote"]
        self.assertEqual((mine["owner"], mine["due"], mine["ask"], mine["include"]),
                         ("Casey Rowe", "2026-10-24", "", False))
        theirs = risks["Acme Security Systems: Confirm Lakeview HS site count"]
        self.assertEqual((theirs["owner"], theirs["ask"]),
                         ("Bob Jones", "Bob Jones: Confirm Lakeview HS site count"))
        [fu] = [r for r in d["two"] if r["activity"] == "On-site demo at Lakeview HS"]
        self.assertEqual((fu["date"], fu["include"], fu["travel"]), ("2026-11-03", False, "TBD"))
        self.assertTrue(fu["notes"].startswith("From meeting notes:"))

    def test_notes_for_day_and_ingest_prompt(self):
        day = self.engine.notes_for_day("2026-10-21")
        [n] = day
        self.assertEqual(n["title"], "Acme — VK demo")
        self.assertIn("Acme", n["with"])
        self.assertEqual(n["type"], "Demo")
        # sent_activity_ingest imports Windows-only modules at load: stub them.
        for name in ("win32com", "win32com.client", "pythoncom", "pywintypes"):
            sys.modules.setdefault(name, types.ModuleType(name))
        import sent_activity_ingest as ingest
        msgs = ingest.build_notes_messages(dt.date(2026, 10, 21), day)
        self.assertIn("Meeting: Acme — VK demo", msgs[1]["content"])
        self.assertIn("Action items: Casey Rowe: Send XV gateway quote", msgs[1]["content"])


if __name__ == "__main__":
    unittest.main()
