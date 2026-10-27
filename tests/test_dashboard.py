"""
Tests for dashboard.py — run from the repo root:

    python -m unittest discover -s tests -v

No Outlook or Ollama needed: tests/fake_outlook.py stands in for the COM
object model and a stub replaces the model call.
"""

import datetime as dt
import sys
import tempfile
import time
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import dashboard as D                     # noqa: E402
import fake_outlook as F                  # noqa: E402

T = dt.datetime


def ae(name, smtp, exchange=None, dl=False):
    internal = smtp.endswith("@dmp.com")
    return F.AddressEntry(name, smtp, exchange=internal if exchange is None else exchange,
                          user_type=1 if dl else 0)


ME = ae("Rowe, Casey", "crowe@dmp.com")
JIM = ae("Hollis, Dana", "dhollis@dmp.com")
SEAN = ae("Ortiz, Sam", "sortiz@dmp.com")
JULIAN = ae("Lee Brandt", "lee.brandt@dmp.com", exchange=False)   # SMTP-type internal
ALICE = ae("Doe, Alice", "adoe@dmp.com")
CAROL = ae("Smith, Carol", "csmith@dmp.com")
DL = ae("Sales Team", "salesteam@dmp.com", dl=True)
BOB = ae("Bob Jones", "bob@acmesecurity.com")
BOB2 = ae("Ann Lee", "ann@mail.acmesecurity.com")                  # subdomain -> same company
DAVE = ae("Dave Miller", "dave.miller@gmail.com")
NEWS = ae("Vendor News", "news@vendor.com")
NOREPLY = ae("Salesforce", "noreply@salesforce.com")
EXT = [ae(f"Guest {i}", f"g{i}@company{i}.com") for i in range(6)]
STAFF = [ae(f"Staff {i}", f"staff{i}@dmp.com") for i in range(14)]
TRACKED = ["Dana Hollis", "Sam Ortiz", "Lee Brandt"]     # fictional RSMs


def build_fake():
    m = F.Mail
    inbox_items = [
        m(T(2026, 10, 22, 9, 15), "XR550 panel offline after firmware update", BOB, to=[ME],
          conv="C1", body="Panel shows offline since the update.\nFrom: old stuff"),
        m(T(2026, 10, 23, 8, 0), "Status update", CAROL, to=[ALICE], cc=[ME], conv="C5",
          body="FYI only"),
        m(T(2026, 10, 23, 9, 0), "This week's deals", NEWS, to=[ME], conv="C6",
          headers="Received: x\r\nList-Unsubscribe: <mailto:u@vendor.com>\r\n"),
        m(T(2026, 10, 23, 10, 0), "Your report is ready", NOREPLY, to=[ME], conv="C7"),
        m(T(2026, 10, 24, 14, 0), "Demo request for Virtual Keypad", DAVE, to=[ME], conv="C8",
          body="Could you show us the app?"),
        m(T(2026, 10, 25, 11, 0), "Quick question", ALICE, to=[ME], conv="C4",
          body="Do you have the latest price sheet?"),
        m(T(2026, 10, 10, 11, 0), "Old thread", BOB, to=[ME], conv="C0"),   # before window
    ]
    projects = F.Folder("Projects", [
        m(T(2026, 10, 26, 16, 0), "Contoso bid documents", JULIAN, to=[ME], conv="C9",
          body="Attached are the A&E specs for the Contoso job."),
    ])
    sent_items = [
        m(T(2026, 10, 22, 10, 30), "RE: XR550 panel offline after firmware update", ME,
          to=[BOB, BOB2], cc=[JIM], conv="C1", body="Roll back to 192 and re-run the update."),
        m(T(2026, 10, 22, 13, 0), "Proposal for Contoso school", ME, to=[SEAN], cc=[ALICE],
          conv="C3", body="Here is the BOM and spec draft."),
        m(T(2026, 10, 23, 15, 0), "Team note", ME, to=[DL], conv="C10", body="Reminder."),
        m(T(2026, 10, 24, 9, 0), "Holiday hours", ME, to=[], conv="C11", body="Hi all",
          extra_recipients=50),
    ]
    inbox = F.Folder("Inbox", inbox_items, subfolders=[projects])
    sent = F.Folder("Sent Items", sent_items)
    cal = F.Folder("Calendar", [
        F.Appt(T(2026, 10, 21, 13, 0), 60, "Acme — VK demo", ME, required=[BOB, JIM],
               optional=[ALICE], body="Walk through Virtual Keypad.\n" + "_" * 30 + "\nJoin Teams"),
        F.Appt(T(2026, 10, 6, 9, 0), 30, "Daily standup", CAROL,
               required=[ME] + STAFF, weekly=6),          # recurring, big
        F.Appt(T(2026, 10, 22, 15, 0), 30, "Declined thing", BOB, required=[ME], response=4),
        F.Appt(T(2026, 10, 23, 12, 0), 60, "Dealer webinar", ME, required=EXT + [SEAN]),
        F.Appt(T(2026, 10, 24, 0, 0), 1440, "Trade show", ME, required=[BOB], all_day=True),
        F.Appt(T(2026, 10, 26, 10, 0), 30, "Canceled sync", JIM, required=[ME], status=5),
        F.Appt(T(2026, 10, 27, 14, 0), 30, "Focus time", ME, status=0),
    ])
    return F.Namespace(ME, inbox, sent, cal)


def fake_chat(messages, schema):
    """Stub model: keyword categories + a company-name suggestion."""
    text = messages[1]["content"]
    blocks = text.split("### Interaction ")[1:]
    items = []
    for b in blocks:
        n = int(b.split("\n", 1)[0])
        cat = D.heuristic_category(b.split("\n", 1)[1])
        comps = []
        if "acmesecurity.com" in b:
            comps.append({"key": "acmesecurity.com", "name": "Acme Security Systems"})
        # Like the real model: answer with the report's Type label.
        items.append({"id": n, "category": D.CATEGORY_LABELS[cat], "summary": f"summary {n}",
                      "companies": comps})
    return {"items": items}


class Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        p = Path(self.tmp.name)
        self.store = D.Store(p / "dashboard.json", p / "cache.json")
        s = self.store.settings()
        s["tracked_people"] = [{"name": n, "emails": []} for n in TRACKED]
        self.store.save_settings(s)
        self.ns = build_fake()
        self.engine = self.make_engine(fake_chat)

    def make_engine(self, chat_fn, reader=None):
        eng = D.DashboardEngine(self.store, chat_fn=chat_fn,
                                reader_factory=reader or F.reader_factory(self.ns))
        eng.now = lambda: T(2026, 10, 27, 17, 0)      # fixed "now" for future-meeting rules
        return eng

    def tearDown(self):
        self.tmp.cleanup()

    def scan(self, start="2026-10-21", end="2026-10-27", force=False):
        self.assertEqual(self.engine.start_scan(start, end, force), {"ok": True})
        for _ in range(200):
            s = self.engine.status()
            if s["state"] != "running":
                break
            time.sleep(0.02)
        self.assertEqual(s["state"], "done", s)
        return self.engine.get_data(start, end)

    @staticmethod
    def by_subject(data, needle):
        return [i for i in data["items"] if needle.lower() in i["subject"].lower()]


class PureHelpers(unittest.TestCase):
    def test_name_key(self):
        self.assertEqual(D.name_key("Hollis, Dana R. (DMP)"), ("dana", "hollis"))
        self.assertEqual(D.name_key("Dana Hollis"), ("dana", "hollis"))
        self.assertIsNone(D.name_key("jim@dmp.com"))
        self.assertIsNone(D.name_key("Jim"))

    def test_registrable(self):
        self.assertEqual(D.registrable("mail.acme.com"), "acme.com")
        self.assertEqual(D.registrable("sales.acme.co.uk"), "acme.co.uk")

    def test_company_key_and_name(self):
        self.assertEqual(D.company_key("x@mail.acme-fire.com"), "acme-fire.com")
        self.assertEqual(D.derived_company_name("acme-fire.com"), "Acme Fire")
        self.assertEqual(D.company_key("Dave@Gmail.com"), "dave@gmail.com")
        self.assertEqual(D.derived_company_name("dave@gmail.com", "Dave Miller"),
                         "Dave Miller (personal email)")

    def test_clean_body_strips_quotes(self):
        b = "Thanks!\r\nJon\r\n\r\nOn Mon, Oct 26, 2026 Bob wrote:\r\n> old"
        self.assertEqual(D.clean_body(b), "Thanks!\nJon")

    def test_heuristic(self):
        self.assertEqual(D.heuristic_category("Subject: Quote for XR150\nbody"), "design_review")
        self.assertEqual(D.heuristic_category("Subject: Panel offline\nerror"), "other")
        self.assertEqual(D.heuristic_category("Subject: Lunch?\nsee you"), "other")
        self.assertEqual(D.heuristic_category("Subject: Pilot of XV gateway"), "poc")
        self.assertEqual(D.heuristic_category("Subject: Lunch?", internal_only=True), "internal")
        self.assertEqual(D.heuristic_category("Subject: Quote", internal_only=True), "design_review")

    def test_categories(self):
        self.assertEqual(D.normalize_category("proposal"), "design_review")
        self.assertEqual(D.normalize_category("troubleshooting"), "other")
        self.assertEqual(D.normalize_category("Dealer Training"), "dealer_training")
        self.assertEqual(D.normalize_category("task"), "task")
        self.assertFalse(D.is_category("bogus"))
        self.assertEqual(D.display_name("Doe, Jane (Sales)"), "Jane Doe")

    def test_settings_sanitize(self):
        s = D.merge_settings({"max_companies": "0", "internal_domains": [" DMP.com ", ""],
                              "tracked_people": [{"name": " X Y ", "emails": ["A@B.com"]},
                                                 {"name": ""}]})
        self.assertEqual(s["max_companies"], 1)
        self.assertEqual(s["internal_domains"], ["dmp.com"])
        self.assertEqual(s["tracked_people"], [{"name": "X Y", "emails": ["a@b.com"]}])


class ScanAndAttribution(Base):
    def test_full_scan(self):
        data = self.scan()
        self.assertEqual(data["me"]["emails"], ["crowe@dmp.com"])
        subjects = sorted(i["subject"] for i in data["items"])

        # Excluded: CC-only inbound, newsletter, noreply, pre-window, declined,
        # all-day, canceled, non-meeting.
        for gone in ("Status update", "This week's deals", "Your report is ready",
                     "Old thread", "Declined thing", "Trade show", "Canceled sync",
                     "Focus time"):
            self.assertNotIn(gone, subjects)

        # Thread C1: Bob's message + my reply = TWO interactions (one per
        # message), sharing the thread's category. Acme subdomain merged; Jim
        # was only CC'd on my reply -> not counted.
        c1 = sorted(self.by_subject(data, "XR550"), key=lambda i: i["time"])
        self.assertEqual([i["dir"] for i in c1], ["received", "sent"])
        self.assertEqual([i["thread"] for i in c1], [2, 2])
        self.assertEqual(c1[0]["entities"], ["cust:acmesecurity.com"])
        self.assertEqual(c1[0]["people"]["cust:acmesecurity.com"], ["Bob Jones"])
        self.assertEqual(c1[1]["people"]["cust:acmesecurity.com"], ["Ann Lee", "Bob Jones"])
        self.assertEqual({i["category"] for i in c1}, {"other"})
        self.assertEqual({i["src"] for i in c1}, {"llm"})
        self.assertEqual(c1[0]["detail"], "Panel shows offline since the update.")
        self.assertNotEqual(c1[0]["id"], c1[1]["id"])

        # Sam on To counts; Alice on CC doesn't.
        [c3] = self.by_subject(data, "Proposal for Contoso")
        self.assertEqual(c3["entities"], ["int:Sam Ortiz"])
        self.assertEqual(c3["category"], "design_review")

        # Inbound direct from an internal person -> Other - Internal.
        [c4] = self.by_subject(data, "Quick question")
        self.assertEqual(c4["entities"], [D.OTHER_INTERNAL])
        self.assertEqual(c4["people"][D.OTHER_INTERNAL], ["Doe, Alice"])

        # Free-mail sender keyed per address; subfolder mail picked up and the
        # SMTP-type internal sender matched to Lee by email pattern.
        [c8] = self.by_subject(data, "Demo request")
        self.assertEqual(c8["entities"], ["cust:dave.miller@gmail.com"])
        self.assertEqual(c8["category"], "demo")
        [c9] = self.by_subject(data, "Contoso bid")
        self.assertEqual(c9["entities"], ["int:Lee Brandt"])

        # Sent only to a DL / to a mass list -> included but unassigned.
        self.assertEqual(self.by_subject(data, "Team note")[0]["entities"], [])
        self.assertEqual(self.by_subject(data, "Holiday hours")[0]["entities"], [])

        # Meeting: required Bob + Dana count; optional Alice doesn't; Teams
        # boilerplate stripped from the agenda.
        [demo] = self.by_subject(data, "VK demo")
        self.assertEqual(demo["kind"], "meeting")
        self.assertEqual(demo["entities"], ["cust:acmesecurity.com", "int:Dana Hollis"])
        self.assertEqual(demo["category"], "demo")

        # Recurring meeting expanded: weekly from 10/6 -> 10/6, 13, 20, 27; only
        # 10/27 falls inside the 10/21–10/27 window.
        stand = self.by_subject(data, "Daily standup")
        self.assertEqual([s["date"] for s in stand], ["2026-10-27"])
        self.assertEqual(stand[0]["entities"], [])          # 16 people > 10
        self.assertIn("over 10", stand[0]["note"])

        # Webinar with 6 companies: over the 4-company cap, so no customer bars.
        # It has 8 attendees (<= 10), so Sam as a required attendee still counts.
        [web] = self.by_subject(data, "Dealer webinar")
        self.assertEqual(web["entities"], ["int:Sam Ortiz"])
        self.assertIn("6 companies", web["note"])

        # Company name suggested by the model; free-mail name derived.
        self.assertEqual(data["companies"]["acmesecurity.com"],
                         {"name": "Acme Security Systems", "src": "ai"})
        self.assertEqual(data["companies"]["dave.miller@gmail.com"]["name"],
                         "Dave Miller (personal email)")
        self.assertIsNotNone(data["scanned_at"])
        self.assertTrue(all("_input" not in i and "_tents" not in i for i in data["items"]))

    def test_per_message_counting_and_window_edges(self):
        inbox = self.ns.GetDefaultFolder(D.OL_FOLDER_INBOX)
        sent = self.ns.GetDefaultFolder(D.OL_FOLDER_SENT)
        # A 4-message thread: one message before the window, three inside.
        inbox._items += [
            F.Mail(T(2026, 10, 20, 9, 0), "Spec for Lakeview HS", BOB, to=[ME], conv="L1"),
            F.Mail(T(2026, 10, 22, 9, 0), "RE: Spec for Lakeview HS", BOB, to=[ME], conv="L1"),
            F.Mail(T(2026, 10, 23, 9, 0), "RE: Spec for Lakeview HS", BOB, to=[ME], conv="L1"),
            # A copy of my own mail landing in the Inbox must not double count.
            F.Mail(T(2026, 10, 22, 11, 0), "RE: Spec for Lakeview HS", ME, to=[ME, BOB], conv="L1"),
        ]
        sent._items.append(
            F.Mail(T(2026, 10, 22, 11, 0), "RE: Spec for Lakeview HS", ME, to=[ME, BOB], conv="L1"))
        # A meeting later today hasn't happened yet (now = 10/27 17:00).
        self.ns.GetDefaultFolder(D.OL_FOLDER_CALENDAR)._items.append(
            F.Appt(T(2026, 10, 27, 18, 0), 30, "Evening call", ME, required=[BOB]))
        calls = []

        def counting_chat(messages, schema):
            calls.append(messages[1]["content"].count("### Interaction "))
            return fake_chat(messages, schema)
        self.engine = self.make_engine(counting_chat)
        data = self.scan()
        lake = self.by_subject(data, "Lakeview")
        self.assertEqual(sorted((i["date"], i["dir"]) for i in lake),
                         [("2026-10-22", "received"), ("2026-10-22", "sent"),
                          ("2026-10-23", "received")])
        self.assertEqual({i["category"] for i in lake}, {"design_review"})
        self.assertEqual(self.by_subject(data, "Evening call"), [])
        # The model saw each thread once, not once per message: every
        # interaction it was sent became exactly one cached classification.
        self.assertEqual(sum(calls), len(self.store.cache["classes"]))
        self.assertLess(sum(calls), len([i for i in data["items"] if i["entities"]]))

    def test_edits_survive_filing_into_a_folder(self):
        data = self.scan()
        [q] = self.by_subject(data, "Quick question")
        self.store.set_override(q["id"], {"category": "demo"})
        # Move the message into a subfolder: new EntryID, same Message-ID.
        inbox = self.ns.GetDefaultFolder(D.OL_FOLDER_INBOX)
        msg = next(i for i in inbox._items if i.Subject == "Quick question")
        inbox._items.remove(msg)
        moved = F.Mail(msg.ReceivedTime, msg.Subject, ALICE, to=[ME], conv="C4")
        moved.PropertyAccessor.props[D.PR_MESSAGE_ID] = msg.PropertyAccessor.props[D.PR_MESSAGE_ID]
        inbox.Folders.Item(1)._items.append(moved)
        data = self.scan()
        [q2] = self.by_subject(data, "Quick question")
        self.assertEqual(q2["id"], q["id"])
        self.assertEqual(data["overrides"][q2["id"]]["category"], "demo")

    def test_cache_reuse_and_deleted_items(self):
        self.scan()
        n_before = len(self.store.cache["mails"])
        # Delete a message in Outlook, rescan: it must leave the cache.
        inbox = self.ns.GetDefaultFolder(D.OL_FOLDER_INBOX)
        inbox._items = [i for i in inbox._items if i.Subject != "Quick question"]
        data = self.scan()
        self.assertEqual(len(self.store.cache["mails"]), n_before - 1)
        self.assertEqual(self.by_subject(data, "Quick question"), [])

    def test_force_keeps_other_windows(self):
        self.scan("2026-10-01", "2026-10-15")
        old = [v for v in self.store.cache["mails"].values() if v["time"] < "2026-10-16"]
        self.assertTrue(old)
        self.scan(force=True)
        still = [v for v in self.store.cache["mails"].values() if v["time"] < "2026-10-16"]
        self.assertEqual(len(old), len(still))

    def test_settings_change_without_rescan(self):
        self.scan()
        s = self.store.settings()
        s["tracked_people"].append({"name": "Alice Doe", "emails": []})
        s["max_meeting_attendees"] = 20
        self.store.save_settings(s)
        data = self.engine.get_data("2026-10-21", "2026-10-27")
        self.assertEqual(self.by_subject(data, "Quick question")[0]["entities"], ["int:Alice Doe"])
        # Raising the meeting-size cap lets the 16-person standup count internally.
        stand = self.by_subject(data, "Daily standup")[0]
        self.assertEqual(stand["entities"], [D.OTHER_INTERNAL])

    def test_without_model_uses_keywords(self):
        self.engine = self.make_engine(None)
        data = self.scan()
        c1 = self.by_subject(data, "XR550")
        self.assertEqual({i["src"] for i in c1}, {"heuristic"})
        self.assertEqual({i["category"] for i in c1}, {"other"})
        # Later, with the model available, heuristic results get upgraded.
        self.engine = self.make_engine(fake_chat)
        data = self.scan()
        self.assertEqual({i["src"] for i in self.by_subject(data, "XR550")}, {"llm"})

    def test_model_failure_falls_back(self):
        def broken(messages, schema):
            raise RuntimeError("boom")
        self.engine = self.make_engine(broken)
        data = self.scan()
        self.assertEqual(self.by_subject(data, "XR550")[0]["src"], "heuristic")

    def test_ignore_category_auto_hides(self):
        def ignore_all(messages, schema):
            out = fake_chat(messages, schema)
            for it in out["items"]:
                it["category"] = "ignore"
            return out
        self.engine = self.make_engine(ignore_all)
        data = self.scan()
        c1 = self.by_subject(data, "XR550")[0]
        self.assertTrue(c1["auto_hidden"])
        self.assertEqual(c1["category"], "other")

    def test_outlook_unavailable(self):
        class Broken(D.OutlookReader):
            def connect(self):
                raise RuntimeError("Couldn't connect to Outlook.")
        self.engine = self.make_engine(None, reader=Broken)
        self.engine.start_scan("2026-10-21", "2026-10-27")
        for _ in range(100):
            if self.engine.status()["state"] != "running":
                break
            time.sleep(0.02)
        self.assertEqual(self.engine.status()["state"], "error")
        self.assertIn("Outlook", self.engine.status()["message"])


class StoreEdits(Base):
    def test_overrides(self):
        ov = self.store.set_override("mail:x", {"category": "demo", "qty": "3", "bogus": 1})
        self.assertEqual((ov["category"], ov["qty"]), ("demo", 3))
        self.assertNotIn("bogus", ov)
        self.store.set_override("mail:x", {"category": None, "qty": None})
        self.assertNotIn("mail:x", self.store.data["overrides"])
        # invalid category ignored
        self.assertNotIn("category", self.store.set_override("mail:y", {"category": "nope", "hidden": 1}))

    def test_manual_items_and_window(self):
        a = self.store.upsert_manual({"date": "2026-10-22", "category": "task", "qty": 4,
                                      "summary": "Wrote install guide", "entities": [D.OTHER_TASKS]})
        self.store.upsert_manual({"date": "2026-09-01", "summary": "old", "entities": [D.OTHER_TASKS]})
        self.assertTrue(a["id"].startswith("man:"))
        data = self.engine.get_data("2026-10-21", "2026-10-27")
        self.assertEqual([m["summary"] for m in data["manual"]], ["Wrote install guide"])
        a["qty"] = 5
        self.store.upsert_manual(a)
        self.assertEqual(len(self.store.data["manual"]), 2)
        self.assertTrue(self.store.delete_manual(a["id"]))
        with self.assertRaises(ValueError):
            self.store.upsert_manual({"date": "bad"})

    def test_alias_and_ignore(self):
        self.scan()
        self.store.set_alias(["acmesecurity.com"], "ACME Corp")
        data = self.engine.get_data("2026-10-21", "2026-10-27")
        self.assertEqual(data["companies"]["acmesecurity.com"], {"name": "ACME Corp", "src": "alias"})
        self.store.add_ignored(["acmesecurity.com"])
        data = self.engine.get_data("2026-10-21", "2026-10-27")
        self.assertEqual(self.by_subject(data, "VK demo")[0]["entities"], ["int:Dana Hollis"])

    def test_persistence_roundtrip(self):
        self.store.set_override("mail:z", {"summary": "kept"})
        again = D.Store(self.store.store_file, self.store.cache_file)
        self.assertEqual(again.data["overrides"]["mail:z"]["summary"], "kept")


if __name__ == "__main__":
    unittest.main()
