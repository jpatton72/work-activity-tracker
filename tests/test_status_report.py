"""
Tests for status_report.py — run from the repo root:

    python -m unittest discover -s tests -v

Uses the fake Outlook from test_dashboard and a synthetic template that
mirrors the real one's structure (tests/make_template.py).
"""

import datetime as dt
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))

import openpyxl                            # noqa: E402

import dashboard as D                      # noqa: E402
import fake_outlook as F                   # noqa: E402
import make_template                       # noqa: E402
import status_report as S                  # noqa: E402
import test_dashboard as TD                # noqa: E402

T = dt.datetime


def fake_report_chat(messages, schema):
    """Stub model covering every schema the app sends."""
    if schema is S.RECAP_SCHEMA:
        lines = [l for l in messages[1]["content"].splitlines() if l.startswith("[")]
        rows = []
        for line in lines[:S.MAX_RECAP_ROWS]:
            n = int(line[1:line.index("]")])
            typ = "Demo" if "demo" in line.lower() else \
                  "Design Review" if "current type: Design Review" in line else "Other"
            rows.append({"sources": [n], "date": "", "account": "", "type": typ,
                         "outcome": f"outcome {n}"})
        return {"summary": "Model summary.", "rows": rows}
    if schema is S.PLAN_SCHEMA:
        n = len([l for l in messages[1]["content"].splitlines() if l.startswith("[")])
        return {"items": [{"id": i, "type": "Demo", "activity": f"planned {i}", "notes": ""}
                          for i in range(1, n + 1)]}
    if schema is S.RISK_SCHEMA:
        n = len([l for l in messages[1]["content"].splitlines() if l.startswith("[")])
        return {"items": [{"source": i, "item": f"risk {i}", "owner": "Casey Rowe",
                           "due": "none", "ask": "someone: something"} for i in range(1, n + 1)]}
    return TD.fake_chat(messages, schema)


class Helpers(unittest.TestCase):
    def test_travel(self):
        self.assertEqual(S.infer_travel("1200 Main St, Columbus, OH"), "Y")
        self.assertEqual(S.infer_travel("Acme HQ - Dayton, OH"), "Y")
        self.assertEqual(S.infer_travel("Microsoft Teams Meeting"), "N")
        self.assertEqual(S.infer_travel("", online=True), "N")
        self.assertEqual(S.infer_travel("Conference Room B", online=True), "N")
        self.assertEqual(S.infer_travel("Conference Room B"), "TBD")
        self.assertEqual(S.infer_travel(""), "TBD")

    def test_shift_formula(self):
        self.assertEqual(S.shift_formula('=SUM(A20:A25)+$B$5', 20, 3), '=SUM(A23:A28)+$B$5')
        f = '="Next"&IF($B$5="",""," (Wk of "&TEXT($B$5+7,"mm/dd")&")")'
        self.assertEqual(S.shift_formula(f, 20, 3), f)
        f = '=COUNTIF(Activities[Type],"Demo")+LOG10(A30)'
        self.assertEqual(S.shift_formula(f, 20, 2), '=COUNTIF(Activities[Type],"Demo")+LOG10(A32)')

    def test_monday(self):
        self.assertEqual(S.monday_of("2026-11-01"), dt.date(2026, 10, 26))
        self.assertEqual(S.monday_of(dt.date(2026, 10, 26)), dt.date(2026, 10, 26))

    def test_report_path_versions(self):
        with tempfile.TemporaryDirectory() as d:
            p1 = S.report_path(d, "Casey Rowe", dt.date(2026, 10, 26), dt.date(2026, 10, 30))
            self.assertEqual(p1, Path(d) / "2026" /
                             "FSEStatusReport_CaseyRowe_Week-2026-10-26_v1_2026-10-30.xlsx")
            p1.parent.mkdir(parents=True)
            p1.write_bytes(b"x")
            p2 = S.report_path(d, "Casey Rowe", dt.date(2026, 10, 26), dt.date(2026, 10, 31))
            self.assertTrue(p2.name.startswith("FSEStatusReport_CaseyRowe_Week-2026-10-26_v2_"))


class TemplateWriting(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.template = make_template.build(Path(self.tmp.name) / "template.xlsx")

    def tearDown(self):
        self.tmp.cleanup()

    def fill(self, recap_n=14, next_n=3, two_n=7):
        recap = [{"date": "2026-10-27", "account": ["Acme", "Lakeview HS", ""][i % 3],
                  "type": ["Demo", "Design Review", "Dealer Training"][i % 3],
                  "contact": "Sam Ortiz", "outcome": f"o{i}"} for i in range(recap_n)]
        plan = lambda n, d: [{"date": d, "activity": f"a{i}", "type": "POC", "account": "B",
                              "notes": "", "travel": "TBD"} for i in range(n)]
        out = Path(self.tmp.name) / "out.xlsx"
        S.fill_template(self.template, out,
                        {"week_of": dt.date(2026, 10, 26), "fse": "Casey Rowe",
                         "region": "Enterprise", "summary": "Good week.",
                         "se_requests_open": "3"},
                        {"recap": recap, "next": plan(next_n, "2026-11-03"),
                         "two": plan(two_n, "2026-11-10"),
                         "risks": [{"raised": "2026-10-27", "item": "Spec", "owner": "Me",
                                    "due": "none", "ask": "Sam: ok"}]})
        return openpyxl.load_workbook(out)["Weekly Report"]

    def test_grow_tables_and_shift_everything_below(self):
        ws = self.fill()
        self.assertEqual({n: ws.tables[n].ref for n in ws.tables},
                         {"Activities": "A13:E27", "NextWeek": "A30:F35",
                          "TwoWeeksOut": "A38:F45", "Risks": "A48:E51"})
        dvs = {dv.formula1: str(dv.sqref) for dv in ws.data_validations.dataValidation}
        self.assertEqual(dvs['"Demo,Design Review,Discovery,Dealer Training,POC,Internal,Other"'],
                         "C14:C27 C31:C35 C39:C45")
        self.assertEqual(dvs['"Y,N,TBD"'], "F31:F35 F39:F45")
        self.assertIn("Enterprise", next(f for f in dvs if f.startswith('"Federal')))
        self.assertEqual(ws.print_area, "'Weekly Report'!$A$1:$F$51")
        # The "Next Week" title formula moved down intact (it points at B5, above).
        self.assertTrue(ws["A29"].value.startswith('="Next Week'))
        self.assertIn("$B$5+7", ws["A29"].value)
        self.assertEqual(ws["A10"].value, '=COUNTIF(Activities[Type],"Demo")')
        # Row heights: new rows copy the table row; section rows keep theirs.
        self.assertEqual(ws.row_dimensions[27].height, 30)
        self.assertEqual(ws.row_dimensions[29].height, 20)
        self.assertEqual(ws.row_dimensions[30].height, 24)
        self.assertEqual(ws["A27"].number_format, "mm/dd")

    def test_values(self):
        ws = self.fill(recap_n=2, two_n=3)
        self.assertEqual(ws.tables["Activities"].ref, "A13:E19")     # no growth needed
        self.assertEqual(ws.tables["Risks"].ref, "A38:E41")
        self.assertEqual(ws["B5"].value, T(2026, 10, 26))
        self.assertEqual((ws["D5"].value, ws["B6"].value, ws["D6"].value, ws["D10"].value),
                         ("Casey Rowe", "Enterprise", "Good week.", 3))
        self.assertEqual([ws.cell(14, c).value for c in range(1, 6)],
                         [T(2026, 10, 27), "Acme", "Demo", "Sam Ortiz", "o0"])
        self.assertIsNone(ws["B16"].value)                           # unused rows stay blank
        r = 39                                                       # first Risks data row
        self.assertEqual([ws.cell(r, c).value for c in range(1, 6)],
                         [T(2026, 10, 27), "Spec", "Me", "none", "Sam: ok"])

    def test_not_a_template(self):
        bad = Path(self.tmp.name) / "bad.xlsx"
        openpyxl.Workbook().save(bad)
        with self.assertRaises(ValueError):
            S.fill_template(bad, Path(self.tmp.name) / "o.xlsx", {}, {})


class Drafting(TD.Base):
    def setUp(self):
        super().setUp()
        cal = self.ns.GetDefaultFolder(D.OL_FOLDER_CALENDAR)
        cal._items += [
            F.Appt(T(2026, 10, 28, 10, 0), 60, "Acme site visit", TD.ME, required=[TD.BOB],
                   location="1200 Main St, Columbus, OH"),
            F.Appt(T(2026, 11, 4, 14, 0), 30, "Pilot check-in", TD.ME, required=[TD.SEAN],
                   body="Join on your computer\nhttps://teams.microsoft.com/l/meetup-join/x"),
        ]
        self.engine = self.make_engine(fake_report_chat)
        self.rep = S.StatusReporter(self.engine)
        self.rep.save_settings({"fse_name": "Casey Rowe"})

    def test_draft_with_model(self):
        d = self.rep.draft(dt.date(2026, 10, 19))
        self.assertTrue(d["ai"])
        self.assertEqual(d["summary"], "Model summary.")
        by_subject = {r["outcome"]: r for r in d["recap"]}
        self.assertTrue(by_subject)
        self.assertLessEqual(len(d["recap"]), S.MAX_RECAP_ROWS)
        accounts = {r["account"] for r in d["recap"]}
        # Blank model accounts are filled from the data.
        self.assertIn("Acme Security Systems", accounts)
        contacts = {r["contact"] for r in d["recap"]}
        self.assertIn("Sam Ortiz", contacts)          # tracked RSM on the proposal
        self.assertIn("Alice Doe", contacts)          # untracked DMP person, name flipped
        self.assertTrue(all(r["include"] for r in d["recap"]))
        self.assertTrue(all(w <= r["date"] <= "2026-10-25" for r in d["recap"]
                            for w in ["2026-10-19"]))
        # Next week = 10/26–11/1: the booked site visit, travel inferred.
        [visit] = [r for r in d["next"] if r["account"] == "Acme Security Systems"]
        self.assertEqual((visit["date"], visit["travel"]), ("2026-10-28", "Y"))
        # Two weeks out = 11/2–11/8: Teams link -> no travel; RSM in notes.
        [pilot] = d["two"]
        self.assertEqual(pilot["travel"], "N")
        self.assertIn("Sam Ortiz", pilot["notes"])
        # Risks are suggestions, unticked.
        self.assertTrue(d["risks"])
        self.assertFalse(any(r["include"] for r in d["risks"]))

    def test_draft_without_model(self):
        self.engine.chat_fn = None
        d = self.rep.draft(dt.date(2026, 10, 19))
        self.assertFalse(d["ai"])
        self.assertTrue(d["recap"])
        self.assertIn("activities across", d["summary"])
        self.assertIn("keyword", d["note"])
        self.assertTrue(all(r["type"] in S.TYPES for r in d["recap"] + d["next"] + d["two"]))

    def test_respects_dashboard_edits(self):
        data = self.scan("2026-10-19", "2026-10-25")
        [q] = self.by_subject(data, "Quick question")
        self.store.set_override(q["id"], {"hidden": True})
        d = self.rep.draft(dt.date(2026, 10, 19))
        self.assertNotIn("Alice Doe", {r["contact"] for r in d["recap"]})

    def test_generate_writes_versioned_files(self):
        tmpl = make_template.build(Path(self.tmp.name) / "t.xlsx")
        out_dir = Path(self.tmp.name) / "reports"
        with self.assertRaises(ValueError):
            self.rep.generate({"week": "2026-10-19"})                 # no template yet
        self.rep.save_settings({"template_path": str(tmpl), "save_folder": str(out_dir),
                                "region": "Enterprise"})
        draft = self.rep.draft(dt.date(2026, 10, 19), scan=True)
        draft["recap"][0]["include"] = False
        p1 = Path(self.rep.generate(draft))
        p2 = Path(self.rep.generate(draft))
        self.assertEqual(p1.parent, out_dir / "2026")
        self.assertIn("_Week-2026-10-19_v1_", p1.name)
        self.assertIn("_Week-2026-10-19_v2_", p2.name)
        ws = openpyxl.load_workbook(p1)["Weekly Report"]
        self.assertEqual(ws["D5"].value, "Casey Rowe")
        self.assertNotEqual(ws["E14"].value, draft["recap"][0]["outcome"])   # excluded row

    def test_background_job_and_saved_draft(self):
        self.assertEqual(self.rep.start_draft("2026-10-21"), {"ok": True})
        self.rep._thread.join(timeout=10)
        self.assertEqual(self.rep.status()["state"], "done", self.rep.status())
        got = self.rep.get("2026-10-23")
        self.assertEqual(got["week"], "2026-10-19")
        self.assertTrue(got["draft"]["recap"])
        got["draft"]["summary"] = "edited"
        self.rep.save_draft(got["draft"])
        again = D.Store(self.store.store_file, self.store.cache_file)
        self.assertEqual(again.data["report_drafts"]["2026-10-19"]["summary"], "edited")


class Migration(unittest.TestCase):
    def test_legacy_categories_load_as_report_types(self):
        with tempfile.TemporaryDirectory() as d:
            st = D.Store(Path(d) / "s.json", Path(d) / "c.json")
            st.data["overrides"]["mail:x"] = {"category": "proposal"}
            st.data["manual"].append({"id": "man:1", "date": "2026-10-01",
                                      "category": "troubleshooting", "entities": []})
            st.save()
            again = D.Store(Path(d) / "s.json", Path(d) / "c.json")
            self.assertEqual(again.data["overrides"]["mail:x"]["category"], "design_review")
            self.assertEqual(again.data["manual"][0]["category"], "other")


if __name__ == "__main__":
    unittest.main()
