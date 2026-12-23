"""Proves the report against the answer key. Run: python -m unittest discover tests"""
import json
import shutil
import sys
import tempfile
import unittest
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from make_report import build  # noqa: E402
from report_workbook import write_report  # noqa: E402

KEY = json.loads((ROOT / "tests" / "answer_key.json").read_text())
PROBLEMS = {"no category": "No category", "wrong month": "Date is outside the month",
            "no amount": "No amount", "bad date": "Date cannot be read"}


def edit(change):
    """Builds the report from a temporary copy of the input after one change to it."""
    with tempfile.TemporaryDirectory() as temp:
        folder = Path(temp) / "input"
        shutil.copytree(ROOT / "input", folder)
        change(folder)
        return build(folder)


class AgainstTheAnswerKey(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.db = build()

    def test_every_row_matches(self):
        """Month, site, date, supplier, category, invoice, amount and outcome, for every row."""
        want, got = Counter(), Counter()
        for r in KEY["rows"]:
            p = r["problem"]
            want[(r["month"], r["job"], None if p == "bad date" else r["date"], r["supplier"],
                  None if p == "no category" else r["category"], r["invoice"].replace("-", "").lower(),
                  None if p == "no amount" else r["cents"], r["status"], PROBLEMS.get(p))] += 1
        for r in self.db.execute("SELECT * FROM judged"):
            got[(r["month"], r["job"], r["date"], r["supplier"], r["category"], r["invoice_key"], r["cents"], r["status"], r["problem"])] += 1
        self.assertEqual(want, got)

    def test_totals_match_to_the_cent(self):
        want = defaultdict(int)
        for r in KEY["rows"]:
            if r["status"] == "included":
                want[r["month"], r["job"], r["category"]] += r["cents"]
        for r in self.db.execute("SELECT * FROM month_costs"):
            i = int(r["month"][5:]) - 7
            self.assertEqual(r["actual"], want[r["month"], r["job"], r["category"]])
            self.assertEqual(r["budget"], KEY["budget"][r["job"]][r["category"]][i] * 100)

    def test_no_row_is_lost(self):
        for r in self.db.execute("SELECT * FROM file_checks"):
            self.assertEqual(r["rows_read"], r["rows_included"] + r["rows_duplicate"] + r["rows_held"])

    def test_only_the_planted_wrong_total_is_reported(self):
        bad = [tuple(r) for r in self.db.execute("SELECT month, site, result FROM file_checks WHERE result <> 'Agrees'")]
        self.assertEqual(bad, [("2026-11", "Marri Rail Siding", "Site total is wrong")])

    def test_only_the_planted_questions_are_asked(self):
        asked = Counter(r[0] for r in self.db.execute("SELECT question FROM to_check WHERE in_total = 'Counted'"))
        self.assertEqual(asked, {"Which site does it belong to?": 4, "Is the amount right?": 1})

    def test_bridge_adds_up(self):
        steps = [r["cents"] for r in self.db.execute("SELECT cents FROM bridge ORDER BY place")]
        self.assertEqual(sum(steps[:-1]), steps[-1])
        self.assertEqual(steps[-1], self.db.execute("SELECT actual FROM headline").fetchone()[0])

    def test_the_words_agree_with_the_figures(self):
        h = self.db.execute("SELECT * FROM headline").fetchone()
        dollars = lambda cents: f"${round(cents / 100):,}"
        self.assertEqual(h["finding"], f"Cost is {dollars(h['over'])} ({h['over'] / h['budget']:.1%}) over budget.")
        self.assertEqual(h["main_reason"], f"Karri Haul Road is {dollars(h['worst_over'])} over, mostly plant hire.")
        self.assertIn(f"With them in, cost would be {dollars(h['over'] + h['held_cents'])} over budget.", h["waiting"])
        self.assertEqual((h["sites_title"], h["trend_title"]), ("2 of 6 sites are over budget", "Karri Haul Road: over 2 months in a row"))

    def test_excel_report_holds_the_same_figures(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp) / "report.xlsx"
            write_report(self.db, path)
            sheet = openpyxl.load_workbook(path, data_only=True)["Report"]
            shown = {sheet.cell(r, 1).value: sheet.cell(r, 3).value for r in range(7, 13)}
        for r in self.db.execute("SELECT site, actual FROM by_site"):
            self.assertAlmostEqual(shown[r["site"]], r["actual"] / 100, places=2)


class WhenSomethingIsWrong(unittest.TestCase):
    def test_missing_site_file_is_named(self):
        db = edit(lambda f: next(f.glob("Site files/2026-11/KARRI*")).unlink())
        row = db.execute("SELECT result FROM file_checks WHERE month = '2026-11' AND site = 'Karri Haul Road'").fetchone()
        self.assertEqual(row["result"], "File missing")

    def test_unknown_site_file_stops_the_run(self):
        def rename(f):
            path = next(f.glob("Site files/2026-11/KARRI*"))
            path.rename(path.with_name("costs.xlsx"))
        with self.assertRaisesRegex(SystemExit, "match no site"):
            edit(rename)

    def test_the_four_mistakes_on_the_demo_page_are_caught(self):
        """An extra zero, a date that does not exist, a misspelled supplier and a line typed in twice."""
        def outcome(cells, row):
            def change(f):
                path = next(f.glob("Site files/2026-11/Tuart*"))
                book = openpyxl.load_workbook(path)
                sheet = book.worksheets[0]
                for place, value in cells.items():
                    sheet[place] = sheet[value].value if value in ("B7", "C7", "D7", "E7", "F7", "G7") else value
                book.save(path)
            db = edit(change)
            where = "month = '2026-11' AND file LIKE '%Tuart%' AND row = ?"
            asked = db.execute(f"SELECT question FROM to_check WHERE {where}", (row,)).fetchall()
            return db.execute(f"SELECT status FROM judged WHERE {where}", (row,)).fetchone()[0], [r[0] for r in asked]
        self.assertEqual(outcome({"G7": "$39,406.00"}, 7), ("included", ["Is the amount right?"]))
        self.assertEqual(outcome({"B7": "31.11.26"}, 7), ("held", ["What is the date?"]))
        self.assertEqual(outcome({"D7": "Kooaburra Crew Services"}, 7), ("included", ["Is this a new supplier?"]))
        self.assertEqual(outcome({f"{c}8": f"{c}7" for c in "BCDEFG"}, 8), ("duplicate", []))

    def test_new_supplier_is_kept_and_flagged(self):
        def rename(f):
            path = next(f.glob("Site files/2026-11/Jarrah*"))
            book = openpyxl.load_workbook(path)
            book["Costs"]["B5"] = "Platypus Pumps"
            book.save(path)
        rows = edit(rename).execute("SELECT supplier, in_total FROM to_check WHERE question = 'Is this a new supplier?'").fetchall()
        self.assertEqual([tuple(r) for r in rows], [("Platypus Pumps", "Counted")])

    def test_renamed_heading_does_not_drop_a_file_silently(self):
        def rename(f):
            path = next(f.glob("Site files/2026-11/Jarrah*"))
            book = openpyxl.load_workbook(path)
            book["Costs"]["F4"] = "Money"
            book.save(path)
        rows = edit(rename).execute("SELECT count(*) FROM to_check WHERE month = '2026-11' AND site = 'Jarrah Bridge' AND question = 'What is the amount?'")
        self.assertGreater(rows.fetchone()[0], 40)


if __name__ == "__main__":
    unittest.main()
