from datetime import date
from io import BytesIO
import unittest

from openpyxl import load_workbook

from patents import Patent, compile_reports, export_reports, read_roster
from supplement import finalize_log, merge_supplement, read_supplement


class SupplementalTests(unittest.TestCase):
    def setUp(self):
        self.roster = read_roster(b"Name,Program\nRobert Langer,1\nGiovanni Traverso,3\n", "csv")
        self.start = date(2026, 1, 1)
        self.end = date(2026, 12, 2)
        self.header = ("Patent ID,KI Faculty,Decision,Evidence,"
                       "Publication or Grant Date,Title of Patent,Assignee\n")

    def run_report(self, text, live):
        entries = read_supplement((self.header + text).encode(), "csv", self.roster)
        patents, approvals, logs = merge_supplement(live, entries, self.start, self.end)
        report = compile_reports(self.roster, patents, self.start, self.end, approvals)
        return report, finalize_log(logs, report)

    def test_exact_record_and_normalized_dedup(self):
        result, audit = self.run_report(
            "US20260066051A1,Robert Langer,Confirmed,Checked publication,,,\n",
            [Patent("US-2026066051-A1", "Lung study", date(2026, 3, 5), ("Langer JR Robert",), ("PrognomiQ",)),
             Patent("US20260066051A1", "Lung study", date(2026, 3, 5), (), ("PrognomiQ",))])
        self.assertEqual(len(result[0]), 1)
        self.assertEqual(result[2][0][2], "US20260066051A1")
        self.assertEqual(audit[0][2], "Returned for selected period")

    def test_reference_feeds_both_exports_and_program_flags(self):
        result, audit = self.run_report(
            "WO2026207411A1,Robert Langer,Confirmed,Checked inventor,2026-10-01,Implant,MIT\n"
            "WO2026207411A1,Giovanni Traverso,Confirmed,Checked co-inventor,2026-10-01,Implant,MIT\n", [])
        books = export_reports(result, self.start, self.end, audit)
        verified = load_workbook(BytesIO(books["Verified"]))
        template = load_workbook(BytesIO(books["Template_Format"]))
        self.assertEqual(verified["2026 Patents"].max_row, 3)
        self.assertEqual(template["Patents By Faculty"].max_row, 2)
        self.assertEqual([template["Patents By Faculty"].cell(2, c).value for c in (7,8,9)], [1,None,1])
        self.assertEqual(template["Supplemental Review"]["E2"].value, "Included in both exports")

    def test_review_incomplete_out_of_range_and_conflicts(self):
        result, audit = self.run_report(
            "WO2026207411A1,Robert Langer,Review,,,,\n"
            "US20260066051A1,Robert Langer,Confirmed,Checked publication,,,\n"
            "US20260066052A1,Robert Langer,Confirmed,Checked publication,2026-12-03,Study,Company\n"
            "WO2026207005A1,Robert Langer,Confirmed,Checked publication,2026-10-01,Implant,MIT\n"
            "WO2026207005A1,Giovanni Traverso,Confirmed,Checked publication,2026-10-02,Implant,MIT\n", [])
        self.assertEqual(result[2], [])
        self.assertEqual([row[4] for row in audit], [
            "Lookup only. Confirmation pending", "Needs date, title, and assignee",
            "Outside selected period", "Date conflict. Confirmation not applied",
            "Date conflict. Confirmation not applied"])

    def test_evidence_required(self):
        with self.assertRaisesRegex(ValueError, "requires Evidence"):
            self.run_report("US20260066051A1,Robert Langer,Confirmed,,,,\n", [])


if __name__ == "__main__":
    unittest.main()
