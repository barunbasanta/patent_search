from datetime import date
from io import BytesIO
import unittest

from openpyxl import load_workbook

from patents import Patent, compile_reports, export_reports, read_roster, search_bounds


class PatentReportTest(unittest.TestCase):
    def setUp(self):
        self.roster = read_roster(
            b"Name,Program,Aliases\nDaniel Anderson,1,Daniel G. Anderson\n"
            b"Matthew Vander Heiden,3,\nRegina Barzilay,1,\n", "csv")
        self.start, self.end = search_bounds(2026, date(2026, 12, 2))

    def test_scope_identity_dedup_and_programs(self):
        records = [
            Patent("US12345678B2", "=Literal title", self.end,
                   ("ANDERSON, DANIEL G.", "Matthew G. VanderHeiden"), ("Massachusetts Institute of Technology",)),
            Patent("US12345678B2", "=Literal title", self.end,
                   ("Daniel Anderson",), ("Massachusetts Institute of Technology",)),
            Patent("WO2026000011A1", "Review candidate", self.start,
                   ("Regina Barzilay",), ("Company Inc.",)),
            Patent("WO2026000012A1", "Publication after cutoff", date(2026, 12, 3),
                   ("Regina Barzilay",), ("MIT",)),
            Patent("WO2026000013A9", "Correction", self.end, ("Regina Barzilay",), ("MIT",)),
            Patent("WO2026000014A1", "Namesake", self.end, ("Anthony Anderson",), ("MIT",)),
        ]
        verified, review, compact, summary = compile_reports(self.roster, records, self.start, self.end)
        self.assertEqual(len(verified), 2)
        self.assertEqual(len(review), 1)
        self.assertEqual(len(compact), 1)
        self.assertEqual(compact[0][6:], (1, None, 1))
        self.assertEqual(summary[-1][2:4], (0, 1))
        downloads = export_reports((verified, review, compact, summary), self.start, self.end)
        detail = load_workbook(BytesIO(downloads["Verified"]))
        template = load_workbook(BytesIO(downloads["Template_Format"]))
        self.assertEqual(template["Patents By Faculty"]["D2"].value, "=Literal title")
        self.assertEqual(template["Patents By Faculty"]["D2"].data_type, "s")
        self.assertEqual(detail["2026 Patents"].max_row, 4)
        self.assertEqual(template["Needs Review"].max_row, 2)

    def test_empty_search_exports_and_full_year(self):
        start, end = search_bounds(2035, None)
        self.assertEqual((start, end), (date(2035, 1, 1), date(2035, 12, 31)))
        report = compile_reports(self.roster, [], start, end)
        books = export_reports(report, start, end)
        template = load_workbook(BytesIO(books["Template_Format"]))
        self.assertEqual(template["Patents By Faculty"].max_row, 1)
        self.assertEqual(template["Faculty Search Summary"].max_row, 4)

    def test_rejects_wrong_year_and_conflicting_programs(self):
        with self.assertRaises(ValueError):
            search_bounds(2026, date(2025, 12, 2))
        with self.assertRaises(ValueError):
            read_roster(b"Name,Program\nDaniel Anderson,1\nDaniel Anderson,2\n", "csv")


if __name__ == "__main__":
    unittest.main()
