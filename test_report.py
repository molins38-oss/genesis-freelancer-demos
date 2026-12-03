from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import load_workbook

from report import build_report, consolidate


FIXTURES = sorted(Path("fixtures").glob("orders_*"))


class ReportTests(unittest.TestCase):
    def test_consolidation_accounts_for_every_input_row(self):
        orders, log = consolidate(FIXTURES)
        self.assertEqual(len(orders), 7)
        self.assertEqual(orders["ORD-104"][2], Decimal("0"))
        self.assertEqual(orders["ORD-103"][1], "Unassigned")
        self.assertEqual({row[0]: row[3] for row in log},
                         {"ORD-103": "Retained", "ORD-102": "Removed", "ORD-107": "Excluded"})
        self.assertEqual(sum(row[2] for row in orders.values()), Decimal("750.00"))

    def test_workbook_reopens_with_filter_chart_and_live_totals(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "report.xlsx"
            self.assertEqual(build_report(FIXTURES, path), (7, Decimal("750.00"), 3))
            book = load_workbook(path)
            try:
                self.assertEqual(book.sheetnames, ["Summary", "Master orders", "Import log"])
                self.assertEqual(book["Master orders"].auto_filter.ref, "A1:F8")
                self.assertEqual(book["Import log"].max_row, 4)
                self.assertEqual(book["Summary"]["C5"].value, "=SUM(C2:C4)")
                self.assertEqual(len(book["Summary"]._charts), 1)
            finally:
                book.close()


if __name__ == "__main__":
    unittest.main()
