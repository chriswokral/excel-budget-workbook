#!/usr/bin/env python3
"""CSV import validation and categorisation. Expected counts are hand-checked against
samples/bank_export_sample.csv (39 data rows)."""
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from import_csv import (  # noqa: E402
    ISSUE_BAD_AMOUNT,
    ISSUE_BAD_DATE,
    ISSUE_DUPLICATE,
    ISSUE_FUTURE_DATE,
    ISSUE_UNCATEGORISED,
    import_bank_csv,
    parse_amount,
    parse_date,
)
from generate_workbook import generate  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

SAMPLE_CSV = ROOT / "samples" / "bank_export_sample.csv"
RULES = ROOT / "samples" / "category_rules.csv"
# Fixed "today" so the 2030-06-15 Harbor Bistro row is always future-dated.
AS_OF = date(2025, 12, 31)

D = Decimal


class ParseHelpersTests(unittest.TestCase):
    def test_dates(self):
        self.assertEqual(parse_date("2025-03-14"), date(2025, 3, 14))
        self.assertEqual(parse_date("14/03/2025"), date(2025, 3, 14))
        self.assertIsNone(parse_date("not-a-date"))

    def test_amounts(self):
        self.assertEqual(parse_amount("2850.00"), D("2850.00"))
        self.assertEqual(parse_amount("-124,35"), D("-124.35"))
        self.assertEqual(parse_amount("(72.15)"), D("-72.15"))
        self.assertIsNone(parse_amount("broken"))


class ImportSampleTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.transactions, cls.report = import_bank_csv(SAMPLE_CSV, RULES, as_of=AS_OF)

    def test_issue_counts_hand_checked(self):
        # Rows 21 and 34: duplicate Harbor Market 2025-02-25 -131.22
        self.assertEqual(self.report.issue_counts[ISSUE_DUPLICATE], 2)
        self.assertEqual(self.report.issue_rows[ISSUE_DUPLICATE], [21, 34])
        # Row 36: not-a-date
        self.assertEqual(self.report.issue_counts[ISSUE_BAD_DATE], 1)
        # Row 37: amount "broken"
        self.assertEqual(self.report.issue_counts[ISSUE_BAD_AMOUNT], 1)
        # Row 35: Mystery kiosk snacks
        self.assertEqual(self.report.issue_counts[ISSUE_UNCATEGORISED], 1)
        # Row 38: 2030-06-15 Harbor Bistro
        self.assertEqual(self.report.issue_counts[ISSUE_FUTURE_DATE], 1)

    def test_imported_transaction_count(self):
        # 39 CSV rows − bad date − bad amount − uncategorised = 36 loaded transactions
        self.assertEqual(len(self.report.rows), 39)
        self.assertEqual(len(self.transactions), 36)

    def test_spending_by_category_hand_checked(self):
        """Expense totals including duplicate grocery and extra transport rows.

        Groceries: 124.35 + 98.44 + 131.22 + 131.22 (duplicate) = 485.23
        Dining: 58.20 + 72.15 + 41.30 + 33.00 (future Harbor Bistro) = 204.65
        Transport: 62.50 + 62.50 + 41.00 (Pondview fuel) = 166.00
        Utilities: 142.88 + 118.60 = 261.48; Rent 3300; Healthcare 45; Shopping 89.99
        Grand total expenses = 4552.35 (base quarter 4347.13 + 131.22 dup + 33 bistro + 41 fuel)
        """
        spend: dict[str, Decimal] = {}
        for tx in self.transactions:
            if tx["kind"] != "Expense":
                continue
            cat = str(tx["cat"])
            spend[cat] = spend.get(cat, D("0")) + (-D(str(tx["amt"])))
        self.assertEqual(spend["Groceries"], D("485.23"))
        self.assertEqual(spend["Dining"], D("204.65"))
        self.assertEqual(spend["Transport"], D("166.00"))
        self.assertEqual(sum(spend.values(), D("0")), D("4552.35"))

    def test_transfers_and_card_payments_not_spending(self):
        kinds = {tx["kind"] for tx in self.transactions}
        self.assertIn("Transfer Out", kinds)
        self.assertIn("Card Payment", kinds)
        expense_amt = sum(
            (-D(str(tx["amt"])) for tx in self.transactions if tx["kind"] == "Expense"), D("0")
        )
        self.assertEqual(expense_amt, D("4552.35"))

    def test_json_summary_matches_counts(self):
        data = self.report.to_dict()
        self.assertEqual(data["issue_counts"]["duplicate"], 2)
        self.assertEqual(data["issue_counts"]["uncategorised"], 1)

    def test_workbook_has_import_check_sheet(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "budget.xlsx"
            generate(path, transactions=self.transactions, import_report=self.report)
            wb = load_workbook(path)
            self.assertIn("Import Check", wb.sheetnames)
            ws = wb["Import Check"]
            self.assertEqual(ws.cell(4, 2).value, 2)  # duplicate count row
            # Detail rows sit directly under the header, with no blank gaps.
            self.assertEqual(ws.cell(11, 1).value, "Row")
            detail = []
            r = 12
            while ws.cell(r, 1).value is not None:
                detail.append(ws.cell(r, 1).value)
                r += 1
            self.assertEqual(detail, [21, 34, 35, 36, 37, 38])


if __name__ == "__main__":
    unittest.main()