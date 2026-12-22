import hashlib
import os
import tempfile
import unittest
from datetime import date
from decimal import Decimal

from openpyxl import load_workbook

from ledger import add_payment, load
from make_sample import make


class LedgerTest(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = os.path.join(folder.name, "sample.xlsx")
        make(self.path)

    def digest(self):
        with open(self.path, "rb") as f:
            return hashlib.sha256(f.read()).hexdigest()

    def pay(self, number="INV-102", amount=100, reference="BANK-1", expected=445.5):
        return add_payment(self.path, number, amount, date(2026, 12, 21), reference, expected)

    def test_balances(self):
        balances = {k: v["balance"] for k, v in load(self.path).items()}
        self.assertEqual(balances, {"INV-101": 0, "INV-102": Decimal("445.5"),
                                    "INV-103": Decimal("300.1"), "INV-104": 2150})

    def test_payment_adds_one_row_and_keeps_formulas_and_backup(self):
        before = self.digest()
        self.assertEqual(self.pay(), Decimal("345.5"))
        self.assertEqual(load(self.path)["INV-102"]["balance"], Decimal("345.5"))
        book = load_workbook(self.path)
        self.assertEqual(book["Payments"].max_row, 4)
        self.assertEqual(book["Invoices"]["G3"].value, "=E3-F3")
        with open(self.path.replace(".xlsx", ".bak.xlsx"), "rb") as f:
            self.assertEqual(hashlib.sha256(f.read()).hexdigest(), before)

    def test_refusals_leave_the_file_unchanged(self):
        before = self.digest()
        for bad in (
            {"number": "INV-999"},
            {"amount": 445.51},
            {"amount": 0},
            {"amount": -5},
            {"amount": 1.005},
            {"amount": float("nan")},
            {"amount": float("inf")},
            {"expected": 500},
            {"expected": "all"},
            {"reference": "bank-5530"},
            {"reference": " "},
            {"reference": "=1+1"},
        ):
            with self.subTest(bad), self.assertRaises(ValueError):
                self.pay(**bad)
        self.assertEqual(self.digest(), before)

    def test_damaged_workbook_is_refused(self):
        book = load_workbook(self.path)
        book["Invoices"]["E2"] = "lots"
        book.save(self.path)
        with self.assertRaisesRegex(ValueError, "Invoices row 2"):
            load(self.path)


if __name__ == "__main__":
    unittest.main()
