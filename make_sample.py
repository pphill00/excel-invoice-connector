"""Create sample.xlsx. All customers and amounts are invented."""
import sys
from datetime import date

from openpyxl import Workbook


def make(path):
    book = Workbook()
    inv = book.active
    inv.title = "Invoices"
    inv.append(["Invoice", "Customer", "Issued", "Due", "Amount", "Paid", "Balance"])
    for n, row in enumerate([
        ("INV-101", "Sample Bakery", date(2026, 9, 1), date(2026, 10, 1), 1200),
        ("INV-102", "Sample Garage", date(2026, 9, 20), date(2026, 10, 20), 845.5),
        ("INV-103", "Sample Bakery", date(2026, 10, 15), date(2026, 11, 14), 300.1),
        ("INV-104", "Sample Dental", date(2026, 12, 1), date(2026, 12, 31), 2150),
    ], 2):
        inv.append([*row, f"=SUMIFS(Payments!C:C,Payments!B:B,A{n})", f"=E{n}-F{n}"])
    pay = book.create_sheet("Payments")
    pay.append(["Date", "Invoice", "Amount", "Reference"])
    pay.append([date(2026, 9, 28), "INV-101", 1200, "BANK-5501"])
    pay.append([date(2026, 10, 25), "INV-102", 400, "BANK-5530"])
    for sheet in book:
        for col in "ABCDEFG":
            sheet.column_dimensions[col].width = 16
    book.save(path)


if __name__ == "__main__":
    make(sys.argv[1] if len(sys.argv) > 1 else "sample.xlsx")
