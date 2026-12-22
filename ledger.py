"""Read an Excel invoice workbook and add payments to it."""
import os
import shutil
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook

INVOICES = ("Invoice", "Customer", "Issued", "Due", "Amount")
PAYMENTS = ("Date", "Invoice", "Amount", "Reference")


def _number(value, where):
    try:
        return Decimal(str(value))
    except InvalidOperation:
        raise ValueError(f"{where}: {value!r} is not a number") from None


def _money(value, where):
    amount = _number(value, where)
    try:
        cents = amount.quantize(Decimal("0.01"))
    except InvalidOperation:
        raise ValueError(f"{where}: {value!r} is not an amount") from None
    if amount != cents or cents <= 0:
        raise ValueError(f"{where}: {value!r} must be above 0, with at most 2 decimals")
    return cents


def _day(value, where):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raise ValueError(f"{where}: {value!r} is not a date")


def _rows(book, name, columns):
    if name not in book.sheetnames:
        raise ValueError(f"The workbook has no sheet named {name}")
    sheet = book[name]
    found = tuple(c.value for c in sheet[1][: len(columns)])
    if found != columns:
        raise ValueError(f"{name}: the first columns must be {', '.join(columns)}")
    for n, row in enumerate(sheet.iter_rows(min_row=2, max_col=len(columns), values_only=True), 2):
        if any(v is not None for v in row):
            yield f"{name} row {n}", row


def _read(book):
    invoices, paid, references = {}, defaultdict(Decimal), set()
    for where, (number, customer, issued, due, amount) in _rows(book, "Invoices", INVOICES):
        number = str(number)
        if number in invoices:
            raise ValueError(f"{where}: invoice {number} is listed twice")
        invoices[number] = {
            "invoice": number,
            "customer": str(customer),
            "issued": _day(issued, where),
            "due": _day(due, where),
            "amount": _money(amount, where),
        }
    for where, (_, number, amount, reference) in _rows(book, "Payments", PAYMENTS):
        if str(number) not in invoices:
            raise ValueError(f"{where}: invoice {number} does not exist")
        paid[str(number)] += _money(amount, where)
        references.add(str(reference).strip().casefold())
    for number, inv in invoices.items():
        inv["paid"] = paid[number]
        inv["balance"] = inv["amount"] - paid[number]
    return invoices, references


def load(path):
    book = load_workbook(path)
    try:
        return _read(book)[0]
    finally:
        book.close()


def add_payment(path, number, amount, paid_on, reference, expected_balance):
    """Append one payment row. The previous file is kept as <name>.bak.xlsx."""
    amount = _money(amount, "amount")
    reference = reference.strip()
    if not reference or reference[0] in "=+-@":
        raise ValueError("reference must be text that does not start with = + - or @")
    book = load_workbook(path)
    try:
        invoices, references = _read(book)
        if number not in invoices:
            raise ValueError(f"Invoice {number} does not exist")
        balance = invoices[number]["balance"]
        if _number(expected_balance, "expected_balance") != balance:
            raise ValueError(f"The balance of {number} is {balance}, not {expected_balance}. Nothing was saved")
        if amount > balance:
            raise ValueError(f"{amount} is more than the balance of {balance}. Nothing was saved")
        if reference.casefold() in references:
            raise ValueError(f"Reference {reference} is already recorded. Nothing was saved")
        sheet = book["Payments"]
        sheet.append([paid_on, number, float(amount), reference])
        sheet.cell(sheet.max_row, 1).number_format = "yyyy-mm-dd"
        sheet.cell(sheet.max_row, 3).number_format = "#,##0.00"
        # shortcut: openpyxl drops some Excel features (e.g. slicers) on save; use Excel itself for such files
        root, ext = os.path.splitext(path)
        temp = f"{root}.tmp{ext}"
        try:
            book.save(temp)
            shutil.copy2(path, f"{root}.bak{ext}")
            os.replace(temp, path)
        except PermissionError:
            raise ValueError("The workbook is open in Excel. Close it and try again. Nothing was saved") from None
        finally:
            if os.path.exists(temp):
                os.remove(temp)
    finally:
        book.close()
    return balance - amount
