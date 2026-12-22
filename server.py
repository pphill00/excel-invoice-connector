"""MCP server: lets an AI assistant read an Excel invoice workbook and record payments."""
import sys
from contextlib import contextmanager
from datetime import date

from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

import ledger

if len(sys.argv) != 2:
    sys.exit("Usage: python server.py <workbook.xlsx>")
WORKBOOK = sys.argv[1]
mcp = MCPServer("excel-invoices")


@contextmanager
def _reasons():
    # The SDK shows the assistant only ToolError text; other errors arrive without a reason.
    try:
        yield
    except (ValueError, OSError) as exc:
        raise ToolError(str(exc)) from exc


def _plain(invoice):
    return {k: v if isinstance(v, str) else str(v) for k, v in invoice.items()}


@mcp.tool()
def list_invoices() -> list[dict[str, str]]:
    """List every invoice with its amount, the total paid and the balance still owed."""
    with _reasons():
        return [_plain(i) for i in ledger.load(WORKBOOK).values()]


@mcp.tool()
def list_overdue(as_of: date) -> list[dict[str, str]]:
    """List invoices that were due before as_of (YYYY-MM-DD) and still have a balance."""
    with _reasons():
        return [_plain(i) for i in ledger.load(WORKBOOK).values() if i["due"] < as_of and i["balance"] > 0]


@mcp.tool()
def record_payment(invoice: str, amount: str, paid_on: date, reference: str, expected_balance: str) -> str:
    """Add one payment to the workbook. This changes the file.

    Use it only when the user asked for this payment. amount and expected_balance are plain
    numbers such as "445.50". expected_balance is the balance you last read for the invoice;
    if the file has changed since then, nothing is saved. reference is the bank or cheque
    reference and must be new.
    """
    with _reasons():
        balance = ledger.add_payment(WORKBOOK, invoice, amount, paid_on, reference, expected_balance)
    return f"Saved. The new balance of {invoice} is {balance}."


if __name__ == "__main__":
    mcp.run()
