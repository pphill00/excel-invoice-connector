"""Starts server.py and calls it through an MCP client over stdio."""
import hashlib
import os
import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from mcp import Client, StdioServerParameters

from ledger import load
from make_sample import make

SERVER = str(Path(__file__).with_name("server.py"))


class ServerTest(unittest.IsolatedAsyncioTestCase):
    async def test_read_pay_and_refuse(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, "sample.xlsx")
            make(path)
            async with Client(StdioServerParameters(command=sys.executable, args=[SERVER, path])) as client:
                tools = {t.name for t in (await client.list_tools()).tools}
                self.assertEqual(tools, {"list_invoices", "list_overdue", "record_payment"})

                invoices = await client.call_tool("list_invoices", {})
                self.assertEqual(len(invoices.structured_content["result"]), 4)
                overdue = await client.call_tool("list_overdue", {"as_of": "2026-12-21"})
                self.assertEqual([i["invoice"] for i in overdue.structured_content["result"]], ["INV-102", "INV-103"])

                payment = {"invoice": "INV-102", "amount": "445.50", "paid_on": "2026-12-21",
                           "reference": "BANK-9", "expected_balance": "445.50"}
                before = hashlib.sha256(Path(path).read_bytes()).digest()
                for change, message in (({"amount": "500"}, "more than the balance"),
                                        ({"expected_balance": "10"}, "The balance of INV-102 is 445.5"),
                                        ({"invoice": "INV-999"}, "does not exist"),
                                        ({"paid_on": "yesterday"}, "date")):
                    refused = await client.call_tool("record_payment", payment | change)
                    self.assertTrue(refused.is_error, change)
                    self.assertIn(message, refused.content[0].text)
                self.assertEqual(hashlib.sha256(Path(path).read_bytes()).digest(), before)

                saved = await client.call_tool("record_payment", payment)
                self.assertFalse(saved.is_error, saved.content)
                self.assertEqual(load(path)["INV-102"]["balance"], Decimal(0))
                again = await client.call_tool("record_payment", payment)
                self.assertTrue(again.is_error)
                self.assertIn("The balance of INV-102 is 0.00", again.content[0].text)

                os.remove(path)
                missing = await client.call_tool("list_invoices", {})
                self.assertTrue(missing.is_error)
                self.assertIn("sample.xlsx", missing.content[0].text)


if __name__ == "__main__":
    unittest.main()
