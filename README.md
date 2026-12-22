# Excel invoice connector (demo)

An MCP server that lets an AI assistant read an Excel invoice workbook and record payments in it. All customers in the sample are invented.

| Tool | What it does |
|---|---|
| `list_invoices` | Every invoice with its amount, total paid and balance |
| `list_overdue` | Invoices due before a date that still have a balance |
| `record_payment` | Adds one payment row. Changes the file |

A payment is refused, and the assistant is told why, if it is more than the balance, repeats a reference, names an unknown invoice, or uses a balance that is out of date. Before each save the previous file is kept as `<name>.bak.xlsx`.

## Run it
Python 3.12 or later:

    python -m venv .venv
    .venv/Scripts/python -m pip install -r requirements.txt
    .venv/Scripts/python make_sample.py
    .venv/Scripts/python test_ledger.py
    .venv/Scripts/python test_server.py

On macOS or Linux use `.venv/bin/python`. Then add this to your assistant's MCP settings, with full paths:

    {"mcpServers": {"excel-invoices": {
      "command": "<folder>/.venv/Scripts/python.exe",
      "args": ["<folder>/server.py", "<folder>/sample.xlsx"]}}}

## Tested
- Automated tests of the workbook rules, and of the server through an MCP client.
- A workbook saved by the connector opened in desktop Excel, and its formulas calculated.
- One run with Claude Haiku 5.5 in Claude Code: it listed the overdue invoices, saved one payment, and reported why a second one was refused.
- Tested on Windows with Python 3.12 only.

## Limits
- The workbook needs sheets named `Invoices` and `Payments` with the columns in `make_sample.py`.
- Close the workbook in Excel before recording a payment. One user at a time.
- The library that saves the file drops some Excel features, such as slicers.
- The server does not ask for approval itself. Set your assistant to ask before it calls `record_payment`.
- The assistant's provider receives the invoice data that the tools return.
