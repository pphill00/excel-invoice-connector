# Excel invoice connector (demo)

An MCP server that lets an AI assistant read an Excel invoice workbook and record payments in it. All customers in the sample are invented.

Need one for your own Excel file or software? [Scope, fixed prices and how to ask](#get-one-for-your-own-system).

![Recorded demo run. Two invoices are overdue, INV-102 and INV-103. A payment of 445.50 for INV-102 is saved. A second payment of 50.00 is refused because the balance is 0.00. Afterwards only INV-103 is overdue.](demo.png)

| Tool | What it does |
|---|---|
| `list_invoices` | Every invoice with its amount, total paid and balance |
| `list_overdue` | Invoices due before a date that still have a balance |
| `record_payment` | Adds one payment row. Changes the file |

A payment is refused, and the assistant is told why, if it is more than the balance, repeats a reference, names an unknown invoice, or uses a balance that is out of date. Before each save the previous file is kept as `<name>.bak.xlsx`.

## Install the bundle
The [v1.0.0 release](https://github.com/pphill00/excel-invoice-connector/releases/tag/v1.0.0) has `excel-invoice-connector.mcpb` for assistants that open MCP bundles, and `sample.xlsx` to try it with. Choose the workbook when the assistant asks for it. The first start downloads the Python packages.

## Run it from source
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
- The bundle, unpacked and started with `uv` as its manifest says. It was not tried inside a desktop assistant.
- Automated tests pass on Windows and Linux with Python 3.12 ([test runs](https://github.com/pphill00/excel-invoice-connector/actions/workflows/test.yml)). Not tested on macOS.

## Limits
- The workbook needs sheets named `Invoices` and `Payments` with the columns in `make_sample.py`.
- Close the workbook in Excel before recording a payment. One user at a time.
- The library that saves the file drops some Excel features, such as slicers.
- The server does not ask for approval itself. Set your assistant to ask before it calls `record_payment`.
- The assistant's provider receives the invoice data that the tools return.

## Get one for your own system
I build connectors like this for Excel files, or for software with a documented API that your plan lets you use.

| Scope | Fixed price (USD) | Time after sample data arrives |
|---|---|---|
| One system, up to 4 actions, 1 revision round | $600 | 5 days |
| Two systems, up to 10 actions, 2 revision rounds | $1,800 | 10 days |

You receive the source code, automated tests for every action, and a plain-language guide to install and run it. AI agents build and test the work. Contact is in writing only, no calls.

[Open an inquiry](https://github.com/pphill00/excel-invoice-connector/issues/new?title=Connector+inquiry%3A+&body=This+issue+is+public.+Please+post+no+customer+data%2C+passwords%2C+keys+or+private+file+names.%0A%0A1.+Which+system+or+file+type+should+the+assistant+use%3F+Link+its+API+documents+if+it+has+any.%0A2.+What+should+the+assistant+look+up%3F+What+may+it+change%3F%0A3.+Which+assistant+do+you+use%2C+and+on+which+operating+system%3F%0A). It costs nothing: I read the API documents and tell you in writing whether the actions you want are possible. We agree the scope and the payment platform in writing before any work or payment. Inquiries are public, so post no customer data, passwords or keys.

Not a fit: moving money, medical records, or software with no API.

The code in this repository is under the MIT licence.
