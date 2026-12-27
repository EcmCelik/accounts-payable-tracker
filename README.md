# Accounts Payable & Due Date Tracker

A Python/Tkinter desktop application for transforming structured Excel ledger exports into actionable invoice due-date reports. It demonstrates business process automation, data parsing, date-based analysis, FIFO allocation, and Excel reporting.

## Features

- Import repeated account blocks from Excel (.xls and .xlsx).
- Calculate invoice due dates from the invoice date plus a configurable payment term.
- Reconcile positive obligations against negative movements using FIFO (opening balances first).
- Select an as-of date from a calendar and filter accounts due by that date.
- Search and sort accounts by code, name, oldest due date, balance, amount due, or due invoice count.
- Exclude or restore accounts; excluded account codes are saved locally.
- Export currency-separated Excel totals, invoice-level remaining balances, and color-coded aging bands.
- Configure document-number prefixes to distinguish sales invoices and payments.
- Generate a fictional example ledger without using sensitive company data.

## Technologies

Python · Tkinter · openpyxl · xlrd · XlsxWriter · Decimal · PyInstaller (optional)

## Getting started

Install Python 3.10+ with Tkinter. Open a terminal in the project folder and run:

```bash
python -m pip install -r requirements.txt
python demo.py
python app.py
```

On Linux, your operating system may require a separate Tkinter package.

### Try the demo

1. Click **Import Excel** and select the generated `demo-ledger.xlsx`.
2. Use today's date as **As-of date** and keep the term at 21 days.
3. The expected due balance is **USD 1,000.00 and EUR 800.00** across three suppliers. Currencies are reported independently.
4. Select **Due only**, search accounts, or try excluding and restoring a supplier.
5. Choose **Export Excel** to create a new report file.

The demo is fictional and uses dates relative to the day it was generated. For a reproducible historical test:

```bash
python demo.py --as-of 2026-06-30 --output example-ledger.xlsx
```

Set the application as-of date to **30.06.2026** in that case. The same expected totals apply.

## Supported input format

The first worksheet contains one or more account blocks. Each starts with these 12 columns, in order:

| Document Date | Document No | Account Code | Account Name | Source | Due Date | Description | Currency | Debit | Credit | Balance | D/C |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |

Each transaction row must contain the document date and number, account code and name, source (e.g. Invoice), currency, and debit/credit amounts. Each account block ends with a row containing **TOTALS** in the seventh column (Description). The account and currency must be consistent within each block. The original Turkish header names and totals markers are also supported.

Only this structured export format is supported; the app does not automatically interpret arbitrary spreadsheets. Use numeric Excel cells for monetary values. Dates may be Excel dates, ISO dates, or DD.MM.YYYY strings. The reported Due Date and Balance columns are not used for allocation.

### Optional prefix configuration

Copy `rules.example.json` to `rules.json`, then edit your own document-number prefixes.

```json
{
  "sales_prefixes": ["SALES-"],
  "payment_prefixes": ["PAY-"]
}
```

These are fictional demo conventions. In your own ledger, set the actual prefixes before importing. The configuration file is ignored by Git to avoid publishing company-specific conventions.

## Calculation model

1. Discard movements after the selected report date.
2. Calculate each movement's signed payable change as **credit minus debit**.
3. Allocate all negative movements against positive opening balances first, then against the oldest positive movements; ties retain input order.
4. Calculate invoice due dates by adding the chosen number of calendar days (default 21) to the original invoice date.
5. An invoice due on the selected date is included with zero days overdue. Undated open items are presented separately.
6. Export sums per currency. Age colors: yellow 10-19 days, orange 20-29 days, red 30+ days.

Calculations use integer cents and decimal rounding. This is an aggregate FIFO model: it does not match payments to specific invoices or produce credit balances when deductions exceed obligations. Validate the import convention and reconcile results with the accounting system before using this demonstration for actual payment decisions.

The live search and due-only filter affect both the displayed accounts and export. Excluded accounts remain excluded from exports even when displayed. A fully settled account can appear in the list, but has no due invoices.

## Project structure

```text
app.py                 Tkinter interface and local exclusions
ledger.py              Import rules, parsing, FIFO logic, Excel export
demo.py                Fictional ledger generator
rules.example.json     Example prefix configuration
tests/                 Automated unit and integration tests
requirements.txt       Runtime dependencies
requirements-build.txt Optional packaging dependency
```

## Tests

```bash
python -m unittest discover -s tests -v
```

The tests cover generated ledger import and report totals, source-file preservation, FIFO allocation, partial payments, cutoff dates, term boundaries, legacy headers, malformed reports, currency formatting, persisted exclusions and configurable prefixes.

## Windows executable (optional)

On Windows, run:

```powershell
python -m pip install -r requirements-build.txt
python -m PyInstaller --noconfirm --onefile --windowed --name Accounts-Payable-Tracker app.py
```

The executable is created in `dist/`. Place your optional `rules.json` alongside the executable.

## Privacy and portfolio status

All processing is local. Real ledger files, exported accounting reports, local exclusion records, virtual environments and executables are excluded from Git. The project contains no real company data, logos or financial documents. Verify permission to publish any business-derived source code before making the repository public. Desktop GUI and Windows executable testing remain manual steps.
