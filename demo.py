"""Generate a fictional ledger for testing. Never reads real accounting data."""
from datetime import date, timedelta
from pathlib import Path
import argparse
import xlsxwriter
from ledger import HEADERS


def create_demo(path: Path, as_of: date):
    # Tuple: document age in days, number, source, debit, credit.
    accounts = [
        ("SUP-001", "Example Supply Co.", "USD", [
            (75, "OPENING", "Opening balance", 0, 100),
            (50, "INV-1001", "Invoice", 0, 800),
            (35, "INV-1002", "Invoice", 0, 450),
            (10, "PAY-1001", "Payment", 600, 0),
            (3, "INV-1003", "Invoice", 0, 200),
        ]),
        ("SUP-002", "Sample Industrial Ltd.", "USD", [
            (21, "INV-2001", "Invoice", 0, 300),
            (8, "INV-2002", "Invoice", 0, 150),
            (2, "SALES-2001", "Invoice", 50, 0),
        ]),
        ("SUP-003", "Fictional Service Group", "EUR", [
            (60, "INV-3001", "Invoice", 0, 900),
            (2, "PAY-3001", "Payment", 100, 0),
        ]),
        ("SUP-004", "Demo Office Products", "USD", [
            (5, "INV-4001", "Invoice", 0, 100),
            (1, "PAY-4001", "Payment", 100, 0),
        ]),
        ("SUP-005", "Example Packaging", "USD", [
            (5, "INV-5001", "Invoice", 0, 250),
        ]),
    ]
    path.parent.mkdir(parents=True, exist_ok=True)
    with xlsxwriter.Workbook(path) as book:
        sheet = book.add_worksheet("Demo ledger")
        head = book.add_format({"bold": True, "bg_color": "#183652", "font_color": "#FFFFFF"})
        day_fmt = book.add_format({"num_format": "dd.mm.yyyy"})
        money_fmt = book.add_format({"num_format": "#,##0.00"})
        sheet.set_column("A:B", 20)
        sheet.set_column("C:C", 17)
        sheet.set_column("D:D", 29)
        sheet.set_column("E:I", 17)
        sheet.set_column("J:L", 17)
        row = 0
        for code, name, currency, transactions in accounts:
            sheet.write_row(row, 0, HEADERS, head)
            row += 1
            balance = 0
            for age, number, source, debit, credit in transactions:
                balance += credit - debit
                sheet.write_datetime(row, 0, as_of - timedelta(days=age), day_fmt)
                sheet.write_row(row, 1, [number, code, name, source, "", "", currency])
                sheet.write_row(row, 8, [debit, credit, balance], money_fmt)
                row += 1
            sheet.write(row, 6, "TOTALS", head)
            sheet.write_number(row, 10, balance, money_fmt)
            row += 2
    return path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--as-of", type=date.fromisoformat, default=date.today())
    parser.add_argument("--output", type=Path, default=Path("demo-ledger.xlsx"))
    args = parser.parse_args()
    if args.output.exists():
        parser.error("Output already exists; choose a different path.")
    print(f"Fictional ledger created: {create_demo(args.output, args.as_of)}")
    print(f"As-of date: {args.as_of:%d.%m.%Y}; term: 21 days; expected due: 1,000 USD + 800 EUR.")
