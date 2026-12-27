from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import xlrd
from openpyxl import load_workbook
import xlsxwriter
import json
import sys


DEFAULT_TERM_DAYS = 21


LEGACY_HEADERS = (
    "BELGE TARIH", "BELGE NO", "CARI KOD", "CARI AD", "KAYNAK",
    "VADE TARIH", "ACIKLAMA", "PARA", "BORC TUTAR", "ALACAK TUTAR",
    "BAKIYE TUTAR", "B/A",
)


HEADERS = (
    "DOCUMENT DATE", "DOCUMENT NO", "ACCOUNT CODE", "ACCOUNT NAME", "SOURCE",
    "DUE DATE", "DESCRIPTION", "CURRENCY", "DEBIT", "CREDIT", "BALANCE", "D/C",
)

@dataclass(frozen=True)
class ImportRules:
    sales_prefixes: tuple[str, ...] = ("SALES-",)
    payment_prefixes: tuple[str, ...] = ("PAY-",)


def load_rules(path=None):
    """Load optional user-owned configuration. Default prefixes are fictional."""
    if path is None:
        folder = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
        path = folder / "rules.json"
    path = Path(path)
    if not path.exists():
        return ImportRules()
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("rules.json must contain an object.")
    def prefixes(name, default):
        values = data.get(name, list(default))
        if not isinstance(values, list) or any(not isinstance(v, str) or not v.strip() for v in values):
            raise ValueError(f"{name} must be an array of nonempty strings.")
        return tuple(normalize(v) for v in values)
    return ImportRules(prefixes("sales_prefixes", ImportRules().sales_prefixes),
                       prefixes("payment_prefixes", ImportRules().payment_prefixes))


def normalize(value):
    return " ".join(str(value or "").upper().translate(
        str.maketrans("İÇĞÖŞÜ", "ICGOSU")).split())


def cents(value):
    if value in ("", None):
        return 0
    if isinstance(value, str):
        value = value.strip()
        if "," in value and "." in value:
            if value.rfind(",") > value.rfind("."):
                value = value.replace(".", "").replace(",", ".")
            else:
                value = value.replace(",", "")
        elif "," in value:
            value = value.replace(",", ".")
    return int((Decimal(str(value)) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


@dataclass(frozen=True)
class Movement:
    when: date
    number: str
    kind: str
    amount: int  # Positive increases accounts payable.


@dataclass
class Account:
    code: str
    name: str
    currency: str
    movements: list


@dataclass(frozen=True)
class OpenItem:
    movement: Movement
    remaining: int
    term_days: int = DEFAULT_TERM_DAYS

    @property
    def due(self):
        if self.movement.kind == "Invoice":
            return self.movement.when + timedelta(days=self.term_days)


def read_accounts(path, rules=None):
    """Read each repeated Crystal Reports account block."""
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            return parse_rows(book.worksheets[0].values, book.epoch.year == 1904, rules)
        finally:
            book.close()
    if path.suffix.lower() != ".xls":
        raise ValueError("Select an .xls or .xlsx ledger.")
    book = xlrd.open_workbook(str(path))
    sheet = book.sheet_by_index(0)
    return parse_rows((sheet.row_values(i) for i in range(sheet.nrows)), book.datemode, rules)


def parse_rows(rows, datemode=0, rules=None):
    rules = rules or ImportRules()
    accounts = {}
    current = None
    active = False
    for line, values in enumerate(rows, 1):
        row = tuple(values[:12])
        row = row + (None,) * (12 - len(row))
        if tuple(map(normalize, row)) in (HEADERS, LEGACY_HEADERS):
            if active:
                raise ValueError(f"Row {line}: missing TOTALS marker before a new account block.")
            current = None
            active = True
            continue
        if not active or not any(v not in ("", None) for v in row):
            continue
        if normalize(row[6]) in ("TOTALS", "TOPLAMLAR"):
            if current is None:
                raise ValueError(f"Row {line}: total row has no account information.")
            active = False
            continue

        try:
            when, number, code, name, source, _, _, currency, debit, credit, _, _ = row
            code, name, currency = (str(v or "").strip() for v in (code, name, currency))
            currency = currency.upper()
            if not all((code, name, currency, str(number or "").strip())):
                raise ValueError("Account, document or currency information is missing.")
            key = (code, currency)
            if current is not None and current != key:
                raise ValueError("A block contains more than one account or currency.")
            current = key
            if isinstance(when, datetime):
                when = when.date()
            elif isinstance(when, (float, int)):
                if when <= 0:
                    raise ValueError("Invalid document date.")
                when = xlrd.xldate_as_datetime(when, datemode).date()
            elif not isinstance(when, date):
                value = str(when).strip()
                try:
                    when = date.fromisoformat(value)
                except ValueError:
                    when = datetime.strptime(value, "%d.%m.%Y").date()

            number = str(number).strip()
            label = normalize(number)
            if label in ("OPENING", "OPENING BALANCE", "DEVIR"):
                kind = "Opening balance"
            elif normalize(source) in ("FATURA", "INVOICE") and not label.startswith(rules.sales_prefixes + rules.payment_prefixes):
                kind = "Invoice"
            elif label.startswith(rules.payment_prefixes):
                kind = "Payment"
            elif label.startswith(rules.sales_prefixes):
                kind = "Sales invoice"
            else:
                kind = str(source or "Other movement")
            amount = cents(credit) - cents(debit)
            account = accounts.setdefault(key, Account(code, name, currency, []))
            account.movements.append(Movement(when, number, kind, amount))
        except (IndexError, ValueError, TypeError, ArithmeticError) as error:
            raise ValueError(f"Row {line}: could not be read. {error}") from error
    if active:
        raise ValueError("The final account block is missing a TOTALS marker.")
    if not accounts:
        raise ValueError("No recognized account blocks were found.")
    return list(accounts.values())


def open_items(account, as_of, term_days=DEFAULT_TERM_DAYS):
    if not isinstance(term_days, int) or not 0 <= term_days <= 36500:
        raise ValueError("Payment term must be an integer from 0 to 36500 days.")
    movements = [m for m in account.movements if m.when <= as_of]
    obligations = sorted(
        (m for m in movements if m.amount > 0),
        key=lambda m: (m.kind != "Opening balance", m.when),
    )
    deductions = -sum(m.amount for m in movements if m.amount < 0)
    items = []
    for movement in obligations:
        applied = min(deductions, movement.amount)
        deductions -= applied
        if applied < movement.amount:
            items.append(OpenItem(movement, movement.amount - applied, term_days))
    return items


def overdue(item, as_of):
    return item.due is not None and item.due <= as_of


def write_report(path, accounts, as_of, term_days=DEFAULT_TERM_DAYS):
    with xlsxwriter.Workbook(path, {"strings_to_formulas": False, "strings_to_urls": False}) as book:
        sheet = book.add_worksheet("Due invoices")
        section = book.add_format({"bold": True, "bg_color": "#183652", "font_color": "#FFFFFF"})
        heading = book.add_format({"bold": True, "bg_color": "#E4EDF4"})
        money = book.add_format({"num_format": "#,##0.00"})
        total = book.add_format({"bold": True, "num_format": "#,##0.00"})
        day = book.add_format({"num_format": "dd.mm.yyyy"})
        muted = book.add_format({"font_color": "#526574"})
        colors = {10: "#FFF2B2", 20: "#FFD4A8", 30: "#FFC2C2"}
        column_formats = ({}, {"num_format": "dd.mm.yyyy"}, {"num_format": "dd.mm.yyyy"}, {},
                          {"num_format": "#,##0.00"}, {"num_format": "#,##0.00"}, {"num_format": "#,##0.00"})
        bands = {
            threshold: [book.add_format({"bg_color": color, **fmt}) for fmt in column_formats]
            for threshold, color in colors.items()
        }
        normal = [None, day, day, None, money, money, money]
        sheet.set_column("A:A", 29)
        sheet.set_column("B:C", 22)
        sheet.set_column("D:D", 17)
        sheet.set_column("E:G", 22)
        sheet.hide_gridlines(2)
        sheet.freeze_panes(4, 0)
        sheet.merge_range("A1:G1", "ACCOUNTS PAYABLE | DUE REPORT", section)
        sheet.write("A2", "As-of date")
        sheet.write_datetime("B2", as_of, day)
        sheet.merge_range("A3:G3", f"Due date: invoice date + {term_days} days  |  Yellow: 10-19  |  Orange: 20-29  |  Red: 30+", muted)

        row = 5
        report_totals = {}
        for account in accounts:
            items = open_items(account, as_of, term_days)
            due = [item for item in items if overdue(item, as_of)]
            undated = [item for item in items if item.due is None]
            if not due and not undated:
                continue
            currency = account.currency
            sheet.merge_range(row, 0, row, 6, f"{account.code}   |   {account.name}   |   {currency}", section)
            row += 1
            sheet.write_row(row, 0, ["Invoice number", "Invoice date", "Calculated due date", "Days overdue",
                                      "Invoice amount", "Applied amount", "Remaining amount"], heading)
            row += 1
            for item in due:
                movement = item.movement
                late_days = (as_of - item.due).days
                threshold = max((n for n in bands if late_days >= n), default=0)
                cells = [movement.number, movement.when, item.due, late_days, movement.amount / 100,
                         (movement.amount - item.remaining) / 100, item.remaining / 100]
                for column, (value, fmt) in enumerate(zip(cells, bands.get(threshold, normal))):
                    sheet.write(row, column, value, fmt)
                row += 1
            due_amount = sum(item.remaining for item in due)
            report_totals[currency] = report_totals.get(currency, 0) + due_amount
            sheet.merge_range(row, 0, row, 5, f"Total due ({len(due)} invoices)", heading)
            sheet.write_number(row, 6, due_amount / 100, total)
            row += 1
            if undated:
                sheet.merge_range(row, 0, row, 6, "Opening balances and other undated open items", heading)
                row += 1
                for item in undated:
                    movement = item.movement
                    sheet.write(row, 0, movement.number)
                    sheet.write_datetime(row, 1, movement.when, day)
                    sheet.merge_range(row, 2, row, 3, movement.kind, muted)
                    sheet.write_number(row, 4, movement.amount / 100, money)
                    sheet.write_number(row, 5, (movement.amount - item.remaining) / 100, money)
                    sheet.write_number(row, 6, item.remaining / 100, money)
                    row += 1
            sheet.merge_range(row, 0, row, 5, "Net open balance (including not-yet-due invoices)", heading)
            sheet.write_number(row, 6, sum(item.remaining for item in items) / 100, total)
            row += 2
        if not report_totals:
            sheet.merge_range(row, 0, row, 6, "No due invoices or undated open items in the selected accounts.", muted)
        for currency, amount in sorted(report_totals.items()):
            sheet.merge_range(row, 0, row, 5, f"Grand total - due invoices ({currency})", section)
            sheet.write_number(row, 6, amount / 100, total)
            row += 1
