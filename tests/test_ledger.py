from datetime import date, timedelta
from pathlib import Path
from tempfile import TemporaryDirectory
import json
import unittest
from openpyxl import load_workbook
from ledger import (Account, Movement, HEADERS, LEGACY_HEADERS, ImportRules, cents,
                    load_rules, open_items, overdue, parse_rows, read_accounts, write_report)
from demo import create_demo
from app import read_exclusions, write_exclusions

AS_OF = date(2026, 6, 30)


class LedgerTests(unittest.TestCase):
    def test_demo_totals_and_export(self):
        with TemporaryDirectory() as tmp:
            p = Path(tmp)
            source = create_demo(p / "source.xlsx", AS_OF)
            before = source.read_bytes()
            accounts = read_accounts(source)
            self.assertEqual(len(accounts), 5)
            totals = {}
            for account in accounts:
                total = sum(i.remaining for i in open_items(account, AS_OF) if overdue(i, AS_OF))
                totals[account.currency] = totals.get(account.currency, 0) + total
            self.assertEqual(totals, {"USD": 100000, "EUR": 80000})
            write_report(p / "report.xlsx", accounts, AS_OF)
            self.assertEqual(source.read_bytes(), before)
            workbook = load_workbook(p / "report.xlsx", read_only=True, data_only=True)
            try:
                rows = list(workbook.active.values)
                found = {row[0]: row[6] for row in rows if isinstance(row[0], str) and row[0].startswith("Grand total")}
                self.assertEqual(found, {"Grand total - due invoices (EUR)": 800, "Grand total - due invoices (USD)": 1000})
            finally:
                workbook.close()

    def test_fifo_opening_and_partial_payment(self):
        a = Account("A", "Sample", "USD", [
            Movement(AS_OF-timedelta(days=90), "OPENING", "Opening balance", 10000),
            Movement(AS_OF-timedelta(days=60), "I1", "Invoice", 50000),
            Movement(AS_OF-timedelta(days=30), "I2", "Invoice", 30000),
            Movement(AS_OF-timedelta(days=1), "P1", "Payment", -45000),
        ])
        items = open_items(a, AS_OF)
        self.assertEqual([(i.movement.number, i.remaining) for i in items], [("I1", 15000), ("I2", 30000)])

    def test_due_on_date_and_future_payment(self):
        a = Account("A", "Sample", "USD", [
            Movement(AS_OF-timedelta(days=21), "I1", "Invoice", 30000),
            Movement(AS_OF+timedelta(days=1), "P1", "Payment", -30000),
        ])
        self.assertTrue(overdue(open_items(a, AS_OF, 21)[0], AS_OF))
        self.assertFalse(overdue(open_items(a, AS_OF, 22)[0], AS_OF))
        self.assertEqual(open_items(a, AS_OF+timedelta(days=1)), [])

    def test_legacy_headers_and_custom_prefixes(self):
        rows = [LEGACY_HEADERS,
                ["01.06.2026","CUSTOM-1","X","Sample","FATURA","","","TRY",0,10,10,""],
                ["01.06.2026","INV-1","X","Sample","FATURA","","","TRY",0,50,60,""],
                ["","","","","","","TOPLAMLAR"]]
        accounts = parse_rows(rows, rules=ImportRules(("CUSTOM-",), ("PAY-",)))
        self.assertEqual([m.kind for m in accounts[0].movements], ["Sales invoice", "Invoice"])

    def test_missing_total_is_rejected(self):
        rows = [HEADERS, [AS_OF, "INV-1","X","Sample","Invoice","","","USD",0,10,10,""]]
        with self.assertRaises(ValueError):
            parse_rows(rows)

    def test_currency_formats_and_rounding(self):
        self.assertEqual(cents("1.234,56"), 123456)
        self.assertEqual(cents("1,234.56"), 123456)
        self.assertEqual(cents(0.015), 2)

    def test_exclusions_roundtrip_and_validation(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "exclude.json"
            self.assertEqual(read_exclusions(path), set())
            write_exclusions(path, {"SUP-001", "SUP-002"})
            self.assertEqual(read_exclusions(path), {"SUP-001", "SUP-002"})

    def test_configuration(self):
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "rules.json"
            path.write_text(json.dumps({"sales_prefixes": [" custom- "], "payment_prefixes": ["pay-"]}))
            self.assertEqual(load_rules(path), ImportRules(("CUSTOM-",), ("PAY-",)))
            path.write_text('{"sales_prefixes": [""]}')
            with self.assertRaises(ValueError):
                load_rules(path)


if __name__ == "__main__":
    unittest.main()
