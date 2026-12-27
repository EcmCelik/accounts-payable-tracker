from calendar import Calendar
from datetime import date, datetime
import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from ledger import DEFAULT_TERM_DAYS, open_items, overdue, read_accounts, write_report, load_rules


def search_key(value):
    return value.lower().translate(str.maketrans("ıiçğöşü", "iicgosu")).replace("\u0307", "")


SORT_OPTIONS = ("Account name", "Account code", "Oldest due date", "Open balance",
                "Amount due", "Due invoice count")
SETTINGS_PATH = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "AccountsPayableTracker" / "excluded_accounts.json"


def read_exclusions(path):
    try:
        codes = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return set()
    if not isinstance(codes, list) or any(not isinstance(code, str) or not code for code in codes):
        raise ValueError("Saved account codes are invalid.")
    return set(codes)


def write_exclusions(path, codes):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None
    try:
        with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as stream:
            temporary_path = Path(stream.name)
            json.dump(sorted(codes), stream, ensure_ascii=False, indent=2)
        temporary_path.replace(path)
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


class App(ttk.Frame):
    def __init__(self, root):
        super().__init__(root, padding=22)
        self.pack(fill="both", expand=True)
        self.accounts = []
        try:
            self.rules = load_rules()
        except (OSError, ValueError) as error:
            messagebox.showerror("Invalid configuration", f"Check rules.json before using the application.\n{error}", parent=root)
            root.destroy()
            raise SystemExit(1)
        try:
            self.excluded = read_exclusions(SETTINGS_PATH)
        except (OSError, ValueError) as error:
            self.excluded = set()
            messagebox.showwarning("Excluded accounts", f"Saved exclusions could not be loaded.\n{error}", parent=root)
        self.source = tk.StringVar(value="No file selected")
        self.search = tk.StringVar()
        self.report_date = tk.StringVar(value=date.today().strftime("%d.%m.%Y"))
        self.status = tk.StringVar(value="Select an Excel ledger to get started.")
        self.show_excluded = tk.BooleanVar()
        self.only_due = tk.BooleanVar()
        self.term_days = tk.StringVar(value=str(DEFAULT_TERM_DAYS))
        self.sort_order = tk.StringVar(value=SORT_OPTIONS[0])

        ttk.Label(self, text="Accounts Payable & Due Date Tracker", style="Title.TLabel").pack(anchor="w")
        toolbar = ttk.Frame(self)
        toolbar.pack(fill="x", pady=(14, 10))
        ttk.Button(toolbar, text="Import Excel", command=self.load, style="Accent.TButton").pack(side="left")
        ttk.Label(toolbar, textvariable=self.source, width=30).pack(side="left", padx=10)
        self.date_field = ttk.Button(toolbar, textvariable=self.report_date, width=13,
                                     command=self.pick_date)
        self.date_field.pack(side="right", padx=8)
        self.date_field.bind("<Return>", lambda event: self.pick_date())
        ttk.Label(toolbar, text="As-of date").pack(side="right")

        filters = ttk.Frame(self)
        filters.pack(fill="x", pady=(0, 8))
        ttk.Label(filters, text="Search accounts").pack(side="left")
        ttk.Entry(filters, textvariable=self.search, width=33).pack(side="left", padx=8)
        ttk.Checkbutton(filters, text="Due only", variable=self.only_due,
                        command=self.refresh).pack(side="left", padx=8)
        ttk.Checkbutton(filters, text="Show excluded", variable=self.show_excluded,
                        command=self.refresh).pack(side="right")

        sorting = ttk.Frame(self)
        sorting.pack(fill="x", pady=(0, 8))
        ttk.Label(sorting, text="Sort by").pack(side="left")
        sort_menu = ttk.Combobox(sorting, textvariable=self.sort_order, values=SORT_OPTIONS,
                                 state="readonly", width=23)
        sort_menu.pack(side="left", padx=8)
        sort_menu.bind("<<ComboboxSelected>>", self.refresh)

        ttk.Label(sorting, text="Payment term (days)").pack(side="left", padx=(14, 4))
        term_field = ttk.Entry(sorting, textvariable=self.term_days, width=6)
        term_field.pack(side="left")
        term_field.bind("<Return>", self.refresh)
        term_field.bind("<FocusOut>", lambda event: self.refresh(silent=True))

        table = ttk.Frame(self)
        table.pack(fill="both", expand=True)
        columns = ("code", "name", "count", "due", "balance", "currency")
        self.tree = ttk.Treeview(table, columns=columns, show="headings", selectmode="extended")
        for field, title, width in zip(columns, ("Account code", "Account name", "Due invoices", "Amount due", "Open balance", "Currency"),
                                       (110, 260, 105, 135, 135, 78)):
            anchor = "e" if field in ("count", "due", "balance") else "w"
            self.tree.heading(field, text=title, anchor=anchor)
            self.tree.column(field, width=width, minwidth=width // 2, stretch=field == "name", anchor=anchor)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(table, command=self.tree.yview)
        scrollbar.pack(side="right", fill="y")
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.tag_configure("excluded", foreground="#767676")
        self.search.trace_add("write", lambda *_: self.refresh(silent=True))

        actions = ttk.Frame(self)
        actions.pack(fill="x", pady=(12, 6))
        ttk.Button(actions, text="Exclude selected", command=self.exclude).pack(side="left")
        ttk.Button(actions, text="Restore selected", command=self.restore).pack(side="left", padx=8)
        ttk.Button(actions, text="Export Excel", command=self.export, style="Accent.TButton").pack(side="right")
        ttk.Label(self, textvariable=self.status, wraplength=800).pack(anchor="w")
        ttk.Label(self, text="Due invoices include those due on the selected date. Opening balances and other items are shown separately in the export.").pack(anchor="w", pady=(4, 0))

    def current_date(self, silent=False):
        try:
            return datetime.strptime(self.report_date.get().strip(), "%d.%m.%Y").date()
        except ValueError:
            if not silent:
                messagebox.showerror("As-of date", "Use the format DD.MM.YYYY.")
            return None

    def pick_date(self):
        selected = self.current_date(silent=True) or date.today()
        year, month = selected.year, selected.month
        months = ("January", "February", "March", "April", "May", "June",
                  "July", "August", "September", "October", "November", "December")
        popup = tk.Toplevel(self)
        popup.title("Choose report date")
        popup.transient(self.winfo_toplevel())
        popup.resizable(False, False)
        popup.bind("<Escape>", lambda event: popup.destroy())
        frame = ttk.Frame(popup, padding=12)
        frame.pack()
        month_label = ttk.Label(frame, anchor="center")
        month_label.grid(row=0, column=1, columnspan=5, sticky="ew")
        days_frame = ttk.Frame(frame)
        days_frame.grid(row=2, column=0, columnspan=7)

        def choose(day):
            self.report_date.set(day.strftime("%d.%m.%Y"))
            popup.destroy()
            self.refresh()

        def render():
            month_label.config(text=f"{months[month - 1]} {year}")
            for widget in days_frame.winfo_children():
                widget.destroy()
            for column, label in enumerate(("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")):
                ttk.Label(days_frame, text=label, anchor="center").grid(row=0, column=column, sticky="ew")
            for row, week in enumerate(Calendar().monthdayscalendar(year, month), start=1):
                for column, day in enumerate(week):
                    if day:
                        day_date = date(year, month, day)
                        button = ttk.Button(days_frame, text=str(day), width=4,
                                            command=lambda value=day_date: choose(value))
                        button.grid(row=row, column=column, padx=1, pady=1)
                    else:
                        ttk.Label(days_frame, width=4).grid(row=row, column=column)

        def move(offset):
            nonlocal year, month
            next_year, month_index = divmod(year * 12 + month - 1 + offset, 12)
            if 1 <= next_year <= 9999:
                year, month = next_year, month_index + 1
                render()

        ttk.Button(frame, text="‹", width=4, command=lambda: move(-1)).grid(row=0, column=0)
        ttk.Button(frame, text="›", width=4, command=lambda: move(1)).grid(row=0, column=6)
        ttk.Button(frame, text="Today", command=lambda: choose(date.today())).grid(
            row=3, column=0, columnspan=7, pady=(6, 0))
        render()
        popup.update_idletasks()
        x = (self.date_field.winfo_rootx() + self.date_field.winfo_width()
             - popup.winfo_reqwidth())
        y = self.date_field.winfo_rooty() + self.date_field.winfo_height()
        popup.geometry(f"{x:+d}{y:+d}")
        popup.grab_set()
        popup.focus_set()

    def load(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xls *.xlsx")])
        if not path:
            return
        try:
            self.accounts = sorted(read_accounts(path, rules=self.rules), key=lambda account: search_key(account.name))
        except Exception as error:
            messagebox.showerror("Unable to read ledger", str(error))
            return
        self.source_path = Path(path).resolve()
        self.source.set(Path(path).name)
        self.refresh()

    def refresh(self, event=None, silent=False):
        as_of = self.current_date(silent)
        if as_of is None:
            return
        try:
            term_days = int(self.term_days.get())
            if not 0 <= term_days <= 36500:
                raise ValueError
        except ValueError:
            if not silent:
                messagebox.showerror("Payment term", "Enter a whole number between 0 and 36500.")
            return
        selection = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        query = search_key(self.search.get().strip())
        sort_order = self.sort_order.get()
        totals = {}
        rows = []
        excluded_count = 0
        for index, account in enumerate(self.accounts):
            excluded = account.code in self.excluded
            excluded_count += excluded
            try:
                open_balance = open_items(account, as_of, term_days)
                items = [item for item in open_balance if overdue(item, as_of)]
            except (ValueError, OverflowError) as error:
                self.status.set(f"Cannot calculate account {account.code}: {error}")
                if not silent:
                    messagebox.showerror("Unable to calculate", str(error))
                return None
            due = sum(item.remaining for item in items)
            if excluded and not self.show_excluded.get():
                continue
            if self.only_due.get() and not items:
                continue
            if query not in search_key(f"{account.code} {account.name}"):
                continue
            if not excluded:
                totals[account.currency] = totals.get(account.currency, 0) + due
            oldest_due = min((item.due for item in items), default=date.max)
            balance = sum(item.remaining for item in open_balance)
            sort_keys = {
                "Account name": (),
                "Account code": (account.code,),
                "Oldest due date": (oldest_due,),
                "Open balance": (account.currency, -balance),
                "Amount due": (account.currency, -due),
                "Due invoice count": (-len(items),),
            }
            key = (*sort_keys[sort_order], search_key(account.name), account.code, account.currency)
            values = (account.code, account.name, len(items), format_amount(due), format_amount(balance), account.currency)
            rows.append((key, index, values, excluded))
        export_accounts = []
        for _, index, values, excluded in sorted(rows):
            self.tree.insert("", "end", iid=str(index), values=values, tags=("excluded",) if excluded else ())
            if str(index) in selection:
                self.tree.selection_add(str(index))
            if not excluded:
                export_accounts.append(self.accounts[index])
        summary = "  ·  ".join(f"{format_amount(amount)} {currency}" for currency, amount in sorted(totals.items()))
        if self.accounts:
            self.status.set(f"{len(export_accounts)} accounts included  ·  "
                            f"{excluded_count} excluded  ·  Total due {summary or '0.00'}")
        return as_of, term_days, export_accounts

    def exclude(self):
        codes = {self.accounts[int(row)].code for row in self.tree.selection()}
        self.save_exclusions(self.excluded | codes)

    def restore(self):
        codes = {self.accounts[int(row)].code for row in self.tree.selection()}
        self.save_exclusions(self.excluded - codes)

    def save_exclusions(self, codes):
        if codes == self.excluded:
            return
        try:
            write_exclusions(SETTINGS_PATH, codes)
        except OSError as error:
            messagebox.showerror("Excluded accounts", f"Exclusions could not be saved.\n{error}", parent=self)
            return
        self.excluded = codes
        self.refresh(silent=True)

    def export(self):
        report = self.refresh()
        if report is None:
            return
        as_of, term_days, accounts = report
        if not accounts:
            messagebox.showinfo("Excel export", "No accounts match the current filters.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel workbook", "*.xlsx")],
            initialfile=f"Payables_Report_{as_of:%Y-%m-%d}.xlsx",
        )
        if not path:
            return
        try:
            if Path(path).resolve() == getattr(self, "source_path", None):
                raise ValueError("Choose a different file; the source ledger must not be overwritten.")
            write_report(path, accounts, as_of, term_days)
        except Exception as error:
            messagebox.showerror("Unable to save Excel", str(error))
        else:
            messagebox.showinfo("Excel export", f"Report saved.\n{path}")


def format_amount(cents):
    return f"{cents / 100:,.2f}"


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Accounts Payable & Due Date Tracker")
    root.geometry("1040x680")
    root.minsize(900, 500)
    style = ttk.Style()
    style.theme_use("clam")
    style.configure("Title.TLabel", font=("Segoe UI", 22, "bold"), foreground="#172b4d")
    style.configure("Treeview", rowheight=28, font=("Segoe UI", 10))
    style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#e6edf5")
    style.configure("Accent.TButton", background="#087e8b", foreground="white", font=("Segoe UI", 10, "bold"), padding=6)
    style.map("Accent.TButton", background=[("active", "#096775")])
    App(root)
    root.mainloop()
