"""Half Margin Memo Generator window."""
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

from . import access_import, backup, branding, db, hmv, hmv_reports, security
from .utils import fmt_date, parse_date, today_display
from .widgets import build_header, set_icon, nav_bar, open_path

REG_COLUMNS = (
    ("fy_serial", "Ser", 45, "e"), ("memo_date", "MemoDate", 85, "w"),
    ("financial_year", "FY", 68, "center"),
    ("txn_date", "TransDate", 85, "w"), ("txn_id", "TransID", 95, "w"),
    ("account_no", "Account No.", 105, "w"), ("name", "Name", 160, "w"),
    ("bo_name", "BO", 130, "w"), ("amount", "Amount", 75, "e"),
    ("remarks", "RL No.", 105, "w"),
    ("reminder_date", "Reminder", 85, "w"),
    ("receipt_date", "Reply received", 95, "w"), ("result", "Result", 100, "w"),
)
TEXT_COLUMNS = (
    ("line_no", "Line", 45, "e"), ("txn_date", "TransDate", 85, "w"), ("txn_id", "TransID", 95, "w"),
    ("account_no", "Account No.", 105, "w"), ("particulars", "Particulars", 230, "w"),
    ("amount", "Amount", 80, "e"), ("dr_cr", "D/C", 40, "w"), ("bo_code", "BO code", 110, "w"),
    ("state", "State", 85, "w"), ("note", "Note", 190, "w"),
)
FILTERS = {"All entries": "all", "Memo not sent (no RL No.)": "pending",
           "Sent, reply awaited": "awaiting", "Reply received": "replied"}
STATE_TEXT = {"NEW": "New", "NO_INDEX": "Not in account list", "REGISTER": "In register",
              "DUPLICATE": "Duplicate", "SKIPPED": "Skipped", "CLEARED": "Cleared"}


def _ask_date(parent, title, prompt, default=None):
    """Ask for a date (dd-mm-yyyy). Returns ISO text, or None when cancelled / not a date."""
    text = simpledialog.askstring(title, prompt, initialvalue=default or today_display(),
                                  parent=parent)
    if text is None:
        return None
    iso = parse_date(text)
    if not iso:
        messagebox.showwarning(title, "That is not a date. Write it as dd-mm-yyyy.", parent=parent)
    return iso


class HmvWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Half Margin Memo Generator - " + branding.TOOL_TITLE)
        self.geometry("1180x740")
        self.minsize(980, 620)
        self.con = db.connect()
        self.next_module = None
        self.reg_rows, self.text_rows = {}, {}
        set_icon(self)
        self._build_menu()
        build_header(self, "Half Margin Memo Generator", "Margin verification memos for BO withdrawals",
                     version_label=branding.HMV_VERSION_LABEL)
        self._build_footer()
        self._build_steps()
        self._build_tabs()
        self.protocol("WM_DELETE_WINDOW", self._quit)
        self.refresh()

    # ---- layout ---------------------------------------------------------------
    def _build_menu(self):
        bar = tk.Menu(self)
        f = tk.Menu(bar, tearoff=0)
        f.add_command(label="Back to Main Menu", command=lambda: self._leave("main"))
        f.add_separator()
        f.add_command(label="Backup now (Desktop/KAVASU folder)", command=self.do_backup)
        f.add_command(label="Restore from backup...", command=self.do_restore)
        f.add_command(label="Restore deleted data (latest safety backup)...",
                      command=self.do_restore_deleted)
        f.add_separator()
        f.add_command(label="Exit", command=self._quit)
        bar.add_cascade(label="File", menu=f)

        s = tk.Menu(bar, tearoff=0)
        s.add_command(label="Your Office, Sub Division and BO List...", command=self.open_setup)
        bar.add_cascade(label="Setup", menu=s)

        i = tk.Menu(bar, tearoff=0)
        i.add_command(label="Transactions - text file...", command=self.import_text_file)
        i.add_command(label="Transactions - paste text...", command=self.import_text_paste)
        i.add_separator()
        i.add_command(label="Delete the imported text...", command=self.clear_text)
        bar.add_cascade(label="Transactions / Legacy Data", menu=i)

        r = tk.Menu(bar, tearoff=0)
        r.add_command(label="Process imported transaction text", command=self.generate)
        r.add_command(label="Generate Register from serial number...",
                      command=self.report_register_from_serial)
        r.add_command(label="HMV-Paste (table only) from serial number...",
                      command=self.report_hmv_paste)
        r.add_command(label="Generate Single Memo by serial number...",
                      command=self.report_single_memo)
        r.add_command(label="Reminder letter to Sub Divisional Head...",
                      command=self.report_reminder_letter)
        r.add_separator()
        r.add_command(label="Enter RL number (memos not yet sent)...", command=self.enter_rl)
        r.add_command(label="Issue reminders up to Ser. No...", command=self.reminders)
        r.add_command(label="Replies received up to transaction date...", command=self.returned)
        r.add_command(label="Record reply for the selected memo...", command=self.record_reply)
        r.add_separator()
        r.add_command(label="Clear the register and ledger...", command=self.clear_register)
        bar.add_cascade(label="Register", menu=r)

        tool = tk.Menu(bar, tearoff=0)
        tool.add_command(label="Memo Print (current FY, unprinted, RL No. blank)",
                         command=self.report_memos)
        bar.add_cascade(label="Tool", menu=tool)

        p = tk.Menu(bar, tearoff=0)
        p.add_command(label="Register from serial number...", command=self.report_register_from_serial)
        p.add_command(label="HMV-Paste (table only) from serial number...",
                      command=self.report_hmv_paste)
        p.add_command(label="Single memo by serial number...", command=self.report_single_memo)
        p.add_command(label="Memos awaiting reply", command=self.report_awaiting)
        p.add_command(label="Reminder letter to Sub Divisional Head...",
                      command=self.report_reminder_letter)
        p.add_separator()
        p.add_command(label="Open reports folder (KAVASU Reports)",
                      command=lambda: self._open(self._reports_dir()))
        bar.add_cascade(label="Reports", menu=p)

        v = tk.Menu(bar, tearoff=0)
        v.add_command(label="Account Index (order by BO, Account Number)...", command=self.show_index)
        bar.add_cascade(label="View", menu=v)

        h = tk.Menu(bar, tearoff=0)
        h.add_command(label="How To Do", command=self.show_help)
        bar.add_cascade(label="Help", menu=h)
        self.config(menu=bar)

    def _build_footer(self):
        self.status = tk.StringVar()
        ttk.Label(self, textvariable=self.status, relief="sunken",
                  anchor="w").pack(side="bottom", fill="x")
        tk.Label(self, text=branding.footer_line(), fg="#555", anchor="w",
                 font=("Segoe UI", 9)).pack(side="bottom", fill="x", padx=8)
        nav_bar(self, lambda: self._leave("main"), self._confirm_exit)

    def _confirm_exit(self):
        if messagebox.askyesno("Exit Application", "Do you want to close the application?",
                               parent=self):
            self.next_module = None
            self._quit()

    def _build_steps(self):
        fr = ttk.Frame(self)
        fr.pack(fill="x", padx=8, pady=(8, 2))
        for text, cmd in (
            ("2  Import transactions (text)", self.import_text_file),
            ("3  Generate Register", self.report_register_from_serial),
            ("HMV-Paste", self.report_hmv_paste),
            ("4  Generate Single Memo", self.report_single_memo),
            ("5  Enter RL No.", self.enter_rl),
            ("6  Reminder Letter", self.report_reminder_letter),
            ("View Index", self.show_index),
        ):
            ttk.Button(fr, text=text, command=cmd).pack(side="left", padx=3)
        ttk.Button(fr, text="Restore Deleted Data", command=self.do_restore_deleted).pack(
            side="right", padx=3)
        ttk.Button(fr, text="Restore from Backup", command=self.do_restore).pack(
            side="right", padx=3)
        self.counts = tk.StringVar()
        ttk.Label(self, textvariable=self.counts, foreground="#1F3A5F").pack(
            fill="x", padx=10, pady=(2, 0))

    def _tree(self, parent, columns):
        fr = ttk.Frame(parent)
        tree = ttk.Treeview(fr, columns=[c[0] for c in columns], show="headings",
                            selectmode="extended")
        for key, label, width, anchor in columns:
            tree.heading(key, text=label)
            tree.column(key, width=width, anchor=anchor)
        ys = ttk.Scrollbar(fr, orient="vertical", command=tree.yview)
        xs = ttk.Scrollbar(fr, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        fr.rowconfigure(0, weight=1)
        fr.columnconfigure(0, weight=1)
        return fr, tree

    def _build_tabs(self):
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=6)

        reg = ttk.Frame(nb)
        nb.add(reg, text="Register")
        bar = ttk.Frame(reg)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text="Show").pack(side="left", padx=(4, 2))
        self.v_filter = tk.StringVar(value="All entries")
        cb = ttk.Combobox(bar, textvariable=self.v_filter, values=list(FILTERS), state="readonly",
                          width=28)
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda _e: self.refresh())
        ttk.Label(bar, text="Search").pack(side="left", padx=(12, 2))
        self.v_search = tk.StringVar()
        ent = ttk.Entry(bar, textvariable=self.v_search, width=24)
        ent.pack(side="left")
        ent.bind("<Return>", lambda _e: self.refresh())
        ttk.Button(bar, text="Apply", command=self.refresh).pack(side="left", padx=4)
        fr, self.reg_tree = self._tree(reg, REG_COLUMNS)
        fr.pack(fill="both", expand=True)
        self.reg_tree.bind("<Double-1>", self.show_memo)

        txt = ttk.Frame(nb)
        nb.add(txt, text="Imported text")
        ttk.Label(txt, text="Every line of the imported transaction text is kept here "
                            "(table hmv_import_text).", foreground="#555").pack(
            fill="x", padx=4, pady=4)
        fr2, self.text_tree = self._tree(txt, TEXT_COLUMNS)
        fr2.pack(fill="both", expand=True)

    # ---- data -----------------------------------------------------------------
    def refresh(self):
        self.reg_rows.clear()
        self.reg_tree.delete(*self.reg_tree.get_children())
        current_fy = hmv.financial_year_for()
        for r in hmv.register_rows(self.con, FILTERS.get(self.v_filter.get(), "all"),
                                   self.v_search.get().strip() or None,
                                   financial_year=current_fy):
            vals = [hmv.fmt_amount(r[k]) if k == "amount"
                    else ("Yes" if k == "printed" and r[k] else "No" if k == "printed" else
                          fmt_date(r[k]) if k in ("txn_date", "memo_date", "reminder_date", "receipt_date")
                          else (r[k] if r[k] is not None else ""))
                    for k, *_ in REG_COLUMNS]
            self.reg_rows[self.reg_tree.insert("", "end", values=vals)] = r
        self.text_tree.delete(*self.text_tree.get_children())
        for r in self.con.execute("SELECT * FROM hmv_import_text ORDER BY id DESC LIMIT 5000"):
            vals = [STATE_TEXT.get(r[k], r[k]) if k == "state"
                    else fmt_date(r[k]) if k == "txn_date"
                    else hmv.fmt_amount(r[k]) if k == "amount"
                    else (r[k] if r[k] is not None else "")
                    for k, *_ in TEXT_COLUMNS]
            self.text_tree.insert("", "end", values=vals)
        c = hmv.text_counts(self.con)
        total = self.con.execute("SELECT COUNT(*) FROM hmv_register").fetchone()[0]
        pending = len(hmv.register_rows(self.con, "pending", financial_year=current_fy))
        self.counts.set(
            f"Account list: {hmv.index_count(self.con)} accounts   |   Imported text waiting: "
            f"{c['NEW']} new, {c['NO_INDEX']} not in account list   |   Register: {total} entries, "
            f"{pending} memos not yet sent")
        self.status.set(f" Showing {len(self.reg_rows)} register entries | FY {hmv.financial_year_for()}")

    def _selected_sers(self):
        return [self.reg_rows[i]["ser"] for i in self.reg_tree.selection() if i in self.reg_rows]

    def _reports_dir(self):
        from . import paths
        return paths.reports_dir()

    def _open(self, path):
        try:
            open_path(path)
        except Exception:
            messagebox.showinfo("Folder", f"The folder is:\n{path}")

    def _show_report(self, path, what):
        self.status.set(f" {what} saved: {path}")
        try:
            open_path(path)
        except Exception:
            messagebox.showinfo(what, f"The report was saved here:\n{path}")

    def _need_setup(self):
        st = hmv.get_settings(self.con)
        missing = [n for n, k in (("Your office name", "so_name"),
                                  ("Sub Division the memos go to", "subdivision")) if not st[k]]
        if missing:
            messagebox.showwarning("Setup needed", "Please fill in Setup first:\n- "
                                   + "\n- ".join(missing))
            self.open_setup()
            return True
        return False

    # ---- import ---------------------------------------------------------------
    def _refresh_access_import_lock(self):
        """After a successful one-time import, lock the menu item until passcode unlock."""
        try:
            state = "disabled" if access_import.import_completed(self.con) else "normal"
            self._access_import_menu.entryconfigure(self._access_import_menu_index, state=state)
        except Exception:
            pass

    def unlock_previous_access(self):
        value = simpledialog.askstring(
            "Unlock previous-data import", "Enter the import unlock passcode:",
            show="*", parent=self
        )
        if value is None:
            return
        if not access_import.verify_unlock_passcode(value):
            messagebox.showerror("Access denied", "Incorrect passcode.", parent=self)
            return
        access_import.reset_import_lock(self.con)
        self._refresh_access_import_lock()
        messagebox.showinfo(
            "Import unlocked",
            "The previous HMV Access import option is enabled. It will lock again "
            "after the next successful import.", parent=self
        )

    def import_previous_access(self):
        if access_import.import_completed(self.con):
            messagebox.showwarning(
                "Import locked",
                "The one-time previous-data import is locked. Use Import > Unlock "
                "previous-data import and enter the passcode to reopen it.", parent=self
            )
            self._refresh_access_import_lock()
            return
        path = filedialog.askopenfilename(
            title="Select previous HMV Access database",
            filetypes=[("Microsoft Access database", ("*.mdb", "*.accdb", "*.accde")),
                       ("All files", "*.*")], parent=self
        )
        if not path:
            return
        try:
            tables = access_import.list_access_tables(path)
            if not tables:
                raise ValueError("No readable user tables were found in this Access file.")
        except Exception as exc:
            messagebox.showerror("Access database could not be read", str(exc), parent=self)
            return

        def looks_like_hmv(columns):
            normalized = {"".join(ch.lower() for ch in str(c) if ch.isalnum())
                          for c in columns}
            groups = (
                ("date", "txndate", "transactiondate"),
                ("transid", "transactionid", "transid"),
                ("accountno", "accountnumber", "acno"),
                ("amount", "withdrawalamount"),
            )
            return all(any(alias in normalized for alias in group) for group in groups)

        candidates = [(name, cols) for name, cols in tables if looks_like_hmv(cols)]
        if not candidates:
            messagebox.showerror(
                "HMV table not found",
                "No table in this Access file has the required HMV fields "
                "(Date, TransID, AccountNo and Amount). Please check that you selected "
                "the old K_HMV database.", parent=self
            )
            return
        names = [name for name, _columns in candidates]
        if len(names) == 1:
            table_name = names[0]
        else:
            chooser = tk.Toplevel(self)
            chooser.title("Select the old HMV register table")
            chooser.transient(self)
            chooser.grab_set()
            chooser.geometry("460x150")
            ttk.Label(chooser, text="Choose the table containing Date, TransID, AccountNo and Amount:").pack(
                anchor="w", padx=12, pady=(14, 6))
            selected = tk.StringVar(value=names[0])
            combo = ttk.Combobox(chooser, textvariable=selected, values=names,
                                 state="readonly", width=52)
            combo.pack(fill="x", padx=12)
            result = {"table": None}
            def accept_table():
                result["table"] = selected.get()
                chooser.destroy()
            def cancel_table():
                chooser.destroy()
            buttons = ttk.Frame(chooser)
            buttons.pack(fill="x", padx=12, pady=12)
            ttk.Button(buttons, text="Continue", command=accept_table).pack(side="right", padx=4)
            ttk.Button(buttons, text="Cancel", command=cancel_table).pack(side="right")
            self.wait_window(chooser)
            table_name = result["table"]
            if not table_name:
                return

        message = ("Selected file: %s\nTable: %s\nRecords will be added to the HMV "
                   "register. Existing transaction keys will be skipped.\n\nContinue?") % (
                       path, table_name)
        if not messagebox.askyesno("Confirm previous HMV import", message, parent=self):
            return
        try:
            result = access_import.import_hmv_table(self.con, path, table_name)
            access_import.mark_import_completed(self.con)
        except Exception as exc:
            messagebox.showerror("Previous HMV import failed", str(exc), parent=self)
            return
        self._refresh_access_import_lock()
        self.refresh()
        messagebox.showinfo(
            "Previous HMV data imported",
            "File: %s\nTable: %s\nRecords read: %d\nImported: %d\n"
            "Duplicates skipped: %d\nInvalid rows skipped: %d\n\n"
            "The import option is now disabled. To use it again, open "
            "Transactions / Legacy Data > Unlock previous-data import and enter the passcode." % (
                result["file"], result["table"], result["read"], result["added"],
                result["duplicates"], result["invalid"]), parent=self
        )

    def _after_text_import(self, res):
        msg = (f"{res.added} transaction lines imported"
               + (f", {res.duplicates} already imported before (skipped)" if res.duplicates else "")
               + ".")
        if res.sol_id:
            msg += f"\nSOL id in the report: {res.sol_id}"
        msg += "\n\nGenerate the register now?"
        self.refresh()
        self._warn_unknown_accounts(res.batch_id)
        if messagebox.askyesno("Text imported", msg, parent=self):
            self.generate()

    def _warn_unknown_accounts(self, batch_id):
        unknown = hmv.unknown_accounts(self.con, batch_id)
        if not unknown:
            return
        messagebox.showwarning(
            "Unknown account number",
            f"WARNING: {len(unknown)} account number(s) in this text are NOT stored in the "
            f"account index:\n\n{self._short(unknown)}\n\n"
            "Their withdrawals will not enter the register until the account is loaded. "
            "Upload a newer account list from the Main Menu, then process the imported "
            "text again.", parent=self)

    def import_text_file(self):
        path = filedialog.askopenfilename(
            title="Select the text file (Financial Transactions Inquiry)",
            filetypes=[("Text files", ("*.txt", "*.csv", "*.tsv")), ("All files", "*.*")])
        if not path:
            return
        try:
            res = hmv.import_text_file(self.con, path)
        except Exception as exc:
            messagebox.showerror("Import failed", str(exc))
            return
        self._after_text_import(res)

    def import_text_paste(self):
        PasteDialog(self)

    def _confirm_hmv_delete_passcode(self, action):
        """Every Delete option needs the delete passcode (see security.py)."""
        return security.ask_delete_passcode(self, action)

    def clear_text(self):
        if not messagebox.askyesno(
            "Delete the imported text",
            "Delete every imported HMV transaction-text line?\n"
            "The register is not touched. A backup will be saved first.",
            parent=self,
            icon="warning",
        ):
            return
        if not self._confirm_hmv_delete_passcode("delete imported HMV transaction data"):
            return
        try:
            backup.backup_db(self.con, tag="BeforeDeleteHMVText")
            n = hmv.clear_import_text(self.con)
        except Exception as exc:
            messagebox.showerror("Delete failed", str(exc), parent=self)
            return
        self.refresh()
        messagebox.showinfo("Deleted", f"{n} imported transaction-text lines deleted.", parent=self)

    # ---- register -------------------------------------------------------------
    def generate(self):
        if self._need_setup():
            return
        counts = hmv.text_counts(self.con)
        if not counts["NEW"] and not counts["NO_INDEX"]:
            messagebox.showinfo("Generate register", "There is no new imported text to process.")
            return
        if not hmv.index_count(self.con):
            messagebox.showwarning("Generate register",
                                   "The account list is empty. Return to the Main Menu and "
                                   "use Main Data Upload to upload the HMV account list Excel file.")
            return
        backup.backup_db(self.con, tag="BeforeHMM")
        res = hmv.process_imported(self.con)
        self.refresh()
        msg = f"{res.new_in_register} new entries added to the register."
        if res.no_index:
            msg += (f"\n\n{res.no_index} transactions could not be matched - their account is not in "
                    f"the account list ({self._short(res.unknown_accounts)}). Upload a newer HMV account-list Excel file from the Main Menu, "
                    "then click Process transactions again.")
        if res.credits_skipped:
            msg += f"\n\n{res.credits_skipped} credit entries were skipped (not withdrawals)."
        if res.unknown_bo:
            msg += ("\n\nBO codes not in your BO list (the BO name from the account list was used):\n"
                    + ", ".join(res.unknown_bo) + "\nAdd them in Setup.")
        messagebox.showinfo("Register generated", msg)

    def enter_rl(self):
        pending = hmv.register_rows(self.con, "pending")
        if not pending:
            messagebox.showinfo("RL number", "Every memo already has an RL number.")
            return
        sel = self._selected_sers()
        scope = f"the {len(sel)} selected entries" if sel else f"all {len(pending)} memos not yet sent"
        rl = simpledialog.askstring("RL number", f"RL number to write on {scope}:", parent=self)
        if not rl or not rl.strip():
            return
        n = hmv.set_rl_number(self.con, rl, sel or None)
        self.refresh()
        messagebox.showinfo("RL number", f"RL number written on {n} entries.")

    def reminders(self):
        fy = hmv.financial_year_for()
        upto = simpledialog.askinteger(
            "Reminders", f"Issue reminders up to memo serial number for FY {fy}:",
            parent=self, minvalue=1)
        if not upto:
            return
        n = hmv.issue_reminders(self.con, upto)
        self.refresh()
        messagebox.showinfo("Reminders", f"{n} reminders stamped with today's date.\n"
                            "(Only memos already sent and not yet answered get one.)")

    def returned(self):
        day = _ask_date(self, "Replies received", "Replies have come back for every memo with a "
                        "transaction date up to (dd-mm-yyyy):", default="")
        if not day:
            return
        n = hmv.mark_returned(self.con, day)
        self.refresh()
        messagebox.showinfo("Replies received", f"{n} memos marked as replied today.")

    def record_reply(self):
        # A selected current-FY memo becomes a convenient single-serial default.
        # Selection is optional because this dialog can update an inclusive range.
        defaults = (None, None)
        sel = self._selected_sers()
        if len(sel) == 1:
            row = self.con.execute(
                "SELECT financial_year, fy_serial FROM hmv_register WHERE ser=?", (sel[0],)
            ).fetchone()
            if row and row["financial_year"] == hmv.financial_year_for():
                defaults = (row["fy_serial"], row["fy_serial"])
        ReplyDialog(self, *defaults)

    def clear_register(self):
        if not messagebox.askyesno(
            "Clear the HMV register",
            "This deletes EVERY HMV register entry and ledger record.\n"
            "A backup will be saved first. Continue?",
            icon="warning",
            parent=self,
        ):
            return
        if not self._confirm_hmv_delete_passcode("delete all HMV register and ledger data"):
            return
        try:
            backup.backup_db(self.con, tag="BeforeClearHMM")
            n = hmv.clear_register(self.con)
        except Exception as exc:
            messagebox.showerror("Clear failed", str(exc), parent=self)
            return
        self.refresh()
        messagebox.showinfo("Cleared", f"{n} register entries deleted.", parent=self)

    def show_memo(self, _event=None):
        sel = [i for i in self.reg_tree.selection() if i in self.reg_rows]
        if sel:
            r = self.reg_rows[sel[0]]
            messagebox.showinfo(f"Memo - Ser. {r['fy_serial']} ({r['financial_year']})",
                                hmv.memo_text(r, hmv.get_phrases(self.con)))

    # ---- reports --------------------------------------------------------------
    def report_memos(self):
        """Bulk print only current-FY, not-yet-printed memos with blank RL No."""
        if self._need_setup():
            return
        fy = hmv.financial_year_for()
        rows = hmv.memo_print_rows(self.con, fy)
        if not rows:
            messagebox.showinfo(
                "Memo Print",
                f"No eligible memos for FY {fy}. Bulk printing includes only unprinted "
                "memos whose RL No. is blank.", parent=self)
            return
        if not messagebox.askyesno(
            "Memo Print",
            f"Generate the bulk memo print for {len(rows)} memo(s) in FY {fy}?\\n\\n"
            "After the report is generated, these memos will be marked Printed and "
            "will not appear again in bulk Memo Print.",
            parent=self):
            return
        try:
            path = hmv_reports.memos_html(self.con, rows)
        except Exception as exc:
            messagebox.showerror("Memo Print failed", str(exc), parent=self)
            return
        self._show_report(path, f"Memo Print - FY {fy}")
        if messagebox.askyesno(
            "Confirm printing",
            "Have you completed printing these memo(s)?\\n\\n"
            "Choose Yes to mark them Printed and exclude them from future bulk Memo Print. "
            "Choose No to leave them eligible.",
            parent=self):
            hmv.mark_memos_printed(self.con, [r["ser"] for r in rows])
        self.refresh()

    def report_register(self):
        self.report_register_from_serial()

    def _ask_report_serial(self, title):
        fy = simpledialog.askstring(
            title, "Financial year (for example 2026-27):",
            initialvalue=hmv.financial_year_for(), parent=self)
        if fy is None or not fy.strip():
            return None, None
        fy = fy.strip()
        serial = simpledialog.askinteger(
            title, f"Enter the starting memo serial number for FY {fy}:",
            parent=self, minvalue=1)
        if serial is None:
            return None, None
        return fy, serial

    def _register_rows_from_serial(self, title):
        """Ask for a starting serial; return (serial, current-FY rows from it) or None."""
        fy = hmv.financial_year_for()
        serial = simpledialog.askinteger(
            title, f"Enter the starting memo serial number for current FY {fy}:",
            parent=self, minvalue=1)
        if serial is None:
            return None
        rows = [r for r in hmv.register_rows(self.con, "all", financial_year=fy)
                if int(r["fy_serial"] or r["ser"]) >= serial]
        if not rows:
            messagebox.showinfo(
                title, f"No register entries were found for FY {fy} from serial number {serial}.",
                parent=self)
            return None
        rows.sort(key=lambda r: int(r["fy_serial"] or r["ser"]))
        return serial, rows

    def report_register_from_serial(self):
        """Print only current-FY register rows from a requested annual serial."""
        picked = self._register_rows_from_serial("Generate Register")
        if not picked:
            return
        serial, rows = picked
        path = hmv_reports.register_html(
            self.con, rows, title="MARGIN VERIFICATION MEMO", subtitle="")
        self._show_report(path, f"Margin Verification Memo register from Ser. {serial}")

    def report_hmv_paste(self):
        """The same table as Generate Register, without header, footer or total."""
        picked = self._register_rows_from_serial("HMV-Paste")
        if not picked:
            return
        serial, rows = picked
        path = hmv_reports.paste_html(self.con, rows)
        self._show_report(path, f"HMV-Paste from Ser. {serial}")

    def report_single_memo(self):
        """Generate exactly one memo for the selected financial year and serial number."""
        fy, serial = self._ask_report_serial("Generate Single Memo")
        if not fy:
            return
        matches = [r for r in hmv.register_rows(self.con, "all")
                   if (r["financial_year"] or "") == fy and
                   int(r["fy_serial"] or r["ser"]) == serial]
        if not matches:
            messagebox.showinfo(
                "Generate Single Memo",
                f"Memo serial {serial} was not found for FY {fy}.", parent=self)
            return
        path = hmv_reports.memos_html(self.con, [matches[0]])
        self._show_report(path, f"Single memo Ser. {serial} ({fy})")
        if messagebox.askyesno(
            "Confirm printing",
            f"Have you completed printing memo serial {serial} for FY {fy}?\\n\\n"
            "Choose Yes to record today's date in MemoDate.", parent=self):
            hmv.mark_memos_printed(self.con, [matches[0]["ser"]])
            self.refresh()

    def report_reminder_letter(self):
        """Reminder to the Sub Divisional Head (copy to the Divisional Head) for the memos,
        from serial number to serial number, that have not come back duly verified."""
        if self._need_setup():
            return
        ReminderDialog(self)

    def make_reminder_letter(self, fy, from_serial, to_serial):
        """Called by ReminderDialog. Returns True when a letter was made."""
        serials = list(range(from_serial, to_serial + 1))
        rows, skipped = hmv.reminder_rows(self.con, fy, serials)
        notes = []
        if skipped["not_found"]:
            notes.append("Not found in FY %s: %s" % (fy, self._short(skipped["not_found"])))
        if skipped["replied"]:
            notes.append("Reply already received: %s" % self._short(skipped["replied"]))
        if skipped["not_sent"]:
            notes.append("Memo not yet sent (no RL No.): %s" % self._short(skipped["not_sent"]))
        if not rows:
            messagebox.showinfo("Reminder letter", "No letter was made.\n\n" + "\n".join(notes),
                                parent=self)
            return False
        if not hmv.get_settings(self.con).get("division"):
            messagebox.showinfo(
                "Reminder letter",
                "The Divisional Head is not set in Setup, so the copy line will read "
                "'The Divisional Head'.\nYou can add the Division in Setup and generate again.",
                parent=self)
        path = hmv_reports.reminder_letters_html(self.con, rows, fy)
        self._show_report(path, f"Reminder letter for {len(rows)} memo(s)")
        msg = f"Reminder letter made for {len(rows)} memo(s)."
        if notes:
            msg += "\n\nLeft out:\n" + "\n".join(notes)
        msg += "\n\nRecord today as the Reminder Issued Date for these memos?"
        if messagebox.askyesno("Reminder letter", msg, parent=self):
            hmv.mark_reminder_issued(self.con, [r["ser"] for r in rows])
            self.refresh()
        return True

    @staticmethod
    def _short(numbers, limit=30):
        text = ", ".join(map(str, numbers[:limit]))
        return text + (f" ... ({len(numbers)} in all)" if len(numbers) > limit else "")

    # ---- restore ----------------------------------------------------------------
    def _restore_file(self, path, keep_signatures=False):
        if not messagebox.askyesno(
                "Restore", "This replaces ALL current data with the backup.\n"
                "(A safety copy of the current data is made first.)\n\n"
                f"{Path(path).name}\n\nContinue?",
                parent=self, icon="warning", default="no"):
            return
        try:
            safety = backup.restore_db(self.con, path, keep_signatures)
        except Exception as exc:
            messagebox.showerror("Restore failed", str(exc), parent=self)
            return
        self.refresh()
        messagebox.showinfo("Restore complete", f"Restored.\nPrevious data saved as:\n{safety}",
                            parent=self)

    def do_restore(self):
        from . import paths
        path = filedialog.askopenfilename(
            title="Choose a backup to restore", initialdir=str(paths.backup_dir()),
            filetypes=[("Backups", "*.db")], parent=self)
        if path:
            self._restore_file(path)

    def do_restore_deleted(self):
        """Bring back what 'Delete the imported text' or 'Clear the register and ledger'
        removed: the newest safety backup saved just before such a delete."""
        from . import paths
        found = [p for p in paths.backup_dir().glob("*.db")
                 if "BeforeDeleteHMVText" in p.name or "BeforeClearHMM" in p.name]
        if not found:
            messagebox.showinfo("Restore deleted data",
                                "No safety backup of deleted HMV data was found.\n"
                                "Use 'Restore from backup...' to choose a backup file.",
                                parent=self)
            return
        self._restore_file(max(found, key=lambda p: p.stat().st_mtime), keep_signatures=True)

    def report_awaiting(self):
        fy = hmv.financial_year_for()
        rows = hmv.register_rows(self.con, "awaiting", financial_year=fy)
        path = hmv_reports.register_html(
            self.con, rows, title="Memos Awaiting Reply",
            subtitle=f"FY {fy} - sent to the Sub Division, no reply received")
        self._show_report(path, "Awaiting reply list")

    def _plus_minus_style(self):
        """Treeview style with a + box on a closed head and a - box on an open one
        (the same look on every Windows version)."""
        style = ttk.Style(self)
        if "PM.indicator" not in style.element_names():
            def box(sign):
                img = tk.PhotoImage(master=self, width=15, height=11)
                if sign:
                    img.put("#555555", to=(0, 0, 11, 11))
                    img.put("#ffffff", to=(1, 1, 10, 10))
                    img.put("#000000", to=(3, 5, 8, 6))
                    if sign == "+":
                        img.put("#000000", to=(5, 3, 6, 8))
                return img
            self._boxes = box("+"), box("-"), box("")
            plus, minus, blank = self._boxes
            # user1 = the row is open, user2 = the row has nothing under it
            style.element_create("PM.indicator", "image", plus, ("user2", blank),
                                 ("user1", minus))
        style.layout("PM.Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
            ("PM.indicator", {"side": "left", "sticky": ""}),
            ("Treeitem.text", {"side": "left", "sticky": ""})]})])
        return "PM.Treeview"

    def show_index(self):
        win = tk.Toplevel(self)
        win.title("Account Index - order by BO, then Account Number")
        win.geometry("860x520")
        win.transient(self)
        groups = hmv.index_by_bo(self.con)
        total = sum(len(accounts) for _, accounts in groups)
        ttk.Label(win, text=f"{total} accounts under {len(groups)} BO heads (SSA accounts excluded)").pack(
            anchor="w", padx=8, pady=4)
        fr, tree = self._tree(win, (("account", "Account Number", 160, "w"),
                                    ("name", "Name", 280, "w"),
                                    ("scheme", "Scheme", 100, "w")))
        tree.configure(show="tree headings", style=self._plus_minus_style())
        tree.heading("#0", text="Name of BO")
        tree.column("#0", width=260)
        fr.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        tree.tag_configure("bo", font=("Segoe UI", 10, "bold"))
        for bo, accounts in groups:
            head = tree.insert("", "end", text=f"{bo}  ({len(accounts)})", open=False,
                               tags=("bo",))
            for values in accounts:
                tree.insert(head, "end", values=values)

    # ---- setup dialogs ----------------------------------------------------------
    def open_setup(self):
        SetupDialog(self)

    def do_backup(self):
        try:
            out = backup.backup_db(self.con)
            messagebox.showinfo("Backup", f"Backup saved:\n{out}")
        except Exception as exc:
            messagebox.showerror("Backup failed", str(exc))

    def show_help(self):
        messagebox.showinfo("How To Do", HELP_TEXT)

    def _leave(self, where):
        self.next_module = where
        self._quit()

    def _quit(self):
        try:
            self.con.close()
        finally:
            self.destroy()


HELP_TEXT = """HALF MARGIN MEMO GENERATOR

1  Setup (Setup menu): your office name, SOL id, the Sub Division the memos go to, and the
   signature of each official with its validity period (Valid from / Valid to).
   When the official is transferred, add the new official's signature with the
   date from which it applies. A change of name needs a new signature and a reason.
   A dated entry can be deleted only after the new official has been added.
2  Upload the account list: return to the Main Menu and use Main Data Upload,
   selecting "Half Margin Memo Generator - Account List".
   A warning is shown when a pasted account number is not in the account list.
3  Import transactions: the text of the Financial Transactions Inquiry
   (file, or Transactions / Legacy Data > Transactions - paste text). Every
   line is stored in the table of imported text.
4  Process transactions: matches each withdrawal with its account, numbers it
   (Ser.) and adds it to the register. Credit entries are skipped.
5  Generate Register: enter a starting serial number of the current year. The
   report uses the heading MARGIN VERIFICATION MEMO and the columns Ser, MemoDate,
   TransDate, Account Number, BO Name, Amount, To Whom Memo Is Sent, Signature of PM,
   Date of Receipt of Back Memo, Result, Initial of PM (with the signature),
   Reminder Issued Date, Remarks.
   HMV-Paste gives the same table only, without header, footer or total.
6  Generate Single Memo: enter a financial year and exact serial number.
7  Print memos: one memo for verification per withdrawal not yet sent.
8  Enter RL No.: after posting, write the RL number on the memos just sent.

9  Reminder Letter (Register > Reminder letter to Sub Divisional Head): enter the financial
   year, the From Serial No. and the To Serial No. of the memos not returned duly verified.
   A letter to the Sub Divisional Head is made, with a copy to the Divisional Head (set the
   Division in Setup).
10 Restore: File > Restore from backup, or Restore Deleted Data (brings back what Delete the
   imported text / Clear the register removed).

Later: Register > Issue reminders, Replies received, Record reply."""


class PasteDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Paste the transactions text")
        self.transient(app)
        self.geometry("820x420")
        ttk.Label(self, text="Paste the text of the Financial Transactions Inquiry here:").pack(
            anchor="w", padx=10, pady=(10, 2))
        self.box = tk.Text(self, wrap="none", font=("Consolas", 9))
        self.box.pack(fill="both", expand=True, padx=10)
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=10, pady=8)
        ttk.Button(bar, text="Cancel", command=self.destroy).pack(side="right", padx=3)
        ttk.Button(bar, text="Import", command=self.do_import).pack(side="right", padx=3)
        self.grab_set()

    def do_import(self):
        try:
            res = hmv.import_text(self.app.con, self.box.get("1.0", "end"))
        except Exception as exc:
            messagebox.showerror("Import failed", str(exc), parent=self)
            return
        self.destroy()
        self.app._after_text_import(res)


class SetupDialog(tk.Toplevel):
    MAX_SIGNATURE_BYTES = 1_500_000
    FIELDS = (
        ("so_name", "Your office name"), ("so_lid", "SOL id"), ("pincode", "Pincode"),
        ("subdivision", "Memos are sent to (Sub Division)"),
        ("division", "Divisional Head (copy of reminders)"),
        ("designation", "Designation of Head of Office"),
        ("phone", "Office contact number"), ("email", "Office e-mail ID"),
    )

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Setup - Half Margin Memo")
        self.transient(app)
        values = dict(db.get_office_settings(app.con))
        values.update(hmv.get_settings(app.con))
        self.v = {k: tk.StringVar(value=values[k]) for k, _ in self.FIELDS}
        form = ttk.Frame(self)
        form.pack(padx=14, pady=(12, 4), fill="x")
        for row, (key, label) in enumerate(self.FIELDS):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="e", padx=4, pady=3)
            ttk.Entry(form, textvariable=self.v[key], width=40).grid(
                row=row, column=1, sticky="w", pady=3)
        ttk.Button(form, text="Save office details", command=self.save).grid(
            row=len(self.FIELDS), column=1, sticky="w", pady=(4, 0))
        self._build_signatures()
        ttk.Button(self, text="Close", command=self.destroy).pack(
            side="right", padx=14, pady=(0, 12))
        self._load_signatures()
        self.new_signature()
        self.grab_set()

    # ---- signatures with validity period --------------------------------------
    def _build_signatures(self):
        box = ttk.LabelFrame(self, text="Signature of the official, with validity period")
        box.pack(fill="x", padx=14, pady=8)
        columns = (("name", "Name of official", 180), ("from", "Valid from", 90),
                   ("to", "Valid to", 100), ("picture", "Signature", 80))
        self.sig_tree = ttk.Treeview(box, columns=[c[0] for c in columns], show="headings",
                                     height=4, selectmode="browse")
        for key, label, width in columns:
            self.sig_tree.heading(key, text=label)
            self.sig_tree.column(key, width=width)
        self.sig_tree.pack(fill="x", padx=8, pady=6)
        self.sig_tree.bind("<<TreeviewSelect>>", self.select_signature)

        form = ttk.Frame(box)
        form.pack(fill="x", padx=8)
        self.v_name, self.v_from, self.v_to = tk.StringVar(), tk.StringVar(), tk.StringVar()
        for row, (var, label, width) in enumerate((
                (self.v_name, "Name of official", 32),
                (self.v_from, "Valid from (dd-mm-yyyy)", 14),
                (self.v_to, "Valid to (blank = until changed)", 14))):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="e", padx=4, pady=3)
            ttk.Entry(form, textvariable=var, width=width).grid(row=row, column=1, sticky="w")
        ttk.Label(form, text="Signature picture").grid(row=3, column=0, sticky="e", padx=4, pady=3)
        picture = ttk.Frame(form)
        picture.grid(row=3, column=1, sticky="w")
        ttk.Button(picture, text="Upload Signature...", command=self.choose_signature).pack(
            side="left")
        sizes = list(db.SIGNATURE_SIZES)
        self.v_size = tk.StringVar(value=sizes[1])
        ttk.Combobox(picture, textvariable=self.v_size, values=sizes, width=14,
                     state="readonly").pack(side="left", padx=4)
        self.v_sig_status = tk.StringVar()
        ttk.Label(picture, textvariable=self.v_sig_status, foreground="#555").pack(
            side="left", padx=6)
        bar = ttk.Frame(box)
        bar.pack(fill="x", padx=8, pady=6)
        ttk.Button(bar, text="New official", command=self.new_signature).pack(side="left")
        ttk.Button(bar, text="Save signature", command=self.save_signature).pack(
            side="left", padx=6)
        ttk.Button(bar, text="Delete selected", command=self.delete_signature).pack(side="left")
        ttk.Button(bar, text="Change history...", command=self.show_history).pack(
            side="left", padx=6)

    def _load_signatures(self):
        self.sig_tree.delete(*self.sig_tree.get_children())
        self.signatures = {}
        for r in hmv.list_signatures(self.app.con):
            iid = str(r["id"])
            self.signatures[iid] = r
            self.sig_tree.insert("", "end", iid=iid, values=(
                r["signatory_name"], fmt_date(r["valid_from"]),
                fmt_date(r["valid_to"]) or "until changed", "Yes" if r["image"] else "No"))

    def _sig_status(self):
        if self.sig:
            self.v_sig_status.set(f"Picture ready ({max(1, len(self.sig) * 3 // 4 // 1024)} KB)")
        else:
            self.v_sig_status.set("No picture")

    def new_signature(self):
        self.sig_tree.selection_remove(*self.sig_tree.selection())
        self.sig_id, self.sig = None, ""
        self.v_name.set("")
        self.v_from.set("")
        self.v_to.set("")
        self.v_size.set(list(db.SIGNATURE_SIZES)[1])
        self._sig_status()

    def select_signature(self, _event=None):
        chosen = self.sig_tree.selection()
        if not chosen:
            return
        r = self.signatures[chosen[0]]
        self.sig_id, self.sig = r["id"], r["image"] or ""
        self.v_name.set(r["signatory_name"] or "")
        self.v_from.set(fmt_date(r["valid_from"]))
        self.v_to.set(fmt_date(r["valid_to"]))
        self.v_size.set(next((n for n, mm in db.SIGNATURE_SIZES.items() if mm == r["height"]),
                             list(db.SIGNATURE_SIZES)[1]))
        self._sig_status()

    def choose_signature(self):
        import base64
        path = filedialog.askopenfilename(
            parent=self, title="Select the picture of the signature",
            filetypes=[("Pictures", ("*.png", "*.jpg", "*.jpeg", "*.gif")), ("All files", "*.*")])
        if not path:
            return
        try:
            raw = Path(path).read_bytes()
        except OSError as exc:
            messagebox.showerror("Signature", f"The file could not be read:\n{exc}", parent=self)
            return
        if not db.sniff_image_mime(raw):
            messagebox.showwarning("Signature", "Please choose a PNG, JPG or GIF picture.",
                                   parent=self)
            return
        if len(raw) > self.MAX_SIGNATURE_BYTES:
            messagebox.showwarning(
                "Signature", f"The picture is {len(raw) // 1024} KB. Please use a smaller one "
                             f"(under {self.MAX_SIGNATURE_BYTES // 1024} KB).", parent=self)
            return
        self.sig = base64.b64encode(raw).decode("ascii")
        self._sig_status()

    def save_signature(self):
        dates = []
        for label, var in (("Valid from", self.v_from), ("Valid to", self.v_to)):
            text = var.get().strip()
            iso = parse_date(text) if text else None
            if text and not iso:
                messagebox.showwarning("Signature", f"{label}: write the date as dd-mm-yyyy.",
                                       parent=self)
                return
            dates.append(iso)
        reason = ""
        previous = hmv.replaced_official(self.app.con, self.v_name.get(), self.sig_id)
        if previous is not None:
            if not self.sig or self.sig == previous["image"]:
                messagebox.showwarning(
                    "Signature", "The name of the official has changed.\nUpload the signature "
                                 "of the new official, then save.", parent=self)
                return
            reason = simpledialog.askstring(
                "Change of official", "Reason for changing the name of the official:",
                parent=self)
            if reason is None:
                return
        try:
            hmv.save_signature(self.app.con, self.v_name.get(), self.sig, *dates,
                               height_mm=db.SIGNATURE_SIZES[self.v_size.get()],
                               signature_id=self.sig_id, reason=reason)
        except ValueError as exc:
            messagebox.showwarning("Signature", str(exc), parent=self)
            return
        self._load_signatures()
        self.new_signature()
        messagebox.showinfo("Signature", "Signature saved.", parent=self)

    def delete_signature(self):
        if self.sig_id is None:
            messagebox.showinfo("Signature", "Select a signature in the list first.", parent=self)
            return
        if not messagebox.askyesno("Signature", "Delete the selected signature?", parent=self):
            return
        try:
            hmv.delete_signature(self.app.con, self.sig_id)
        except ValueError as exc:
            messagebox.showwarning("Signature", str(exc), parent=self)
            return
        self._load_signatures()
        self.new_signature()

    def show_history(self):
        lines = [f"{r['changed_at'][:10]}: {r['old_name']} -> {r['new_name'] or '(deleted)'}"
                 f"\n    {r['reason']}" for r in hmv.signature_history(self.app.con)[:15]]
        messagebox.showinfo("Change history", "\n".join(lines) or "No changes recorded.",
                            parent=self)

    # ---- office details -------------------------------------------------------
    def save(self):
        get = lambda key: self.v[key].get().strip()
        try:
            if not db.valid_email(get("email")):
                raise ValueError("The e-mail ID is not valid.")
            if not db.valid_phone(get("phone")):
                raise ValueError("The contact number must have digits only, 13 at most.")
            hmv.save_settings(self.app.con, *(get(k) for k in
                                              ("so_name", "so_lid", "pincode", "subdivision",
                                               "division")))
            db.save_office_settings(
                self.app.con, get("so_name"), get("designation"),
                db.get_office_settings(self.app.con)["signatory_name"],
                email=get("email"), phone=get("phone"))
        except ValueError as exc:
            messagebox.showwarning("Setup", str(exc), parent=self)
            return
        messagebox.showinfo("Setup", "Saved.", parent=self)
        self.app.refresh()


class ReplyDialog(tk.Toplevel):
    """Record a received reply for one memo or an inclusive current-FY serial range."""
    def __init__(self, app, from_serial=None, to_serial=None):
        super().__init__(app)
        self.app = app
        fy = hmv.financial_year_for()
        self.title(f"Reply received - Serial range ({fy})")
        self.transient(app)
        self.resizable(False, False)
        self.v_from = tk.StringVar(value=str(from_serial or ""))
        self.v_to = tk.StringVar(value=str(to_serial or ""))
        self.v_date = tk.StringVar(value=today_display())
        self.v_result = tk.StringVar()
        self.v_init = tk.StringVar()
        form = ttk.Frame(self)
        form.pack(padx=14, pady=12)
        ttk.Label(form, text=f"Financial year: {fy}").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=4, pady=(0, 6))
        ttk.Label(form, text="From Serial No.").grid(row=1, column=0, sticky="e", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.v_from, width=14).grid(row=1, column=1, sticky="w")
        ttk.Label(form, text="To Serial No.").grid(row=2, column=0, sticky="e", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.v_to, width=14).grid(row=2, column=1, sticky="w")
        ttk.Label(form, text="Date reply received").grid(row=3, column=0, sticky="e", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.v_date, width=14).grid(row=3, column=1, sticky="w")
        ttk.Label(form, text="Result").grid(row=4, column=0, sticky="e", padx=4, pady=4)
        ttk.Combobox(form, textvariable=self.v_result, width=30,
                     values=("Satisfactory", "Not satisfactory", "Investigation taken up")
                     ).grid(row=4, column=1, sticky="w")
        ttk.Label(form, text="Initial of PM").grid(row=5, column=0, sticky="e", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.v_init, width=14).grid(row=5, column=1, sticky="w")
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=14, pady=(0, 12))
        ttk.Button(bar, text="Close", command=self.destroy).pack(side="right", padx=3)
        ttk.Button(bar, text="Save", command=self.save).pack(side="right", padx=3)
        self.grab_set()

    def save(self):
        try:
            from_serial = int(self.v_from.get().strip())
            to_serial = int(self.v_to.get().strip())
        except (TypeError, ValueError):
            messagebox.showwarning("Reply", "Enter numeric From and To serial numbers.", parent=self)
            return
        if from_serial < 1 or to_serial < from_serial:
            messagebox.showwarning(
                "Reply", "Enter a valid range: From must be at least 1 and not exceed To.",
                parent=self)
            return
        iso = parse_date(self.v_date.get())
        if not iso:
            messagebox.showwarning("Reply", "Write the date as dd-mm-yyyy.", parent=self)
            return
        fy = hmv.financial_year_for()
        if not messagebox.askyesno(
            "Confirm replies",
            f"Record this reply for unanswered memo serials {from_serial} to {to_serial} "
            f"in FY {fy}?\n\nAlready-replied memos will not be changed.", parent=self):
            return
        try:
            count = hmv.record_reply_range(
                self.app.con, from_serial, to_serial, iso,
                self.v_result.get(), self.v_init.get(), financial_year=fy)
        except Exception as exc:
            messagebox.showerror("Reply", str(exc), parent=self)
            return
        self.app.refresh()
        messagebox.showinfo(
            "Reply received", f"Reply details saved for {count} unanswered memo(s).", parent=self)
        self.destroy()


class ReminderDialog(tk.Toplevel):
    """Reminder letter: financial year, From Serial No. and To Serial No."""
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Reminder letter to Sub Divisional Head")
        self.transient(app)
        self.resizable(False, False)
        self.v_fy = tk.StringVar(value=hmv.financial_year_for())
        self.v_from = tk.StringVar()
        self.v_to = tk.StringVar()
        form = ttk.Frame(self)
        form.pack(padx=14, pady=12)
        ttk.Label(form, text="Memos not returned duly verified").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=4, pady=(0, 6))
        ttk.Label(form, text="Financial year").grid(row=1, column=0, sticky="e", padx=4, pady=4)
        ttk.Entry(form, textvariable=self.v_fy, width=14).grid(row=1, column=1, sticky="w")
        ttk.Label(form, text="From Serial No.").grid(row=2, column=0, sticky="e", padx=4, pady=4)
        self.ent_from = ttk.Entry(form, textvariable=self.v_from, width=14)
        self.ent_from.grid(row=2, column=1, sticky="w")
        ttk.Label(form, text="To Serial No.").grid(row=3, column=0, sticky="e", padx=4, pady=4)
        ent_to = ttk.Entry(form, textvariable=self.v_to, width=14)
        ent_to.grid(row=3, column=1, sticky="w")
        ent_to.bind("<Return>", lambda _e: self.generate())
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=14, pady=(0, 12))
        ttk.Button(bar, text="Close", command=self.destroy).pack(side="right", padx=3)
        ttk.Button(bar, text="Generate Letter", command=self.generate).pack(side="right", padx=3)
        self.ent_from.focus_set()
        self.grab_set()

    def generate(self):
        fy = self.v_fy.get().strip()
        try:
            a, b = int(self.v_from.get().strip()), int(self.v_to.get().strip())
        except ValueError:
            messagebox.showwarning("Reminder letter",
                                   "Enter numeric From and To serial numbers.", parent=self)
            return
        if not fy:
            messagebox.showwarning("Reminder letter", "Enter the financial year.", parent=self)
            return
        if a < 1 or b < a or b - a > 5000:
            messagebox.showwarning(
                "Reminder letter",
                "Enter a valid range: From must be at least 1 and not exceed To.", parent=self)
            return
        if self.app.make_reminder_letter(fy, a, b):
            self.destroy()
