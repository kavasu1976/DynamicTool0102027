"""PBNR - Interest Addition window.

Type the account number and press Enter (or Fetch Account). The screen shows, from the INNER JOIN
of the central master, table FY and table BalanceText:

    left   the interest of every financial year, FY 2022-23 ... FY 2029-30
    right  Account No. / Fetch Account, 1. Name  2. Scheme  3. BO Name  4. Balance and the
           button "Interest Posted"
The balance is shown even when the account is not in table FY.

"Interest Posted" writes today's date into Int Added of the account for the interest year (the
LAST financial year by default; once written it is locked).

Below the account block, a block of four report buttons:
    PBNR Ledger | Interest Added Accounts | List of PB Returned to BO (asks for a date) | Reports to SDH

Tools > Balance > Update Balance from text file   fills table BalanceText (and PBNR balances)
Tools > Interest Upload > Upload Interest ...      fills table FY from the rows marked "Consolidated"
"""
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

from . import access_import, backup, branding, db, hmv, pbnr, pbnr_reports, security
from .utils import fmt_date, parse_date
from .widgets import NAVY, RED, build_header, set_icon, open_path

HELP_TEXT = """PBNR - INTEREST ADDITION TO SB AND SSA ACCOUNTS

One-time preparation
  1  Main Menu > Upload Shared Excel / CSV - the central master (name, scheme, BO name).
  2  Tools > Balance > Update Balance from text file - the Finacle Balancing Report
     (only the SB and SSA schemes are read).
  3  Tools > Interest Upload > Upload Interest from text file - the transaction text
     whose rows carry the remark "Consolidated". The amount of every such row goes into the
     column of the financial year of the row's date (2022-23 ... 2029-30). Uploading the
     same file again changes nothing.

Posting interest
  Type the account number and press Enter. The account must be in the central master, in
  table FY and in the uploaded balance (inner join); otherwise the screen says which one is
  missing. Name, Scheme and BO Name appear on the left, the interest of each financial year
  on the right. Interest Posted writes TODAY's date into Int Added for the interest year
  shown at the top (the last financial year). It is written once; a second posting is locked.

File menu
  Restore from backup         - brings back a backup made earlier (also the Restore buttons on the screen).
  Restore deleted data        - brings back the data removed by Delete FY / Reset (latest safety backup).
  Delete FY table data        - needs the passcode; saves a restorable backup, then deletes every row of table FY.
  Reset - delete all table data except FY - needs the passcode; saves a restorable backup,
                                then empties every table except FY (fresh initialisation).
                                The central master, balances and PBNR entries must then be
                                uploaded again.

Records menu (for the account in the box)
  PB called / received / returned to BO, Remarks, RL number for returned passbooks, and
  taking back a wrong date (reversing Int Added needs the owner passcode).

Report buttons (below the account block; also in the Reports menu)
  PBNR Ledger                 - every entry of the interest year, BO-wise, with the interest.
  Interest Added Accounts     - the accounts whose Int Added Date is written.
  List of PB Returned to BO   - asks for a date: only the passbooks returned on that date are
                                listed; leave the date empty for every date of the year.
  Update PB Called Date       - enabled only from 1 July to 14 July following the interest year
                                (disabled at any other time): records today as PB Called Date
                                for every entry that is neither called nor received.
  Reports to SDH              - the passbooks NOT received for interest addition, BO-wise (a
                                summary and a page for every BO), as a letter to the Sub
                                Divisional Head.
  Prescribed formats (Reports menu):
  Topic 79 - BO Passbook Movement Register (SB-28 / dispatch / return / delivery / acquittance).
  Topic 80 - Account Office BO-wise Register (account number; five FY date/initial pairs).
  Topic 80 - BPM List of Accounts (Sl. No. and account number, for BPM signature and duplicate
  submission to the Account Office).

Rule reminders: 30 June is the identification/collection trigger, not interest forfeiture; BPM
forwards passbooks by 15 July; Account Office scrutinises the register on 20 July; Divisional
Head certificate is due by 30 September. See POSB CBS Manual 2026, Topics 79 and 80.
Reports are saved in the KAVASU Reports folder on the Desktop."""


class PbnrWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PBNR - Interest Addition - " + branding.TOOL_TITLE)
        self.geometry("900x800")
        self.minsize(820, 740)
        self.con = db.connect()
        self.next_module = None
        set_icon(self)
        self._build_menu()
        build_header(self, "PBNR - Interest Addition", "Interest addition to SB and SSA accounts")
        self._build_footer()
        self._build_top()
        self._build_panel()
        self._build_report_buttons()
        self.protocol("WM_DELETE_WINDOW", self._quit)
        self.refresh()
        self.ent_acct.focus_set()
        self.after(200, self._background_sync)     # window is already visible

    def _background_sync(self):
        """Refresh DLT / scheme / BO from the central master after the window has opened."""
        try:
            if pbnr.sync_from_central(self.con):
                self.refresh()
        except Exception:
            pass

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
        f.add_command(label="Delete FY table data (passcode, restorable backup first)...",
                      command=self.delete_fy_data)
        f.add_command(label="Reset - delete all table data except FY (passcode)...",
                      command=self.reset_all)
        f.add_separator()
        f.add_command(label="Exit", command=self._quit)
        bar.add_cascade(label="File", menu=f)

        t = tk.Menu(bar, tearoff=0)
        bal = tk.Menu(t, tearoff=0)
        bal.add_command(label="Update Balance from text file...", command=self.update_balances)
        t.add_cascade(label="Balance", menu=bal)
        up = tk.Menu(t, tearoff=0)
        up.add_command(label="Upload Interest from text file (Consolidated)...",
                       command=self.upload_interest)
        t.add_cascade(label="Interest Upload", menu=up)
        bar.add_cascade(label="Tools", menu=t)

        r = tk.Menu(bar, tearoff=0)
        r.add_command(label="PB Called (account in the box)...", command=lambda: self.pb_step("called"))
        r.add_command(label="PB Received...", command=lambda: self.pb_step("received"))
        r.add_command(label="PB Returned to BO...", command=lambda: self.pb_step("returned"))
        r.add_command(label="Remarks...", command=self.edit_remarks)
        r.add_separator()
        r.add_command(label="Enter RL number for returned PBs...", command=self.enter_rl)
        r.add_command(label="Refresh DLT / BO / scheme from central master", command=self.sync)
        r.add_separator()
        r.add_command(label="Clear PB Called date...", command=lambda: self.clear_step("called"))
        r.add_command(label="Clear PB Received date...", command=lambda: self.clear_step("received"))
        r.add_command(label="Clear PB Returned date, RL No. and PM...",
                      command=lambda: self.clear_step("returned"))
        r.add_command(label="Reverse Int Added date (passcode)...",
                      command=lambda: self.clear_step("int_added"))
        bar.add_cascade(label="Records", menu=r)

        p = tk.Menu(bar, tearoff=0)
        for kind in ("ledger", "interest_added", "returned", "sdh"):
            p.add_command(label=pbnr_reports.REPORTS[kind][0], command=lambda k=kind: self.report(k))
        p.add_separator()
        for kind in ("call_list", "not_received", "received", "statement_received"):
            p.add_command(label=pbnr_reports.REPORTS[kind][0], command=lambda k=kind: self.report(k))
        p.add_separator()
        p.add_command(label="Topic 79 - BO Passbook Movement Register",
                      command=lambda: self.report("topic79_register"))
        p.add_command(label="Topic 80 - Account Office BO-wise Register",
                      command=lambda: self.report("topic80_register"))
        p.add_command(label="Topic 80 - BPM List of Accounts",
                      command=lambda: self.report("bpm_account_list"))
        p.add_separator()
        p.add_command(label="Open reports folder (KAVASU Reports)", command=self.open_reports)
        bar.add_cascade(label="Reports", menu=p)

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

    def _build_top(self):
        fr = ttk.Frame(self)
        fr.pack(fill="x", padx=10, pady=(8, 2))
        ttk.Label(fr, text="Interest year (FY)").pack(side="left")
        self.v_fy = tk.StringVar(value=pbnr.last_fy())
        self.cb_fy = ttk.Combobox(fr, textvariable=self.v_fy, values=pbnr.fy_choices(self.con),
                                  width=9)
        self.cb_fy.pack(side="left", padx=(4, 12))
        self.cb_fy.bind("<<ComboboxSelected>>", lambda _e: self.refresh())
        self.cb_fy.bind("<Return>", lambda _e: self.refresh())
        self.v_window = tk.StringVar()
        ttk.Label(fr, textvariable=self.v_window, foreground=RED).pack(side="left")

    def _build_panel(self):
        box = ttk.LabelFrame(self, text="Account - type the account number for every activity")
        box.pack(fill="x", padx=10, pady=8)

        left = ttk.Frame(box)        # the fetch block - shown on the RIGHT
        left.grid(row=0, column=1, sticky="ne", padx=10, pady=8)
        ttk.Label(left, text="Account No.").grid(row=0, column=0, sticky="w", pady=4)
        self.v_acct = tk.StringVar()
        self.ent_acct = ttk.Entry(left, textvariable=self.v_acct, width=22,
                                  font=("Segoe UI", 12, "bold"))
        self.ent_acct.grid(row=0, column=1, sticky="w", padx=6)
        self.ent_acct.bind("<Return>", lambda _e: self.fetch())
        # a different account number empties the screen, so what belongs to the previous account
        # can never be acted on for the account now typed
        self.v_acct.trace_add("write", lambda *_a: self._clear_panel())
        ttk.Button(left, text="Fetch Account", command=self.fetch).grid(row=0, column=2, padx=4)

        self.show = {}
        for i, (key, text) in enumerate((("name", "1. Name"), ("scheme", "2. Scheme"),
                                         ("bo_name", "3. BO Name"),
                                         ("balance", "4. Uploaded Balance (HBR)"))):
            ttk.Label(left, text=text).grid(row=1 + i, column=0, sticky="w", pady=3)
            var = tk.StringVar()
            self.show[key] = var
            ttk.Label(left, textvariable=var, foreground=NAVY,
                      font=("Segoe UI", 11, "bold")).grid(row=1 + i, column=1, columnspan=2,
                                                          sticky="w", padx=6)
        # "Interest Posted": bold and a little bigger than the other buttons
        ttk.Style(self).configure("Post.TButton", font=("Segoe UI", 12, "bold"), padding=(18, 8))
        self.btn_post = ttk.Button(left, text="Interest Posted", style="Post.TButton",
                                   command=self.do_post)
        self.btn_post.grid(row=5, column=0, columnspan=2, sticky="w", pady=(12, 4))
        self.v_posted = tk.StringVar()
        ttk.Label(left, textvariable=self.v_posted, foreground=NAVY).grid(
            row=6, column=0, columnspan=3, sticky="w")
        self.v_msg = tk.StringVar()
        ttk.Label(left, textvariable=self.v_msg, foreground=RED, wraplength=380,
                  justify="left").grid(row=7, column=0, columnspan=3, sticky="w", pady=(4, 0))

        right = ttk.LabelFrame(box, text="Interest by financial year")   # shown on the LEFT
        right.grid(row=0, column=0, sticky="nw", padx=10, pady=8)
        box.columnconfigure(1, weight=1)
        self.fy_vars = {}
        for i, fy in enumerate(pbnr.FY_LIST):
            ttk.Label(right, text=f"FY {fy}").grid(row=i, column=0, sticky="w", padx=8, pady=2)
            var = tk.StringVar()
            self.fy_vars[fy] = var
            ttk.Label(right, textvariable=var, foreground=NAVY, anchor="e", width=16,
                      font=("Segoe UI", 10, "bold")).grid(row=i, column=1, sticky="e", padx=8)

    def _build_report_buttons(self):
        box = ttk.LabelFrame(self, text="Reports")
        box.pack(fill="x", padx=10, pady=(0, 8))
        self.btn_ledger = None
        for text, cmd in (("PBNR Ledger", lambda: self.report("ledger")),
                          ("Interest Added Accounts", lambda: self.report("interest_added")),
                          ("List of PB Returned to BO", lambda: self.report("returned")),
                          ("Reports to SDH", lambda: self.report("sdh"))):
            btn = ttk.Button(box, text=text, command=cmd)
            btn.pack(side="left", padx=8, pady=10)
            if self.btn_ledger is None:
                self.btn_ledger = btn
        # PB Called Date update for the ledger: enabled only 1 July - 14 July after the FY
        self.btn_called = ttk.Button(box, text="Update PB Called Date",
                                     command=self.update_called_dates)
        self.btn_called.pack(side="left", padx=8, pady=10, after=self.btn_ledger)
        self.btn_called.state(["disabled"])

        # Backup and restore - always visible on the PBNR screen.
        data = ttk.LabelFrame(self, text="Backup and Restore")
        data.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Button(data, text="Backup Now", command=self.do_backup).pack(
            side="left", padx=8, pady=8)
        ttk.Button(data, text="Restore from Backup...", command=self.do_restore).pack(
            side="left", padx=8, pady=8)
        ttk.Button(data, text="Restore Deleted Data (latest safety backup)",
                   command=self.do_restore_deleted).pack(side="left", padx=8, pady=8)

        # Direct navigation to the other applications in the shared launcher.
        nav = ttk.LabelFrame(self, text="Other Applications")
        nav.pack(fill="x", padx=10, pady=(0, 8))
        ttk.Button(nav, text="Half Margin", command=lambda: self._leave("hmm")).pack(
            side="left", padx=8, pady=8)
        ttk.Button(nav, text="Exit Application", command=self._confirm_exit).pack(
            side="right", padx=8, pady=8)
        ttk.Button(nav, text="Back to Main Menu", command=lambda: self._leave("main")).pack(
            side="right", padx=8, pady=8)

    def _sync_called_button(self):
        """'Update PB Called Date' is enabled only from 1 July to 14 July following the FY;
        at any other time it is disabled."""
        try:
            on = pbnr.called_update_open(self._fy())
        except pbnr.PbnrError:
            on = False
        self.btn_called.state(["!disabled"] if on else ["disabled"])

    def update_called_dates(self):
        fy = self._fy()
        try:
            pbnr.fy_start_year(fy)
            if not pbnr.called_update_open(fy):
                self._warn(f"PB Called Date can be updated for FY {fy} only from "
                           f"{fmt_date(pbnr.called_update_opens(fy))} to "
                           f"{fmt_date(pbnr.called_update_closes(fy))}.")
                self._sync_called_button()
                return
            n = len(pbnr.list_rows(self.con, fy, "notcalled"))
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        if not n:
            messagebox.showinfo("PB Called Date", f"Every passbook of FY {fy} is already called "
                                "or received.", parent=self)
            return
        if not messagebox.askyesno(
                "PB Called Date", f"Record today ({pbnr.today().strftime('%d-%m-%Y')}) as the PB "
                f"Called Date for {n} passbook(s) of FY {fy} that are neither called nor received?",
                parent=self):
            return
        try:
            done = pbnr.update_called_for_ledger(self.con, fy)
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        except Exception as exc:
            self.con.rollback()
            messagebox.showerror("PBNR", f"Could not save: {exc}", parent=self)
            return
        self.status.set(f" PB Called Date recorded for {done} passbook(s) of FY {fy}.")
        messagebox.showinfo("PB Called Date", f"PB Called Date recorded for {done} passbook(s).",
                            parent=self)

    # ---- helpers ---------------------------------------------------------------
    def _fy(self):
        return self.v_fy.get().strip()

    def _warn(self, message, title="PBNR"):
        messagebox.showwarning(title, message, parent=self)

    def _ready_for_next(self):
        self.ent_acct.focus_set()
        self.ent_acct.select_range(0, "end")

    def _need_account(self):
        acct = self.v_acct.get().strip()
        if not acct:
            self._warn("Enter the account number first.")
            self.ent_acct.focus_set()
            return None
        try:
            pbnr.fy_start_year(self._fy())
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return None
        return acct

    def _act(self, func, *args, **kwargs):
        """Run one activity for the typed account. Returns the updated row, or None after
        showing the reason."""
        acct = self._need_account()
        if not acct:
            return None
        try:
            row = func(self.con, acct, self._fy(), *args, **kwargs)
        except pbnr.PbnrError as exc:
            self.con.rollback()
            self._warn(str(exc))
            return None
        except Exception as exc:                      # database / unexpected
            self.con.rollback()
            messagebox.showerror("PBNR", f"Could not save: {exc}", parent=self)
            return None
        return row

    def _after(self, message):
        self.fetch(quiet=True)
        self.v_msg.set(message)
        self.status.set(" " + message)
        self._ready_for_next()

    def _clear_panel(self):
        for var in self.show.values():
            var.set("")
        for var in self.fy_vars.values():
            var.set("")
        self.v_posted.set("")
        self.v_msg.set("")

    def refresh(self):
        fy = self._fy()
        try:
            pbnr.fy_start_year(fy)
        except pbnr.PbnrError:
            self.status.set(" Enter the interest year like 2025-26.")
            return
        self.cb_fy.configure(values=sorted(set(pbnr.fy_choices(self.con)) | {fy}, reverse=True))
        self._sync_called_button()
        start, end = pbnr.receipt_window(fy)
        self.v_window.set(f"Passbooks normally received {fmt_date(start)} to {fmt_date(end)}")
        note = "" if hmv.index_count(self.con) else \
            " - the central master is empty: upload it from the Main Menu"
        self.status.set(" Ready" + note)
        if self.v_acct.get().strip():
            self.fetch(quiet=True)

    # ---- the account screen ----------------------------------------------------
    def fetch(self, quiet=False):
        acct = self.v_acct.get().strip()
        if not acct:
            if not quiet:
                self._warn("Enter the account number first.")
            return
        fy = self._fy()
        look = pbnr.fy_lookup(self.con, acct)
        self._clear_panel()
        central = look["central"]
        if central is not None:             # show what the central master knows, joined or not
            self.show["name"].set(central["name"] or "")
            self.show["scheme"].set(central["scheme"] or "")
            self.show["bo_name"].set(central["bo_name"] or "")
        joined = look["joined"]
        bal = joined if joined is not None else look.get("balance_row")
        if bal is None:                      # nothing at all to show
            message = pbnr.missing_message(acct, look)
            self.v_msg.set(message)
            if not quiet:
                self._warn(message, "Not found")
            return
        scheme = joined["scheme"] if joined is not None else (central["scheme"] if central else "")
        if not pbnr.is_allowed_scheme(scheme):
            message = (f"Scheme '{scheme or 'blank'}' - interest addition is only for "
                       "SB and SSA accounts.")
            self.v_msg.set(message)
            if not quiet:
                self._warn(message)
            return
        # the balance is shown whether or not the account is in table FY
        self.show["balance"].set(
            f"{bal['balance']:,.2f}  |  HBR report date: "
            f"{fmt_date(bal['report_date']) if bal['report_date'] else 'Not available'}"
        )
        if joined is None:                   # not in FY table: no interest figures, say why
            self.v_msg.set(pbnr.missing_message(acct, look))
        else:
            for fy_name, amount in pbnr.fy_amounts(joined):
                self.fy_vars[fy_name].set("" if amount is None else f"{amount:,.2f}")
        try:
            row = pbnr.get_row(self.con, acct, fy)
        except pbnr.PbnrError:
            row = None
        if row is not None and row["int_added_date"]:
            self.v_posted.set(f"Int Added (FY {fy}): {fmt_date(row['int_added_date'])} - locked")
        else:
            self.v_posted.set(f"Int Added (FY {fy}): not yet")

    def do_post(self):
        acct = self._need_account()
        if not acct:
            return
        fy = self._fy()
        look = pbnr.fy_lookup(self.con, acct)
        if look["joined"] is None:
            self._warn(pbnr.missing_message(acct, look), "Not found")
            return
        joined = look["joined"]
        try:
            row = pbnr.get_row(self.con, acct, fy)
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        if row is not None and row["int_added_date"]:
            self._warn(f"Interest was already added on {fmt_date(row['int_added_date'])}.\n"
                       "It cannot be posted or edited a second time.", "Already Posted")
            self.fetch(quiet=True)
            return
        amount = joined[pbnr.fy_column(fy)] if fy in pbnr.FY_LIST else None
        lines = [f"Account {joined['account_number']} - {joined['name'] or ''}",
                 f"Interest year FY {fy}: " + ("no amount uploaded" if amount is None
                                               else f"{amount:,.2f}"),
                 f"Balance: {joined['balance']:,.2f}",
                 f"Int Added will be today's date ({pbnr.today().strftime('%d-%m-%Y')}).", "",
                 "Once posted, it cannot be changed a second time.", "Post the interest?"]
        if not messagebox.askyesno("Confirm Interest Posted", "\n".join(lines), parent=self):
            return
        row = self._act(pbnr.post_interest_today)
        if row:
            self._after(f"Interest posted on {fmt_date(row['int_added_date'])} - "
                        f"{row['account_no']}. Ready for the next account.")

    # ---- Records menu ------------------------------------------------------------
    def _ask_date(self, title):
        value = simpledialog.askstring(title, "Date (dd-mm-yyyy):",
                                       initialvalue=pbnr.today().strftime("%d-%m-%Y"),
                                       parent=self)
        return value

    def pb_step(self, kind):
        acct = self._need_account()
        if not acct:
            return
        title = {"called": "PB Called", "received": "PB Received",
                 "returned": "PB Returned to BO"}[kind]
        on = self._ask_date(title)
        if on is None:
            return
        if kind == "received":
            iso = parse_date(on)
            warning = pbnr.window_warning(self._fy(), iso) if iso else ""
            if warning and not messagebox.askyesno(
                    "Outside the receipt period", warning + "\n\nRecord it anyway?",
                    parent=self, icon="warning"):
                return
            row = self._act(pbnr.mark_received, on)
        elif kind == "called":
            row = self._act(pbnr.mark_called, on)
        else:
            rl = simpledialog.askstring(title, "RL number (may be left empty):", parent=self)
            if rl is None:
                return
            pm = simpledialog.askstring(title, "Initial of PM:",
                                        initialvalue=pbnr.get_pm_initial(self.con), parent=self)
            if pm is None:
                return
            row = self._act(pbnr.mark_returned, on, rl, pm)
            if row and pm.strip():
                pbnr.save_pm_initial(self.con, pm)
        if row:
            self._after(f"{title} recorded - {row['account_no']}.")

    def edit_remarks(self):
        acct = self._need_account()
        if not acct:
            return
        try:
            current = pbnr.get_row(self.con, acct, self._fy())
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        text = simpledialog.askstring("Remarks", f"Remarks for account {acct} (FY {self._fy()}):",
                                      initialvalue=(current["remarks"] if current else "") or "",
                                      parent=self)
        if text is None:
            return
        row = self._act(pbnr.save_remarks, text)
        if row:
            self._after(f"Remarks saved - {row['account_no']}.")

    def clear_step(self, which):
        acct = self._need_account()
        if not acct:
            return
        label = pbnr.DATE_FIELDS[which][1]
        if not messagebox.askyesno("Clear a step", f"Clear '{label}' for account {acct} "
                                   f"(FY {self._fy()})?", parent=self, icon="warning"):
            return
        if which == "int_added":
            value = simpledialog.askstring("Password required",
                                           "Enter the passcode to reverse an Int Added date:",
                                           show="*", parent=self)
            if value is None:
                return
            if not access_import.verify_unlock_passcode(value):
                messagebox.showerror("Incorrect passcode",
                                     "The passcode is incorrect. Nothing was changed.", parent=self)
                return
        row = self._act(pbnr.clear_date, which)
        if row:
            self._after(f"'{label}' cleared - {row['account_no']}.")

    def enter_rl(self):
        fy = self._fy()
        try:
            pbnr.fy_start_year(fy)
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        waiting = [r for r in pbnr.list_rows(self.con, fy, "returned")
                   if not (r["rl_number"] or "").strip()]
        if not waiting:
            messagebox.showinfo("RL number", f"No returned passbook of FY {fy} is waiting for an "
                                "RL number.", parent=self)
            return
        rl = simpledialog.askstring("RL number", f"{len(waiting)} returned passbook(s) of FY {fy} "
                                    "have no RL number.\n\nEnter the RL number they were sent under:",
                                    parent=self)
        if rl is None:
            return
        pm = simpledialog.askstring("Initial of PM", "Initial of PM:",
                                    initialvalue=pbnr.get_pm_initial(self.con), parent=self)
        if pm is None:
            return
        try:
            n = pbnr.set_rl_number(self.con, fy, rl, pm)
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        if pm.strip():
            pbnr.save_pm_initial(self.con, pm)
        messagebox.showinfo("RL number", f"RL number {rl.strip()} written on {n} passbook(s).",
                            parent=self)

    def sync(self):
        n = pbnr.sync_from_central(self.con)
        messagebox.showinfo("Central master", f"DLT, BO name and scheme refreshed on {n} entries "
                            "whose interest is not yet added.", parent=self)

    # ---- Tools menu: the two text uploads ---------------------------------------------
    def update_balances(self):
        fy = self._fy()
        try:
            pbnr.fy_start_year(fy)
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        path = filedialog.askopenfilename(
            title="Select the balance file (Finacle Balancing Report or Account No and Balance)",
            filetypes=[("Text / CSV / Excel", ("*.txt", "*.csv", "*.dat", "*.xls", "*.xlsx",
                                               "*.xlsm", "*.ods")), ("All files", "*.*")],
            parent=self)
        if not path:
            return
        ans = messagebox.askyesnocancel(
            "Update Balance",
            f"Interest year FY {fy}.\n\n"
            "The balances of the SB / SSA accounts of this file replace the uploaded balance "
            "(table BalanceText). On the PBNR entries the balance is written only where "
            "Int Added Date is empty.\n\n"
            "Also add the SB / SSA accounts of the file that are not in the PBNR list yet?\n\n"
            "Yes - add them\nNo - update the existing entries only", parent=self)
        if ans is None:
            return
        try:
            if self.con.execute("SELECT 1 FROM AddInt LIMIT 1").fetchone():
                backup.backup_db(self.con, tag="BeforePBNRBalance")
            res = pbnr.import_balances(self.con, Path(path), fy, add_missing=bool(ans))
        except Exception as exc:
            self.con.rollback()
            messagebox.showerror("Update Balance failed", str(exc), parent=self)
            return
        self.refresh()
        lines = [f"File: {res.file_name}" + ("  (Balancing Report)" if res.report_format else ""),
                 f"SB / SSA accounts read from the file: {res.found}"]
        if res.report_date:
            lines.append(f"Report date: {fmt_date(res.report_date)}")
        if res.other_scheme:
            lines.append(f"Other schemes ignored (RD, TD, MIS, GL heads ...): {res.other_scheme}")
        lines += ["", f"Accounts now in the uploaded balance (BalanceText): {res.snapshot}",
                  f"PBNR entries - balance updated: {res.updated}"]
        if ans:
            lines.append(f"PBNR entries - new: {res.added}")
        else:
            lines.append(f"Not in the PBNR list (not added): {res.not_in_addint}")
        lines.append(f"Skipped - interest already added: {res.locked}")
        if res.not_in_central:
            lines.append(f"Not in the central master: {len(res.not_in_central)} "
                         f"(e.g. {', '.join(res.not_in_central[:3])})")
        if res.not_allowed:
            lines.append(f"Not SB / SSA scheme: {len(res.not_allowed)} "
                         f"(e.g. {', '.join(res.not_allowed[:3])})")
        if res.problems:
            lines += ["", "Notes:"] + res.problems[:8]
        messagebox.showinfo("Balance updated", "\n".join(lines), parent=self)

    def upload_interest(self):
        path = filedialog.askopenfilename(
            title='Select the text file whose rows carry the remark "Consolidated"',
            filetypes=[("Text / CSV / Excel", ("*.txt", "*.csv", "*.dat", "*.xls", "*.xlsx",
                                               "*.xlsm", "*.ods")), ("All files", "*.*")],
            parent=self)
        if not path:
            return
        if not messagebox.askyesno(
                "Interest Upload",
                'Every row whose remark holds "Consolidated" is read: its amount goes into the '
                "column of the financial year of the row's date (2022-23 to 2029-30) of table FY.\n\n"
                "Amounts already in those columns for the accounts of this file are replaced. "
                "Uploading the same file again changes nothing.\n\nContinue?", parent=self):
            return
        try:
            backup.backup_db(self.con, tag="BeforePBNRInterest")
            res = pbnr.import_interest(self.con, Path(path))
        except Exception as exc:
            self.con.rollback()
            messagebox.showerror("Interest Upload failed", str(exc), parent=self)
            return
        self.refresh()
        lines = [f"File: {res.file_name}", f'Rows with "Consolidated": {res.rows}', "",
                 f"Accounts written to table FY: {res.accounts}",
                 f"Amounts written (account x year): {res.cells}"]
        for fy in pbnr.FY_LIST:
            if fy in res.by_fy:
                lines.append(f"    FY {fy}: {res.by_fy[fy]} accounts")
        if res.out_of_range:
            lines.append(f"Dated outside 2022-23 to 2029-30 (skipped): {res.out_of_range}")
        if res.not_in_central:
            lines.append(f"Not in the central master (skipped): {len(res.not_in_central)} "
                         f"(e.g. {', '.join(res.not_in_central[:3])})")
        if res.not_allowed:
            lines.append(f"Not SB / SSA scheme (skipped): {len(res.not_allowed)} "
                         f"(e.g. {', '.join(res.not_allowed[:3])})")
        if res.problems:
            lines += ["", "Notes:"] + res.problems[:8]
        messagebox.showinfo("Interest uploaded", "\n".join(lines), parent=self)

    # ---- reports -------------------------------------------------------------------------------
    def _ask_return_date(self, title, fy):
        """(cancelled, ISO date or None). An empty answer means every date of the year."""
        value = simpledialog.askstring(
            title, f"Date the passbooks were returned to the BO (dd-mm-yyyy).\n"
            f"Only that date's list is made. Leave empty for every date of FY {fy}.",
            initialvalue=pbnr.today().strftime("%d-%m-%Y"), parent=self)
        if value is None:
            return True, None
        if not value.strip():
            return False, None
        iso = parse_date(value)
        if not iso:
            self._warn("Enter the date as dd-mm-yyyy.", title)
            return True, None
        return False, iso

    def report(self, kind):
        fy = self._fy()
        title = pbnr_reports.REPORTS[kind][0]
        on_date = None
        if kind == "returned":
            cancelled, on_date = self._ask_return_date(title, fy)
            if cancelled:
                return
        try:
            pbnr.fy_start_year(fy)
            if kind in ("topic79_register", "topic80_register", "bpm_account_list"):
                out = pbnr_reports.build(self.con, kind, fy, [])
                self.status.set(f"{title} saved: {out}")
                try:
                    open_path(out)
                except Exception:
                    messagebox.showinfo(title, f"The report was saved here:\n{out}", parent=self)
                return
            rows = pbnr_reports.rows_for(self.con, kind, fy, on_date=on_date)
        except pbnr.PbnrError as exc:
            self._warn(str(exc))
            return
        if not rows:
            messagebox.showinfo(title, f"No entries for FY {fy}"
                                + (f" returned on {fmt_date(on_date)}" if on_date else "") + ".",
                                parent=self)
            return
        try:
            out = pbnr_reports.build(self.con, kind, fy, rows, on_date=on_date)
        except Exception as exc:
            messagebox.showerror("Report failed", str(exc), parent=self)
            return
        outs = list(out) if isinstance(out, (list, tuple)) else [out]
        self.status.set(f" {title} saved: " + "; ".join(str(o) for o in outs))
        for path in outs:
            try:
                open_path(path)
            except Exception:
                messagebox.showinfo(title, f"The report was saved here:\n{path}", parent=self)
        if kind == "call_list" and messagebox.askyesno(
                "PB Called Date", f"Record today ({pbnr.today().strftime('%d-%m-%Y')}) as the "
                f"PB Called Date for these {len(rows)} account(s)?", parent=self):
            try:
                n = pbnr.mark_called_bulk(self.con, [r["id"] for r in rows],
                                          pbnr.today().strftime("%d-%m-%Y"))
            except pbnr.PbnrError as exc:
                self._warn(str(exc))
                return
            messagebox.showinfo("PB Called Date", f"PB Called Date recorded for {n} account(s).",
                                parent=self)

    def open_reports(self):
        from . import paths
        try:
            open_path(paths.reports_dir())
        except Exception:
            messagebox.showinfo("Folder", f"The folder is:\n{paths.reports_dir()}")

    # ---- misc ----------------------------------------------------------------------------------------
    def do_backup(self):
        try:
            out = backup.backup_db(self.con)
            messagebox.showinfo("Backup", f"Backup saved:\n{out}", parent=self)
        except Exception as exc:
            messagebox.showerror("Backup failed", str(exc), parent=self)

    def _reload_after_data_change(self):
        pbnr.sync_from_central(self.con)
        self._clear_panel()
        self.refresh()

    def do_restore(self):
        from . import paths
        path = filedialog.askopenfilename(
            title="Choose a backup to restore", initialdir=str(paths.backup_dir()),
            filetypes=[("Backups", "*.db")], parent=self)
        if not path:
            return
        if not messagebox.askyesno(
                "Restore", "This replaces ALL current data with the backup.\n"
                           "(A safety copy of the current data is made first.)\n\nContinue?",
                parent=self, icon="warning", default="no"):
            return
        try:
            safety = backup.restore_db(self.con, path)
        except Exception as exc:
            messagebox.showerror("Restore failed", str(exc), parent=self)
            return
        messagebox.showinfo("Restore complete", f"Restored.\nPrevious data saved as:\n{safety}",
                            parent=self)
        self._reload_after_data_change()

    def do_restore_deleted(self):
        """Bring back the data removed by 'Delete FY table data' or 'Reset': the newest
        safety backup that was saved just before such a delete."""
        from . import paths
        folder = paths.backup_dir()
        found = [p for p in folder.glob("*.db")
                 if "BeforeFYDelete" in p.name or "BeforeResetExceptFY" in p.name]
        if not found:
            messagebox.showinfo("Restore deleted data",
                                "No safety backup of deleted PBNR data was found.\n"
                                "Use 'Restore from Backup...' to choose a backup file.",
                                parent=self)
            return
        latest = max(found, key=lambda p: p.stat().st_mtime)
        if not messagebox.askyesno(
                "Restore deleted data",
                f"Restore the data from this safety backup?\n\n{latest.name}\n\n"
                "This replaces ALL current data with the backup.\n"
                "(A safety copy of the current data is made first.)",
                parent=self, icon="warning", default="no"):
            return
        try:
            safety = backup.restore_db(self.con, latest, keep_signatures=True)
        except Exception as exc:
            messagebox.showerror("Restore failed", str(exc), parent=self)
            return
        messagebox.showinfo("Restore complete", f"Restored.\nPrevious data saved as:\n{safety}",
                            parent=self)
        self._reload_after_data_change()

    def delete_fy_data(self):
        n = pbnr.fy_table_count(self.con)
        if not n:
            messagebox.showinfo("Delete FY table data", "Table FY is already empty.", parent=self)
            return
        if not messagebox.askyesno(
                "Delete FY table data",
                f"This deletes all {n} row(s) of the FY (interest by financial year) table.\n\n"
                "A backup of the whole database is saved first (File > Restore from backup "
                "brings the data back).\n\nContinue?", parent=self, icon="warning",
                default="no"):
            return
        if not security.ask_delete_passcode(self, "delete the FY table data"):
            return
        try:
            deleted, saved = pbnr.delete_fy_table_data(self.con)
        except Exception as exc:
            self.con.rollback()
            messagebox.showerror("Delete failed", str(exc), parent=self)
            return
        self.status.set(f" FY table data deleted ({deleted} rows). Backup: {saved}")
        messagebox.showinfo("Delete FY table data",
                            f"{deleted} row(s) deleted from the FY table.\n\n"
                            f"Restorable backup saved:\n{saved}", parent=self)
        self._reload_after_data_change()

    def reset_all(self):
        if not messagebox.askyesno(
                "Reset all data",
                "This deletes the data of EVERY table except the FY table:\n"
                "  - the central master (account index), balances and all PBNR entries\n"
                "  - Half Margin Memo records, signatures and office settings\n\n"
                "The FY (interest by financial year) table is kept.\n"
                "A backup of the whole database is saved first (File > Restore from backup).\n\n"
                "Continue?", parent=self, icon="warning", default="no"):
            return
        value = simpledialog.askstring("Password required", "Enter the passcode to reset all data:",
                                       show="*", parent=self)
        if value is None:
            return
        try:
            removed, saved = pbnr.reset_all_except_fy(self.con, value)
        except pbnr.PbnrError as exc:
            messagebox.showerror("Incorrect passcode", str(exc), parent=self)
            return
        except Exception as exc:
            self.con.rollback()
            messagebox.showerror("Reset failed", str(exc), parent=self)
            return
        total = sum(removed.values())
        self.status.set(f" Reset complete - {total} row(s) removed (FY table kept). Backup: {saved}")
        messagebox.showinfo("Reset all data",
                            f"All table data except the FY table is deleted ({total} rows).\n\n"
                            f"Restorable backup saved:\n{saved}", parent=self)
        self._reload_after_data_change()

    def show_help(self):
        messagebox.showinfo("How To Do", HELP_TEXT, parent=self)

    def _leave(self, where):
        self.next_module = where
        self._quit()

    def _confirm_exit(self):
        """Terminate the complete application after explicit confirmation."""
        if messagebox.askyesno("Exit Application", "Do you want to terminate the application?",
                               parent=self):
            self.next_module = None
            self._quit()

    def _quit(self):
        try:
            self.con.close()
        finally:
            self.destroy()
