"""Main menu: one window with a button for each tool, and the loop that moves between them.

    Half Margin Memo Generator              -> app.hmv_ui.HmvWindow
    PBNR Interest Addition                  -> app.pbnr_ui.PbnrWindow

Every tool window has "Back to Main Menu" in its File menu. It sets ``next_module`` on the
window; closing the window with the X button leaves the program."""
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import backup, branding, db, hmv
from .utils import fmt_date
from .widgets import NAVY, RED, build_header, set_icon

# key, card title, what it does, accent colour, drawn icon, card number
MODULES = (
    ("hmm", "Half Margin\nVerification",
     "Process BO withdrawal text, print half margin memos, keep the register and send "
     "reminders.", RED, "memo"),
    ("pbnr", "PBNR\nInterest Addition",
     "Passbook call / receipt, balance from text file and interest addition for SB and "
     "SSA accounts.", "#1B7F6B", "book"),
)
CARD_BG, CARD_HOVER = "#ffffff", "#f1f5fb"
PAGE_BG = "#eef1f6"


def _draw_icon(cv, kind, colour):
    """Small line icons drawn on a 64x64 canvas (no image files needed)."""
    cv.delete("all")
    cv.create_oval(2, 2, 62, 62, fill=colour, outline="")
    w = "white"
    if kind == "memo":
        cv.create_rectangle(14, 16, 50, 48, outline=w, width=2)
        cv.create_line(32, 16, 32, 48, fill=w, width=2)
        cv.create_line(18, 24, 28, 24, fill=w, width=2)
        cv.create_line(36, 24, 46, 24, fill=w, width=2)
        cv.create_line(36, 32, 46, 32, fill=w, width=2)
    else:  # book
        cv.create_rectangle(17, 14, 47, 50, outline=w, width=2)
        cv.create_line(23, 14, 23, 50, fill=w, width=2)
        cv.create_text(36, 32, text="Rs", fill=w, font=("Segoe UI", 9, "bold"))


class MainMenu(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(branding.TOOL_NAME)
        self.geometry("1000x700")
        self.minsize(900, 640)
        self.configure(bg=PAGE_BG)
        self.choice = None
        set_icon(self)
        build_header(self, branding.TOOL_TITLE, "Main Menu - choose a tool")
        self._build_menu()

        # bottom bar: developer line, About and Exit
        bar = tk.Frame(self, bg="white")
        bar.pack(side="bottom", fill="x")
        tk.Frame(bar, bg="#d5dae3", height=1).pack(fill="x")
        tk.Label(bar, text=branding.footer_line(), fg="#555", bg="white", anchor="w",
                 font=("Segoe UI", 9)).pack(side="left", padx=10, pady=6)
        tk.Button(bar, text="Exit Application", font=("Segoe UI", 9, "bold"), fg="white",
                  bg="#6b7280", activebackground=RED, activeforeground="white",
                  relief="flat", cursor="hand2", padx=12, pady=3,
                  command=self._exit_app).pack(side="right", padx=10, pady=5)
        tk.Button(bar, text="About / Developer", font=("Segoe UI", 9), fg=NAVY, bg="white",
                  relief="flat", cursor="hand2", padx=8, pady=3,
                  command=self.show_about).pack(side="right", pady=5)

        body = tk.Frame(self, bg=PAGE_BG)
        body.pack(fill="both", expand=True, padx=30, pady=(14, 8))

        # ---- status chips (what data is loaded) ----
        self.chips = tk.Frame(body, bg=PAGE_BG)
        self.chips.pack(fill="x")
        self.chip_vars = {}
        for key, label in (("index", "HMV account index"),
                           ("index_date", "Index last updated on"),
                           ("txn_date", "Last memo TransDate")):
            chip = tk.Frame(self.chips, bg="white", highlightbackground="#d5dae3",
                            highlightthickness=1)
            chip.pack(side="left", padx=(0, 10), ipadx=10, ipady=3)
            var = tk.StringVar(value="-")
            self.chip_vars[key] = var
            tk.Label(chip, textvariable=var, bg="white", fg=NAVY,
                     font=("Segoe UI", 15, "bold")).pack(anchor="w", padx=6)
            tk.Label(chip, text=label, bg="white", fg="#555",
                     font=("Segoe UI", 9)).pack(anchor="w", padx=6)

        # ---- step 1: upload ----
        up = tk.Frame(body, bg="white", highlightbackground="#d5dae3", highlightthickness=1)
        up.pack(fill="x", pady=(12, 10))
        tk.Label(up, text="STEP 1", bg=NAVY, fg="white", font=("Segoe UI", 9, "bold"),
                 padx=10, pady=14).pack(side="left", fill="y")
        txt = tk.Frame(up, bg="white")
        txt.pack(side="left", padx=14, pady=8, fill="x", expand=True)
        tk.Label(txt, text="Load the account master (Excel)", bg="white", fg=NAVY,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w")
        tk.Label(txt, text="One upload serves HMV and PBNR - no separate import inside the tools.", bg="white", fg="#555",
                 font=("Segoe UI", 9), wraplength=560, justify="left").pack(anchor="w")
        tk.Button(up, text="Upload Shared Excel", font=("Segoe UI", 10, "bold"),
                  fg="white", bg=RED, activebackground=NAVY, activeforeground="white",
                  relief="flat", cursor="hand2", padx=16, pady=7,
                  command=self.import_excel_for_selected).pack(side="right", padx=14, pady=10)

        # ---- step 2: tool cards ----
        head = tk.Frame(body, bg=PAGE_BG)
        head.pack(fill="x", pady=(2, 6))
        tk.Label(head, text="STEP 2", bg=RED, fg="white", font=("Segoe UI", 9, "bold"),
                 padx=8, pady=2).pack(side="left")
        tk.Label(head, text="  Choose a tool", bg=PAGE_BG, fg=NAVY,
                 font=("Segoe UI", 12, "bold")).pack(side="left")
        cards = tk.Frame(body, bg=PAGE_BG)
        cards.pack(fill="both", expand=True)
        for col, (key, title, text, colour, icon) in enumerate(MODULES):
            cards.columnconfigure(col, weight=1, uniform="card")
            self._card(cards, col, key, title, text, colour, icon)
        cards.rowconfigure(0, weight=1)

        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.after(150, self.refresh_counts)      # the menu appears first, the counts follow

    def _card(self, parent, col, key, title, text, colour, icon):
        outer = tk.Frame(parent, bg=colour)             # coloured top accent
        outer.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else 8, 0))
        tk.Frame(outer, bg=colour, height=6).pack(fill="x")
        card = tk.Frame(outer, bg=CARD_BG, highlightbackground="#d5dae3", highlightthickness=1,
                        cursor="hand2")
        card.pack(fill="both", expand=True)
        cv = tk.Canvas(card, width=64, height=64, bg=CARD_BG, highlightthickness=0)
        cv.pack(pady=(18, 6))
        _draw_icon(cv, icon, colour)
        lbl_t = tk.Label(card, text=title, bg=CARD_BG, fg=NAVY, font=("Segoe UI", 14, "bold"),
                         justify="center")
        lbl_t.pack(padx=10)
        lbl_d = tk.Label(card, text=text, bg=CARD_BG, fg="#444", font=("Segoe UI", 10),
                         wraplength=230, justify="center")
        lbl_d.pack(padx=14, pady=(8, 10), expand=True)
        btn = tk.Button(card, text="Open  \u203a", font=("Segoe UI", 11, "bold"), fg="white",
                        bg=colour, activebackground=colour, activeforeground="white",
                        relief="flat", cursor="hand2", padx=22, pady=6,
                        command=lambda k=key: self.pick(k))
        btn.pack(pady=(0, 18))
        widgets = (card, cv, lbl_t, lbl_d)

        def enter(_e=None):
            for w in widgets:
                w.configure(bg=CARD_HOVER)
            card.configure(highlightbackground=colour)

        def leave(_e=None):
            for w in widgets:
                w.configure(bg=CARD_BG)
            card.configure(highlightbackground="#d5dae3")

        for w in widgets + (btn,):
            w.bind("<Enter>", enter)
            w.bind("<Leave>", leave)
        for w in widgets:
            w.bind("<Button-1>", lambda _e, k=key: self.pick(k))

    def refresh_counts(self):
        """Fill the status chips; a blank database shows 0 and '-'."""
        vals = {"index": "0", "index_date": "-", "txn_date": "-"}
        con = None
        try:
            con = db.connect()
            vals["index"] = f"{hmv.index_count(con):,}"
            updated, last_txn = hmv.data_dates(con)
            vals["index_date"] = fmt_date(updated) or "-"
            vals["txn_date"] = fmt_date(last_txn) or "-"
        except Exception:
            pass
        finally:
            if con is not None:
                con.close()
        for key, var in self.chip_vars.items():
            var.set(vals[key])

    def show_about(self):
        messagebox.showinfo("About / Developer", branding.developer_note_text(), parent=self)

    def _exit_app(self):
        if messagebox.askyesno("Exit Application", "Do you want to close the application?",
                               parent=self):
            self.choice = None
            self.destroy()

    def _build_menu(self):
        bar = tk.Menu(self)
        data = tk.Menu(bar, tearoff=0)
        data.add_command(label="Upload Excel / CSV for selected application...",
                         command=self.import_excel_for_selected)
        data.add_separator()
        data.add_command(label="Exit", command=self._exit_app)
        bar.add_cascade(label="Main Data Upload", menu=data)
        h = tk.Menu(bar, tearoff=0)
        h.add_command(label="About / Developer", command=self.show_about)
        bar.add_cascade(label="Help", menu=h)
        self.config(menu=bar)

    def import_excel_for_selected(self):
        """Import the account master file used by HMV and PBNR (`hmv_index`: every
        status, plus the date of last transaction)."""
        path = filedialog.askopenfilename(
            title="Select the shared account master Excel / CSV file",
            filetypes=[("Excel / CSV files", ("*.xls", "*.xlsx", "*.xlsm", "*.xlsb",
                                                "*.xltx", "*.xltm", "*.ods", "*.csv",
                                                "*.txt", "*.xml", "*.htm", "*.html")),
                       ("All files", "*.*")], parent=self)
        if not path:
            return

        con = None
        try:
            con = db.connect()
            # One safety copy before the account list is changed.
            if hmv.index_count(con):
                backup.backup_db(con, tag="BeforeSharedAccountMasterImport")
            result = hmv.import_index_file(con, path)
            message = (
                f"Account master updated from: {Path(path).name}\n\n"
                f"Account index: {result.added} added, {result.updated} updated, "
                f"{result.skipped} skipped.\n\n"
                "The data is now available in Half Margin Verification and PBNR."
            )
            if result.problems:
                message += "\n\nNotes:\n" + "\n".join(result.problems[:10])
            messagebox.showinfo("Shared account upload complete", message, parent=self)
            self.refresh_counts()
        except Exception as exc:
            if con is not None:
                con.rollback()
            messagebox.showerror("Shared upload failed", str(exc), parent=self)
        finally:
            if con is not None:
                con.close()

    def pick(self, key):
        self.choice = key
        self.destroy()


def _run_window(cls):
    win = cls()
    win.mainloop()
    return getattr(win, "next_module", None)


def run():
    """Show the main menu, open the chosen tool, come back when the tool asks for the menu."""
    nxt = "main"
    while nxt:
        if nxt == "main":
            menu = MainMenu()
            menu.mainloop()
            nxt = menu.choice
        elif nxt == "hmm":
            from .hmv_ui import HmvWindow
            nxt = _run_window(HmvWindow)
        elif nxt == "pbnr":
            from .pbnr_ui import PbnrWindow
            nxt = _run_window(PbnrWindow)
        else:
            break
