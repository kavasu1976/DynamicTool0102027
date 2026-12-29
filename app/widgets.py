"""Pieces shared by the main menu and the tool windows."""
import os
import subprocess
import sys
import tkinter as tk

from . import branding

RED = "#B22A22"
NAVY = "#1F3A5F"


def open_path(path):
    """Open a report or folder with the program registered for it."""
    if os.name == "nt":
        os.startfile(str(path))                    # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def set_icon(win):
    try:
        win._icon = tk.PhotoImage(data=branding.photo_data("icon"))
        win.iconphoto(True, win._icon)
    except Exception:
        pass


def build_header(win, title, tagline, version_label=None):
    """Logo on the left, title in the middle, version + India Post symbol on the right
    (the header of every tool window)."""
    hdr = tk.Frame(win, bg="white")
    hdr.pack(fill="x")
    win._logo = tk.PhotoImage(data=branding.photo_data("kavasu"))
    win._post = tk.PhotoImage(data=branding.photo_data("indiapost"))
    tk.Label(hdr, image=win._logo, bg="white").pack(side="left", padx=(12, 8), pady=4)
    right = tk.Frame(hdr, bg="white")
    right.pack(side="right", padx=(8, 14), pady=4)
    tk.Label(right, text=version_label or branding.VERSION_LABEL, font=("Segoe UI", 10, "bold"),
             fg=NAVY, bg="white", anchor="center").pack(fill="x")
    tk.Label(right, image=win._post, bg="white").pack()
    mid = tk.Frame(hdr, bg="white")
    mid.pack(side="left", fill="x", expand=True)
    tk.Label(mid, text=title, font=("Segoe UI", 17, "bold"), fg=NAVY, bg="white",
             anchor="center", justify="center").pack(fill="x", pady=(14, 0))
    tk.Label(mid, text=tagline, font=("Segoe UI", 11), fg=RED, bg="white",
             anchor="center", justify="center").pack(fill="x")
    tk.Frame(win, bg=RED, height=3).pack(fill="x")


def nav_bar(win, back_cb, exit_cb, back_text="Back to Main Menu", exit_text="Exit Application"):
    """Bottom bar with big clickable buttons: Back to Main Menu (left) and Exit (right).
    Pack it after the status bar so it sits just above it."""
    bar = tk.Frame(win, bg="#eef1f6")
    bar.pack(side="bottom", fill="x")
    tk.Frame(bar, bg="#d5dae3", height=1).pack(fill="x")
    inner = tk.Frame(bar, bg="#eef1f6")
    inner.pack(fill="x", padx=10, pady=6)
    tk.Button(inner, text="\u2039  " + back_text, font=("Segoe UI", 10, "bold"), fg="white",
              bg=NAVY, activebackground="#2d527f", activeforeground="white", relief="flat",
              cursor="hand2", padx=16, pady=5, command=back_cb).pack(side="left")
    tk.Button(inner, text=exit_text, font=("Segoe UI", 10, "bold"), fg="white", bg=RED,
              activebackground="#8d1f19", activeforeground="white", relief="flat",
              cursor="hand2", padx=16, pady=5, command=exit_cb).pack(side="right")
    return bar
