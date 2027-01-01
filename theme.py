"""
theme.py
A small, self-contained dark theme (deep maroon + gold) applied once at
startup. Kept separate from the app logic so the look can be tweaked
without touching any functional code.
"""

import tkinter as tk
from tkinter import ttk

BG = "#241010"          # window background — deep maroon-black
BG_PANEL = "#331414"     # card / labelframe background, one shade up
BG_INPUT = "#3c1a1a"     # entry/combobox/text field background
GOLD = "#d4af37"         # primary accent
GOLD_DIM = "#9c812a"     # borders / secondary accent
TEXT = "#f3e7cf"         # main text, warm cream
TEXT_MUTED = "#c9b89a"   # secondary text
GREEN = "#4f9d69"        # success
RED = "#d9695f"          # error / warning
FONT_FAMILY = "Segoe UI"  # ships with Windows; falls back gracefully elsewhere


def apply_theme(root):
    root.configure(bg=BG)

    # Classic Tk option database — covers plain tk widgets (Text, Canvas,
    # Menu, and the popup Listbox that ttk.Combobox uses under the hood).
    root.option_add("*Font", f"{{{FONT_FAMILY}}} 10")
    root.option_add("*Background", BG)
    root.option_add("*Foreground", TEXT)
    root.option_add("*selectBackground", GOLD_DIM)
    root.option_add("*selectForeground", TEXT)
    root.option_add("*TCombobox*Listbox.background", BG_INPUT)
    root.option_add("*TCombobox*Listbox.foreground", TEXT)
    root.option_add("*TCombobox*Listbox.selectBackground", GOLD_DIM)
    root.option_add("*Menu.background", BG_PANEL)
    root.option_add("*Menu.foreground", TEXT)
    root.option_add("*Menu.activeBackground", GOLD_DIM)
    root.option_add("*Menu.activeForeground", TEXT)

    style = ttk.Style(root)
    try:
        style.theme_use("clam")  # most override-friendly built-in theme
    except tk.TclError:
        pass

    style.configure(".", background=BG, foreground=TEXT,
                     font=(FONT_FAMILY, 10))

    style.configure("TFrame", background=BG)
    style.configure("TLabel", background=BG, foreground=TEXT)
    style.configure("Muted.TLabel", background=BG, foreground=TEXT_MUTED)
    style.configure("Heading.TLabel", background=BG, foreground=GOLD,
                     font=(FONT_FAMILY, 15, "bold"))
    style.configure("SubHeading.TLabel", background=BG, foreground=TEXT_MUTED,
                     font=(FONT_FAMILY, 10))
    style.configure("Warn.TLabel", background=BG, foreground=RED,
                     font=(FONT_FAMILY, 10, "bold"))

    style.configure("TLabelframe", background=BG, bordercolor=GOLD_DIM,
                     darkcolor=BG, lightcolor=BG, relief="solid", borderwidth=1)
    style.configure("TLabelframe.Label", background=BG, foreground=GOLD,
                     font=(FONT_FAMILY, 10, "bold"))

    style.configure("TButton", background=BG_PANEL, foreground=TEXT,
                     bordercolor=GOLD_DIM, focuscolor=GOLD,
                     padding=(10, 6), font=(FONT_FAMILY, 10))
    style.map("TButton",
              background=[("active", GOLD_DIM), ("pressed", GOLD_DIM)],
              foreground=[("active", TEXT), ("disabled", TEXT_MUTED)])

    style.configure("Accent.TButton", background=GOLD, foreground="#241010",
                     font=(FONT_FAMILY, 10, "bold"), padding=(12, 7))
    style.map("Accent.TButton",
              background=[("active", "#e3c158"), ("disabled", BG_PANEL)],
              foreground=[("disabled", TEXT_MUTED)])

    style.configure("Danger.TButton", background="#5a2320", foreground=TEXT,
                     padding=(10, 6))
    style.map("Danger.TButton", background=[("active", "#7a2e2a")])

    style.configure("TEntry", fieldbackground=BG_INPUT, foreground=TEXT,
                     bordercolor=GOLD_DIM, insertcolor=TEXT, padding=5)
    style.map("TEntry", fieldbackground=[("readonly", BG_INPUT)],
              foreground=[("readonly", TEXT_MUTED)])

    style.configure("TSpinbox", fieldbackground=BG_INPUT, foreground=TEXT,
                     arrowcolor=TEXT, bordercolor=GOLD_DIM, padding=4)

    style.configure("TCombobox", fieldbackground=BG_INPUT, foreground=TEXT,
                     background=BG_PANEL, arrowcolor=GOLD, bordercolor=GOLD_DIM,
                     padding=4)
    style.map("TCombobox", fieldbackground=[("readonly", BG_INPUT)],
              foreground=[("readonly", TEXT)])

    style.configure("TNotebook", background=BG, bordercolor=GOLD_DIM)
    style.configure("TNotebook.Tab", background=BG_PANEL, foreground=TEXT_MUTED,
                     padding=(16, 8), font=(FONT_FAMILY, 10))
    style.map("TNotebook.Tab",
              background=[("selected", BG)],
              foreground=[("selected", GOLD)])

    style.configure("Treeview", background=BG_INPUT, fieldbackground=BG_INPUT,
                     foreground=TEXT, bordercolor=GOLD_DIM, rowheight=26)
    style.configure("Treeview.Heading", background=BG_PANEL, foreground=GOLD,
                     font=(FONT_FAMILY, 10, "bold"))
    style.map("Treeview",
              background=[("selected", GOLD_DIM)],
              foreground=[("selected", TEXT)])

    style.configure("TScrollbar", background=BG_PANEL, troughcolor=BG,
                     bordercolor=BG, arrowcolor=TEXT)
    style.configure("Horizontal.TScrollbar", background=BG_PANEL, troughcolor=BG)
    style.configure("Vertical.TScrollbar", background=BG_PANEL, troughcolor=BG)

    style.configure("TSeparator", background=GOLD_DIM)


def style_text_widget(widget, muted=False):
    """Apply matching colors to a plain tk.Text / tk.Canvas (not ttk-themed)."""
    widget.configure(
        bg=BG_INPUT, fg=TEXT_MUTED if muted else TEXT,
        insertbackground=TEXT, selectbackground=GOLD_DIM, selectforeground=TEXT,
        relief="flat", highlightthickness=1, highlightbackground=GOLD_DIM,
        highlightcolor=GOLD,
    )
