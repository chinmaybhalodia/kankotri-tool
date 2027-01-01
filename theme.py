"""
theme.py
A small, self-contained light theme (warm neutrals + one maroon accent)
applied once at startup. Kept separate from the app logic so the look can
be tweaked without touching any functional code.
"""

import sys
import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

BG = "#f6f5f2"            # window background, warm off-white
CARD = "#ffffff"          # card / input surface
BORDER = "#e4e1da"        # hairline borders around cards
BORDER_STRONG = "#cfcac1"  # input borders
HOVER = "#efece6"         # hovered neutral button
TEXT = "#1f1c19"
TEXT_MUTED = "#77726a"
ACCENT = "#8e2f3b"        # the one accent colour (maroon)
ACCENT_HOVER = "#74252f"
ACCENT_SOFT = "#f4e8ea"   # selection / subtle highlight
GREEN = "#2e7d4f"
RED = "#b3362b"

FONT_FAMILY = "TkDefaultFont"   # resolved in apply_theme()
MONO_FAMILY = "TkFixedFont"
SCALE = 1.0                     # >1 on high-DPI Windows displays


def enable_hidpi():
    """Call before creating the Tk root. Stops Windows from bitmap-stretching
    (blurring) the whole window on scaled displays. No-op elsewhere."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def px(value):
    """Scale a pixel measurement for the current display."""
    return int(round(value * SCALE))


def _pick_font(root, candidates, fallback):
    available = set(tkfont.families(root))
    for name in candidates:
        if name in available:
            return name
    return fallback


def apply_theme(root):
    global FONT_FAMILY, MONO_FAMILY, SCALE
    SCALE = max(1.0, root.winfo_fpixels("1i") / 96.0)
    FONT_FAMILY = _pick_font(
        root, ["Segoe UI Variable Text", "Segoe UI", "SF Pro Text",
               "Helvetica Neue", "Inter", "Arial"], "TkDefaultFont")
    MONO_FAMILY = _pick_font(
        root, ["Cascadia Mono", "Consolas", "Menlo", "Courier New"], "TkFixedFont")

    root.configure(bg=BG)
    # Classic Tk option database: covers plain tk widgets (Text, Canvas,
    # Menu, and the popup Listbox a ttk.Combobox uses under the hood).
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        tkfont.nametofont(name).configure(family=FONT_FAMILY, size=10)
    tkfont.nametofont("TkFixedFont").configure(family=MONO_FAMILY, size=10)
    root.option_add("*Background", BG)
    root.option_add("*Foreground", TEXT)
    root.option_add("*TCombobox*Listbox.background", CARD)
    root.option_add("*TCombobox*Listbox.foreground", TEXT)
    root.option_add("*TCombobox*Listbox.selectBackground", ACCENT_SOFT)
    root.option_add("*TCombobox*Listbox.selectForeground", TEXT)
    root.option_add("*TCombobox*Listbox.borderWidth", 0)
    root.option_add("*Menu.background", CARD)
    root.option_add("*Menu.foreground", TEXT)
    root.option_add("*Menu.activeBackground", ACCENT_SOFT)
    root.option_add("*Menu.activeForeground", TEXT)

    style = ttk.Style(root)
    try:
        style.theme_use("clam")  # most override-friendly built-in theme
    except tk.TclError:
        pass

    f = FONT_FAMILY
    style.configure(".", background=BG, foreground=TEXT, font=(f, 10),
                    focuscolor=BG, bordercolor=BORDER)

    # ---- frames & labels ----
    style.configure("TFrame", background=BG)
    style.configure("Card.TFrame", background=CARD)
    style.configure("TLabel", background=BG, foreground=TEXT)
    style.configure("Card.TLabel", background=CARD, foreground=TEXT)
    style.configure("Muted.TLabel", background=BG, foreground=TEXT_MUTED)
    style.configure("CardMuted.TLabel", background=CARD, foreground=TEXT_MUTED)
    style.configure("CardTitle.TLabel", background=CARD, foreground=TEXT,
                    font=(f, 11, "bold"))
    style.configure("Heading.TLabel", foreground=TEXT, font=(f, 18, "bold"))
    style.configure("SubHeading.TLabel", foreground=TEXT_MUTED, font=(f, 10))
    style.configure("Warn.TLabel", foreground=RED)
    style.configure("TSeparator", background=BORDER)

    # ---- buttons: neutral by default, Accent = the one primary action ----
    pad = (px(16), px(8))
    style.configure("TButton", background=CARD, foreground=TEXT,
                    bordercolor=BORDER_STRONG, lightcolor=CARD, darkcolor=CARD,
                    padding=pad, focuscolor=CARD)
    style.map("TButton",
              background=[("disabled", BG), ("pressed", BORDER), ("active", HOVER)],
              lightcolor=[("pressed", BORDER), ("active", HOVER)],
              darkcolor=[("pressed", BORDER), ("active", HOVER)],
              foreground=[("disabled", "#b3aea5")],
              bordercolor=[("disabled", BORDER)])

    style.configure("Accent.TButton", background=ACCENT, foreground="#ffffff",
                    bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                    font=(f, 10, "bold"))
    style.map("Accent.TButton",
              background=[("disabled", "#d9bcc1"), ("pressed", ACCENT_HOVER), ("active", ACCENT_HOVER)],
              lightcolor=[("disabled", "#d9bcc1"), ("pressed", ACCENT_HOVER), ("active", ACCENT_HOVER)],
              darkcolor=[("disabled", "#d9bcc1"), ("pressed", ACCENT_HOVER), ("active", ACCENT_HOVER)],
              bordercolor=[("disabled", "#d9bcc1"), ("active", ACCENT_HOVER)],
              foreground=[("disabled", "#ffffff")])

    style.configure("Danger.TButton", foreground=RED, bordercolor="#e6c3be")
    style.map("Danger.TButton",
              background=[("active", "#fbeeec")],
              lightcolor=[("active", "#fbeeec")],
              darkcolor=[("active", "#fbeeec")])

    # ---- inputs ----
    field = dict(fieldbackground=CARD, foreground=TEXT, bordercolor=BORDER_STRONG,
                 lightcolor=BORDER_STRONG, darkcolor=BORDER_STRONG,
                 insertcolor=TEXT, padding=(px(8), px(6)))
    focus = dict(bordercolor=[("focus", ACCENT)],
                 lightcolor=[("focus", ACCENT)],
                 darkcolor=[("focus", ACCENT)])
    style.configure("TEntry", **field)
    style.map("TEntry", fieldbackground=[("readonly", "#faf9f7")], **focus)
    style.configure("TCombobox", background=CARD, arrowcolor=TEXT_MUTED,
                    selectbackground=CARD, selectforeground=TEXT, **field)
    style.map("TCombobox", fieldbackground=[("readonly", CARD)],
              selectbackground=[("readonly", CARD)],
              selectforeground=[("readonly", TEXT)],
              background=[("active", HOVER)], **focus)
    style.configure("TSpinbox", background=CARD, arrowcolor=TEXT_MUTED,
                    arrowsize=px(10), **field)
    style.map("TSpinbox", background=[("active", HOVER)], **focus)

    # ---- table ----
    style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    style.configure("Treeview", background=CARD, fieldbackground=CARD,
                    foreground=TEXT, borderwidth=0, rowheight=px(34))
    style.configure("Treeview.Heading", background=CARD, foreground=TEXT_MUTED,
                    relief="flat", borderwidth=0, padding=(px(8), px(8)),
                    font=(f, 9, "bold"))
    style.map("Treeview.Heading", background=[("active", CARD)])
    style.map("Treeview",
              background=[("selected", ACCENT_SOFT)],
              foreground=[("selected", TEXT)])

    # ---- scrollbars ----
    for orient, side in (("Vertical", "ns"), ("Horizontal", "ew")):
        style.layout(f"{orient}.TScrollbar", [(f"{orient}.Scrollbar.trough", {
            "sticky": side, "children": [(f"{orient}.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
        style.configure(f"{orient}.TScrollbar", background=BORDER_STRONG,
                        troughcolor=BG, bordercolor=BG, lightcolor=BORDER_STRONG,
                        darkcolor=BORDER_STRONG, arrowcolor=BORDER_STRONG,
                        relief="flat", gripcount=0, width=px(10))
        style.map(f"{orient}.TScrollbar", background=[("active", TEXT_MUTED)])


def style_text_widget(widget, mono=False):
    """Style a plain tk.Text to match, and register the colour tags the app
    uses for status output (ok / warn / info and bold variants)."""
    body = (MONO_FAMILY, 10) if mono else (FONT_FAMILY, 10)
    widget.configure(
        bg=CARD, fg=TEXT, font=body, relief="flat", borderwidth=0,
        highlightthickness=0, padx=px(12), pady=px(10), spacing1=2, spacing3=2,
        insertbackground=TEXT, selectbackground=ACCENT_SOFT, selectforeground=TEXT,
    )
    widget.tag_configure("ok", foreground=GREEN)
    widget.tag_configure("warn", foreground=RED)
    widget.tag_configure("info", foreground=ACCENT)
    widget.tag_configure("bold_ok", foreground=GREEN, font=(body[0], 10, "bold"))
    widget.tag_configure("bold_warn", foreground=RED, font=(body[0], 10, "bold"))

