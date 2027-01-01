"""
kankotri_app.py
GUI tool: reads a guest-list Excel sheet, maps each row's "Invitation Type"
to a template PDF + page + name position, stamps the guest's name onto a
fresh copy of the right template, and saves it into a target folder.
After generating, it re-opens every output file and confirms the guest's
name is actually present on the stamped page before calling it done.

Run with:   python kankotri_app.py
Requires:   pip install pymupdf   (openpyxl is also used, usually already installed)

Source template folder is only ever opened for reading. All output is
written exclusively to the target folder you choose in the Generate tab.
"""

import os
import csv
import json
import glob
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import excel_engine
import pdf_engine
import theme

CONFIG_DEFAULT_NAME = "kankotri_config.json"
REPORT_PREFIX = "kankotri_report_"


# ----------------------------------------------------------------------
# Position-picker dialog: render a template page, let the user click
# where the name should go, convert that click back to PDF coordinates.
# Scrollable and screen-bounded so a tall/large template page never
# pushes the Confirm button off-screen.
# ----------------------------------------------------------------------
class PositionPickerDialog(tk.Toplevel):
    def __init__(self, parent, template_path, page_number, sample_text="SAMPLE NAME"):
        super().__init__(parent)
        self.configure(bg=theme.BG)
        self.title("Click where the name should go")
        self.result = None  # (x, y) in PDF points, set on confirm

        self.template_path = template_path
        self.page_number = page_number
        self.zoom = 1.3

        try:
            ppm, w, h, zoom = pdf_engine.render_page_preview(
                template_path, page_number, zoom=self.zoom
            )
        except Exception as e:
            messagebox.showerror("Preview failed", str(e), parent=parent)
            self.destroy()
            return

        self.zoom = zoom
        self.img = tk.PhotoImage(data=ppm)

        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        max_width = min(w + 60, screen_width - 100)
        max_height = min(h + 160, screen_height - 100)
        self.geometry(f"{max_width}x{max_height}")
        self.minsize(520, 380)

        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        header = ttk.Label(
            self,
            text=f"Page {page_number} of {os.path.basename(template_path)} — "
                 f"click where '{sample_text}' should start.",
            wraplength=560, style="SubHeading.TLabel", anchor="center",
        )
        header.grid(row=0, column=0, padx=8, pady=8, sticky="ew")

        preview_frame = ttk.Frame(self)
        preview_frame.grid(row=1, column=0, padx=8, pady=4, sticky="nsew")
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(0, weight=1)

        v_scroll = ttk.Scrollbar(preview_frame, orient="vertical")
        h_scroll = ttk.Scrollbar(preview_frame, orient="horizontal")
        self.canvas = tk.Canvas(
            preview_frame, bg="white", cursor="crosshair",
            yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set,
            highlightthickness=1, highlightbackground=theme.BORDER_STRONG,
        )
        v_scroll.config(command=self.canvas.yview)
        h_scroll.config(command=self.canvas.xview)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        self.canvas.create_image(0, 0, anchor="nw", image=self.img)
        self.canvas.config(scrollregion=(0, 0, w, h))
        self.marker = None
        self.canvas.bind("<Button-1>", self._on_click)

        footer = ttk.Frame(self)
        footer.grid(row=2, column=0, padx=8, pady=10, sticky="ew")
        self.coord_label = ttk.Label(footer, text="No point selected yet.")
        self.coord_label.pack(side="left", padx=4)
        self.confirm_btn = ttk.Button(
            footer, text="Confirm position", command=self._confirm,
            state="disabled", style="Accent.TButton",
        )
        self.confirm_btn.pack(side="right", padx=4)
        ttk.Button(footer, text="Cancel", command=self.destroy).pack(side="right", padx=4)

        self.update_idletasks()
        x = (screen_width - self.winfo_width()) // 2
        y = (screen_height - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

        self.pdf_point = None
        self.grab_set()

    def _on_click(self, event):
        cx = self.canvas.canvasx(event.x)
        cy = self.canvas.canvasy(event.y)
        if self.marker:
            self.canvas.delete(self.marker)
        r = 4
        self.marker = self.canvas.create_oval(
            cx - r, cy - r, cx + r, cy + r, outline=theme.RED, width=2
        )
        px, py = pdf_engine.canvas_point_to_pdf_point(cx, cy, self.zoom)
        self.pdf_point = (px, py)
        self.coord_label.config(text=f"Selected PDF point: x={px:.1f}, y={py:.1f}")
        self.confirm_btn.config(state="normal")

    def _confirm(self):
        self.result = self.pdf_point
        self.destroy()


# ----------------------------------------------------------------------
# Template-mapping configuration dialog for one invitation-type value
# ----------------------------------------------------------------------
class MappingDialog(tk.Toplevel):
    def __init__(self, parent, source_folder, type_value, existing=None):
        super().__init__(parent)
        self.configure(bg=theme.BG)
        self.title(f"Configure template for Invitation Type = {type_value!r}")
        self.result = None
        self.source_folder = source_folder
        self.resizable(False, False)

        existing = existing or {}

        frm = ttk.Frame(self, padding=theme.px(24))
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Template PDF:").grid(row=0, column=0, sticky="w")
        self.template_var = tk.StringVar(value=existing.get("template", ""))
        ttk.Entry(frm, textvariable=self.template_var, width=45, state="readonly").grid(
            row=0, column=1, padx=4
        )
        ttk.Button(frm, text="Browse...", command=self._browse_template).grid(row=0, column=2)

        self.outside_warn = ttk.Label(frm, text="", style="Warn.TLabel", wraplength=420)
        self.outside_warn.grid(row=1, column=0, columnspan=3, sticky="w")

        ttk.Label(frm, text="Page number (name page):").grid(row=2, column=0, sticky="w", pady=(8, 0))
        self.page_var = tk.IntVar(value=existing.get("page", 1))
        ttk.Spinbox(frm, from_=1, to=999, textvariable=self.page_var, width=8).grid(
            row=2, column=1, sticky="w", pady=(8, 0)
        )

        ttk.Label(frm, text="Font size:").grid(row=3, column=0, sticky="w")
        self.fontsize_var = tk.DoubleVar(value=existing.get("fontsize", 20))
        ttk.Spinbox(frm, from_=4, to=200, textvariable=self.fontsize_var, width=8).grid(
            row=3, column=1, sticky="w"
        )

        ttk.Label(frm, text="Alignment at the clicked point:").grid(row=4, column=0, sticky="w")
        self.align_var = tk.StringVar(value=existing.get("align", "center"))
        ttk.Combobox(
            frm, textvariable=self.align_var, values=["left", "center", "right"],
            state="readonly", width=10
        ).grid(row=4, column=1, sticky="w")

        self.pos_label = ttk.Label(frm, text=self._pos_text(existing.get("x"), existing.get("y")))
        self.pos_label.grid(row=5, column=0, columnspan=3, sticky="w", pady=(8, 0))
        self.x = existing.get("x")
        self.y = existing.get("y")

        ttk.Button(
            frm, text="Preview page / click to set position", command=self._pick_position
        ).grid(row=6, column=0, columnspan=3, pady=10)

        btns = ttk.Frame(frm)
        btns.grid(row=7, column=0, columnspan=3, pady=(4, 0))
        ttk.Button(btns, text="Save", command=self._save, style="Accent.TButton").grid(
            row=0, column=0, padx=4
        )
        ttk.Button(btns, text="Cancel", command=self.destroy).grid(row=0, column=1, padx=4)

        for child in frm.winfo_children():
            child.grid_configure(pady=6)
        self._update_outside_warning()
        self.grab_set()

    def _pos_text(self, x, y):
        if x is None or y is None:
            return "Name position: not set yet"
        return f"Name position: x={x:.1f}, y={y:.1f}"

    def _update_outside_warning(self):
        template = self.template_var.get()
        if template and self.source_folder and os.path.isdir(self.source_folder):
            try:
                inside = os.path.commonpath(
                    [os.path.abspath(template), os.path.abspath(self.source_folder)]
                ) == os.path.abspath(self.source_folder)
            except ValueError:
                inside = False  # different drives on Windows, e.g. C:\ vs D:\
            if not inside:
                self.outside_warn.config(
                    text="⚠ This file is outside your configured source template folder."
                )
                return
        self.outside_warn.config(text="")

    def _browse_template(self):
        start_dir = self.source_folder if self.source_folder and os.path.isdir(self.source_folder) else os.getcwd()
        path = filedialog.askopenfilename(
            title="Choose template PDF (from your source folder)",
            initialdir=start_dir,
            filetypes=[("PDF files", "*.pdf")],
        )
        if path:
            self.template_var.set(path)
            self._update_outside_warning()

    def _pick_position(self):
        template = self.template_var.get()
        if not template or not os.path.isfile(template):
            messagebox.showwarning("Pick a template first", "Choose the template PDF before setting a position.")
            return
        try:
            page_num = int(self.page_var.get())
        except (tk.TclError, ValueError):
            messagebox.showwarning("Invalid page", "Enter a valid page number first.")
            return
        dlg = PositionPickerDialog(self, template, page_num)
        self.wait_window(dlg)
        if dlg.result:
            self.x, self.y = dlg.result
            self.pos_label.config(text=self._pos_text(self.x, self.y))

    def _save(self):
        template = self.template_var.get()
        if not template or not os.path.isfile(template):
            messagebox.showwarning("Missing template", "Please choose a template PDF.")
            return
        if self.x is None or self.y is None:
            messagebox.showwarning("Missing position", "Please set the name position (preview + click).")
            return
        self.result = {
            "template": template,
            "page": int(self.page_var.get()),
            "x": self.x,
            "y": self.y,
            "fontsize": float(self.fontsize_var.get()),
            "align": self.align_var.get(),
        }
        self.destroy()


# ----------------------------------------------------------------------
# Main application
# ----------------------------------------------------------------------
STEP_TITLES = ["Guest list", "Templates", "Generate"]


class StepBar(ttk.Frame):
    """Three clickable steps with an accent underline on the active one and
    a check mark once a step is complete."""

    def __init__(self, parent, titles, on_select):
        super().__init__(parent)
        self.titles = titles
        self.on_select = on_select
        self.done = [False] * len(titles)
        self.active = 0
        self.labels, self.bars = [], []
        for i in range(len(titles)):
            self.columnconfigure(i, weight=1, uniform="steps")
            cell = tk.Frame(self, bg=theme.BG, cursor="hand2")
            cell.grid(row=0, column=i, sticky="ew")
            lbl = tk.Label(cell, bg=theme.BG, anchor="w", cursor="hand2",
                           padx=2, pady=8, font=(theme.FONT_FAMILY, 10))
            lbl.pack(fill="x")
            bar = tk.Frame(cell, height=3, bg=theme.BORDER)
            bar.pack(fill="x", padx=(0, 10))
            for w in (cell, lbl, bar):
                w.bind("<Button-1>", lambda e, i=i: self.on_select(i))
            self.labels.append(lbl)
            self.bars.append(bar)
        self._render()

    def set_active(self, index):
        self.active = index
        self._render()

    def set_done(self, index, done):
        self.done[index] = done
        self._render()

    def _render(self):
        for i, (lbl, bar) in enumerate(zip(self.labels, self.bars)):
            current = i == self.active
            mark = "\u2713" if self.done[i] else str(i + 1)
            lbl.configure(
                text=f"{mark}   {self.titles[i]}",
                fg=theme.ACCENT if current else (theme.GREEN if self.done[i] else theme.TEXT_MUTED),
                font=(theme.FONT_FAMILY, 10, "bold" if current else "normal"),
            )
            bar.configure(bg=theme.ACCENT if current else (theme.GREEN if self.done[i] else theme.BORDER))


class KankotriApp(tk.Tk):
    def __init__(self):
        super().__init__()
        theme.apply_theme(self)
        self.title("Kankotri Invitation Generator")
        self.geometry(f"{theme.px(900)}x{theme.px(820)}")
        self.minsize(theme.px(800), theme.px(700))

        self.config_path = None
        self.mappings = {}  # {str(type_value): {template, page, x, y, fontsize, align}}
        self.page_index = 0

        self._build_menu()
        self._build_header()

        # Footer is packed before the page area so it is never pushed off-screen.
        self._build_footer()

        self.pages = ttk.Frame(self)
        self.pages.pack(fill="both", expand=True, padx=24, pady=(16, 0))
        self.pages.columnconfigure(0, weight=1)
        self.pages.rowconfigure(0, weight=1)
        self.tab1, self.tab2, self.tab3 = (ttk.Frame(self.pages) for _ in range(3))
        for tab in (self.tab1, self.tab2, self.tab3):
            tab.grid(row=0, column=0, sticky="nsew")

        self._build_tab1()
        self._build_tab2()
        self._build_tab3()
        self._show_page(0)

    def _build_header(self):
        header = ttk.Frame(self)
        header.pack(fill="x", padx=24, pady=(20, 0))
        ttk.Label(header, text="Kankotri Invitation Generator", style="Heading.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Personalised invitation PDFs from a guest list: follow the three steps below.",
            style="SubHeading.TLabel",
        ).pack(anchor="w", pady=(2, 12))
        self.stepbar = StepBar(header, STEP_TITLES, self._show_page)
        self.stepbar.pack(fill="x")
        ttk.Separator(self).pack(fill="x", padx=24)

    def _build_footer(self):
        footer = ttk.Frame(self)
        footer.pack(side="bottom", fill="x", padx=24, pady=16)
        self.back_btn = ttk.Button(footer, text="Back", command=lambda: self._show_page(self.page_index - 1))
        self.next_btn = ttk.Button(footer, text="Next", style="Accent.TButton",
                                   command=lambda: self._show_page(self.page_index + 1))

    def _show_page(self, index):
        self.page_index = index
        (self.tab1, self.tab2, self.tab3)[index].tkraise()
        self.stepbar.set_active(index)
        self.back_btn.pack_forget()
        self.next_btn.pack_forget()
        has_next = index < len(STEP_TITLES) - 1
        if has_next:
            self.next_btn.pack(side="right")
        if index > 0:
            self.back_btn.pack(side="right", padx=(0, 8) if has_next else 0)

    # ---------------- layout helpers ----------------
    def _card(self, parent, title, expand=False):
        """A white, hairline-bordered section. Returns the inner frame; put
        content on grid rows >= 1 (row 0 holds the title)."""
        outer = tk.Frame(parent, bg=theme.BORDER)
        outer.pack(fill="both" if expand else "x", expand=expand, pady=(0, 12))
        inner = ttk.Frame(outer, style="Card.TFrame", padding=(theme.px(18), theme.px(14)))
        inner.pack(fill="both", expand=True, padx=1, pady=1)
        ttk.Label(inner, text=title, style="CardTitle.TLabel").grid(
            row=0, column=0, columnspan=4, sticky="w", pady=(0, 10))
        return inner

    def _scrolled_text(self, card, row, mono=False):
        """A themed read-only-looking Text with a scrollbar, gridded into a card."""
        holder = tk.Frame(card, bg=theme.BORDER_STRONG)
        holder.grid(row=row, column=0, columnspan=4, sticky="nsew")
        holder.columnconfigure(0, weight=1)
        holder.rowconfigure(0, weight=1)
        box = tk.Text(holder, height=5, wrap="word")
        theme.style_text_widget(box, mono=mono)
        scroll = ttk.Scrollbar(holder, orient="vertical", command=box.yview)
        box.configure(yscrollcommand=scroll.set)
        box.grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        scroll.grid(row=0, column=1, sticky="ns", padx=(0, 1), pady=1)
        return box

    def _wrap_on_resize(self, label, margin=48):
        label.bind("<Configure>", lambda e: label.configure(wraplength=max(200, e.width - margin)))

    # ---------------- Menu / config persistence ----------------
    def _build_menu(self):
        menubar = tk.Menu(self)
        filemenu = tk.Menu(menubar, tearoff=0)
        filemenu.add_command(label="Save configuration...", command=self._save_config)
        filemenu.add_command(label="Load configuration...", command=self._load_config)
        menubar.add_cascade(label="File", menu=filemenu)
        self.config(menu=menubar)

    def _gather_config(self):
        return {
            "excel_path": self.excel_path_var.get(),
            "sheet": self.sheet_var.get(),
            "header_row": self._safe_int(self.header_row_var),
            "data_start_row": self._safe_int(self.data_start_row_var),
            "name_col": self._selected_col(self.name_col_var),
            "type_col": self._selected_col(self.type_col_var),
            "source_folder": self.source_folder_var.get(),
            "target_folder": self.target_folder_var.get(),
            "prefix": self.prefix_var.get(),
            "suffix": self.suffix_var.get(),
            "font_file": self.font_file_var.get(),
            "mappings": self.mappings,
        }

    def _safe_int(self, var):
        try:
            return int(var.get())
        except (tk.TclError, ValueError):
            return None

    def _selected_col(self, var):
        val = var.get()
        return self._col_lookup.get(val)

    def _save_config(self):
        path = filedialog.asksaveasfilename(
            title="Save configuration", defaultextension=".json",
            initialfile=CONFIG_DEFAULT_NAME, filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self._gather_config(), f, indent=2, ensure_ascii=False)
        self.config_path = path
        messagebox.showinfo("Saved", f"Configuration saved to:\n{path}")

    def _load_config(self):
        path = filedialog.askopenfilename(title="Load configuration", filetypes=[("JSON", "*.json")])
        if not path:
            return
        with open(path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        self.config_path = path
        self.excel_path_var.set(cfg.get("excel_path", ""))
        self.source_folder_var.set(cfg.get("source_folder", ""))
        self.target_folder_var.set(cfg.get("target_folder", ""))
        self.prefix_var.set(cfg.get("prefix", ""))
        self.suffix_var.set(cfg.get("suffix", ""))
        self.font_file_var.set(cfg.get("font_file", ""))
        self.mappings = cfg.get("mappings", {})
        if cfg.get("excel_path") and os.path.isfile(cfg["excel_path"]):
            self._refresh_sheets(select=cfg.get("sheet"))
        if cfg.get("header_row"):
            self.header_row_var.set(cfg["header_row"])
        if cfg.get("data_start_row"):
            self.data_start_row_var.set(cfg["data_start_row"])
        self._refresh_type_table()
        messagebox.showinfo("Loaded", f"Configuration loaded from:\n{path}")

    def _mark_tab(self, index, done):
        self.stepbar.set_done(index, done)

    # ---------------- Tab 1: Guest List ----------------
    def _build_tab1(self):
        f = ttk.Frame(self.tab1)
        f.pack(fill="both", expand=True)

        self.excel_path_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.header_row_var = tk.IntVar(value=2)
        self.data_start_row_var = tk.IntVar(value=3)
        self.name_col_var = tk.StringVar()
        self.type_col_var = tk.StringVar()
        self._col_lookup = {}

        src = self._card(f, "Guest list file")
        src.columnconfigure(1, weight=1)
        ttk.Label(src, text="Excel file", style="Card.TLabel").grid(row=1, column=0, sticky="w", padx=(0, 16))
        ttk.Entry(src, textvariable=self.excel_path_var, state="readonly").grid(row=1, column=1, sticky="ew")
        ttk.Button(src, text="Browse...", command=self._browse_excel).grid(row=1, column=2, padx=(8, 0))
        ttk.Label(src, text="Sheet", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=(10, 0))
        self.sheet_combo = ttk.Combobox(src, textvariable=self.sheet_var, state="readonly", width=32)
        self.sheet_combo.grid(row=2, column=1, sticky="w", pady=(10, 0))

        cols = self._card(f, "Columns")
        cols.columnconfigure(4, weight=1)
        ttk.Label(cols, text="Header row", style="Card.TLabel").grid(row=1, column=0, sticky="w", padx=(0, 16))
        ttk.Spinbox(cols, from_=1, to=999, textvariable=self.header_row_var, width=6).grid(row=1, column=1, sticky="w")
        ttk.Label(cols, text="Data starts at row", style="Card.TLabel").grid(row=1, column=2, sticky="w", padx=(28, 16))
        ttk.Spinbox(cols, from_=1, to=9999, textvariable=self.data_start_row_var, width=6).grid(row=1, column=3, sticky="w")
        ttk.Button(cols, text="Load column headers", command=self._load_headers).grid(row=1, column=4, sticky="e")
        ttk.Label(
            cols, text="The header row is where your column titles live. Data starts at the first real guest row.",
            style="CardMuted.TLabel",
        ).grid(row=2, column=0, columnspan=5, sticky="w", pady=(6, 12))

        ttk.Label(cols, text="Name column", style="Card.TLabel").grid(row=3, column=0, sticky="w", padx=(0, 16))
        self.name_combo = ttk.Combobox(cols, textvariable=self.name_col_var, state="readonly", width=40)
        self.name_combo.grid(row=3, column=1, columnspan=4, sticky="w")
        ttk.Label(cols, text="Invitation type column", style="Card.TLabel").grid(
            row=4, column=0, sticky="w", padx=(0, 16), pady=(10, 0))
        self.type_combo = ttk.Combobox(cols, textvariable=self.type_col_var, state="readonly", width=40)
        self.type_combo.grid(row=4, column=1, columnspan=4, sticky="w", pady=(10, 0))

        prev = self._card(f, "Preview", expand=True)
        prev.columnconfigure(0, weight=1)
        prev.rowconfigure(2, weight=1)
        ttk.Button(prev, text="Preview parsed rows", command=self._preview_rows).grid(row=1, column=0, sticky="w", pady=(0, 10))
        self.preview_box = self._scrolled_text(prev, row=2)

    def _browse_excel(self):
        path = filedialog.askopenfilename(title="Choose guest list Excel", filetypes=[("Excel files", "*.xlsx *.xlsm")])
        if path:
            self.excel_path_var.set(path)
            self._refresh_sheets()

    def _refresh_sheets(self, select=None):
        try:
            sheets = excel_engine.list_sheets(self.excel_path_var.get())
        except Exception as e:
            messagebox.showerror("Could not read Excel", str(e))
            return
        self.sheet_combo["values"] = sheets
        if select and select in sheets:
            self.sheet_var.set(select)
        elif sheets:
            self.sheet_var.set(sheets[0])

    def _load_headers(self):
        if not self.excel_path_var.get() or not self.sheet_var.get():
            messagebox.showwarning("Missing info", "Choose the Excel file and sheet first.")
            return
        try:
            cells = excel_engine.read_header_cells(
                self.excel_path_var.get(), self.sheet_var.get(), int(self.header_row_var.get())
            )
        except Exception as e:
            messagebox.showerror("Could not read headers", str(e))
            return
        if not cells:
            messagebox.showwarning("No headers found", "That row looks empty — check the header row number.")
            return
        display_values = [f"{letter} : {value}" for (_, letter, value) in cells]
        self._col_lookup = {f"{letter} : {value}": idx for (idx, letter, value) in cells}
        self.name_combo["values"] = display_values
        self.type_combo["values"] = display_values

    def _current_tab1_selection(self):
        name_col = self._col_lookup.get(self.name_col_var.get())
        type_col = self._col_lookup.get(self.type_col_var.get())
        return name_col, type_col

    def _preview_rows(self):
        name_col, type_col = self._current_tab1_selection()
        if not name_col or not type_col:
            messagebox.showwarning("Missing columns", "Load headers and pick the Name / Invitation Type columns.")
            return
        try:
            rows = excel_engine.read_rows(
                self.excel_path_var.get(), self.sheet_var.get(),
                int(self.data_start_row_var.get()), name_col, type_col
            )
        except Exception as e:
            messagebox.showerror("Could not read rows", str(e))
            return

        box = self.preview_box
        box.delete("1.0", tk.END)
        box.insert(tk.END, f"Parsed {len(rows)} guest row(s). First 15 shown:\n\n")
        for row in rows[:15]:
            if not row["name"]:
                box.insert(tk.END, f"Row {row['row']}: type={row['type']!r}, ")
                box.insert(tk.END, "MISSING NAME\n", "warn")
            elif row["type"] is None:
                box.insert(tk.END, f"Row {row['row']}: name='{row['name']}', ")
                box.insert(tk.END, "MISSING INVITATION TYPE\n", "warn")
            else:
                box.insert(tk.END, f"Row {row['row']}: name='{row['name']}'  type={row['type']!r}\n")

        types = excel_engine.unique_types(rows)
        box.insert(tk.END, f"\nUnique invitation types found: {types}\n", "info")

        missing_name = excel_engine.rows_missing_name(rows)
        missing_type = excel_engine.rows_missing_type(rows)
        dups = excel_engine.duplicate_names(rows)
        if missing_name:
            box.insert(tk.END, f"Warning: {len(missing_name)} row(s) have a type but no name: "
                                f"{[r['row'] for r in missing_name]}\n", "warn")
        if missing_type:
            box.insert(tk.END, f"Warning: {len(missing_type)} row(s) have a name but no invitation type: "
                                f"{[r['row'] for r in missing_type]}\n", "warn")
        if dups:
            box.insert(tk.END, f"Info: {len(dups)} name(s) appear on more than one row — these will get "
                                f"'(2)', '(3)' filename suffixes: {list(dups.keys())[:5]}"
                                f"{' ...' if len(dups) > 5 else ''}\n", "info")
        if not missing_name and not missing_type:
            box.insert(tk.END, "OK: every row has both a name and an invitation type.\n", "ok")

        self._mark_tab(0, bool(rows) and not missing_name and not missing_type)

    # ---------------- Tab 2: Template Mapping ----------------
    def _build_tab2(self):
        f = ttk.Frame(self.tab2)
        f.pack(fill="both", expand=True)

        self.source_folder_var = tk.StringVar()

        src = self._card(f, "Template folder")
        src.columnconfigure(0, weight=1)
        ttk.Entry(src, textvariable=self.source_folder_var, state="readonly").grid(row=1, column=0, sticky="ew")
        ttk.Button(src, text="Browse...", command=self._browse_source_folder).grid(row=1, column=1, padx=(8, 0))
        ttk.Label(src, text="Read-only: the tool never writes anything to this folder.",
                  style="CardMuted.TLabel").grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))

        types = self._card(f, "Invitation types", expand=True)
        types.columnconfigure(0, weight=1)
        types.rowconfigure(2, weight=1)
        ttk.Label(types, text="Double-click a type to set its template, page and name position.",
                  style="CardMuted.TLabel").grid(row=1, column=0, sticky="w", pady=(0, 10))
        ttk.Button(types, text="Scan from guest list", command=self._refresh_type_table).grid(
            row=1, column=1, sticky="e", pady=(0, 10))

        table = ttk.Frame(types, style="Card.TFrame")
        table.grid(row=2, column=0, columnspan=2, sticky="nsew")
        table.columnconfigure(0, weight=1)
        table.rowconfigure(0, weight=1)
        columns = ("type", "template", "page", "position", "fontsize", "align")
        self.tree = ttk.Treeview(table, columns=columns, show="headings", height=6)
        for col, label, w, stretch in [
            ("type", "Invitation Type", 120, False),
            ("template", "Template file", 240, True),
            ("page", "Page", 60, False),
            ("position", "Position", 120, False),
            ("fontsize", "Font size", 80, False),
            ("align", "Align", 70, False),
        ]:
            self.tree.heading(col, text=label, anchor="w")
            self.tree.column(col, width=theme.px(w), stretch=stretch, anchor="w")
        scroll = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.tag_configure("unconfigured", foreground=theme.RED)

        ttk.Button(types, text="Configure selected type", command=self._configure_selected).grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(12, 0))
        self.tree.bind("<Double-1>", lambda e: self._configure_selected())

    def _browse_source_folder(self):
        path = filedialog.askdirectory(title="Choose source template folder")
        if path:
            self.source_folder_var.set(path)

    def _refresh_type_table(self):
        name_col, type_col = self._current_tab1_selection()
        if not name_col or not type_col:
            self._redraw_type_table(list(self.mappings.keys()))
            return
        try:
            rows = excel_engine.read_rows(
                self.excel_path_var.get(), self.sheet_var.get(),
                int(self.data_start_row_var.get()), name_col, type_col
            )
        except Exception:
            self._redraw_type_table(list(self.mappings.keys()))
            return
        types = [str(t) for t in excel_engine.unique_types(rows)]
        for t in self.mappings:
            if t not in types:
                types.append(t)
        self._redraw_type_table(types)

    def _redraw_type_table(self, type_values):
        self.tree.delete(*self.tree.get_children())
        all_configured = bool(type_values)
        for t in type_values:
            m = self.mappings.get(str(t))
            if m:
                pos = f"{m['x']:.0f}, {m['y']:.0f}"
                self.tree.insert("", "end", iid=str(t), values=(
                    t, os.path.basename(m["template"]), m["page"], pos, m["fontsize"], m["align"]
                ))
            else:
                all_configured = False
                self.tree.insert("", "end", iid=str(t), values=(t, "— not configured —", "", "", "", ""),
                                  tags=("unconfigured",))
        self._mark_tab(1, all_configured)

    def _configure_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Nothing selected", "Select an invitation type row first.")
            return
        type_value = sel[0]
        existing = self.mappings.get(type_value)
        dlg = MappingDialog(self, self.source_folder_var.get(), type_value, existing)
        self.wait_window(dlg)
        if dlg.result:
            self.mappings[type_value] = dlg.result
            self._redraw_type_table_preserving()

    def _redraw_type_table_preserving(self):
        current_types = [self.tree.item(i, "values")[0] for i in self.tree.get_children()]
        self._redraw_type_table(current_types)

    # ---------------- Tab 3: Generate ----------------
    def _build_tab3(self):
        f = ttk.Frame(self.tab3)
        f.pack(fill="both", expand=True)

        self.target_folder_var = tk.StringVar()
        self.prefix_var = tk.StringVar()
        self.suffix_var = tk.StringVar()
        self.font_file_var = tk.StringVar()

        out = self._card(f, "Output")
        out.columnconfigure(1, weight=1)
        ttk.Label(out, text="Output folder", style="Card.TLabel").grid(row=1, column=0, sticky="w", padx=(0, 16))
        ttk.Entry(out, textvariable=self.target_folder_var, state="readonly").grid(row=1, column=1, sticky="ew")
        ttk.Button(out, text="Browse...", command=self._browse_target_folder).grid(row=1, column=2, padx=(8, 0))

        ttk.Label(out, text="Filename", style="Card.TLabel").grid(row=2, column=0, sticky="w", pady=(10, 0))
        name_row = ttk.Frame(out, style="Card.TFrame")
        name_row.grid(row=2, column=1, columnspan=2, sticky="w", pady=(10, 0))
        ttk.Entry(name_row, textvariable=self.prefix_var, width=16).grid(row=0, column=0)
        ttk.Label(name_row, text="  Guest Name  ", style="CardMuted.TLabel").grid(row=0, column=1)
        ttk.Entry(name_row, textvariable=self.suffix_var, width=16).grid(row=0, column=2)
        ttk.Label(name_row, text=".pdf   (prefix and suffix are optional)",
                  style="CardMuted.TLabel").grid(row=0, column=3, padx=(8, 0))

        ttk.Label(out, text="Custom font", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=(10, 0))
        ttk.Entry(out, textvariable=self.font_file_var, state="readonly").grid(row=3, column=1, sticky="ew", pady=(10, 0))
        ttk.Button(out, text="Browse...", command=self._browse_font_file).grid(row=3, column=2, padx=(8, 0), pady=(10, 0))
        note = ttk.Label(
            out,
            text="A .ttf font is needed for Gujarati or other non-Latin scripts. Text is embedded correctly "
                 "and the automated check confirms that, but it can't see whether glyphs render with correct "
                 "shaping (conjuncts, matras). For Gujarati, generate a small pilot batch first and open a few "
                 "outputs before running the full list.",
            style="CardMuted.TLabel", justify="left",
        )
        note.grid(row=4, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        self._wrap_on_resize(note, margin=80)

        actions = ttk.Frame(f)
        actions.pack(fill="x", pady=(0, 12))
        ttk.Button(actions, text="Clear target folder...", command=self._clear_target_folder,
                   style="Danger.TButton").pack(side="left")
        ttk.Button(actions, text="Generate All", command=self._generate_all,
                   style="Accent.TButton").pack(side="right")
        ttk.Button(actions, text="Validate", command=self._validate).pack(side="right", padx=(0, 8))

        log = self._card(f, "Activity", expand=True)
        log.columnconfigure(0, weight=1)
        log.rowconfigure(1, weight=1)
        self.log_box = self._scrolled_text(log, row=1, mono=True)

    def _browse_target_folder(self):
        path = filedialog.askdirectory(title="Choose target output folder")
        if path:
            self.target_folder_var.set(path)

    def _browse_font_file(self):
        path = filedialog.askopenfilename(title="Choose font file", filetypes=[("TrueType font", "*.ttf")])
        if path:
            self.font_file_var.set(path)

    def _clear_target_folder(self):
        folder = self.target_folder_var.get()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("No target folder", "Choose the target output folder first.")
            return
        candidates = glob.glob(os.path.join(folder, "*.pdf")) + \
            glob.glob(os.path.join(folder, f"{REPORT_PREFIX}*.csv"))
        if not candidates:
            messagebox.showinfo("Nothing to clear", "No generated PDFs or reports found in that folder.")
            return
        if not messagebox.askyesno(
            "Confirm delete",
            f"This will permanently delete {len(candidates)} file(s) previously generated into:\n{folder}\n\n"
            "Only PDFs and this tool's report CSVs are touched — nothing else in the folder. Continue?",
        ):
            return
        failed = []
        for path in candidates:
            try:
                os.remove(path)
            except Exception as e:
                failed.append((path, str(e)))
        if failed:
            messagebox.showerror(
                "Some files could not be deleted",
                "\n".join(f"{os.path.basename(p)}: {err}" for p, err in failed),
            )
        else:
            messagebox.showinfo("Cleared", f"Deleted {len(candidates)} file(s).")

    def _log(self, msg, tag=None):
        if tag:
            self.log_box.insert(tk.END, msg + "\n", tag)
        else:
            self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)
        self.update_idletasks()

    def _load_current_rows(self):
        name_col, type_col = self._current_tab1_selection()
        if not name_col or not type_col:
            raise RuntimeError("Go to the Guest List tab and pick the Name / Invitation Type columns first.")
        return excel_engine.read_rows(
            self.excel_path_var.get(), self.sheet_var.get(),
            int(self.data_start_row_var.get()), name_col, type_col
        )

    def _validate(self):
        self.log_box.delete("1.0", tk.END)
        problems = []
        warnings = []

        if not self.excel_path_var.get():
            problems.append("No guest list Excel file chosen.")
        if not self.source_folder_var.get() or not os.path.isdir(self.source_folder_var.get()):
            problems.append("Source template folder is not set or doesn't exist.")
        if not self.target_folder_var.get() or not os.path.isdir(self.target_folder_var.get()):
            problems.append("Target output folder is not set or doesn't exist.")
        if (self.source_folder_var.get() and self.target_folder_var.get()
                and os.path.abspath(self.source_folder_var.get()) == os.path.abspath(self.target_folder_var.get())):
            problems.append("Source and target folders must be different (source is read-only).")

        try:
            rows = self._load_current_rows()
        except Exception as e:
            problems.append(str(e))
            rows = []

        missing_name = excel_engine.rows_missing_name(rows)
        if missing_name:
            problems.append(f"Rows with a type but no name (will be skipped): {[r['row'] for r in missing_name]}")

        missing_type = excel_engine.rows_missing_type(rows)
        if missing_type:
            problems.append(f"Rows with a name but no invitation type (will be skipped): "
                             f"{[r['row'] for r in missing_type]}")

        types_present = excel_engine.unique_types(rows)
        unmapped = [t for t in types_present if str(t) not in self.mappings]
        if unmapped:
            problems.append(f"No template mapping configured for invitation type(s): {unmapped}")

        for t in types_present:
            m = self.mappings.get(str(t))
            if m and not os.path.isfile(m["template"]):
                problems.append(f"Type {t!r}: template file no longer exists at {m['template']}")

        if self.font_file_var.get() and not os.path.isfile(self.font_file_var.get()):
            problems.append("Custom font file path is set but the file doesn't exist.")

        dups = excel_engine.duplicate_names(rows)
        if dups:
            warnings.append(f"{len(dups)} name(s) appear more than once — these will be saved with "
                             f"'(2)', '(3)' suffixes, not overwritten: {list(dups.keys())[:5]}"
                             f"{' ...' if len(dups) > 5 else ''}")

        if self.target_folder_var.get() and os.path.isdir(self.target_folder_var.get()):
            existing_pdfs = glob.glob(os.path.join(self.target_folder_var.get(), "*.pdf"))
            if existing_pdfs:
                warnings.append(
                    f"Target folder already contains {len(existing_pdfs)} PDF(s) from a previous run. "
                    f"New files with the same name will be suffixed rather than overwriting — if those "
                    f"are stale/incorrect, use 'Clear target folder...' before generating."
                )

        if problems:
            self._log("VALIDATION FOUND ISSUES:\n", "bold_warn")
            for p in problems:
                self._log(" - " + p, "warn")
        else:
            self._log(f"OK: Validation passed. {len(rows)} guest row(s) ready to generate.", "ok")

        if warnings:
            self._log("")
            for w in warnings:
                self._log("Info: " + w, "info")

        return not problems, rows

    def _generate_all(self):
        ok, rows = self._validate()
        if not ok:
            self._log("\nFix the issues above before generating.", "warn")
            return

        target_folder = self.target_folder_var.get()
        prefix = self.prefix_var.get() or ""
        suffix = self.suffix_var.get() or ""
        fontfile = self.font_file_var.get() or None

        self._log("\n--- Generating ---")
        report_rows = []
        success, skipped = 0, 0

        for row in rows:
            name = row["name"]
            type_value = row["type"]
            record = {
                "Row": row["row"], "Name": name, "InvitationType": type_value,
                "TemplateFile": "", "Page": "", "OutputFilename": "",
                "GenerationStatus": "", "VerificationStatus": "", "VerificationNote": "",
            }
            if not name:
                self._log(f"Row {row['row']}: SKIPPED (no name)", "warn")
                record["GenerationStatus"] = "SKIPPED (no name)"
                report_rows.append(record)
                skipped += 1
                continue
            m = self.mappings.get(str(type_value))
            if not m:
                self._log(f"Row {row['row']} ({name}): SKIPPED (no mapping for type {type_value!r})", "warn")
                record["GenerationStatus"] = f"SKIPPED (no mapping for type {type_value!r})"
                report_rows.append(record)
                skipped += 1
                continue

            record["TemplateFile"] = os.path.basename(m["template"])
            record["Page"] = m["page"]
            try:
                filename = f"{prefix}{pdf_engine.sanitize_filename(name)}{suffix}.pdf"
                output_path = pdf_engine.unique_target_path(target_folder, filename)
                pdf_engine.generate_invite(
                    template_path=m["template"], page_number=m["page"], text=name,
                    x=m["x"], y=m["y"], fontsize=m["fontsize"], align=m["align"],
                    output_path=output_path, fontfile=fontfile,
                )
                record["OutputFilename"] = os.path.basename(output_path)
                record["GenerationStatus"] = "OK"
                record["_output_path"] = output_path
                record["_template_path"] = m["template"]
                self._log(f"Row {row['row']} ({name}): OK -> {os.path.basename(output_path)}")
                success += 1
            except Exception as e:
                record["GenerationStatus"] = f"FAILED - {e}"
                self._log(f"Row {row['row']} ({name}): FAILED - {e}", "warn")
                skipped += 1
            report_rows.append(record)

        self._log(f"\nGenerated {success}, skipped {skipped}.")
        self._log("\n--- Verifying generated files ---")
        self._run_verification(report_rows)
        self._write_report(target_folder, report_rows)
        self._check_orphans(target_folder, report_rows)

        failures = [r for r in report_rows if r["GenerationStatus"] == "OK" and r["VerificationStatus"] != "OK"]
        if failures:
            self._log(
                f"\n{len(failures)} FILE(S) FAILED VERIFICATION — DO NOT SEND THESE WITHOUT MANUAL REVIEW:",
                "bold_warn",
            )
            for r in failures:
                self._log(f"   - {r['OutputFilename']} (row {r['Row']}, {r['Name']}): {r['VerificationNote']}", "warn")
            messagebox.showwarning(
                "Verification found problems",
                f"{len(failures)} generated file(s) failed the automatic check. See the log for details "
                f"— do not send these out without checking them by hand.",
            )
        else:
            verified = sum(1 for r in report_rows if r["VerificationStatus"] == "OK")
            self._log(f"\nALL {verified} GENERATED INVITATION(S) VERIFIED OK", "bold_ok")
            self._mark_tab(2, True)
            messagebox.showinfo(
                "Generation complete",
                f"{success} invitation(s) generated and verified.\n{skipped} skipped — see log.",
            )

    def _run_verification(self, report_rows):
        for record in report_rows:
            if record["GenerationStatus"] != "OK":
                continue
            result = pdf_engine.verify_invite(
                record["_output_path"], record["_template_path"], record["Page"], record["Name"]
            )
            if result["ok"]:
                record["VerificationStatus"] = "OK"
                self._log(f"  OK  {record['OutputFilename']}", "ok")
            else:
                record["VerificationStatus"] = "FAILED"
                record["VerificationNote"] = result["reason"]
                self._log(f"  FAIL  {record['OutputFilename']}: {result['reason']}", "warn")

    def _write_report(self, target_folder, report_rows):
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        report_path = os.path.join(target_folder, f"{REPORT_PREFIX}{timestamp}.csv")
        fieldnames = ["Row", "Name", "InvitationType", "TemplateFile", "Page",
                      "OutputFilename", "GenerationStatus", "VerificationStatus", "VerificationNote"]
        try:
            with open(report_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
                writer.writeheader()
                for r in report_rows:
                    writer.writerow(r)
            self._log(f"\nReport written: {os.path.basename(report_path)}", "info")
        except Exception as e:
            self._log(f"\nCould not write report CSV: {e}", "warn")

    def _check_orphans(self, target_folder, report_rows):
        produced = {r["OutputFilename"] for r in report_rows if r["OutputFilename"]}
        all_pdfs = {os.path.basename(p) for p in glob.glob(os.path.join(target_folder, "*.pdf"))}
        orphans = sorted(all_pdfs - produced)
        if orphans:
            self._log(
                f"\n{len(orphans)} PDF(s) in the target folder were NOT produced by this run "
                f"(likely left over from an earlier run) — double-check before sending anything out:",
                "info",
            )
            for o in orphans[:20]:
                self._log(f"   - {o}", "info")
            if len(orphans) > 20:
                self._log(f"   ... and {len(orphans) - 20} more", "info")


if __name__ == "__main__":
    theme.enable_hidpi()
    app = KankotriApp()
    app.mainloop()
