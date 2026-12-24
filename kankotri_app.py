"""
kankotri_app.py
GUI tool: reads a guest-list Excel sheet, maps each row's "Invitation Type"
to a template PDF + page + name position, stamps the guest's name onto a
fresh copy of the right template, and saves it into a target folder.

Run with:   python kankotri_app.py
Requires:   pip install pymupdf   (openpyxl is also used, usually already installed)

Source template folder is only ever opened for reading. All output is
written exclusively to the target folder you choose in the Generate tab.
"""

import os
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

import excel_engine
import pdf_engine

CONFIG_DEFAULT_NAME = "kankotri_config.json"


# ----------------------------------------------------------------------
# Position-picker dialog: render a template page, let the user click
# where the name should go, convert that click back to PDF coordinates.
# ----------------------------------------------------------------------
class PositionPickerDialog(tk.Toplevel):
    def __init__(self, parent, template_path, page_number, sample_text="SAMPLE NAME"):
        super().__init__(parent)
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

        # Get screen dimensions
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()

        # Limit dialog size to fit within the screen
        max_width = min(w + 100, screen_width - 100)
        max_height = min(h + 200, screen_height - 100)
        self.geometry(f"{max_width}x{max_height}")
        self.minsize(600, 400)  # Set a minimum size for usability

        # Main layout: Divide into header, preview, and footer
        self.columnconfigure(0, weight=1)
        # Only the preview section is stretchable
        self.rowconfigure(1, weight=1)

        # Header: Fixed size
        header = ttk.Label(
            self,
            text=f"Page {page_number} of {os.path.basename(template_path)} — "
                 f"click where '{sample_text}' should start.",
            wraplength=600,
            anchor="center",
        )
        header.grid(row=0, column=0, padx=8, pady=6, sticky="ew")

        # Preview Section: Scrollable canvas
        preview_frame = ttk.Frame(self)
        preview_frame.grid(row=1, column=0, padx=8, pady=4, sticky="nsew")
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(0, weight=1)

        # Add vertical and horizontal scrollbars
        v_scroll = ttk.Scrollbar(preview_frame, orient="vertical")
        h_scroll = ttk.Scrollbar(preview_frame, orient="horizontal")

        # Create the canvas and configure it with scrollbars
        self.canvas = tk.Canvas(
            preview_frame,
            bg="white",
            cursor="crosshair",
            yscrollcommand=v_scroll.set,
            xscrollcommand=h_scroll.set,
        )
        v_scroll.config(command=self.canvas.yview)
        h_scroll.config(command=self.canvas.xview)

        # Pack the canvas and scrollbars
        self.canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        # Add the image to the canvas
        self.canvas.create_image(0, 0, anchor="nw", image=self.img)

        # Set the scroll region to match the image size
        self.canvas.config(scrollregion=(0, 0, w, h))

        # Bind click event to the canvas
        self.marker = None
        self.canvas.bind("<Button-1>", self._on_click)

        # Footer: Fixed size
        footer = ttk.Frame(self)
        footer.grid(row=2, column=0, padx=8, pady=8, sticky="ew")

        self.coord_label = ttk.Label(footer, text="No point selected yet.")
        self.coord_label.pack(side="left", padx=4)

        self.confirm_btn = ttk.Button(
            footer, text="Confirm position", command=self._confirm, state="disabled"
        )
        self.confirm_btn.pack(side="right", padx=4)

        ttk.Button(footer, text="Cancel", command=self.destroy).pack(
            side="right", padx=4
        )

        # Center the dialog on the screen
        self.update_idletasks()
        x = (screen_width - self.winfo_width()) // 2
        y = (screen_height - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def _on_click(self, event):
        if self.marker:
            self.canvas.delete(self.marker)
        r = 4
        self.marker = self.canvas.create_oval(
            event.x - r, event.y - r, event.x + r, event.y + r, outline="red", width=2
        )
        px, py = pdf_engine.canvas_point_to_pdf_point(
            event.x, event.y, self.zoom)
        self.pdf_point = (px, py)
        self.coord_label.config(
            text=f"Selected PDF point: x={px:.1f}, y={py:.1f}")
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
        self.title(f"Configure template for Invitation Type = {type_value!r}")
        self.result = None
        self.source_folder = source_folder
        self.resizable(False, False)

        existing = existing or {}

        frm = ttk.Frame(self, padding=10)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Template PDF:").grid(row=0, column=0, sticky="w")
        self.template_var = tk.StringVar(value=existing.get("template", ""))
        ttk.Entry(frm, textvariable=self.template_var, width=45,
                  state="readonly").grid(row=0, column=1, padx=4)
        ttk.Button(frm, text="Browse...",
                   command=self._browse_template).grid(row=0, column=2)

        ttk.Label(frm, text="Page number (name page):").grid(
            row=1, column=0, sticky="w", pady=(8, 0))
        self.page_var = tk.IntVar(value=existing.get("page", 1))
        ttk.Spinbox(frm, from_=1, to=999, textvariable=self.page_var, width=8).grid(
            row=1, column=1, sticky="w", pady=(8, 0)
        )

        ttk.Label(frm, text="Font size:").grid(row=2, column=0, sticky="w")
        self.fontsize_var = tk.DoubleVar(value=existing.get("fontsize", 20))
        ttk.Spinbox(frm, from_=4, to=200, textvariable=self.fontsize_var, width=8).grid(
            row=2, column=1, sticky="w"
        )

        ttk.Label(frm, text="Alignment at the clicked point:").grid(
            row=3, column=0, sticky="w")
        self.align_var = tk.StringVar(value=existing.get("align", "center"))
        ttk.Combobox(
            frm, textvariable=self.align_var, values=[
                "left", "center", "right"],
            state="readonly", width=10
        ).grid(row=3, column=1, sticky="w")

        self.pos_label = ttk.Label(
            frm,
            text=self._pos_text(existing.get("x"), existing.get("y")),
        )
        self.pos_label.grid(row=4, column=0, columnspan=3,
                            sticky="w", pady=(8, 0))
        self.x = existing.get("x")
        self.y = existing.get("y")

        ttk.Button(frm, text="Preview page / click to set position", command=self._pick_position).grid(
            row=5, column=0, columnspan=3, pady=8
        )

        btns = ttk.Frame(frm)
        btns.grid(row=6, column=0, columnspan=3, pady=(4, 0))
        ttk.Button(btns, text="Save", command=self._save).grid(
            row=0, column=0, padx=4)
        ttk.Button(btns, text="Cancel", command=self.destroy).grid(
            row=0, column=1, padx=4)

        self.grab_set()

    def _pos_text(self, x, y):
        if x is None or y is None:
            return "Name position: not set yet"
        return f"Name position: x={x:.1f}, y={y:.1f}"

    def _browse_template(self):
        start_dir = self.source_folder if self.source_folder and os.path.isdir(
            self.source_folder) else os.getcwd()
        path = filedialog.askopenfilename(
            title="Choose template PDF (from your source folder)",
            initialdir=start_dir,
            filetypes=[("PDF files", "*.pdf")],
        )
        if path:
            self.template_var.set(path)

    def _pick_position(self):
        template = self.template_var.get()
        if not template or not os.path.isfile(template):
            messagebox.showwarning(
                "Pick a template first", "Choose the template PDF before setting a position.")
            return
        try:
            page_num = int(self.page_var.get())
        except (tk.TclError, ValueError):
            messagebox.showwarning(
                "Invalid page", "Enter a valid page number first.")
            return
        dlg = PositionPickerDialog(self, template, page_num)
        self.wait_window(dlg)
        if dlg.result:
            self.x, self.y = dlg.result
            self.pos_label.config(text=self._pos_text(self.x, self.y))

    def _save(self):
        template = self.template_var.get()
        if not template or not os.path.isfile(template):
            messagebox.showwarning(
                "Missing template", "Please choose a template PDF.")
            return
        if self.x is None or self.y is None:
            messagebox.showwarning(
                "Missing position", "Please set the name position (preview + click).")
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
class KankotriApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Kankotri Invitation Generator")
        self.geometry("780x620")

        self.config_path = None
        # {str(type_value): {template, page, x, y, fontsize, align}}
        self.mappings = {}

        self._build_menu()

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=6, pady=6)

        self.tab1 = ttk.Frame(self.nb)
        self.tab2 = ttk.Frame(self.nb)
        self.tab3 = ttk.Frame(self.nb)
        self.nb.add(self.tab1, text="1. Guest List")
        self.nb.add(self.tab2, text="2. Template Mapping")
        self.nb.add(self.tab3, text="3. Generate")

        self._build_tab1()
        self._build_tab2()
        self._build_tab3()

    # ---------------- Menu / config persistence ----------------
    def _build_menu(self):
        menubar = tk.Menu(self)
        filemenu = tk.Menu(menubar, tearoff=0)
        filemenu.add_command(label="Save configuration...",
                             command=self._save_config)
        filemenu.add_command(label="Load configuration...",
                             command=self._load_config)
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
        # combobox values look like "B : Name" -> we stored col index in self._col_lookup
        val = var.get()
        return self._col_lookup.get(val)

    def _save_config(self):
        path = filedialog.asksaveasfilename(
            title="Save configuration",
            defaultextension=".json",
            initialfile=CONFIG_DEFAULT_NAME,
            filetypes=[("JSON", "*.json")],
        )
        if not path:
            return
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self._gather_config(), f, indent=2, ensure_ascii=False)
        self.config_path = path
        messagebox.showinfo("Saved", f"Configuration saved to:\n{path}")

    def _load_config(self):
        path = filedialog.askopenfilename(
            title="Load configuration", filetypes=[("JSON", "*.json")])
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

    # ---------------- Tab 1: Guest List ----------------
    def _build_tab1(self):
        f = ttk.Frame(self.tab1, padding=10)
        f.pack(fill="both", expand=True)

        self.excel_path_var = tk.StringVar()
        self.sheet_var = tk.StringVar()
        self.header_row_var = tk.IntVar(value=2)
        self.data_start_row_var = tk.IntVar(value=3)
        self.name_col_var = tk.StringVar()
        self.type_col_var = tk.StringVar()
        self._col_lookup = {}

        r = 0
        ttk.Label(f, text="Guest list Excel file:").grid(
            row=r, column=0, sticky="w")
        ttk.Entry(f, textvariable=self.excel_path_var, width=55,
                  state="readonly").grid(row=r, column=1, padx=4)
        ttk.Button(f, text="Browse...", command=self._browse_excel).grid(
            row=r, column=2)
        r += 1

        ttk.Label(f, text="Sheet:").grid(
            row=r, column=0, sticky="w", pady=(8, 0))
        self.sheet_combo = ttk.Combobox(
            f, textvariable=self.sheet_var, state="readonly", width=30)
        self.sheet_combo.grid(row=r, column=1, sticky="w", pady=(8, 0))
        r += 1

        ttk.Label(f, text="Header row (where column titles live):").grid(
            row=r, column=0, sticky="w", pady=(8, 0))
        ttk.Spinbox(f, from_=1, to=999, textvariable=self.header_row_var, width=8).grid(
            row=r, column=1, sticky="w", pady=(8, 0)
        )
        r += 1

        ttk.Label(f, text="Data starts at row:").grid(
            row=r, column=0, sticky="w")
        ttk.Spinbox(f, from_=1, to=9999, textvariable=self.data_start_row_var, width=8).grid(
            row=r, column=1, sticky="w"
        )
        r += 1

        ttk.Button(f, text="Load column headers", command=self._load_headers).grid(
            row=r, column=0, pady=10, sticky="w"
        )
        r += 1

        ttk.Label(f, text="Name column:").grid(row=r, column=0, sticky="w")
        self.name_combo = ttk.Combobox(
            f, textvariable=self.name_col_var, state="readonly", width=35)
        self.name_combo.grid(row=r, column=1, sticky="w")
        r += 1

        ttk.Label(f, text="Invitation Type column:").grid(
            row=r, column=0, sticky="w")
        self.type_combo = ttk.Combobox(
            f, textvariable=self.type_col_var, state="readonly", width=35)
        self.type_combo.grid(row=r, column=1, sticky="w")
        r += 1

        ttk.Button(f, text="Preview parsed rows", command=self._preview_rows).grid(
            row=r, column=0, pady=10, sticky="w")
        r += 1

        self.preview_box = tk.Text(f, height=14, width=85)
        self.preview_box.grid(row=r, column=0, columnspan=3, pady=6)

    def _browse_excel(self):
        path = filedialog.askopenfilename(title="Choose guest list Excel", filetypes=[
                                          ("Excel files", "*.xlsx *.xlsm")])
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
            messagebox.showwarning(
                "Missing info", "Choose the Excel file and sheet first.")
            return
        try:
            cells = excel_engine.read_header_cells(
                self.excel_path_var.get(), self.sheet_var.get(), int(self.header_row_var.get())
            )
        except Exception as e:
            messagebox.showerror("Could not read headers", str(e))
            return
        if not cells:
            messagebox.showwarning(
                "No headers found", "That row looks empty — check the header row number.")
            return
        display_values = [f"{letter} : {value}" for (
            _, letter, value) in cells]
        self._col_lookup = {f"{letter} : {value}": idx for (
            idx, letter, value) in cells}
        self.name_combo["values"] = display_values
        self.type_combo["values"] = display_values

    def _current_tab1_selection(self):
        name_col = self._col_lookup.get(self.name_col_var.get())
        type_col = self._col_lookup.get(self.type_col_var.get())
        return name_col, type_col

    def _preview_rows(self):
        name_col, type_col = self._current_tab1_selection()
        if not name_col or not type_col:
            messagebox.showwarning(
                "Missing columns", "Load headers and pick the Name / Invitation Type columns.")
            return
        try:
            rows = excel_engine.read_rows(
                self.excel_path_var.get(), self.sheet_var.get(),
                int(self.data_start_row_var.get()), name_col, type_col
            )
        except Exception as e:
            messagebox.showerror("Could not read rows", str(e))
            return
        self.preview_box.delete("1.0", tk.END)
        self.preview_box.insert(
            tk.END, f"Parsed {len(rows)} guest row(s). First 15 shown:\n\n")
        for row in rows[:15]:
            flag = "  <-- MISSING NAME" if not row["name"] else ""
            self.preview_box.insert(
                tk.END, f"Row {row['row']}: name='{row['name']}'  type={row['type']!r}{flag}\n")
        types = excel_engine.unique_types(rows)
        self.preview_box.insert(
            tk.END, f"\nUnique invitation types found: {types}\n")

    # ---------------- Tab 2: Template Mapping ----------------
    def _build_tab2(self):
        f = ttk.Frame(self.tab2, padding=10)
        f.pack(fill="both", expand=True)

        self.source_folder_var = tk.StringVar()

        r = 0
        ttk.Label(f, text="Source template folder (read-only — never written to):").grid(
            row=r, column=0, sticky="w", columnspan=2
        )
        r += 1
        ttk.Entry(f, textvariable=self.source_folder_var, width=55,
                  state="readonly").grid(row=r, column=0, padx=4, sticky="w")
        ttk.Button(f, text="Browse...", command=self._browse_source_folder).grid(
            row=r, column=1)
        r += 1

        ttk.Button(f, text="Scan invitation types from Guest List tab", command=self._refresh_type_table).grid(
            row=r, column=0, pady=10, sticky="w"
        )
        r += 1

        columns = ("type", "template", "page", "position", "fontsize", "align")
        self.tree = ttk.Treeview(
            f, columns=columns, show="headings", height=10)
        for col, label, w in [
            ("type", "Invitation Type", 110),
            ("template", "Template file", 220),
            ("page", "Page", 50),
            ("position", "Position", 120),
            ("fontsize", "Font size", 70),
            ("align", "Align", 60),
        ]:
            self.tree.heading(col, text=label)
            self.tree.column(col, width=w)
        self.tree.grid(row=r, column=0, columnspan=2, pady=6, sticky="nsew")
        r += 1

        ttk.Button(f, text="Configure selected type", command=self._configure_selected).grid(
            row=r, column=0, pady=6, sticky="w"
        )
        self.tree.bind("<Double-1>", lambda e: self._configure_selected())

    def _browse_source_folder(self):
        path = filedialog.askdirectory(title="Choose source template folder")
        if path:
            self.source_folder_var.set(path)

    def _refresh_type_table(self):
        name_col, type_col = self._current_tab1_selection()
        if not name_col or not type_col:
            # Allow loading an already-saved config with no live Excel scan yet.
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
        # keep any previously-configured types too, in case they're not in this particular scan
        for t in self.mappings:
            if t not in types:
                types.append(t)
        self._redraw_type_table(types)

    def _redraw_type_table(self, type_values):
        self.tree.delete(*self.tree.get_children())
        for t in type_values:
            m = self.mappings.get(str(t))
            if m:
                pos = f"{m['x']:.0f}, {m['y']:.0f}"
                self.tree.insert("", "end", iid=str(t), values=(
                    t, os.path.basename(
                        m["template"]), m["page"], pos, m["fontsize"], m["align"]
                ))
            else:
                self.tree.insert("", "end", iid=str(t), values=(
                    t, "— not configured —", "", "", "", ""))

    def _configure_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning(
                "Nothing selected", "Select an invitation type row first.")
            return
        type_value = sel[0]
        existing = self.mappings.get(type_value)
        dlg = MappingDialog(
            self, self.source_folder_var.get(), type_value, existing)
        self.wait_window(dlg)
        if dlg.result:
            self.mappings[type_value] = dlg.result
            self._redraw_type_table_preserving()

    def _redraw_type_table_preserving(self):
        current_types = [self.tree.item(i, "values")[0]
                         for i in self.tree.get_children()]
        self._redraw_type_table(current_types)

    # ---------------- Tab 3: Generate ----------------
    def _build_tab3(self):
        f = ttk.Frame(self.tab3, padding=10)
        f.pack(fill="both", expand=True)

        self.target_folder_var = tk.StringVar()
        self.prefix_var = tk.StringVar()
        self.suffix_var = tk.StringVar()
        self.font_file_var = tk.StringVar()

        r = 0
        ttk.Label(f, text="Target output folder:").grid(
            row=r, column=0, sticky="w")
        ttk.Entry(f, textvariable=self.target_folder_var, width=55,
                  state="readonly").grid(row=r, column=1, padx=4)
        ttk.Button(f, text="Browse...", command=self._browse_target_folder).grid(
            row=r, column=2)
        r += 1

        ttk.Label(f, text="Filename prefix (optional):").grid(
            row=r, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(f, textvariable=self.prefix_var, width=25).grid(
            row=r, column=1, sticky="w", pady=(8, 0))
        r += 1

        ttk.Label(f, text="Filename suffix (optional):").grid(
            row=r, column=0, sticky="w")
        ttk.Entry(f, textvariable=self.suffix_var, width=25).grid(
            row=r, column=1, sticky="w")
        r += 1

        ttk.Label(f, text="Custom font file (.ttf) — optional,\nneeded for non-English scripts e.g. Gujarati:").grid(
            row=r, column=0, sticky="w", pady=(8, 0)
        )
        ttk.Entry(f, textvariable=self.font_file_var, width=45,
                  state="readonly").grid(row=r, column=1, pady=(8, 0))
        ttk.Button(f, text="Browse...", command=self._browse_font_file).grid(
            row=r, column=2, pady=(8, 0))
        r += 1

        btns = ttk.Frame(f)
        btns.grid(row=r, column=0, columnspan=3, pady=14)
        ttk.Button(btns, text="Validate", command=self._validate).grid(
            row=0, column=0, padx=4)
        ttk.Button(btns, text="Generate All", command=self._generate_all).grid(
            row=0, column=1, padx=4)
        r += 1

        self.log_box = tk.Text(f, height=20, width=90)
        self.log_box.grid(row=r, column=0, columnspan=3, pady=6)
        scroll = ttk.Scrollbar(f, command=self.log_box.yview)
        self.log_box.configure(yscrollcommand=scroll.set)

    def _browse_target_folder(self):
        path = filedialog.askdirectory(title="Choose target output folder")
        if path:
            self.target_folder_var.set(path)

    def _browse_font_file(self):
        path = filedialog.askopenfilename(title="Choose font file", filetypes=[
                                          ("TrueType font", "*.ttf")])
        if path:
            self.font_file_var.set(path)

    def _log(self, msg):
        self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)
        self.update_idletasks()

    def _load_current_rows(self):
        name_col, type_col = self._current_tab1_selection()
        if not name_col or not type_col:
            raise RuntimeError(
                "Go to the Guest List tab and pick the Name / Invitation Type columns first.")
        return excel_engine.read_rows(
            self.excel_path_var.get(), self.sheet_var.get(),
            int(self.data_start_row_var.get()), name_col, type_col
        )

    def _validate(self):
        self.log_box.delete("1.0", tk.END)
        problems = []

        if not self.excel_path_var.get():
            problems.append("No guest list Excel file chosen.")
        if not self.source_folder_var.get() or not os.path.isdir(self.source_folder_var.get()):
            problems.append(
                "Source template folder is not set or doesn't exist.")
        if not self.target_folder_var.get() or not os.path.isdir(self.target_folder_var.get()):
            problems.append(
                "Target output folder is not set or doesn't exist.")
        if (self.source_folder_var.get() and self.target_folder_var.get()
                and os.path.abspath(self.source_folder_var.get()) == os.path.abspath(self.target_folder_var.get())):
            problems.append(
                "Source and target folders must be different (source is read-only).")

        try:
            rows = self._load_current_rows()
        except Exception as e:
            problems.append(str(e))
            rows = []

        missing_name_rows = [r["row"] for r in rows if not r["name"]]
        if missing_name_rows:
            problems.append(
                f"Rows with a type but no name (will be skipped): {missing_name_rows}")

        types_present = excel_engine.unique_types(rows)
        unmapped = [t for t in types_present if str(t) not in self.mappings]
        if unmapped:
            problems.append(
                f"No template mapping configured for invitation type(s): {unmapped}")

        for t in types_present:
            m = self.mappings.get(str(t))
            if m and not os.path.isfile(m["template"]):
                problems.append(
                    f"Type {t!r}: template file no longer exists at {m['template']}")

        if self.font_file_var.get() and not os.path.isfile(self.font_file_var.get()):
            problems.append(
                "Custom font file path is set but the file doesn't exist.")

        if problems:
            self._log("VALIDATION FOUND ISSUES:\n")
            for p in problems:
                self._log(" - " + p)
        else:
            self._log(
                f"Validation passed. {len(rows)} guest row(s) ready to generate.")
        return not problems, rows

    def _generate_all(self):
        ok, rows = self._validate()
        if not ok:
            self._log("\nFix the issues above before generating.")
            return

        target_folder = self.target_folder_var.get()
        prefix = self.prefix_var.get() or ""
        suffix = self.suffix_var.get() or ""
        fontfile = self.font_file_var.get() or None

        self._log("\n--- Generating ---")
        success, skipped = 0, 0
        for row in rows:
            name = row["name"]
            type_value = row["type"]
            if not name:
                self._log(f"Row {row['row']}: SKIPPED (no name)")
                skipped += 1
                continue
            m = self.mappings.get(str(type_value))
            if not m:
                self._log(
                    f"Row {row['row']} ({name}): SKIPPED (no mapping for type {type_value!r})")
                skipped += 1
                continue
            try:
                filename = f"{prefix}{pdf_engine.sanitize_filename(name)}{suffix}.pdf"
                output_path = pdf_engine.unique_target_path(
                    target_folder, filename)
                pdf_engine.generate_invite(
                    template_path=m["template"],
                    page_number=m["page"],
                    text=name,
                    x=m["x"], y=m["y"],
                    fontsize=m["fontsize"],
                    align=m["align"],
                    output_path=output_path,
                    fontfile=fontfile,
                )
                self._log(
                    f"Row {row['row']} ({name}): OK -> {os.path.basename(output_path)}")
                success += 1
            except Exception as e:
                self._log(f"Row {row['row']} ({name}): FAILED - {e}")
                skipped += 1

        self._log(
            f"\nDone. {success} generated, {skipped} skipped. Output folder:\n{target_folder}")
        messagebox.showinfo(
            "Generation complete", f"{success} invitation(s) generated.\n{skipped} skipped — see log.")


if __name__ == "__main__":
    app = KankotriApp()
    app.mainloop()
