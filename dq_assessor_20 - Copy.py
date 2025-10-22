# dq_assessor.py
# DQ Assessment Tools - Version 2.0 - 2025
# Designed & Developed by DIVMES - BIMA KOR
# Python 3.10
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from tkinter import font as tkfont
import pandas as pd
import os
import re
import datetime
import threading

# Try to import PDF library (optional)
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas as pdfcanvas
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet
    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False

# ------------------------------
# Utilities
# ------------------------------
def humanize_pct(x):
    return f"{x:.2f}%"

def safe_filename(s):
    return "".join([c if c.isalnum() or c in " ._-" else "_" for c in s])

# ------------------------------
# DQ Calculation Engine
# ------------------------------
class DQEngine:
    @staticmethod
    def completeness(series):
        total = len(series)
        filled = series.dropna().astype(str).replace('', pd.NA).dropna().shape[0]
        if total == 0: return 0.0
        return (filled / total) * 100

    @staticmethod
    def uniqueness(series):
        total = len(series)
        if total == 0: return 0.0
        unique_count = series.dropna().astype(str).replace('', pd.NA).dropna().nunique()
        return (unique_count / total) * 100

    @staticmethod
    def validity(series, rule):
        """
        rule: dict with keys: type ('regex' or 'list') and value (pattern or list)
        """
        total = len(series)
        if total == 0: return 0.0
        s = series.fillna("").astype(str)
        valid = 0
        if rule is None:
            return 0.0
        if rule.get("type") == "regex":
            pattern = rule.get("value")
            try:
                prog = re.compile(pattern)
            except Exception:
                return 0.0
            for v in s:
                if v == "":
                    # treat empty as invalid for validity metric
                    continue
                if prog.fullmatch(v):
                    valid += 1
        elif rule.get("type") == "list":
            allowed = set([str(x).strip() for x in rule.get("value", [])])
            for v in s:
                if v == "":
                    continue
                if str(v).strip() in allowed:
                    valid += 1
        else:
            return 0.0
        return (valid / total) * 100

# ------------------------------
# Main Application GUI
# ------------------------------
class DQApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DQ Assessment Tools - Version 2.0 - 2025")
        # initial scaling
        self.scale = 1.0
        self.base_font = ("Segoe UI", 10)
        self.title_font = ("Segoe UI", 14, "bold", "italic")

        # Data holders
        self.loaded_file = None
        self.xlsx_obj = None
        self.available_sheets = []
        self.selected_sheets = []
        self.current_df = pd.DataFrame()
        self.preview_columns = []
        # attribute config: dict col -> {"completeness":bool, "uniqueness":bool, "validity":bool, "rule":{...}}
        self.attr_config = {}
        # track file kind: 'excel' or 'text'
        self.file_kind = None

        # Build UI
        self.build_ui()
        self.apply_scaling()

    def build_ui(self):
        # Main container with canvas to allow scroll (both directions)
        self.container = ttk.Frame(self.root)
        self.container.pack(fill='both', expand=True)

        # Top: Title bar
        title_frame = ttk.Frame(self.container)
        title_frame.pack(fill='x', padx=6, pady=6)
        self.title_label = ttk.Label(title_frame, text="DQ Assessment Tools", font=self.title_font)
        self.title_label.pack(side='left')
        # capture title color for footer use
        _style = ttk.Style()
        self.title_fg = _style.lookup("TLabel", "foreground")
        self.title_inactive_fg = _style.lookup("TLabel", "foreground", ("disabled",)) or self.title_fg

        main_pane = ttk.Panedwindow(self.container, orient=tk.HORIZONTAL)
        main_pane.pack(fill='both', expand=True, padx=6, pady=6)

        # Left pane: Controls
        left_frame = ttk.Frame(main_pane, width=360)
        main_pane.add(left_frame, weight=0)

        # Right pane: Preview & Draft Report
        right_frame = ttk.Frame(main_pane)
        main_pane.add(right_frame, weight=1)

        # --------------- Left controls ---------------
        up_frame = ttk.Labelframe(left_frame, text="1) Upload & Select Sheets")
        up_frame.pack(fill='x', padx=4, pady=4)
        ttk.Button(up_frame, text="Upload File", command=self.upload_file).pack(fill='x', padx=4, pady=4)

        self.file_info_lbl = ttk.Label(up_frame, text="No file loaded")
        self.file_info_lbl.pack(fill='x', padx=4, pady=2)

        sheets_frame = ttk.Frame(up_frame)
        sheets_frame.pack(fill='both', padx=4, pady=2)
        ttk.Label(sheets_frame, text="Available Sheets:").pack(anchor='w')
        self.sheet_listbox = tk.Listbox(sheets_frame, selectmode='multiple', height=6, exportselection=False)
        self.sheet_listbox.pack(fill='both', expand=True, padx=2, pady=2)
        ttk.Button(sheets_frame, text="Load Selected Sheet(s)", command=self.load_selected_sheets).pack(pady=4)

        # Attributes management
        attr_frame = ttk.Labelframe(left_frame, text="2) Attribute Management")
        attr_frame.pack(fill='both', padx=4, pady=4, expand=False)
        sel_attr_frame = ttk.Frame(attr_frame)
        sel_attr_frame.pack(fill='both', padx=2, pady=2)
        ttk.Label(sel_attr_frame, text="Attributes:").pack(anchor='w')
        self.attr_listbox = tk.Listbox(sel_attr_frame, selectmode='extended', height=8, exportselection=False)
        self.attr_listbox.pack(fill='both', expand=True, padx=2, pady=2)
        btns_attr = ttk.Frame(attr_frame)
        btns_attr.pack(fill='x', padx=2, pady=2)
        ttk.Button(btns_attr, text="Select All", command=self.select_all_attributes).pack(side='left', padx=2)
        ttk.Button(btns_attr, text="Clear Attributes", command=self.clear_attributes).pack(side='left', padx=2)
        ttk.Button(btns_attr, text="Preview Selected", command=self.preview_selected_columns).pack(side='left', padx=2)

        # --------------- Row selection ---------------
        rowsel_frame = ttk.Labelframe(left_frame, text="3) Row Selection (Optional)")
        rowsel_frame.pack(fill='x', padx=4, pady=4)
        ttk.Label(rowsel_frame, text="Filter by first column value:").pack(anchor='w', padx=4)
        self.row_filter_var = tk.StringVar()
        self.row_filter_combo = ttk.Combobox(rowsel_frame, textvariable=self.row_filter_var, state='readonly')
        self.row_filter_combo.pack(fill='x', padx=4, pady=4)
        # Side-by-side equal-width buttons
        rf_btns = ttk.Frame(rowsel_frame)
        rf_btns.pack(fill='x', padx=4, pady=2)
        ttk.Button(rf_btns, text="Apply Row Filter", command=self.apply_row_filter).pack(side='left', expand=True, fill='x', padx=(0,2))
        ttk.Button(rf_btns, text="Clear Row Filter", command=self.clear_row_filter).pack(side='left', expand=True, fill='x', padx=(2,0))

        # --------------- DQ actions ---------------
        action_frame = ttk.Labelframe(left_frame, text="4) Analysis & Actions")
        action_frame.pack(fill='x', padx=4, pady=4)
        # Place data view buttons ABOVE weights
        ttk.Button(action_frame, text="View Complete Data", command=self.view_complete_data).pack(fill='x', padx=4, pady=2)
        ttk.Button(action_frame, text="View Valid Data", command=self.view_valid_data).pack(fill='x', padx=4, pady=2)

        # Weights configuration for DQ Score
        weights_frame = ttk.Labelframe(action_frame, text="Dimension Weights (Total = 1.00)")
        weights_frame.pack(fill='x', padx=4, pady=(0,4))
        # Styles for weight entries (normal vs invalid)
        self.weight_entry_style_normal = "Weight.TEntry"
        self.weight_entry_style_invalid = "WeightInvalid.TEntry"
        style = ttk.Style(self.root)
        try:
            # Keep normal entry using theme defaults (no background override)
            style.configure(self.weight_entry_style_normal, foreground='black')
            # Invalid: only change text color to red, keep background as default
            style.configure(self.weight_entry_style_invalid, foreground='red')
        except Exception:
            pass
        self.use_custom_weights_var = tk.BooleanVar(value=False)
        use_cb = ttk.Checkbutton(weights_frame, text="Use custom weights (0.00 - 1.00)", variable=self.use_custom_weights_var)
        use_cb.grid(row=0, column=0, columnspan=2, sticky='w', padx=4, pady=(4,2))
        ttk.Label(weights_frame, text="Completeness:").grid(row=1, column=0, sticky='w', padx=4, pady=2)
        ttk.Label(weights_frame, text="Uniqueness:").grid(row=2, column=0, sticky='w', padx=4, pady=2)
        ttk.Label(weights_frame, text="Validity:").grid(row=3, column=0, sticky='w', padx=4, pady=2)
        self.weight_comp_var = tk.StringVar(value="")
        self.weight_uniq_var = tk.StringVar(value="")
        self.weight_valid_var = tk.StringVar(value="")
        self.weight_comp_entry = ttk.Entry(weights_frame, textvariable=self.weight_comp_var, width=10, style=self.weight_entry_style_normal)
        self.weight_uniq_entry = ttk.Entry(weights_frame, textvariable=self.weight_uniq_var, width=10, style=self.weight_entry_style_normal)
        self.weight_valid_entry = ttk.Entry(weights_frame, textvariable=self.weight_valid_var, width=10, style=self.weight_entry_style_normal)
        self.weight_comp_entry.grid(row=1, column=1, sticky='w', padx=4, pady=2)
        self.weight_uniq_entry.grid(row=2, column=1, sticky='w', padx=4, pady=2)
        self.weight_valid_entry.grid(row=3, column=1, sticky='w', padx=4, pady=(2,6))
        # Bind changes to update styles live
        def _bind_weight_var(var):
            try:
                var.trace_add('write', lambda *_: self.update_weight_entry_styles())
            except Exception:
                pass
        _bind_weight_var(self.weight_comp_var)
        _bind_weight_var(self.weight_uniq_var)
        _bind_weight_var(self.weight_valid_var)
        for i in range(2):
            weights_frame.grid_columnconfigure(i, weight=1)

        # DQ Score button BELOW the Weights section
        ttk.Button(action_frame, text="DQ Score", command=self.run_dq_score).pack(fill='x', padx=4, pady=6)

        # Export
        export_frame = ttk.Labelframe(left_frame, text="5) Save Preview & Report")
        export_frame.pack(fill='x', padx=4, pady=4)
        ttk.Button(export_frame, text="Save Preview", command=self.save_preview).pack(fill='x', padx=4, pady=4)
        ttk.Button(export_frame, text="Save Report", command=self.save_report).pack(fill='x', padx=4, pady=4)

        # Footer
        footer_frame = ttk.Frame(left_frame)
        footer_frame.pack(fill='both', expand=True, padx=4, pady=6)
        self.footer_label = ttk.Label(footer_frame, text="Designed & Developed by Sofan Hadi", anchor='center', foreground=self.title_inactive_fg)
        self.footer_label.configure(font=("Segoe UI", self.base_font[1], "italic"))
        self.footer_label.pack(side='bottom', pady=6)

        # --------------- Right area: Preview & Draft report ---------------
        # Upper: Preview
        preview_frame = ttk.Labelframe(right_frame, text="Preview (Double-click header to configure dimensions)")
        preview_frame.pack(fill='both', expand=True, padx=4, pady=4)

        # Treeview with scrollbars
        self.tree_container = ttk.Frame(preview_frame)
        self.tree_container.pack(fill='both', expand=True)
        self.tree = ttk.Treeview(self.tree_container, show='headings')
        vsb = ttk.Scrollbar(self.tree_container, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(self.tree_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        self.tree_container.grid_rowconfigure(0, weight=1)
        self.tree_container.grid_columnconfigure(0, weight=1)

        # Bind header double-click
        self.tree.bind("<Double-1>", self.on_tree_double_click_header)

        # Preview options
        preview_opts = ttk.Frame(preview_frame)
        preview_opts.pack(fill='x', padx=2, pady=2)
        ttk.Label(preview_opts, text="Order columns:").pack(side='left')
        self.col_order_var = tk.StringVar(value="Excel Base")
        ttk.Combobox(preview_opts, textvariable=self.col_order_var, values=["Excel Base", "Alphabetic Base", "Click Base"], state='readonly', width=16).pack(side='left', padx=4)
        ttk.Button(preview_opts, text="Apply Order", command=self.apply_column_order).pack(side='left', padx=4)
        # Displayed Attributes control
        attr_box = ttk.Frame(preview_opts)
        attr_box.pack(side='left', padx=12)
        ttk.Label(attr_box, text="Displayed Attributes:").pack(side='left')
        # Default: Limited to 10 attributes
        self.attr_display_mode = tk.StringVar(value="Limited to only ... attributes")
        self.attr_display_combo = ttk.Combobox(attr_box, textvariable=self.attr_display_mode, state='readonly', width=28,
            values=["Based on the selected attributes", "Limited to only ... attributes"])
        self.attr_display_combo.pack(side='left', padx=4)
        self.attr_display_combo.bind("<<ComboboxSelected>>", lambda e: self._on_display_mode_change('attr'))
        self.attr_display_limit = tk.StringVar(value="10")
        self.attr_limit_entry = ttk.Entry(attr_box, textvariable=self.attr_display_limit, width=6, state='normal')
        self.attr_limit_entry.pack(side='left')
        self.attr_limit_entry.bind('<FocusOut>', lambda e: self.refresh_preview())
        self.attr_limit_entry.bind('<Return>', lambda e: self.refresh_preview())
        # Displayed Rows control
        rows_box = ttk.Frame(preview_opts)
        rows_box.pack(side='left', padx=12)
        ttk.Label(rows_box, text="Displayed Rows:").pack(side='left')
        # Default: Limited to 200 rows
        self.row_display_mode = tk.StringVar(value="Limited to only ... rows")
        self.row_display_combo = ttk.Combobox(rows_box, textvariable=self.row_display_mode, state='readonly', width=26,
            values=["Based on the selected rows", "Limited to only ... rows"])
        self.row_display_combo.pack(side='left', padx=4)
        self.row_display_combo.bind("<<ComboboxSelected>>", lambda e: self._on_display_mode_change('row'))
        self.row_display_limit = tk.StringVar(value="200")
        self.row_limit_entry = ttk.Entry(rows_box, textvariable=self.row_display_limit, width=6, state='normal')
        self.row_limit_entry.pack(side='left')
        self.row_limit_entry.bind('<FocusOut>', lambda e: self.refresh_preview())
        self.row_limit_entry.bind('<Return>', lambda e: self.refresh_preview())
        # Zoom dropdown moved here (right aligned)
        zoom_box = ttk.Frame(preview_opts)
        zoom_box.pack(side='right')
        ttk.Label(zoom_box, text="Zoom:").pack(side='left', padx=(0,4))
        self.zoom_var = tk.StringVar(value="100%")
        zoom_values = [f"{p}%" for p in range(50, 151, 10)]
        self.zoom_combo = ttk.Combobox(zoom_box, textvariable=self.zoom_var, values=zoom_values, state='readonly', width=6)
        self.zoom_combo.pack(side='left')
        self.zoom_combo.bind("<<ComboboxSelected>>", self.on_zoom_combo)

        # Lower: Draft report
        report_frame = ttk.Labelframe(right_frame, text="Draft Report")
        report_frame.pack(fill='both', expand=False, padx=4, pady=4)
        # Header text
        self.report_text = tk.Text(report_frame, height=6, wrap='word')
        self.report_text.pack(fill='x', expand=False, padx=2, pady=(2, 6))
        self.report_text.configure(state='disabled')
        # Per-attribute score table
        table_container = ttk.Frame(report_frame)
        table_container.pack(fill='both', expand=True, padx=2, pady=2)
        self.report_table = ttk.Treeview(table_container, show='headings', height=10)
        rtv_vsb = ttk.Scrollbar(table_container, orient='vertical', command=self.report_table.yview)
        rtv_hsb = ttk.Scrollbar(table_container, orient='horizontal', command=self.report_table.xview)
        self.report_table.configure(yscrollcommand=rtv_vsb.set, xscrollcommand=rtv_hsb.set)
        self.report_table.grid(row=0, column=0, sticky='nsew')
        rtv_vsb.grid(row=0, column=1, sticky='ns')
        rtv_hsb.grid(row=1, column=0, sticky='ew')
        table_container.grid_rowconfigure(0, weight=1)
        table_container.grid_columnconfigure(0, weight=1)

        # Zoom via CTRL + MouseWheel (basic)
        self.root.bind_all("<Control-MouseWheel>", self.ctrl_mousewheel)
        self.root.bind_all("<Control-Up>", self.ctrl_key_zoom_in)
        self.root.bind_all("<Control-Down>", self.ctrl_key_zoom_out)

    # ------------------------------
    # Scaling / Zoom
    # ------------------------------
    def apply_scaling(self):
        # adjust fonts across widgets
        font_size = int(10 * self.scale)
        title_size = int(14 * self.scale)
        self.base_font = ("Segoe UI", font_size)
        self.title_font = ("Segoe UI", title_size, "bold")
        # update title label font
        # (simple approach: configure few known widgets)
        # More elaborate scaling is possible; UI elements will adapt reasonably
        for widget in self.container.winfo_children():
            try:
                widget.configure(font=self.base_font)
            except Exception:
                pass
        try:
            if hasattr(self, 'title_label'):
                self.title_label.configure(font=self.title_font)
        except Exception:
            pass
        # tree font
        style = ttk.Style()
        style.configure("Treeview", font=self.base_font)
        style.configure("Treeview.Heading", font=self.base_font)
        # report text font
        self.report_text.configure(font=self.base_font)
        # report table font
        try:
            self.report_table.configure()
            style = ttk.Style()
            style.configure("Treeview", font=self.base_font)
            style.configure("Treeview.Heading", font=self.base_font)
        except Exception:
            pass
        try:
            if not self.current_df.empty:
                self.refresh_preview()
        except Exception:
            pass
        # no special footer/logo scaling in base version

    # removed logo handling (Option A revert)


    def _heading_font(self):
        # Try to get the actual Treeview.Heading font. Fallback to base_font.
        try:
            style = ttk.Style(self.root)
            fname = style.lookup("Treeview.Heading", "font")
            if fname:
                return tkfont.nametofont(fname)
        except Exception:
            pass
        return tkfont.Font(root=self.root, font=self.base_font)

    def zoom_in(self):
        self.scale = min(1.5, self.scale * 1.1)
        self.apply_scaling()
        self.update_zoom_combo()

    def zoom_out(self):
        self.scale = max(0.5, self.scale / 1.1)
        self.apply_scaling()
        self.update_zoom_combo()

    def ctrl_mousewheel(self, event):
        if event.delta > 0:
            self.zoom_in()
        else:
            self.zoom_out()

    def ctrl_key_zoom_in(self, event):
        self.zoom_in()

    def ctrl_key_zoom_out(self, event):
        self.zoom_out()

    def on_zoom_combo(self, event):
        try:
            val = self.zoom_var.get().replace('%','')
            pct = int(val)
            self.scale = max(0.5, min(1.5, pct/100.0))
            self.apply_scaling()
        except Exception:
            pass

    def update_zoom_combo(self):
        pct = int(round(self.scale * 100))
        pct = max(50, min(150, pct))
        self.zoom_var.set(f"{pct}%")

    # ------------------------------
    # File / Sheet Handling
    # ------------------------------
    def upload_file(self):
        filepath = filedialog.askopenfilename(filetypes=[
            ("Table files", "*.xlsx *.xlsm *.xls *.csv *.tsv *.txt"),
            ("Excel files", "*.xlsx *.xlsm *.xls"),
            ("CSV/TSV/TXT", "*.csv *.tsv *.txt"),
            ("All files", "*.*")
        ])
        if not filepath:
            return
        def work():
            try:
                ext = os.path.splitext(filepath)[1].lower()
                self.loaded_file = filepath
                if ext in [".xlsx", ".xlsm", ".xls"]:
                    xls = pd.ExcelFile(filepath, engine='openpyxl')
                    self.xlsx_obj = xls
                    self.available_sheets = xls.sheet_names
                    self.file_kind = 'excel'
                    self.sheet_listbox.delete(0, tk.END)
                    for s in self.available_sheets:
                        self.sheet_listbox.insert(tk.END, s)
                    self.file_info_lbl.configure(text=f"Loaded Excel: {os.path.basename(filepath)} ({len(self.available_sheets)} sheet(s))")
                    self.write_report_line(f"File loaded: {os.path.basename(filepath)}")
                elif ext in [".csv", ".tsv", ".txt"]:
                    self.xlsx_obj = None
                    self.available_sheets = []
                    self.file_kind = 'text'
                    read_kwargs = {"dtype": object}
                    if ext == ".tsv":
                        read_kwargs.update({"sep": "\t"})
                        df = pd.read_csv(filepath, **read_kwargs)
                    else:
                        try:
                            df = pd.read_csv(filepath, sep=None, engine='python', **read_kwargs)
                        except Exception:
                            df = pd.read_csv(filepath, **read_kwargs)
                    self.current_df = df
                    self.attr_config = {}
                    self.attr_listbox.delete(0, tk.END)
                    for col in self.current_df.columns:
                        self.attr_listbox.insert(tk.END, col)
                        self.attr_config[col] = {"completeness": True, "uniqueness": False, "validity": False, "rule": None}
                    if self.current_df.shape[1] > 0:
                        first_col = self.current_df.columns[0]
                        vals = sorted(self.current_df[first_col].dropna().astype(str).unique().tolist())
                        self.row_filter_combo['values'] = ["(All)"] + vals
                        self.row_filter_combo.set("(All)")
                    self.preview_columns = list(self.current_df.columns)
                    self.refresh_preview()
                    self.selected_sheets = [os.path.basename(filepath)]
                    self.file_info_lbl.configure(text=f"Loaded Table: {os.path.basename(filepath)} ({len(self.current_df.columns)} col)")
                    self.write_report_line(f"File loaded: {os.path.basename(filepath)}")
                else:
                    raise ValueError(f"Unsupported file type: {ext}")
            except Exception as e:
                messagebox.showerror("Error", f"Gagal membuka file: {e}")
        work()

    def load_selected_sheets(self):
        # If current file is a text table, it has already been loaded in upload_file
        if self.file_kind == 'text' and not self.current_df.empty:
            # Just ensure preview is shown for current_df
            def work():
                self.preview_columns = list(self.current_df.columns)
                self.refresh_preview()
            work()
            return
        if not self.xlsx_obj:
            messagebox.showwarning("No file", "Silakan upload file terlebih dahulu.")
            return
        sel = self.sheet_listbox.curselection()
        if not sel:
            messagebox.showwarning("No sheet", "Pilih minimal 1 sheet.")
            return
        sheets = [self.available_sheets[i] for i in sel]
        def work():
            frames = []
            for s in sheets:
                try:
                    df = pd.read_excel(self.loaded_file, sheet_name=s, engine='openpyxl', dtype=object)
                    df = df.copy()
                    frames.append(df)
                except Exception as e:
                    messagebox.showwarning("Warning", f"Error baca sheet {s}: {e}")
            if not frames:
                messagebox.showerror("Error", "Tidak ada data dibaca dari sheet yang dipilih.")
                return
            self.current_df = pd.concat(frames, ignore_index=True, sort=False)
            self.selected_sheets = sheets
            self.attr_config = {}
            self.attr_listbox.delete(0, tk.END)
            for col in self.current_df.columns:
                self.attr_listbox.insert(tk.END, col)
                self.attr_config[col] = {"completeness": True, "uniqueness": False, "validity": False, "rule": None}
            if self.current_df.shape[1] > 0:
                first_col = self.current_df.columns[0]
                vals = sorted(self.current_df[first_col].dropna().astype(str).unique().tolist())
                self.row_filter_combo['values'] = ["(All)"] + vals
                self.row_filter_combo.set("(All)")
            self.preview_columns = list(self.current_df.columns)
            self.refresh_preview()
            self.write_report_line(f"Loaded sheets: {', '.join(sheets)}")
            self.write_report_line(f"Rows: {len(self.current_df)}, Columns: {len(self.current_df.columns)}")
        work()

    # ------------------------------
    # Attribute selection & preview
    # ------------------------------
    def select_all_attributes(self):
        self.attr_listbox.select_set(0, tk.END)

    def clear_attributes(self):
        self.attr_listbox.select_clear(0, tk.END)
        self.preview_columns = []
        self.refresh_preview()

    def preview_selected_columns(self):
        sel = self.attr_listbox.curselection()
        if not sel:
            messagebox.showinfo("No attributes", "Pilih atribut minimal 1.")
            return
        cols = [self.attr_listbox.get(i) for i in sel]
        self.preview_columns = cols
        self.refresh_preview()
        # Update weight input styles based on new selected attributes
        try:
            self.update_weight_entry_styles()
        except Exception:
            pass

    def refresh_preview(self):
        # update treeview to show preview_columns
        df = self.current_df.copy()
        if self.row_filter_var.get() and self.row_filter_var.get() != "(All)":
            first_col = df.columns[0] if df.shape[1] > 0 else None
            if first_col is not None:
                df = df[df[first_col].astype(str) == self.row_filter_var.get()]
        # determine columns per display setting
        selected_cols = self.preview_columns if self.preview_columns else list(df.columns)
        display_cols = selected_cols
        if hasattr(self, 'attr_display_mode') and self.attr_display_mode.get().startswith("Limited"):
            try:
                n_attr = int(self.attr_display_limit.get())
                if n_attr < 1 or n_attr > len(selected_cols):
                    messagebox.showerror("Error", "Error. Please check your entries again!")
                    return
                display_cols = selected_cols[:n_attr]
            except Exception:
                messagebox.showerror("Error", "Error. Please check your entries again!")
                return
        # clear tree
        for c in self.tree.get_children():
            self.tree.delete(c)
        self.tree["columns"] = display_cols
        # set headings and widths
        heading_font = self._heading_font()
        for col in display_cols:
            self.tree.heading(col, text=col)
            hdr_w = heading_font.measure(col) + int(36 * self.scale)
            min_w = max(60, hdr_w)
            self.tree.column(col, width=min_w, minwidth=min_w, stretch=False)
        # decide row count to display
        if hasattr(self, 'row_display_mode') and self.row_display_mode.get().startswith("Limited"):
            max_rows = 200
            try:
                n_rows = int(self.row_display_limit.get())
                total_rows = len(df)
                if n_rows < 1 or n_rows > total_rows:
                    messagebox.showerror("Error", "Error. Please check your entries again!")
                    return
                max_rows = min(max_rows, n_rows)
            except Exception:
                messagebox.showerror("Error", "Error. Please check your entries again!")
                return
        else:
            # Based on selected rows: show all filtered rows
            max_rows = len(df)
        for idx, row in df[display_cols].head(max_rows).iterrows():
            vals = [("" if pd.isna(row[c]) else row[c]) for c in display_cols]
            self.tree.insert("", "end", values=vals)
        shown = min(len(df), max_rows)
        self.write_report_line(f"Preview showing {shown} rows and {len(display_cols)} cols.")
        # Keep weight entry styles in sync
        try:
            self.update_weight_entry_styles()
        except Exception:
            pass

    # ------------------------------
    # Weights UI helpers
    # ------------------------------
    def _dimension_active(self, dim_name):
        # Determine if at least one selected attribute enables the given dimension
        attributes = self.preview_columns if self.preview_columns else list(self.current_df.columns)
        flag_key = {
            "Completeness": "completeness",
            "Uniqueness": "uniqueness",
            "Validity": "validity",
        }.get(dim_name)
        if not flag_key:
            return False
        for col in attributes:
            cfg = self.attr_config.get(col)
            if cfg and cfg.get(flag_key):
                return True
        return False

    def update_weight_entry_styles(self):
        # Apply style based on whether dimension is active and user has input a value
        def apply(entry_widget, var_value, active):
            val = (var_value or "").strip()
            if (not active) and val != "":
                try:
                    entry_widget.configure(style=self.weight_entry_style_invalid)
                except Exception:
                    pass
            else:
                try:
                    entry_widget.configure(style=self.weight_entry_style_normal)
                except Exception:
                    pass
        comp_active = self._dimension_active("Completeness")
        uniq_active = self._dimension_active("Uniqueness")
        valid_active = self._dimension_active("Validity")
        apply(self.weight_comp_entry, self.weight_comp_var.get() if hasattr(self, 'weight_comp_var') else "", comp_active)
        apply(self.weight_uniq_entry, self.weight_uniq_var.get() if hasattr(self, 'weight_uniq_var') else "", uniq_active)
        apply(self.weight_valid_entry, self.weight_valid_var.get() if hasattr(self, 'weight_valid_var') else "", valid_active)

    # Column ordering
    def apply_column_order(self):
        mode = self.col_order_var.get()
        if mode == "Excel Base":
            self.preview_columns = list(self.current_df.columns)
        elif mode == "Alphabetic Base":
            self.preview_columns = sorted(list(self.current_df.columns))
        elif mode == "Click Base":
            # Click Base - keep current preview_columns as order
            pass
        self.refresh_preview()

    def _on_display_mode_change(self, which):
        if which == 'attr':
            limited = (self.attr_display_mode.get().startswith("Limited"))
            self.attr_limit_entry.configure(state='normal' if limited else 'disabled')
        elif which == 'row':
            limited = (self.row_display_mode.get().startswith("Limited"))
            self.row_limit_entry.configure(state='normal' if limited else 'disabled')
        self.refresh_preview()
        try:
            self.update_weight_entry_styles()
        except Exception:
            pass

    # Header double-click handling to configure attribute dims
    def on_tree_double_click_header(self, event):
        # identify region
        region = self.tree.identify_region(event.x, event.y)
        if region == "heading":
            col = self.tree.identify_column(event.x)  # like '#1'
            col_index = int(col.replace('#', '')) - 1
            try:
                col_name = self.tree["columns"][col_index]
            except Exception:
                return
            self.open_dimension_config(col_name)

    def open_dimension_config(self, col_name):
        # dialog to configure completeness, uniqueness, validity and rule
        win = tk.Toplevel(self.root)
        win.title(f"Configure Dimensions - {col_name}")
        # allow resize and set a reasonable default later after layout
        win.resizable(True, True)
        frm = ttk.Frame(win, padding=8)
        frm.pack(fill='both', expand=True)

        # ensure attribute exists in config
        if col_name not in self.attr_config:
            self.attr_config[col_name] = {"completeness": True, "uniqueness": False, "validity": False, "rule": None}

        cvar = tk.BooleanVar(value=self.attr_config[col_name].get("completeness", True))
        uvar = tk.BooleanVar(value=self.attr_config[col_name].get("uniqueness", False))
        vvar = tk.BooleanVar(value=self.attr_config[col_name].get("validity", False))
        ttk.Checkbutton(frm, text="Completeness", variable=cvar).pack(anchor='w', pady=6)
        ttk.Checkbutton(frm, text="Uniqueness", variable=uvar).pack(anchor='w', pady=6)
        vcb = ttk.Checkbutton(frm, text="Validity (enable rule)", variable=vvar)
        vcb.pack(anchor='w', pady=6)

        rule_frame = ttk.Labelframe(frm, text="Validity Rule")
        rule_frame.pack(fill='both', expand=True, pady=6)
        ttk.Label(rule_frame, text="Rule Type:").grid(row=0, column=0, sticky='w', padx=4, pady=4)
        rule_type_var = tk.StringVar(value="regex" if (self.attr_config[col_name].get("rule") and self.attr_config[col_name]["rule"].get("type")=="regex") else "list")
        rule_type_cb = ttk.Combobox(rule_frame, textvariable=rule_type_var, values=["regex", "list"], state='readonly', width=12)
        rule_type_cb.grid(row=0, column=1, sticky='w', padx=4, pady=4)

        ttk.Label(rule_frame, text="Regex Pattern:").grid(row=1, column=0, sticky='nw', padx=4)
        regex_txt = tk.Text(rule_frame, height=3, width=40)
        regex_txt.grid(row=1, column=1, sticky='we', padx=4, pady=4)
        ttk.Label(rule_frame, text="Or allowed values (comma-separated):").grid(row=2, column=0, sticky='nw', padx=4)
        list_entry = tk.Entry(rule_frame, width=40)
        list_entry.grid(row=2, column=1, sticky='we', padx=4, pady=4)

        # fill current rule if any
        existing_rule = self.attr_config[col_name].get("rule")
        if existing_rule:
            if existing_rule.get("type") == "regex":
                regex_txt.insert("1.0", existing_rule.get("value", ""))
            elif existing_rule.get("type") == "list":
                list_entry.insert(0, ",".join(existing_rule.get("value", [])))

        def save_and_close():
            rule = None
            if vvar.get():
                if rule_type_var.get() == "regex":
                    patt = regex_txt.get("1.0", "end").strip()
                    rule = {"type": "regex", "value": patt}
                else:
                    raw = list_entry.get().strip()
                    vals = [v.strip() for v in raw.split(",") if v.strip() != ""]
                    rule = {"type": "list", "value": vals}
            self.attr_config[col_name] = {
                "completeness": cvar.get(),
                "uniqueness": uvar.get(),
                "validity": vvar.get(),
                "rule": rule
            }
            self.write_report_line(f"Config updated for {col_name}: {self.attr_config[col_name]}")
            win.destroy()
            # After changing dimension config, update styles of weight inputs
            try:
                self.update_weight_entry_styles()
            except Exception:
                pass

        btn_frame = ttk.Frame(frm)
        btn_frame.pack(fill='x', pady=6)
        ttk.Button(btn_frame, text="Save", command=save_and_close).pack(side='right', padx=4)
        ttk.Button(btn_frame, text="Cancel", command=win.destroy).pack(side='right')

        # After widgets laid out, compute required size and center the window
        win.update_idletasks()
        pad = int(24 * self.scale)
        req_w = win.winfo_reqwidth() + pad
        req_h = win.winfo_reqheight() + pad
        # Minimums to ensure buttons are visible on various DPI
        min_w = max(req_w, int(520 * self.scale))
        min_h = max(req_h, int(360 * self.scale))
        win.minsize(min_w, min_h)
        # Center relative to root
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_w = self.root.winfo_width()
        root_h = self.root.winfo_height()
        x = root_x + (root_w - min_w) // 2 if root_w > 0 else (win.winfo_screenwidth() - min_w) // 2
        y = root_y + (root_h - min_h) // 2 if root_h > 0 else (win.winfo_screenheight() - min_h) // 2
        win.geometry(f"{min_w}x{min_h}+{max(x,0)}+{max(y,0)}")

    # ------------------------------
    # Row filter functions
    # ------------------------------
    def apply_row_filter(self):
        if not self.current_df.empty:
            val = self.row_filter_var.get()
            if val == "(All)" or val == "":
                self.row_filter_var.set("(All)")
            self.refresh_preview()

    def clear_row_filter(self):
        self.row_filter_var.set("(All)")
        self.refresh_preview()

    # ------------------------------
    # DQ calculation and report
    # ------------------------------
    def run_dq_score(self):
        if self.current_df.empty:
            messagebox.showwarning("No data", "Tidak ada data untuk dianalisis. Upload dan load sheet terlebih dahulu.")
            return
        attributes = self.preview_columns if self.preview_columns else list(self.current_df.columns)
        df = self.current_df.copy()
        if self.row_filter_var.get() and self.row_filter_var.get() != "(All)":
            first_col = df.columns[0] if df.shape[1] > 0 else None
            if first_col:
                df = df[df[first_col].astype(str) == self.row_filter_var.get()]

        report = {
            "file": os.path.basename(self.loaded_file) if self.loaded_file else "(unsaved)",
            "sheets": self.selected_sheets,
            "num_attributes": len(attributes),
            "num_rows": len(df),
            "per_attribute": {},
            "average_per_dimension": {},
            "total_score": 0.0
        }

        sums = {"Completeness": 0.0, "Uniqueness": 0.0, "Validity": 0.0}
        counts = {"Completeness": 0, "Uniqueness": 0, "Validity": 0}
        for col in attributes:
            ser = df[col] if col in df.columns else pd.Series(dtype=object)
            comp = DQEngine.completeness(ser)
            uniq = None
            valid = None
            cfg = self.attr_config.get(col, {"completeness": True, "uniqueness": False, "validity": False, "rule": None})
            if cfg.get("uniqueness", False):
                uniq = DQEngine.uniqueness(ser)
            if cfg.get("validity", False) and cfg.get("rule"):
                valid = DQEngine.validity(ser, cfg.get("rule"))
            report["per_attribute"][col] = {
                "Completeness": comp,
                "Uniqueness": uniq,
                "Validity": valid,
                "Config": cfg
            }
            sums["Completeness"] += comp
            counts["Completeness"] += 1
            if uniq is not None:
                sums["Uniqueness"] += uniq
                counts["Uniqueness"] += 1
            if valid is not None:
                sums["Validity"] += valid
                counts["Validity"] += 1

        avg_comp = (sums["Completeness"] / counts["Completeness"]) if counts["Completeness"] else 0.0
        avg_uniq = (sums["Uniqueness"] / counts["Uniqueness"]) if counts["Uniqueness"] else 0.0
        avg_valid = (sums["Validity"] / counts["Validity"]) if counts["Validity"] else 0.0
        report["average_per_dimension"] = {"Completeness": avg_comp, "Uniqueness": avg_uniq, "Validity": avg_valid}
        # Determine weights
        active_dims = []
        if counts["Completeness"]:
            active_dims.append("Completeness")
        if counts["Uniqueness"]:
            active_dims.append("Uniqueness")
        if counts["Validity"]:
            active_dims.append("Validity")

        def _parse_weight(var):
            s = var.get().strip()
            if s == "":
                return None
            try:
                v = float(s)
            except Exception:
                return "invalid"
            return v

        if getattr(self, 'use_custom_weights_var', None) and self.use_custom_weights_var.get():
            wc = _parse_weight(self.weight_comp_var)
            wu = _parse_weight(self.weight_uniq_var)
            wv = _parse_weight(self.weight_valid_var)
            # Validate numbers or blanks
            if wc == "invalid" or wu == "invalid" or wv == "invalid":
                messagebox.showerror("Error", "Error. Silakan cek kembali nilai yang Anda masukkan!")
                return
            # Default blanks to 0 for inactive dims
            wc = 0.0 if wc is None else wc
            wu = 0.0 if wu is None else wu
            wv = 0.0 if wv is None else wv
            # Range check
            if not (0.0 <= wc <= 1.0 and 0.0 <= wu <= 1.0 and 0.0 <= wv <= 1.0):
                messagebox.showerror("Error", "Error. Silakan cek kembali nilai yang Anda masukkan!")
                return
            # If a dimension is inactive, force its weight to 0
            if "Completeness" not in active_dims:
                wc = 0.0
            if "Uniqueness" not in active_dims:
                wu = 0.0
            if "Validity" not in active_dims:
                wv = 0.0
            w_sum = wc + wu + wv
            if len(active_dims) == 0:
                w_comp = w_uniq = w_valid = 0.0
            else:
                # Sum must be 1 across active dims
                if round(w_sum, 2) != 1.00:
                    messagebox.showerror("Error", "Error. Silakan cek kembali nilai yang Anda masukkan!")
                    return
                w_comp, w_uniq, w_valid = wc, wu, wv
        else:
            # Equal weights across active dimensions
            if len(active_dims) == 0:
                w_comp = w_uniq = w_valid = 0.0
            else:
                eq = 1.0 / len(active_dims)
                w_comp = eq if "Completeness" in active_dims else 0.0
                w_uniq = eq if "Uniqueness" in active_dims else 0.0
                w_valid = eq if "Validity" in active_dims else 0.0
            w_sum = w_comp + w_uniq + w_valid
        if w_sum == 0:
            total = 0.0
        else:
            total = (avg_comp * w_comp + avg_uniq * w_uniq + avg_valid * w_valid) / w_sum
        report["total_score"] = total
        self.latest_report = report
        self.render_report(report)
        messagebox.showinfo("DQ Score", f"Analisis selesai. Skor total: {total:.2f}%")

    def render_report(self, report):
        lines = []
        lines.append(f"File: {report.get('file')}")
        lines.append(f"Sheets: {', '.join(report.get('sheets', []))}")
        lines.append(f"Jumlah atribut dianalisis: {report.get('num_attributes')}")
        lines.append(f"Jumlah baris (setelah filter): {report.get('num_rows')}")
        lines.append("")
        lines.append("Skor per atribut:")
        lines.append("")
        lines.append("Rata-rata per dimensi:")
        avgs = report.get("average_per_dimension", {})
        lines.append(f" - Completeness: {humanize_pct(avgs.get('Completeness', 0))}")
        lines.append(f" - Uniqueness: {humanize_pct(avgs.get('Uniqueness', 0))}" if avgs.get("Uniqueness", None) is not None else " - Uniqueness: N/A")
        lines.append(f" - Validity: {humanize_pct(avgs.get('Validity', 0))}" if avgs.get("Validity", None) is not None else " - Validity: N/A")
        lines.append("")
        lines.append(f"Skor Total (weighted): {humanize_pct(report.get('total_score', 0))}")
        # show
        self.report_text.configure(state='normal')
        self.report_text.delete("1.0", tk.END)
        self.report_text.insert(tk.END, "\n".join(lines))
        self.report_text.configure(state='disabled')
        # Build/refresh per-attribute table
        cols = ["Nama Atribut", "Completeness", "Validity", "Uniqueness", "DQ Score"]
        self.report_table["columns"] = cols
        heading_font = self._heading_font()
        for c in cols:
            self.report_table.heading(c, text=c)
            hdr_w = heading_font.measure(c) + int(36 * self.scale)
            min_w = max(80, hdr_w)
            self.report_table.column(c, width=min_w, minwidth=min_w, stretch=False, anchor='w')
        # Clear old rows
        for item in self.report_table.get_children():
            self.report_table.delete(item)
        # Insert per-attribute rows
        for attr_name, vals in report.get("per_attribute", {}).items():
            comp = vals.get("Completeness", 0.0)
            uniq = vals.get("Uniqueness", None)
            valid = vals.get("Validity", None)
            # average of available dimensions
            parts = [comp]
            display_valid = "N/A"
            display_uniq = "N/A"
            if valid is not None:
                parts.append(valid)
                display_valid = humanize_pct(valid)
            if uniq is not None:
                parts.append(uniq)
                display_uniq = humanize_pct(uniq)
            dq = sum(parts) / len(parts) if parts else 0.0
            row = [
                attr_name,
                humanize_pct(comp),
                display_valid,
                display_uniq,
                humanize_pct(dq)
            ]
            self.report_table.insert("", "end", values=row)

    # ------------------------------
    # View Complete & Valid Data
    # ------------------------------
    def view_complete_data(self):
        if self.current_df.empty:
            messagebox.showwarning("No data", "Tidak ada data.")
            return
        attrs = self.preview_columns if self.preview_columns else list(self.current_df.columns)
        df = self.current_df.copy()
        if self.row_filter_var.get() and self.row_filter_var.get() != "(All)":
            first_col = df.columns[0]
            df = df[df[first_col].astype(str) == self.row_filter_var.get()]
        subset = [a for a in attrs if a in df.columns]
        df_comp = df.dropna(subset=subset)
        for c in subset:
            df_comp = df_comp[df_comp[c].astype(str).str.strip() != ""]
        self.show_dataframe_window(df_comp, title="Complete Data (no empty values)")

    def view_valid_data(self):
        if self.current_df.empty:
            messagebox.showwarning("No data", "Tidak ada data.")
            return
        df = self.current_df.copy()
        if self.row_filter_var.get() and self.row_filter_var.get() != "(All)":
            first_col = df.columns[0]
            df = df[df[first_col].astype(str) == self.row_filter_var.get()]
        attrs = self.preview_columns if self.preview_columns else list(self.current_df.columns)
        valid_rows = pd.Series([True] * len(df), index=df.index)
        for col in attrs:
            cfg = self.attr_config.get(col)
            if cfg and cfg.get("validity") and cfg.get("rule"):
                rule = cfg.get("rule")
                ser = df[col].fillna("").astype(str)
                if rule.get("type") == "regex":
                    try:
                        prog = re.compile(rule.get("value"))
                    except Exception:
                        valid_rows &= False
                        continue
                    valid_rows &= ser.apply(lambda v: bool(prog.fullmatch(v)) if v != "" else False)
                elif rule.get("type") == "list":
                    allowed = set([str(x).strip() for x in rule.get("value", [])])
                    valid_rows &= ser.apply(lambda v: (str(v).strip() in allowed) if v != "" else False)
        df_valid = df[valid_rows]
        self.show_dataframe_window(df_valid, title="Valid Data (based on rules)")

    def show_dataframe_window(self, df, title="Data"):
        win = tk.Toplevel(self.root)
        win.title(title)
        win.geometry("900x500")
        frm = ttk.Frame(win)
        frm.pack(fill='both', expand=True)
        tree = ttk.Treeview(frm, show='headings')
        vsb = ttk.Scrollbar(frm, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(frm, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        frm.grid_rowconfigure(0, weight=1)
        frm.grid_columnconfigure(0, weight=1)
        cols = list(df.columns)
        tree["columns"] = cols
        heading_font = self._heading_font()
        for c in cols:
            tree.heading(c, text=c)
            hdr_w = heading_font.measure(c) + 36
            min_w = max(60, hdr_w)
            tree.column(c, width=min_w, minwidth=min_w, stretch=False)
        # insert rows (limit to 1000)
        for idx, row in df.head(1000).iterrows():
            tree.insert("", "end", values=[("" if pd.isna(row[c]) else row[c]) for c in cols])
        ttk.Label(win, text=f"Showing {min(len(df), 1000)} of {len(df)} rows.").pack(side='bottom', pady=6)

    # ------------------------------
    # Export functions
    # ------------------------------
    def save_report(self):
        if not hasattr(self, "latest_report") or not self.latest_report:
            messagebox.showwarning("No report", "Jalankan DQ Score terlebih dahulu.")
            return
        initial = safe_filename(f"DQReport_{os.path.basename(self.loaded_file) if self.loaded_file else 'report'}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}")
        fpath = filedialog.asksaveasfilename(defaultextension=".txt", initialfile=initial, filetypes=[("Text file", "*.txt"), ("PDF file", "*.pdf")])
        if not fpath:
            return
        if fpath.lower().endswith(".pdf"):
            if not REPORTLAB_AVAILABLE:
                if not messagebox.askyesno("PDF lib not found", "reportlab tidak terpasang. Simpan sebagai .txt instead?"):
                    return
                else:
                    fpath = os.path.splitext(fpath)[0] + ".txt"
            else:
                result = {"error": None, "fpath": fpath}
                def worker():
                    try:
                        self._save_report_pdf(result["fpath"])
                    except Exception as e:
                        result["error"] = str(e)
                def on_done():
                    if result["error"]:
                        messagebox.showerror("Error", f"Gagal menyimpan report: {result['error']}")
                    else:
                        messagebox.showinfo("Saved", f"Report saved as PDF: {result['fpath']}")
                self._run_with_progress("Saving report...", worker, on_done)
                return
        result = {"error": None, "fpath": fpath}
        def worker_txt():
            try:
                with open(result["fpath"], "w", encoding='utf-8') as f:
                    txt = self.report_text.get("1.0", "end")
                    f.write(txt)
            except Exception as e:
                result["error"] = str(e)
        def on_done_txt():
            if result["error"]:
                messagebox.showerror("Error", f"Gagal menyimpan report: {result['error']}")
            else:
                messagebox.showinfo("Saved", f"Report saved: {result['fpath']}")
        self._run_with_progress("Saving report...", worker_txt, on_done_txt)

    def _save_report_pdf(self, fpath):
        # Render PDF with a proper table for per-attribute scores
        rpt = self.latest_report
        doc = SimpleDocTemplate(fpath, pagesize=A4, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
        styles = getSampleStyleSheet()
        story = []
        # Title & summary
        story.append(Paragraph("DQ Assessment Report", styles["Title"]))
        story.append(Spacer(1, 6))
        story.append(Paragraph(f"Generated: {datetime.datetime.now().isoformat(sep=' ')}", styles["Normal"]))
        story.append(Paragraph(f"File: {rpt.get('file')}", styles["Normal"]))
        story.append(Paragraph(f"Sheets: {', '.join(rpt.get('sheets', []))}", styles["Normal"]))
        story.append(Paragraph(f"Rows (filtered): {rpt.get('num_rows')}", styles["Normal"]))
        story.append(Paragraph(f"Attributes analyzed: {rpt.get('num_attributes')}", styles["Normal"]))
        story.append(Spacer(1, 12))
        story.append(Paragraph("Per-attribute scores:", styles["Heading4"]))
        story.append(Spacer(1, 6))
        # Build table data
        header = ["Nama Atribut", "Completeness", "Validity", "Uniqueness", "DQ Score"]
        data = [header]
        for attr_name, vals in rpt.get("per_attribute", {}).items():
            comp = vals.get("Completeness", 0.0)
            uniq = vals.get("Uniqueness", None)
            valid = vals.get("Validity", None)
            parts = [comp]
            disp_valid = "N/A"
            disp_uniq = "N/A"
            if valid is not None:
                parts.append(valid)
                disp_valid = humanize_pct(valid)
            if uniq is not None:
                parts.append(uniq)
                disp_uniq = humanize_pct(uniq)
            dq = sum(parts) / len(parts) if parts else 0.0
            row = [
                attr_name,
                humanize_pct(comp),
                disp_valid,
                disp_uniq,
                humanize_pct(dq)
            ]
            data.append(row)
        # Table with repeat header
        tbl = Table(data, repeatRows=1)
        tbl.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.lightgrey),
            ("TEXTCOLOR", (0,0), (-1,0), colors.black),
            ("GRID", (0,0), (-1,-1), 0.5, colors.grey),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("ALIGN", (1,1), (-1,-1), "RIGHT"),
            ("ALIGN", (0,0), (0,-1), "LEFT"),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.whitesmoke, colors.lightyellow])
        ]))
        story.append(tbl)
        story.append(Spacer(1, 12))
        story.append(Paragraph(f"Total Score (weighted): {humanize_pct(rpt.get('total_score', 0))}", styles["Heading4"]))
        doc.build(story)

    def save_preview(self):
        if self.current_df.empty:
            messagebox.showwarning("No data", "Tidak ada data untuk disimpan.")
            return
        df = self.current_df.copy()
        if self.row_filter_var.get() and self.row_filter_var.get() != "(All)":
            first_col = df.columns[0]
            df = df[df[first_col].astype(str) == self.row_filter_var.get()]
        preview_cols = self.preview_columns if self.preview_columns else list(df.columns)
        outdf = df[preview_cols]
        fpath = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[
            ("Excel .xlsx", "*.xlsx"),
            ("Excel .xls", "*.xls"),
            ("CSV", "*.csv"),
            ("TSV", "*.tsv"),
            ("Text (tab)", "*.txt"),
            ("All files", "*.*")
        ], initialfile="DQPreview")
        if not fpath:
            return
        ext = os.path.splitext(fpath)[1].lower()
        result = {"error": None, "fpath": fpath, "warn_xls": False}
        def worker():
            try:
                if ext == ".xlsx":
                    outdf.to_excel(result["fpath"], index=False, engine='openpyxl')
                elif ext == ".xls":
                    try:
                        outdf.to_excel(result["fpath"], index=False, engine='xlwt')
                    except Exception:
                        result["warn_xls"] = True
                        alt = os.path.splitext(result["fpath"])[0] + ".xlsx"
                        outdf.to_excel(alt, index=False, engine='openpyxl')
                        result["fpath"] = alt
                elif ext == ".csv":
                    outdf.to_csv(result["fpath"], index=False)
                elif ext == ".tsv":
                    outdf.to_csv(result["fpath"], index=False, sep='\t')
                elif ext == ".txt":
                    outdf.to_csv(result["fpath"], index=False, sep='\t')
                else:
                    outdf.to_excel(result["fpath"], index=False, engine='openpyxl')
            except Exception as e:
                result["error"] = str(e)
        def on_done():
            if result["error"]:
                messagebox.showerror("Error", f"Gagal menyimpan preview: {result['error']}")
            else:
                if result["warn_xls"]:
                    messagebox.showwarning("Warning", "Format .xls memerlukan paket 'xlwt' yang mungkin tidak tersedia. Menyimpan sebagai .xlsx.")
                messagebox.showinfo("Saved", f"Preview saved to {result['fpath']}")
        self._run_with_progress("Saving preview...", worker, on_done)

    # ------------------------------
    # Helper: write lines to report area (append)
    # ------------------------------
    def write_report_line(self, text):
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.report_text.configure(state='normal')
        self.report_text.insert(tk.END, f"[{timestamp}] {text}\n")
        self.report_text.see(tk.END)
        self.report_text.configure(state='disabled')

    def _show_toast(self, title):
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.overrideredirect(True)
        dlg.attributes('-topmost', True)
        dlg.resizable(False, False)
        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill='both', expand=True)
        lbl = ttk.Label(frm, text=title)
        lbl.pack(fill='x', pady=(0,8))
        pb = ttk.Progressbar(frm, mode='indeterminate')
        pb.pack(fill='x')
        dlg.update_idletasks()
        req_w = dlg.winfo_reqwidth()
        req_h = dlg.winfo_reqheight()
        min_w = max(req_w, int(320 * self.scale))
        min_h = max(req_h, int(80 * self.scale))
        root_x = self.root.winfo_rootx()
        root_y = self.root.winfo_rooty()
        root_w = self.root.winfo_width()
        root_h = self.root.winfo_height()
        if root_w <= 1 or root_h <= 1:
            root_w = self.root.winfo_screenwidth()
            root_h = self.root.winfo_screenheight()
            root_x = 0
            root_y = 0
        x = root_x + max(0, (root_w - min_w) // 2)
        y = root_y + max(0, (root_h - min_h) // 2)
        dlg.geometry(f"{min_w}x{min_h}+{x}+{y}")
        pb.start(10)
        return dlg, pb

    def _start_fade_and_close(self, dlg, on_done=lambda: None):
        def step(alpha=0.98):
            try:
                if alpha <= 0.05:
                    dlg.destroy()
                    on_done()
                    return
                dlg.attributes('-alpha', alpha)
                self.root.after(30, lambda: step(alpha - 0.07))
            except Exception:
                try:
                    on_done()
                except Exception:
                    pass
        step()

    def _with_toast_blocking(self, title, func, on_done=lambda: None):
        dlg, pb = self._show_toast(title)
        try:
            func()
        finally:
            try:
                pb.stop()
            except Exception:
                pass
            self._start_fade_and_close(dlg, on_done)

    def _run_with_progress(self, title, worker_func, on_done_callback):
        dlg, pb = self._show_toast(title)

        def run():
            try:
                worker_func()
            finally:
                self.root.after(0, lambda: (pb.stop(), self._start_fade_and_close(dlg, on_done_callback)))
        threading.Thread(target=run, daemon=True).start()


# ------------------------------
# Run application
# ------------------------------
def main():
    root = tk.Tk()
    root.geometry("1200x720")
    app = DQApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
