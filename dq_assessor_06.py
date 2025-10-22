# dq_assessor.py
# Python 3.10
# DQ Assessment Tools - Version 1.2 - 2025
# Designed & Developed by DIVMES - BIMA KOR

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
import os
import math
import re
from datetime import datetime

# Try import for PDF export (reportlab)
try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas as pdfcanvas
    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False

# -----------------------
# Helper functions
# -----------------------
def humanize(n):
    try:
        return f"{int(n):,}"
    except Exception:
        return str(n)


def safe_read_excel_sheets(path):
    """Return dict sheetname -> DataFrame. Use pandas.ExcelFile to avoid full loads where possible."""
    xls = pd.ExcelFile(path, engine="openpyxl")
    sheets = {}
    for name in xls.sheet_names:
        try:
            df = pd.read_excel(xls, sheet_name=name, engine="openpyxl")
            sheets[name] = df
        except Exception as e:
            sheets[name] = pd.DataFrame()
    return sheets


# -----------------------
# Main App Class
# -----------------------
class DQAssessorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DQ Assessment Tools - Version 1.2 - 2025")
        self.geometry("1200x800")
        self.minsize(1000, 700)

        # State
        self.excel_path = None
        self.sheets = {}  # sheetname -> df
        self.selected_sheets = []  # list of sheet names selected
        self.current_merged_df = pd.DataFrame()  # merged DF of selected sheets for preview/analysis
        self.active_attributes = []  # list of column names selected
        self.attribute_order_mode = tk.StringVar(value="file")  # file, alpha, click
        self.attribute_click_order = []  # preserves click order
        self.selected_rows = None  # None => all rows, else list of indices (0-based)
        self.validity_rules = {}  # attribute -> rule dict
        self.unique_attributes = set()  # attributes considered unique for uniqueness calc

        self.create_ui()

    # -----------------------
    # UI
    # -----------------------
    def create_ui(self):
        # Top frame - title
        header = ttk.Frame(self)
        header.pack(side=tk.TOP, fill=tk.X)
        title = ttk.Label(header, text="DQ Assessment Tools", font=("Segoe UI", 18, "bold"))
        title.pack(side=tk.LEFT, padx=10, pady=8)
        ver = ttk.Label(header, text="Version 1.2 - 2025", font=("Segoe UI", 10))
        ver.pack(side=tk.LEFT, padx=6, pady=12)
        # Spacer
        header_spacer = ttk.Label(header, text="")
        header_spacer.pack(side=tk.LEFT, expand=True)

        # Middle - main frames
        main = ttk.Frame(self)
        main.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=6)

        left_col = ttk.Frame(main, width=340)
        left_col.pack(side=tk.LEFT, fill=tk.Y, padx=(0,8))

        center_col = ttk.Frame(main)
        center_col.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0,8))

        right_col = ttk.Frame(main, width=360)
        right_col.pack(side=tk.RIGHT, fill=tk.Y)

        # Left column: File actions, sheet list, attribute controls
        self.build_left_column(left_col)

        # Center column: Preview and Draft Report
        self.build_center_column(center_col)

        # Right column: DQ controls and results
        self.build_right_column(right_col)

        # Footer
        footer = ttk.Frame(self)
        footer.pack(side=tk.BOTTOM, fill=tk.X)
        footer_label = ttk.Label(footer, text="Designed & Developed by DIVMES - BIMA KOR", font=("Segoe UI", 9))
        footer_label.pack(side=tk.RIGHT, padx=10, pady=6)

    def build_left_column(self, parent):
        # File upload
        file_frame = ttk.LabelFrame(parent, text="File & Sheets")
        file_frame.pack(fill=tk.X, pady=6)
        btn_open = ttk.Button(file_frame, text="Open Excel File", command=self.open_file)
        btn_open.pack(fill=tk.X, padx=8, pady=6)

        self.lbl_filepath = ttk.Label(file_frame, text="No file selected", wraplength=300)
        self.lbl_filepath.pack(fill=tk.X, padx=8, pady=(0,6))

        # Sheets listbox (multiple)
        lbl = ttk.Label(file_frame, text="Select one or more sheets/tables:")
        lbl.pack(anchor=tk.W, padx=8)
        self.list_sheets = tk.Listbox(file_frame, selectmode=tk.MULTIPLE, height=6, exportselection=False)
        self.list_sheets.pack(fill=tk.X, padx=8, pady=4)
        btn_load_sheets = ttk.Button(file_frame, text="Load Selected Sheets", command=self.load_selected_sheets)
        btn_load_sheets.pack(fill=tk.X, padx=8, pady=(0,6))

        # Attributes selection
        attr_frame = ttk.LabelFrame(parent, text="Attributes (Columns)")
        attr_frame.pack(fill=tk.BOTH, expand=True, pady=6)

        # Ordering options
        ord_frame = ttk.Frame(attr_frame)
        ord_frame.pack(fill=tk.X, padx=6, pady=(6,0))
        ttk.Label(ord_frame, text="Order:").pack(side=tk.LEFT)
        ttk.Radiobutton(ord_frame, text="As in file", variable=self.attribute_order_mode, value="file", command=self.refresh_attribute_list).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(ord_frame, text="Alphabetic", variable=self.attribute_order_mode, value="alpha", command=self.refresh_attribute_list).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(ord_frame, text="Click order", variable=self.attribute_order_mode, value="click", command=self.refresh_attribute_list).pack(side=tk.LEFT, padx=6)

        # Listbox of attributes
        self.list_attrs = tk.Listbox(attr_frame, selectmode=tk.MULTIPLE, height=12, exportselection=False)
        self.list_attrs.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.list_attrs.bind('<<ListboxSelect>>', self.on_attr_select_click)

        attr_btns = ttk.Frame(attr_frame)
        attr_btns.pack(fill=tk.X, padx=6, pady=(0,6))
        ttk.Button(attr_btns, text="All Attributes", command=self.select_all_attributes).pack(side=tk.LEFT, padx=4)
        ttk.Button(attr_btns, text="Clear Attributes", command=self.clear_attributes).pack(side=tk.LEFT, padx=4)
        ttk.Button(attr_btns, text="Define Validity Rule", command=self.define_validity_for_selected).pack(side=tk.LEFT, padx=4)
        ttk.Button(attr_btns, text="Mark as Unique", command=self.mark_selected_unique).pack(side=tk.LEFT, padx=4)

    def build_center_column(self, parent):
        # Preview frame
        preview_frame = ttk.LabelFrame(parent, text="Preview")
        preview_frame.pack(fill=tk.BOTH, expand=True)

        # Row selection controls
        row_ctrl = ttk.Frame(preview_frame)
        row_ctrl.pack(fill=tk.X, padx=6, pady=4)
        ttk.Label(row_ctrl, text="Rows:").pack(side=tk.LEFT)
        self.cbo_row_mode = ttk.Combobox(row_ctrl, values=["All", "Single row", "Range"], state="readonly", width=12)
        self.cbo_row_mode.current(0)
        self.cbo_row_mode.pack(side=tk.LEFT, padx=6)
        self.cbo_row_mode.bind("<<ComboboxSelected>>", self.on_row_mode_change)
        self.row_entry1 = ttk.Entry(row_ctrl, width=8)
        self.row_entry2 = ttk.Entry(row_ctrl, width=8)
        # initially hidden
        self.row_entry1.pack_forget()
        self.row_entry2.pack_forget()

        btn_refresh_preview = ttk.Button(row_ctrl, text="Refresh Preview", command=self.refresh_preview)
        btn_refresh_preview.pack(side=tk.RIGHT, padx=6)

        # Treeview for preview
        tree_frame = ttk.Frame(preview_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.preview_tree = ttk.Treeview(tree_frame, show='headings')
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.preview_tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.preview_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)

        # Draft report area (text)
        report_frame = ttk.LabelFrame(parent, text="Draft Report")
        report_frame.pack(fill=tk.BOTH, expand=False, pady=6)
        self.txt_report = tk.Text(report_frame, height=12, wrap=tk.WORD)
        self.txt_report.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

    def build_right_column(self, parent):
        dq_frame = ttk.LabelFrame(parent, text="DQ Analysis")
        dq_frame.pack(fill=tk.BOTH, expand=True, pady=6)

        # Dimension checkboxes
        self.dim_vars = {
            "completeness": tk.BooleanVar(value=True),
            "validity": tk.BooleanVar(value=True),
            "uniqueness": tk.BooleanVar(value=True),
            "accuracy": tk.BooleanVar(value=False),
            "consistency": tk.BooleanVar(value=False),
            "timeliness": tk.BooleanVar(value=False),
        }
        for key, var in self.dim_vars.items():
            pretty = key.capitalize()
            ttk.Checkbutton(dq_frame, text=pretty, variable=var).pack(anchor=tk.W, padx=6, pady=2)

        # Buttons
        btn_frame = ttk.Frame(dq_frame)
        btn_frame.pack(fill=tk.X, padx=6, pady=8)
        ttk.Button(btn_frame, text="DQ Score", command=self.compute_dq).pack(side=tk.LEFT, padx=4, pady=4)
        ttk.Button(btn_frame, text="Save Report (.txt/.pdf)", command=self.save_report).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frame, text="Generate New Excel (Preview)", command=self.generate_new_excel).pack(side=tk.LEFT, padx=4)

        # Results tree
        res_frame = ttk.LabelFrame(parent, text="Results (per attribute)")
        res_frame.pack(fill=tk.BOTH, expand=True, pady=6)
        self.results_tree = ttk.Treeview(res_frame, columns=("attr", "completeness", "validity", "uniqueness"), show="headings")
        self.results_tree.heading("attr", text="Attribute")
        self.results_tree.heading("completeness", text="Completeness")
        self.results_tree.heading("validity", text="Validity")
        self.results_tree.heading("uniqueness", text="Uniqueness")
        self.results_tree.column("attr", width=160)
        self.results_tree.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        # Summary frame
        summary_frame = ttk.LabelFrame(parent, text="Summary")
        summary_frame.pack(fill=tk.X, pady=6)
        self.lbl_summary = ttk.Label(summary_frame, text="No analysis yet")
        self.lbl_summary.pack(anchor=tk.W, padx=6, pady=6)

    # -----------------------
    # File / Sheet actions
    # -----------------------
    def open_file(self):
        path = filedialog.askopenfilename(title="Select Excel file", filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")])
        if not path:
            return
        self.excel_path = path
        self.lbl_filepath.config(text=os.path.basename(path))
        # read sheet names and show in listbox
        try:
            xls = pd.ExcelFile(path, engine="openpyxl")
            names = xls.sheet_names
            self.list_sheets.delete(0, tk.END)
            for n in names:
                self.list_sheets.insert(tk.END, n)
            self.sheets = {}  # reset until loaded
            self.txt_report.insert(tk.END, f"[{datetime.now().isoformat()}] Opened file: {path}\n")
        except Exception as e:
            messagebox.showerror("Error", f"Unable to open Excel file:\n{e}")

    def load_selected_sheets(self):
        if not self.excel_path:
            messagebox.showwarning("No file", "Please open an Excel file first.")
            return
        sel = self.list_sheets.curselection()
        if not sel:
            messagebox.showwarning("No sheet", "Please select at least one sheet.")
            return
        names = [self.list_sheets.get(i) for i in sel]
        self.selected_sheets = names
        # load into memory
        try:
            xls = pd.ExcelFile(self.excel_path, engine="openpyxl")
            self.sheets = {}
            for n in names:
                try:
                    df = pd.read_excel(xls, sheet_name=n, engine="openpyxl")
                    self.sheets[n] = df
                except Exception:
                    self.sheets[n] = pd.DataFrame()
            self.merge_selected_sheets()
            self.refresh_attribute_list()
            self.write_draft_report_header()
            messagebox.showinfo("Loaded", f"Loaded sheets: {', '.join(names)}")
        except Exception as e:
            messagebox.showerror("Error", f"Error reading sheets: {e}")

    def merge_selected_sheets(self):
        """Merge selected sheets into a single dataframe for the purpose of analysis.
           Add a column '__sheet' to keep origin."""
        frames = []
        for n, df in self.sheets.items():
            if df is None:
                continue
            d = df.copy()
            d['__sheet'] = n
            frames.append(d)
        if frames:
            try:
                merged = pd.concat(frames, ignore_index=True, sort=False)
            except Exception:
                # fallback: if no columns in common, just combine index-wise
                merged = pd.DataFrame()
                for fr in frames:
                    merged = pd.concat([merged, fr], axis=0, ignore_index=True, sort=False)
            self.current_merged_df = merged
        else:
            self.current_merged_df = pd.DataFrame()
        # reset attribute click order
        self.attribute_click_order = []
        self.active_attributes = []

    def refresh_attribute_list(self):
        self.list_attrs.delete(0, tk.END)
        if self.current_merged_df is None or self.current_merged_df.empty:
            return
        cols = list(self.current_merged_df.columns)
        # remove internal column '__sheet' from user attributes
        if '__sheet' in cols:
            cols.remove('__sheet')
        mode = self.attribute_order_mode.get()
        if mode == "file":
            ordered = cols
        elif mode == "alpha":
            ordered = sorted(cols, key=lambda x: str(x).lower())
        elif mode == "click":
            # show click order first, then remaining
            ordered = []
            for c in self.attribute_click_order:
                if c in cols and c not in ordered:
                    ordered.append(c)
            for c in cols:
                if c not in ordered:
                    ordered.append(c)
        else:
            ordered = cols
        for c in ordered:
            self.list_attrs.insert(tk.END, c)

    def on_attr_select_click(self, event=None):
        # When user clicks/selects attributes, preserve click order if mode click
        sel = self.list_attrs.curselection()
        selected = [self.list_attrs.get(i) for i in sel]
        # If user is in click mode, update click order by sequence of clicks
        mode = self.attribute_order_mode.get()
        if mode == "click":
            # append new selections to click order preserving order
            for a in selected:
                if a not in self.attribute_click_order:
                    self.attribute_click_order.append(a)
        # update active attributes state
        self.active_attributes = selected
        # visual cue: color selected items (Listbox doesn't support per-item color without extra work)
        # We'll change selection background via default behavior.

    def select_all_attributes(self):
        self.list_attrs.select_set(0, tk.END)
        self.active_attributes = [self.list_attrs.get(i) for i in range(self.list_attrs.size())]

    def clear_attributes(self):
        self.list_attrs.select_clear(0, tk.END)
        self.active_attributes = []

    def define_validity_for_selected(self):
        sel = self.list_attrs.curselection()
        if not sel:
            messagebox.showwarning("No attribute", "Select at least one attribute to define validity rule.")
            return
        attrs = [self.list_attrs.get(i) for i in sel]
        # For each attribute, ask rule type: regex, numeric range, allowed list
        for attr in attrs:
            dlg = ValidityRuleDialog(self, attr, existing=self.validity_rules.get(attr))
            self.wait_window(dlg)
            if dlg.saved_rule is not None:
                self.validity_rules[attr] = dlg.saved_rule
        messagebox.showinfo("Validity rules", f"Updated validity rules for: {', '.join(attrs)}")

    def mark_selected_unique(self):
        sel = self.list_attrs.curselection()
        if not sel:
            messagebox.showwarning("No attribute", "Select at least one attribute to mark as unique.")
            return
        attrs = [self.list_attrs.get(i) for i in sel]
        for a in attrs:
            self.unique_attributes.add(a)
        messagebox.showinfo("Unique flags", f"Marked as unique: {', '.join(attrs)}")

    # -----------------------
    # Preview / Rows
    # -----------------------
    def on_row_mode_change(self, event=None):
        mode = self.cbo_row_mode.get()
        if mode == "All":
            self.row_entry1.pack_forget()
            self.row_entry2.pack_forget()
        elif mode == "Single row":
            self.row_entry2.pack_forget()
            self.row_entry1.pack(side=tk.LEFT, padx=6)
            self.row_entry1.delete(0, tk.END)
            self.row_entry1.insert(0, "1")  # default 1-based index
        elif mode == "Range":
            self.row_entry1.pack(side=tk.LEFT, padx=6)
            self.row_entry2.pack(side=tk.LEFT, padx=6)
            self.row_entry1.delete(0, tk.END)
            self.row_entry1.insert(0, "1")
            self.row_entry2.delete(0, tk.END)
            self.row_entry2.insert(0, "10")

    def refresh_preview(self):
        # Build dataframe subset according to selected attrs and rows
        if self.current_merged_df is None or self.current_merged_df.empty:
            messagebox.showwarning("No data", "No data loaded. Load sheets first.")
            return
        # Attributes
        sel = self.list_attrs.curselection()
        if sel:
            attrs = [self.list_attrs.get(i) for i in sel]
        else:
            attrs = list(self.current_merged_df.columns)
            if '__sheet' in attrs:
                attrs.remove('__sheet')
        self.active_attributes = attrs

        # Rows selection
        mode = self.cbo_row_mode.get()
        df = self.current_merged_df.copy()
        if mode == "All":
            self.selected_rows = None
            df_sub = df[attrs].copy()
        elif mode == "Single row":
            try:
                r = int(self.row_entry1.get())
                idx = r - 1
                if idx < 0 or idx >= len(df):
                    messagebox.showerror("Row error", "Row number out of range.")
                    return
                self.selected_rows = [idx]
                df_sub = df.iloc[[idx]][attrs].copy()
            except Exception:
                messagebox.showerror("Row error", "Invalid row number.")
                return
        elif mode == "Range":
            try:
                r1 = int(self.row_entry1.get()) - 1
                r2 = int(self.row_entry2.get()) - 1
                if r1 < 0 or r2 >= len(df) or r2 < r1:
                    messagebox.showerror("Row error", "Invalid range.")
                    return
                self.selected_rows = list(range(r1, r2 + 1))
                df_sub = df.iloc[self.selected_rows][attrs].copy()
            except Exception:
                messagebox.showerror("Row error", "Invalid range entries.")
                return
        else:
            df_sub = df[attrs].copy()

        # Show in treeview
        self.show_dataframe_in_tree(self.preview_tree, df_sub, max_rows=500)
        # Update preview context
        self.txt_report.insert(tk.END, f"[{datetime.now().isoformat()}] Preview updated. Attributes: {len(attrs)}; Rows: {len(df_sub)}\n")

    def show_dataframe_in_tree(self, tree, df, max_rows=500):
        # Clear tree
        tree.delete(*tree.get_children())
        # Clear columns
        tree["columns"] = list(df.columns)
        for c in df.columns:
            tree.heading(c, text=str(c))
            tree.column(c, width=120, minwidth=60, anchor=tk.W)
        # Insert rows (limit)
        rows = df.reset_index(drop=True)
        for r in range(min(len(rows), max_rows)):
            vals = [self.safe_str(rows.iloc[r][c]) for c in df.columns]
            tree.insert("", tk.END, values=vals)
        if len(rows) > max_rows:
            tree.insert("", tk.END, values=(f"... ({len(rows)-max_rows} more rows not shown)"))

    def safe_str(self, v):
        if pd.isna(v):
            return ""
        return str(v)

    # -----------------------
    # Draft report writer
    # -----------------------
    def write_draft_report_header(self):
        self.txt_report.delete('1.0', tk.END)
        fname = os.path.basename(self.excel_path) if self.excel_path else "No file"
        sheet_list = ", ".join(self.selected_sheets) if self.selected_sheets else "-"
        total_attrs = len(self.current_merged_df.columns) if not self.current_merged_df.empty else 0
        if '__sheet' in self.current_merged_df.columns:
            total_attrs = total_attrs - 1
        total_rows = len(self.current_merged_df)
        self.txt_report.insert(tk.END, f"File: {fname}\n")
        self.txt_report.insert(tk.END, f"Sheets: {sheet_list}\n")
        self.txt_report.insert(tk.END, f"Attributes (total): {total_attrs}\n")
        self.txt_report.insert(tk.END, f"Rows (total): {total_rows}\n")
        self.txt_report.insert(tk.END, "-"*60 + "\n")

    # -----------------------
    # DQ calculations
    # -----------------------
    def compute_dq(self):
        # Ensure data present
        if self.current_merged_df is None or self.current_merged_df.empty:
            messagebox.showwarning("No data", "No data loaded. Load sheets first.")
            return
        # Determine attributes to analyze
        sel = self.list_attrs.curselection()
        if sel:
            attrs = [self.list_attrs.get(i) for i in sel]
        else:
            # If none selected, assume all
            attrs = [c for c in self.current_merged_df.columns if c != '__sheet']
        if not attrs:
            messagebox.showwarning("No attribute", "No attribute selected.")
            return

        # Build df subset for selected rows
        df = self.current_merged_df.copy()
        if self.selected_rows is None:
            df_sub = df[attrs].copy()
        else:
            df_sub = df.iloc[self.selected_rows][attrs].copy()

        n_rows = len(df_sub)
        if n_rows == 0:
            messagebox.showwarning("No rows", "Selected rows contain no data.")
            return

        # Prepare results
        results = {}
        for a in attrs:
            results[a] = {}

        # Completeness: percent non-null / expected
        if self.dim_vars["completeness"].get():
            for a in attrs:
                filled = df_sub[a].notna() & (df_sub[a].astype(str).str.strip() != "")
                filled_count = int(filled.sum())
                pct = filled_count / n_rows * 100
                results[a]["completeness"] = round(pct, 2)
        else:
            for a in attrs:
                results[a]["completeness"] = None

        # Uniqueness: percent unique non-null values / expected (n_rows)
        if self.dim_vars["uniqueness"].get():
            for a in attrs:
                if a in self.unique_attributes:
                    non_null = df_sub[a].dropna().astype(str).str.strip()
                    if len(non_null) == 0:
                        results[a]["uniqueness"] = 0.0
                    else:
                        unique_count = non_null.nunique()
                        pct = unique_count / n_rows * 100
                        results[a]["uniqueness"] = round(pct, 2)
                else:
                    results[a]["uniqueness"] = None
        else:
            for a in attrs:
                results[a]["uniqueness"] = None

        # Validity: user-defined rule check / expected
        if self.dim_vars["validity"].get():
            for a in attrs:
                rule = self.validity_rules.get(a)
                if rule is None:
                    # If no rule provided, mark as None (not applicable)
                    results[a]["validity"] = None
                else:
                    valid_mask = self.apply_validity_rule(df_sub[a], rule)
                    valid_count = int(valid_mask.sum())
                    pct = valid_count / n_rows * 100
                    results[a]["validity"] = round(pct, 2)
        else:
            for a in attrs:
                results[a]["validity"] = None

        # For other dimensions (accuracy, consistency, timeliness) we currently not implement cross-system checks.
        # They are left as not-applicable or placeholder.

        # Populate results tree
        self.results_tree.delete(*self.results_tree.get_children())
        for a in attrs:
            comp = results[a].get("completeness")
            val = results[a].get("validity")
            uniq = results[a].get("uniqueness")
            comp_str = f"{comp}%" if comp is not None else "-"
            val_str = f"{val}%" if val is not None else "-"
            uniq_str = f"{uniq}%" if uniq is not None else "-"
            self.results_tree.insert("", tk.END, values=(a, comp_str, val_str, uniq_str))

        # Summary scores: average per dimension and total
        summary_parts = []
        dims = []
        if self.dim_vars["completeness"].get():
            dims.append("completeness")
            vals = [results[a]["completeness"] for a in attrs if results[a]["completeness"] is not None]
            avg_comp = round(sum(vals) / len(vals), 2) if vals else None
            summary_parts.append(f"Completeness average: {avg_comp}%")
        if self.dim_vars["validity"].get():
            dims.append("validity")
            vals = [results[a]["validity"] for a in attrs if results[a]["validity"] is not None]
            avg_val = round(sum(vals) / len(vals), 2) if vals else None
            summary_parts.append(f"Validity average: {avg_val}%")
        if self.dim_vars["uniqueness"].get():
            dims.append("uniqueness")
            vals = [results[a]["uniqueness"] for a in attrs if results[a]["uniqueness"] is not None]
            avg_uniq = round(sum(vals) / len(vals), 2) if vals else None
            summary_parts.append(f"Uniqueness average: {avg_uniq}%")

        # Overall DQ total: simple average of activated average dims (equal weights)
        dim_avgs = []
        if self.dim_vars["completeness"].get():
            if 'avg_comp' in locals() and avg_comp is not None:
                dim_avgs.append(avg_comp)
        if self.dim_vars["validity"].get():
            if 'avg_val' in locals() and avg_val is not None:
                dim_avgs.append(avg_val)
        if self.dim_vars["uniqueness"].get():
            if 'avg_uniq' in locals() and avg_uniq is not None:
                dim_avgs.append(avg_uniq)
        overall = round(sum(dim_avgs) / len(dim_avgs), 2) if dim_avgs else None
        if overall is not None:
            summary_parts.append(f"Overall DQ Score: {overall}%")
        else:
            summary_parts.append("Overall DQ Score: -")

        # Update summary label and draft report area
        self.lbl_summary.config(text=" | ".join(summary_parts))
        # Write to draft report
        self.write_draft_report_header()
        self.txt_report.insert(tk.END, "Per-attribute DQ values:\n")
        for a in attrs:
            self.txt_report.insert(tk.END, f"- {a} | Completeness: {results[a]['completeness']}% | Validity: {results[a]['validity']}% | Uniqueness: {results[a]['uniqueness']}%\n")
        self.txt_report.insert(tk.END, "-"*40 + "\n")
        self.txt_report.insert(tk.END, "Summary:\n")
        for p in summary_parts:
            self.txt_report.insert(tk.END, p + "\n")
        self.txt_report.insert(tk.END, "-"*60 + "\n")

    def apply_validity_rule(self, series, rule):
        """Rule dict shape:
           { 'type': 'regex'|'range'|'list', ... } """
        s = series.copy()
        # treat empty as invalid for validity checks (could adjust)
        # regex
        typ = rule.get("type")
        if typ == "regex":
            pattern = rule.get("pattern")
            if pattern is None:
                return pd.Series([False]*len(s))
            try:
                return s.astype(str).fillna("").str.match(pattern)
            except Exception:
                # fallback
                return s.astype(str).fillna("").apply(lambda x: bool(re.match(pattern, x)))
        elif typ == "range":
            # numeric min/max
            minv = rule.get("min")
            maxv = rule.get("max")
            def check_num(x):
                try:
                    xv = float(x)
                    if (minv is not None and xv < minv) or (maxv is not None and xv > maxv):
                        return False
                    return True
                except Exception:
                    return False
            return s.apply(check_num)
        elif typ == "list":
            allowed = rule.get("allowed", [])
            allowed_set = set([str(x).strip().lower() for x in allowed])
            return s.fillna("").astype(str).str.strip().str.lower().apply(lambda x: x in allowed_set)
        else:
            # unknown rule type: return all False
            return pd.Series([False]*len(s))

    # -----------------------
    # Save report / export
    # -----------------------
    def save_report(self):
        # Ask file type
        txt = self.txt_report.get("1.0", tk.END).strip()
        if not txt:
            messagebox.showwarning("Empty", "Draft report is empty.")
            return
        ftypes = [("Text file", "*.txt")]
        if REPORTLAB_AVAILABLE:
            ftypes.append(("PDF file", "*.pdf"))
        path = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=ftypes, title="Save report as")
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext == ".txt":
                with open(path, "w", encoding="utf-8") as f:
                    f.write(txt)
                messagebox.showinfo("Saved", f"Report saved to {path}")
            elif ext == ".pdf":
                if not REPORTLAB_AVAILABLE:
                    messagebox.showerror("Missing library", "reportlab not installed. Install with 'pip install reportlab' to save PDF.")
                    return
                # simple PDF: write text
                c = pdfcanvas.Canvas(path, pagesize=landscape(A4))
                width, height = landscape(A4)
                textobject = c.beginText(30, height - 40)
                textobject.setFont("Helvetica", 10)
                for line in txt.splitlines():
                    textobject.textLine(line)
                    # simple pagination
                    if textobject.getY() < 40:
                        c.drawText(textobject)
                        c.showPage()
                        textobject = c.beginText(30, height - 40)
                        textobject.setFont("Helvetica", 10)
                c.drawText(textobject)
                c.save()
                messagebox.showinfo("Saved", f"Report saved to {path}")
            else:
                messagebox.showerror("Unsupported", "Unsupported file type.")
        except Exception as e:
            messagebox.showerror("Error saving", f"Error saving file: {e}")

    def generate_new_excel(self):
        # Save the current preview table to a new Excel file
        if self.current_merged_df is None or self.current_merged_df.empty:
            messagebox.showwarning("No data", "No data loaded.")
            return
        sel = self.list_attrs.curselection()
        if sel:
            attrs = [self.list_attrs.get(i) for i in sel]
        else:
            attrs = [c for c in self.current_merged_df.columns if c != '__sheet']
        if self.selected_rows is None:
            df_sub = self.current_merged_df[attrs].copy()
        else:
            df_sub = self.current_merged_df.iloc[self.selected_rows][attrs].copy()
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")], title="Save preview to Excel")
        if not path:
            return
        try:
            df_sub.to_excel(path, index=False, engine="openpyxl")
            messagebox.showinfo("Saved", f"Preview saved to {path}")
        except Exception as e:
            messagebox.showerror("Error", f"Unable to save Excel: {e}")

# -----------------------
# Validity Rule Dialog
# -----------------------
class ValidityRuleDialog(tk.Toplevel):
    def __init__(self, parent, attribute_name, existing=None):
        super().__init__(parent)
        self.title(f"Validity rule for: {attribute_name}")
        self.attribute = attribute_name
        self.saved_rule = None
        self.geometry("520x320")
        self.transient(parent)
        self.grab_set()

        # Existing rule may prefill
        self.rule_type = tk.StringVar(value=(existing.get("type") if existing else "regex"))
        self.regex_pattern = tk.StringVar(value=(existing.get("pattern") if existing and existing.get("type")=="regex" else ""))
        self.range_min = tk.StringVar(value=(str(existing.get("min")) if existing and existing.get("type")=="range" and existing.get("min") is not None else ""))
        self.range_max = tk.StringVar(value=(str(existing.get("max")) if existing and existing.get("type")=="range" and existing.get("max") is not None else ""))
        self.allowed_list = tk.StringVar(value=",".join(existing.get("allowed")) if existing and existing.get("type")=="list" else "")

        # Build UI
        frm = ttk.Frame(self)
        frm.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        ttk.Label(frm, text=f"Attribute: {attribute_name}", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0,6))

        # Type selection
        typ_frame = ttk.Frame(frm)
        typ_frame.pack(fill=tk.X, pady=4)
        ttk.Radiobutton(typ_frame, text="Regex", variable=self.rule_type, value="regex", command=self.switch_rule_ui).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(typ_frame, text="Numeric Range", variable=self.rule_type, value="range", command=self.switch_rule_ui).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(typ_frame, text="Allowed List", variable=self.rule_type, value="list", command=self.switch_rule_ui).pack(side=tk.LEFT, padx=6)

        # Stacked frames for content
        self.stack = ttk.Frame(frm)
        self.stack.pack(fill=tk.BOTH, expand=True, pady=6)

        # Regex frame
        self.regex_frame = ttk.Frame(self.stack)
        ttk.Label(self.regex_frame, text="Regex pattern (Python re). Example: ^[A-Za-z0-9\\-]+$").pack(anchor=tk.W, pady=4)
        ttk.Entry(self.regex_frame, textvariable=self.regex_pattern).pack(fill=tk.X, padx=6)

        # Range frame
        self.range_frame = ttk.Frame(self.stack)
        rsub = ttk.Frame(self.range_frame)
        rsub.pack(anchor=tk.W, pady=6)
        ttk.Label(rsub, text="Min:").pack(side=tk.LEFT)
        ttk.Entry(rsub, width=12, textvariable=self.range_min).pack(side=tk.LEFT, padx=6)
        ttk.Label(rsub, text="Max:").pack(side=tk.LEFT, padx=(10,0))
        ttk.Entry(rsub, width=12, textvariable=self.range_max).pack(side=tk.LEFT, padx=6)
        ttk.Label(self.range_frame, text="Note: non-numeric values will be treated as invalid.").pack(anchor=tk.W, pady=4)

        # List frame
        self.list_frame = ttk.Frame(self.stack)
        ttk.Label(self.list_frame, text="Allowed values (comma-separated). Example: PLN,NON-PLN").pack(anchor=tk.W, pady=4)
        ttk.Entry(self.list_frame, textvariable=self.allowed_list).pack(fill=tk.X, padx=6, pady=4)

        # Buttons
        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X, pady=8)
        ttk.Button(btns, text="Save Rule", command=self.save).pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text="Cancel", command=self.cancel).pack(side=tk.LEFT)

        self.switch_rule_ui()

    def switch_rule_ui(self):
        for child in self.stack.winfo_children():
            child.pack_forget()
        typ = self.rule_type.get()
        if typ == "regex":
            self.regex_frame.pack(fill=tk.BOTH, expand=True)
        elif typ == "range":
            self.range_frame.pack(fill=tk.BOTH, expand=True)
        elif typ == "list":
            self.list_frame.pack(fill=tk.BOTH, expand=True)

    def save(self):
        typ = self.rule_type.get()
        if typ == "regex":
            patt = self.regex_pattern.get().strip()
            if not patt:
                if not messagebox.askyesno("Empty pattern", "Regex pattern is empty. Save empty pattern?"):
                    return
            # test compile
            try:
                re.compile(patt)
            except Exception as e:
                messagebox.showerror("Regex error", f"Invalid regex: {e}")
                return
            self.saved_rule = {"type": "regex", "pattern": patt}
        elif typ == "range":
            minv = self.range_min.get().strip()
            maxv = self.range_max.get().strip()
            mv = None
            Mv = None
            try:
                if minv != "":
                    mv = float(minv)
                if maxv != "":
                    Mv = float(maxv)
                if mv is not None and Mv is not None and mv > Mv:
                    messagebox.showerror("Range error", "Min cannot be greater than Max.")
                    return
            except Exception:
                messagebox.showerror("Range error", "Min/Max must be numeric.")
                return
            self.saved_rule = {"type": "range", "min": mv, "max": Mv}
        elif typ == "list":
            vals = [v.strip() for v in self.allowed_list.get().split(",") if v.strip() != ""]
            self.saved_rule = {"type": "list", "allowed": vals}
        else:
            self.saved_rule = None
        self.destroy()

    def cancel(self):
        self.saved_rule = None
        self.destroy()

# -----------------------
# Run the app
# -----------------------
if __name__ == "__main__":
    app = DQAssessorApp()
    app.mainloop()
