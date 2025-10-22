# dq_assessor.py
# Python 3.10
# GUI lightweight untuk mengases kualitas data aset dari file Excel
# Dependensi: pandas, openpyxl
# Jalankan di Thonny

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
import re
from typing import Dict, Any, List, Tuple

# ----------------------
# Helper / Model
# ----------------------
class AttributeRule:
    """
    Representasi aturan validitas untuk sebuah atribut.
    rule_type: 'none', 'regex', 'range', 'allowed'
    params:
      - regex: {'pattern': str}
      - range: {'min': float|int|None, 'max': float|int|None}
      - allowed: {'values': set([...])}
    """
    def __init__(self, rule_type: str = 'none', params: dict | None = None, is_unique: bool = False):
        self.rule_type = rule_type
        self.params = params or {}
        self.is_unique = is_unique

    def validate_value(self, val) -> bool:
        """Return True if value valid or if value is NaN/empty (we treat empty as invalid for validity metric)."""
        if pd.isna(val):
            return False
        if self.rule_type == 'none':
            # if no rule defined, consider everything valid (but empty already filtered)
            return True
        if self.rule_type == 'regex':
            pattern = self.params.get('pattern', '')
            try:
                return bool(re.fullmatch(pattern, str(val)))
            except re.error:
                return False
        if self.rule_type == 'range':
            try:
                v = float(val)
            except Exception:
                return False
            mn = self.params.get('min', None)
            mx = self.params.get('max', None)
            if (mn is not None) and (v < mn):
                return False
            if (mx is not None) and (v > mx):
                return False
            return True
        if self.rule_type == 'allowed':
            allowed = self.params.get('values', set())
            return str(val) in allowed
        return False

# ----------------------
# Main Application
# ----------------------
class DQAssessorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DQ Assessor - Excel (Thonny / Python 3.10)")
        self.geometry("1100x700")
        self.minsize(1000, 600)
        # ----------------------
        # Header / Title Section
        # ----------------------
        header_frame = tk.Frame(self, bg="#004d99", padx=10, pady=10)
        header_frame.pack(fill="x")

        title_label = tk.Label(
            header_frame,
            text="TOOLS FOR DQ ASSESSMENTS",
            font=("Segoe UI", 16, "bold"),
            fg="white",
            bg="#004d99"
        )
        title_label.pack()

        # Data
        self.df: pd.DataFrame | None = None
        self.filename: str | None = None
        self.attributes: List[str] = []
        # rules: attr -> AttributeRule
        self.rules: Dict[str, AttributeRule] = {}
        # selected attributes and rows
        self.selected_attrs: List[str] = []
        self.selected_rows: List[int] = []

        # UI
        self.create_widgets()

    def create_widgets(self):
        # Top frame: Load file
        top = ttk.Frame(self)
        top.pack(fill='x', padx=8, pady=6)

        btn_load = ttk.Button(top, text="Load Excel", command=self.load_excel)
        btn_load.pack(side='left')

        self.lbl_file = ttk.Label(top, text="No file loaded")
        self.lbl_file.pack(side='left', padx=10)

        # Middle: left panel attributes, right panel rows & controls
        middle = ttk.Frame(self)
        middle.pack(fill='both', expand=True, padx=8, pady=6)

        # Left panel - attributes selection & properties
        left = ttk.LabelFrame(middle, text="Attributes (Fields / Columns)")
        left.pack(side='left', fill='y', padx=6, pady=6)

        # All attributes checkbox
        self.var_all_attrs = tk.BooleanVar(value=False)
        chk_all = ttk.Checkbutton(left, text="All Attributes", variable=self.var_all_attrs, command=self.toggle_all_attributes)
        chk_all.pack(anchor='w', padx=6, pady=(6,0))

        lbl_avail = ttk.Label(left, text="Available attributes:")
        lbl_avail.pack(anchor='w', padx=6, pady=(6,0))

        self.lst_avail = tk.Listbox(left, selectmode='extended', width=36, height=18)
        self.lst_avail.pack(padx=6, pady=4)
        self.lst_avail.bind("<Double-Button-1>", self.add_selected_attrs)

        btn_add_attr = ttk.Button(left, text="Add ->", command=self.add_selected_attrs)
        btn_add_attr.pack(padx=6, pady=(0,6))

        lbl_sel = ttk.Label(left, text="Selected attributes (double-click to remove):")
        lbl_sel.pack(anchor='w', padx=6, pady=(6,0))

        self.lst_selected = tk.Listbox(left, selectmode='browse', width=36, height=8)
        self.lst_selected.pack(padx=6, pady=4)
        self.lst_selected.bind("<Double-Button-1>", self.remove_selected_attr)

        # Attribute properties
        btn_props = ttk.Button(left, text="Attribute Properties...", command=self.open_attr_properties)
        btn_props.pack(padx=6, pady=(6,10))

        # Right panel - rows selection and dimension buttons
        right = ttk.Frame(middle)
        right.pack(side='left', fill='both', expand=True, padx=6, pady=6)

        # Search frame
        search_frame = ttk.LabelFrame(right, text="Search / Select Rows")
        search_frame.pack(fill='x', padx=6, pady=6)

        search_controls = ttk.Frame(search_frame)
        search_controls.pack(fill='x', padx=6, pady=4)

        self.entry_search = ttk.Entry(search_controls)
        self.entry_search.pack(side='left', fill='x', expand=True, padx=(0,6))
        self.entry_search.insert(0, "")

        btn_search = ttk.Button(search_controls, text="Search", command=self.perform_search)
        btn_search.pack(side='left')

        btn_clear_search = ttk.Button(search_controls, text="Clear", command=self.clear_search)
        btn_clear_search.pack(side='left', padx=(6,0))

        # Search results list
        lbl_search_res = ttk.Label(search_frame, text="Search results (double-click to add):")
        lbl_search_res.pack(anchor='w', padx=6)
        self.lst_search = tk.Listbox(search_frame, selectmode='extended', height=8)
        self.lst_search.pack(fill='x', padx=6, pady=4)
        self.lst_search.bind("<Double-Button-1>", self.add_selected_rows)

        btn_add_row = ttk.Button(search_frame, text="Add Selected Rows ->", command=self.add_selected_rows)
        btn_add_row.pack(padx=6, pady=(0,6))

        # Selected rows list
        lbl_sel_rows = ttk.Label(right, text="Selected rows for analysis (double-click to remove):")
        lbl_sel_rows.pack(anchor='w', padx=6, pady=(6,0))
        self.lst_sel_rows = tk.Listbox(right, selectmode='browse', height=6)
        self.lst_sel_rows.pack(fill='x', padx=6, pady=4)
        self.lst_sel_rows.bind("<Double-Button-1>", self.remove_selected_rows)

        btn_clear_rows = ttk.Button(right, text="Clear Selected Rows", command=self.clear_selected_rows)
        btn_clear_rows.pack(padx=6, pady=(0,6))

        # Dimension toggles
        dims_frame = ttk.LabelFrame(right, text="Dimensions (toggle)")
        dims_frame.pack(fill='x', padx=6, pady=6)

        # Use boolean vars for toggles
        self.var_accuracy = tk.BooleanVar(value=False)
        self.var_completeness = tk.BooleanVar(value=True)
        self.var_consistency = tk.BooleanVar(value=False)
        self.var_timeliness = tk.BooleanVar(value=False)
        self.var_uniqueness = tk.BooleanVar(value=False)
        self.var_validity = tk.BooleanVar(value=False)

        cb_acc = ttk.Checkbutton(dims_frame, text="Accuracy (disabled)", variable=self.var_accuracy, state='disabled')
        cb_acc.grid(row=0, column=0, sticky='w', padx=6, pady=2)

        cb_comp = ttk.Checkbutton(dims_frame, text="Completeness", variable=self.var_completeness)
        cb_comp.grid(row=0, column=1, sticky='w', padx=6, pady=2)

        cb_cons = ttk.Checkbutton(dims_frame, text="Consistency (disabled)", variable=self.var_consistency, state='disabled')
        cb_cons.grid(row=1, column=0, sticky='w', padx=6, pady=2)

        cb_time = ttk.Checkbutton(dims_frame, text="Timeliness (disabled)", variable=self.var_timeliness, state='disabled')
        cb_time.grid(row=1, column=1, sticky='w', padx=6, pady=2)

        cb_uniq = ttk.Checkbutton(dims_frame, text="Uniqueness", variable=self.var_uniqueness)
        cb_uniq.grid(row=2, column=0, sticky='w', padx=6, pady=2)

        cb_val = ttk.Checkbutton(dims_frame, text="Validity", variable=self.var_validity)
        cb_val.grid(row=2, column=1, sticky='w', padx=6, pady=2)

        # Buttons compute
        btn_frame = ttk.Frame(right)
        btn_frame.pack(fill='x', padx=6, pady=6)

        btn_dq = ttk.Button(btn_frame, text="DQ Score (compute)", command=self.compute_dq_score)
        btn_dq.pack(side='left', padx=(0,8))

        btn_show_preview = ttk.Button(btn_frame, text="Show Data Preview", command=self.show_data_preview)
        btn_show_preview.pack(side='left')

        # Bottom: results / logs
        bottom = ttk.LabelFrame(self, text="Results / Log")
        bottom.pack(fill='both', expand=True, padx=8, pady=(0,8))

        self.txt_results = tk.Text(bottom, wrap='word', height=12)
        self.txt_results.pack(fill='both', expand=True, padx=6, pady=6)

    # ----------------------
    # Footer Section
    # ----------------------
        footer_frame = tk.Frame(self, bg="#f0f0f0", pady=5)
        footer_frame.pack(fill="x", side="bottom")

        footer_label_1 = tk.Label(
            footer_frame,
            text="Designed & Developed by DIVMES - BIMA KOR",
            font=("Segoe UI", 9),
            bg="#f0f0f0",
            fg="#333333"
        )
        footer_label_1.pack()

        footer_label_2 = tk.Label(
            footer_frame,
            text="Version 1.0 - 2025",
            font=("Segoe UI", 9, "italic"),
            bg="#f0f0f0",
            fg="#666666"
        )
        footer_label_2.pack()

    # ----------------------
    # File loading
    # ----------------------
    def load_excel(self):
        path = filedialog.askopenfilename(title="Select Excel file", filetypes=[("Excel files", "*.xlsx *.xls")])
        if not path:
            return
        try:
            df = pd.read_excel(path, engine='openpyxl')
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membaca file: {e}")
            return
        self.df = df
        self.filename = path
        self.lbl_file.config(text=f"Loaded: {path.split('/')[-1]} | Rows: {len(df)} | Columns: {len(df.columns)}")
        self.attributes = list(df.columns.astype(str))
        # init rules for any new attribute
        for a in self.attributes:
            if a not in self.rules:
                self.rules[a] = AttributeRule()
        self.refresh_attribute_lists()
        self.log(f"File loaded: {path} (rows={len(df)}, cols={len(df.columns)})")

    def refresh_attribute_lists(self):
        # populate available attributes listbox
        self.lst_avail.delete(0, tk.END)
        for a in self.attributes:
            self.lst_avail.insert(tk.END, a)
        # selected attributes preserved when possible; update selected listbox
        self.lst_selected.delete(0, tk.END)
        for a in self.selected_attrs:
            if a in self.attributes:
                self.lst_selected.insert(tk.END, a)
        # if all attr checked, select all underlying
        if self.var_all_attrs.get():
            self.lst_selected.delete(0, tk.END)
            for a in self.attributes:
                self.lst_selected.insert(tk.END, a)
            self.selected_attrs = self.attributes.copy()

    def toggle_all_attributes(self):
        if self.var_all_attrs.get():
            # select all
            self.selected_attrs = self.attributes.copy()
            self.lst_selected.delete(0, tk.END)
            for a in self.selected_attrs:
                self.lst_selected.insert(tk.END, a)
        else:
            # clear selection
            self.selected_attrs = []
            self.lst_selected.delete(0, tk.END)

    def add_selected_attrs(self, event=None):
        sel = [self.lst_avail.get(i) for i in self.lst_avail.curselection()]
        for a in sel:
            if a not in self.selected_attrs:
                self.selected_attrs.append(a)
                self.lst_selected.insert(tk.END, a)
        # if user manually selects attributes, unset All Attributes
        if len(self.selected_attrs) != len(self.attributes):
            self.var_all_attrs.set(False)

    def remove_selected_attr(self, event=None):
        # remove double-clicked item
        sel_idx = self.lst_selected.curselection()
        if not sel_idx:
            return
        idx = sel_idx[0]
        val = self.lst_selected.get(idx)
        self.lst_selected.delete(idx)
        if val in self.selected_attrs:
            self.selected_attrs.remove(val)
        self.var_all_attrs.set(len(self.selected_attrs) == len(self.attributes))

    # ----------------------
    # Rows search & selection
    # ----------------------
    def perform_search(self):
        if self.df is None:
            messagebox.showinfo("Info", "Load Excel file terlebih dahulu.")
            return
        q = self.entry_search.get().strip()
        self.lst_search.delete(0, tk.END)
        # if empty query, show first 100 rows
        if q == "":
            # show first 200 rows preview
            n = min(200, len(self.df))
            for i in range(n):
                preview = self.row_preview(i)
                self.lst_search.insert(tk.END, f"{i} : {preview}")
            self.log(f"Search: empty -> menampilkan {n} baris pertama")
            return
        # search across selected attributes if any, else across all
        search_attrs = self.selected_attrs if self.selected_attrs else self.attributes
        mask = pd.Series(False, index=self.df.index)
        for a in search_attrs:
            try:
                # convert to string then check contains
                s = self.df[a].astype(str).fillna("")
                mask = mask | s.str.contains(q, case=False, na=False)
            except Exception:
                # ignore column if cannot cast
                continue
        hits = self.df[mask]
        count = len(hits)
        if count == 0:
            self.lst_search.insert(tk.END, "No results")
            self.log(f"Search query '{q}' -> no results")
            return
        # show hits (index and preview)
        for idx in hits.index:
            self.lst_search.insert(tk.END, f"{idx} : {self.row_preview(idx)}")
        self.log(f"Search query '{q}' -> {count} hits")

    def row_preview(self, idx, width_chars: int = 80) -> str:
        # create compact preview of a row: attr1=val1; attr2=val2; ...
        if self.df is None:
            return ""
        row = self.df.loc[idx]
        parts = []
        attrs = self.selected_attrs if self.selected_attrs else self.attributes
        for a in attrs[:6]:
            v = row.get(a, "")
            s = str(v) if not pd.isna(v) else ""
            s = s.replace("\n", " ")
            parts.append(f"{a}={s}")
        preview = "; ".join(parts)
        if len(preview) > width_chars:
            preview = preview[:width_chars-3] + "..."
        return preview

    def clear_search(self):
        self.entry_search.delete(0, tk.END)
        self.lst_search.delete(0, tk.END)
        self.log("Search cleared.")

    def add_selected_rows(self, event=None):
        sel = [self.lst_search.get(i) for i in self.lst_search.curselection()]
        if not sel:
            # maybe user clicked button; take all selected in listbox
            sel = [self.lst_search.get(i) for i in range(self.lst_search.size()) if i in self.lst_search.curselection()]
        for s in sel:
            if s == "No results":
                continue
            idx_str = s.split(":", 1)[0].strip()
            try:
                idx = int(idx_str)
            except Exception:
                # if not integer index (like string index), keep as string
                idx = idx_str
            if idx not in self.selected_rows:
                self.selected_rows.append(idx)
                self.lst_sel_rows.insert(tk.END, str(idx))
        self.log(f"Added {len(sel)} rows to selected rows.")

    def remove_selected_rows(self, event=None):
        sel_idx = self.lst_sel_rows.curselection()
        if not sel_idx:
            return
        idx = sel_idx[0]
        val = self.lst_sel_rows.get(idx)
        self.lst_sel_rows.delete(idx)
        try:
            v = int(val)
        except Exception:
            v = val
        if v in self.selected_rows:
            self.selected_rows.remove(v)
        self.log(f"Removed row {val} from selection.")

    def clear_selected_rows(self):
        self.selected_rows = []
        self.lst_sel_rows.delete(0, tk.END)
        self.log("Selected rows cleared.")

    # ----------------------
    # Attribute properties & rules
    # ----------------------
    def open_attr_properties(self):
        # Open a dialog listing all attributes with controls:
        # - Is Unique? (checkbox)
        # - Define validity rule (button)
        if not self.attributes:
            messagebox.showinfo("Info", "Tidak ada atribut. Load file dulu.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Attribute Properties & Validity Rules")
        dlg.geometry("700x500")

        frame = ttk.Frame(dlg)
        frame.pack(fill='both', expand=True, padx=8, pady=8)

        canvas = tk.Canvas(frame)
        scrollbar = ttk.Scrollbar(frame, orient='vertical', command=canvas.yview)
        inner = ttk.Frame(canvas)

        inner.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0,0), window=inner, anchor='nw')
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

        entries = {}

        for i, a in enumerate(self.attributes):
            rowf = ttk.Frame(inner)
            rowf.pack(fill='x', pady=4)

            lbl = ttk.Label(rowf, text=a, width=36)
            lbl.pack(side='left', padx=4)

            var_unique = tk.BooleanVar(value=self.rules.get(a, AttributeRule()).is_unique)
            chk = ttk.Checkbutton(rowf, text="Unique", variable=var_unique)
            chk.pack(side='left', padx=6)

            btn_rule = ttk.Button(rowf, text="Set Rule", command=lambda attr=a: self.define_rule_dialog(attr))
            btn_rule.pack(side='left', padx=6)

            # show current rule summary
            rule_summary = ttk.Label(rowf, text=self.rule_summary(a), width=40)
            rule_summary.pack(side='left', padx=6)

            entries[a] = (var_unique, rule_summary)

        def on_save():
            # read all var_unique values
            for a, (varu, lblsum) in entries.items():
                self.rules[a].is_unique = bool(varu.get())
                lblsum.config(text=self.rule_summary(a))
            dlg.destroy()
            self.log("Attribute properties updated.")

        btn_save = ttk.Button(dlg, text="Save & Close", command=on_save)
        btn_save.pack(pady=6)

    def rule_summary(self, attr):
        r = self.rules.get(attr)
        if r is None:
            return "No rule"
        if r.rule_type == 'none':
            return "No rule"
        if r.rule_type == 'regex':
            return f"Regex: {r.params.get('pattern','')}"
        if r.rule_type == 'range':
            mn = r.params.get('min', '')
            mx = r.params.get('max', '')
            return f"Range: {mn} .. {mx}"
        if r.rule_type == 'allowed':
            vals = r.params.get('values', set())
            sample = ", ".join(list(vals)[:5])
            return f"Allowed ({len(vals)}): {sample}"
        return "Unknown rule"

    def define_rule_dialog(self, attr):
        # small dialog to define rule for attr
        dlg = tk.Toplevel(self)
        dlg.title(f"Define Rule: {attr}")
        dlg.geometry("480x300")

        r = self.rules.get(attr, AttributeRule())

        var_type = tk.StringVar(value=r.rule_type)

        frm = ttk.Frame(dlg)
        frm.pack(fill='both', expand=True, padx=8, pady=8)

        ttk.Radiobutton(frm, text="No rule", variable=var_type, value='none').pack(anchor='w', pady=4)
        ttk.Radiobutton(frm, text="Regex (full match)", variable=var_type, value='regex').pack(anchor='w', pady=4)
        ttk.Radiobutton(frm, text="Numeric range (min/max)", variable=var_type, value='range').pack(anchor='w', pady=4)
        ttk.Radiobutton(frm, text="Allowed values (comma separated)", variable=var_type, value='allowed').pack(anchor='w', pady=4)

        # dynamic area
        dyn = ttk.Frame(frm)
        dyn.pack(fill='x', pady=8)

        # Regex entry
        lbl_re = ttk.Label(dyn, text="Pattern:")
        ent_re = ttk.Entry(dyn)
        ent_re.insert(0, r.params.get('pattern',''))

        # Range entries
        lbl_min = ttk.Label(dyn, text="Min:")
        ent_min = ttk.Entry(dyn)
        if r.params.get('min') is not None:
            ent_min.insert(0, str(r.params.get('min')))
        lbl_max = ttk.Label(dyn, text="Max:")
        ent_max = ttk.Entry(dyn)
        if r.params.get('max') is not None:
            ent_max.insert(0, str(r.params.get('max')))

        # Allowed values
        lbl_allowed = ttk.Label(dyn, text="Allowed (comma separated):")
        ent_allowed = ttk.Entry(dyn)
        if r.params.get('values'):
            ent_allowed.insert(0, ",".join(list(r.params.get('values'))))

        def refresh_dyn(*_):
            for w in dyn.winfo_children():
                w.pack_forget()
            t = var_type.get()
            if t == 'regex':
                lbl_re.pack(anchor='w'); ent_re.pack(fill='x')
            elif t == 'range':
                lbl_min.pack(anchor='w'); ent_min.pack(fill='x'); lbl_max.pack(anchor='w'); ent_max.pack(fill='x')
            elif t == 'allowed':
                lbl_allowed.pack(anchor='w'); ent_allowed.pack(fill='x')

        var_type.trace_add('write', refresh_dyn)
        refresh_dyn()

        var_unique = tk.BooleanVar(value=r.is_unique)
        chk_unique = ttk.Checkbutton(frm, text="Mark attribute as UNIQUE (apply Uniqueness metric)", variable=var_unique)
        chk_unique.pack(anchor='w', pady=6)

        def on_save_rule():
            typ = var_type.get()
            params = {}
            if typ == 'regex':
                params['pattern'] = ent_re.get().strip()
            elif typ == 'range':
                mn = ent_min.get().strip()
                mx = ent_max.get().strip()
                params['min'] = float(mn) if mn != "" else None
                params['max'] = float(mx) if mx != "" else None
            elif typ == 'allowed':
                vals = [v.strip() for v in ent_allowed.get().split(",") if v.strip()!=""]
                params['values'] = set(vals)
            newrule = AttributeRule(rule_type=typ, params=params, is_unique=bool(var_unique.get()))
            self.rules[attr] = newrule
            dlg.destroy()
            self.log(f"Rule set for '{attr}': {self.rule_summary(attr)}")

        btn_save = ttk.Button(frm, text="Save Rule", command=on_save_rule)
        btn_save.pack(pady=6)

    # ----------------------
    # Computation DQ metrics
    # ----------------------
    def compute_dq_score(self):
        if self.df is None:
            messagebox.showinfo("Info", "Load Excel file terlebih dahulu.")
            return
        # determine attributes to use
        attrs = self.selected_attrs.copy() if self.selected_attrs else self.attributes.copy()
        if not attrs:
            messagebox.showinfo("Info", "Tidak ada atribut terpilih.")
            return
        # determine row indices to evaluate
        if self.selected_rows:
            # ensure indices exist
            rows = [r for r in self.selected_rows if r in self.df.index]
            if not rows:
                rows = list(self.df.index)
            else:
                pass
        else:
            rows = list(self.df.index)

        # metrics flags
        do_completeness = bool(self.var_completeness.get())
        do_uniqueness = bool(self.var_uniqueness.get())
        do_validity = bool(self.var_validity.get())

        # prepare results
        per_attr_results = {}

        total_attrs = len(attrs)
        summary_lines = []
        self.log(f"Computing DQ metrics on {len(rows)} rows x {len(attrs)} attributes. Dimensions: "
                 f"Completeness={do_completeness}, Uniqueness={do_uniqueness}, Validity={do_validity}")

        for a in attrs:
            col = self.df.loc[rows, a] if a in self.df.columns else pd.Series([pd.NA]*len(rows), index=rows)
            total = len(col)
            # completeness
            filled = col.notna().sum()
            completeness = (filled / total) * 100 if total > 0 else 0.0

            # uniqueness
            uniqueness = None
            if do_uniqueness and self.rules.get(a, AttributeRule()).is_unique:
                # uniqueness = unique non-null count / total rows
                unique_nonnull = col.dropna().astype(str).nunique()
                uniqueness = (unique_nonnull / total) * 100 if total>0 else 0.0

            # validity
            validity = None
            if do_validity and self.rules.get(a, AttributeRule()).rule_type != 'none':
                rule = self.rules[a]
                valid_count = 0
                for v in col:
                    if rule.validate_value(v):
                        valid_count += 1
                validity = (valid_count / total) * 100 if total>0 else 0.0

            per_attr_results[a] = {
                'total': total,
                'filled': int(filled),
                'completeness': completeness,
                'uniqueness': uniqueness,
                'validity': validity
            }

        # compute overall DQ score (average of selected metrics across attributes)
        # For attributes where a metric is not applicable (e.g., uniqueness not marked unique), exclude from average for that metric.
        scores = []
        metric_counts = {'completeness': 0, 'uniqueness': 0, 'validity': 0}
        metric_sums = {'completeness': 0.0, 'uniqueness': 0.0, 'validity': 0.0}

        for a, res in per_attr_results.items():
            if do_completeness:
                metric_sums['completeness'] += res['completeness']
                metric_counts['completeness'] += 1
            if do_uniqueness and (res['uniqueness'] is not None):
                metric_sums['uniqueness'] += res['uniqueness']
                metric_counts['uniqueness'] += 1
            if do_validity and (res['validity'] is not None):
                metric_sums['validity'] += res['validity']
                metric_counts['validity'] += 1

        overall_components = []
        if do_completeness and metric_counts['completeness']>0:
            overall_components.append(metric_sums['completeness']/metric_counts['completeness'])
        if do_uniqueness and metric_counts['uniqueness']>0:
            overall_components.append(metric_sums['uniqueness']/metric_counts['uniqueness'])
        if do_validity and metric_counts['validity']>0:
            overall_components.append(metric_sums['validity']/metric_counts['validity'])

        overall_score = sum(overall_components)/len(overall_components) if overall_components else None

        # Output: show per-attr and overall
        self.txt_results.delete('1.0', tk.END)
        self.txt_results.insert(tk.END, f"Data file: {self.filename}\n")
        self.txt_results.insert(tk.END, f"Rows analyzed: {len(rows)}\n")
        self.txt_results.insert(tk.END, f"Attributes analyzed: {len(attrs)}\n\n")

        # per attribute table
        header = f"{'Attribute':40s} {'Filled':>8s} {'Total':>8s} {'Completeness%':>15s} {'Uniqueness%':>12s} {'Validity%':>10s}\n"
        self.txt_results.insert(tk.END, header)
        self.txt_results.insert(tk.END, "-"*110 + "\n")
        for a, r in per_attr_results.items():
            uniq_s = f"{r['uniqueness']:.2f}" if r['uniqueness'] is not None else "-"
            val_s = f"{r['validity']:.2f}" if r['validity'] is not None else "-"
            line = f"{a:40.40s} {r['filled']:8d} {r['total']:8d} {r['completeness']:15.2f} {uniq_s:12s} {val_s:10s}\n"
            self.txt_results.insert(tk.END, line)

        self.txt_results.insert(tk.END, "\n")
        if overall_score is not None:
            self.txt_results.insert(tk.END, f"Overall DQ Score (average of selected dimensions) = {overall_score:.2f}%\n")
        else:
            self.txt_results.insert(tk.END, f"Overall DQ Score: Not available (no applicable dimensions selected)\n")

        # also show metric breakdown
        if do_completeness:
            avg_comp = (metric_sums['completeness']/metric_counts['completeness']) if metric_counts['completeness']>0 else None
            if avg_comp is not None:
                self.txt_results.insert(tk.END, f"Average Completeness = {avg_comp:.2f}%\n")
        if do_uniqueness:
            if metric_counts['uniqueness']>0:
                avg_uniq = metric_sums['uniqueness']/metric_counts['uniqueness']
                self.txt_results.insert(tk.END, f"Average Uniqueness (only attributes marked Unique) = {avg_uniq:.2f}%\n")
            else:
                self.txt_results.insert(tk.END, f"Uniqueness: no attributes marked Unique\n")
        if do_validity:
            if metric_counts['validity']>0:
                avg_val = metric_sums['validity']/metric_counts['validity']
                self.txt_results.insert(tk.END, f"Average Validity (only attributes with rules) = {avg_val:.2f}%\n")
            else:
                self.txt_results.insert(tk.END, f"Validity: no attributes have rules defined\n")

        self.log("DQ computation completed.")

    # ----------------------
    # Utility / UI helpers
    # ----------------------
    def show_data_preview(self):
        if self.df is None:
            messagebox.showinfo("Info", "Load Excel file terlebih dahulu.")
            return
        # Show a simple dialog with small preview (first 200 rows or selected rows)
        preview_win = tk.Toplevel(self)
        preview_win.title("Data Preview")
        preview_win.geometry("1000x600")

        text = tk.Text(preview_win, wrap='none')
        text.pack(fill='both', expand=True)

        # build preview DataFrame
        if self.selected_rows:
            rows = [r for r in self.selected_rows if r in self.df.index]
            if not rows:
                rows = list(self.df.index[:200])
        else:
            rows = list(self.df.index[:200])

        attrs = self.selected_attrs if self.selected_attrs else self.attributes
        try:
            sub = self.df.loc[rows, attrs]
        except Exception:
            sub = self.df.loc[rows, self.df.columns[:min(10,len(self.df.columns))]]

        text.insert(tk.END, sub.to_string())

    def log(self, msg: str):
        self.txt_results.insert(tk.END, f"[LOG] {msg}\n")
        self.txt_results.see(tk.END)

# ----------------------
# Run
# ----------------------
def main():
    app = DQAssessorApp()
    app.mainloop()

if __name__ == "__main__":
    main()
