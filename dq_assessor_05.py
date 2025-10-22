# dq_assessor.py
# Python 3.10
# DQ Assessment Tools - Version 1.2 - 2025
# Designed & Developed by DIVMES - BIMA KOR

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
import os
import re
from datetime import datetime

# Try import for optional PDF export
try:
    from fpdf import FPDF
    HAS_FPDF = True
except Exception:
    HAS_FPDF = False

# -------------------------
# Helper / Utility functions
# -------------------------
def safe_read_excel(path):
    """Read Excel file and return dict of DataFrames keyed by sheet name."""
    try:
        xls = pd.read_excel(path, sheet_name=None, engine="openpyxl")
        return xls
    except Exception as e:
        raise

def dataframe_preview_to_tree(tree, df, max_rows=500):
    """Populate ttk.Treeview with DataFrame content."""
    tree.delete(*tree.get_children())
    tree["columns"] = list(df.columns)
    tree["show"] = "headings"
    for c in df.columns:
        tree.heading(c, text=str(c))
        # set column width heuristic
        tree.column(c, width=120, anchor='w', stretch=True)
    # limit rows to avoid freeze
    rows = df.head(max_rows).itertuples(index=False, name=None)
    for r in rows:
        tree.insert("", "end", values=[("" if pd.isna(v) else str(v)) for v in r])

def df_to_text_report(df):
    """Return simple textual representation for saving."""
    return df.to_string(index=False)

def ensure_dir(path):
    os.makedirs(os.path.dirname(path), exist_ok=True)

# -------------------------
# Main Application Class
# -------------------------
class DQApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DQ Assessment Tools")
        self.geometry("1100x700")
        self.minsize(900, 600)

        # data holders
        self.excel_path = None
        self.sheets = {}  # sheet_name -> DataFrame
        self.selected_sheets = []  # sheet names chosen
        self.active_df = None  # concatenated DF used for preview/analysis
        self.selected_attributes = []  # keep order of clicks
        self.selected_row_filter = None  # value chosen for row filter (based on first selected attribute)
        self.validity_rules = {}  # attr -> dict {'type': 'regex'/'list', 'pattern':..., 'unique':bool}
        self.unique_attributes = set()

        # UI building
        self._build_ui()
        self._bind_resizing()

    # -------------------------
    # UI BUILD
    # -------------------------
    def _build_ui(self):
        # Top frame: Title
        top = ttk.Frame(self, padding=(8,6))
        top.grid(row=0, column=0, sticky="nsew")
        title = ttk.Label(top, text="DQ Assessment Tools", font=("Segoe UI", 18, "bold"))
        title.pack(side="left", anchor="w")
        ver = ttk.Label(top, text="Version 1.2 - 2025", font=("Segoe UI", 10))
        ver.pack(side="right", anchor="e")

        # Main frame (left controls, right preview/report)
        main = ttk.Frame(self, padding=8)
        main.grid(row=1, column=0, sticky="nsew")
        self.rowconfigure(1, weight=1)
        self.columnconfigure(0, weight=1)
        main.columnconfigure(0, weight=0)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(0, weight=1)

        # Left control panel
        ctrl = ttk.Frame(main, width=360, padding=(6,6))
        ctrl.grid(row=0, column=0, sticky="nswe", padx=(0,8))
        ctrl.columnconfigure(0, weight=1)

        # Upload file
        upload_frame = ttk.LabelFrame(ctrl, text="File", padding=6)
        upload_frame.grid(row=0, column=0, sticky="ew", pady=4)
        upload_button = ttk.Button(upload_frame, text="Upload Excel File", command=self.upload_file)
        upload_button.grid(row=0, column=0, sticky="w")
        self.lbl_filepath = ttk.Label(upload_frame, text="No file selected", wraplength=300)
        self.lbl_filepath.grid(row=1, column=0, sticky="w", pady=4)

        # Sheet selector
        sheet_frame = ttk.LabelFrame(ctrl, text="Sheets / Tables", padding=6)
        sheet_frame.grid(row=1, column=0, sticky="ew", pady=6)
        self.sheet_listbox = tk.Listbox(sheet_frame, selectmode="multiple", height=6, exportselection=False)
        self.sheet_listbox.grid(row=0, column=0, sticky="ew")
        sheet_btn_frame = ttk.Frame(sheet_frame)
        sheet_btn_frame.grid(row=1, column=0, sticky="ew", pady=4)
        ttk.Button(sheet_btn_frame, text="Load Selected", command=self.load_selected_sheets).pack(side="left", padx=4)
        ttk.Button(sheet_btn_frame, text="Clear", command=self.clear_sheets).pack(side="left")

        # Attributes selector
        attr_frame = ttk.LabelFrame(ctrl, text="Attributes (Columns)", padding=6)
        attr_frame.grid(row=2, column=0, sticky="ew", pady=6)
        # Use Treeview for clickable attribute list (to capture click order)
        self.attr_tree = ttk.Treeview(attr_frame, columns=("attr",), show="tree", height=8)
        self.attr_tree.grid(row=0, column=0, sticky="nsew")
        self.attr_tree.bind("<Button-1>", self.attr_click)
        attr_btns = ttk.Frame(attr_frame)
        attr_btns.grid(row=1, column=0, sticky="ew", pady=4)
        ttk.Button(attr_btns, text="Clear Attributes", command=self.clear_selected_attributes).pack(side="left", padx=4)
        ttk.Button(attr_btns, text="Define Validity Rules", command=self.define_validity_rules).pack(side="left", padx=4)

        # Row filter (based on first selected attribute)
        row_frame = ttk.LabelFrame(ctrl, text="Row Filter (by first selected attribute)", padding=6)
        row_frame.grid(row=3, column=0, sticky="ew", pady=6)
        self.row_filter_combo = ttk.Combobox(row_frame, values=["All Rows"], state="readonly")
        self.row_filter_combo.current(0)
        self.row_filter_combo.grid(row=0, column=0, sticky="ew")
        self.row_filter_combo.bind("<<ComboboxSelected>>", lambda e: self.apply_row_filter())

        # Dimension checkboxes
        dim_frame = ttk.LabelFrame(ctrl, text="Dimensions to assess", padding=6)
        dim_frame.grid(row=4, column=0, sticky="ew", pady=6)
        self.dim_vars = {
            "Accuracy": tk.BooleanVar(value=False),
            "Completeness": tk.BooleanVar(value=True),
            "Consistency": tk.BooleanVar(value=False),
            "Timeliness": tk.BooleanVar(value=False),
            "Uniqueness": tk.BooleanVar(value=False),
            "Validity": tk.BooleanVar(value=True),
        }
        for i,(k,v) in enumerate(self.dim_vars.items()):
            cb = ttk.Checkbutton(dim_frame, text=k, variable=v)
            cb.grid(row=i//2, column=i%2, sticky="w", padx=4, pady=2)

        # Action buttons
        actions = ttk.Frame(ctrl)
        actions.grid(row=5, column=0, sticky="ew", pady=6)
        ttk.Button(actions, text="DQ Score", command=self.compute_dq).pack(side="left", padx=4)
        ttk.Button(actions, text="Generate New Excel", command=self.generate_new_excel).pack(side="left", padx=4)
        ttk.Button(actions, text="Save Report (txt/pdf)", command=self.save_report_dialog).pack(side="left", padx=4)

        # Draft Report (top-right)
        right_top = ttk.Frame(main)
        right_top.grid(row=0, column=1, sticky="nsew")
        right_top.rowconfigure(1, weight=1)
        right_top.columnconfigure(0, weight=1)

        draft_frame = ttk.LabelFrame(right_top, text="Draft Report", padding=6)
        draft_frame.grid(row=0, column=0, sticky="nsew")
        # Summary text
        self.txt_report = tk.Text(draft_frame, height=10, wrap="word")
        self.txt_report.grid(row=0, column=0, sticky="nsew")
        draft_frame.rowconfigure(0, weight=1)
        ttk.Button(draft_frame, text="Clear Report", command=lambda: self.txt_report.delete("1.0", tk.END)).grid(row=1, column=0, sticky="e", pady=4)

        # Preview (bottom-right)
        preview_frame = ttk.LabelFrame(right_top, text="Preview", padding=6)
        preview_frame.grid(row=1, column=0, sticky="nsew", pady=8)
        preview_frame.rowconfigure(0, weight=1)
        preview_frame.columnconfigure(0, weight=1)

        # Treeview for preview
        self.preview_tree = ttk.Treeview(preview_frame, show="headings")
        vsb = ttk.Scrollbar(preview_frame, orient="vertical", command=self.preview_tree.yview)
        hsb = ttk.Scrollbar(preview_frame, orient="horizontal", command=self.preview_tree.xview)
        self.preview_tree.configure(yscroll=vsb.set, xscroll=hsb.set)
        self.preview_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        # Footer
        footer = ttk.Frame(self, padding=(6,6))
        footer.grid(row=2, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)
        footer_label = ttk.Label(footer, text="Designed & Developed by DIVMES - BIMA KOR", font=("Segoe UI", 9))
        footer_label.grid(row=0, column=0, sticky="w")
        copyright_label = ttk.Label(footer, text="© {}".format(datetime.now().year), font=("Segoe UI", 9))
        copyright_label.grid(row=0, column=1, sticky="e")

    def _bind_resizing(self):
        for i in range(3):
            self.grid_rowconfigure(i, weight=0)
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

    # -------------------------
    # File / Sheet Handling
    # -------------------------
    def upload_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files","*.xlsx;*.xlsm;*.xls"), ("All files","*.*")])
        if not path:
            return
        try:
            sheets = safe_read_excel(path)
        except Exception as e:
            messagebox.showerror("Error", f"Gagal membaca file Excel:\n{e}")
            return
        self.excel_path = path
        self.sheets = sheets
        self.lbl_filepath.config(text=path)
        # populate sheet listbox
        self.sheet_listbox.delete(0, tk.END)
        for s in sheets.keys():
            self.sheet_listbox.insert(tk.END, s)
        self.txt_report.insert("end", f"Loaded file: {os.path.basename(path)}\nFound sheets: {', '.join(list(sheets.keys()))}\n\n")

    def load_selected_sheets(self):
        sel = self.sheet_listbox.curselection()
        if not sel:
            messagebox.showinfo("Info", "Pilih setidaknya 1 sheet untuk dimuat.")
            return
        names = [self.sheet_listbox.get(i) for i in sel]
        self.selected_sheets = names
        # concatenate sheets vertically with a column SourceSheet for provenance
        frames = []
        for n in names:
            df = self.sheets.get(n).copy()
            df["_SourceSheet"] = n
            frames.append(df)
        try:
            self.active_df = pd.concat(frames, ignore_index=True, sort=False)
        except Exception:
            self.active_df = frames[0].copy()
        # show draft report summary
        cols = list(self.active_df.columns)
        msg = f"Selected sheets: {', '.join(names)}\nAttributes (columns): {len(cols)}\nRows: {len(self.active_df)}\n\n"
        self.txt_report.insert("end", msg)
        # populate attribute tree
        self._refresh_attribute_list()
        # preview full DF initially limited rows for performance
        dataframe_preview_to_tree(self.preview_tree, self.active_df)

    def clear_sheets(self):
        self.selected_sheets = []
        self.active_df = None
        self.sheet_listbox.selection_clear(0, tk.END)
        self.attr_tree.delete(*self.attr_tree.get_children())
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.txt_report.insert("end", "Cleared loaded sheets and preview.\n")

    # -------------------------
    # Attribute selection logic
    # -------------------------
    def _refresh_attribute_list(self):
        self.attr_tree.delete(*self.attr_tree.get_children())
        if self.active_df is None:
            return
        for c in list(self.active_df.columns):
            self.attr_tree.insert("", "end", iid=c, text=c)

        # reset selection tracking
        self.selected_attributes = []
        self.update_row_filter_options()

    def attr_click(self, event):
        """Capture clicks on attribute tree and toggle selection while preserving order of selection."""
        item = self.attr_tree.identify_row(event.y)
        if not item:
            return
        attr = item
        # toggle selection: if already selected remove, else append to end
        if attr in self.selected_attributes:
            self.selected_attributes.remove(attr)
            # visually un-highlight
            try:
                self.attr_tree.item(attr, tags=())
            except:
                pass
        else:
            self.selected_attributes.append(attr)
            # tag for style
            self.attr_tree.item(attr, tags=("selected",))
        # configure tag styles
        self.attr_tree.tag_configure("selected", background="#cfe9ff")
        # update preview and row filter
        self.update_preview_columns()
        self.update_row_filter_options()

    def clear_selected_attributes(self):
        for a in self.selected_attributes:
            try:
                self.attr_tree.item(a, tags=())
            except:
                pass
        self.selected_attributes = []
        self.update_preview_columns()
        self.update_row_filter_options()

    # -------------------------
    # Preview and Row filtering
    # -------------------------
    def update_preview_columns(self):
        if self.active_df is None:
            return
        if not self.selected_attributes:
            # show full df
            dataframe_preview_to_tree(self.preview_tree, self.active_df)
            return
        cols = self.selected_attributes.copy()
        # ensure columns exist
        cols = [c for c in cols if c in self.active_df.columns]
        df = self.active_df[cols].copy()
        # apply any row filter if set
        if self.selected_row_filter and self.selected_row_filter != "__ALL__":
            first_attr = cols[0]
            df = df[df[first_attr].astype(str) == str(self.selected_row_filter)]
        dataframe_preview_to_tree(self.preview_tree, df)

    def update_row_filter_options(self):
        # based on first selected attribute
        options = ["All Rows"]
        self.selected_row_filter = None
        if self.active_df is None or not self.selected_attributes:
            self.row_filter_combo['values'] = options
            self.row_filter_combo.current(0)
            return
        first_attr = self.selected_attributes[0]
        if first_attr not in self.active_df.columns:
            self.row_filter_combo['values'] = options
            self.row_filter_combo.current(0)
            return
        unique_vals = self.active_df[first_attr].dropna().astype(str).unique().tolist()
        # limit if too many values
        if len(unique_vals) > 1000:
            unique_vals = unique_vals[:1000]
        options.extend(unique_vals)
        self.row_filter_combo['values'] = options
        self.row_filter_combo.current(0)

    def apply_row_filter(self):
        sel = self.row_filter_combo.get()
        if sel in (None, "", "All Rows"):
            self.selected_row_filter = "__ALL__"
        else:
            self.selected_row_filter = sel
        self.update_preview_columns()

    # -------------------------
    # Validity rule definition
    # -------------------------
    def define_validity_rules(self):
        """Open a dialog to define validity rules / uniqueness per attribute."""
        if self.active_df is None:
            messagebox.showinfo("Info", "Muat data sheet terlebih dahulu.")
            return
        # choose attribute to define rule for
        attrs = list(self.active_df.columns)
        sel = simpledialog.askstring("Define Validity Rules",
                                     "Masukkan nama atribut (kolom) untuk diatur\nKetik 'ALL' untuk daftar semua atribut:\n\nContoh: SerialNumber")
        if not sel:
            return
        if sel.strip().upper() == "ALL":
            # open a simple loop to input for all attributes (or skip)
            for a in attrs:
                self._single_validity_dialog(a)
            messagebox.showinfo("Selesai", "Validity rules ditetapkan untuk atribut (jika ada input).")
            return
        if sel not in attrs:
            messagebox.showerror("Error", "Atribut tidak ditemukan dalam data.")
            return
        self._single_validity_dialog(sel)

    def _single_validity_dialog(self, attr):
        dlg = tk.Toplevel(self)
        dlg.title(f"Validity rule for '{attr}'")
        dlg.geometry("480x260")
        ttk.Label(dlg, text=f"Atribut: {attr}", font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=8, pady=6)
        frm = ttk.Frame(dlg, padding=8)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Tipe validasi (pilih):").grid(row=0, column=0, sticky="w")
        vtype = tk.StringVar(value="none")
        ttk.Radiobutton(frm, text="None (anggap valid bila terisi)", variable=vtype, value="none").grid(row=1, column=0, sticky="w")
        ttk.Radiobutton(frm, text="Regex pattern", variable=vtype, value="regex").grid(row=2, column=0, sticky="w")
        ttk.Radiobutton(frm, text="Allowed values (comma separated)", variable=vtype, value="list").grid(row=3, column=0, sticky="w")

        ttk.Label(frm, text="Pattern / Values:").grid(row=4, column=0, sticky="w", pady=(8,0))
        pattern_entry = ttk.Entry(frm, width=60)
        pattern_entry.grid(row=5, column=0, sticky="ew", pady=4)

        unique_var = tk.BooleanVar(value=(attr in self.unique_attributes))
        ttk.Checkbutton(frm, text="Mark this attribute as UNIQUE (use for Uniqueness metric)", variable=unique_var).grid(row=6, column=0, sticky="w", pady=6)

        def save_rule():
            t = vtype.get()
            p = pattern_entry.get().strip()
            if t == "regex" and not p:
                messagebox.showerror("Error", "Untuk regex, masukkan pattern yang valid.")
                return
            if t == "list" and not p:
                messagebox.showerror("Error", "Untuk allowed values, masukkan daftar nilai dipisah koma.")
                return
            if t == "regex":
                try:
                    re.compile(p)
                except re.error as ex:
                    messagebox.showerror("Error", f"Pattern regex tidak valid: {ex}")
                    return
            self.validity_rules[attr] = {"type": t, "pattern": p}
            if unique_var.get():
                self.unique_attributes.add(attr)
            else:
                if attr in self.unique_attributes:
                    self.unique_attributes.remove(attr)
            dlg.destroy()
            self.txt_report.insert("end", f"Rule set for '{attr}': {self.validity_rules.get(attr)}; unique={attr in self.unique_attributes}\n")

        btn_frame = ttk.Frame(dlg)
        btn_frame.pack(fill="x", pady=8)
        ttk.Button(btn_frame, text="Save", command=save_rule).pack(side="right", padx=6)
        ttk.Button(btn_frame, text="Cancel", command=dlg.destroy).pack(side="right")

    # -------------------------
    # DQ Computation
    # -------------------------
    def compute_dq(self):
        if self.active_df is None:
            messagebox.showinfo("Info", "Muat data terlebih dahulu sebelum menghitung DQ.")
            return
        dims = [k for k,v in self.dim_vars.items() if v.get()]
        if not dims:
            messagebox.showinfo("Info", "Pilih minimal 1 dimensi untuk dianalisis.")
            return

        # base df: filtered by selected attributes & row filter
        if self.selected_attributes:
            cols = [c for c in self.selected_attributes if c in self.active_df.columns]
            df = self.active_df[cols].copy()
        else:
            df = self.active_df.copy()
            cols = list(df.columns)

        if self.selected_row_filter and self.selected_row_filter != "__ALL__":
            first_attr = cols[0]
            df = df[df[first_attr].astype(str) == str(self.selected_row_filter)]

        n_rows = len(df)
        report_lines = []
        report_lines.append(f"DQ Assessment Report - {datetime.now().isoformat(timespec='seconds')}")
        report_lines.append(f"Sheets: {', '.join(self.selected_sheets)}")
        report_lines.append(f"Attributes assessed: {', '.join(cols)}")
        report_lines.append(f"Rows considered: {n_rows}")
        report_lines.append("Selected dimensions: " + ", ".join(dims))
        report_lines.append("")

        # Completeness
        if "Completeness" in dims:
            # completeness per attribute = non-null count / n_rows (or total expected)
            compl_scores = {}
            for c in cols:
                total_expected = n_rows
                if total_expected == 0:
                    score = None
                else:
                    filled = df[c].notna().sum()
                    score = filled / total_expected
                compl_scores[c] = score
                report_lines.append(f"Completeness - {c}: {'' if score is None else f'{score*100:.2f}%'} ({df[c].notna().sum()} of {total_expected})")
            # overall completeness average (exclude None)
            scores = [v for v in compl_scores.values() if v is not None]
            overall_compl = sum(scores)/len(scores) if scores else None
            report_lines.append(f"Overall Completeness: {'' if overall_compl is None else f'{overall_compl*100:.2f}%'}")
            report_lines.append("")

        # Uniqueness
        if "Uniqueness" in dims:
            uniq_scores = {}
            for c in cols:
                if c not in self.unique_attributes:
                    report_lines.append(f"Uniqueness - {c}: SKIPPED (not marked unique)")
                    uniq_scores[c] = None
                    continue
                total_expected = n_rows
                if total_expected == 0:
                    score = None
                else:
                    non_null = df[c].dropna().astype(str)
                    unique_count = non_null.nunique()
                    score = unique_count / total_expected
                uniq_scores[c] = score
                report_lines.append(f"Uniqueness - {c}: {'' if score is None else f'{score*100:.2f}%'} (unique {non_null.nunique() if total_expected else 0} of {total_expected})")
            scores = [v for v in uniq_scores.values() if v is not None]
            overall_uniq = sum(scores)/len(scores) if scores else None
            report_lines.append(f"Overall Uniqueness: {'' if overall_uniq is None else f'{overall_uniq*100:.2f}%'}")
            report_lines.append("")

        # Validity
        if "Validity" in dims:
            val_scores = {}
            for c in cols:
                total_expected = n_rows
                if total_expected == 0:
                    score = None
                else:
                    series = df[c]
                    valid_count = 0
                    # if there's a rule defined, apply; else treat non-empty as valid
                    rule = self.validity_rules.get(c)
                    if rule:
                        t = rule.get("type")
                        p = rule.get("pattern", "")
                        if t == "regex":
                            prog = re.compile(p)
                            for v in series:
                                if pd.isna(v):
                                    continue
                                try:
                                    if prog.fullmatch(str(v)):
                                        valid_count += 1
                                except Exception:
                                    # if regex runtime fail, treat as invalid
                                    continue
                        elif t == "list":
                            allowed = [x.strip() for x in p.split(",")]
                            for v in series:
                                if pd.isna(v):
                                    continue
                                if str(v).strip() in allowed:
                                    valid_count += 1
                        else:  # none
                            for v in series:
                                if not pd.isna(v):
                                    valid_count += 1
                    else:
                        # no rule: default valid if not null
                        for v in series:
                            if not pd.isna(v):
                                valid_count += 1
                    score = valid_count / total_expected if total_expected else None
                val_scores[c] = score
                report_lines.append(f"Validity - {c}: {'' if score is None else f'{score*100:.2f}%'}")
            scores = [v for v in val_scores.values() if v is not None]
            overall_val = sum(scores)/len(scores) if scores else None
            report_lines.append(f"Overall Validity: {'' if overall_val is None else f'{overall_val*100:.2f}%'}")
            report_lines.append("")

        # Accuracy / Consistency / Timeliness (placeholders - not active per request)
        if "Accuracy" in dims:
            report_lines.append("Accuracy: NOT APPLIED (requires field-level fielding / real-world checks).")
            report_lines.append("")
        if "Consistency" in dims:
            report_lines.append("Consistency: NOT APPLIED (requires cross-system references).")
            report_lines.append("")
        if "Timeliness" in dims:
            report_lines.append("Timeliness: NOT APPLIED (requires target-time metadata).")
            report_lines.append("")

        # Display in Draft Report window and also store last report text
        final_report = "\n".join(report_lines)
        self.txt_report.delete("1.0", tk.END)
        self.txt_report.insert("1.0", final_report)
        self.last_report_text = final_report

    # -------------------------
    # Save / Export
    # -------------------------
    def save_report_dialog(self):
        if not hasattr(self, "last_report_text") or not self.last_report_text:
            messagebox.showinfo("Info", "Tidak ada laporan untuk disimpan. Jalankan 'DQ Score' terlebih dahulu.")
            return
        # ask file type
        choice = messagebox.askquestion("Save Report", "Simpan sebagai PDF? (Yes = PDF, No = TXT)")
        if choice == "yes":
            # save as pdf using fpdf
            if not HAS_FPDF:
                messagebox.showerror("Error", "Library fpdf tidak ditemukan. Instal dengan: pip install fpdf\nAtau simpan sebagai .txt.")
                return
            path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF","*.pdf")])
            if not path:
                return
            try:
                pdf = FPDF()
                pdf.set_auto_page_break(auto=True, margin=15)
                pdf.add_page()
                pdf.set_font("Arial", size=12)
                # header
                pdf.cell(0, 8, "DQ Assessment Tools", ln=True, align="C")
                pdf.cell(0, 6, f"Generated: {datetime.now().isoformat(sep=' ')}", ln=True, align="C")
                pdf.ln(6)
                # write report text (wrap)
                for line in self.last_report_text.splitlines():
                    # break long lines to 100 chars
                    while len(line) > 100:
                        pdf.multi_cell(0, 6, line[:100])
                        line = line[100:]
                    pdf.multi_cell(0, 6, line)
                # footer
                pdf.ln(6)
                pdf.set_font("Arial", size=9)
                pdf.cell(0, 6, "Designed & Developed by DIVMES - BIMA KOR", ln=True, align="L")
                pdf.output(path)
                messagebox.showinfo("Saved", f"Report saved to {path}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save PDF: {e}")
        else:
            # save as txt
            path = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[("Text","*.txt")])
            if not path:
                return
            try:
                with open(path, "w", encoding="utf-8") as f:
                    f.write("DQ Assessment Tools\n")
                    f.write(f"Generated: {datetime.now().isoformat(sep=' ')}\n\n")
                    f.write(self.last_report_text)
                    f.write("\n\nDesigned & Developed by DIVMES - BIMA KOR\nVersion 1.2 - 2025\n")
                messagebox.showinfo("Saved", f"Report saved to {path}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save txt: {e}")

    def generate_new_excel(self):
        """Save current preview (the DataFrame currently displayed) to a new Excel file."""
        if self.active_df is None:
            messagebox.showinfo("Info", "Muat data terlebih dahulu.")
            return
        # derive df from preview state
        if self.selected_attributes:
            cols = [c for c in self.selected_attributes if c in self.active_df.columns]
            df = self.active_df[cols].copy()
        else:
            df = self.active_df.copy()
        if self.selected_row_filter and self.selected_row_filter != "__ALL__":
            first_attr = cols[0]
            df = df[df[first_attr].astype(str) == str(self.selected_row_filter)]
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel","*.xlsx")])
        if not path:
            return
        try:
            df.to_excel(path, index=False, engine="openpyxl")
            messagebox.showinfo("Saved", f"Preview saved to {path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save Excel: {e}")

# -------------------------
# Run application
# -------------------------
if __name__ == "__main__":
    app = DQApp()
    app.mainloop()
