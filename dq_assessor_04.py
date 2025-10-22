"""
DQ Assessor Tools
Python 3.10
Thonny-ready single-file application

Name app: DQ Assessor Tools
Version: Version 1.1 - 2025
Designed & Developed by DIVMES - BIMA KOR

Features implemented:
- Load Excel file (.xlsx) and pick a sheet
- Detect attributes (columns) and number of rows
- Attribute selector (multi-select) + "All Attributes"
- Row selector with Search + multi-select (defaults to all rows)
- Buttons to toggle data quality dimensions (Accuracy/Consistency/Timeliness currently disabled)
- Define rules for attributes: mark as Unique / Validity (regex)
- Compute Completeness, Uniqueness, Validity; compute combined DQ Score
- Scrollable UI, resizable window
- Export analysis result to PDF (requires reportlab or fpdf). Falls back to saving summary CSV if neither is installed.

Notes:
- This is a standalone file. Tested on Python 3.10 with pandas, openpyxl, reportlab/fpdf optional.
- If running in Thonny: open this file and Run. Install missing packages via Tools -> Manage packages.

"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import re
import math
import os
import datetime

# Try PDF libraries
pdf_backend = None
try:
    from reportlab.lib.pagesizes import letter, landscape
    from reportlab.pdfgen import canvas
    pdf_backend = 'reportlab'
except Exception:
    try:
        from fpdf import FPDF
        pdf_backend = 'fpdf'
    except Exception:
        pdf_backend = None

APP_TITLE = "DQ Assessor Tools"
APP_VERSION = "Version 1.1 - 2025"
APP_BYLINE = "Designed & Developed by DIVMES - BIMA KOR"

class DQApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE}  -  {APP_VERSION}")
        self.geometry('1100x700')
        self.minsize(900,600)

        # Data holders
        self.df = None
        self.sheet_names = []
        self.current_sheet = None
        self.attributes = []
        self.rules = {}  # attr -> {unique:bool, validity_regex: str or None}

        # selections
        self.selected_attrs = []
        self.selected_rows_idx = None  # list of integer row indices
        self.active_dims = {"Accuracy": False, "Completeness": True, "Consistency": False, "Timeliness": False, "Uniqueness": False, "Validity": False}

        self._build_ui()

    def _build_ui(self):
        # Top frame for file / sheet controls
        top = ttk.Frame(self)
        top.pack(side='top', fill='x', padx=6, pady=6)

        self.file_label = ttk.Label(top, text='No file loaded')
        self.file_label.pack(side='left')

        ttk.Button(top, text='Open Excel', command=self.open_file).pack(side='right')
        ttk.Label(top, text=' ').pack(side='right')

        # Main panes
        main_pane = ttk.Panedwindow(self, orient='horizontal')
        main_pane.pack(fill='both', expand=True, padx=6, pady=6)

        # Left control pane
        left_frame = ttk.Frame(main_pane)
        left_frame.pack(fill='both', expand=True)
        main_pane.add(left_frame, weight=1)

        # Right output pane
        right_frame = ttk.Frame(main_pane)
        right_frame.pack(fill='both', expand=True)
        main_pane.add(right_frame, weight=3)

        # Left - sheet and attributes
        sheet_frame = ttk.LabelFrame(left_frame, text='Sheet / Attributes')
        sheet_frame.pack(fill='both', expand=True, padx=4, pady=4)

        self.sheet_cb = ttk.Combobox(sheet_frame, state='readonly')
        self.sheet_cb.pack(fill='x', padx=6, pady=4)
        self.sheet_cb.bind('<<ComboboxSelected>>', self.sheet_changed)

        # Attribute list with scrollbar and 'All Attributes' checkbox
        attr_label = ttk.Label(sheet_frame, text='Attributes (columns)')
        attr_label.pack(anchor='w', padx=6)

        attr_box_frame = ttk.Frame(sheet_frame)
        attr_box_frame.pack(fill='both', expand=True, padx=6, pady=4)

        self.attr_listbox = tk.Listbox(attr_box_frame, selectmode='extended', exportselection=False)
        self.attr_listbox.pack(side='left', fill='both', expand=True)
        self.attr_listbox.bind('<<ListboxSelect>>', self.on_attr_select)

        attr_scroll = ttk.Scrollbar(attr_box_frame, orient='vertical', command=self.attr_listbox.yview)
        attr_scroll.pack(side='right', fill='y')
        self.attr_listbox.config(yscrollcommand=attr_scroll.set)

        self.all_attrs_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(sheet_frame, text='All Attributes', variable=self.all_attrs_var, command=self.toggle_all_attributes).pack(anchor='w', padx=6)

        ttk.Button(sheet_frame, text='Define Attribute Rules', command=self.open_rules_window).pack(padx=6, pady=6, anchor='e')

        # Row selection (searchable)
        row_frame = ttk.LabelFrame(left_frame, text='Row selection (Search)')
        row_frame.pack(fill='both', expand=True, padx=4, pady=4)

        search_bar = ttk.Frame(row_frame)
        search_bar.pack(fill='x', padx=6, pady=4)
        self.search_var = tk.StringVar()
        ttk.Entry(search_bar, textvariable=self.search_var).pack(side='left', fill='x', expand=True)
        ttk.Button(search_bar, text='Search', command=self.apply_row_search).pack(side='left', padx=4)
        ttk.Button(search_bar, text='Clear', command=self.clear_row_search).pack(side='left')

        row_box_frame = ttk.Frame(row_frame)
        row_box_frame.pack(fill='both', expand=True, padx=6, pady=4)

        self.row_listbox = tk.Listbox(row_box_frame, selectmode='extended', exportselection=False)
        self.row_listbox.pack(side='left', fill='both', expand=True)
        self.row_listbox.bind('<<ListboxSelect>>', self.on_row_select)

        row_scroll = ttk.Scrollbar(row_box_frame, orient='vertical', command=self.row_listbox.yview)
        row_scroll.pack(side='right', fill='y')
        self.row_listbox.config(yscrollcommand=row_scroll.set)

        ttk.Button(row_frame, text='Select All Rows', command=self.select_all_rows).pack(padx=6, pady=4, anchor='e')

        # Dimension toggles
        dims_frame = ttk.LabelFrame(left_frame, text='DQ Dimensions (toggle)')
        dims_frame.pack(fill='x', padx=4, pady=4)

        for dim in self.active_dims.keys():
            var = tk.BooleanVar(value=self.active_dims[dim])
            chk = ttk.Checkbutton(dims_frame, text=dim, variable=var, command=lambda d=dim, v=var: self.toggle_dim(d, v))
            chk.pack(side='left', padx=4, pady=4)
            # Disable buttons for dimensions not yet implemented
            if dim in ['Accuracy', 'Consistency', 'Timeliness']:
                chk.state(['disabled'])

        ttk.Button(left_frame, text='Compute DQ Score', command=self.compute_dq_score).pack(fill='x', padx=6, pady=6)

        # Export
        export_frame = ttk.Frame(left_frame)
        export_frame.pack(fill='x', padx=4, pady=4)
        ttk.Button(export_frame, text='Export Result to PDF', command=self.export_pdf).pack(side='left', padx=4)
        ttk.Button(export_frame, text='Save Result (CSV)', command=self.save_csv).pack(side='left')

        # Right - outputs and table preview
        info_frame = ttk.LabelFrame(right_frame, text='Summary')
        info_frame.pack(fill='x', padx=4, pady=4)

        self.summary_text = tk.Text(info_frame, height=8)
        self.summary_text.pack(fill='both', expand=True, padx=4, pady=4)
        self.summary_text.configure(state='disabled')

        table_frame = ttk.LabelFrame(right_frame, text='Table preview')
        table_frame.pack(fill='both', expand=True, padx=4, pady=4)

        self.table = ttk.Treeview(table_frame, show='headings')
        self.table.pack(fill='both', expand=True, side='left')
        tv_scroll = ttk.Scrollbar(table_frame, orient='vertical', command=self.table.yview)
        tv_scroll.pack(side='right', fill='y')
        self.table.config(yscrollcommand=tv_scroll.set)

        # Footer
        footer = ttk.Frame(self)
        footer.pack(side='bottom', fill='x')
        ttk.Label(footer, text=APP_BYLINE).pack(side='left', padx=6, pady=4)
        ttk.Label(footer, text=APP_VERSION).pack(side='right', padx=6)

    # ---------- File / sheet handling ----------
    def open_file(self):
        filetypes = [('Excel files', '*.xlsx *.xlsm'), ('All files', '*.*')]
        fname = filedialog.askopenfilename(title='Open Excel file', filetypes=filetypes)
        if not fname:
            return
        try:
            xl = pd.ExcelFile(fname)
            self.sheet_names = xl.sheet_names
            self.file_label.config(text=os.path.basename(fname))
            self.sheet_cb['values'] = self.sheet_names
            if self.sheet_names:
                self.sheet_cb.current(0)
                self.load_sheet(fname, self.sheet_names[0])
        except Exception as e:
            messagebox.showerror('Error', f'Failed to open file: {e}')

    def load_sheet(self, filename, sheetname):
        try:
            df = pd.read_excel(filename, sheet_name=sheetname, engine='openpyxl')
            # normalize df
            df.columns = [str(c) for c in df.columns]
            self.df = df
            self.current_sheet = sheetname
            self.attributes = list(df.columns)
            # reset rules if attributes changed
            for a in self.attributes:
                if a not in self.rules:
                    self.rules[a] = {'unique': False, 'valid_regex': None}
            self.refresh_attribute_list()
            self.refresh_row_list()
            self.refresh_table_preview()
            self.update_summary()
        except Exception as e:
            messagebox.showerror('Error', f'Failed to load sheet: {e}')

    def sheet_changed(self, event=None):
        sel = self.sheet_cb.get()
        if not sel:
            return
        # reload from file label path
        path = self.file_label.cget('text')
        # assume full path isn't shown; re-open by asking user for file again
        # Simpler: ask user to re-open file if they need to change sheet from a previously-loaded file
        # For UX: if pandas ExcelFile was used, we kept sheet names but not full path; user can re-open file.
        # Here attempt to re-open same file by asking user to pick it (since path not stored)
        messagebox.showinfo('Info', 'To change sheet, please re-open the Excel file and select desired sheet if needed.')

    # ---------- UI refresh helpers ----------
    def refresh_attribute_list(self):
        self.attr_listbox.delete(0, tk.END)
        for a in self.attributes:
            display = a
            if self.rules.get(a, {}).get('unique'):
                display += '  [Unique]'
            if self.rules.get(a, {}).get('valid_regex'):
                display += '  [ValidRule]'
            self.attr_listbox.insert(tk.END, display)

    def refresh_row_list(self, filter_text=None):
        self.row_listbox.delete(0, tk.END)
        if self.df is None:
            return
        # show rows as "index - small preview"
        for idx, row in self.df.iterrows():
            preview = ' | '.join([str(row[c])[:20] for c in self.df.columns[:3]])
            label = f"{idx} : {preview}"
            if filter_text:
                if filter_text.lower() in label.lower():
                    self.row_listbox.insert(tk.END, label)
            else:
                self.row_listbox.insert(tk.END, label)

    def refresh_table_preview(self, maxrows=200):
        # clear
        for c in self.table.get_children():
            self.table.delete(c)
        self.table['columns'] = list(self.df.columns[:10]) if self.df is not None else []
        for col in self.table['columns']:
            self.table.heading(col, text=col)
            self.table.column(col, width=120, anchor='w')
        if self.df is None:
            return
        for idx, r in self.df.head(maxrows).iterrows():
            rowvals = [str(r[c])[:80] for c in self.table['columns']]
            self.table.insert('', 'end', values=rowvals)

    def update_summary(self):
        self.summary_text.configure(state='normal')
        self.summary_text.delete('1.0', tk.END)
        if self.df is None:
            self.summary_text.insert(tk.END, 'No data loaded.\n')
        else:
            nrows = len(self.df)
            ncols = len(self.df.columns)
            self.summary_text.insert(tk.END, f'Sheet: {self.current_sheet}\n')
            self.summary_text.insert(tk.END, f'Rows: {nrows}  |  Attributes: {ncols}\n')
            self.summary_text.insert(tk.END, f'Active dimensions: {", ".join([k for k,v in self.active_dims.items() if v])}\n')
        self.summary_text.configure(state='disabled')

    # ---------- Selection handlers ----------
    def on_attr_select(self, event=None):
        sel = self.attr_listbox.curselection()
        if sel:
            self.selected_attrs = [self.attributes[i] for i in sel]
            self.all_attrs_var.set(False)
        else:
            self.selected_attrs = []
        # update preview somewhere if needed

    def toggle_all_attributes(self):
        if self.all_attrs_var.get() and self.attributes:
            # select all
            self.attr_listbox.select_set(0, tk.END)
            self.selected_attrs = list(self.attributes)
        else:
            self.attr_listbox.select_clear(0, tk.END)
            self.selected_attrs = []

    def apply_row_search(self):
        q = self.search_var.get().strip()
        self.refresh_row_list(filter_text=q if q else None)

    def clear_row_search(self):
        self.search_var.set('')
        self.refresh_row_list()

    def on_row_select(self, event=None):
        sel = self.row_listbox.curselection()
        if sel and self.df is not None:
            # map visual listbox indices back to dataframe indices: the listbox items are in the same order as df.iterrows
            # but some filtering may have occurred. So extract indices from item labels.
            idxs = []
            for i in sel:
                lbl = self.row_listbox.get(i)
                m = re.match(r"^(\d+)\s*:\s*", lbl)
                if m:
                    idxs.append(int(m.group(1)))
            self.selected_rows_idx = idxs
        else:
            self.selected_rows_idx = None

    def select_all_rows(self):
        if self.df is None:
            return
        self.row_listbox.select_set(0, tk.END)
        self.selected_rows_idx = list(self.df.index)

    # ---------- Attribute rules window ----------
    def open_rules_window(self):
        if not self.attributes:
            messagebox.showinfo('Info', 'Load a sheet first to define rules')
            return
        w = tk.Toplevel(self)
        w.title('Define Attribute Rules')
        w.geometry('800x500')

        frm = ttk.Frame(w)
        frm.pack(fill='both', expand=True, padx=6, pady=6)

        canvasf = tk.Canvas(frm)
        canvasf.pack(side='left', fill='both', expand=True)
        scr = ttk.Scrollbar(frm, orient='vertical', command=canvasf.yview)
        scr.pack(side='right', fill='y')
        canvasf.configure(yscrollcommand=scr.set)

        inner = ttk.Frame(canvasf)
        canvasf.create_window((0,0), window=inner, anchor='nw')

        def on_config(event):
            canvasf.configure(scrollregion=canvasf.bbox('all'))
        inner.bind('<Configure>', on_config)

        entries = {}
        for i, a in enumerate(self.attributes):
            row = ttk.Frame(inner)
            row.pack(fill='x', pady=2)
            ttk.Label(row, text=a, width=40).pack(side='left')
            uvar = tk.BooleanVar(value=self.rules.get(a, {}).get('unique', False))
            ttk.Checkbutton(row, text='Unique', variable=uvar).pack(side='left', padx=6)
            vvar = tk.StringVar(value=self.rules.get(a, {}).get('valid_regex') or '')
            ttk.Label(row, text='Validity regex (optional)').pack(side='left', padx=6)
            ventry = ttk.Entry(row, textvariable=vvar, width=30)
            ventry.pack(side='left', padx=6)
            entries[a] = (uvar, vvar)

        def save_rules():
            for a, (uvar, vvar) in entries.items():
                reg = vvar.get().strip() or None
                # validate regex
                if reg:
                    try:
                        re.compile(reg)
                    except re.error as e:
                        messagebox.showerror('Regex error', f'Invalid regex for {a}: {e}')
                        return
                self.rules[a] = {'unique': bool(uvar.get()), 'valid_regex': reg}
            w.destroy()
            self.refresh_attribute_list()
            messagebox.showinfo('Saved', 'Attribute rules saved')

        ttk.Button(w, text='Save rules', command=save_rules).pack(pady=6)

    # ---------- DQ computations ----------
    def toggle_dim(self, dim, var):
        self.active_dims[dim] = bool(var.get())
        self.update_summary()

    def compute_dq_score(self):
        if self.df is None:
            messagebox.showinfo('Info', 'Load data first')
            return
        attrs = self.selected_attrs if self.selected_attrs else list(self.df.columns)
        rows = self.selected_rows_idx if self.selected_rows_idx is not None else list(self.df.index)
        if not attrs:
            messagebox.showinfo('Info', 'Select attributes to analyze')
            return
        n_cells = len(rows) * len(attrs)
        # Completeness: filled cells / expected
        filled = 0
        for r in rows:
            for a in attrs:
                v = self.df.at[r, a]
                if pd.notna(v) and str(v).strip() != '':
                    filled += 1
        completeness = (filled / n_cells * 100) if n_cells>0 else 0

        # Uniqueness: for attributes marked unique
        unique_attrs = [a for a in attrs if self.rules.get(a, {}).get('unique')]
        uniqueness_scores = []
        for a in unique_attrs:
            series = self.df.loc[rows, a].astype(object).fillna('<<__NA__>>').astype(str)
            # consider non-empty only
            non_empty = series[series != '' ].replace('<<__NA__>>', '')
            total_should = len(rows)
            num_unique = non_empty.nunique()
            # definition: unique percentage = unique_count / total_should
            score = (num_unique / total_should * 100) if total_should>0 else 0
            uniqueness_scores.append(score)
        uniqueness = sum(uniqueness_scores)/len(uniqueness_scores) if uniqueness_scores else None

        # Validity: attributes with regex or defined valid
        valid_attrs = [a for a in attrs if self.rules.get(a, {}).get('valid_regex')]
        validity_scores = []
        for a in valid_attrs:
            reg = self.rules[a]['valid_regex']
            series = self.df.loc[rows, a].astype(object).fillna('').astype(str)
            match_count = 0
            total = len(series)
            if reg:
                pattern = re.compile(reg)
                for v in series:
                    if v is None:
                        continue
                    if v.strip() != '' and pattern.fullmatch(v.strip()):
                        match_count += 1
            else:
                # if no regex, treat non-empty as valid
                match_count = series.str.strip().astype(bool).sum()
            score = (match_count / total * 100) if total>0 else 0
            validity_scores.append(score)
        validity = sum(validity_scores)/len(validity_scores) if validity_scores else None

        # Combine selected active dims into final DQ Score (simple average of active dims that are implemented)
        implemented = []
        values_for_combination = []
        if self.active_dims.get('Completeness'):
            implemented.append('Completeness')
            values_for_combination.append(completeness)
        if self.active_dims.get('Uniqueness') and uniqueness is not None:
            implemented.append('Uniqueness')
            values_for_combination.append(uniqueness)
        if self.active_dims.get('Validity') and validity is not None:
            implemented.append('Validity')
            values_for_combination.append(validity)

        if values_for_combination:
            dq_score = sum(values_for_combination)/len(values_for_combination)
        else:
            dq_score = None

        # Show results
        txt = []
        txt.append(f'Attributes analyzed: {len(attrs)}')
        txt.append(f'Rows analyzed: {len(rows)}')
        txt.append(f'Completeness: {completeness:.2f}%')
        if uniqueness is not None:
            txt.append(f'Uniqueness (avg over unique attrs): {uniqueness:.2f}%')
        else:
            txt.append('Uniqueness: N/A (no attributes marked Unique)')
        if validity is not None:
            txt.append(f'Validity (avg over valid-rule attrs): {validity:.2f}%')
        else:
            txt.append('Validity: N/A (no attributes with validity rules)')
        if dq_score is not None:
            txt.append(f'Combined DQ Score (mean of active dims): {dq_score:.2f}%')
        else:
            txt.append('Combined DQ Score: N/A (no implemented dims selected)')

        self.summary_text.configure(state='normal')
        self.summary_text.delete('1.0', tk.END)
        self.summary_text.insert(tk.END, '\n'.join(txt))
        self.summary_text.configure(state='disabled')

        # store last result for export
        self.last_result = {
            'attrs': attrs,
            'rows': rows,
            'completeness': completeness,
            'uniqueness': uniqueness,
            'validity': validity,
            'dq_score': dq_score,
            'timestamp': datetime.datetime.now()
        }

    # ---------- Export / Save ----------
    def export_pdf(self):
        if not hasattr(self, 'last_result'):
            messagebox.showinfo('Info', 'Compute DQ Score first before exporting')
            return
        save_path = filedialog.asksaveasfilename(defaultextension='.pdf', filetypes=[('PDF file','*.pdf')])
        if not save_path:
            return
        data = self.last_result
        # create simple PDF
        if pdf_backend == 'reportlab':
            try:
                c = canvas.Canvas(save_path, pagesize=landscape(letter))
                c.setFont('Helvetica-Bold', 16)
                c.drawString(40, 520, APP_TITLE)
                c.setFont('Helvetica', 10)
                c.drawString(40, 500, APP_BYLINE + '   ' + APP_VERSION)
                c.drawString(40, 480, 'Exported: ' + data['timestamp'].strftime('%Y-%m-%d %H:%M:%S'))
                y = 450
                c.setFont('Helvetica', 11)
                c.drawString(40, y, f"Attributes analyzed: {len(data['attrs'])}")
                y -= 18
                c.drawString(40, y, f"Rows analyzed: {len(data['rows'])}")
                y -= 18
                c.drawString(40, y, f"Completeness: {data['completeness']:.2f}%")
                y -= 18
                if data['uniqueness'] is not None:
                    c.drawString(40, y, f"Uniqueness: {data['uniqueness']:.2f}%")
                    y -= 18
                if data['validity'] is not None:
                    c.drawString(40, y, f"Validity: {data['validity']:.2f}%")
                    y -= 18
                if data['dq_score'] is not None:
                    c.drawString(40, y, f"Combined DQ Score: {data['dq_score']:.2f}%")
                    y -= 18
                # list attrs (multi-line)
                y -= 10
                c.setFont('Helvetica-Bold', 11)
                c.drawString(40, y, 'Attributes included:')
                y -= 14
                c.setFont('Helvetica', 10)
                for a in data['attrs']:
                    c.drawString(45, y, f'- {a}')
                    y -= 12
                    if y < 40:
                        c.showPage()
                        y = 520
                c.save()
                messagebox.showinfo('Saved', f'PDF saved to {save_path}')
            except Exception as e:
                messagebox.showerror('Error', f'Failed to export PDF via reportlab: {e}')
        elif pdf_backend == 'fpdf':
            try:
                pdf = FPDF(orientation='L', unit='mm', format='A4')
                pdf.add_page()
                pdf.set_font('Arial', 'B', 16)
                pdf.cell(0, 10, APP_TITLE, ln=True)
                pdf.set_font('Arial', '', 10)
                pdf.cell(0, 8, APP_BYLINE + '   ' + APP_VERSION, ln=True)
                pdf.cell(0, 8, 'Exported: ' + data['timestamp'].strftime('%Y-%m-%d %H:%M:%S'), ln=True)
                pdf.ln(4)
                pdf.set_font('Arial', '', 12)
                pdf.cell(0, 8, f"Attributes analyzed: {len(data['attrs'])}", ln=True)
                pdf.cell(0, 8, f"Rows analyzed: {len(data['rows'])}", ln=True)
                pdf.cell(0, 8, f"Completeness: {data['completeness']:.2f}%", ln=True)
                if data['uniqueness'] is not None:
                    pdf.cell(0, 8, f"Uniqueness: {data['uniqueness']:.2f}%", ln=True)
                if data['validity'] is not None:
                    pdf.cell(0, 8, f"Validity: {data['validity']:.2f}%", ln=True)
                if data['dq_score'] is not None:
                    pdf.cell(0, 8, f"Combined DQ Score: {data['dq_score']:.2f}%", ln=True)
                pdf.ln(4)
                pdf.set_font('Arial', 'B', 12)
                pdf.cell(0, 8, 'Attributes included:', ln=True)
                pdf.set_font('Arial', '', 10)
                for a in data['attrs']:
                    pdf.cell(0, 6, f'- {a}', ln=True)
                pdf.output(save_path)
                messagebox.showinfo('Saved', f'PDF saved to {save_path}')
            except Exception as e:
                messagebox.showerror('Error', f'Failed to export PDF via fpdf: {e}')
        else:
            # fallback: save CSV summary
            try:
                csv_path = os.path.splitext(save_path)[0] + '_summary.csv'
                rows = data['rows']
                attrs = data['attrs']
                subdf = self.df.loc[rows, attrs]
                subdf.to_csv(csv_path, index=True)
                messagebox.showinfo('Saved', f'No PDF library installed. Saved CSV summary to {csv_path}.\nTo enable PDF export, install reportlab or fpdf packages.')
            except Exception as e:
                messagebox.showerror('Error', f'Failed to save summary CSV: {e}')

    def save_csv(self):
        if not hasattr(self, 'last_result'):
            messagebox.showinfo('Info', 'Compute DQ Score first before saving')
            return
        data = self.last_result
        save_path = filedialog.asksaveasfilename(defaultextension='.csv', filetypes=[('CSV file','*.csv')])
        if not save_path:
            return
        try:
            rows = data['rows']
            attrs = data['attrs']
            subdf = self.df.loc[rows, attrs]
            subdf.to_csv(save_path, index=True)
            messagebox.showinfo('Saved', f'CSV saved to {save_path}')
        except Exception as e:
            messagebox.showerror('Error', f'Failed to save CSV: {e}')


if __name__ == '__main__':
    app = DQApp()
    app.mainloop()
