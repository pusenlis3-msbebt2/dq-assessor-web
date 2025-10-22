import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import pandas as pd
import numpy as np
from datetime import datetime
import os
from fpdf import FPDF

class DQAssessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DQ Assessor Tools")
        self.root.geometry("1400x900")
        self.root.minsize(1200, 700)
        
        # Data variables
        self.df = None
        self.file_path = None
        self.sheet_names = []
        self.selected_attributes = []
        self.selected_rows = []
        self.analysis_history = []
        
        self.setup_ui()
        
    def setup_ui(self):
        # Configure style
        self.style = ttk.Style()
        self.style.configure('Title.TLabel', font=('Arial', 16, 'bold'))
        self.style.configure('Header.TLabel', font=('Arial', 11, 'bold'))
        
        # Main container
        main_container = ttk.Frame(self.root)
        main_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Header
        header_frame = ttk.Frame(main_container)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        title_label = ttk.Label(header_frame, text="DQ Assessor Tools", style='Title.TLabel')
        title_label.pack(pady=5)
        
        version_label = ttk.Label(header_frame, text="Version 1.1 - 2025", style='Header.TLabel')
        version_label.pack()
        
        developer_label = ttk.Label(header_frame, text="Designed & Developed by DIVMES - BIMA KOR", 
                                   font=('Arial', 9, 'italic'))
        developer_label.pack()
        
        # Main content frame
        content_frame = ttk.Frame(main_container)
        content_frame.pack(fill=tk.BOTH, expand=True)
        
        # Left panel - Controls
        left_frame = ttk.LabelFrame(content_frame, text="Control Panel", padding=10)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        
        # Right panel - Results
        right_frame = ttk.LabelFrame(content_frame, text="Analysis Results", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # Create scrollable left panel
        left_canvas = tk.Canvas(left_frame)
        left_scrollbar = ttk.Scrollbar(left_frame, orient="vertical", command=left_canvas.yview)
        self.scrollable_left_frame = ttk.Frame(left_canvas)
        
        self.scrollable_left_frame.bind(
            "<Configure>",
            lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all"))
        )
        
        left_canvas.create_window((0, 0), window=self.scrollable_left_frame, anchor="nw")
        left_canvas.configure(yscrollcommand=left_scrollbar.set)
        
        left_canvas.pack(side="left", fill="both", expand=True)
        left_scrollbar.pack(side="right", fill="y")
        
        # Bind mouse wheel to left canvas
        left_canvas.bind("<MouseWheel>", lambda e: left_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
        
        # File selection
        file_frame = ttk.LabelFrame(self.scrollable_left_frame, text="📁 File & Sheet Selection", padding=10)
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        file_button = tk.Button(file_frame, text="Browse Excel File", command=self.load_excel_file,
                               bg='#3498db', fg='white', font=('Arial', 10, 'bold'),
                               relief=tk.RAISED, bd=2)
        file_button.pack(fill=tk.X, pady=5)
        
        self.file_label = ttk.Label(file_frame, text="No file selected", 
                                   font=('Arial', 9), foreground='gray', wraplength=400)
        self.file_label.pack(fill=tk.X, pady=5)
        
        # Sheet selection
        sheet_frame = ttk.Frame(file_frame)
        sheet_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(sheet_frame, text="Select Sheet:", font=('Arial', 9, 'bold')).pack(anchor=tk.W)
        
        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(sheet_frame, textvariable=self.sheet_var, state="readonly")
        self.sheet_combo.pack(fill=tk.X, pady=(5, 0))
        self.sheet_combo.bind('<<ComboboxSelected>>', self.on_sheet_select)
        
        # Data info
        info_frame = ttk.LabelFrame(self.scrollable_left_frame, text="📊 Data Information", padding=10)
        info_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.info_text = scrolledtext.ScrolledText(info_frame, height=6, font=('Arial', 9),
                                                  wrap=tk.WORD)
        self.info_text.pack(fill=tk.X, pady=5)
        self.info_text.config(state=tk.DISABLED)
        
        # Attribute selection
        attr_frame = ttk.LabelFrame(self.scrollable_left_frame, text="🎯 Attribute Selection", padding=10)
        attr_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Attribute counter
        self.attr_count_label = ttk.Label(attr_frame, text="Selected: 0 attributes", 
                                         font=('Arial', 9, 'bold'), foreground='#2c3e50')
        self.attr_count_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Dropdown for attributes
        attr_select_frame = ttk.Frame(attr_frame)
        attr_select_frame.pack(fill=tk.X, pady=5)
        
        self.attr_var = tk.StringVar()
        self.attr_combo = ttk.Combobox(attr_select_frame, textvariable=self.attr_var, 
                                      state="readonly", height=15)
        self.attr_combo.pack(fill=tk.X, pady=(5, 0))
        
        attr_button_frame = ttk.Frame(attr_select_frame)
        attr_button_frame.pack(fill=tk.X, pady=5)
        
        tk.Button(attr_button_frame, text="Add Attribute", command=self.add_attribute,
                 bg='#2980b9', fg='white', font=('Arial', 9)).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(attr_button_frame, text="Select All", command=self.select_all_attributes,
                 bg='#27ae60', fg='white', font=('Arial', 9)).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(attr_button_frame, text="Clear All", command=self.clear_attributes,
                 bg='#e74c3c', fg='white', font=('Arial', 9)).pack(side=tk.LEFT)
        
        # Selected attributes list
        attr_list_container = ttk.Frame(attr_frame)
        attr_list_container.pack(fill=tk.X, pady=5)
        
        self.attr_listbox = tk.Listbox(attr_list_container, height=6, font=('Arial', 9),
                                      selectmode=tk.SINGLE)
        self.attr_listbox.pack(fill=tk.X, side=tk.LEFT)
        
        attr_list_scrollbar = ttk.Scrollbar(attr_list_container, orient=tk.VERTICAL)
        attr_list_scrollbar.pack(fill=tk.Y, side=tk.RIGHT)
        self.attr_listbox.config(yscrollcommand=attr_list_scrollbar.set)
        attr_list_scrollbar.config(command=self.attr_listbox.yview)
        
        self.attr_listbox.bind('<<ListboxSelect>>', self.on_attribute_deselect)
        
        # Row selection
        row_frame = ttk.LabelFrame(self.scrollable_left_frame, text="🔍 Row Selection", padding=10)
        row_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Row counter
        self.row_count_label = ttk.Label(row_frame, text="Selected: 0 rows", 
                                       font=('Arial', 9, 'bold'), foreground='#2c3e50')
        self.row_count_label.pack(anchor=tk.W, pady=(0, 5))
        
        # Search frame
        search_frame = ttk.Frame(row_frame)
        search_frame.pack(fill=tk.X, pady=5)
        
        self.search_var = tk.StringVar()
        search_entry = tk.Entry(search_frame, textvariable=self.search_var, 
                               font=('Arial', 10), relief=tk.SUNKEN, bd=2)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        search_entry.bind('<Return>', lambda e: self.search_rows())
        
        tk.Button(search_frame, text="Search & Add", command=self.search_rows,
                 bg='#e67e22', fg='white', font=('Arial', 9, 'bold')).pack(side=tk.RIGHT)
        
        # Row action buttons
        row_button_frame = ttk.Frame(row_frame)
        row_button_frame.pack(fill=tk.X, pady=5)
        
        tk.Button(row_button_frame, text="Select All Rows", command=self.select_all_rows,
                 bg='#27ae60', fg='white', font=('Arial', 9)).pack(side=tk.LEFT, padx=(0, 5))
        
        tk.Button(row_button_frame, text="Clear Rows", command=self.clear_rows,
                 bg='#e74c3c', fg='white', font=('Arial', 9)).pack(side=tk.LEFT)
        
        # Selected rows list
        row_list_container = ttk.Frame(row_frame)
        row_list_container.pack(fill=tk.X, pady=5)
        
        self.row_listbox = tk.Listbox(row_list_container, height=6, font=('Arial', 9),
                                     selectmode=tk.SINGLE)
        self.row_listbox.pack(fill=tk.X, side=tk.LEFT)
        
        row_list_scrollbar = ttk.Scrollbar(row_list_container, orient=tk.VERTICAL)
        row_list_scrollbar.pack(fill=tk.Y, side=tk.RIGHT)
        self.row_listbox.config(yscrollcommand=row_list_scrollbar.set)
        row_list_scrollbar.config(command=self.row_listbox.yview)
        
        self.row_listbox.bind('<<ListboxSelect>>', self.on_row_deselect)
        
        # DQ Dimensions
        dq_frame = ttk.LabelFrame(self.scrollable_left_frame, text="📈 Data Quality Dimensions", padding=10)
        dq_frame.pack(fill=tk.X, pady=(0, 15))
        
        dimensions_grid = ttk.Frame(dq_frame)
        dimensions_grid.pack(fill=tk.X, pady=5)
        
        self.dq_vars = {}
        dq_dimensions = [
            ("Accuracy", "Persentase akurasi data terhadap realitas di lapangan", "#e74c3c"),
            ("Completeness", "Persentase jumlah cell terisi terhadap jumlah cell yang harusnya terisi", "#3498db"), 
            ("Consistency", "Persentase konsistensi data terhadap aplikasi lain", "#9b59b6"),
            ("Timeliness", "Persentase ketepatan waktu menginput data", "#f39c12"),
            ("Uniqueness", "Persentase jumlah data yang terisi unik", "#2ecc71"),
            ("Validity", "Persentase jumlah data yang valid", "#1abc9c")
        ]
        
        for i, (dimension, description, color) in enumerate(dq_dimensions):
            frame = ttk.Frame(dimensions_grid)
            frame.pack(fill=tk.X, pady=2)
            
            var = tk.BooleanVar()
            chk = tk.Checkbutton(frame, text=dimension, variable=var,
                                font=('Arial', 10, 'bold'), anchor=tk.W,
                                fg=color, selectcolor='#f0f0f0')
            chk.pack(side=tk.LEFT, anchor=tk.W)
            
            # Tooltip with description
            self.create_tooltip(chk, description)
            self.dq_vars[dimension] = var
        
        # Action buttons
        action_frame = ttk.Frame(self.scrollable_left_frame)
        action_frame.pack(fill=tk.X, pady=(0, 10))
        
        button_style = {'font': ('Arial', 11, 'bold'), 'relief': tk.RAISED, 'bd': 3, 'height': 2}
        
        tk.Button(action_frame, text="🧮 Calculate DQ Score", command=self.calculate_dq_score,
                 bg='#e67e22', fg='white', **button_style).pack(fill=tk.X, pady=5)
        
        tk.Button(action_frame, text="💾 Export to PDF", command=self.export_to_pdf,
                 bg='#34495e', fg='white', **button_style).pack(fill=tk.X, pady=5)
        
        # Results display with scrollbar
        results_container = ttk.Frame(right_frame)
        results_container.pack(fill=tk.BOTH, expand=True)
        
        self.results_text = scrolledtext.ScrolledText(results_container, font=('Consolas', 10),
                                                     wrap=tk.WORD, padx=10, pady=10)
        self.results_text.pack(fill=tk.BOTH, expand=True)
        
        # Status bar
        self.status_var = tk.StringVar(value="Ready to analyze data quality")
        status_bar = ttk.Label(main_container, textvariable=self.status_var, 
                              relief=tk.SUNKEN, font=('Arial', 8))
        status_bar.pack(fill=tk.X, pady=(5, 0))
        
    def create_tooltip(self, widget, text):
        def on_enter(event):
            tooltip = tk.Toplevel()
            tooltip.wm_overrideredirect(True)
            tooltip.wm_geometry(f"+{event.x_root+10}+{event.y_root+10}")
            label = ttk.Label(tooltip, text=text, background="#ffffe0", 
                             relief='solid', borderwidth=1, padding=5,
                             font=('Arial', 8), wraplength=300)
            label.pack()
            widget.tooltip = tooltip
            
        def on_leave(event):
            if hasattr(widget, 'tooltip'):
                widget.tooltip.destroy()
                
        widget.bind("<Enter>", on_enter)
        widget.bind("<Leave>", on_leave)
        
    def load_excel_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if file_path:
            try:
                # Get all sheet names
                xl_file = pd.ExcelFile(file_path)
                self.sheet_names = xl_file.sheet_names
                self.file_path = file_path
                
                if not self.sheet_names:
                    messagebox.showerror("Error", "No sheets found in the Excel file.")
                    return
                
                filename = os.path.basename(file_path)
                self.file_label.config(text=f"{filename} ({len(self.sheet_names)} sheets)")
                
                # Update sheet combobox
                self.sheet_combo['values'] = self.sheet_names
                self.sheet_combo.set(self.sheet_names[0])
                
                # Load first sheet by default
                self.load_sheet_data(self.sheet_names[0])
                
                self.status_var.set(f"Loaded: {filename} | {len(self.sheet_names)} sheets available")
                
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load file: {str(e)}")
                self.status_var.set("Error loading file")
    
    def on_sheet_select(self, event):
        selected_sheet = self.sheet_var.get()
        if selected_sheet:
            self.load_sheet_data(selected_sheet)
    
    def load_sheet_data(self, sheet_name):
        try:
            self.df = pd.read_excel(self.file_path, sheet_name=sheet_name)
            self.update_data_info(sheet_name)
            self.update_attribute_dropdown()
            self.clear_selections()
            
            self.show_message(
                f"✅ Sheet '{sheet_name}' loaded successfully!\n\n"
                f"📊 Data Overview:\n"
                f"- Columns: {len(self.df.columns)}\n"
                f"- Rows: {len(self.df)}\n"
                f"- Total Cells: {self.df.size}\n"
                f"- Memory: {self.df.memory_usage(deep=True).sum() / 1024:.2f} KB"
            )
            
            self.status_var.set(f"Sheet: {sheet_name} | {len(self.df.columns)} cols, {len(self.df)} rows")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load sheet '{sheet_name}': {str(e)}")
    
    def update_data_info(self, sheet_name):
        if self.df is not None:
            info = f"📁 File: {os.path.basename(self.file_path)}\n"
            info += f"📋 Sheet: {sheet_name}\n"
            info += f"📊 Attributes: {len(self.df.columns)}\n"
            info += f"📈 Rows: {len(self.df)}\n"
            info += f"🧮 Total Cells: {self.df.size}\n"
            info += f"💾 Memory: {self.df.memory_usage(deep=True).sum() / 1024:.2f} KB\n\n"
            
            # Data types info
            info += "📋 Data Types:\n"
            type_counts = self.df.dtypes.value_counts()
            for dtype, count in type_counts.items():
                type_name = str(dtype).replace('dtype(', '').replace(')', '')
                info += f"  - {type_name}: {count} columns\n"
            
            # Sample data
            info += f"\n🔍 Sample Data (first 3 rows):\n"
            sample_data = self.df.head(3).to_string(max_cols=3, index=True)
            info += sample_data
            
            self.info_text.config(state=tk.NORMAL)
            self.info_text.delete(1.0, tk.END)
            self.info_text.insert(1.0, info)
            self.info_text.config(state=tk.DISABLED)
    
    def update_attribute_dropdown(self):
        if self.df is not None:
            attributes = list(self.df.columns)
            self.attr_combo['values'] = attributes
            if attributes:
                self.attr_combo.set(attributes[0])
    
    def add_attribute(self):
        selected = self.attr_var.get()
        if selected and selected not in self.selected_attributes:
            self.selected_attributes.append(selected)
            self.update_attribute_listbox()
    
    def select_all_attributes(self):
        if self.df is not None:
            self.selected_attributes = list(self.df.columns)
            self.update_attribute_listbox()
    
    def clear_attributes(self):
        self.selected_attributes = []
        self.update_attribute_listbox()
    
    def on_attribute_deselect(self, event):
        if self.attr_listbox.curselection():
            index = self.attr_listbox.curselection()[0]
            item = self.attr_listbox.get(index)
            if item in self.selected_attributes:
                self.selected_attributes.remove(item)
                self.update_attribute_listbox()
    
    def update_attribute_listbox(self):
        self.attr_listbox.delete(0, tk.END)
        for attr in self.selected_attributes:
            self.attr_listbox.insert(tk.END, attr)
        
        # Update counter
        total_attrs = len(self.df.columns) if self.df is not None else 0
        self.attr_count_label.config(
            text=f"Selected: {len(self.selected_attributes)} of {total_attrs} attributes"
        )
    
    def search_rows(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Please load an Excel file first.")
            return
        
        search_term = self.search_var.get().strip()
        if not search_term:
            messagebox.showinfo("Info", "Please enter a search term.")
            return
        
        try:
            # Search in all columns for the term
            mask = self.df.astype(str).apply(
                lambda x: x.str.lower().str.contains(search_term.lower(), na=False)
            ).any(axis=1)
            matching_rows = self.df[mask].index.tolist()
            
            if not matching_rows:
                messagebox.showinfo("Search Results", "No matching rows found.")
                return
            
            # Add matching rows to selection (avoid duplicates)
            added_count = 0
            for row_idx in matching_rows:
                if row_idx not in self.selected_rows:
                    self.selected_rows.append(row_idx)
                    added_count += 1
            
            self.update_row_listbox()
            self.search_var.set("")
            
            messagebox.showinfo(
                "Search Results", 
                f"Found {len(matching_rows)} matching rows.\n"
                f"Added {added_count} new rows to selection."
            )
            
            self.status_var.set(f"Search: Found {len(matching_rows)} rows, added {added_count}")
            
        except Exception as e:
            messagebox.showerror("Search Error", f"Error during search: {str(e)}")
    
    def select_all_rows(self):
        if self.df is not None:
            self.selected_rows = list(self.df.index)
            self.update_row_listbox()
            self.status_var.set(f"Selected all {len(self.df.index)} rows")
    
    def clear_rows(self):
        self.selected_rows = []
        self.update_row_listbox()
    
    def on_row_deselect(self, event):
        if self.row_listbox.curselection():
            index = self.row_listbox.curselection()[0]
            display_text = self.row_listbox.get(index)
            try:
                row_idx = int(display_text.split(':')[0].strip())
                if row_idx in self.selected_rows:
                    self.selected_rows.remove(row_idx)
                    self.update_row_listbox()
            except ValueError:
                pass
    
    def update_row_listbox(self):
        self.row_listbox.delete(0, tk.END)
        for row_idx in self.selected_rows:
            if row_idx < len(self.df):
                # Create preview from first few columns
                preview_parts = []
                cols_to_show = min(3, len(self.df.columns))
                for i, col in enumerate(self.df.columns[:cols_to_show]):
                    value = str(self.df.iloc[row_idx][col])
                    if len(value) > 20:
                        value = value[:20] + "..."
                    preview_parts.append(f"{col[:10]}:{value}")
                preview = " | ".join(preview_parts)
                self.row_listbox.insert(tk.END, f"{row_idx}: {preview}")
        
        # Update counter
        total_rows = len(self.df) if self.df is not None else 0
        selected_count = len(self.selected_rows)
        display_count = "All" if selected_count == total_rows else selected_count
        self.row_count_label.config(
            text=f"Selected: {display_count} of {total_rows} rows"
        )
    
    def clear_selections(self):
        self.selected_attributes = []
        self.selected_rows = []
        self.update_attribute_listbox()
        self.update_row_listbox()
        self.status_var.set("All selections cleared")
    
    def get_filtered_data(self):
        if self.df is None:
            return None
        
        # Filter by attributes
        if self.selected_attributes:
            df_filtered = self.df[self.selected_attributes]
        else:
            df_filtered = self.df.copy()
        
        # Filter by rows
        if self.selected_rows:
            df_filtered = df_filtered.loc[self.selected_rows]
        
        return df_filtered
    
    def calculate_completeness(self, df):
        total_cells = df.size
        filled_cells = df.count().sum()
        completeness_score = (filled_cells / total_cells) * 100 if total_cells > 0 else 0
        return completeness_score
    
    def calculate_uniqueness(self, df):
        if df.empty or len(df.columns) == 0:
            return 0
        
        total_unique_score = 0
        valid_columns = 0
        
        for column in df.columns:
            total_values = len(df[column])
            if total_values > 0:
                unique_values = df[column].nunique()
                uniqueness_score = (unique_values / total_values) * 100
                total_unique_score += uniqueness_score
                valid_columns += 1
        
        return total_unique_score / valid_columns if valid_columns > 0 else 0
    
    def calculate_validity(self, df):
        if df.empty or len(df.columns) == 0:
            return 0
        
        total_validity_score = 0
        valid_columns = 0
        
        for column in df.columns:
            col_data = df[column]
            
            if pd.api.types.is_numeric_dtype(col_data):
                # For numeric columns: check for finite numbers
                valid_count = col_data.notna() & np.isfinite(col_data)
            elif pd.api.types.is_string_dtype(col_data):
                # For string columns: check not null and not empty/whitespace
                valid_count = col_data.notna() & (col_data.str.strip() != "")
            else:
                # For other types: just check not null
                valid_count = col_data.notna()
            
            validity_score = (valid_count.sum() / len(col_data)) * 100
            total_validity_score += validity_score
            valid_columns += 1
        
        return total_validity_score / valid_columns if valid_columns > 0 else 0
    
    def calculate_dq_score(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Please load an Excel file first.")
            return
        
        # Get selected dimensions
        selected_dimensions = [dim for dim, var in self.dq_vars.items() if var.get()]
        
        if not selected_dimensions:
            messagebox.showwarning("Warning", "Please select at least one DQ dimension.")
            return
        
        df_filtered = self.get_filtered_data()
        if df_filtered is None or df_filtered.empty:
            messagebox.showwarning("Warning", "No data to analyze based on current selections.")
            return
        
        # Store analysis parameters
        analysis_time = datetime.now()
        current_sheet = self.sheet_var.get()
        
        # Generate report
        results = "=" * 70 + "\n"
        results += "              DATA QUALITY ASSESSMENT REPORT\n"
        results += "=" * 70 + "\n\n"
        
        results += f"Analysis Date: {analysis_time.strftime('%Y-%m-%d %H:%M:%S')}\n"
        results += f"File: {os.path.basename(self.file_path)}\n"
        results += f"Sheet: {current_sheet}\n"
        results += f"Selected Attributes: {len(self.selected_attributes)} of {len(self.df.columns)} attributes\n"
        results += f"Selected Rows: {len(self.selected_rows) if self.selected_rows else 'All'} of {len(self.df)} rows\n"
        results += f"Data Size: {len(df_filtered)} rows × {len(df_filtered.columns)} columns\n"
        results += f"Selected Dimensions: {', '.join(selected_dimensions)}\n\n"
        
        results += "-" * 70 + "\n"
        results += "DIMENSION SCORES:\n"
        results += "-" * 70 + "\n\n"
        
        scores = {}
        detailed_scores = {}
        
        # Calculate scores for selected dimensions
        for dimension in selected_dimensions:
            if dimension == "Completeness":
                score = self.calculate_completeness(df_filtered)
                scores[dimension] = score
                detailed_scores[dimension] = score
                results += f"✓ Completeness: {score:.2f}%\n"
                results += f"  Description: Percentage of filled cells vs total cells\n"
                results += f"  Formula: (Filled Cells / Total Cells) × 100\n"
                results += f"  Status: Implemented\n\n"
                
            elif dimension == "Uniqueness":
                score = self.calculate_uniqueness(df_filtered)
                scores[dimension] = score
                detailed_scores[dimension] = score
                results += f"✓ Uniqueness: {score:.2f}%\n"
                results += f"  Description: Percentage of unique values per attribute\n"
                results += f"  Formula: Average of (Unique Values / Total Values) for each attribute\n"
                results += f"  Status: Implemented\n\n"
                
            elif dimension == "Validity":
                score = self.calculate_validity(df_filtered)
                scores[dimension] = score
                detailed_scores[dimension] = score
                results += f"✓ Validity: {score:.2f}%\n"
                results += f"  Description: Percentage of valid values per data type rules\n"
                results += f"  Formula: Average of valid values across all attributes\n"
                results += f"  Status: Implemented\n\n"
                
            else:
                # Placeholder for other dimensions (as specified)
                score = 0.0
                scores[dimension] = score
                detailed_scores[dimension] = score
                results += f"⏳ {dimension}: {score:.2f}%\n"
                results += f"  Status: Not implemented (as per requirements)\n"
                results += f"  Note: This dimension requires additional configuration\n\n"
        
        # Calculate overall DQ Score
        if scores:
            implemented_scores = {k: v for k, v in scores.items() if v > 0}
            if implemented_scores:
                overall_score = sum(implemented_scores.values()) / len(implemented_scores)
            else:
                overall_score = 0
                
            results += "=" * 70 + "\n"
            results += f"OVERALL DQ SCORE: {overall_score:.2f}%\n"
            results += "=" * 70 + "\n\n"
            
            # Add interpretation
            results += "QUALITY ASSESSMENT:\n"
            results += "-" * 40 + "\n"
            if overall_score >= 95:
                results += "🎉 EXCELLENT - Data quality meets highest standards\n"
            elif overall_score >= 85:
                results += "✅ VERY GOOD - Minor improvements possible\n"
            elif overall_score >= 75:
                results += "⚠️  GOOD - Some areas need attention\n"
            elif overall_score >= 60:
                results += "🔶 FAIR - Significant improvements needed\n"
            else:
                results += "🚨 POOR - Immediate action required\n"
            
            # Store analysis in history
            self.analysis_history.append({
                'timestamp': analysis_time,
                'score': overall_score,
                'dimensions': selected_dimensions,
                'details': detailed_scores
            })
        
        results += f"\nGenerated by DQ Assessor Tools v1.1 - {analysis_time.strftime('%Y-%m-%d %H:%M:%S')}"
        
        self.results_text.delete(1.0, tk.END)
        self.results_text.insert(1.0, results)
        
        self.status_var.set(f"Analysis complete - Overall DQ Score: {overall_score:.2f}%")
    
    def export_to_pdf(self):
        if self.df is None:
            messagebox.showwarning("Warning", "No data loaded to export.")
            return
        
        results_text = self.results_text.get(1.0, tk.END).strip()
        if not results_text or "DATA QUALITY ASSESSMENT REPORT" not in results_text:
            messagebox.showwarning("Warning", "No analysis results to export. Please run analysis first.")
            return
        
        file_path = filedialog.asksaveasfilename(
            title="Save PDF Report",
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
        )
        
        if file_path:
            try:
                pdf = FPDF()
                pdf.add_page()
                
                # Title
                pdf.set_font("Arial", 'B', 16)
                pdf.cell(0, 10, "DQ Assessor Tools - Data Quality Report", 0, 1, 'C')
                pdf.set_font("Arial", 'I', 10)
                pdf.cell(0, 10, "Version 1.1 - 2025 | Designed & Developed by DIVMES - BIMA KOR", 0, 1, 'C')
                pdf.ln(10)
                
                # Analysis results
                pdf.set_font("Courier", '', 9)
                lines = results_text.split('\n')
                for line in lines:
                    if "OVERALL DQ SCORE" in line:
                        pdf.set_font('Courier', 'B', 12)
                        pdf.cell(0, 8, line, 0, 1)
                        pdf.set_font('Courier', '', 9)
                    elif any(x in line for x in ['=======', '-------']):
                        pdf.set_font('Courier', 'B', 9)
                        pdf.cell(0, 8, line, 0, 1)
                        pdf.set_font('Courier', '', 9)
                    elif any(x in line for x in ['✓', '⏳', '🎉', '✅', '⚠️', '🔶', '🚨']):
                        pdf.set_font('Courier', 'B', 9)
                        pdf.cell(0, 6, line, 0, 1)
                        pdf.set_font('Courier', '', 9)
                    else:
                        pdf.cell(0, 6, line, 0, 1)
                
                pdf.output(file_path)
                messagebox.showinfo("Success", f"PDF report successfully saved to:\n{file_path}")
                self.status_var.set(f"PDF exported: {os.path.basename(file_path)}")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save PDF: {str(e)}")
    
    def show_message(self, message):
        self.results_text.delete(1.0, tk.END)
        self.results_text.insert(1.0, message)

def main():
    root = tk.Tk()
    app = DQAssessorApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()