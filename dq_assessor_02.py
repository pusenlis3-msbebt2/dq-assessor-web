import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
import pandas as pd
import numpy as np
from datetime import datetime
import os
from fpdf import FPDF
import math

class DQAssessorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DQ Assessor Tools")
        self.root.geometry("1200x800")
        
        # Data variables
        self.df = None
        self.file_path = None
        self.selected_attributes = []
        self.selected_rows = []
        
        self.setup_ui()
        
    def setup_ui(self):
        # Header
        header_frame = tk.Frame(self.root, bg='#2c3e50', height=80)
        header_frame.pack(fill=tk.X, padx=10, pady=5)
        header_frame.pack_propagate(False)
        
        title_label = tk.Label(header_frame, text="DQ Assessor Tools", 
                              font=('Arial', 20, 'bold'), fg='white', bg='#2c3e50')
        title_label.pack(pady=5)
        
        version_label = tk.Label(header_frame, text="Version 1.1 - 2025", 
                                font=('Arial', 10), fg='white', bg='#2c3e50')
        version_label.pack()
        
        developer_label = tk.Label(header_frame, text="Designed & Developed by DIVMES - BIMA KOR", 
                                  font=('Arial', 8), fg='white', bg='#2c3e50')
        developer_label.pack()
        
        # Main content frame
        main_frame = tk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Left panel - Controls
        left_frame = tk.Frame(main_frame, width=400)
        left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        left_frame.pack_propagate(False)
        
        # Right panel - Results
        right_frame = tk.Frame(main_frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # File selection
        file_frame = tk.LabelFrame(left_frame, text="File Selection", font=('Arial', 10, 'bold'))
        file_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Button(file_frame, text="Browse Excel File", command=self.load_excel_file,
                 bg='#3498db', fg='white', font=('Arial', 9)).pack(fill=tk.X, padx=5, pady=5)
        
        self.file_label = tk.Label(file_frame, text="No file selected", wraplength=380,
                                  font=('Arial', 8), fg='gray')
        self.file_label.pack(fill=tk.X, padx=5, pady=(0, 5))
        
        # Data info
        info_frame = tk.LabelFrame(left_frame, text="Data Information", font=('Arial', 10, 'bold'))
        info_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.info_text = scrolledtext.ScrolledText(info_frame, height=4, font=('Arial', 8))
        self.info_text.pack(fill=tk.X, padx=5, pady=5)
        self.info_text.config(state=tk.DISABLED)
        
        # Attribute selection
        attr_frame = tk.LabelFrame(left_frame, text="Attribute Selection", font=('Arial', 10, 'bold'))
        attr_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Dropdown for attributes
        self.attr_var = tk.StringVar()
        self.attr_combo = ttk.Combobox(attr_frame, textvariable=self.attr_var, state="readonly")
        self.attr_combo.pack(fill=tk.X, padx=5, pady=5)
        self.attr_combo.bind('<<ComboboxSelected>>', self.on_attribute_select)
        
        # Selected attributes list
        attr_list_frame = tk.Frame(attr_frame)
        attr_list_frame.pack(fill=tk.X, padx=5, pady=5)
        
        tk.Label(attr_list_frame, text="Selected Attributes:", font=('Arial', 9, 'bold')).pack(anchor=tk.W)
        
        self.attr_listbox = tk.Listbox(attr_list_frame, height=4, font=('Arial', 8))
        self.attr_listbox.pack(fill=tk.X, pady=(5, 0))
        self.attr_listbox.bind('<<ListboxSelect>>', self.on_attribute_deselect)
        
        # Row selection
        row_frame = tk.LabelFrame(left_frame, text="Row Selection", font=('Arial', 10, 'bold'))
        row_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Search and row selection
        search_frame = tk.Frame(row_frame)
        search_frame.pack(fill=tk.X, padx=5, pady=5)
        
        self.search_var = tk.StringVar()
        search_entry = tk.Entry(search_frame, textvariable=self.search_var, font=('Arial', 9))
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        tk.Button(search_frame, text="Search", command=self.search_rows,
                 bg='#27ae60', fg='white', font=('Arial', 9)).pack(side=tk.RIGHT, padx=(5, 0))
        
        # Selected rows list
        row_list_frame = tk.Frame(row_frame)
        row_list_frame.pack(fill=tk.X, padx=5, pady=5)
        
        tk.Label(row_list_frame, text="Selected Rows:", font=('Arial', 9, 'bold')).pack(anchor=tk.W)
        
        self.row_listbox = tk.Listbox(row_list_frame, height=4, font=('Arial', 8))
        self.row_listbox.pack(fill=tk.X, pady=(5, 0))
        self.row_listbox.bind('<<ListboxSelect>>', self.on_row_deselect)
        
        # DQ Dimensions
        dq_frame = tk.LabelFrame(left_frame, text="Data Quality Dimensions", font=('Arial', 10, 'bold'))
        dq_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.dq_vars = {}
        dq_dimensions = [
            ("Accuracy", "#e74c3c"),
            ("Completeness", "#3498db"), 
            ("Consistency", "#9b59b6"),
            ("Timeliness", "#f39c12"),
            ("Uniqueness", "#2ecc71"),
            ("Validity", "#1abc9c")
        ]
        
        for dimension, color in dq_dimensions:
            var = tk.BooleanVar()
            chk = tk.Checkbutton(dq_frame, text=dimension, variable=var,
                                font=('Arial', 9), anchor=tk.W)
            chk.pack(fill=tk.X, padx=5, pady=2)
            self.dq_vars[dimension] = var
        
        # Action buttons
        action_frame = tk.Frame(left_frame)
        action_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Button(action_frame, text="Calculate DQ Score", command=self.calculate_dq_score,
                 bg='#e67e22', fg='white', font=('Arial', 10, 'bold')).pack(fill=tk.X, pady=2)
        
        tk.Button(action_frame, text="Export to PDF", command=self.export_to_pdf,
                 bg='#34495e', fg='white', font=('Arial', 10)).pack(fill=tk.X, pady=2)
        
        # Results display
        results_frame = tk.LabelFrame(right_frame, text="Analysis Results", font=('Arial', 10, 'bold'))
        results_frame.pack(fill=tk.BOTH, expand=True)
        
        self.results_text = scrolledtext.ScrolledText(results_frame, font=('Arial', 9))
        self.results_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
    def load_excel_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if file_path:
            try:
                self.df = pd.read_excel(file_path)
                self.file_path = file_path
                self.file_label.config(text=os.path.basename(file_path))
                self.update_data_info()
                self.update_attribute_dropdown()
                self.clear_selections()
                self.show_message("File loaded successfully!")
            except Exception as e:
                messagebox.showerror("Error", f"Failed to load file: {str(e)}")
    
    def update_data_info(self):
        if self.df is not None:
            info = f"File: {os.path.basename(self.file_path)}\n"
            info += f"Number of Attributes: {len(self.df.columns)}\n"
            info += f"Number of Rows: {len(self.df)}\n"
            info += f"Total Cells: {self.df.size}\n"
            info += f"Memory Usage: {self.df.memory_usage(deep=True).sum() / 1024:.2f} KB"
            
            self.info_text.config(state=tk.NORMAL)
            self.info_text.delete(1.0, tk.END)
            self.info_text.insert(1.0, info)
            self.info_text.config(state=tk.DISABLED)
    
    def update_attribute_dropdown(self):
        if self.df is not None:
            attributes = ["All Attributes"] + list(self.df.columns)
            self.attr_combo['values'] = attributes
    
    def on_attribute_select(self, event):
        selected = self.attr_var.get()
        if selected == "All Attributes":
            self.selected_attributes = list(self.df.columns)
        elif selected not in self.selected_attributes:
            self.selected_attributes.append(selected)
        
        self.update_attribute_listbox()
        self.attr_var.set("")  # Clear selection
    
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
    
    def search_rows(self):
        if self.df is None:
            messagebox.showwarning("Warning", "Please load an Excel file first.")
            return
        
        search_term = self.search_var.get().lower()
        if not search_term:
            messagebox.showinfo("Info", "Please enter a search term.")
            return
        
        # Search in all columns for the term
        mask = self.df.astype(str).apply(lambda x: x.str.lower().str.contains(search_term)).any(axis=1)
        matching_rows = self.df[mask].index.tolist()
        
        if not matching_rows:
            messagebox.showinfo("Search Results", "No matching rows found.")
            return
        
        # Add matching rows to selection
        for row_idx in matching_rows:
            if row_idx not in self.selected_rows:
                self.selected_rows.append(row_idx)
        
        self.update_row_listbox()
        self.search_var.set("")
        messagebox.showinfo("Search Results", f"Found {len(matching_rows)} matching rows.")
    
    def on_row_deselect(self, event):
        if self.row_listbox.curselection():
            index = self.row_listbox.curselection()[0]
            item = self.row_listbox.get(index)
            # Extract row index from the displayed string
            try:
                row_idx = int(item.split(":")[0].strip())
                if row_idx in self.selected_rows:
                    self.selected_rows.remove(row_idx)
                    self.update_row_listbox()
            except ValueError:
                pass
    
    def update_row_listbox(self):
        self.row_listbox.delete(0, tk.END)
        for row_idx in self.selected_rows:
            # Display first few columns as preview
            preview = " | ".join(str(self.df.iloc[row_idx][col])[:20] for col in self.df.columns[:2])
            self.row_listbox.insert(tk.END, f"{row_idx}: {preview}...")
    
    def clear_selections(self):
        self.selected_attributes = []
        self.selected_rows = []
        self.update_attribute_listbox()
        self.update_row_listbox()
    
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
        if not self.selected_attributes:
            return 0
        
        total_unique_score = 0
        for column in df.columns:
            total_values = len(df[column])
            unique_values = df[column].nunique()
            uniqueness_score = (unique_values / total_values) * 100 if total_values > 0 else 0
            total_unique_score += uniqueness_score
        
        return total_unique_score / len(df.columns) if df.columns.any() else 0
    
    def calculate_validity(self, df):
        # Basic validity check: numeric columns should contain numbers, no extreme outliers
        if not self.selected_attributes:
            return 0
        
        total_validity_score = 0
        numeric_columns = df.select_dtypes(include=[np.number]).columns
        
        for column in df.columns:
            if column in numeric_columns:
                # For numeric columns, check for finite values
                valid_count = df[column].notna() & np.isfinite(df[column])
            else:
                # For non-numeric, just check not null and not empty string
                valid_count = df[column].notna() & (df[column].astype(str).str.strip() != "")
            
            validity_score = (valid_count.sum() / len(df)) * 100
            total_validity_score += validity_score
        
        return total_validity_score / len(df.columns) if df.columns.any() else 0
    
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
        
        results = "DATA QUALITY ASSESSMENT REPORT\n"
        results += "=" * 50 + "\n\n"
        
        results += f"Analysis Date: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        results += f"File: {os.path.basename(self.file_path)}\n"
        results += f"Selected Attributes: {len(self.selected_attributes)} attributes\n"
        results += f"Selected Rows: {len(self.selected_rows) if self.selected_rows else 'All'} rows\n"
        results += f"Data Size: {len(df_filtered)} rows × {len(df_filtered.columns)} columns\n\n"
        
        scores = {}
        
        # Calculate scores for selected dimensions
        for dimension in selected_dimensions:
            if dimension == "Completeness":
                score = self.calculate_completeness(df_filtered)
                scores[dimension] = score
                results += f"Completeness: {score:.2f}%\n"
                results += f"  - Measures percentage of filled cells\n"
                
            elif dimension == "Uniqueness":
                score = self.calculate_uniqueness(df_filtered)
                scores[dimension] = score
                results += f"Uniqueness: {score:.2f}%\n"
                results += f"  - Measures percentage of unique values\n"
                
            elif dimension == "Validity":
                score = self.calculate_validity(df_filtered)
                scores[dimension] = score
                results += f"Validity: {score:.2f}%\n"
                results += f"  - Measures percentage of valid values\n"
                
            else:
                # Placeholder for other dimensions
                score = np.random.uniform(80, 95)  # Random score for demonstration
                scores[dimension] = score
                results += f"{dimension}: {score:.2f}%\n"
                results += f"  - [Implementation pending - using demo value]\n"
        
        # Calculate overall DQ Score
        if scores:
            overall_score = sum(scores.values()) / len(scores)
            results += "\n" + "=" * 50 + "\n"
            results += f"OVERALL DQ SCORE: {overall_score:.2f}%\n"
            results += "=" * 50 + "\n"
            
            # Add interpretation
            results += "\nINTERPRETATION:\n"
            if overall_score >= 90:
                results += "Excellent data quality\n"
            elif overall_score >= 80:
                results += "Good data quality\n"
            elif overall_score >= 70:
                results += "Fair data quality - needs improvement\n"
            else:
                results += "Poor data quality - requires immediate attention\n"
        
        self.results_text.delete(1.0, tk.END)
        self.results_text.insert(1.0, results)
    
    def export_to_pdf(self):
        if self.df is None:
            messagebox.showwarning("Warning", "No analysis results to export.")
            return
        
        results_text = self.results_text.get(1.0, tk.END).strip()
        if not results_text:
            messagebox.showwarning("Warning", "No analysis results to export.")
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
                pdf.set_font("Arial", '', 10)
                lines = results_text.split('\n')
                for line in lines:
                    if "OVERALL DQ SCORE" in line or "DATA QUALITY ASSESSMENT REPORT" in line:
                        pdf.set_font('', 'B', 12)
                        pdf.cell(0, 8, line, 0, 1)
                        pdf.set_font('', '', 10)
                    elif line.startswith('='):
                        pdf.set_font('', 'B', 10)
                        pdf.cell(0, 8, line, 0, 1)
                        pdf.set_font('', '', 10)
                    else:
                        pdf.cell(0, 6, line, 0, 1)
                
                pdf.output(file_path)
                messagebox.showinfo("Success", f"PDF report saved to:\n{file_path}")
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