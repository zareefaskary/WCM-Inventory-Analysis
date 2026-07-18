import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os
from datetime import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading

class WCMAnalysisGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("WCM Device Inventory Analysis")
        self.root.geometry("620x500")
        self.root.resizable(False, False)
        
        # Variables
        self.input_file = tk.StringVar()
        self.sheet_name = tk.StringVar(value="Units")
        self.countries = tk.StringVar()
        self.output_folder = tk.StringVar()
        
        self.create_widgets()
        
    def create_widgets(self):
        # Main frame with padding
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Title
        title_label = ttk.Label(main_frame, text="WCM Device Inventory Analysis", 
                               font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # Input file selection
        ttk.Label(main_frame, text="Input Excel File:", font=('Arial', 10)).grid(
            row=1, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.input_file, width=50).grid(
            row=1, column=1, pady=5, padx=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_input_file).grid(
            row=1, column=2, pady=5)
        
        # Sheet name
        ttk.Label(main_frame, text="Sheet Name:", font=('Arial', 10)).grid(
            row=2, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.sheet_name, width=50).grid(
            row=2, column=1, pady=5, padx=5)
        
        # Countries input
        ttk.Label(main_frame, text="Countries:", font=('Arial', 10)).grid(
            row=3, column=0, sticky=tk.W, pady=5)
        countries_entry = ttk.Entry(main_frame, textvariable=self.countries, width=50)
        countries_entry.grid(row=3, column=1, pady=5, padx=5)
        ttk.Label(main_frame, text="(e.g., CN, DE, AU)", font=('Arial', 8), 
                 foreground='gray').grid(row=4, column=1, sticky=tk.W, padx=5)
        
        # Output folder selection
        ttk.Label(main_frame, text="Output Folder:", font=('Arial', 10)).grid(
            row=5, column=0, sticky=tk.W, pady=5)
        ttk.Entry(main_frame, textvariable=self.output_folder, width=50).grid(
            row=5, column=1, pady=5, padx=5)
        ttk.Button(main_frame, text="Browse", command=self.browse_output_folder).grid(
            row=5, column=2, pady=5)
        
        # Progress text area
        ttk.Label(main_frame, text="Progress Log:", font=('Arial', 10)).grid(
            row=6, column=0, sticky=tk.W, pady=(20, 5))
        
        credit_label = tk.Label(self.root, text="Created by Zareef Askary", fg="#555555", font=("Arial", 9, "italic"))
        credit_label.place(relx=1.0, rely=1.0, anchor="se", x=-10, y=0)
        
        self.progress_text = tk.Text(main_frame, height=10, width=70, 
                                     state='disabled', wrap='word')
        self.progress_text.grid(row=7, column=0, columnspan=3, pady=5)
        
        # Scrollbar for progress text
        scrollbar = ttk.Scrollbar(main_frame, orient='vertical', 
                                 command=self.progress_text.yview)
        scrollbar.grid(row=7, column=3, sticky=(tk.N, tk.S))
        self.progress_text['yscrollcommand'] = scrollbar.set
        
        # Run button
        self.run_button = ttk.Button(main_frame, text="Run Analysis", 
                                     command=self.run_analysis, 
                                     style='Accent.TButton')
        self.run_button.grid(row=8, column=0, columnspan=3, pady=(20, 0))
        
        # Style for button
        style = ttk.Style()
        style.configure('Accent.TButton', font=('Arial', 11, 'bold'))
        
    def browse_input_file(self):
        filename = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.input_file.set(filename)
            
    def browse_output_folder(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_folder.set(folder)
            
    def log_message(self, message):
        self.progress_text.config(state='normal')
        self.progress_text.insert(tk.END, message + "\n")
        self.progress_text.see(tk.END)
        self.progress_text.config(state='disabled')
        self.root.update()
        
    def validate_inputs(self):
        if not self.input_file.get():
            messagebox.showerror("Error", "Please select an input Excel file.")
            return False
        if not os.path.exists(self.input_file.get()):
            messagebox.showerror("Error", "Input file does not exist.")
            return False
        if not self.sheet_name.get():
            messagebox.showerror("Error", "Please enter a sheet name.")
            return False
        if not self.countries.get():
            messagebox.showerror("Error", "Please enter at least one country code.")
            return False
        if not self.output_folder.get():
            messagebox.showerror("Error", "Please select an output folder.")
            return False
        return True
        
    def run_analysis(self):
        if not self.validate_inputs():
            return
            
        # Clear progress log
        self.progress_text.config(state='normal')
        self.progress_text.delete(1.0, tk.END)
        self.progress_text.config(state='disabled')
        
        # Disable button during processing
        self.run_button.config(state='disabled')
        
        # Run in separate thread to prevent GUI freezing
        thread = threading.Thread(target=self.process_analysis)
        thread.daemon = True
        thread.start()
        
    def process_analysis(self):
        try:
            input_file_path = self.input_file.get()
            sheet_name = self.sheet_name.get()
            countries_raw = self.countries.get()
            output_folder = self.output_folder.get()
            
            countries = [c.strip().upper() for c in countries_raw.split(",")]
            
            os.makedirs(output_folder, exist_ok=True)
            
            self.log_message("Starting analysis...")
            self.log_message(f"Input file: {input_file_path}")
            self.log_message(f"Sheet: {sheet_name}")
            self.log_message(f"Countries: {', '.join(countries)}")
            
            # Read Excel INCLUDING HIDDEN ROWS
            self.log_message("\nReading Excel file...")
            wb = load_workbook(input_file_path, data_only=True)
            ws = wb[sheet_name]
            
            raw_headers = [cell.value for cell in ws[5]]
            
            data = []
            for row in ws.iter_rows(min_row=6, values_only=True):
                data.append(row)
            
            wb.close()
            
            # Make headers unique
            clean_headers = []
            seen = {}
            for i, h in enumerate(raw_headers):
                if h is None:
                    name = f"Unnamed_{i}"
                else:
                    name = str(h).strip()
                if name in seen:
                    seen[name] += 1
                    name = f"{name}_{seen[name]}"
                else:
                    seen[name] = 0
                clean_headers.append(name)
            
            df = pd.DataFrame(data, columns=clean_headers)
            
            # Identify month columns
            base_months = {'Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'}
            
            month_cols = []
            for col in df.columns:
                base = col.split("_")[0]
                if base in base_months:
                    month_cols.append(col)
            
            if len(month_cols) < 2:
                raise ValueError("Not enough month columns found.")
            
            prev_month = month_cols[-2]
            last_month = month_cols[-1]
            
            self.log_message(f"\nComparing months: {prev_month} -> {last_month}")
            
            # 1. Clean Country and ffill only Country
            df["Country"] = df["Country"].astype(str).str.strip().str.upper()
            df["Country"] = df["Country"].replace(['NAN','NONE','NULL',''], np.nan).ffill()
            
            # Multi-country processing
            output_sheets = {}
            
            for country in countries:
                self.log_message(f"\n▶ Processing country: {country}")
                
                df_country = df[df["Country"] == country].copy()
                if df_country.empty:
                    self.log_message(f"⚠ WARNING: No data found for {country}. Skipping.")
                    continue
                
                # 2. Strict Data Detection: Identify rows that HAVE values BEFORE we ffill
                # We check for physical strings in Storage or Demo columns
                df_country["Storage_Raw"] = df_country["Storage Type"].astype(str).str.strip().replace(['nan','None',''], np.nan)
                df_country["Demo_Raw"] = df_country["Demo/Loan/Sales"].astype(str).str.strip().replace(['nan','None',''], np.nan)

                # 3. Apply the 'One column must have an entry' logic
                # This drops the empty separator/header rows because both Raw columns will be NaN
                df_data = df_country[df_country["Storage_Raw"].notna() | df_country["Demo_Raw"].notna()].copy()

                if df_data.empty:
                    self.log_message(f"⚠ WARNING: No valid data rows for {country}. Skipping.")
                    continue

                # 4. NOW ffill high-level categories for the remaining valid rows
                hier_cols = ["KMAT-SET.Business Unit", "Product"]
                for col in hier_cols:
                    df_data[col] = df_data[col].astype(str).replace(['nan','None',''], np.nan).ffill()

                # 5. Calculate Change
                df_data[prev_month] = pd.to_numeric(df_data[prev_month], errors='coerce').fillna(0)
                df_data[last_month] = pd.to_numeric(df_data[last_month], errors='coerce').fillna(0)
                df_data["Change"] = df_data[last_month] - df_data[prev_month]

                # 6. Final Filter: Only keep rows where a change occurred
                df_final = df_data[df_data["Change"] != 0].copy()
                df_final = df_final.sort_values(by="Change", key=abs, ascending=False)

                final_cols = ["Product", "Storage Type", 
                             "Demo/Loan/Sales", prev_month, last_month, "Change"]
                output_sheets[country] = df_final[final_cols]
                
                self.log_message(f"  ✓ {len(df_final)} records with changes found")
            
            # Write all countries into ONE Excel file
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            countries_tag = "_".join(countries)
            
            output_filename = f"WCM_Analysis_{countries_tag}_{timestamp}.xlsx"
            output_path = os.path.join(output_folder, output_filename)
            
            self.log_message(f"\n📊 Writing output file...")
            
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                for country, df_sheet in output_sheets.items():
                    df_sheet.to_excel(writer, sheet_name=country, index=False)
            
            # Apply formatting
            self.apply_formatting(output_path)
            
            self.log_message(f"\n✅ SUCCESS! File saved to:")
            self.log_message(f"   {output_path}")
            
            messagebox.showinfo("Success", f"Analysis complete!\n\nFile saved to:\n{output_path}")
            
        except Exception as e:
            error_msg = f"❌ ERROR: {str(e)}"
            self.log_message(f"\n{error_msg}")
            messagebox.showerror("Error", error_msg)
            
        finally:
            # Re-enable button
            self.run_button.config(state='normal')

    def apply_formatting(self, path):
        wb = load_workbook(path)
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            for col in ws.columns:
                max_len = max([len(str(cell.value)) for cell in col] + [10])
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 50)
        wb.save(path)
        wb.close()

def main():
    root = tk.Tk()
    app = WCMAnalysisGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()