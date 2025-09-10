import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from pymongo import MongoClient
import base64
import os
import re
from io import BytesIO
from PIL import Image, ImageTk
from openpyxl import load_workbook
import json
from datetime import datetime
import numpy as np

class EnhancedVendorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Vendor Master Label Uploader")
        self.root.geometry("1400x900")
        self.root.config(bg="#fff8e1")
        
        self.vendor_name = tk.StringVar()
        self.df = None
        self.mapping_vars = {}
        self.visibility_vars = {}
        self.master_labels = ["Name", "Email", "Phone", "Address", "Product", "Date", "Price", "Category", "ID", "Image", "Serial Number"]  # Using Price as the standard term
        self.file_type = None
        self.file_path = None  # Will be a list when multiple files uploaded
        self.image_counter_prefix = 'a'
        self.image_counter = 1
        self.tree_image_data = {}
        self.attribute_visibility = {}
        self.visible_attributes = []
        self.original_column_order = []  # Store original column order
        self.header_info = {}
        self.separated_headers = []
        self.data_start_row = 0
        
        # Initialize MongoDB connection
        try:
            self.client = MongoClient("mongodb://localhost:27017/")
            self.db = self.client["check"]
            self.client.server_info()
        except Exception as e:
            messagebox.showerror("Database Connection Error",
                               f"Could not connect to MongoDB:\n{str(e)}\n\nPlease ensure MongoDB is running.")
            self.client = None
            self.db = None
        
        self.create_header()
        self.create_main_controls()
        self.create_dynamic_frame()
        self.update_vendor_dropdown()

    def create_header(self):
        header_frame = tk.Frame(self.root, bg="#fbc02d", pady=10)
        header_frame.pack(fill=tk.X)
        
        tk.Label(header_frame, text="Vendor Master Label Mapper",
                font=("Helvetica", 18, "bold"), bg="#fbc02d", fg="white").pack(side=tk.LEFT, padx=20)
        
        self.refresh_btn = tk.Button(header_frame, text="🔄 Full Refresh", font=("Arial", 12, "bold"),
                                   bg="#4caf50", fg="white", command=self.refresh_application)
        self.refresh_btn.pack(side=tk.RIGHT, padx=20)

    def create_main_controls(self):
        vendor_frame = tk.Frame(self.root, bg="#fff8e1")
        vendor_frame.pack(pady=10)
        
        controls_container = tk.Frame(vendor_frame, bg="#fff8e1")
        controls_container.pack()
        
        tk.Label(controls_container, text="Vendor Name:", font=("Arial", 12), bg="#fff8e1").pack(side=tk.LEFT, padx=(0, 10))
        
        self.vendor_combo = ttk.Combobox(controls_container, textvariable=self.vendor_name, font=("Arial", 12), width=28)
        self.vendor_combo.pack(side=tk.LEFT, padx=10)
        self.vendor_combo.bind('<KeyRelease>', self.update_vendor_dropdown)
        self.vendor_combo.bind('<Button-1>', self.update_vendor_dropdown)
        
        tk.Button(controls_container, text="Upload File(s)", font=("Arial", 11), bg="#ff9800", fg="white", command=self.upload_file).pack(side=tk.LEFT, padx=10)
        tk.Button(controls_container, text="View Data", font=("Arial", 11), bg="#009688", fg="white", command=self.display_data_from_db).pack(side=tk.LEFT, padx=10)

    def create_dynamic_frame(self):
        self.dynamic_frame = tk.Frame(self.root, bg="#fffde7")
        self.dynamic_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    def refresh_application(self):
        try:
            self.df = None
            self.mapping_vars = {}
            self.visibility_vars = {}
            self.file_type = None
            self.file_path = None
            self.tree_image_data = {}
            self.attribute_visibility = {}
            self.visible_attributes = []
            self.original_column_order = []
            self.header_info = {}
            self.separated_headers = []
            
            self.clear_dynamic_frame()
            self.update_vendor_dropdown()
            self.show_refresh_success_message()
        except Exception as e:
            messagebox.showerror("Refresh Error", f"Error during refresh: {str(e)}")

    def refresh_current_view(self):
        try:
            if self.df is not None:
                self.show_enhanced_mapping_ui()
            elif self.vendor_name.get().strip():
                self.display_data_from_db()
            else:
                self.show_refresh_success_message()
            messagebox.showinfo("View Refreshed", "Current view has been refreshed successfully!")
        except Exception as e:
            messagebox.showerror("Refresh Error", f"Error refreshing view: {str(e)}")

    def clean_and_validate_dataframe(self, df):
        """Clean the dataframe by handling NaN, None, and invalid values"""
        try:
            # Replace various forms of NaN/None/empty with proper values
            df = df.replace(['nan', 'NaN', 'None', 'null', 'NULL', ''], np.nan)
            
            # For numeric columns, ensure they're properly typed
            for col in df.columns:
                col_lower = str(col).lower()
                # Check if this is likely a numeric column
                if any(keyword in col_lower for keyword in ['price', 'cost', 'amount', 'total', 'value', 'qty', 'quantity', 'rate']):
                    # Try to convert to numeric, invalid values become NaN
                    df[col] = pd.to_numeric(df[col], errors='coerce')
                    # Fill NaN with 0 for numeric columns
                    df[col] = df[col].fillna(0)
                else:
                    # For text columns, fill NaN with empty string
                    df[col] = df[col].fillna('')
            
            return df
        except Exception as e:
            print(f"Error cleaning dataframe: {str(e)}")
            return df

    def read_excel_with_formulas_evaluated(self, file_path):
        """Read Excel file ensuring formulas are evaluated to their values"""
        try:
            # Method 1: Use openpyxl to read with data_only=True (evaluates formulas)
            wb = load_workbook(file_path, data_only=True)
            ws = wb.active
            
            # Get all data from the worksheet
            data = []
            for row in ws.iter_rows(values_only=True):
                data.append(list(row) if row else [])
            
            # Remove completely empty rows
            data = [row for row in data if any(cell for cell in row if cell is not None and str(cell).strip())]
            
            if not data:
                return None
            
            # Find header row and data
            header_row_idx = 0
            for i, row in enumerate(data):
                if self.looks_like_header_row(row):
                    header_row_idx = i
                    break
                elif self.looks_like_data_row(row):
                    # If we find data before headers, assume first row is header
                    header_row_idx = max(0, i - 1)
                    break
            
            # Extract headers and data
            if header_row_idx < len(data):
                headers = []
                header_row = data[header_row_idx]
                for i, cell in enumerate(header_row):
                    if cell is not None and str(cell).strip():
                        headers.append(str(cell).strip())
                    else:
                        headers.append(f"Column_{i+1}")
                
                # Get data rows
                data_rows = data[header_row_idx + 1:]
                
                # Create DataFrame
                clean_data = []
                for row in data_rows:
                    if any(cell for cell in row if cell is not None and str(cell).strip()):
                        # Pad or trim row to match header length
                        if len(row) < len(headers):
                            row.extend([None] * (len(headers) - len(row)))
                        elif len(row) > len(headers):
                            row = row[:len(headers)]
                        clean_data.append(row)
                
                if clean_data:
                    df = pd.DataFrame(clean_data, columns=headers)
                    return self.clean_and_validate_dataframe(df)
            
            return None
            
        except Exception as e:
            print(f"Error reading Excel with openpyxl: {str(e)}")
            # Fallback to pandas
            try:
                df = pd.read_excel(file_path)
                return self.clean_and_validate_dataframe(df)
            except Exception as e2:
                print(f"Error reading Excel with pandas: {str(e2)}")
                return None

    def looks_like_header_row(self, row):
        """Check if a row looks like headers"""
        if not row:
            return False
        
        text_cells = [str(cell).lower().strip() for cell in row if cell is not None and str(cell).strip()]
        if len(text_cells) < 2:
            return False
        
        # Common header patterns
        header_patterns = [
            r'name', r'description', r'item', r'product', r'serial', r'no', r'qty',
            r'quantity', r'price', r'rate', r'amount', r'total', r'cost', r'category',
            r'type', r'date', r'time', r'floor', r'area', r'unit'
        ]
        
        matches = 0
        for cell_text in text_cells:
            for pattern in header_patterns:
                if re.search(pattern, cell_text):
                    matches += 1
                    break
        
        return matches >= 2

    def looks_like_data_row(self, row):
        """Check if a row looks like data"""
        if not row:
            return False
        
        non_empty = [cell for cell in row if cell is not None and str(cell).strip()]
        if len(non_empty) < 2:
            return False
        
        # Check for numeric values (common in data rows)
        numeric_count = 0
        for cell in non_empty:
            try:
                float(str(cell))
                numeric_count += 1
            except (ValueError, TypeError):
                pass
        
        return numeric_count >= 1

    def upload_file(self):
        """Enhanced upload method supporting multiple files"""
        if self.db is None:
            messagebox.showerror("Database Error", "No database connection available.")
            return

        file_paths = filedialog.askopenfilenames(filetypes=[("CSV and Excel Files", "*.csv *.xlsx")])
        if not file_paths:
            return

        vendor = self.vendor_name.get().strip()
        if not vendor:
            messagebox.showerror("Error", "Please enter a vendor name first")
            return

        try:
            combined_df = None
            combined_images_column = []
            combined_header_info = {}
            combined_separated_headers = []
            first_file = True

            for file_path in file_paths:
                if file_path.endswith(".csv"):
                    df_temp = pd.read_csv(file_path)
                    df_temp = self.clean_and_validate_dataframe(df_temp)
                    file_type_temp = "csv"
                elif file_path.endswith(".xlsx"):
                    file_type_temp = "excel"
                    df_temp = self.read_excel_with_formulas_evaluated(file_path)
                    if df_temp is None:
                        # Fallback analysis
                        analyzed_df, header_info, separated_headers = self.analyze_excel_structure(file_path)
                        if analyzed_df is not None:
                            df_temp = analyzed_df
                            # For multiple files: aggregate header info and separated headers from first file only
                            if first_file:
                                combined_header_info = header_info
                                combined_separated_headers = separated_headers
                        else:
                            df_temp = pd.read_excel(file_path)
                            df_temp = self.clean_and_validate_dataframe(df_temp)

                    # Extract images for this file if Excel
                    if df_temp is not None and file_type_temp == "excel":
                        self.df = df_temp  # Temporarily assign to self.df for image extraction
                        self.image_counter = 1
                        self.extract_images_from_excel(file_path)
                        image_col = self.df.get("Image", [None]*len(self.df))
                    else:
                        image_col = [None]*len(df_temp) if df_temp is not None else []
                else:
                    messagebox.showerror("Invalid File", f"Unsupported file type: {os.path.basename(file_path)}")
                    continue

                if df_temp is not None:
                    # Append image column if extracted
                    if file_type_temp == "excel":
                        df_temp["Image"] = image_col

                    if combined_df is None:
                        combined_df = df_temp.copy()
                        if first_file:
                            self.file_type = file_type_temp
                            self.original_column_order = list(df_temp.columns)
                            combined_header_info = combined_header_info or {}
                            combined_separated_headers = combined_separated_headers or []
                            first_file = False
                    else:
                        # Add missing columns in df_temp so concat works well
                        for col in combined_df.columns:
                            if col not in df_temp.columns:
                                df_temp[col] = None
                        for col in df_temp.columns:
                            if col not in combined_df.columns:
                                combined_df[col] = None
                                self.original_column_order.append(col)
                        
                        combined_df = pd.concat([combined_df, df_temp], ignore_index=True)

            if combined_df is None or combined_df.empty:
                messagebox.showerror("Error", "No data to load from selected files.")
                return

            self.df = combined_df
            self.file_path = file_paths  # store list of uploaded files
            self.header_info = combined_header_info
            self.separated_headers = combined_separated_headers
            self.df = self.clean_and_validate_dataframe(self.df)
            self.preserve_column_order()

            print(f"✅ {len(file_paths)} file(s) loaded successfully: {len(self.df)} rows, {len(self.df.columns)} columns")
            print(f"Columns: {list(self.df.columns)}")

            # Check for any remaining formula issues in combined df
            formula_cols = []
            for col in self.df.columns:
                if self.df[col].astype(str).str.startswith('=').any():
                    formula_cols.append(col)

            if formula_cols:
                print(f"⚠️ Warning: Found formulas in columns: {formula_cols}")

            self.show_enhanced_mapping_ui()

        except Exception as e:
            messagebox.showerror("Upload Failed", str(e))

    def show_enhanced_mapping_ui(self):
        self.clear_dynamic_frame()

        main_canvas = tk.Canvas(self.dynamic_frame, bg="#fffde7")
        main_scrollbar = ttk.Scrollbar(self.dynamic_frame, orient="vertical", command=main_canvas.yview)
        main_scrollable_frame = tk.Frame(main_canvas, bg="#fffde7")

        main_scrollable_frame.bind(
            "<Configure>",
            lambda e: main_canvas.configure(scrollregion=main_canvas.bbox("all"))
        )

        main_canvas.create_window((0, 0), window=main_scrollable_frame, anchor="nw")
        main_canvas.configure(yscrollcommand=main_scrollbar.set)

        main_scrollbar.pack(side="right", fill="y")
        main_canvas.pack(side="left", fill="both", expand=True)

        def _on_mousewheel(event):
            main_canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        main_canvas.bind_all("<MouseWheel>", _on_mousewheel)

        # Refresh controls frame
        refresh_controls_frame = tk.Frame(main_scrollable_frame, bg="#e3f2fd", relief=tk.RIDGE, bd=2)
        refresh_controls_frame.pack(fill="x", padx=5, pady=5)

        tk.Label(refresh_controls_frame, text="🔄 Refresh Options",
                font=("Arial", 12, "bold"), bg="#e3f2fd", fg="#1976d2").pack(pady=5)

        refresh_buttons_frame = tk.Frame(refresh_controls_frame, bg="#e3f2fd")
        refresh_buttons_frame.pack(pady=5)

        tk.Button(refresh_buttons_frame, text="🔄 Refresh View", font=("Arial", 10),
                bg="#2196f3", fg="white", command=self.refresh_current_view).pack(side=tk.LEFT, padx=5)

        tk.Button(refresh_buttons_frame, text="🔄 Reload File(s)", font=("Arial", 10),
                bg="#ff9800", fg="white", command=self.reload_current_files).pack(side=tk.LEFT, padx=5)

        tk.Button(refresh_buttons_frame, text="🔄 Reset All", font=("Arial", 10),
                bg="#f44336", fg="white", command=self.refresh_application).pack(side=tk.LEFT, padx=5)

        current_row = 0

        # Show separated headers if available
        if self.separated_headers:
            headers_frame = tk.LabelFrame(main_scrollable_frame, text="📋 Detected Headers & Structure",
                                        font=("Arial", 12, "bold"), bg="#e3f2fd", fg="#1976d2", padx=10, pady=10)
            headers_frame.pack(fill="x", padx=5, pady=10)

            for i, header_section in enumerate(self.separated_headers):
                section_frame = tk.Frame(headers_frame, bg="#e3f2fd", relief=tk.RIDGE, bd=1)
                section_frame.pack(fill="x", pady=5)

                if header_section['type'] == 'section_header':
                    tk.Label(section_frame, text=f"📂 Section Header: {header_section['content']}",
                            font=("Arial", 11, "bold"), bg="#e3f2fd", fg="#d32f2f").pack(anchor="w", padx=5, pady=3)
                elif header_section['type'] == 'column_header':
                    tk.Label(section_frame, text="📊 Column Headers:",
                            font=("Arial", 11, "bold"), bg="#e3f2fd", fg="#388e3c").pack(anchor="w", padx=5, pady=3)
                    headers_text = " | ".join([h for h in header_section['content'] if h])
                    tk.Label(section_frame, text=headers_text, font=("Arial", 10),
                            bg="#e3f2fd", fg="#1565c0", wraplength=800).pack(anchor="w", padx=15, pady=2)

            current_row += 1

        # Show data quality info
        quality_frame = tk.LabelFrame(main_scrollable_frame, text="📊 Data Quality Check",
                                    font=("Arial", 12, "bold"), bg="#e8f5e8", fg="#2e7d32", padx=10, pady=10)
        quality_frame.pack(fill="x", padx=5, pady=10)

        if self.df is not None:
            total_rows = len(self.df)
            total_cols = len(self.df.columns)

            # Check for formula columns and numeric issues
            formula_issues = []
            numeric_issues = []

            for col in self.df.columns:
                col_values = self.df[col].astype(str)
                formula_count = sum(1 for val in col_values if val.startswith('='))
                if formula_count > 0:
                    formula_issues.append(f"{col}: {formula_count} formulas")

                # Check numeric columns
                if any(keyword in col.lower() for keyword in ['price', 'total', 'amount', 'qty']):
                    non_numeric = sum(1 for val in self.df[col] if pd.isna(val) or val == 0)
                    if non_numeric > 0:
                        numeric_issues.append(f"{col}: {non_numeric} missing/zero values")

            info_text = f"📈 Total Rows: {total_rows} | Columns: {total_cols}"
            if formula_issues:
                info_text += f" | ⚠️ Formula Issues: {len(formula_issues)}"
            if numeric_issues:
                info_text += f" | 🔢 Numeric Issues: {len(numeric_issues)}"

            tk.Label(quality_frame, text=info_text, font=("Arial", 11), bg="#e8f5e8", fg="#2e7d32").pack(pady=5)

            if formula_issues or numeric_issues:
                issues_text = "Issues found:\n"
                if formula_issues:
                    issues_text += "Formula columns: " + ", ".join(formula_issues[:3]) + "\n"
                if numeric_issues:
                    issues_text += "Numeric columns: " + ", ".join(numeric_issues[:3])

                tk.Label(quality_frame, text=issues_text, font=("Arial", 9),
                        bg="#e8f5e8", fg="#d32f2f", wraplength=800).pack(pady=2)

        # Mapping frame
        mapping_frame = tk.LabelFrame(main_scrollable_frame, text="🔗 Map Columns to Master Labels",
                                    font=("Arial", 12, "bold"), bg="#fffde7", fg="#f57c00", padx=10, pady=10)
        mapping_frame.pack(fill="both", expand=True, padx=5, pady=10)

        mapping_refresh_frame = tk.Frame(mapping_frame, bg="#fffde7")
        mapping_refresh_frame.pack(fill="x", pady=(0, 10))

        tk.Button(mapping_refresh_frame, text="🔄 Auto-suggest Mappings", font=("Arial", 9),
                bg="#9c27b0", fg="white", command=self.auto_suggest_mappings).pack(side="right")

        info_label = tk.Label(mapping_frame,
                            text="💡 Tip: Data has been cleaned and formulas evaluated",
                            font=("Arial", 10), bg="#fffde7", fg="#666")
        info_label.pack(anchor="w", pady=5)

        self.create_mapping_table(mapping_frame)

        # Action buttons
        button_frame = tk.Frame(main_scrollable_frame, bg="#fffde7")
        button_frame.pack(pady=15)

        tk.Button(button_frame, text="🔄 Refresh Mapping", font=("Arial", 11),
                bg="#2196f3", fg="white", command=self.refresh_mapping).pack(side=tk.LEFT, padx=5)

        tk.Button(button_frame, text="✓ Validate Mapping", font=("Arial", 11),
                bg="#ff9800", fg="white", command=self.validate_mapping).pack(side=tk.LEFT, padx=5)

        tk.Button(button_frame, text="🎯 Smart Map", font=("Arial", 11),
                bg="#9c27b0", fg="white", command=self.smart_auto_map).pack(side=tk.LEFT, padx=5)

        tk.Button(button_frame, text="💾 Save Mapped Data", font=("Arial", 12, "bold"),
                bg="#4caf50", fg="white", command=self.save_mapped_data).pack(side=tk.LEFT, padx=10)

    def reload_current_files(self):
        """Reload the current files with improved processing"""
        if self.file_path:
            try:
                current_vendor = self.vendor_name.get()
                
                # Reset state
                self.df = None
                self.mapping_vars = {}
                self.header_info = {}
                self.separated_headers = []
                self.original_column_order = []
                
                # Handle both single file and multiple files
                if isinstance(self.file_path, list):
                    # Multiple files - call upload_file which handles multiple files
                    # Set the file_path temporarily for the upload process
                    temp_paths = self.file_path.copy()
                    self.file_path = None
                    
                    # Simulate file selection by calling upload method
                    messagebox.showinfo("Reloading Files", f"Reloading {len(temp_paths)} files...")
                    
                    # Manually process the files
                    self.process_multiple_files(temp_paths)
                else:
                    # Single file
                    if os.path.exists(self.file_path):
                        self.upload_file_internal(self.file_path)
                    else:
                        messagebox.showwarning("File Not Found", "Original file not found.")
                        return
                
                self.vendor_name.set(current_vendor)
                messagebox.showinfo("Files Reloaded", "Files have been reloaded successfully with improved processing!")
                
            except Exception as e:
                messagebox.showerror("Reload Error", f"Error reloading files: {str(e)}")
        else:
            messagebox.showwarning("No Files", "No files to reload.")

    def process_multiple_files(self, file_paths):
        """Process multiple files similar to upload_file but without file dialog"""
        try:
            combined_df = None
            combined_header_info = {}
            combined_separated_headers = []
            first_file = True

            for file_path in file_paths:
                if file_path.endswith(".csv"):
                    df_temp = pd.read_csv(file_path)
                    df_temp = self.clean_and_validate_dataframe(df_temp)
                    file_type_temp = "csv"
                elif file_path.endswith(".xlsx"):
                    file_type_temp = "excel"
                    df_temp = self.read_excel_with_formulas_evaluated(file_path)
                    if df_temp is None:
                        analyzed_df, header_info, separated_headers = self.analyze_excel_structure(file_path)
                        if analyzed_df is not None:
                            df_temp = analyzed_df
                            if first_file:
                                combined_header_info = header_info
                                combined_separated_headers = separated_headers
                        else:
                            df_temp = pd.read_excel(file_path)
                            df_temp = self.clean_and_validate_dataframe(df_temp)

                    # Extract images for Excel files
                    if df_temp is not None and file_type_temp == "excel":
                        self.df = df_temp
                        self.image_counter = 1
                        self.extract_images_from_excel(file_path)
                        image_col = self.df.get("Image", [None]*len(self.df))
                        df_temp["Image"] = image_col

                if df_temp is not None:
                    if combined_df is None:
                        combined_df = df_temp.copy()
                        if first_file:
                            self.file_type = file_type_temp
                            self.original_column_order = list(df_temp.columns)
                            first_file = False
                    else:
                        # Align columns
                        for col in combined_df.columns:
                            if col not in df_temp.columns:
                                df_temp[col] = None
                        for col in df_temp.columns:
                            if col not in combined_df.columns:
                                combined_df[col] = None
                                self.original_column_order.append(col)
                        
                        combined_df = pd.concat([combined_df, df_temp], ignore_index=True)

            if combined_df is not None and not combined_df.empty:
                self.df = combined_df
                self.file_path = file_paths
                self.header_info = combined_header_info
                self.separated_headers = combined_separated_headers
                self.df = self.clean_and_validate_dataframe(self.df)
                self.preserve_column_order()
                self.show_enhanced_mapping_ui()
            else:
                messagebox.showerror("Error", "No data could be loaded from the files.")

        except Exception as e:
            raise e

    def upload_file_internal(self, file_path):
        """Internal method to upload a single file"""
        try:
            if file_path.endswith(".csv"):
                self.df = pd.read_csv(file_path)
                self.file_type = "csv"
                self.df = self.clean_and_validate_dataframe(self.df)
                self.preserve_column_order()
            elif file_path.endswith(".xlsx"):
                self.file_type = "excel"
                # Use improved Excel reading
                self.df = self.read_excel_with_formulas_evaluated(file_path)
                if self.df is None:
                    # Fallback to original method
                    analyzed_df, header_info, separated_headers = self.analyze_excel_structure(file_path)
                    if analyzed_df is not None:
                        self.df = analyzed_df
                        self.header_info = header_info
                        self.separated_headers = separated_headers
                    else:
                        self.df = pd.read_excel(file_path)
                        self.df = self.clean_and_validate_dataframe(self.df)
                        self.preserve_column_order()
                else:
                    self.header_info = {}
                    self.separated_headers = []
                    self.preserve_column_order()

                self.extract_images_from_excel(file_path)

            if self.df is not None and not self.df.empty:
                print(f"Successfully loaded {len(self.df)} rows and {len(self.df.columns)} columns")
                print(f"Columns: {list(self.df.columns)}")
                self.show_enhanced_mapping_ui()

        except Exception as e:
            raise e

    def auto_suggest_mappings(self):
        if self.df is None:
            messagebox.showwarning("No Data", "No data available for auto-suggestion.")
            return

        try:
            for col in self.df.columns:
                if col in self.mapping_vars:
                    suggested_mapping = self.get_enhanced_smart_mapping_suggestion(col)
                    self.mapping_vars[col].set(suggested_mapping)

            messagebox.showinfo("Auto-suggestion Complete", "Mappings have been auto-suggested!")
        except Exception as e:
            messagebox.showerror("Auto-suggestion Error", f"Error during auto-suggestion: {str(e)}")

    def smart_auto_map(self):
        if self.df is None:
            messagebox.showwarning("No Data", "No data available for smart mapping.")
            return

        try:
            mapping_suggestions = {}
            used_master_labels = set()

            for col in self.df.columns:
                suggestion = self.get_enhanced_smart_mapping_suggestion(col)
                if suggestion not in used_master_labels:
                    mapping_suggestions[col] = suggestion
                    used_master_labels.add(suggestion)
                else:
                    mapping_suggestions[col] = col

            for col, suggestion in mapping_suggestions.items():
                if col in self.mapping_vars:
                    self.mapping_vars[col].set(suggestion)

            messagebox.showinfo("Smart Mapping Complete",
                              "Smart mapping applied!\nFormulas have been evaluated and data cleaned.")
        except Exception as e:
            messagebox.showerror("Smart Mapping Error", f"Error during smart mapping: {str(e)}")

    def get_enhanced_smart_mapping_suggestion(self, column_name):
        col_lower = column_name.lower().strip()

        enhanced_patterns = {
            'Serial Number': [
                r'^s\.?no\.?', r'^sr\.?no\.?', r'^sl\.?no\.?', r'^serial\.?no\.?',
                r'^#', r'^no\.?', r'^item\.?no\.?', r'^entry\.?no\.?', r'^sno'
            ],
            'Name': [
                r'name', r'customer', r'client', r'vendor', r'person', r'individual'
            ],
            'Email': [
                r'email', r'e.?mail', r'mail', r'email.?id', r'email.?address'
            ],
            'Phone': [
                r'phone', r'mobile', r'contact', r'tel', r'telephone', r'cell', r'mob'
            ],
            'Address': [
                r'address', r'location', r'addr', r'street', r'city', r'area', r'zone', r'floor'
            ],
            'Product': [
                r'product', r'item', r'article', r'goods', r'description', r'desc',
                r'particular', r'specification', r'detail', r'model'
            ],
            'Category': [
                r'category', r'type', r'class', r'group', r'dept', r'department', r'kind', r'code'
            ],
            'Price': [
                r'price', r'cost', r'amount', r'value', r'rate', r'total', r'sum',
                r'rs', r'inr', r'rupees', r'money', r'mrp', r'amt'
            ],
            'Date': [
                r'date', r'created', r'modified', r'timestamp', r'time', r'when'
            ],
            'ID': [
                r'^id', r'ref', r'reference', r'key', r'identifier', r'qty', r'quantity'
            ],
            'Image': [
                r'image', r'img', r'picture', r'photo'
            ]
        }

        clean_col = re.sub(r'[^\w]', '', col_lower)

        best_match = column_name
        best_score = 0

        for master_label, patterns in enhanced_patterns.items():
            score = 0
            for pattern in patterns:
                if re.search(pattern, clean_col):
                    score += 2
                elif re.search(pattern, col_lower):
                    score += 1

            if clean_col in [re.sub(r'[^\w]', '', p) for p in patterns]:
                score += 3

            if score > best_score:
                best_score = score
                best_match = master_label

        return best_match if best_score > 0 else column_name

    def create_mapping_table(self, parent_frame):
        canvas = tk.Canvas(parent_frame, bg="#fffde7", highlightthickness=0, height=400)
        scrollbar = ttk.Scrollbar(parent_frame, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        map_frame = tk.Frame(canvas, bg="#fffde7")
        canvas_frame = canvas.create_window((0, 0), window=map_frame, anchor="nw")

        def configure_scroll_region(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(canvas_frame, width=event.width)

        canvas.bind("<Configure>", configure_scroll_region)
        map_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        def on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        canvas.bind_all("<MouseWheel>", on_mousewheel)

        self.mapping_vars = {}

        existing_fields = self.get_existing_fields()
        combined_labels = list(set(existing_fields + self.master_labels + list(self.df.columns)))

        # Create header
        header_frame = tk.Frame(map_frame, bg="#e0e0e0", relief=tk.RAISED, bd=1)
        header_frame.pack(fill="x", padx=2, pady=2)

        tk.Label(header_frame, text="Source Column", font=("Arial", 12, "bold"), bg="#e0e0e0", width=25).pack(side="left", padx=5)
        tk.Label(header_frame, text="Map To", font=("Arial", 12, "bold"), bg="#e0e0e0", width=25).pack(side="left", padx=5)
        tk.Label(header_frame, text="Sample Data", font=("Arial", 12, "bold"), bg="#e0e0e0", width=30).pack(side="left", padx=5)
        tk.Label(header_frame, text="Data Type", font=("Arial", 12, "bold"), bg="#e0e0e0", width=15).pack(side="left", padx=5)

        columns_to_display = self.original_column_order if self.original_column_order else list(self.df.columns)

        for idx, col in enumerate(columns_to_display):
            if col not in self.df.columns:
                continue

            row_frame = tk.Frame(map_frame, bg="#f9f9f9" if idx % 2 == 0 else "#ffffff", relief=tk.RIDGE, bd=1)
            row_frame.pack(fill="x", padx=2, pady=1)

            # Column name
            col_label = tk.Label(row_frame, text=f"{col}", font=("Arial", 11, "bold"),
                               bg=row_frame['bg'], fg="#333", width=25, anchor="w")
            col_label.pack(side="left", padx=5)

            # Mapping dropdown
            var = tk.StringVar()
            suggested_mapping = self.get_smart_mapping_suggestion(col)
            var.set(suggested_mapping)

            dropdown = ttk.Combobox(row_frame, textvariable=var, values=combined_labels, width=25)
            dropdown.pack(side="left", padx=5)
            self.mapping_vars[col] = var

            # Sample data
            sample_data = "No data"
            if len(self.df) > 0:
                sample_val = self.df[col].iloc[0]
                if pd.isna(sample_val):
                    sample_data = "Empty/NaN"
                else:
                    sample_data = str(sample_val)
                    if len(sample_data) > 40:
                        sample_data = sample_data[:37] + "..."

            sample_label = tk.Label(row_frame, text=sample_data, font=("Arial", 10),
                                  bg="#f0f0f0", relief=tk.SUNKEN, anchor="w", width=30)
            sample_label.pack(side="left", padx=5)

            # Data type
            dtype_info = str(self.df[col].dtype)
            if dtype_info.startswith('float') or dtype_info.startswith('int'):
                dtype_color = "#4caf50"  # Green for numeric
            elif dtype_info == 'object':
                dtype_color = "#ff9800"  # Orange for text
            else:
                dtype_color = "#2196f3"  # Blue for other

            dtype_label = tk.Label(row_frame, text=dtype_info, font=("Arial", 9),
                                 bg=dtype_color, fg="white", width=15)
            dtype_label.pack(side="left", padx=5)

    def refresh_mapping(self):
        if self.df is not None:
            self.show_enhanced_mapping_ui()
            messagebox.showinfo("Refresh Complete", "Mapping interface has been refreshed!")
        else:
            messagebox.showwarning("No Data", "Please upload a file first.")

    def validate_mapping(self):
        mapping_counts = {}
        for col, var in self.mapping_vars.items():
            mapped_to = var.get()
            if mapped_to in mapping_counts:
                mapping_counts[mapped_to].append(col)
            else:
                mapping_counts[mapped_to] = [col]

        conflicts = []
        unique_fields = ["Serial Number", "ID", "Name", "Email"]
        for mapped_field, columns in mapping_counts.items():
            if len(columns) > 1 and mapped_field in unique_fields:
                conflicts.append(f"Multiple columns ({', '.join(columns)}) mapped to '{mapped_field}'")

        if conflicts:
            conflict_msg = "Mapping Conflicts Detected:\n\n" + "\n".join(conflicts)
            conflict_msg += "\n\nPlease ensure unique fields are mapped to only one column."
            messagebox.showwarning("Mapping Conflicts", conflict_msg)
            return False

        return True

    def encode_image_column(self, df, image_column):
        def encode_image(row_index, path):
            if not isinstance(path, str) or not path.strip():
                return None

            path = path.strip()

            if os.path.isabs(path):
                full_path = path
            else:
                # Handle multiple file paths
                if isinstance(self.file_path, list):
                    file_dir = os.path.dirname(self.file_path[0]) if self.file_path else ""
                else:
                    file_dir = os.path.dirname(self.file_path) if self.file_path else ""
                full_path = os.path.join(file_dir, path)

            full_path = os.path.normpath(full_path)

            try:
                if os.path.exists(full_path) and os.path.isfile(full_path):
                    with open(full_path, "rb") as f:
                        encoded = base64.b64encode(f.read()).decode("utf-8")
                        return encoded
                else:
                    print(f"Warning: Image file not found: {full_path}")
                    return None
            except Exception as e:
                print(f"Error encoding image {full_path}: {str(e)}")
                return None

        df[image_column] = [encode_image(i, path) for i, path in enumerate(df[image_column])]
        return df

    def save_mapped_data(self):
        if self.db is None:
            messagebox.showerror("Database Error", "No database connection available.")
            return

        if self.df is None or self.df.empty:
            messagebox.showerror("Error", "No data to save.")
            return

        vendor = self.vendor_name.get().strip()
        if not vendor:
            messagebox.showerror("Error", "Vendor name is required")
            return

        if not self.validate_mapping():
            return

        final_mapping = {col: var.get() for col, var in self.mapping_vars.items()}
        mapped_df = self.df.rename(columns=final_mapping)

        if "Image" in mapped_df.columns:
            if self.file_type == "excel":
                pass  # Already processed
            else:
                try:
                    mapped_df = self.encode_image_column(mapped_df, "Image")
                except Exception as e:
                    print(f"Warning: Failed to encode some images: {str(e)}")

        try:
            collection = self.db["te1"]
            records = mapped_df.to_dict('records')

            for record in records:
                record['vendor_name'] = vendor
                if self.header_info:
                    record['header_info'] = self.header_info
                if self.separated_headers:
                    record['separated_headers'] = self.separated_headers
                if self.original_column_order:
                    record['original_column_order'] = self.original_column_order

            collection.insert_many(records)
            self.visible_attributes = []

            success_details = [
                f"✅ Data successfully saved for vendor '{vendor}'!",
                f"📊 Records saved: {len(records)}",
                f"📄 Headers detected: {len(self.separated_headers) if self.separated_headers else 'N/A'}",
                f"✅ Formula evaluation: Complete",
                f"✅ Data cleaning: Applied",
                f"✅ Column order: PRESERVED",
                "Click 'View Data' to see the records."
            ]

            messagebox.showinfo("Success", "\n".join(success_details))
            self.update_vendor_dropdown()
            self.clear_dynamic_frame()

            # Show success frame
            success_frame = tk.Frame(self.dynamic_frame, bg="#dff0d8", relief=tk.RIDGE, bd=2)
            success_frame.pack(fill="x", padx=20, pady=50)

            tk.Label(success_frame, text="✅ Data Successfully Saved!",
                    font=("Arial", 16, "bold"), bg="#dff0d8", fg="#3c763d").pack(pady=10)

            details_text = f"Vendor: {vendor}\nRecords: {len(records)}"
            if self.separated_headers:
                details_text += f"\nHeader Sections: {len(self.separated_headers)}"

            tk.Label(success_frame, text=details_text, font=("Arial", 12),
                    bg="#dff0d8", fg="#3c763d").pack(pady=5)

            tk.Label(success_frame, text="Data has been cleaned and formulas evaluated properly.",
                    font=("Arial", 11), bg="#dff0d8", fg="#666").pack(pady=5)

        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data:\n{e}")

    def show_attribute_visibility_popup(self):
        if self.db is None:
            messagebox.showerror("Database Error", "No database connection available.")
            return

        vendor = self.vendor_name.get().strip()
        if not vendor:
            messagebox.showerror("Error", "Please select a vendor first")
            return

        popup = tk.Toplevel(self.root)
        popup.title("Select Visible Attributes")
        popup.geometry("450x550")
        popup.grab_set()
        popup.configure(bg="#f5f5f5")

        header_frame = tk.Frame(popup, bg="#f5f5f5")
        header_frame.pack(fill="x", padx=10, pady=5)

        tk.Label(header_frame, text="Select attributes to display:",
                font=("Arial", 12, "bold"), bg="#f5f5f5").pack(side="left")

        tk.Button(header_frame, text="🔄 Refresh", font=("Arial", 10),
                bg="#2196f3", fg="white",
                command=lambda: self.refresh_attribute_popup(popup, vendor)).pack(side="right")

        container = tk.Frame(popup, bg="#f5f5f5")
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        canvas = tk.Canvas(container, bg="#f5f5f5", highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#f5f5f5")

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        try:
            collection = self.db["te1"]
            attributes = set()
            for record in collection.find({"vendor_name": vendor}):
                for key in record.keys():
                    if key not in ['_id', 'vendor_name', 'extracted_vendor_details',
                                 'header_info', 'separated_headers', 'original_column_order']:
                        attributes.add(key)

            # Filter out internal fields
            filtered_attributes = [attr for attr in attributes
                                 if not attr.startswith('_') and
                                 not attr.endswith('_info') and
                                 not attr in ['header_info', 'separated_headers', 'original_column_order']]

            # Order attributes with important ones first
            preferred_order = ['Serial Number', 'Product', 'Price', 'Quantity', 'Category', 'Date']
            ordered_attributes = []

            for col in preferred_order:
                if col in filtered_attributes:
                    ordered_attributes.append(col)

            for attr in sorted(filtered_attributes):
                if attr not in preferred_order:
                    ordered_attributes.append(attr)

            attributes = ordered_attributes

        except Exception as e:
            messagebox.showerror("Error", f"Failed to fetch attributes: {str(e)}")
            attributes = []

        self.attribute_visibility = {}

        for attr in attributes:
            if not self.visible_attributes:
                is_visible = True
            else:
                is_visible = attr in self.visible_attributes

            var = tk.BooleanVar(value=is_visible)
            cb = tk.Checkbutton(scrollable_frame, text=attr, variable=var,
                              anchor="w", font=("Arial", 11), bg="#f5f5f5")
            cb.pack(fill="x", padx=5, pady=2)
            self.attribute_visibility[attr] = var

        btn_frame_top = tk.Frame(popup, bg="#f5f5f5")
        btn_frame_top.pack(pady=5)

        tk.Button(btn_frame_top, text="Select All", bg="#2196f3", fg="white",
                command=lambda: self.set_all_visibility(True)).pack(side=tk.LEFT, padx=5)

        tk.Button(btn_frame_top, text="Deselect All", bg="#ff9800", fg="white",
                command=lambda: self.set_all_visibility(False)).pack(side=tk.LEFT, padx=5)

        btn_frame = tk.Frame(popup, bg="#f5f5f5")
        btn_frame.pack(pady=10)

        tk.Button(btn_frame, text="Apply Visibility", bg="#4caf50", fg="white",
                command=lambda: self.save_visibility_and_refresh(popup)).pack(side=tk.LEFT, padx=10)

        tk.Button(btn_frame, text="Cancel", bg="#f44336", fg="white",
                command=popup.destroy).pack(side=tk.LEFT, padx=10)

    def refresh_attribute_popup(self, popup, vendor):
        popup.destroy()
        self.show_attribute_visibility_popup()

    def set_all_visibility(self, visible):
        for var in self.attribute_visibility.values():
            var.set(visible)

    def save_visibility_and_refresh(self, popup):
        self.visible_attributes = [attr for attr, var in self.attribute_visibility.items() if var.get()]
        popup.destroy()
        self.display_data_from_db()

    def is_valid_image_value(self, value):
        if value is None:
            return False

        if isinstance(value, str):
            lower_val = value.lower().strip()
            if lower_val in ['', 'none', 'null', 'nan', 'n/a', 'na']:
                return False
            if len(value) < 10:  # Too short to be valid image data
                return False
            try:
                base64.b64decode(value)
                return True
            except:
                return False

        if pd.isna(value):
            return False

        if isinstance(value, (dict, list)) and len(value) == 0:
            return False

        return True

    def display_data_from_db(self):
        if self.db is None:
            messagebox.showerror("Database Error", "No database connection available.")
            return

        self.clear_dynamic_frame()

        vendor = self.vendor_name.get().strip()
        if not vendor:
            messagebox.showerror("Error", "Please enter a vendor name first.")
            return

        try:
            collection = self.db["te1"]
            records = list(collection.find({"vendor_name": vendor}))

            if not records:
                self.show_no_data_message(vendor)
                return

            self.create_clean_data_display(records, vendor)

        except Exception as e:
            messagebox.showerror("Error", f"Failed to fetch data:\n{e}")

    def show_no_data_message(self, vendor):
        no_data_frame = tk.Frame(self.dynamic_frame, bg="#fff8e1")
        no_data_frame.pack(fill="both", expand=True, padx=20, pady=50)

        tk.Label(no_data_frame, text=f"No data found for vendor '{vendor}'",
                font=("Arial", 14), bg="#fff8e1").pack(pady=20)

        refresh_frame = tk.Frame(no_data_frame, bg="#fff8e1")
        refresh_frame.pack(pady=10)

        tk.Button(refresh_frame, text="🔄 Refresh Data", font=("Arial", 12),
                bg="#2196f3", fg="white", command=self.display_data_from_db).pack(side=tk.LEFT, padx=5)

        tk.Button(refresh_frame, text="🔄 Reload Vendors", font=("Arial", 12),
                bg="#ff9800", fg="white", command=self.update_vendor_dropdown).pack(side=tk.LEFT, padx=5)

        tk.Button(refresh_frame, text="📤 Upload New File", font=("Arial", 12),
                bg="#4caf50", fg="white", command=self.upload_file).pack(side=tk.LEFT, padx=5)

    def create_clean_data_display(self, records, vendor):
        sample_record = records[0] if records else {}

        if 'original_column_order' in sample_record:
            saved_column_order = sample_record['original_column_order']
            available_columns = set(sample_record.keys()) - {'_id', 'vendor_name', 'header_info',
                                                           'separated_headers', 'original_column_order'}
            ordered_columns = []

            for col in saved_column_order:
                if col in available_columns:
                    ordered_columns.append(col)
                    available_columns.remove(col)

            ordered_columns.extend(sorted(available_columns))

            if not self.visible_attributes:
                self.visible_attributes = ordered_columns
        else:
            if not self.visible_attributes:
                self.visible_attributes = [key for key in records[0].keys()
                                         if key not in ['_id', 'vendor_name', 'header_info',
                                                       'separated_headers', 'original_column_order']]

        data_container = tk.Frame(self.dynamic_frame, bg="#fff8e1")
        data_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Header frame
        header_frame = tk.Frame(data_container, bg="#2196f3", pady=10)
        header_frame.pack(fill=tk.X, pady=(0, 10))

        title_frame = tk.Frame(header_frame, bg="#2196f3")
        title_frame.pack(fill=tk.X, padx=10)

        tk.Label(title_frame, text=f"📊 Data Table: {vendor}",
                font=("Arial", 16, "bold"), bg="#2196f3", fg="white").pack(side=tk.LEFT)

        tk.Label(title_frame, text=f"({len(records)} records, {len(self.visible_attributes)} columns)",
                font=("Arial", 12), bg="#2196f3", fg="white").pack(side=tk.LEFT, padx=20)

        status_text = "✅ Formulas Evaluated & Data Cleaned"
        tk.Label(title_frame, text=status_text,
                font=("Arial", 11), bg="#2196f3", fg="yellow").pack(side=tk.RIGHT, padx=10)

        controls_frame = tk.Frame(header_frame, bg="#2196f3")
        controls_frame.pack(fill=tk.X, padx=10, pady=(10, 0))

        tk.Button(controls_frame, text="🔄 Refresh", font=("Arial", 10),
                bg="white", fg="#2196f3", command=self.display_data_from_db).pack(side=tk.LEFT, padx=5)

        tk.Button(controls_frame, text="⚙️ Select Columns", font=("Arial", 10),
                bg="white", fg="#2196f3", command=self.show_attribute_visibility_popup).pack(side=tk.LEFT, padx=5)

        tk.Button(controls_frame, text="📤 Upload New", font=("Arial", 10),
                bg="white", fg="#2196f3", command=self.upload_file).pack(side=tk.LEFT, padx=5)

        self.create_fixed_data_table(records, data_container)

    def create_fixed_data_table(self, records, container):
        table_frame = tk.Frame(container, bg="#fff8e1", relief=tk.RIDGE, bd=2)
        table_frame.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(table_frame, bg="white", highlightthickness=0)
        v_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=canvas.yview)
        h_scrollbar = ttk.Scrollbar(table_frame, orient="horizontal", command=canvas.xview)

        canvas.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        v_scrollbar.pack(side="right", fill="y")
        h_scrollbar.pack(side="bottom", fill="x")
        canvas.pack(side="left", fill="both", expand=True)

        table_content_frame = tk.Frame(canvas, bg="white")
        canvas_window = canvas.create_window((0, 0), window=table_content_frame, anchor="nw")

        def configure_scroll_region(event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            content_width = table_content_frame.winfo_reqwidth()
            canvas_width = canvas.winfo_width()

            if content_width > canvas_width:
                canvas.itemconfig(canvas_window, width=content_width)
            else:
                canvas.itemconfig(canvas_window, width=canvas_width)

        table_content_frame.bind("<Configure>", configure_scroll_region)
        canvas.bind("<Configure>", configure_scroll_region)

        def on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        def on_shift_mousewheel(event):
            canvas.xview_scroll(int(-1*(event.delta/120)), "units")

        canvas.bind_all("<MouseWheel>", on_mousewheel)
        canvas.bind_all("<Shift-MouseWheel>", on_shift_mousewheel)

        self.create_table_grid(table_content_frame, records)

    def create_table_grid(self, parent, records):
        # Create header row
        header_frame = tk.Frame(parent, bg="white")
        header_frame.pack(fill="x", pady=2)

        col_width = 150

        for col_idx, header in enumerate(self.visible_attributes):
            header_cell = tk.Frame(header_frame, bg="#fbc02d", relief=tk.RIDGE, bd=1,
                                 width=col_width, height=40)
            header_cell.pack(side="left", padx=1)
            header_cell.pack_propagate(False)

            tk.Label(header_cell, text=str(header), font=("Arial", 11, "bold"),
                    bg="#fbc02d", fg="white", wraplength=140).pack(expand=True)

        # Create data rows
        for row_idx, record in enumerate(records):
            row_frame = tk.Frame(parent, bg="white")
            row_frame.pack(fill="x", pady=1)

            row_bg = "#f9f9f9" if row_idx % 2 == 0 else "white"

            for col_idx, header in enumerate(self.visible_attributes):
                value = record.get(header, "")

                cell_frame = tk.Frame(row_frame, bg=row_bg, relief=tk.RIDGE, bd=1,
                                    width=col_width, height=60)
                cell_frame.pack(side="left", padx=1)
                cell_frame.pack_propagate(False)

                if header == "Image":
                    self.display_image_cell_fixed(cell_frame, value, row_idx, col_idx)
                else:
                    self.display_text_cell_fixed(cell_frame, value, row_bg)

    def display_text_cell_fixed(self, cell_frame, value, bg_color):
        # Better handling of different value types
        if pd.isna(value) or value is None:
            text = ""
        elif isinstance(value, (int, float)):
            if value == 0:
                text = "0"
            else:
                text = str(value)
        else:
            text = str(value)

        if len(text) > 80:
            text = text[:77] + "..."

        if len(str(value)) > 80:
            text_widget = tk.Text(cell_frame, font=("Arial", 9), bg=bg_color,
                                wrap=tk.WORD, height=3, width=18)
            text_widget.pack(fill="both", expand=True, padx=2, pady=2)
            text_widget.insert("1.0", str(value))
            text_widget.config(state="disabled")
        else:
            text_label = tk.Label(cell_frame, text=text, font=("Arial", 9),
                                bg=bg_color, wraplength=140, justify="left")
            text_label.pack(fill="both", expand=True, padx=2, pady=2)

    def display_image_cell_fixed(self, cell_frame, image_data, row_idx, col_idx):
        try:
            if not self.is_valid_image_value(image_data):
                no_img_label = tk.Label(cell_frame, text="No Image",
                                      font=("Arial", 9), fg="gray", bg=cell_frame['bg'])
                no_img_label.pack(expand=True)
                return

            images = []
            if isinstance(image_data, dict):
                valid_images = {k: v for k, v in image_data.items()
                              if self.is_valid_image_value(v)}
                images = list(valid_images.items())
            elif isinstance(image_data, list):
                images = [(f"image_{i}", img) for i, img in enumerate(image_data)
                         if self.is_valid_image_value(img)]
            elif isinstance(image_data, str) and len(image_data) > 10:
                if self.is_valid_image_value(image_data):
                    images = [("image", image_data)]

            if not images:
                no_img_label = tk.Label(cell_frame, text="No Valid Images",
                                      font=("Arial", 9), fg="gray", bg=cell_frame['bg'])
                no_img_label.pack(expand=True)
                return

            self.tree_image_data[(row_idx, col_idx)] = images

            img_name, img_data = images[0]

            try:
                image_bytes = base64.b64decode(img_data)
                image = Image.open(BytesIO(image_bytes))
                image.thumbnail((60, 60), Image.LANCZOS)
                photo = ImageTk.PhotoImage(image)

                img_label = tk.Label(cell_frame, image=photo, cursor="hand2", bg=cell_frame['bg'])
                img_label.image = photo
                img_label.pack(pady=2)

                img_label.bind("<Button-1>", lambda e, r=row_idx, c=col_idx: self.show_all_images(r, c))

                if len(images) > 1:
                    count_label = tk.Label(cell_frame, text=f"({len(images)} images)",
                                         font=("Arial", 8), fg="blue", bg=cell_frame['bg'])
                    count_label.pack()
                else:
                    click_label = tk.Label(cell_frame, text="Click to view",
                                         font=("Arial", 8), fg="blue", bg=cell_frame['bg'])
                    click_label.pack()

            except Exception as img_error:
                error_label = tk.Label(cell_frame, text="Image Load Error",
                                     font=("Arial", 8), fg="red", bg=cell_frame['bg'])
                error_label.pack(expand=True)

        except Exception as e:
            error_label = tk.Label(cell_frame, text="Cell Error")
            error_label.pack(expand=True)

    def show_all_images(self, row_idx, col_idx):
        images = self.tree_image_data.get((row_idx, col_idx), [])
        if not images:
            messagebox.showinfo("No Images", "No images to display.")
            return

        popup = tk.Toplevel(self.root)
        popup.title("Image Viewer")
        popup.geometry("800x600")
        popup.configure(bg="#f0f0f0")

        header_frame = tk.Frame(popup, bg="#f0f0f0")
        header_frame.pack(fill="x", padx=10, pady=5)

        tk.Label(header_frame, text=f"Images ({len(images)} total)",
                font=("Arial", 14, "bold"), bg="#f0f0f0").pack(side="left")

        main_frame = tk.Frame(popup, bg="#f0f0f0")
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        canvas = tk.Canvas(main_frame, bg="#f0f0f0")
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#f0f0f0")

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        for idx, (img_name, img_data) in enumerate(images):
            try:
                img_frame = tk.Frame(scrollable_frame, bg="white", relief=tk.RIDGE, bd=2)
                img_frame.pack(fill=tk.X, padx=10, pady=5)

                tk.Label(img_frame, text=f"Image {idx + 1}: {img_name}",
                        font=("Arial", 12, "bold"), bg="white").pack(pady=5)

                image_bytes = base64.b64decode(img_data)
                image = Image.open(BytesIO(image_bytes))
                original_size = image.size

                max_size = 500
                if image.width > max_size or image.height > max_size:
                    image.thumbnail((max_size, max_size), Image.LANCZOS)

                photo = ImageTk.PhotoImage(image)

                img_label = tk.Label(img_frame, image=photo, bg="white")
                img_label.image = photo
                img_label.pack(pady=5)

                info_text = f"Original Size: {original_size[0]}x{original_size[1]}"
                if image.size != original_size:
                    info_text += f" (Displayed: {image.size[0]}x{image.size[1]})"

                tk.Label(img_frame, text=info_text, font=("Arial", 9),
                        bg="white", fg="gray").pack(pady=2)

            except Exception as e:
                error_frame = tk.Frame(scrollable_frame, bg="white", relief=tk.RIDGE, bd=2)
                error_frame.pack(fill=tk.X, padx=10, pady=5)

                tk.Label(error_frame, text=f"Error loading image {idx + 1}: {img_name}",
                        font=("Arial", 10, "bold"), bg="white", fg="red").pack(pady=5)

                tk.Label(error_frame, text=f"Error: {str(e)}", font=("Arial", 9),
                        bg="white", fg="red").pack(pady=2)

        def on_popup_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")

        canvas.bind_all("<MouseWheel>", on_popup_mousewheel)

        tk.Button(popup, text="Close", command=popup.destroy,
                bg="#f44336", fg="white", font=("Arial", 11)).pack(pady=10)

    def show_refresh_success_message(self):
        self.clear_dynamic_frame()

        success_frame = tk.Frame(self.dynamic_frame, bg="#dff0d8", relief=tk.RIDGE, bd=2)
        success_frame.pack(fill="x", padx=20, pady=50)

        tk.Label(success_frame, text="🔄 Application Refreshed Successfully!",
                font=("Arial", 16, "bold"), bg="#dff0d8", fg="#3c763d").pack(pady=15)

        status_text = "✅ ENHANCED: Multiple file upload support\n✅ ENHANCED: Formula evaluation improved\n✅ ENHANCED: Data cleaning enhanced\n✅ ENHANCED: Column order preserved"
        tk.Label(success_frame, text=status_text,
                font=("Arial", 12), bg="#dff0d8", fg="#3c763d").pack(pady=5)

    def extract_images_from_excel(self, file_path):
        try:
            wb = load_workbook(file_path)
            ws = wb.active

            image_list = [None] * len(self.df)
            row_images = {}

            for img in ws._images:
                row_idx = img.anchor._from.row + 1
                img_name = f"{self.image_counter_prefix}{self.image_counter}"
                self.image_counter += 1

                img_data = img._data()
                encoded = base64.b64encode(img_data).decode("utf-8")

                if row_idx not in row_images:
                    row_images[row_idx] = {}

                row_images[row_idx][img_name] = encoded

            for idx in range(len(self.df)):
                excel_row = idx + 2
                if excel_row in row_images:
                    image_list[idx] = row_images[excel_row]

            self.df["Image"] = image_list

        except Exception as e:
            messagebox.showerror("Image Extraction Error", f"Failed to extract images: {str(e)}")

    def get_existing_fields(self):
        try:
            if self.db is None:
                return []
            collection = self.db["te1"]
            sample = collection.find_one()
            if sample:
                return [k for k in sample.keys() if k not in ['_id', 'vendor_name']]
        except:
            pass
        return []

    def get_smart_mapping_suggestion(self, column_name):
        col_lower = column_name.lower().strip()

        mapping_patterns = {
            'Name': ['name', 'customer_name', 'client_name', 'vendor_name', 'full_name'],
            'Email': ['email', 'email_id', 'e_mail', 'mail', 'email_address'],
            'Phone': ['phone', 'mobile', 'contact', 'tel', 'telephone', 'cell', 'phone_number'],
            'Address': ['address', 'location', 'addr', 'street', 'city', 'floor', 'zone'],
            'Product': ['product', 'item', 'article', 'goods', 'merchandise', 'description'],
            'Category': ['category', 'type', 'class', 'group', 'dept', 'department'],
            'Price': ['price', 'cost', 'amount', 'value', 'rate', 'unit_price', 'total'],
            'Date': ['date', 'created', 'modified', 'timestamp', 'time'],
            'ID': ['id', 'code', 'ref', 'reference', 'key']
        }

        clean_col = re.sub(r'[^\w]', '', col_lower)

        for master_label, patterns in mapping_patterns.items():
            for pattern in patterns:
                if clean_col == pattern or pattern in clean_col:
                    return master_label

        return column_name

    def extract_numeric_value(self, value):
        if pd.isna(value) or value is None:
            return None

        try:
            return float(value)
        except (ValueError, TypeError):
            pass

        if isinstance(value, str):
            # Handle formula strings - but this should not be needed with improved Excel reading
            if value.startswith('='):
                # Log warning about remaining formulas
                print(f"Warning: Formula not evaluated: {value}")
                return None

            # Extract numeric value from string with currency symbols
            cleaned = re.sub(r'[^\d\.]', '', value)
            if cleaned:
                try:
                    return float(cleaned)
                except ValueError:
                    pass

        return None

    def calculate_total_values(self, df):
        # This method is now mostly deprecated since we're evaluating formulas during Excel reading
        # But keeping it for backward compatibility and CSV files
        try:
            for col in df.columns:
                col_lower = str(col).lower()
                if any(kw in col_lower for kw in ['total', 'amount', 'amt', 'value', 'sum']):
                    # Check if column already has valid numeric values
                    valid_numeric = df[col].apply(lambda x: isinstance(x, (int, float)) and not pd.isna(x))
                    if valid_numeric.sum() > len(df) * 0.8:  # If 80% are already valid numbers
                        continue  # Skip recalculation

                    # Only try to calculate if we find quantity and price columns
                    qty_col = None
                    price_col = None

                    for other_col in df.columns:
                        other_lower = str(other_col).lower()
                        if any(kw in other_lower for kw in ['qty', 'quantity', 'area', 'sqft', 'sft']):
                            qty_col = other_col
                        elif any(kw in other_lower for kw in ['price', 'rate', 'mrp', 'cost', 'unit']):
                            price_col = other_col

                    # Calculate totals only if both columns found and current column has issues
                    if qty_col and price_col:
                        calculated_totals = []
                        for _, row in df.iterrows():
                            qty_val = self.extract_numeric_value(row[qty_col])
                            price_val = self.extract_numeric_value(row[price_col])

                            if qty_val is not None and price_val is not None:
                                calculated_totals.append(qty_val * price_val)
                            else:
                                # Preserve existing value if valid
                                existing = self.extract_numeric_value(row[col])
                                calculated_totals.append(existing if existing is not None else 0)

                        df[col] = calculated_totals

        except Exception as e:
            print(f"Error in total calculation: {str(e)}")

        return df

    def preserve_column_order(self):
        if self.df is not None and not self.df.empty:
            self.original_column_order = list(self.df.columns)

    def analyze_excel_structure(self, file_path):
        try:
            wb = load_workbook(file_path, data_only=True)  # data_only=True evaluates formulas
            ws = wb.active

            data_rows = []
            for row in ws.iter_rows(values_only=True):
                data_rows.append(list(row) if row else [])

            data_rows = [row for row in data_rows if any(cell for cell in row if cell is not None and str(cell).strip())]

            if not data_rows:
                return None, {}, []

            header_info, separated_headers, data_start_row = self.detect_excel_structure(data_rows)

            if data_start_row < len(data_rows) and 'column_headers' in header_info:
                headers = header_info['column_headers']['headers']
                data_rows_only = data_rows[data_start_row:]

                clean_data = []
                max_cols = len(headers)

                for row in data_rows_only:
                    if any(cell for cell in row if cell is not None and str(cell).strip()):
                        if len(row) < max_cols:
                            row.extend([None] * (max_cols - len(row)))
                        elif len(row) > max_cols:
                            row = row[:max_cols]
                        clean_data.append(row)

                if clean_data:
                    df = pd.DataFrame(clean_data, columns=headers)
                    df = df.dropna(how='all')
                    df = self.clean_and_validate_dataframe(df)
                    return df, header_info, separated_headers

            return None, header_info, separated_headers

        except Exception as e:
            return None, {}, []

    def detect_excel_structure(self, data_rows):
        separated_headers = []
        header_info = {}
        data_start_row = 0

        patterns = {
            'serial': [r'^s\.?no\.?', r'^sr\.?no\.?', r'^serial', r'^#', r'^no\.?'],
            'description': [r'^desc', r'^item', r'^product', r'^particular', r'^specification'],
            'quantity': [r'^qty', r'^quantity', r'^area', r'^unit'],
            'price': [r'^price', r'^cost', r'^rate', r'^amount', r'^total', r'^rs', r'^inr']
        }

        for i, row in enumerate(data_rows):
            if self.is_excel_section_header(row):
                section_name = str(row[0]).strip()
                separated_headers.append({
                    'type': 'section_header',
                    'content': section_name,
                    'row_index': i,
                    'original_row': row
                })
                header_info[f'section_{i}'] = {
                    'type': 'section_header',
                    'name': section_name,
                    'row_index': i
                }

            elif self.is_excel_header_row(row, patterns):
                clean_headers = []
                for cell in row:
                    if cell is not None and str(cell).strip():
                        clean_headers.append(str(cell).strip())
                    else:
                        clean_headers.append("")

                separated_headers.append({
                    'type': 'column_header',
                    'content': clean_headers,
                    'row_index': i,
                    'original_row': row
                })

                header_info['column_headers'] = {
                    'headers': clean_headers,
                    'row_index': i
                }

                data_start_row = i + 1
                break

            elif self.is_excel_data_row(row):
                if i > 0:
                    prev_row = data_rows[i-1]
                    clean_headers = []
                    for cell in prev_row:
                        if cell is not None and str(cell).strip():
                            clean_headers.append(str(cell).strip())
                        else:
                            clean_headers.append(f"Column_{len(clean_headers)}")

                    header_info['column_headers'] = {
                        'headers': clean_headers,
                        'row_index': i-1
                    }

                data_start_row = i
                break
            else:
                max_cols = len(row)
                clean_headers = [f"Column_{j}" for j in range(max_cols)]
                header_info['column_headers'] = {
                    'headers': clean_headers,
                    'row_index': -1
                }
                data_start_row = 0
                break

        return header_info, separated_headers, data_start_row

    def is_excel_section_header(self, row):
        if not row:
            return False

        first_cell = str(row[0]).strip() if row[0] is not None else ""
        if not first_cell or len(first_cell) < 3:
            return False

        non_empty = len([cell for cell in row if cell is not None and str(cell).strip()])
        return non_empty <= 2 and not self.is_excel_data_row(row)

    def is_excel_header_row(self, row, patterns):
        if not row:
            return False

        text_cells = [str(cell).lower().strip() for cell in row if cell is not None and str(cell).strip()]
        if len(text_cells) < 2:
            return False

        header_matches = 0
        for cell_text in text_cells:
            clean_text = re.sub(r'[^\w]', '', cell_text)
            for category, pattern_list in patterns.items():
                for pattern in pattern_list:
                    if re.match(pattern, clean_text):
                        header_matches += 1
                        break

        return header_matches >= 3

    def is_excel_data_row(self, row):
        if not row or len([cell for cell in row if cell is not None and str(cell).strip()]) < 2:
            return False

        numeric_count = 0
        for cell in row:
            if cell is not None:
                try:
                    float(str(cell))
                    numeric_count += 1
                except (ValueError, TypeError):
                    pass

        return numeric_count >= 2

    def update_vendor_dropdown(self, event=None):
        try:
            if self.db is None:
                return

            collection = self.db["te1"]
            vendors = collection.distinct("vendor_name")
            vendors = [v for v in vendors if v]
            self.vendor_combo['values'] = sorted(vendors)

        except Exception as e:
            print(f"Error updating vendor dropdown: {e}")

    def clear_dynamic_frame(self):
        for widget in self.dynamic_frame.winfo_children():
            widget.destroy()
        self.tree_image_data = {}


if __name__ == "__main__":
    root = tk.Tk()
    app = EnhancedVendorApp(root)
    root.mainloop()
