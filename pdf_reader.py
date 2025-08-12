import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from pymongo import MongoClient
import pdfplumber
import fitz  # PyMuPDF
import re
from datetime import datetime
import os
from io import BytesIO
from collections import defaultdict
import unicodedata
import regex
import re
class EnhancedVendorAppWithAdvancedOCR:
    def __init__(self, root):
        self.root = root
        self.root.title("Enhanced Vendor Master Label Uploader")
        self.root.geometry("1400x900")
        self.root.config(bg="#fff8e1")

        # Vendor name
        self.vendor_name = tk.StringVar()
        self.df = None
        self.file_type = None
        self.file_path = None
        
        # Enhanced header mapping from test_prac.py
        self.HEADER_MAP = {
            # Serial number
            "sr": "Serial Number", "no": "Serial Number", "item no": "Serial Number", 
            "sno": "Serial Number", "item number": "Serial Number", "item": "Serial Number", 
            "serial": "Serial Number", "serial no": "Serial Number", "sl no": "Serial Number", 
            "sr no": "Serial Number",
            
            # Description
            "desc": "Description", "spec": "Description", "particular": "Description", 
            "particulars": "Description", "product": "Description", "specification": "Description",
            "details": "Description", "product description": "Description", 
            "item description": "Description", "description": "Description",
            
            # Model
            "model": "Model", "code": "Model", "model code": "Model", "product code": "Model", 
            "item code": "Model", "sku": "Model", "model no": "Model", "product id": "Model",
            "part no": "Model", "article": "Model", "product number": "Model",
            
            # Quantity
            "qty": "Quantity", "qty.": "Quantity", "quantity": "Quantity", "units": "Quantity",
            "unit count": "Quantity", "number": "Quantity", "count": "Quantity", 
            "total qty": "Quantity",
            
            # Rate
            "rate": "Rate", "price": "Rate", "unit price": "Rate", "cost": "Rate", 
            "unit cost": "Rate", "selling price": "Rate", "price per unit": "Rate",
            
            # Amount
            "amount": "Amount", "total": "Amount", "value": "Amount", "net amount": "Amount",
            "subtotal": "Amount", "line total": "Amount", "item total": "Amount",
            
            # Unit
            "unit": "Unit", "uom": "Unit", "measure": "Unit", "unit of measure": "Unit",
            
            # HSN
            "hsn": "HSN", "hsn code": "HSN", "sac": "HSN", "sac code": "HSN", 
            "tax code": "HSN", "gst code": "HSN", "hsn/sac code": "HSN",
            
            # GST
            "gst": "GST", "gst rate": "GST", "tax": "GST", "tax rate": "GST", 
            "gst amount": "GST", "tax amount": "GST", "vat": "GST",
            
            # Additional fields
            "make": "Make", "discount": "Discount", "discount rate": "Discount",
            "discounted rate": "Discounted Rate", "comments": "Comments",
        }
        
        # Master labels (prioritized columns)
        self.master_labels = ["Serial Number", "Description", "Quantity", "Rate", "Amount"]
        
        # Create comprehensive list of common headers
        self.COMMON_HEADERS = list(set(self.HEADER_MAP.keys()).union(set(self.HEADER_MAP.values())))
        
        # Vendor details
        self.vendor_details = {
            "Vendor Name": "",
            "Phone": "",
            "Address": "",
            "Date": ""
        }
        
        # Initialize MongoDB
        try:
            self.client = MongoClient("mongodb://localhost:27017/")
            self.db = self.client["check"]
            self.client.server_info()
        except Exception as e:
            messagebox.showerror("Database Error", f"Could not connect to MongoDB:\n{str(e)}")
            self.client = None
            self.db = None

        self.create_header()
        self.create_main_controls()
        self.create_dynamic_frame()
        self.update_vendor_dropdown()

    def create_header(self):
        """Create header with title"""
        header_frame = tk.Frame(self.root, bg="#fbc02d", pady=10)
        header_frame.pack(fill=tk.X)
        
        tk.Label(header_frame, text="Enhanced Vendor Master Label Mapper", 
                font=("Helvetica", 18, "bold"), bg="#fbc02d", fg="white").pack(side=tk.LEFT, padx=20)
        
        # Refresh button
        self.refresh_btn = tk.Button(header_frame, text="🔄 Full Refresh", font=("Arial", 12, "bold"), 
                                   bg="#4caf50", fg="white", command=self.refresh_application)
        self.refresh_btn.pack(side=tk.RIGHT, padx=20)

    def create_main_controls(self):
        """Create vendor name input and main buttons"""
        vendor_frame = tk.Frame(self.root, bg="#fff8e1")
        vendor_frame.pack(pady=10)
        
        controls_container = tk.Frame(vendor_frame, bg="#fff8e1")
        controls_container.pack()
        
        tk.Label(controls_container, text="Vendor Name:", font=("Arial", 12), bg="#fff8e1").pack(side=tk.LEFT, padx=(0, 10))
        
        self.vendor_combo = ttk.Combobox(controls_container, textvariable=self.vendor_name, font=("Arial", 12), width=28)
        self.vendor_combo.pack(side=tk.LEFT, padx=10)
        self.vendor_combo.bind('<Button-1>', self.update_vendor_dropdown)
        self.vendor_combo.bind('<FocusIn>', self.update_vendor_dropdown)
        
        tk.Button(controls_container, text="Upload PDF", font=("Arial", 11), bg="#ff9800", fg="white", command=self.upload_file).pack(side=tk.LEFT, padx=10)
        tk.Button(controls_container, text="View Data", font=("Arial", 11), bg="#009688", fg="white", command=self.display_data_from_db).pack(side=tk.LEFT, padx=10)

    def create_dynamic_frame(self):
        """Create the main dynamic content frame"""
        self.dynamic_frame = tk.Frame(self.root, bg="#fffde7")
        self.dynamic_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    # Enhanced PDF processing methods from test_prac.py
    def clean_header_cell(self, cell):
        """Improved header cleaning with better handling"""
        if cell is None:
            return ""
        cell = str(cell).strip().replace('\n', ' ').replace('\r', ' ')
        # More conservative cleaning - preserve important characters
        cell_clean = re.sub(r'[^\w\s.%/()-]', '', cell.lower())
        cell_clean = ' '.join(cell_clean.split())  # Remove extra spaces
        return cell_clean

    def is_likely_header(self, cell):
        """Enhanced header detection with better matching"""
        cell_clean = self.clean_header_cell(cell)
        if not cell_clean:
            return False
        
        # Direct matches first
        if cell_clean in self.COMMON_HEADERS:
            return True
            
        # Check for partial matches
        for hdr in self.COMMON_HEADERS:
            if len(cell_clean) >= 2 and len(hdr) >= 2:
                # Allow partial matches for longer headers
                if (cell_clean in hdr and len(cell_clean) >= len(hdr) * 0.6) or \
                   (hdr in cell_clean and len(hdr) >= len(cell_clean) * 0.6):
                    return True
        
        # Check for common business table headers that might not be in our list
        business_headers = ['name', 'type', 'area', 'location', 'floor', 'opening', 'width', 'height']
        if cell_clean in business_headers:
            return True
            
        return False

    def map_common_headers(self, header):
        """Enhanced header mapping with better matching"""
        standardized = []
        
        for h in header:
            found = False
            clean_h = self.clean_header_cell(h)
            if not clean_h:
                standardized.append("")
                continue

            # Try exact match first
            if clean_h in self.HEADER_MAP:
                standardized.append(self.HEADER_MAP[clean_h])
                found = True
            else:
                # Try partial matches for longer keys first
                sorted_keys = sorted(self.HEADER_MAP.keys(), key=len, reverse=True)
                for key in sorted_keys:
                    if key in clean_h or clean_h in key:
                        standardized.append(self.HEADER_MAP[key])
                        found = True
                        break
                    
            if not found:
                standardized.append(clean_h)
                
        return standardized

    def promote_header_if_possible(self, row, fallback_header):
        """Enhanced header promotion with better logic"""
        header = []
        
        for i, cell in enumerate(row):
            cell_content = str(cell).strip() if cell is not None else ""
            
            if not cell_content or "unnamed" in cell_content.lower():
                # Use fallback but check if it's a known header
                fallback = fallback_header[i] if i < len(fallback_header) else f"col{i+1}"
                header.append(self.clean_header_cell(fallback))
            else:
                cleaned = self.clean_header_cell(cell)
                header.append(cleaned)
        
        # Map to common headers
        header = self.map_common_headers(header)
        
        # Ensure unique headers
        seen = {}
        new_header = []
        for h in header:
            if h not in seen:
                seen[h] = 0
                new_header.append(h)
            else:
                seen[h] += 1
                new_header.append(f"{h}_{seen[h]}")
        return new_header

    def pad_row(self, row, length):
        """Pad row with empty strings to specified length"""
        return row + [''] * (length - len(row)) if len(row) < length else row[:length]

    def valid_data_row(self, row):
        """Enhanced data row validation"""
        if not row:
            return False
            
        # Count non-empty cells
        non_empty = sum(1 for cell in row if str(cell).strip())
        
        # At least 2 non-empty cells for a valid row
        if non_empty < 2:
            return False
            
        # Check if it's likely a header row that slipped through
        text_content = ' '.join(str(cell) for cell in row).lower()
        if any(word in text_content for word in ['total', 'subtotal', 'grand total', 'amount']):
            # Could be a summary row, check if it has numeric data
            has_numbers = any(re.search(r'\d+', str(cell)) for cell in row)
            return has_numbers
            
        return True

    def extract_tables_with_pdfplumber_enhanced(self, file_path):
        """Enhanced table extraction with better handling"""
        tables_raw = []
        
        with open(file_path, 'rb') as f:
            pdf_bytes = f.read()
            
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                # Try different table extraction settings
                table_settings = [
                    {},  # Default settings
                    {"vertical_strategy": "lines", "horizontal_strategy": "lines"},
                    {"vertical_strategy": "text", "horizontal_strategy": "text"},
                ]
                
                tables_found = []
                for settings in table_settings:
                    try:
                        tables = page.extract_tables(table_settings=settings)
                        if tables:
                            tables_found = tables
                            break
                    except:
                        continue
                
                if not tables_found:
                    continue
                    
                for table_idx, table in enumerate(tables_found, start=1):
                    if not table or len(table) < 2:  # Need at least header + 1 data row
                        continue
                        
                    max_cols = max(len(r) for r in table)
                    if max_cols < 2:  # Need at least 2 columns
                        continue
                    
                    # Clean and process the table
                    processed_table = []
                    for row in table:
                        cleaned_row = []
                        for cell in row:
                            if cell is None:
                                cleaned_row.append("")
                            else:
                                # Clean cell content
                                cell_str = str(cell).strip()
                                # Remove excessive whitespace but preserve structure
                                cell_str = re.sub(r'\s+', ' ', cell_str)
                                cleaned_row.append(cell_str)
                        processed_table.append(self.pad_row(cleaned_row, max_cols))
                    
                    if len(processed_table) < 2:
                        continue
                    
                    # Find header row - look for row with most likely headers
                    header_scores = []
                    for idx, row in enumerate(processed_table[:3]):  # Check first 3 rows
                        score = sum(1 for cell in row if self.is_likely_header(cell))
                        header_scores.append((idx, score))
                    
                    # Select row with highest header score, or use first row as fallback
                    header_scores.sort(key=lambda x: x[1], reverse=True)
                    header_row_idx = header_scores[0][0] if header_scores[0][1] > 0 else 0
                    
                    # Extract header and data
                    fallback_header = [f"col{i+1}" for i in range(max_cols)]
                    header_candidate = processed_table[header_row_idx]
                    final_header = self.promote_header_if_possible(header_candidate, fallback_header)
                    
                    # Get data rows (skip header and any rows above it)
                    data_rows = []
                    for row in processed_table[header_row_idx + 1:]:
                        padded_row = self.pad_row(row, len(final_header))
                        if self.valid_data_row(padded_row):
                            data_rows.append(padded_row)
                    
                    if data_rows:  # Only add if we have data rows
                        tables_raw.append({
                            "page": page_num,
                            "table_index": table_idx,
                            "header": final_header,
                            "data_rows": data_rows,
                            "col_count": len(final_header)
                        })
        return tables_raw

    def remove_empty_columns(self, header, data_rows):
        """Remove completely empty columns"""
        if not data_rows:
            return header, data_rows
            
        to_remove = []
        for col_idx in range(len(header)):
            all_empty = True
            for row in data_rows:
                if col_idx < len(row) and str(row[col_idx]).strip():
                    all_empty = False
                    break
            if all_empty:
                to_remove.append(col_idx)
        
        # Build new header and cleaned rows
        new_header = [col for idx, col in enumerate(header) if idx not in to_remove]
        new_data_rows = []
        for row in data_rows:
            new_row = [cell for idx, cell in enumerate(row) if idx not in to_remove]
            new_data_rows.append(new_row)
            
        return new_header, new_data_rows

    def merge_tables_by_col_count(self, tables_raw):
        """Enhanced table merging logic"""
        if not tables_raw:
            return {}
            
        # Group by similar column count (allow some flexibility)
        groups = defaultdict(list)
        for tbl in tables_raw:
            col_count = tbl["col_count"]
            # Find if there's a similar column count group
            matched = False
            for existing_count in groups.keys():
                if abs(existing_count - col_count) <= 1:  # Allow ±1 column difference
                    groups[existing_count].append(tbl)
                    matched = True
                    break
            if not matched:
                groups[col_count].append(tbl)

        merged_tables = {}
        for col_count, tbls in groups.items():
            if not tbls:
                continue
                
            # Use the header from the table with most columns
            best_table = max(tbls, key=lambda x: len(x["header"]))
            header = best_table["header"]
            
            merged_rows = []
            for tbl in tbls:
                for row in tbl["data_rows"]:
                    # Pad or trim row to match header length
                    padded_row = self.pad_row(row, len(header))
                    merged_rows.append(padded_row)
                    
            pages = sorted(set(tbl["page"] for tbl in tbls))
            
            # Remove empty columns
            clean_header, clean_data_rows = self.remove_empty_columns(header, merged_rows)
            
            if clean_header and clean_data_rows:  # Only include if we have both
                merged_tables[len(clean_header)] = {
                    "header": clean_header,
                    "data_rows": clean_data_rows,
                    "pages": pages,
                    "source_tables": [(tbl["page"], tbl["table_index"]) for tbl in tbls]
                }
        return merged_tables




    def extract_vendor_details(self, text):
    

    # Normalize text for accented letters and hidden spaces
        text = unicodedata.normalize('NFKC', text)
        text = text.replace("\xa0", " ")
        text = re.sub(r"[ \t]+", " ", text)
        text = re.sub(r"\n{2,}", "\n", text)

        details = {
        "Vendor Name": "",
        "GST Number": "",
        "Phone": "",
        "Address": "",
        "Date": ""
    }

    # ------- Vendor name patterns -------
        name_patterns = [
        r"^([\p{Lu}][\p{Lu}\s&.'’\-]{2,})",  # Unicode uppercase
        r"vendor\s*[:]?\s*(.+)",
        r"supplier\s*[:]?\s*(.+)",
        r"company\s*[:]?\s*(.+)",
        r"^(.+?)\n"
    ]

    # Extract Vendor Name
        for pattern in name_patterns:
            match = regex.search(pattern, text, flags=regex.MULTILINE)
            if match:
                name = match.group(1).strip()
                name = re.sub(r"\s{2,}", " ", name)
                details["Vendor Name"] = name
            break

    # Fallback: first ALL-CAPS style line
        if not details["Vendor Name"]:
            for line in text.splitlines():
                line = line.strip()
                if regex.match(r"^[\p{Lu}0-9&.,'’\- ]{3,}$", line):
                    details["Vendor Name"] = line
                break

    # ------- GST Number -------
        gst_pattern = r"\b\d{2}[A-Z]{5}\d{4}[A-Z]{1}[A-Z0-9]{1}Z[A-Z0-9]{1}\b"
        match = re.search(gst_pattern, text)
        if match:
            details["GST Number"] = match.group(0)

    # ------- Phone -------
        phone_patterns = [
        r"\b\d{3}[-.\s]?\d{3}[-.\s]?\d{4}\b",
        r"\b\d{2}[-.\s]?\d{8}\b",
        r"\b\d{4}[-.\s]?\d{6,7}\b"
    ]
        for pattern in phone_patterns:
            match = re.search(pattern, text)
            if match:
                details["Phone"] = match.group(0).strip()
            break

    # ------- Date -------
        date_patterns = [
        r"\b\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\b",
        r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]* \d{1,2}, \d{4}\b"
    ]
        for pattern in date_patterns:
            match = re.search(pattern, text)
            if match:
                details["Date"] = match.group(0).strip()
            break

        return details




    def extract_text_with_pymupdf(self, file_path):
        """Text extraction for vendor details"""
        with open(file_path, 'rb') as f:
            pdf_bytes = f.read()
            
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pages_text = []
        for i, page in enumerate(doc, start=1):
            text = page.get_text("text")
            pages_text.append(text)
        doc.close()
        return "\n".join(pages_text)

    def process_pdf_enhanced(self, file_path):
        """Enhanced PDF processing combining both approaches"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_path)
            vendor_details = self.extract_vendor_details(full_text)
            
            # Extract tables with enhanced logic
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_path)
            
            if not tables_raw:
                return pd.DataFrame(), vendor_details
            
            # Merge and process tables
            merged_tables = self.merge_tables_by_col_count(tables_raw)
            
            if not merged_tables:
                return pd.DataFrame(), vendor_details
            
            # Get the best table (most columns or most data)
            best_table_key = max(merged_tables.keys(), 
                                key=lambda k: len(merged_tables[k]["data_rows"]))
            best_table = merged_tables[best_table_key]
            
            # Create DataFrame
            df = pd.DataFrame(best_table["data_rows"], columns=best_table["header"])
            
            # Clean numeric columns
            numeric_columns = ["quantity", "rate", "amount", "total", "price", "cost"]
            for col in df.columns:
                col_lower = col.lower()
                if any(num_col in col_lower for num_col in numeric_columns):
                    # Clean numeric data
                    df[col] = df[col].astype(str).apply(lambda x: re.sub(r'[^\d.-]', '', x) if x else '')
                    # Convert to numeric, keeping original if conversion fails
                    try:
                        numeric_series = pd.to_numeric(df[col], errors='coerce')
                        # Only replace if we don't lose too much data
                        if numeric_series.notna().sum() >= len(df) * 0.5:
                            df[col] = numeric_series
                    except:
                        pass
            return df, vendor_details
            
        except Exception as e:
            messagebox.showerror("PDF Processing Error", f"Could not process PDF:\n{e}")
            return pd.DataFrame(), {}

    def refresh_application(self):
        """Refresh the entire application state"""
        try:
            self.df = None
            self.file_type = None
            self.file_path = None
            self.vendor_details = {
                "Vendor Name": "",
                "Phone": "",
                "Address": "",
                "Date": ""
            }
            self.clear_dynamic_frame()
            self.update_vendor_dropdown()
            self.show_refresh_success_message()
        except Exception as e:
            messagebox.showerror("Refresh Error", f"Error during refresh: {str(e)}")

    def show_enhanced_mapping_ui(self):
        """Show extracted data with vendor details"""
        self.clear_dynamic_frame()
        
        # Create scrollable container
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
        
        # Vendor details frame
        vendor_frame = tk.LabelFrame(main_scrollable_frame, text="🏢 Vendor Details", 
                                 font=("Arial", 12, "bold"), bg="#fffde7", fg="#f57c00", padx=10, pady=10)
        vendor_frame.pack(fill="x", padx=5, pady=10)
        
        # Display vendor details
        details_text = ""
        for key, value in self.vendor_details.items():
            if value:
                details_text += f"• {key}: {value}\n"
        
        if not details_text:
            details_text = "⚠️ No vendor details extracted"
            
        tk.Label(vendor_frame, text=details_text, font=("Arial", 11), 
                bg="#fffde7", justify="left").pack(anchor="w", padx=10, pady=5)
        
        # Data frame
        data_frame = tk.LabelFrame(main_scrollable_frame, text="📊 Enhanced Extracted Table Data", 
                                 font=("Arial", 12, "bold"), bg="#fffde7", fg="#f57c00", padx=10, pady=10)
        data_frame.pack(fill="both", expand=True, padx=5, pady=10)
        
        if self.df is not None and not self.df.empty:
            # Summary
            summary_text = f"✅ Found {len(self.df)} structured table rows with enhanced processing"
            tk.Label(data_frame, text=summary_text, font=("Arial", 11, "bold"), 
                    bg="#fffde7", fg="#4caf50").pack(pady=5)
            
            # Data preview
            preview_frame = tk.Frame(data_frame, bg="#fffde7")
            preview_frame.pack(fill="both", expand=True, pady=10)
            
            # Create treeview
            columns = list(self.df.columns)
            tree = ttk.Treeview(preview_frame, columns=columns, show='headings', height=15)
            
            # Configure columns
            for col in columns:
                tree.heading(col, text=col)
                if 'description' in col.lower():
                    tree.column(col, width=300)
                else:
                    tree.column(col, width=120)
            
            # Add scrollbars
            v_scrollbar = ttk.Scrollbar(preview_frame, orient=tk.VERTICAL, command=tree.yview)
            h_scrollbar = ttk.Scrollbar(preview_frame, orient=tk.HORIZONTAL, command=tree.xview)
            tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
            
            # Pack elements
            tree.grid(row=0, column=0, sticky='nsew')
            v_scrollbar.grid(row=0, column=1, sticky='ns')
            h_scrollbar.grid(row=1, column=0, sticky='ew')
            
            preview_frame.grid_rowconfigure(0, weight=1)
            preview_frame.grid_columnconfigure(0, weight=1)
            
            # Populate data
            for index, row in self.df.iterrows():
                values = []
                for col in columns:
                    value = str(row[col]) if pd.notna(row[col]) else ""
                    if len(value) > 50:  # Truncate long values
                        value = value[:47] + "..."
                    values.append(value)
                tree.insert('', 'end', values=values)
        else:
            tk.Label(data_frame, text="⚠️ No table data extracted", 
                    font=("Arial", 11), bg="#fffde7").pack(pady=20)
        
        # Action buttons
        button_frame = tk.Frame(main_scrollable_frame, bg="#fffde7")
        button_frame.pack(pady=15)
        
        if self.df is not None and not self.df.empty:
            tk.Button(button_frame, text="💾 Save Data", font=("Arial", 12, "bold"), 
                     bg="#4caf50", fg="white", command=self.save_structured_data).pack(side=tk.LEFT, padx=10)
            
            tk.Button(button_frame, text="📤 Export to Excel", font=("Arial", 11), 
                     bg="#ff9800", fg="white", command=self.export_structured_data).pack(side=tk.LEFT, padx=10)

    def save_structured_data(self):
        """Save structured data to database"""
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

        try:
            collection = self.db["te1"]
            
            records = self.df.to_dict('records')
            for record in records:
                record['vendor_name'] = vendor
                record['file_path'] = self.file_path
            
            collection.insert_many(records)
            
            success_message = f"""
            ✅ Data successfully saved to MongoDB with enhanced processing!
            
            📊 Vendor: {vendor}
            📋 Records: {len(records)}
            🗂️ Collection: te1
            🔧 Method: Enhanced Extraction
            """
            
            messagebox.showinfo("Success", success_message)
            
            self.update_vendor_dropdown()
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data:\n{e}")

    def export_structured_data(self):
        """Export data to Excel"""
        if self.df is None or self.df.empty:
            messagebox.showerror("Error", "No data to export")
            return
        
        try:
            vendor = self.vendor_name.get().strip() or "Unknown"
            filename = f"{vendor}_enhanced_data_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile=filename
            )
            
            if file_path:
                self.df.to_excel(file_path, index=False)
                messagebox.showinfo("Success", f"✅ Enhanced data exported to:\n{file_path}")
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to export data:\n{e}")

    def update_vendor_dropdown(self, event=None):
        """Update vendor dropdown with existing vendors"""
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
        """Clear dynamic frame content"""
        for widget in self.dynamic_frame.winfo_children():
            widget.destroy()

    def upload_file(self):
        """Upload and process PDF file with enhanced extraction"""
        if self.db is None:
            messagebox.showerror("Database Error", "No database connection available.")
            return
            
        file_path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if not file_path:
            return
            
        vendor = self.vendor_name.get().strip()
        if not vendor:
            messagebox.showerror("Error", "Please enter a vendor name first")
            return

        try:
            self.file_path = file_path
            
            # Show processing message
            processing_window = tk.Toplevel(self.root)
            processing_window.title("Processing PDF")
            processing_window.geometry("300x100")
            processing_window.transient(self.root)
            processing_window.grab_set()
            
            tk.Label(processing_window, text="🔄 Processing PDF with enhanced extraction...", 
                    font=("Arial", 12)).pack(pady=30)
            
            self.root.update()
            
            # Process with enhanced method
            self.df, self.vendor_details = self.process_pdf_enhanced(file_path)
            
            processing_window.destroy()
            
            if self.df is None or self.df.empty:
                messagebox.showwarning("No Data", "No table data found in PDF file with enhanced processing")
                return
                
            self.show_enhanced_mapping_ui()
            
        except Exception as e:
            try:
                processing_window.destroy()
            except:
                pass
            messagebox.showerror("Upload Failed", str(e))

    def display_data_from_db(self):
        """Display saved data from database"""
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

            self.create_data_display(records, vendor)
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to fetch data:\n{e}")

    def create_data_display(self, records, vendor):
        """Create display for data from database"""
        # Create main container
        data_container = tk.Frame(self.dynamic_frame, bg="#fff8e1")
        data_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Header
        header_frame = tk.Frame(data_container, bg="#2196f3", pady=10)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        enhanced_count = sum(1 for r in records if r.get('processing_method') == 'enhanced_extraction')
        header_text = f"📊 Vendor Data: {vendor} ({len(records)} records"
        if enhanced_count > 0:
            header_text += f" • {enhanced_count} enhanced"
            
        tk.Label(header_frame, text=header_text, 
                font=("Arial", 16, "bold"), bg="#2196f3", fg="white").pack()
        
        # Control buttons
        controls_frame = tk.Frame(header_frame, bg="#2196f3")
        controls_frame.pack(fill=tk.X, padx=10, pady=(10, 0))
        
        tk.Button(controls_frame, text="🔄 Refresh", font=("Arial", 10), 
                 bg="white", fg="#2196f3", command=self.display_data_from_db).pack(side=tk.LEFT, padx=5)
        tk.Button(controls_frame, text="📤 Upload New", font=("Arial", 10), 
                 bg="white", fg="#2196f3", command=self.upload_file).pack(side=tk.LEFT, padx=5)
        
        # Create data table
        self.create_data_table(records, data_container)

    def create_data_table(self, records, container):
        """Create table for data display"""
        # Table container
        table_frame = tk.Frame(container, bg="#fff8e1", relief=tk.RIDGE, bd=2)
        table_frame.pack(fill=tk.BOTH, expand=True)
        
        # Determine columns based on available data
        all_columns = set()
        for record in records:
            all_columns.update(record.keys())
        
        # Priority columns to show first
        priority_cols = ['Serial Number', 'Description', 'Quantity', 'Rate', 'Amount']
        other_cols = ['source_page', 'extraction_date', 'processing_method']
        
        display_columns = []
        for col in priority_cols:
            if col in all_columns:
                display_columns.append(col)
        
        for col in other_cols:
            if col in all_columns:
                display_columns.append(col)
        
        # Add any remaining columns
        for col in sorted(all_columns):
            if col not in display_columns and col not in ['_id', 'vendor_name', 'file_path']:
                display_columns.append(col)
        
        # Create treeview
        tree = ttk.Treeview(table_frame, columns=display_columns, show='headings', height=20)
        
        # Configure columns
        for col in display_columns:
            tree.heading(col, text=col)
            if 'description' in col.lower():
                tree.column(col, width=350)
            elif col in ['extraction_date', 'processing_method']:
                tree.column(col, width=150)
            else:
                tree.column(col, width=100)
        
        # Add scrollbars
        v_scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=tree.yview)
        h_scrollbar = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # Pack elements
        tree.grid(row=0, column=0, sticky='nsew')
        v_scrollbar.grid(row=0, column=1, sticky='ns')
        h_scrollbar.grid(row=1, column=0, sticky='ew')
        
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)
        
        # Populate data
        for record in records:
            values = []
            for col in display_columns:
                value = record.get(col, '')
                if isinstance(value, datetime):
                    value = value.strftime('%Y-%m-%d %H:%M')
                elif col.lower() == 'description' and len(str(value)) > 80:
                    value = str(value)[:77] + '...'
                values.append(str(value))
            tree.insert('', 'end', values=values)

    def show_no_data_message(self, vendor):
        """Show no data found message"""
        no_data_frame = tk.Frame(self.dynamic_frame, bg="#fff8e1")
        no_data_frame.pack(fill="both", expand=True, padx=20, pady=50)
        
        tk.Label(no_data_frame, text=f"No data found for vendor '{vendor}'", 
                 font=("Arial", 14), bg="#fff8e1").pack(pady=20)
        
        # Add refresh options
        refresh_frame = tk.Frame(no_data_frame, bg="#fff8e1")
        refresh_frame.pack(pady=10)
        
        tk.Button(refresh_frame, text="🔄 Refresh Data", font=("Arial", 12), 
                 bg="#2196f3", fg="white", command=self.display_data_from_db).pack(side=tk.LEFT, padx=5)
        tk.Button(refresh_frame, text="📤 Upload New File", font=("Arial", 12), 
                 bg="#4caf50", fg="white", command=self.upload_file).pack(side=tk.LEFT, padx=5)

    def show_refresh_success_message(self):
        """Show refresh success message"""
        self.clear_dynamic_frame()
        
        success_frame = tk.Frame(self.dynamic_frame, bg="#dff0d8", relief=tk.RIDGE, bd=2)
        success_frame.pack(fill="x", padx=20, pady=50)
        
        tk.Label(success_frame, text="🔄 Enhanced Application Refreshed", 
                font=("Arial", 16, "bold"), bg="#dff0d8", fg="#3c763d").pack(pady=15)
        
        status_text = """
        ✅ Ready to process vendor documents with enhanced extraction
        📊 Enhanced Extracts: All table columns with smart header mapping
        🧠 Features: Advanced header detection, table merging, data cleaning
        📄 Supports: PDF files with complex table structures
        🗃️ Stores data in MongoDB: check.te1
        """
            
        tk.Label(success_frame, text=status_text, 
                font=("Arial", 12), bg="#dff0d8", fg="#3c763d").pack(pady=5)


if __name__ == "__main__":
    root = tk.Tk()
    app = EnhancedVendorAppWithAdvancedOCR(root)
    root.mainloop()