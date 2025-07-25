import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from pymongo import MongoClient
import pdfplumber
import base64
import os
import re
from io import BytesIO
from PIL import Image, ImageTk
from openpyxl import load_workbook
import json
from datetime import datetime
import fitz  # PyMuPDF for better image extraction - ADD THIS IMPORT


class EnhancedVendorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Enhanced Vendor Master Label Uploader")
        self.root.geometry("1400x900")
        self.root.config(bg="#fff8e1")

        # Vendor name instead of database name
        self.vendor_name = tk.StringVar()
        self.df = None
        self.silent_mode = False 
        self.mapping_vars = {}
        self.visibility_vars = {}
        self.master_labels = ["Name", "Email", "Phone", "Address", "Product", "Date", "Price", "Category", "ID", "Image", "Serial Number"]
        self.file_type = None
        self.file_path = None
        self.image_counter_prefix = 'a'
        self.image_counter = 1
        self.tree_image_data = {}
        self.attribute_visibility = {}
        self.visible_attributes = []
        
        # FIXED: Store original column order from PDF
        self.original_column_order = []
        
        # New attributes for enhanced Excel processing
        self.header_info = {}
        self.separated_headers = []
        self.data_start_row = 0
        
        # New attributes for enhanced PDF processing
        self.vendor_details = {}
        self.product_tables = []
        self.selected_table_index = 0
        self.all_extracted_tables = []
        
        # Enhanced PDF processing attributes - INCREASED PAGE LIMIT
        self.pdf_raw_text = ""
        self.pdf_page_texts = []
        self.enhanced_table_detection = True
        self.max_pdf_pages = 50  # Increased from default to process up to 50 pages

        # NEW: PDF Image and Multi-Page attributes
        self.pdf_images = {}  # Store extracted images by page
        self.selected_pages = []  # Pages selected for processing
        self.all_pages_option = tk.BooleanVar(value=True)  # Process all pages by default
        self.page_selection_vars = {}  # Page selection checkboxes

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
        """Create header with title and refresh button"""
        header_frame = tk.Frame(self.root, bg="#fbc02d", pady=10)
        header_frame.pack(fill=tk.X)
        
        # Title
        tk.Label(header_frame, text="Enhanced Vendor Master Label Mapper", 
                font=("Helvetica", 18, "bold"), bg="#fbc02d", fg="white").pack(side=tk.LEFT, padx=20)
        
        # Refresh button (always visible)
        self.refresh_btn = tk.Button(header_frame, text="🔄 Full Refresh", font=("Arial", 12, "bold"), 
                                   bg="#4caf50", fg="white", command=self.refresh_application)
        self.refresh_btn.pack(side=tk.RIGHT, padx=20)

    def create_main_controls(self):
        """Create vendor name input with dropdown and main buttons"""
        vendor_frame = tk.Frame(self.root, bg="#fff8e1")
        vendor_frame.pack(pady=10)
        
        # Use pack instead of grid for consistency
        controls_container = tk.Frame(vendor_frame, bg="#fff8e1")
        controls_container.pack()
        
        tk.Label(controls_container, text="Vendor Name:", font=("Arial", 12), bg="#fff8e1").pack(side=tk.LEFT, padx=(0, 10))
        
        self.vendor_combo = ttk.Combobox(controls_container, textvariable=self.vendor_name, font=("Arial", 12), width=28)
        self.vendor_combo.pack(side=tk.LEFT, padx=10)
        self.vendor_combo.bind('<Button-1>', self.update_vendor_dropdown)
        self.vendor_combo.bind('<FocusIn>', self.update_vendor_dropdown)
        
        tk.Button(controls_container, text="Upload File", font=("Arial", 11), bg="#ff9800", fg="white", command=self.upload_file).pack(side=tk.LEFT, padx=10)
        tk.Button(controls_container, text="View Data", font=("Arial", 11), bg="#009688", fg="white", command=self.display_data_from_db).pack(side=tk.LEFT, padx=10)

    def create_dynamic_frame(self):
        """Create the main dynamic content frame"""
        self.dynamic_frame = tk.Frame(self.root, bg="#fffde7")
        self.dynamic_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

    def refresh_application(self):
        """Refresh the entire application state"""
        try:
            # Clear all data
            self.df = None
            self.mapping_vars = {}
            self.visibility_vars = {}
            self.file_type = None
            self.file_path = None
            self.tree_image_data = {}
            self.attribute_visibility = {}
            self.visible_attributes = []
            self.original_column_order = []  # FIXED: Clear column order
            self.header_info = {}
            self.separated_headers = []
            self.vendor_details = {}
            self.product_tables = []
            self.selected_table_index = 0
            self.all_extracted_tables = []
            self.pdf_raw_text = ""
            self.pdf_page_texts = []
            
            # NEW: Clear PDF-specific data
            self.pdf_images = {}
            self.selected_pages = []
            self.page_selection_vars = {}
            
            # Clear the dynamic frame
            self.clear_dynamic_frame()
            
            # Update vendor dropdown
            self.update_vendor_dropdown()
            
            # Show success message
            self.show_refresh_success_message()
            
        except Exception as e:
            messagebox.showerror("Refresh Error", f"Error during refresh: {str(e)}")

    def refresh_current_view(self):
        """Refresh current view without clearing session data"""
        try:
            if self.df is not None:
                # Refresh mapping UI if data is loaded
                self.show_enhanced_mapping_ui()
            elif self.vendor_name.get().strip():
                # Refresh data view if vendor is selected
                self.display_data_from_db()
            else:
                # Show general refresh message
                self.show_refresh_success_message()
                
            messagebox.showinfo("View Refreshed", "Current view has been refreshed successfully!")
            
        except Exception as e:
            messagebox.showerror("Refresh Error", f"Error refreshing view: {str(e)}")

    def show_refresh_success_message(self):
        """Show refresh success message in dynamic frame"""
        self.clear_dynamic_frame()
        
        success_frame = tk.Frame(self.dynamic_frame, bg="#dff0d8", relief=tk.RIDGE, bd=2)
        success_frame.pack(fill="x", padx=20, pady=50)
        
        tk.Label(success_frame, text="🔄 Application Refreshed Successfully!", 
                font=("Arial", 16, "bold"), bg="#dff0d8", fg="#3c763d").pack(pady=15)
        
        tk.Label(success_frame, text="✅ FIXED: Total calculation now shows actual values\n✅ FIXED: Column order now maintains PDF sequence", 
                font=("Arial", 12), bg="#dff0d8", fg="#3c763d").pack(pady=5)

    # NEW: Enhanced PDF Image Extraction using PyMuPDF
    def extract_images_from_pdf_with_pymupdf(self, pdf_path):
        """FIXED: Enhanced image extraction using PyMuPDF"""
        extracted_images = {}
        
        # Use selected pages if available, otherwise use all pages
        pages_to_process = self.selected_pages if self.selected_pages else list(range(1, self.max_pdf_pages + 1))
        
        try:
            # Open PDF with PyMuPDF (fitz)
            pdf_document = fitz.open(pdf_path)
            total_pages = len(pdf_document)
            actual_pages_to_process = [p for p in pages_to_process if p <= total_pages]
            
            print(f"Extracting images from PDF: pages {actual_pages_to_process} out of {total_pages} total...")
            
            total_images_found = 0
            
            for page_num in actual_pages_to_process:
                page = pdf_document[page_num - 1]  # Convert to 0-based index
                page_images = {}
                
                # Get image list from page
                image_list = page.get_images(full=True)
                
                if image_list:
                    print(f"Found {len(image_list)} images on page {page_num}")
                    
                    for img_index, img in enumerate(image_list):
                        try:
                            # Extract image
                            xref = img[0]
                            pix = fitz.Pixmap(pdf_document, xref)
                            
                            # Convert to PNG if not already
                            if pix.n - pix.alpha < 4:  # RGB or GRAY
                                img_data = pix.tobytes("png")
                            else:  # CMYK: convert to RGB first
                                pix_rgb = fitz.Pixmap(fitz.csRGB, pix)
                                img_data = pix_rgb.tobytes("png")
                                pix_rgb = None
                            
                            # Encode to base64
                            img_base64 = base64.b64encode(img_data).decode()
                            
                            # Store with descriptive key
                            img_key = f"page_{page_num}_img_{img_index + 1}"
                            page_images[img_key] = img_base64
                            total_images_found += 1
                            
                            print(f"Extracted image {img_index + 1} from page {page_num}")
                            
                            pix = None  # Clean up
                            
                        except Exception as e:
                            print(f"Error extracting image {img_index + 1} from page {page_num}: {e}")
                            continue
                
                if page_images:
                    extracted_images[page_num] = page_images
            
            pdf_document.close()
            self.pdf_images = extracted_images  # Store in class variable
            print(f"Total images extracted: {total_images_found} from {len(extracted_images)} pages")
            
        except Exception as e:
            print(f"Error in PDF image extraction: {e}")
            extracted_images = {}
        
        return extracted_images

    # NEW: Page Selection UI
    def show_page_selection_ui(self, total_pages):
        """Show page selection interface"""
        # Clear existing content
        self.clear_dynamic_frame()
        
        # Page selection frame
        page_frame = tk.LabelFrame(self.dynamic_frame, text="📄 Select Pages to Process", 
                                  font=("Arial", 12, "bold"), bg="#e3f2fd", fg="#1976d2", padx=10, pady=10)
        page_frame.pack(fill="x", padx=5, pady=10)
        
        # All pages option
        all_pages_frame = tk.Frame(page_frame, bg="#e3f2fd")
        all_pages_frame.pack(fill="x", pady=5)
        
        tk.Checkbutton(all_pages_frame, text=f"✅ Process All Pages (1-{total_pages})", 
                      variable=self.all_pages_option, font=("Arial", 11, "bold"),
                      bg="#e3f2fd", command=self.toggle_all_pages_selection).pack(side="left")
        
        # Individual page selection
        pages_container = tk.Frame(page_frame, bg="#e3f2fd")
        pages_container.pack(fill="x", pady=10)
        
        tk.Label(pages_container, text="Or select specific pages:", 
                font=("Arial", 10), bg="#e3f2fd").pack(anchor="w")
        
        # Create page checkboxes
        self.page_selection_vars = {}
        checkbox_frame = tk.Frame(pages_container, bg="#e3f2fd")
        checkbox_frame.pack(fill="x", pady=5)
        
        max_cols = 10  # Pages per row
        
        for page_num in range(1, min(total_pages + 1, self.max_pdf_pages + 1)):
            if (page_num - 1) % max_cols == 0:  # Create new row
                row_frame = tk.Frame(checkbox_frame, bg="#e3f2fd")
                row_frame.pack(fill="x", pady=2)
            
            var = tk.BooleanVar(value=True)  # Default all selected
            cb = tk.Checkbutton(row_frame, text=f"P{page_num}", variable=var,
                              font=("Arial", 9), bg="#e3f2fd",
                              command=self.update_page_selection)
            cb.pack(side="left", padx=3)
            self.page_selection_vars[page_num] = var
        
        # Action buttons
        button_frame = tk.Frame(page_frame, bg="#e3f2fd")
        button_frame.pack(fill="x", pady=10)
        
        tk.Button(button_frame, text="Select All", bg="#4caf50", fg="white",
                 command=self.select_all_pages).pack(side="left", padx=5)
        tk.Button(button_frame, text="Deselect All", bg="#f44336", fg="white",
                 command=self.deselect_all_pages).pack(side="left", padx=5)
        tk.Button(button_frame, text="🚀 Process Selected Pages", bg="#2196f3", fg="white",
                 font=("Arial", 11, "bold"), 
                 command=self.process_selected_pages_and_continue).pack(side="right", padx=5)

    # NEW: Page Selection Helper Methods
    def toggle_all_pages_selection(self):
        """Toggle all pages selection"""
        if self.all_pages_option.get():
            for var in self.page_selection_vars.values():
                var.set(True)
        self.update_page_selection()

    def select_all_pages(self):
        """Select all pages"""
        self.all_pages_option.set(True)
        for var in self.page_selection_vars.values():
            var.set(True)
        self.update_page_selection()

    def deselect_all_pages(self):
        """Deselect all pages"""
        self.all_pages_option.set(False)
        for var in self.page_selection_vars.values():
            var.set(False)
        self.update_page_selection()

    def update_page_selection(self):
        """Update selected pages list"""
        self.selected_pages = [page_num for page_num, var in self.page_selection_vars.items() if var.get()]
        
        # Update all pages option
        if len(self.selected_pages) == len(self.page_selection_vars):
            self.all_pages_option.set(True)
        else:
            self.all_pages_option.set(False)

    def process_selected_pages_and_continue(self):
        """Process selected pages and continue with normal flow"""
        if not self.selected_pages:
            messagebox.showwarning("No Pages Selected", "Please select at least one page to process.")
            return

        try:
            print(f"Processing selected pages: {self.selected_pages}")

            # Extract images from selected pages
            self.extract_images_from_pdf_with_pymupdf(self.file_path)
            
            # Continue with normal PDF processing but use selected pages
            print("Extracting vendor details from selected pages...")
            self.vendor_details = self.extract_vendor_details_from_pdf_enhanced(self.file_path)
            
            print("Identifying product tables from selected pages...")
            self.product_tables = self.identify_product_tables_enhanced_multipage(self.file_path)
            
            if not self.product_tables:
                messagebox.showwarning("No Product Tables", 
                                 f"No product tables detected in selected pages. " 
                                 f"Using enhanced fallback extraction method.")
                self.df = self.read_pdf_as_dataframe_multipage_enhanced(self.file_path)
            else:
                # NEW: Merge all extracted tables into a single DataFrame
                all_tables = []
                for table_info in self.product_tables:
                    df = table_info['dataframe']
                    df['source_page'] = table_info['page']
                    all_tables.append(df)
                
                if all_tables:
                    self.df = pd.concat(all_tables, ignore_index=True)
                    print(f"Merged {len(all_tables)} tables into DataFrame with {len(self.df)} rows")
                else:
                    self.df = self.product_tables[0]['dataframe']
            
            self.selected_table_index = 0
        
            # NEW: Add extracted images to dataframe
            if self.pdf_images and self.df is not None:
                self.add_images_to_dataframe()
            
            # FIXED: Calculate total values and preserve column order
            if self.df is not None and not self.df.empty:
                self.df = self.calculate_total_values(self.df)
                self.preserve_column_order()
            
            if self.df is None or self.df.empty:
                messagebox.showerror("Error", "No data could be extracted from selected pages.")
                return

            self.show_enhanced_mapping_ui()
        
        except Exception as e:
            messagebox.showerror("Processing Error", f"Error processing selected pages: {str(e)}")

    # FIXED: Calculate actual total values instead of showing formulas
    def calculate_total_values(self, df):
        """Calculate actual total values instead of showing Excel formulas"""
        try:
            # Look for columns that might contain formulas or need calculation
            for col in df.columns:
                col_lower = str(col).lower()
                
                # Check if this is a total/amount column
                if any(keyword in col_lower for keyword in ['total', 'amount', 'amt', 'value', 'sum']):
                    print(f"Processing total column: {col}")
                    
                    # Try to find quantity and price columns for calculation
                    qty_col = None
                    price_col = None
                    
                    for other_col in df.columns:
                        other_col_lower = str(other_col).lower()
                        if any(keyword in other_col_lower for keyword in ['qty', 'quantity', 'area', 'sqft', 'sft']):
                            qty_col = other_col
                        elif any(keyword in other_col_lower for keyword in ['price', 'rate', 'mrp', 'cost', 'unit']):
                            price_col = other_col
                    
                    # Calculate totals if we found both quantity and price columns
                    if qty_col and price_col:
                        print(f"Calculating totals using {qty_col} × {price_col}")
                        
                        calculated_totals = []
                        for idx, row in df.iterrows():
                            try:
                                qty_val = self.extract_numeric_value(row[qty_col])
                                price_val = self.extract_numeric_value(row[price_col])
                                
                                if qty_val is not None and price_val is not None:
                                    total = qty_val * price_val
                                    calculated_totals.append(total)
                                else:
                                    # Try to extract from existing total if it's a formula
                                    existing_total = self.extract_numeric_value(row[col])
                                    calculated_totals.append(existing_total if existing_total is not None else 0)
                            except Exception as e:
                                print(f"Error calculating total for row {idx}: {e}")
                                calculated_totals.append(0)
                        
                        df[col] = calculated_totals
                        print(f"Updated {col} with calculated values")
                    
                    else:
                        # Try to extract numeric values from formula strings
                        print(f"Extracting numeric values from {col}")
                        numeric_values = []
                        for val in df[col]:
                            numeric_val = self.extract_numeric_value(val)
                            numeric_values.append(numeric_val if numeric_val is not None else 0)
                        df[col] = numeric_values
            
            return df
            
        except Exception as e:
            print(f"Error in calculate_total_values: {e}")
            return df

    def extract_numeric_value(self, value):
        """Extract numeric value from various formats including formulas"""
        if value is None or pd.isna(value):
            return None
        
        # Convert to string
        value_str = str(value).strip()
        
        if not value_str:
            return None
        
        # If it's already a number
        try:
            return float(value_str)
        except ValueError:
            pass
        
        # Extract from formula (like =H2*G2)
        if value_str.startswith('='):
            # Try to extract numbers from formula
            numbers = re.findall(r'\d+\.?\d*', value_str)
            if len(numbers) >= 2:
                try:
                    # Simple multiplication extraction
                    if '*' in value_str:
                        return float(numbers[0]) * float(numbers[1])
                    elif '+' in value_str:
                        return sum(float(n) for n in numbers)
                except:
                    pass
        
        # Extract number from text (remove currency symbols, commas, etc.)
        cleaned = re.sub(r'[^\d.-]', '', value_str)
        if cleaned:
            try:
                return float(cleaned)
            except ValueError:
                pass
        
        return None

    # FIXED: Preserve original column order from PDF
    def preserve_column_order(self):
        """Preserve the original column order from PDF"""
        if self.df is not None and not self.df.empty:
            # Store the original column order
            self.original_column_order = list(self.df.columns)
            print(f"Preserved column order: {self.original_column_order}")

    # NEW: Add images to dataframe
    def add_images_to_dataframe(self):
        """Add extracted images to the dataframe"""
        if not self.pdf_images or self.df is None:
            return
        
        try:
            # Create image column with appropriate data
            image_data = []
            
            for index, row in self.df.iterrows():
                row_images = {}
                
                # Strategy 1: If there's a page column, use that
                if 'source_page' in self.df.columns:
                    page_num = row.get('source_page', 1)
                    if page_num in self.pdf_images:
                        row_images.update(self.pdf_images[page_num])
                
                # Strategy 2: Distribute images evenly across rows
                if not row_images and self.pdf_images:
                    # Get all images from all pages
                    all_images = {}
                    for page_images in self.pdf_images.values():
                        all_images.update(page_images)
                    
                    # Assign images to rows (simple distribution)
                    if all_images:
                        image_keys = list(all_images.keys())
                        if index < len(image_keys):
                            key = image_keys[index]
                            row_images[key] = all_images[key]
                
                image_data.append(row_images if row_images else None)
            
            # Add image column to dataframe
            self.df['Image'] = image_data
            print(f"Added image data to {len([img for img in image_data if img])} rows")
            
        except Exception as e:
            print(f"Error adding images to dataframe: {e}")

    def extract_vendor_details_from_pdf_enhanced(self, pdf_path):
        """FIXED: Enhanced vendor details extraction with multi-page support"""
        vendor_details = {}
        
        # Use selected pages if available, otherwise use all pages
        pages_to_process = self.selected_pages if self.selected_pages else list(range(1, self.max_pdf_pages + 1))
        
        # FIXED: Enhanced vendor detail patterns specifically for your PDF format
        vendor_patterns = {
            'vendor_name': [
                r'([A-Z][A-Z\s&\.]+MARKETING)',  # For "AAKAR MARKETING"
                r'([A-Z\s]+BRAND\s+STORE)',      # For "SIEMENS BRAND STORE"
                r'([A-Z][A-Z\s&\.]{8,})\s*(?:PLAN|DESIGN|FURNISH|PRIVATE|LIMITED|LTD|PVT|COMPANY|CORP|LLC|INC)',
                r'^\s*([A-Z][A-Z\s&\.]{8,})\s*$',
                r'([A-Z][A-Za-z\s&\.]{6,}?)\s*(?:Regd\s*Off|Showroom|Address)',
            ],
            'address': [
                r'Regd\s*Off[:\.]?\s*([^|]+?)(?:Showroom|Telephone|Email|GSTIN|$)',
                r'Showroom\s*[:\.]?\s*([^|]+?)(?:Telephone|Email|GSTIN|Phone|$)',
                r'(?:registered\s*)?address\s*:\s*(.*?)(?:email|phone|contact|gstin|pan|mobile|tel|$)',
                r'(?:Regd\s*Off|Showroom)\s*[:\.]?\s*(.*?)(?:Telephone|Email|GSTIN|$)',
            ],
            'email': [
                r'Email\s*(?:ID)?\s*[:\-]?\s*([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})',
                r'e-?mail(?:\s*(?:id|address))?\s*[:\-]?\s*([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})',
                r'([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})',
            ],
            'phone': [
                r'Telephone\s*No\s*[:\.]?\s*([+\d\s\-\(\)\.\/]{8,})',
                r'phone\s*[:\.]?\s*([+\d\s\-\(\)\.\/]{8,})',
                r'mobile\s*[:\.]?\s*([+\d\s\-\(\)\.\/]{8,})',
                r'(\d{3,4}[-\s]?\d{7,8}(?:[-\s\/]?\d{2,8})?)',  # For "022 - 2494240001 / 9136087009"
            ],
            'gstin': [
                r'GSTIN\s*[\/\\]?\s*UIN\s*[:\.]?\s*([A-Z0-9]{15})',
                r'gst\s*(?:in|no\.?)?\s*[:/]?\s*([A-Z0-9]{15})',
                r'gstin\s*[:/]?\s*([A-Z0-9]{15})',
            ],
            'date': [
                r'DATE\s*[-:]?\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})',
                r'date\s*[-:]?\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4})',
            ],
            'po_number': [
                r'PI\s*NO\s*[-:]?\s*([A-Za-z0-9\-/.]+)',
                r'p[io]\s*no\s*[-:]?\s*([A-Za-z0-9\-/]+)',
            ]
        }
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                all_text = ""
                self.pdf_page_texts = []
                
                # FIXED: Process selected pages or all pages
                total_pages = len(pdf.pages)
                actual_pages_to_process = [p for p in pages_to_process if p <= total_pages]
                
                print(f"Processing PDF: selected pages {actual_pages_to_process} out of {total_pages} total pages...")
                
                for page_num in actual_pages_to_process:
                    page = pdf.pages[page_num - 1]  # Convert to 0-based index
                    page_text = page.extract_text()
                    if page_text:
                        self.pdf_page_texts.append(page_text)
                        all_text += page_text + "\n"
                        print(f"Extracted text from page {page_num}")
                
                self.pdf_raw_text = all_text
                
                # FIXED: Better text cleaning and normalization
                normalized_text = re.sub(r'\s+', ' ', all_text)
                
                # Extract details using enhanced patterns
                for detail_type, patterns in vendor_patterns.items():
                    found_value = None
                    
                    for pattern in patterns:
                        for flags in [re.MULTILINE, re.IGNORECASE | re.MULTILINE]:
                            match = re.search(pattern, normalized_text, flags)
                            
                            if match:
                                value = match.group(1).strip()
                                value = re.sub(r'\s+', ' ', value)
                                value = value.replace('|', '').strip()
                                
                                # FIXED: Enhanced validation for your specific format
                                if detail_type == 'vendor_name':
                                    # Skip if it looks like other data
                                    if (len(value) >= 4 and 
                                        not any(x in value.lower() for x in ['date:', 'address:', 'email:', 'phone:', 'sub:', 'to,']) and
                                        not re.match(r'^\d', value)):  # Don't start with number
                                        if found_value is None or len(value) > len(found_value):
                                            found_value = value
                                
                                elif detail_type == 'address':
                                    if len(value) > 10:
                                        # Clean address formatting
                                        value = re.sub(r'\s*,\s*', ', ', value)
                                        value = re.sub(r'\s+', ' ', value)
                                        value = re.sub(r'[,\.\-\s]+$', '', value)  # Remove trailing punctuation
                                        found_value = value[:300]
                                        break
                                
                                elif detail_type == 'email':
                                    if '@' in value and '.' in value.split('@')[1]:
                                        found_value = value
                                        break
                                
                                elif detail_type == 'phone':
                                    # Clean phone number
                                    clean_phone = re.sub(r'[^\d+\-\s/]', '', value)
                                    if len(re.sub(r'[^\d]', '', clean_phone)) >= 8:
                                        found_value = clean_phone.strip()
                                        break
                                
                                elif detail_type == 'gstin':
                                    # Validate GSTIN format (15 characters)
                                    clean_gstin = re.sub(r'[^A-Z0-9]', '', value.upper())
                                    if len(clean_gstin) == 15:
                                        found_value = clean_gstin
                                        break
                                
                                elif value and len(value) > 1:
                                    found_value = value
                                    break
                    
                    if found_value:
                        vendor_details[detail_type] = found_value
                        print(f"Extracted {detail_type}: {found_value[:50]}...")
                
                # FIXED: Post-processing cleanup specific to your format
                if 'vendor_name' in vendor_details:
                    name = vendor_details['vendor_name']
                    # Remove common suffixes that might get captured
                    name = re.sub(r'\s*(?:PLAN|DESIGN|FURNISH|Email\s*:).*$', '', name, flags=re.IGNORECASE)
                    vendor_details['vendor_name'] = name.strip()
                
                print(f"Successfully extracted {len(vendor_details)} vendor detail fields from {len(actual_pages_to_process)} pages")
                
        except Exception as e:
            print(f"Error extracting vendor details: {e}")
        
        return vendor_details

    def find_table_start_in_text_enhanced(self, text):
        """FIXED: Better detection of table start based on your specific keywords"""
        text_lower = text.lower()
        
        # FIXED: Keywords that indicate the actual table starts (from your PDF)
        table_start_indicators = [
            'sr no', 'sr.no', 'serial no', 'model', 'code', 'image', 'qty', 'quantity',
            'mrp', 'mrp(rs)', 'amt', 'amt(rs)', 'amount'
        ]
        
        # FIXED: Header section indicators (these come before the table)
        header_section_indicators = [
            'proforma invoice', 'invoice', 'gstin', 'party', 'date', 'mob no', 'address'
        ]
        
        # Check if we're past the header section
        header_section_found = any(indicator in text_lower for indicator in header_section_indicators)
        
        # Count table indicators
        table_indicators_found = sum(1 for indicator in table_start_indicators if indicator in text_lower)
        
        # FIXED: Table starts when we have header section AND sufficient table indicators
        return header_section_found and table_indicators_found >= 4

    def identify_product_tables_enhanced_multipage(self, pdf_path):
        """FIXED: Enhanced table identification with better table start detection"""
        product_tables = []
        
        # Use selected pages if available, otherwise use all pages
        pages_to_process = self.selected_pages if self.selected_pages else list(range(1, self.max_pdf_pages + 1))
        
        # FIXED: Enhanced keywords for better table detection
        table_keywords = {
            'serial': ['serial', 'sr.no', 'sr no', 's.no', 's no', 'sl.no', 'sl no', 'sno', 'sr'],
            'description': ['description', 'desc', 'item', 'product', 'model', 'particulars', 'details'],
            'quantity': ['qty', 'quantity', 'qnty', 'nos', 'pcs', 'units'],
            'price': ['rate', 'price', 'cost', 'amount', 'mrp', 'amt', 'rs', 'inr', 'mrp(rs)', 'amt(rs)'],
            'code': ['code', 'model', 'part']
        }
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                all_page_tables = []
                
                total_pages = len(pdf.pages)
                actual_pages_to_process = [p for p in pages_to_process if p <= total_pages]
                
                print(f"Processing PDF for product tables: pages {actual_pages_to_process} out of {total_pages} total...")
                
                for page_num in actual_pages_to_process:
                    page = pdf.pages[page_num - 1]  # Convert to 0-based index
                    print(f"Processing page {page_num} for tables...")
                    
                    # FIXED: Check if this page likely contains product tables
                    page_text = page.extract_text() or ""
                    if not self.find_table_start_in_text_enhanced(page_text):
                        print(f"Page {page_num}: No table start indicators found, skipping")
                        continue
                    
                    # Extract tables with multiple strategies
                    page_tables = []
                    
                    # Strategy 1: Standard extraction
                    try:
                        tables = page.extract_tables()
                        if tables:
                            page_tables.extend(tables)
                    except:
                        pass
                    
                    # Strategy 2: More aggressive line detection
                    try:
                        tables_strict = page.extract_tables(table_settings={
                            "vertical_strategy": "lines_strict",
                            "horizontal_strategy": "lines_strict",
                            "snap_tolerance": 3,
                            "join_tolerance": 3,
                            "edge_min_length": 5,
                        })
                        if tables_strict:
                            for table in tables_strict:
                                if table not in page_tables:
                                    page_tables.append(table)
                    except:
                        pass
                    
                    # Process each extracted table
                    for table_idx, table in enumerate(page_tables):
                        if not table or len(table) < 2:
                            continue
                        
                        try:
                            # FIXED: Better table processing
                            max_cols = max(len(row) for row in table if row)
                            if max_cols == 0:
                                continue
                                
                            normalized_table = []
                            for row in table:
                                if row:
                                    normalized_row = row + [None] * (max_cols - len(row))
                                    normalized_table.append(normalized_row[:max_cols])
                            
                            if len(normalized_table) < 2:
                                continue
                            
                            # FIXED: Enhanced header detection for your specific format
                            best_header_idx = self.find_table_header_row_enhanced(normalized_table, table_keywords)
                            headers = normalized_table[best_header_idx]
                            data_rows = normalized_table[best_header_idx + 1:]
                            
                            if not data_rows:
                                continue
                                
                            df = pd.DataFrame(data_rows, columns=headers)
                            
                            # Clean column names
                            df.columns = [str(col).strip().lower() if col else f'col_{i}' 
                                         for i, col in enumerate(df.columns)]
                            
                            # FIXED: Enhanced table validation for your format
                            is_product_table, score = self.validate_product_table_enhanced(df, table_keywords)
                            
                            if is_product_table:
                                # Clean the dataframe
                                df_clean = self.clean_extracted_table(df)
                                
                                if len(df_clean) > 0:
                                    table_info = {
                                        'page': page_num,
                                        'table_index': table_idx,
                                        'dataframe': df_clean,
                                        'score': score,
                                        'categories_found': self.get_found_categories_enhanced(df_clean.columns, table_keywords),
                                        'description': f"Page {page_num}, Table {table_idx + 1} " 
                                                     f"({len(df_clean)} rows, {len(df_clean.columns)} cols)",
                                        'row_count': len(df_clean),
                                        'col_count': len(df_clean.columns)
                                    }
                                    product_tables.append(table_info)
                                    all_page_tables.append(table_info)
                                    print(f"Found product table on page {page_num}: {len(df_clean)} rows, score: {score}")
                        
                        except Exception as e:
                            print(f"Error processing table {table_idx} on page {page_num}: {e}")
                            continue
            
        except Exception as e:
            print(f"Error identifying product tables: {e}")
        
        # Sort by score and row count
        product_tables.sort(key=lambda x: (x['score'], x.get('row_count', 0)), reverse=True)
        
        print(f"Total product tables found across selected pages: {len(product_tables)}")
        return product_tables

    def find_table_header_row_enhanced(self, table, table_keywords):
        """FIXED: Find the best header row that matches your PDF format"""
        best_header_idx = 0
        best_score = 0
        
        for header_idx in range(min(5, len(table))):  # Check first 5 rows
            potential_headers = [str(cell).strip().lower() if cell else '' 
                               for cell in table[header_idx]]
            
            score = 0
            # FIXED: Check for your specific header patterns
            header_text = ' '.join(potential_headers)
            
            # Look for key column indicators from your PDF
            key_patterns = ['sr', 'model', 'code', 'image', 'qty', 'mrp', 'amt']
            for pattern in key_patterns:
                if pattern in header_text:
                    score += 3
            
            # Bonus for exact matches to your column names
            exact_matches = ['sr no', 'model', 'code', 'image', 'qty', 'mrp(rs)', 'amt(rs)']
            for exact in exact_matches:
                if exact in header_text:
                    score += 5
            
            if score > best_score:
                best_score = score
                best_header_idx = header_idx
        
        return best_header_idx

    def validate_product_table_enhanced(self, df, table_keywords):
        """FIXED: Enhanced validation for your specific table format"""
        table_text = ' '.join([str(col) for col in df.columns if col])
        
        # Add first few rows to validation text
        for i in range(min(3, len(df))):
            row_text = ' '.join([str(val) for val in df.iloc[i] if val])
            table_text += ' ' + row_text
        
        table_text = table_text.lower()
        
        # FIXED: Keywords that indicate it's NOT a product table
        exclude_keywords = [
            'terms', 'conditions', 'declaration', 'notes', 'bank details',
            'prepared by', 'approved by', 'signature', 'auth. signatory'
        ]
        
        # Check for exclude keywords
        if any(keyword in table_text for keyword in exclude_keywords):
            return False, 0
        
        # FIXED: Calculate product score based on your PDF format
        product_score = 0
        found_categories = set()
        
        # Look for essential columns from your format
        essential_patterns = {
            'serial': ['serial', 'sr', 'sno'],
            'product': ['model', 'item', 'product'],
            'quantity': ['qty', 'quantity'],
            'price': ['mrp', 'amt', 'price', 'rate']
        }
        
        for category, keywords in essential_patterns.items():
            category_found = False
            for keyword in keywords:
                if keyword in table_text:
                    found_categories.add(category)
                    product_score += 3
                    category_found = True
                    break
            
            # Extra bonus for critical columns
            if category_found and category in ['serial', 'product', 'price']:
                product_score += 2
        
        # FIXED: Must have at least 3 essential categories and minimum score
        is_product_table = len(found_categories) >= 3 and product_score >= 10
        
        # Additional validation: check for numeric data (quantities, prices)
        if is_product_table:
            numeric_cols = 0
            for col in df.columns:
                try:
                    sample_values = df[col].dropna().head(5)
                    numeric_count = 0
                    for val in sample_values:
                        val_str = str(val).replace(',', '').replace('.', '').replace('-', '')
                        if val_str.isdigit() or re.match(r'^\d+\.?\d*$', str(val)):
                            numeric_count += 1
                    if numeric_count >= 2:
                        numeric_cols += 1
                except:
                    pass
            
            if numeric_cols < 1:
                product_score = max(0, product_score - 5)  # Reduce score but don't eliminate
        
        return is_product_table, product_score

    def get_found_categories_enhanced(self, columns, table_keywords):
        """FIXED: Get categories found in table columns"""
        found_categories = []
        columns_text = ' '.join([str(col).lower() for col in columns])
        
        for category, keywords in table_keywords.items():
            for keyword in keywords:
                if keyword in columns_text:
                    found_categories.append(category)
                    break
        
        return found_categories

    def clean_extracted_table(self, df):
        """Clean extracted table data"""
        # Remove completely empty rows
        df_clean = df.dropna(how='all')
        
        # Remove rows where all values are just whitespace
        df_clean = df_clean[df_clean.astype(str).apply(lambda x: x.str.strip().ne('').any(), axis=1)]
        
        # Reset index
        df_clean = df_clean.reset_index(drop=True)
        
        return df_clean

    def merge_multi_page_tables_enhanced(self, page_tables):
        """Enhanced merging of tables across pages"""
        merged_tables = []
        
        try:
            # Group tables by similar structure and content
            table_groups = {}
            
            for table_info in page_tables:
                df = table_info['dataframe']
                
                # Create enhanced signature
                columns_lower = [str(col).lower().strip() for col in df.columns]
                
                # Enhanced pattern detection
                key_patterns = []
                for col in columns_lower:
                    if any(pattern in col for pattern in ['sr', 'serial', 'no', '#']):
                        key_patterns.append('serial')
                    elif any(pattern in col for pattern in ['desc', 'item', 'product', 'particular', 'specification']):
                        key_patterns.append('description')
                    elif any(pattern in col for pattern in ['rate', 'price', 'cost', 'amount', 'rs', 'inr']):
                        key_patterns.append('price')
                    elif any(pattern in col for pattern in ['qty', 'area', 'unit', 'quantity']):
                        key_patterns.append('quantity')
                
                # Create signature
                pattern_signature = '|'.join(sorted(set(key_patterns)))
                col_count = len(df.columns)
                content_hash = hash('|'.join(columns_lower)) % 1000
                signature = f"{col_count}_{pattern_signature}_{content_hash}"
                
                if signature not in table_groups:
                    table_groups[signature] = []
                table_groups[signature].append(table_info)
            
            # Merge tables in each group
            for signature, tables in table_groups.items():
                if len(tables) == 1:
                    merged_tables.append(tables[0])
                else:
                    try:
                        # Sort by page number
                        tables.sort(key=lambda x: x['page'] if isinstance(x['page'], int) else int(str(x['page']).split('-')[0]))
                        
                        base_table = tables[0]
                        merged_df = base_table['dataframe'].copy()
                        
                        # Merge data from subsequent tables
                        for table_info in tables[1:]:
                            additional_df = table_info['dataframe']
                            
                            # Enhanced column alignment
                            if self.can_merge_tables(merged_df, additional_df):
                                if len(merged_df.columns) == len(additional_df.columns):
                                    additional_df.columns = merged_df.columns
                                    merged_df = pd.concat([merged_df, additional_df], ignore_index=True)
                                else:
                                    print(f"Column count mismatch: {len(merged_df.columns)} vs {len(additional_df.columns)}")
                        
                        # Create merged table info
                        page_range = f"Pages {min(t['page'] for t in tables)}-{max(t['page'] for t in tables)}"
                        merged_table_info = {
                            'page': f"{min(t['page'] for t in tables)}-{max(t['page'] for t in tables)}",
                            'table_index': 'merged',
                            'dataframe': merged_df,
                            'score': sum(t['score'] for t in tables),
                            'categories_found': list(set().union(*[t.get('categories_found', []) for t in tables])),
                            'description': f"{page_range}, Merged Table ({len(merged_df)} rows, {len(merged_df.columns)} cols)",
                            'row_count': len(merged_df),
                            'col_count': len(merged_df.columns)
                        }
                        merged_tables.append(merged_table_info)
                        print(f"Merged tables from {page_range}: {len(merged_df)} total rows")
                        
                    except Exception as e:
                        print(f"Error merging tables: {e}")
                        merged_tables.extend(tables)
        
        except Exception as e:
            print(f"Error in enhanced table merging: {e}")
            merged_tables = page_tables
        
        return merged_tables

    def can_merge_tables(self, df1, df2):
        """Check if two tables can be merged"""
        # Check column similarity
        cols1 = [str(col).lower().strip() for col in df1.columns]
        cols2 = [str(col).lower().strip() for col in df2.columns]
        
        if len(cols1) == len(cols2):
            # Check for similar column patterns
            similarity_score = 0
            for i, (c1, c2) in enumerate(zip(cols1, cols2)):
                if c1 == c2:
                    similarity_score += 2
                elif any(word in c1 and word in c2 for word in ['sr', 'desc', 'qty', 'rate', 'amount']):
                    similarity_score += 1
            
            return similarity_score >= len(cols1)  # At least average similarity
        
        return False

    def analyze_excel_structure(self, file_path):
        """Enhanced Excel structure analysis"""
        try:
            # FIX: Read calculated values instead of formulas
            wb = load_workbook(file_path, data_only=True)  # Add data_only=True here
            ws = wb.active

            data_rows = []
            for row in ws.iter_rows(values_only=True):
                data_rows.append(list(row) if row else [])

            data_rows = [row for row in data_rows if any(cell for cell in row if cell is not None and str(cell).strip())]

            if not data_rows:
                return None, {}, []

            # Enhanced pattern detection for Excel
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

                    # FIXED: Calculate totals and preserve order for Excel too
                    df = self.calculate_total_values(df)

                    return df, header_info, separated_headers

            return None, header_info, separated_headers

        except Exception as e:
            print(f"Error analyzing Excel structure: {e}")
            return None, {}, []

    def detect_excel_structure(self, data_rows):
        """Detect Excel structure with enhanced patterns"""
        separated_headers = []
        header_info = {}
        data_start_row = 0
        
        # Enhanced pattern detection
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
        """Check if row is a section header"""
        if not row:
            return False
        
        first_cell = str(row[0]).strip() if row[0] is not None else ""
        if not first_cell or len(first_cell) < 3:
            return False
        
        non_empty = len([cell for cell in row if cell is not None and str(cell).strip()])
        return non_empty <= 2 and not self.is_excel_data_row(row)

    def is_excel_header_row(self, row, patterns):
        """Check if row contains column headers"""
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
        """Check if row contains actual data"""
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
        self.tree_image_data = {}

    def upload_file(self):
        """MODIFIED: Enhanced file upload with page selection for PDFs"""
        if self.db is None:
            messagebox.showerror("Database Error", "No database connection available.")
            return
            
        file_path = filedialog.askopenfilename(filetypes=[("CSV, Excel, and PDF", "*.csv *.xlsx *.pdf")])
        if not file_path:
            return
            
        vendor = self.vendor_name.get().strip()
        if not vendor:
            messagebox.showerror("Error", "Please enter a vendor name first")
            return

        try:
            self.file_path = file_path
            self.image_counter = 1

            if file_path.endswith(".csv"):
                self.df = pd.read_csv(file_path)
                self.file_type = "csv"
                # FIXED: Calculate totals and preserve order for CSV
                self.df = self.calculate_total_values(self.df)
                self.preserve_column_order()
                self.vendor_details = {}
                self.product_tables = []
                self.header_info = {}
                self.separated_headers = []
                
            elif file_path.endswith(".xlsx"):
                self.file_type = "excel"
                
                print("Analyzing Excel structure...")
                analyzed_df, header_info, separated_headers = self.analyze_excel_structure(file_path)
                
                if analyzed_df is not None:
                    self.df = analyzed_df
                    self.header_info = header_info
                    self.separated_headers = separated_headers
                    print(f"Found {len(separated_headers)} header sections")
                else:
                    self.df = pd.read_excel(file_path)
                    # FIXED: Calculate totals for regular Excel processing
                    self.df = self.calculate_total_values(self.df)
                    self.header_info = {}
                    self.separated_headers = []
                
                # FIXED: Preserve column order for Excel
                self.preserve_column_order()
                self.extract_images_from_excel(file_path)
                self.vendor_details = {}
                self.product_tables = []
                
            elif file_path.endswith(".pdf"):
                self.file_type = "pdf"
                
                # NEW: Get total pages and show page selection interface
                with pdfplumber.open(file_path) as pdf:
                    total_pages = len(pdf.pages)
                    print(f"PDF has {total_pages} pages")
                
                # Initialize page selection - default to all pages up to max limit
                self.selected_pages = list(range(1, min(total_pages + 1, self.max_pdf_pages + 1)))
                
                # Show page selection interface
                self.show_page_selection_ui(total_pages)
                
                # Don't process immediately - wait for user to select pages
                return
                
            else:
                messagebox.showerror("Invalid File", "Unsupported file type.")
                return

            if self.df is None or self.df.empty:
                messagebox.showerror("Error", "File is empty or could not extract any table.")
                return

            self.show_enhanced_mapping_ui()

        except Exception as e:
            messagebox.showerror("Upload Failed", str(e))

    def read_pdf_as_dataframe_multipage_enhanced(self, file_path):
        """Enhanced fallback PDF reading with better table detection and increased page limit"""
        try:
            tables = []
            with pdfplumber.open(file_path) as pdf:
                # Use selected pages if available, otherwise use all pages
                pages_to_process = self.selected_pages if self.selected_pages else list(range(1, self.max_pdf_pages + 1))
                total_pages = len(pdf.pages)
                actual_pages_to_process = [p for p in pages_to_process if p <= total_pages]
                
                print(f"Enhanced fallback processing for selected pages: {actual_pages_to_process} out of {total_pages} total...")
                
                for page_num in actual_pages_to_process:
                    page = pdf.pages[page_num - 1]  # Convert to 0-based index
                    print(f"Enhanced extraction from page {page_num}...")
                    
                    # Multiple extraction strategies
                    page_tables = []
                    
                    # Strategy 1: Standard
                    try:
                        table = page.extract_table()
                        if table and len(table) > 1:
                            page_tables.append(table)
                    except:
                        pass
                    
                    # Strategy 2: Multiple tables
                    try:
                        tables_multi = page.extract_tables()
                        for table in tables_multi:
                            if table and len(table) > 1:
                                page_tables.append(table)
                    except:
                        pass
                    
                    # Strategy 3: Text-based extraction
                    try:
                        text = page.extract_text()
                        if text:
                            # Try to detect tabular data in text
                            lines = text.split('\n')
                            potential_table = self.extract_table_from_text(lines)
                            if potential_table:
                                page_tables.append(potential_table)
                    except:
                        pass
                    
                    # Process tables from this page
                    for table in page_tables:
                        try:
                            clean_table = self.clean_raw_table(table)
                            if len(clean_table) >= 2:
                                df_page = self.convert_table_to_dataframe(clean_table)
                                if not df_page.empty:
                                    df_page['source_page'] = page_num
                                    tables.append(df_page)
                                    print(f"Enhanced extraction: table from page {page_num}: {len(df_page)} rows")
                        except Exception as e:
                            print(f"Error processing table on page {page_num}: {e}")
                            continue
                            
            # Enhanced table combination
            if tables:
                combined_df = self.combine_extracted_tables(tables)
                print(f"Enhanced combined dataframe: {len(combined_df)} rows from selected pages")
                
                # FIXED: Calculate totals and preserve order for PDF fallback
                combined_df = self.calculate_total_values(combined_df)
                
                return combined_df
            else:
                print(f"No tables extracted with enhanced method from selected pages")
                return pd.DataFrame()
                
        except Exception as e:
            messagebox.showerror("Enhanced PDF Read Error", f"Could not read PDF:\n{e}")
            return pd.DataFrame()

    def extract_table_from_text(self, lines):
        """Extract table from text lines"""
        potential_rows = []
        
        for line in lines:
            # Look for lines that might contain tabular data
            if re.search(r'\d+.*\d+', line) and len(line.split()) >= 3:
                # Split by multiple spaces or tabs
                cells = re.split(r'\s{2,}|\t', line.strip())
                if len(cells) >= 3:
                    potential_rows.append(cells)
        
        if len(potential_rows) >= 2:
            return potential_rows
        
        return None

    def clean_raw_table(self, table):
        """Clean raw table data"""
        clean_table = []
        for row in table:
            if row and any(cell for cell in row if cell is not None and str(cell).strip()):
                clean_row = []
                for cell in row:
                    if cell is not None:
                        clean_row.append(str(cell).strip())
                    else:
                        clean_row.append("")
                clean_table.append(clean_row)
        return clean_table

    def convert_table_to_dataframe(self, table):
        """Convert clean table to DataFrame"""
        if len(table) < 2:
            return pd.DataFrame()
        
        headers = table[0]
        data_rows = table[1:]
        
        # Ensure consistent column count
        max_cols = len(headers)
        clean_data = []
        
        for row in data_rows:
            if len(row) < max_cols:
                row.extend([''] * (max_cols - len(row)))
            elif len(row) > max_cols:
                row = row[:max_cols]
            clean_data.append(row)
        
        if clean_data:
            df = pd.DataFrame(clean_data, columns=headers)
            return df.dropna(how='all')
        
        return pd.DataFrame()

    def combine_extracted_tables(self, tables):
        """Enhanced table combination logic"""
        if len(tables) == 1:
            return tables[0]
        
        # Group by similar structure
        table_groups = {}
        
        for df in tables:
            # Create signature based on column patterns
            columns_sig = self.create_column_signature(df.columns)
            if columns_sig not in table_groups:
                table_groups[columns_sig] = []
            table_groups[columns_sig].append(df)
        
        # Combine groups and return largest
        combined_tables = []
        for signature, group_tables in table_groups.items():
            if len(group_tables) == 1:
                combined_tables.append(group_tables[0])
            else:
                # Combine similar tables
                base_df = group_tables[0].copy()
                for df in group_tables[1:]:
                    try:
                        if len(df.columns) == len(base_df.columns):
                            df.columns = base_df.columns
                            base_df = pd.concat([base_df, df], ignore_index=True)
                    except:
                        continue
                combined_tables.append(base_df)
        
        # Return largest table
        if combined_tables:
            return max(combined_tables, key=len)
        
        return pd.DataFrame()

    def create_column_signature(self, columns):
        """Create signature for column structure"""
        patterns = []
        for col in columns:
            col_lower = str(col).lower()
            if any(x in col_lower for x in ['sr', 'no', 'serial']):
                patterns.append('serial')
            elif any(x in col_lower for x in ['desc', 'item', 'product']):
                patterns.append('description')
            elif any(x in col_lower for x in ['qty', 'quantity', 'area']):
                patterns.append('quantity')
            elif any(x in col_lower for x in ['rate', 'price', 'amount']):
                patterns.append('price')
            else:
                patterns.append('other')
        
        return '|'.join(patterns)

    def show_enhanced_mapping_ui(self):
        """Enhanced mapping UI with comprehensive refresh options"""
        self.clear_dynamic_frame()
        
        # Create scrollable main container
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
        
        # Add comprehensive refresh controls
        refresh_controls_frame = tk.Frame(main_scrollable_frame, bg="#e3f2fd", relief=tk.RIDGE, bd=2)
        refresh_controls_frame.pack(fill="x", padx=5, pady=5)
        
        tk.Label(refresh_controls_frame, text="🔄 Refresh Options", 
                font=("Arial", 12, "bold"), bg="#e3f2fd", fg="#1976d2").pack(pady=5)
        
        refresh_buttons_frame = tk.Frame(refresh_controls_frame, bg="#e3f2fd")
        refresh_buttons_frame.pack(pady=5)
        
        tk.Button(refresh_buttons_frame, text="🔄 Refresh View", font=("Arial", 10), 
                 bg="#2196f3", fg="white", command=self.refresh_current_view).pack(side=tk.LEFT, padx=5)
        tk.Button(refresh_buttons_frame, text="🔄 Reload File", font=("Arial", 10), 
                 bg="#ff9800", fg="white", command=self.reload_current_file).pack(side=tk.LEFT, padx=5)
        tk.Button(refresh_buttons_frame, text="🔄 Reset All", font=("Arial", 10), 
                 bg="#f44336", fg="white", command=self.refresh_application).pack(side=tk.LEFT, padx=5)
        
        current_row = 0
        
        # Show separated headers for Excel files
        if self.separated_headers and self.file_type == "excel":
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
        
        # Show vendor details if extracted from PDF (DURING UPLOAD ONLY)
        if self.vendor_details and self.file_type == "pdf":
            self.show_vendor_details_section_fixed(main_scrollable_frame)
            current_row += 1
        
        # Show table selection for PDFs with multiple product tables (DURING UPLOAD ONLY)
        if self.product_tables and len(self.product_tables) > 1:
            self.show_pdf_table_selection_section(main_scrollable_frame)
            current_row += 1
        
        # NEW: Show PDF image extraction status
        if self.pdf_images and self.file_type == "pdf":
            self.show_pdf_image_status_section(main_scrollable_frame)
            current_row += 1
        
        # Column mapping section
        mapping_frame = tk.LabelFrame(main_scrollable_frame, text="🔗 Map Columns to Master Labels", 
                                    font=("Arial", 12, "bold"), bg="#fffde7", fg="#f57c00", padx=10, pady=10)
        mapping_frame.pack(fill="both", expand=True, padx=5, pady=10)
        
        # Add refresh button for mapping
        mapping_refresh_frame = tk.Frame(mapping_frame, bg="#fffde7")
        mapping_refresh_frame.pack(fill="x", pady=(0, 10))
        
        tk.Button(mapping_refresh_frame, text="🔄 Auto-suggest Mappings", font=("Arial", 9), 
                 bg="#9c27b0", fg="white", command=self.auto_suggest_mappings).pack(side="right")
        
        # Add validation info
        info_label = tk.Label(mapping_frame, 
                             text="💡 Tip: Avoid mapping multiple columns to the same unique field (ID, Serial Number, Name, Email)", 
                             font=("Arial", 10), bg="#fffde7", fg="#666")
        info_label.pack(anchor="w", pady=5)
        
        # Create mapping table
        self.create_mapping_table(mapping_frame)
        
        # Enhanced buttons with more refresh options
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

    # NEW: Show PDF image extraction status
    def show_pdf_image_status_section(self, parent_frame):
        """Show PDF image extraction status"""
        image_frame = tk.LabelFrame(parent_frame, text="🖼️ PDF Image Extraction Status", 
                                  font=("Arial", 12, "bold"), bg="#f3e5f5", fg="#7b1fa2", padx=10, pady=10)
        image_frame.pack(fill="x", padx=5, pady=10)
        
        total_images = sum(len(page_images) for page_images in self.pdf_images.values())
        pages_with_images = len(self.pdf_images)
        
        tk.Label(image_frame, text=f"✅ Successfully extracted {total_images} images from {pages_with_images} pages", 
                font=("Arial", 11, "bold"), bg="#f3e5f5", fg="#4caf50").pack(anchor="w", pady=5)
        
        # Show page-wise breakdown
        for page_num, page_images in self.pdf_images.items():
            tk.Label(image_frame, text=f"📄 Page {page_num}: {len(page_images)} images", 
                    font=("Arial", 10), bg="#f3e5f5", fg="#666").pack(anchor="w", padx=20, pady=2)

    def reload_current_file(self):
        """Reload the current file without changing vendor"""
        if self.file_path and os.path.exists(self.file_path):
            try:
                # Store current vendor
                current_vendor = self.vendor_name.get()
                
                # Clear data but keep file path
                self.df = None
                self.mapping_vars = {}
                self.vendor_details = {}
                self.product_tables = []
                self.header_info = {}
                self.separated_headers = []
                self.pdf_images = {}  # NEW: Clear PDF images
                self.original_column_order = []  # FIXED: Clear column order
                
                # Re-process the file
                self.upload_file_internal(self.file_path)
                
                # Restore vendor name
                self.vendor_name.set(current_vendor)
                
                messagebox.showinfo("File Reloaded", "File has been reloaded successfully!")
                
            except Exception as e:
                messagebox.showerror("Reload Error", f"Error reloading file: {str(e)}")
        else:
            messagebox.showwarning("No File", "No file to reload or file not found.")

    def upload_file_internal(self, file_path):
        """Internal file upload method for reloading"""
        try:
            if file_path.endswith(".csv"):
                self.df = pd.read_csv(file_path)
                self.file_type = "csv"
                # FIXED: Calculate totals and preserve order for CSV
                self.df = self.calculate_total_values(self.df)
                self.preserve_column_order()

            elif file_path.endswith(".xlsx"):
                self.file_type = "excel"
                analyzed_df, header_info, separated_headers = self.analyze_excel_structure(file_path)

                if analyzed_df is not None:
                    self.df = analyzed_df
                    self.header_info = header_info
                    self.separated_headers = separated_headers
                else:
                    self.df = pd.read_excel(file_path)
                    # FIX: Do NOT call calculate_total_values for Excel files here

                # FIX: Only preserve column order for Excel, skip recalc
                if self.df is not None and not self.df.empty:
                    self.preserve_column_order()
                self.extract_images_from_excel(file_path)

            elif file_path.endswith(".pdf"):
                self.file_type = "pdf"

                # For reload, use default page selection
                with pdfplumber.open(file_path) as pdf:
                    total_pages = len(pdf.pages)
                    self.selected_pages = list(range(1, min(total_pages + 1, self.max_pdf_pages + 1)))

                # Extract images and process
                self.extract_images_from_pdf_with_pymupdf(file_path)
                self.vendor_details = self.extract_vendor_details_from_pdf_enhanced(file_path)
                self.product_tables = self.identify_product_tables_enhanced_multipage(file_path)

                if not self.product_tables:
                    self.df = self.read_pdf_as_dataframe_multipage_enhanced(file_path)
                else:
                    self.df = self.product_tables[0]['dataframe']
                    self.selected_table_index = 0

                # Add images to dataframe
                if self.pdf_images and self.df is not None:
                    self.add_images_to_dataframe()

                # FIXED: Calculate totals and preserve order for PDF
                if self.df is not None and not self.df.empty:
                    self.df = self.calculate_total_values(self.df)
                    self.preserve_column_order()

            # FIX: Remove global call to calculate_total_values and preserve_column_order

            if self.df is not None and not self.df.empty:
                self.show_enhanced_mapping_ui()

        except Exception as e:
            raise e

    def show_vendor_details_section_fixed(self, parent_frame):
        """Show extracted vendor details section during file upload"""
        sample_details = self.vendor_details
        
        if sample_details:
            vendor_frame = tk.LabelFrame(parent_frame, text="📄 Extracted Vendor Information", 
                                       font=("Arial", 12, "bold"), bg="#e8f5e8", fg="#2e7d32", padx=10, pady=10)
            vendor_frame.pack(fill="x", padx=5, pady=10)
            
            # Add refresh button for vendor details
            vendor_refresh_frame = tk.Frame(vendor_frame, bg="#e8f5e8")
            vendor_refresh_frame.pack(fill="x", pady=(0, 10))
            
            tk.Button(vendor_refresh_frame, text="🔄 Re-extract Vendor Details", font=("Arial", 9), 
                     bg="#4caf50", fg="white", command=self.re_extract_vendor_details).pack(side="right")
            
            # Create container for details using pack layout only
            details_container = tk.Frame(vendor_frame, bg="#e8f5e8")
            details_container.pack(fill="x", padx=5, pady=5)
            
            # Create two columns using pack
            left_column = tk.Frame(details_container, bg="#e8f5e8")
            left_column.pack(side="left", fill="both", expand=True, padx=5)
            
            right_column = tk.Frame(details_container, bg="#e8f5e8")
            right_column.pack(side="right", fill="both", expand=True, padx=5)
            
            # Display vendor details using pack layout only
            detail_labels = {
                'vendor_name': 'Vendor Name', 'address': 'Address', 'email': 'Email',
                'phone': 'Phone', 'po_number': 'PO Number', 'invoice_number': 'Invoice Number',
                'date': 'Date', 'gstin': 'GSTIN', 'pan': 'PAN'
            }
            
            # Split details into two columns
            detail_items = [(key, value) for key, value in sample_details.items() if key in detail_labels and value]
            mid_point = len(detail_items) // 2 + len(detail_items) % 2
            
            # Left column details
            for key, value in detail_items[:mid_point]:
                detail_frame = tk.Frame(left_column, bg="#e8f5e8")
                detail_frame.pack(fill="x", pady=2)
                
                tk.Label(detail_frame, text=f"{detail_labels[key]}:", 
                       font=("Arial", 10, "bold"), bg="#e8f5e8").pack(anchor="w")
                tk.Label(detail_frame, text=str(value)[:100] + ("..." if len(str(value)) > 100 else ""), 
                       font=("Arial", 10), bg="#e8f5e8", fg="#1565c0", 
                       wraplength=300, justify="left").pack(anchor="w", padx=10)
            
            # Right column details
            for key, value in detail_items[mid_point:]:
                detail_frame = tk.Frame(right_column, bg="#e8f5e8")
                detail_frame.pack(fill="x", pady=2)
                
                tk.Label(detail_frame, text=f"{detail_labels[key]}:", 
                       font=("Arial", 10, "bold"), bg="#e8f5e8").pack(anchor="w")
                tk.Label(detail_frame, text=str(value)[:100] + ("..." if len(str(value)) > 100 else ""), 
                       font=("Arial", 10), bg="#e8f5e8", fg="#1565c0", 
                       wraplength=300, justify="left").pack(anchor="w", padx=10)

    def show_pdf_table_selection_section(self, parent_frame):
        """Show PDF table selection section during file upload"""
        table_frame = tk.LabelFrame(parent_frame, text="📊 Select Product Table to Map", 
                                  font=("Arial", 12, "bold"), bg="#fff3e0", fg="#ef6c00", padx=10, pady=10)
        table_frame.pack(fill="x", padx=5, pady=10)
        
        # Add refresh button for table selection
        table_refresh_frame = tk.Frame(table_frame, bg="#fff3e0")
        table_refresh_frame.pack(fill="x", pady=(0, 10))
        
        tk.Button(table_refresh_frame, text="🔄 Re-detect Tables", font=("Arial", 9), 
                 bg="#ff9800", fg="white", command=self.re_detect_tables).pack(side="right")
        
        tk.Label(table_frame, text="Multiple product tables detected. Select the one to map:", 
                font=("Arial", 10), bg="#fff3e0").pack(anchor="w", pady=5)
        
        # Table selection radio buttons
        self.table_selection = tk.IntVar(value=self.selected_table_index)
        
        for i, table_info in enumerate(self.product_tables):
            rb_frame = tk.Frame(table_frame, bg="#fff3e0")
            rb_frame.pack(fill="x", pady=2)
            
            tk.Radiobutton(rb_frame, text=f"Table {i+1}: {table_info['description']}", 
                         variable=self.table_selection, value=i,
                         command=lambda idx=i: self.switch_table(idx),
                         font=("Arial", 10), bg="#fff3e0").pack(side="left")
            
            # Show preview of first few column names
            cols_preview = ", ".join(str(col)[:15] for col in list(table_info['dataframe'].columns)[:4])
            if len(table_info['dataframe'].columns) > 4:
                cols_preview += "..."
                
            tk.Label(rb_frame, text=f"Columns: {cols_preview}", 
                    font=("Arial", 9), bg="#fff3e0", fg="#666").pack(side="left", padx=20)
            
            # Show categories found
            if 'categories_found' in table_info:
                categories_text = ", ".join(table_info['categories_found'])
                tk.Label(rb_frame, text=f"Categories: {categories_text}", 
                        font=("Arial", 9), bg="#fff3e0", fg="#555").pack(side="left", padx=10)

    def re_extract_vendor_details(self):
        """Re-extract vendor details from PDF"""
        if self.file_path and self.file_type == "pdf":
            try:
                print("Re-extracting vendor details...")
                self.vendor_details = self.extract_vendor_details_from_pdf_enhanced(self.file_path)
                self.show_enhanced_mapping_ui()
                messagebox.showinfo("Re-extraction Complete", "Vendor details have been re-extracted!")
            except Exception as e:
                messagebox.showerror("Re-extraction Error", f"Error re-extracting vendor details: {str(e)}")
        else:
            messagebox.showwarning("Not Available", "Vendor detail re-extraction is only available for PDF files.")

    def re_detect_tables(self):
        """Re-detect tables in PDF"""
        if self.file_path and self.file_type == "pdf":
            try:
                print("Re-detecting product tables...")
                self.product_tables = self.identify_product_tables_enhanced_multipage(self.file_path)
                
                if self.product_tables:
                    self.df = self.product_tables[0]['dataframe']
                    self.selected_table_index = 0
                else:
                    self.df = self.read_pdf_as_dataframe_multipage_enhanced(self.file_path)
                
                # Re-add images to dataframe if available
                if self.pdf_images and self.df is not None:
                    self.add_images_to_dataframe()
                
                # FIXED: Calculate totals and preserve order after re-detection
                if self.df is not None and not self.df.empty:
                    self.df = self.calculate_total_values(self.df)
                    self.preserve_column_order()
                
                self.show_enhanced_mapping_ui()
                messagebox.showinfo("Re-detection Complete", f"Found {len(self.product_tables)} product tables!")
            except Exception as e:
                messagebox.showerror("Re-detection Error", f"Error re-detecting tables: {str(e)}")
        else:
            messagebox.showwarning("Not Available", "Table re-detection is only available for PDF files.")

    def auto_suggest_mappings(self):
        """Auto-suggest better mappings based on enhanced analysis"""
        if self.df is None:
            messagebox.showwarning("No Data", "No data available for auto-suggestion.")
            return
        
        try:
            for col in self.df.columns:
                if col in self.mapping_vars:
                    suggested_mapping = self.get_enhanced_smart_mapping_suggestion(col)
                    self.mapping_vars[col].set(suggested_mapping)
            
            messagebox.showinfo("Auto-suggestion Complete", "Mappings have been auto-suggested based on enhanced analysis!")
        except Exception as e:
            messagebox.showerror("Auto-suggestion Error", f"Error during auto-suggestion: {str(e)}")

    def smart_auto_map(self):
        """Intelligent auto-mapping with conflict resolution"""
        if self.df is None:
            messagebox.showwarning("No Data", "No data available for smart mapping.")
            return
        
        try:
            # Create mapping with conflict resolution
            mapping_suggestions = {}
            used_master_labels = set()
            
            # First pass: map obvious matches
            for col in self.df.columns:
                suggestion = self.get_enhanced_smart_mapping_suggestion(col)
                if suggestion not in used_master_labels:
                    mapping_suggestions[col] = suggestion
                    used_master_labels.add(suggestion)
                else:
                    mapping_suggestions[col] = col  # Keep original if conflict
            
            # Apply mappings
            for col, suggestion in mapping_suggestions.items():
                if col in self.mapping_vars:
                    self.mapping_vars[col].set(suggestion)
            
            messagebox.showinfo("Smart Mapping Complete", 
                               "Smart mapping applied with conflict resolution!\n"
                               "Please review and adjust as needed.")
        except Exception as e:
            messagebox.showerror("Smart Mapping Error", f"Error during smart mapping: {str(e)}")

    def get_enhanced_smart_mapping_suggestion(self, column_name):
        """Enhanced smart mapping with better pattern recognition"""
        col_lower = column_name.lower().strip()
        
        # Enhanced patterns for better recognition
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
        
        # Clean column name for better matching
        clean_col = re.sub(r'[^\w]', '', col_lower)
        
        # Enhanced matching with scoring
        best_match = column_name
        best_score = 0
        
        for master_label, patterns in enhanced_patterns.items():
            score = 0
            for pattern in patterns:
                if re.search(pattern, clean_col):
                    score += 2
                elif re.search(pattern, col_lower):
                    score += 1
            
            # Bonus for exact matches
            if clean_col in [re.sub(r'[^\w]', '', p) for p in patterns]:
                score += 3
            
            if score > best_score:
                best_score = score
                best_match = master_label
        
        # Return best match or original column name
        return best_match if best_score > 0 else column_name

    # Include all the remaining methods from the original class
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
    
    def is_serial_column(self, column_name):
        """Check if column name matches common serial number patterns"""
        serial_patterns = [
                r'^s\.?no\.?',           # Matches "S.No", "Sno", "S. No", etc.
                r'^sr\.?no\.?',          # Matches "Sr. No", "Sr No", etc.
                r'^sl\.?no\.?',          # Matches "Sl. No", "Sl No", etc.
                r'^serial\.?no\.?',      # Matches "Serial No", "Serial. No", etc.
                r'^serial number$',      # <-- Added: exact match for "serial number"
                r'^#',                   # Matches columns starting with "#"
                r'^no\.?',               # Matches "No", "No.", etc.
                r'^item\.?no\.?',        # Matches "Item No", "Item. No", etc.
                r'^entry\.?no\.?'  
            ]

        
        normalized_col = column_name.strip().lower()
        normalized_col = re.sub(r'[^\w\s]', '', normalized_col)
        normalized_col = re.sub(r'\s+', '', normalized_col)
        
        for pattern in serial_patterns:
            if re.match(pattern, normalized_col):
                return True
        
        if normalized_col == 'sno':
            return True
            
        return False

    def get_smart_mapping_suggestion(self, column_name):
        """Get smart mapping suggestion for a column based on its name and content"""
        col_lower = column_name.lower().strip()
        
        if self.is_serial_column(column_name):
            return "Serial Number"
        
        mapping_patterns = {
            'name': ['name', 'customer_name', 'client_name', 'vendor_name', 'full_name'],
            'email': ['email', 'email_id', 'e_mail', 'mail', 'email_address'],
            'phone': ['phone', 'mobile', 'contact', 'tel', 'telephone', 'cell', 'phone_number'],
            'address': ['address', 'location', 'addr', 'street', 'city', 'floor', 'zone'],
            'product': ['product', 'item', 'article', 'goods', 'merchandise', 'description'],
            'category': ['category', 'type', 'class', 'group', 'dept', 'department'],
            'price': ['price', 'cost', 'amount', 'value', 'rate', 'unit_price', 'total'],
            'date': ['date', 'created', 'modified', 'timestamp', 'time'],
            'id': ['id', 'code', 'ref', 'reference', 'key']
        }
        
        clean_col = re.sub(r'[^\w]', '', col_lower)
        
        for master_label, patterns in mapping_patterns.items():
            for pattern in patterns:
                if clean_col == pattern or pattern in clean_col:
                    return master_label.title()
        
        return column_name

    def create_mapping_table(self, parent_frame):
        """FIXED: Create the column mapping table with preserved order"""
        # Create scrollable container for mapping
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
        
        # Mouse wheel scrolling
        def on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", on_mousewheel)
        
        self.mapping_vars = {}
        existing_fields = self.get_existing_fields()
        combined_labels = list(set(existing_fields + self.master_labels + list(self.df.columns)))

        # Header row - use pack instead of grid
        header_frame = tk.Frame(map_frame, bg="#e0e0e0", relief=tk.RAISED, bd=1)
        header_frame.pack(fill="x", padx=2, pady=2)
        
        tk.Label(header_frame, text="Source Column", font=("Arial", 12, "bold"), bg="#e0e0e0", width=25).pack(side="left", padx=5)
        tk.Label(header_frame, text="Map To", font=("Arial", 12, "bold"), bg="#e0e0e0", width=25).pack(side="left", padx=5)
        tk.Label(header_frame, text="Sample Data", font=("Arial", 12, "bold"), bg="#e0e0e0", width=30).pack(side="left", padx=5)

        # FIXED: Use original column order if available, otherwise use dataframe column order
        columns_to_display = self.original_column_order if self.original_column_order else list(self.df.columns)
        
        for idx, col in enumerate(columns_to_display):
            # Skip if column doesn't exist in current dataframe
            if col not in self.df.columns:
                continue
                
            # Row frame - use pack for all rows
            row_frame = tk.Frame(map_frame, bg="#f9f9f9" if idx % 2 == 0 else "#ffffff", relief=tk.RIDGE, bd=1)
            row_frame.pack(fill="x", padx=2, pady=1)
            
            # Source column name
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
            
            # Sample data preview
            sample_data = str(self.df[col].iloc[0]) if len(self.df) > 0 else "No data"
            if len(sample_data) > 40:
                sample_data = sample_data[:37] + "..."
            sample_label = tk.Label(row_frame, text=sample_data, font=("Arial", 10), 
                                  bg="#f0f0f0", relief=tk.SUNKEN, anchor="w", width=30)
            sample_label.pack(side="left", padx=5)

    def refresh_mapping(self):
        """Refresh the mapping interface"""
        if self.df is not None:
            self.show_enhanced_mapping_ui()
            messagebox.showinfo("Refresh Complete", "Mapping interface has been refreshed!")
        else:
            messagebox.showwarning("No Data", "Please upload a file first.")

    def switch_table(self, table_index):
        """Switch to different product table and refresh mapping"""
        self.selected_table_index = table_index
        self.df = self.product_tables[table_index]['dataframe']
        
        # Re-add images to dataframe if available
        if self.pdf_images and self.df is not None:
            self.add_images_to_dataframe()
        
        # FIXED: Calculate totals and preserve order when switching tables
        if self.df is not None and not self.df.empty:
            self.df = self.calculate_total_values(self.df)
            self.preserve_column_order()
        
        # Refresh the mapping UI with new table
        self.show_enhanced_mapping_ui()

    def validate_mapping(self):
        """Validate that no two columns are mapped to the same field"""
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
        """Encode image files to base64 with proper error handling"""
        def encode_image(row_index, path):
            if not isinstance(path, str) or not path.strip():
                return None
                
            path = path.strip()
            
            if os.path.isabs(path):
                full_path = path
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

        # Handle image encoding
        if "Image" in mapped_df.columns:
            if self.file_type == "excel":
                pass  # Already processed
            elif self.file_type == "pdf":
                pass  # Already processed with base64 encoding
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
                
                # Add extracted vendor details if available
                if self.vendor_details:
                    record['extracted_vendor_details'] = self.vendor_details
                
                # Add header information for Excel files
                if self.header_info:
                    record['header_info'] = self.header_info
                
                # Add separated headers information
                if self.separated_headers:
                    record['separated_headers'] = self.separated_headers
                
                # Add table information for PDFs
                if self.product_tables:
                    record['pdf_table_info'] = {
                        'total_tables_found': len(self.product_tables),
                        'selected_table_index': self.selected_table_index,
                        'table_description': self.product_tables[self.selected_table_index]['description'] if self.selected_table_index < len(self.product_tables) else 'Unknown'
                    }
                
                # NEW: Add PDF image information
                if self.pdf_images:
                    record['pdf_images_info'] = {
                        'total_images_extracted': sum(len(page_images) for page_images in self.pdf_images.values()),
                        'pages_with_images': len(self.pdf_images),
                        'selected_pages': self.selected_pages
                    }
                
                # FIXED: Add column order information
                if self.original_column_order:
                    record['original_column_order'] = self.original_column_order
                
            collection.insert_many(records)
            
            self.visible_attributes = []
            
            messagebox.showinfo("Success", 
                f"✅ Data successfully saved for vendor '{vendor}'!\n"
                f"📊 Records saved: {len(records)}\n"
                f"📄 Headers detected: {len(self.separated_headers) if self.separated_headers else 'N/A'}\n"
                f"📋 Vendor details: {'Extracted' if self.vendor_details else 'Manual entry'}\n"
                f"📑 Product tables found: {len(self.product_tables) if self.product_tables else 'N/A'}\n"
                f"🖼️ Images extracted: {sum(len(p) for p in self.pdf_images.values()) if self.pdf_images else 'N/A'}\n"
                f"🔢 Total calculations: Fixed to show actual values\n"
                "Click 'View Data' to see the records.")
            
            self.update_vendor_dropdown()
            self.clear_dynamic_frame()
            
            # Enhanced success message with details
            success_frame = tk.Frame(self.dynamic_frame, bg="#dff0d8", relief=tk.RIDGE, bd=2)
            success_frame.pack(fill="x", padx=20, pady=50)
            
            tk.Label(success_frame, text="✅ Data Successfully Saved!", 
                    font=("Arial", 16, "bold"), bg="#dff0d8", fg="#3c763d").pack(pady=10)
            
            details_text = f"Vendor: {vendor}\nRecords: {len(records)}"
            if self.vendor_details:
                details_text += f"\nExtracted Details: {len(self.vendor_details)} fields"
            if self.separated_headers:
                details_text += f"\nHeader Sections: {len(self.separated_headers)}"
            if self.product_tables:
                details_text += f"\nTables Processed: {len(self.product_tables)}"
            if self.pdf_images:
                total_images = sum(len(page_images) for page_images in self.pdf_images.values())
                details_text += f"\nImages Extracted: {total_images}"
            details_text += f"\n✅ Total calculations: FIXED"
            details_text += f"\n✅ Column order: PRESERVED"
                
            tk.Label(success_frame, text=details_text, font=("Arial", 12), 
                    bg="#dff0d8", fg="#3c763d").pack(pady=5)
            
            tk.Label(success_frame, text="Click the 'View Data' button above to see the records.", 
                    font=("Arial", 11), bg="#dff0d8", fg="#666").pack(pady=5)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save data:\n{e}")

    def show_attribute_visibility_popup(self):
        """Show popup to select which attributes should be visible with refresh button"""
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
        
        # Header with refresh button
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
                    if key not in ['_id', 'vendor_name']:
                        attributes.add(key)
            
            # FIXED: Try to get original column order from saved data
            sample_record = collection.find_one({"vendor_name": vendor})
            if sample_record and 'original_column_order' in sample_record:
                original_order = sample_record['original_column_order']
                # Order attributes based on original column order, then add remaining
                ordered_attributes = []
                for col in original_order:
                    if col in attributes:
                        ordered_attributes.append(col)
                        attributes.remove(col)
                # Add remaining attributes
                ordered_attributes.extend(sorted(attributes))
                attributes = ordered_attributes
            else:
                attributes = sorted(attributes)
                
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
        """Refresh the attribute visibility popup"""
        popup.destroy()
        self.show_attribute_visibility_popup()

    def set_all_visibility(self, visible):
        """Helper method to select/deselect all attributes"""
        for var in self.attribute_visibility.values():
            var.set(visible)

    def save_visibility_and_refresh(self, popup):
        self.visible_attributes = [attr for attr, var in self.attribute_visibility.items() if var.get()]
        popup.destroy()
        self.display_data_from_db()

    def is_valid_image_value(self, value):
        """FIXED: Better validation for image values"""
        if value is None:
            return False
        
        if isinstance(value, str):
            lower_val = value.lower().strip()
            if lower_val in ['', 'none', 'null', 'nan', 'n/a', 'na']:
                return False
            # FIXED: Check if it looks like base64 data
            if len(value) < 10:  # Too short to be valid image data
                return False
            try:
                # Try to decode as base64 to validate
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
        """Display ONLY the clean data table when viewing data (no vendor details or PDF processing info)"""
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

            # Show ONLY the clean data table (no vendor details, no PDF processing sections)
            self.create_clean_data_display(records, vendor)
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to fetch data:\n{e}")

    def show_no_data_message(self, vendor):
        """Show no data found message with refresh options"""
        no_data_frame = tk.Frame(self.dynamic_frame, bg="#fff8e1")
        no_data_frame.pack(fill="both", expand=True, padx=20, pady=50)
        
        tk.Label(no_data_frame, text=f"No data found for vendor '{vendor}'", 
                 font=("Arial", 14), bg="#fff8e1").pack(pady=20)
        
        # Add refresh options
        refresh_frame = tk.Frame(no_data_frame, bg="#fff8e1")
        refresh_frame.pack(pady=10)
        
        tk.Button(refresh_frame, text="🔄 Refresh Data", font=("Arial", 12), 
                 bg="#2196f3", fg="white", command=self.display_data_from_db).pack(side=tk.LEFT, padx=5)
        tk.Button(refresh_frame, text="🔄 Reload Vendors", font=("Arial", 12), 
                 bg="#ff9800", fg="white", command=self.update_vendor_dropdown).pack(side=tk.LEFT, padx=5)
        tk.Button(refresh_frame, text="📤 Upload New File", font=("Arial", 12), 
                 bg="#4caf50", fg="white", command=self.upload_file).pack(side=tk.LEFT, padx=5)

    def create_clean_data_display(self, records, vendor):
        """FIXED: Create clean data display showing only the table with proper structure and preserved order"""
        # FIXED: Get original column order from saved data if available
        sample_record = records[0] if records else {}
        if 'original_column_order' in sample_record:
            saved_column_order = sample_record['original_column_order']
            available_columns = set(sample_record.keys()) - {...}
            ordered_columns = []
            for col in saved_column_order:
                if col in available_columns:
                    ordered_columns.append(col)
                    available_columns.remove(col)
            ordered_columns.extend(sorted(available_columns))
        
            if not self.visible_attributes:
                self.visible_attributes = ordered_columns
            
            # ===== ADD THIS BLOCK STARTING HERE =====
            # Reorder to put Serial Number and Product first
                preferred_order = ['Serial Number', 'Product']
                reordered_attributes = []
            
            # Add preferred columns if they exist
                for col in preferred_order:
                    if col in self.visible_attributes:
                        reordered_attributes.append(col)
            
            # Add remaining columns
                for col in self.visible_attributes:
                    if col not in preferred_order:
                        reordered_attributes.append(col)
            
                self.visible_attributes = reordered_attributes
                
        else:
            # Set default visible attributes if none selected
            if not self.visible_attributes:
                self.visible_attributes = [key for key in records[0].keys() 
                                          if key not in ['_id', 'vendor_name', 'extracted_vendor_details', 
                                                        'header_info', 'separated_headers', 'pdf_table_info', 
                                                        'pdf_images_info', 'original_column_order']]
        
        # Create main data display container with clean header
        data_container = tk.Frame(self.dynamic_frame, bg="#fff8e1")
        data_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Clean header with title and controls
        header_frame = tk.Frame(data_container, bg="#2196f3", pady=10)
        header_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Title
        title_frame = tk.Frame(header_frame, bg="#2196f3")
        title_frame.pack(fill=tk.X, padx=10)
        
        tk.Label(title_frame, text=f"📊 Data Table: {vendor}", 
                font=("Arial", 16, "bold"), bg="#2196f3", fg="white").pack(side=tk.LEFT)
        
        tk.Label(title_frame, text=f"({len(records)} records, {len(self.visible_attributes)} columns)", 
                font=("Arial", 12), bg="#2196f3", fg="white").pack(side=tk.LEFT, padx=20)
        
        # FIXED: Add column order status
        order_status = "✅ PDF Order Preserved" if 'original_column_order' in sample_record else "⚠️ Default Order"
        tk.Label(title_frame, text=order_status, 
                font=("Arial", 11), bg="#2196f3", fg="yellow").pack(side=tk.RIGHT, padx=10)
        
        # Control buttons
        controls_frame = tk.Frame(header_frame, bg="#2196f3")
        controls_frame.pack(fill=tk.X, padx=10, pady=(10, 0))
        
        tk.Button(controls_frame, text="🔄 Refresh", font=("Arial", 10), 
                 bg="white", fg="#2196f3", command=self.display_data_from_db).pack(side=tk.LEFT, padx=5)
        tk.Button(controls_frame, text="⚙️ Select Columns", font=("Arial", 10), 
                 bg="white", fg="#2196f3", command=self.show_attribute_visibility_popup).pack(side=tk.LEFT, padx=5)
        tk.Button(controls_frame, text="📤 Upload New", font=("Arial", 10), 
                 bg="white", fg="#2196f3", command=self.upload_file).pack(side=tk.LEFT, padx=5)
        
        # FIXED: Create properly structured data table
        self.create_fixed_data_table(records, data_container)

    def create_fixed_data_table(self, records, container):
        """FIXED: Create properly structured data table with improved layout"""
        # Create table container with scrollbars
        table_frame = tk.Frame(container, bg="#fff8e1", relief=tk.RIDGE, bd=2)
        table_frame.pack(fill=tk.BOTH, expand=True)
        
        # Create canvas with scrollbars for the table
        canvas = tk.Canvas(table_frame, bg="white", highlightthickness=0)
        v_scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=canvas.yview)
        h_scrollbar = ttk.Scrollbar(table_frame, orient="horizontal", command=canvas.xview)
        
        # Configure scrollbars
        canvas.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)
        
        # Pack scrollbars
        v_scrollbar.pack(side="right", fill="y")
        h_scrollbar.pack(side="bottom", fill="x")
        canvas.pack(side="left", fill="both", expand=True)
        
        # Create scrollable content frame
        table_content_frame = tk.Frame(canvas, bg="white")
        canvas_window = canvas.create_window((0, 0), window=table_content_frame, anchor="nw")
        
        # FIXED: Create table structure using grid for better alignment
        self.create_table_grid(table_content_frame, records)
        
        # Configure scrolling
        def configure_scroll_region(event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            # Adjust canvas window width to content
            content_width = table_content_frame.winfo_reqwidth()
            canvas_width = canvas.winfo_width()
            if content_width > canvas_width:
                canvas.itemconfig(canvas_window, width=content_width)
            else:
                canvas.itemconfig(canvas_window, width=canvas_width)
        
        table_content_frame.bind("<Configure>", configure_scroll_region)
        canvas.bind("<Configure>", configure_scroll_region)
        
        # Mouse wheel scrolling
        def on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        def on_shift_mousewheel(event):
            canvas.xview_scroll(int(-1*(event.delta/120)), "units")
        
        canvas.bind_all("<MouseWheel>", on_mousewheel)
        canvas.bind_all("<Shift-MouseWheel>", on_shift_mousewheel)

    def create_table_grid(self, parent, records):
        """FIXED: Create table using grid layout for proper structure"""
        # Create header row
        header_frame = tk.Frame(parent, bg="white")
        header_frame.pack(fill="x", pady=2)
        
        # Column headers with fixed width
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
            
            # Alternate row colors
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
        """FIXED: Display text cell with proper formatting"""
        text = str(value) if value is not None else ""
        if len(text) > 80:
            text = text[:77] + "..."
        
        # Create scrollable text widget for long content
        if len(str(value)) > 80:
            # For long text, create a text widget with scrollbar
            text_widget = tk.Text(cell_frame, font=("Arial", 9), bg=bg_color, 
                                 wrap=tk.WORD, height=3, width=18)
            text_widget.pack(fill="both", expand=True, padx=2, pady=2)
            text_widget.insert("1.0", str(value))
            text_widget.config(state="disabled")  # Make read-only
        else:
            # For short text, use a label
            text_label = tk.Label(cell_frame, text=text, font=("Arial", 9), 
                                bg=bg_color, wraplength=140, justify="left")
            text_label.pack(fill="both", expand=True, padx=2, pady=2)

    def display_image_cell_fixed(self, cell_frame, image_data, row_idx, col_idx):
        """FIXED: Display image cell with proper error handling and visibility"""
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
            elif isinstance(image_data, str) and len(image_data) > 10:  # FIXED: Better string validation
                if self.is_valid_image_value(image_data):
                    images = [("image", image_data)]
            
            if not images:
                no_img_label = tk.Label(cell_frame, text="No Valid Images", 
                                       font=("Arial", 9), fg="gray", bg=cell_frame['bg'])
                no_img_label.pack(expand=True)
                return
            
            self.tree_image_data[(row_idx, col_idx)] = images
            
            # FIXED: Display first image thumbnail with better error handling
            img_name, img_data = images[0]
            try:
                # FIXED: Better image decoding and processing
                if isinstance(img_data, str):
                    image_bytes = base64.b64decode(img_data)
                    image = Image.open(BytesIO(image_bytes))
                    
                    # FIXED: Better thumbnail creation
                    image.thumbnail((60, 60), Image.LANCZOS)
                    photo = ImageTk.PhotoImage(image)
                    
                    img_label = tk.Label(cell_frame, image=photo, cursor="hand2", bg=cell_frame['bg'])
                    img_label.image = photo  # Keep reference
                    img_label.pack(pady=2)
                    
                    # Click to view all images
                    img_label.bind("<Button-1>", lambda e, r=row_idx, c=col_idx: self.show_all_images(r, c))
                    
                    # Show count if multiple images
                    if len(images) > 1:
                        count_label = tk.Label(cell_frame, text=f"({len(images)} images)", 
                                             font=("Arial", 8), fg="blue", bg=cell_frame['bg'])
                        count_label.pack()
                    else:
                        click_label = tk.Label(cell_frame, text="Click to view", 
                                             font=("Arial", 8), fg="blue", bg=cell_frame['bg'])
                        click_label.pack()
                else:
                    error_label = tk.Label(cell_frame, text="Invalid Image Data", 
                                         font=("Arial", 8), fg="red", bg=cell_frame['bg'])
                    error_label.pack(expand=True)
                        
            except Exception as img_error:
                print(f"Error displaying image: {img_error}")
                error_label = tk.Label(cell_frame, text="Image Load Error", 
                                     font=("Arial", 8), fg="red", bg=cell_frame['bg'])
                error_label.pack(expand=True)
                
        except Exception as e:
            print(f"Error in image cell: {e}")
            error_label = tk.Label(cell_frame, text="Cell Error")
            error_label.pack(expand=True)

    def show_all_images(self, row_idx, col_idx):
        """Show all images in a popup window"""
        images = self.tree_image_data.get((row_idx, col_idx), [])
        if not images:
            messagebox.showinfo("No Images", "No images to display.")
            return
            
        popup = tk.Toplevel(self.root)
        popup.title("Image Viewer")
        popup.geometry("800x600")
        popup.configure(bg="#f0f0f0")
        
        # Header
        header_frame = tk.Frame(popup, bg="#f0f0f0")
        header_frame.pack(fill="x", padx=10, pady=5)
        
        tk.Label(header_frame, text=f"Images ({len(images)} total)", 
                font=("Arial", 14, "bold"), bg="#f0f0f0").pack(side="left")
        
        # Scrollable content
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
        
        # Display images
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
        
        # Mouse wheel scrolling
        def on_popup_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", on_popup_mousewheel)
        
        # Close button
        tk.Button(popup, text="Close", command=popup.destroy, 
                 bg="#f44336", fg="white", font=("Arial", 11)).pack(pady=10)


if __name__ == "__main__":
    root = tk.Tk()
    app = EnhancedVendorApp(root)
    root.mainloop()