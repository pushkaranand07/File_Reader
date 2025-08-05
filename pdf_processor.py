import pandas as pd
import pdfplumber
import fitz  # PyMuPDF
import re
from datetime import datetime
import os
from io import BytesIO
from collections import defaultdict

class PDFProcessor:
    """
    Clean PDF processing class without GUI or database dependencies
    """
    
    def __init__(self):
        # Enhanced header mapping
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
            "unit cost": "Rate", "amount": "Rate", "value": "Rate"
        }
        
        self.COMMON_HEADERS = list(self.HEADER_MAP.keys())
        
        self.vendor_details = {
            "Vendor Name": "",
            "Phone": "",
            "Address": "",
            "Date": ""
        }

    def clean_header_cell(self, cell):
        """Improved header cleaning with better handling"""
        if cell is None:
            return ""
        cell = str(cell).strip().replace('\n', ' ').replace('\r', ' ')
        cell_clean = re.sub(r'[^\w\s.%/()-]', '', cell.lower())
        cell_clean = ' '.join(cell_clean.split())
        return cell_clean

    def extract_text_with_pymupdf(self, file_path_or_content):
        """Text extraction for vendor details"""
        if isinstance(file_path_or_content, (str, os.PathLike)):
            # File path
            with open(file_path_or_content, 'rb') as f:
                pdf_bytes = f.read()
        else:
            # Byte content
            pdf_bytes = file_path_or_content
            
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pages_text = []
        for i, page in enumerate(doc, start=1):
            text = page.get_text("text")
            pages_text.append(text)
        doc.close()
        return "\n".join(pages_text)

    def extract_vendor_details(self, text):
        """Extract vendor details from text using patterns"""
        details = {
            "Vendor Name": "",
            "Phone": "",
            "Address": "",
            "Date": ""
        }
        
        # Vendor name patterns
        name_patterns = [
            r"vendor\s*[:]?\s*(.+)",
            r"supplier\s*[:]?\s*(.+)",
            r"company\s*[:]?\s*(.+)",
            r"^(.+?)\n"
        ]
        
        # Phone patterns
        phone_patterns = [
            r"\b\d{3}[-.\\s]?\d{3}[-.\\s]?\d{4}\b",
            r"\b\d{2}[-.\\s]?\d{8}\b",
            r"\b\d{4}[-.\\s]?\d{6,7}\b"
        ]
        
        # Date patterns
        date_patterns = [
            r"\b\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\b",
            r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]* \d{1,2}, \d{4}\b"
        ]
        
        # Extract vendor name
        for pattern in name_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                details["Vendor Name"] = match.group(1).strip()
                break
        
        # Extract phone
        for pattern in phone_patterns:
            match = re.search(pattern, text)
            if match:
                details["Phone"] = match.group(0).strip()
                break
        
        # Extract date
        for pattern in date_patterns:
            match = re.search(pattern, text)
            if match:
                details["Date"] = match.group(0).strip()
                break
        
        return details

    def pad_row(self, row, target_length):
        """Pad row to match target length"""
        if len(row) >= target_length:
            return row[:target_length]
        return row + [''] * (target_length - len(row))

    def valid_data_row(self, row):
        """Check if row has valid data"""
        non_empty = sum(1 for cell in row if cell and str(cell).strip())
        return non_empty >= 2

    def extract_tables_with_pdfplumber_enhanced(self, file_path_or_content):
        """Enhanced table extraction with better handling"""
        tables_raw = []
        
        if isinstance(file_path_or_content, (str, os.PathLike)):
            # File path
            with open(file_path_or_content, 'rb') as f:
                pdf_bytes = f.read()
        else:
            # Byte content
            pdf_bytes = file_path_or_content
            
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                # Try different table extraction settings
                table_settings = [
                    {},  # Default settings
                    {"vertical_strategy": "lines", "horizontal_strategy": "lines"},
                    {"vertical_strategy": "text", "horizontal_strategy": "text"},
                    {"snap_tolerance": 5},
                    {"join_tolerance": 3}
                ]
                
                best_tables = []
                for settings in table_settings:
                    try:
                        page_tables = page.extract_tables(table_settings=settings)
                        if page_tables and len(page_tables) > len(best_tables):
                            best_tables = page_tables
                    except:
                        continue
                
                # Process the best tables found
                for table_idx, table in enumerate(best_tables):
                    if not table or len(table) < 2:
                        continue
                    
                    # Find header row
                    header_row = None
                    header_row_idx = 0
                    
                    for i, row in enumerate(table[:3]):  # Check first 3 rows
                        cleaned_row = [self.clean_header_cell(cell) for cell in row]
                        if any(header in cleaned_row for header in self.COMMON_HEADERS):
                            header_row = cleaned_row
                            header_row_idx = i
                            break
                    
                    if not header_row:
                        header_row = [self.clean_header_cell(cell) for cell in table[0]]
                        header_row_idx = 0
                    
                    # Clean header
                    final_header = []
                    for i, cell in enumerate(header_row):
                        if cell and cell.strip():
                            final_header.append(cell)
                        else:
                            final_header.append(f"column_{i+1}")
                    
                    # Extract data rows
                    data_rows = []
                    for row in table[header_row_idx + 1:]:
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

    def merge_tables_by_col_count(self, tables_raw):
        """Merge tables with similar column counts"""
        if not tables_raw:
            return []
        
        # Group by column count
        col_groups = defaultdict(list)
        for table in tables_raw:
            col_groups[table["col_count"]].append(table)
        
        # Find the group with most tables or highest column count
        best_group = max(col_groups.values(), key=lambda x: (len(x), x[0]["col_count"]))
        
        if len(best_group) == 1:
            return best_group[0]["data_rows"], best_group[0]["header"]
        
        # Merge tables in the best group
        merged_header = best_group[0]["header"]
        merged_data = []
        
        for table in best_group:
            merged_data.extend(table["data_rows"])
        
        return merged_data, merged_header

    def process_pdf_enhanced(self, file_path_or_content):
        """Enhanced PDF processing combining both approaches"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_path_or_content)
            vendor_details = self.extract_vendor_details(full_text)
            
            # Extract tables with enhanced logic
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_path_or_content)
            
            if not tables_raw:
                return pd.DataFrame(), vendor_details
            
            # Merge and process tables
            merged_tables, merged_header = self.merge_tables_by_col_count(tables_raw)
            
            if not merged_tables:
                return pd.DataFrame(), vendor_details
            
            # Create DataFrame
            df = pd.DataFrame(merged_tables, columns=merged_header)
            df = df.dropna(how='all').reset_index(drop=True)
            
            # Apply header mapping
            mapped_columns = {}
            for col in df.columns:
                clean_col = self.clean_header_cell(col)
                if clean_col in self.HEADER_MAP:
                    mapped_columns[col] = self.HEADER_MAP[clean_col]
            
            if mapped_columns:
                df = df.rename(columns=mapped_columns)
            
            # Clean numeric columns
            for col in df.columns:
                if any(keyword in col.lower() for keyword in ['rate', 'price', 'amount', 'cost', 'qty', 'quantity']):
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
            raise Exception(f"Could not process PDF: {e}")

    def process_pdf(self, file_content, vendor_name=""):
        """Process PDF and extract both vendor details and table data"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_content)
            vendor_details = self.extract_vendor_details(full_text)
            
            # Override vendor name if provided
            if vendor_name:
                vendor_details["Vendor Name"] = vendor_name
            
            # Extract tables
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_content)
            
            # Process tables into DataFrame format
            processed_tables = []
            for table_info in tables_raw:
                if table_info["data_rows"]:
                    df = pd.DataFrame(table_info["data_rows"], columns=table_info["header"])
                    df = df.dropna(how='all').reset_index(drop=True)
                    
                    processed_tables.append({
                        "page": table_info["page"],
                        # "table_index": table_info["table_index"],
                        # "dataframe": df,
                        "data": df.to_dict('records')
                    })
            
            return {
                "vendor_details": vendor_details,
                "tables": processed_tables,
                "total_tables": len(processed_tables)
            }
            
        except Exception as e:
            raise Exception(f"Error processing PDF: {str(e)}")

    def extract_tables_with_pdfplumber(self, file_content):
        """Extract tables from PDF using pdfplumber (simple version)"""
        tables = []
        
        with pdfplumber.open(BytesIO(file_content)) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                page_tables = page.extract_tables()
                
                for table_idx, table in enumerate(page_tables):
                    if table and len(table) > 1:  # At least header + 1 data row
                        tables.append({
                            "page": page_num,
                            "table_index": table_idx,
                            "data": table
                        })
        
        return tables
