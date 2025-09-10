import pandas as pd
import base64
import os
import re
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
import json
from datetime import datetime
import numpy as np
from typing import Dict, List, Optional

class ExcelProcessor:
    """
    Clean Excel processing class without GUI or database dependencies
    """
    
    def __init__(self):
        self.master_labels = [
            "Name", "Email", "Phone", "Address", "Product", "Date", 
            "Price", "Category", "ID", "Image", "Serial Number"
        ]
        
        # Enhanced column mapping patterns
        self.enhanced_patterns = {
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
                r'phone', r'mobile', r'contact', r'tel', r'telephone', r'cell',
                r'ph\.?no\.?', r'mob\.?no\.?', r'contact\.?no\.?'
            ],
            'Address': [
                r'address', r'location', r'place', r'addr', r'locality'
            ],
            'Product': [
                r'product', r'item', r'goods', r'article', r'commodity',
                r'description', r'desc', r'particular', r'specification'
            ],
            'Date': [
                r'date', r'time', r'created', r'modified', r'updated', r'timestamp'
            ],
            'Price': [  # Using Price as the standard term, includes rate patterns
                r'rate', r'price', r'cost', r'amount', r'value',
                r'rs\.?', r'inr', r'rupees', r'₹', r'unit price', r'unit rate',
                r'selling price', r'selling rate'
            ],
            'Category': [
                r'category', r'type', r'class', r'group', r'kind', r'sort'
            ],
            'ID': [
                r'^id$', r'identifier', r'key', r'code', r'ref', r'reference'
            ]
        }

    def clean_and_validate_dataframe(self, df):
        """Clean the dataframe by handling NaN, None, and invalid values"""
        try:
            # Check for price and rate columns
            price_patterns = ['price', 'unit price', 'selling price']
            rate_patterns = ['rate', 'unit rate', 'selling rate']
            
            # Check if both price and rate exist
            has_price = any(any(pattern in col.lower() for pattern in price_patterns) for col in df.columns)
            has_rate = any(any(pattern in col.lower() for pattern in rate_patterns) for col in df.columns)
            
            # If both exist, or if only one exists, standardize to 'rate'
            if has_price or has_rate:
                for col in df.columns:
                    col_lower = col.lower().strip()
                    if any(pattern in col_lower for pattern in price_patterns + rate_patterns):
                        df = df.rename(columns={col: 'rate'})
            
            # Check if rate column exists after renaming
            has_rate = 'rate' in df.columns
            
            if has_price:
                # If price exists, remove any columns with 'total'
                df = df.loc[:, ~df.columns.str.contains('total', case=False)]
            
            # Remove rows with 'total' for clean data
            df = df[~df.apply(lambda x: x.astype(str).str.contains('total', case=False, na=False)).any(axis=1)]

            # Replace various forms of NaN/None/empty with proper values
            df = df.replace(['nan', 'NaN', 'None', 'null', 'NULL', ''], np.nan)
            
            # For numeric columns, ensure they're properly typed
            for col in df.columns:
                col_lower = str(col).lower()
                # Check if this is likely a numeric column
                if any(keyword in col_lower for keyword in ['price', 'cost', 'amount', 'value', 'qty', 'quantity', 'rate']):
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

    def extract_numeric_value(self, value):
        """Extract numeric value from string"""
        if pd.isna(value) or value == '':
            return None
        
        try:
            # If already numeric, return as is
            if isinstance(value, (int, float)):
                return float(value)
            
            # Convert to string and clean
            str_val = str(value).strip()
            
            # Remove currency symbols and common prefixes
            str_val = re.sub(r'[₹$€£¥,\s]', '', str_val)
            
            # Extract number using regex
            match = re.search(r'[-+]?(\d+\.?\d*)', str_val)
            if match:
                return float(match.group())
            
            return None
        except:
            return None

    def calculate_total_values(self, df):
        """Calculate total values for amount columns"""
        try:
            for col in df.columns:
                col_lower = str(col).lower()
                if any(kw in col_lower for kw in ['total', 'amount', 'amt', 'value', 'sum']):
                    # Check if column already has valid numeric values
                    valid_numeric = df[col].apply(lambda x: isinstance(x, (int, float)) and not pd.isna(x))
                    
                    if not valid_numeric.any():
                        # Try to calculate from qty * rate
                        qty_cols = [c for c in df.columns if any(kw in str(c).lower() for kw in ['qty', 'quantity', 'units'])]
                        price_cols = [c for c in df.columns if any(kw in str(c).lower() for kw in ['rate', 'price', 'cost', 'unit_price'])]
                        
                        if qty_cols and price_cols:
                            qty_col = qty_cols[0]
                            price_col = price_cols[0]
                            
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

    def get_enhanced_smart_mapping_suggestion(self, column_name):
        """Get smart mapping suggestion for column"""
        col_lower = column_name.lower().strip()
        clean_col = re.sub(r'[^\w]', '', col_lower)
        
        best_match = column_name
        best_score = 0
        
        for master_label, patterns in self.enhanced_patterns.items():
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

    def detect_excel_headers(self, content, sheet_name: Optional[str] = None):
        """Enhanced function to detect proper headers in Excel file"""
        try:
            # Load workbook to analyze structure
            wb = load_workbook(BytesIO(content), data_only=True)
            
            # Use specified sheet or active sheet
            if sheet_name and sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                print(f"Analyzing headers in sheet: {sheet_name}")
            else:
                ws = wb.active
                print(f"Analyzing headers in active sheet: {ws.title}")
            
            # Get all rows with data
            data_rows = []
            for row in ws.iter_rows(values_only=True, max_row=10):  # Check first 10 rows
                if any(cell for cell in row if cell is not None and str(cell).strip()):
                    data_rows.append([str(cell).strip() if cell is not None else '' for cell in row])
            
            if not data_rows:
                return None, 0
            
            # Score each row as potential header
            best_score = 0
            best_header_row = 0
            
            for row_idx, row in enumerate(data_rows):
                score = 0
                non_empty_cells = sum(1 for cell in row if cell)
                
                # Check for common header patterns
                for cell in row:
                    if cell:
                        cell_lower = cell.lower()
                        # Common header keywords
                        if any(keyword in cell_lower for keyword in ['name', 'id', 'date', 'price', 'qty', 'description', 'serial', 'no']):
                            score += 2
                        # Check if it looks like a header (not purely numeric)
                        if not cell.replace('.', '').replace(',', '').isdigit():
                            score += 1
                
                # Bonus for having multiple non-empty cells
                if non_empty_cells >= 3:
                    score += non_empty_cells
                
                if score > best_score and non_empty_cells >= 2:
                    best_score = score
                    best_header_row = row_idx
            
            return data_rows[best_header_row] if best_score > 0 else None, best_header_row
            
        except Exception as e:
            print(f"Error detecting headers: {e}")
            return None, 0

    def read_excel_with_proper_headers(self, content, sheet_name: Optional[str] = None):
        """Read Excel file with enhanced header detection"""
        try:
            # Step 1: Detect header row
            detected_headers, header_row_idx = self.detect_excel_headers(content, sheet_name)
            
            if detected_headers:
                print(f"Detected headers at row {header_row_idx}: {detected_headers}")
                
                # Step 2: Read Excel starting from the detected header row
                df = pd.read_excel(
                    BytesIO(content), 
                    engine='openpyxl',
                    sheet_name=sheet_name,
                    header=header_row_idx,
                    dtype=str  # Read as string first to preserve data
                )
                
                # Handle case where sheet_name doesn't exist (returns dict)
                if isinstance(df, dict):
                    first_sheet = list(df.keys())[0]
                    df = df[first_sheet]
                
                # Clean column names
                df.columns = [str(col).strip() if col else f"Column_{i+1}" for i, col in enumerate(df.columns)]
                
                # Remove completely empty rows
                df = df.dropna(how='all').reset_index(drop=True)
                
                print(f"Successfully read Excel with detected headers: {list(df.columns)}")
                return df
            
        except Exception as e:
            print(f"Error in enhanced Excel reading: {e}")
        
        # Fallback to standard reading
        try:
            df = pd.read_excel(BytesIO(content), engine='openpyxl', sheet_name=sheet_name, dtype=str)
            
            # Handle case where sheet_name doesn't exist (returns dict)
            if isinstance(df, dict):
                first_sheet = list(df.keys())[0]
                df = df[first_sheet]
            
            df.columns = [f"Column_{i+1}" for i in range(len(df.columns))]
            df = df.dropna(how='all').reset_index(drop=True)
            print(f"Used default column names: {list(df.columns)}")
            return df
            
        except Exception as e:
            print(f"Error in fallback Excel reading: {e}")
            return pd.DataFrame()

    def extract_images_from_excel(self, content: bytes) -> List[Dict]:
        """Extract images from Excel file and return as base64 encoded strings"""
        try:
            wb = load_workbook(BytesIO(content), data_only=True)
            ws = wb.active
            images = []
            
            for img in ws._images:
                try:
                    # Get image position
                    if isinstance(img.anchor, OneCellAnchor):
                        col = img.anchor._from.col
                        row = img.anchor._from.row
                    elif isinstance(img.anchor, TwoCellAnchor):
                        col = img.anchor._from.col
                        row = img.anchor._from.row
                    else:
                        continue
                    
                    # Get image data
                    img_data = img._data()
                    base64_data = base64.b64encode(img_data).decode('utf-8')
                    
                    # Determine format
                    img_format = 'png'
                    if img_data.startswith(b'\xff\xd8'):
                        img_format = 'jpeg'
                    elif img_data.startswith(b'GIF'):
                        img_format = 'gif'
                        
                    images.append({
                        "row": row + 1,  # Convert to 1-indexed
                        "column": get_column_letter(col + 1),  # Convert to letter
                        "base64_data": base64_data,
                        "format": img_format
                    })
                except Exception as img_e:
                    print(f"Error processing image: {img_e}")
                    continue
                
            return images
        except Exception as e:
            print(f"Error extracting images: {e}")
            return []

    def extract_trade_names_from_excel(self, content: bytes) -> List[Dict]:
        """Extract trade names from merged cells and description text in all sheets/tabs of Excel file"""
        try:
            wb = load_workbook(BytesIO(content), data_only=True)
            trade_names = []
            
            # First, get the actual column headers from the file to avoid excluding valid trade names
            detected_headers, _ = self.detect_excel_headers(content)
            column_headers = set()
            if detected_headers:
                column_headers = {str(header).lower().strip() for header in detected_headers if header}
            
            trade_name_patterns = [
                r'\b[A-Z][a-zA-Z\s&]{3,30}(?:\s+(?:Ltd|Limited|Inc|Corp|Company|Co\.?|Pvt\.?\s*Ltd\.?))?\b',
                r'\b(?:M/s\.?\s+)?[A-Z][a-zA-Z\s&]{5,40}\b',
                r'\b[A-Z]{2,}(?:\s+[A-Z][a-zA-Z]*){1,3}\b'
            ]
            
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                
                # Extract from merged cells
                for merged_range in ws.merged_cells.ranges:
                    try:
                        cell = ws[merged_range.coord.split(':')[0]]
                        if cell.value and isinstance(cell.value, str):
                            cell_text = str(cell.value).strip()
                            
                            # Skip if it's likely a column header
                            if cell_text.lower() in column_headers:
                                continue
                            
                            for pattern in trade_name_patterns:
                                matches = re.finditer(pattern, cell_text)
                                for match in matches:
                                    trade_name = match.group().strip()
                                    
                                    if (len(trade_name) > 5 and 
                                        len(trade_name) < 100 and 
                                        not trade_name.lower() in column_headers and
                                        not re.match(r'^\d+\.?\d*$', trade_name)):
                                        
                                        trade_names.append({
                                            "trade_name": trade_name,
                                            "sheet_name": sheet_name,
                                            "source": "merged_cell",
                                            "cell_reference": merged_range.coord
                                        })
                    except Exception as e:
                        continue
                
                # Extract from description columns
                try:
                    df = pd.read_excel(BytesIO(content), sheet_name=sheet_name, engine='openpyxl')
                    
                    description_columns = [col for col in df.columns 
                                         if any(keyword in str(col).lower() 
                                               for keyword in ['description', 'desc', 'particular', 'item', 'product'])]
                    
                    for col in description_columns:
                        for value in df[col].dropna():
                            if isinstance(value, str):
                                description_text = str(value).strip()
                                
                                # Look for trade name patterns in the description
                                for pattern in trade_name_patterns:
                                    matches = re.finditer(pattern, description_text)
                                    for match in matches:
                                        trade_name = match.group().strip()
                                        
                                        # Validate the trade name
                                        if (len(trade_name) > 5 and 
                                            len(trade_name) < 100 and 
                                            not trade_name.lower() in column_headers and
                                            not re.match(r'^\d+\.?\d*$', trade_name)):
                                            
                                            trade_names.append({
                                                "trade_name": trade_name,
                                                "sheet_name": sheet_name,
                                                "source": "description_column",
                                                "column": col
                                            })
                except Exception as e:
                    continue
            
            # Remove duplicates while preserving order
            seen = set()
            unique_trade_names = []
            for item in trade_names:
                key = (item['trade_name'].lower(), item['sheet_name'])
                if key not in seen:
                    seen.add(key)
                    unique_trade_names.append(item)
            
            return unique_trade_names
            
        except Exception as e:
            print(f"Error extracting trade names: {e}")
            return []

    def extract_vendor_name_from_sheet(self, content: bytes, sheet_name: str) -> str:
        """Extract vendor name from a specific sheet"""
        try:
            # Try to extract from trade names first
            trade_names = self.extract_trade_names_from_excel(content)
            sheet_trade_names = [t for t in trade_names if t['sheet_name'] == sheet_name]
            
            if sheet_trade_names:
                return sheet_trade_names[0]['trade_name']
            
            # Fallback: use sheet name if it looks like a vendor name
            if sheet_name and sheet_name != 'Sheet1' and len(sheet_name) > 3:
                return sheet_name
            
            return "Unknown Vendor"
            
        except Exception as e:
            print(f"Error extracting vendor name from sheet {sheet_name}: {e}")
            return "Unknown Vendor"

    def process_multiple_excel_files(self, files_content: List[Dict], vendor_name: str = "") -> Dict:
        """Process multiple Excel files and combine the data"""
        try:
            combined_data = []
            all_images = []
            all_trade_names = []
            processing_summary = []
            
            for file_info in files_content:
                filename = file_info['filename']
                content = file_info['content']
                
                try:
                    # Read Excel file
                    df = self.read_excel_with_proper_headers(content)
                    
                    if df.empty:
                        processing_summary.append({
                            "filename": filename,
                            "status": "skipped",
                            "reason": "No data found",
                            "records": 0
                        })
                        continue
                    
                    # Clean and validate data
                    df = self.clean_and_validate_dataframe(df)
                    df = self.calculate_total_values(df)
                    
                    # Add metadata
                    df['source_file'] = filename
                    df['processing_date'] = datetime.now().isoformat()
                    
                    # Extract images
                    images = self.extract_images_from_excel(content)
                    for img in images:
                        img['source_file'] = filename
                    all_images.extend(images)
                    
                    # Extract trade names
                    trade_names = self.extract_trade_names_from_excel(content)
                    for trade in trade_names:
                        trade['source_file'] = filename
                    all_trade_names.extend(trade_names)
                    
                    # Add to combined data
                    combined_data.append(df)
                    
                    processing_summary.append({
                        "filename": filename,
                        "status": "success",
                        "records": len(df),
                        "columns": list(df.columns)
                    })
                    
                except Exception as file_e:
                    processing_summary.append({
                        "filename": filename,
                        "status": "error",
                        "reason": str(file_e),
                        "records": 0
                    })
                    continue
            
            if not combined_data:
                return {
                    "status": "error",
                    "message": "No valid data found in any of the files",
                    "processing_summary": processing_summary
                }
            
            # Combine all dataframes
            final_df = pd.concat(combined_data, ignore_index=True, sort=False)
            
            # Apply smart column mapping
            mapped_columns = {}
            for col in final_df.columns:
                if col not in ['source_file', 'processing_date']:
                    suggestion = self.get_enhanced_smart_mapping_suggestion(col)
                    if suggestion != col:
                        mapped_columns[col] = suggestion
            
            if mapped_columns:
                final_df = final_df.rename(columns=mapped_columns)
            
            return {
                "status": "success",
                "vendor_name": vendor_name or "Multiple Files",
                "total_records": len(final_df),
                "total_files": len(files_content),
                "processed_files": len([s for s in processing_summary if s['status'] == 'success']),
                "data": final_df.to_dict('records'),
                "columns": list(final_df.columns),
                "images": all_images,
                "trade_names": all_trade_names,
                "processing_summary": processing_summary,
                "column_mappings": mapped_columns
            }
            
        except Exception as e:
            return {
                "status": "error",
                "message": f"Error processing multiple files: {str(e)}",
                "processing_summary": processing_summary if 'processing_summary' in locals() else []
            }

    def process_single_excel_file(self, content: bytes, filename: str, vendor_name: str = "", 
                                 columns_to_include: Optional[List[str]] = None, 
                                 sheet_name: Optional[str] = None) -> Dict:
        """Process a single Excel file"""
        try:
            # Validate file extension
            if not filename.lower().endswith(('.xlsx', '.xls')):
                return {
                    "status": "error",
                    "message": "Only Excel files (.xlsx, .xls) are allowed"
                }
            
            # Read Excel file
            df = self.read_excel_with_proper_headers(content, sheet_name)
            
            if df.empty:
                return {
                    "status": "error",
                    "message": "No data found in the Excel file"
                }
            
            # Clean and validate data
            df = self.clean_and_validate_dataframe(df)
            df = self.calculate_total_values(df)
            
            # Apply column filtering if specified
            if columns_to_include:
                available_columns = list(df.columns)
                matched_columns = []
                
                for requested_col in columns_to_include:
                    # Exact match first
                    if requested_col in available_columns:
                        matched_columns.append(requested_col)
                    else:
                        # Fuzzy match
                        for col in available_columns:
                            if requested_col.lower() in col.lower() or col.lower() in requested_col.lower():
                                matched_columns.append(col)
                                break
                
                if matched_columns:
                    df = df[matched_columns]
            
            # Apply smart column mapping
            mapped_columns = {}
            for col in df.columns:
                suggestion = self.get_enhanced_smart_mapping_suggestion(col)
                if suggestion != col:
                    mapped_columns[col] = suggestion
            
            if mapped_columns:
                df = df.rename(columns=mapped_columns)
            
            # Extract additional data
            images = self.extract_images_from_excel(content)
            trade_names = self.extract_trade_names_from_excel(content)
            
            # Determine vendor name
            final_vendor_name = vendor_name
            if not final_vendor_name and trade_names:
                final_vendor_name = trade_names[0]['trade_name']
            if not final_vendor_name:
                final_vendor_name = "Unknown Vendor"
            
            return {
                "status": "success",
                "filename": filename,
                "vendor_name": final_vendor_name,
                "total_records": len(df),
                "data": df.to_dict('records'),
                "columns": list(df.columns),
                "images": images,
                "trade_names": trade_names,
                "column_mappings": mapped_columns
            }
            
        except Exception as e:
            return {
                "status": "error",
                "message": f"Error processing Excel file: {str(e)}"
            }
