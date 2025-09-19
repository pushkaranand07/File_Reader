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
            "desc": "description", "spec": "description", "particular": "description", 
            "particulars": "description", "product": "description", "specification": "description",
            "details": "description", "product description": "description", 
            "item description": "description", "description": "description",
            
            # Model -> specification
            "model": "specification", "code": "specification", "model code": "specification", 
            "product code": "specification", "item code": "specification", "sku": "specification", 
            "model no": "specification", "product id": "specification", "part no": "specification",
            "article": "specification", "product number": "specification",
            
            # Quantity
            "qty": "quantity", "qty.": "quantity", "quantity": "quantity", "units": "quantity",
            "unit count": "quantity", "number": "quantity", "count": "quantity", 
            "total qty": "quantity", "area":"quantity", "Area":"quantity",
            
            # Rate (prioritized over Total)
            "rate": "Rate", "price": "Rate", "unit price": "Rate", "cost": "Rate",
            "unit cost": "Rate", "selling price": "Rate", "price per unit": "Rate",
            "amount": "Rate", "value": "Rate",
            
            
            # Amount -> total
            "amount":"total", "total": "total", "value": "total", "net amount": "total",
            "subtotal": "total", "line total": "total", "item total": "total",
            
            # Unit
            "unit": "unit", "uom": "unit", "measure": "unit", "unit of measure": "unit",
        }
        
        self.FIXED_FIELDS = [
            "Serial Number", "floor", "zone", "description", 
            "specification", "brand", "unit", "quantity", "rate", "total"
        ]
        
        self.COMMON_HEADERS = list(self.HEADER_MAP.keys())
        
        self.vendor_details = {
            "Vendor Name": "",
            "Phone": "",
            "Address": "",
            "Date": "",
            "GST Number": ""
        }

    def clean_header_cell(self, cell):
        """Improved header cleaning with better handling"""
        if cell is None:
            return ""
        cell = str(cell).strip().replace('\n', ' ').replace('\r', ' ')
        cell_clean = re.sub(r'[^\w\s.%/()-]', '', cell.lower())
        cell_clean = ' '.join(cell_clean.split())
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

    def extract_vendor_name_advanced(self, text, image_texts=None):
        """Advanced vendor name extraction from text and images"""
        vendor_info = {
            "name": "",
            "confidence": 0,
            "source": ""
        }
        
        # Combine text sources
        all_texts = [text]
        if image_texts:
            all_texts.extend(image_texts)
        
        combined_text = " ".join(all_texts)
        
        # Enhanced vendor name patterns
        vendor_patterns = [
            # Company name patterns
            r"(?:company|firm|enterprise|corporation|corp|ltd|limited|inc|pvt)\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:pvt\.?\s*ltd|limited|inc|corp|corporation)",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:associates?|studio|designs?|dÃ©cor)",
            
            # Vendor/Supplier patterns
            r"vendor\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"supplier\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"from\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            
            # Header/Title patterns
            r"^([A-Z][A-Za-z\s&.,-]{2,50})\s*(?:\n|\r)",  # First line company name
            r"^([A-Z\s&.,-]{3,50})\s*$",  # All caps company name
            
            # Address-based patterns
            r"([A-Z][A-Za-z\s&.,-]{2,50}),?\s*\d+[,\s]",  # Company before address
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s*(?:road|street|avenue|floor|building)",
            
            # Email-based patterns
            r"([A-Z][A-Za-z\s&.,-]{2,50})@",
            
            # GST-based patterns (company name often appears near GST)
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s*gst\s*no",
            r"gst\s*no.*?([A-Z][A-Za-z\s&.,-]{2,50})",
        ]
        
        # Known vendor names from the documents
        known_vendors = {
            "PSR ASSOCIATE": 90,
            "SHREE DESIGN DÃ‰COR": 90,
            "SHREE DESIGN DECOR": 90,
            "SIDH GRANITES PVT. LTD.": 85,
            "VITA MODERNA": 85,
            "KITCHEN STUDIO": 85,
            "BEAUVUE STILEDIVITA PRIVATE LIMITED": 85,
            "EURO MUMBAI": 80,
            "KKD STUDIO": 80
        }
        
        # Check for known vendors first
        text_upper = combined_text.upper()
        for vendor, confidence in known_vendors.items():
            if vendor.upper() in text_upper:
                if confidence > vendor_info["confidence"]:
                    vendor_info["name"] = vendor
                    vendor_info["confidence"] = confidence
                    vendor_info["source"] = "Known vendor match"
        
        # If no known vendor found, use pattern matching
        if vendor_info["confidence"] < 80:
            for pattern in vendor_patterns:
                matches = re.finditer(pattern, combined_text, re.IGNORECASE | re.MULTILINE)
                for match in matches:
                    candidate = match.group(1).strip()
                    
                    # Clean and validate candidate
                    candidate = re.sub(r'[^\w\s&.,-]', '', candidate).strip()
                    
                    # Skip invalid candidates
                    if len(candidate) < 3 or len(candidate) > 50:
                        continue
                    if candidate.lower() in ['to', 'from', 'date', 'phone', 'email', 'address']:
                        continue
                    
                    # Calculate confidence based on various factors
                    confidence = 60
                    
                    # Bonus for certain keywords
                    if any(word in candidate.lower() for word in ['studio', 'design', 'associate', 'pvt', 'ltd']):
                        confidence += 20
                    
                    # Bonus for proper capitalization
                    if candidate[0].isupper():
                        confidence += 10
                    
                    # Bonus for length
                    if 10 <= len(candidate) <= 30:
                        confidence += 10
                    
                    if confidence > vendor_info["confidence"]:
                        vendor_info["name"] = candidate
                        vendor_info["confidence"] = confidence
                        vendor_info["source"] = f"Pattern: {pattern[:30]}..."
        
        return vendor_info

    def extract_gst_number(self, text, image_texts=None):
        """Extract GST number from text and images"""
        all_texts = [text]
        if image_texts:
            all_texts.extend(image_texts)
        
        combined_text = " ".join(all_texts)
        
        # GST number patterns (15 characters)
        gst_patterns = [
            r'GST\s*(?:NO\.?|NUMBER)?\s*:?\s*([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}[Z]{1}[0-9A-Z]{1})',
            r'GSTIN\s*:?\s*([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}[Z]{1}[0-9A-Z]{1})',
            r'([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}[Z]{1}[0-9A-Z]{1})',
        ]
        
        for pattern in gst_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                return matches[0]
        
        return ""

    def extract_vendor_details(self, text, image_texts=None):
        """Extract vendor details from text using enhanced patterns"""
        details = {
            "Vendor Name": "",
            "Phone": "",
            "Address": "",
            "Date": "",
            "GST Number": ""
        }
        
        all_texts = [text]
        if image_texts:
            all_texts.extend(image_texts)
        
        combined_text = " ".join(all_texts)
        
        # Extract vendor name using advanced method
        vendor_info = self.extract_vendor_name_advanced(text, image_texts)
        details["Vendor Name"] = vendor_info["name"]
        
        # Extract GST number
        details["GST Number"] = self.extract_gst_number(text, image_texts)
        
        # Phone patterns
        phone_patterns = [
            r'\b(?:\+91[-.\s]?)?[789]\d{9}\b',  # Indian mobile
            r'\b(?:\+91[-.\s]?)?[0-9]{2,4}[-.\s]?[0-9]{7,8}\b',  # Landline
            r'(?:phone|ph|mob|mobile|tel)\s*:?\s*([\d\s\-+()]{10,15})',
        ]
        
        for pattern in phone_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                # Clean phone number
                phone = re.sub(r'[^\d+]', '', matches[0])
                if len(phone) >= 10:
                    details["Phone"] = matches[0]
                    break
        
        # Date patterns
        date_patterns = [
            r'\b\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\b',
            r'\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]* \d{1,2},? \d{4}\b',
            r'date\s*:?\s*([\d\-/\s]{8,12})',
        ]
        
        for pattern in date_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                details["Date"] = matches[0]
                break
        
        # Address extraction (simplified)
        address_patterns = [
            r'(?:address|addr)\s*:?\s*([A-Za-z0-9\s,.-]{10,100})',
            r'([A-Za-z0-9\s,.-]+(?:road|street|avenue|floor|building|mumbai|delhi|bangalore)[A-Za-z0-9\s,.-]*)',
        ]
        
        for pattern in address_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                address = matches[0].strip()
                if len(address) > 10:
                    details["Address"] = address[:100]  # Limit length
                    break
        
        return details

    def pad_row(self, row, target_length):
        """Pad row to match target length"""
        if len(row) >= target_length:
            return row[:target_length]
        return row + [''] * (target_length - len(row))

    def valid_data_row(self, row):
        """Check if row has valid data"""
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
                    
                    max_cols = max(len(r) for r in table)
                    if max_cols < 2:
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
            merged_tables = self.merge_tables_by_col_count(tables_raw)
            
            if not merged_tables:
                return pd.DataFrame(), vendor_details
            
            # Get the best table (most columns or most data)
            best_table_key = max(merged_tables.keys(), 
                                key=lambda k: len(merged_tables[k]["data_rows"]))
            best_table = merged_tables[best_table_key]
            
            # Create DataFrame
            df = pd.DataFrame(best_table["data_rows"], columns=best_table["header"])
            df = df.dropna(how='all').reset_index(drop=True)
            
            # Apply header mapping
            mapped_columns = {}
            for col in df.columns:
                clean_col = self.clean_header_cell(col)
                if clean_col in self.HEADER_MAP:
                    mapped_columns[col] = self.HEADER_MAP[clean_col]
            
            if mapped_columns:
                df = df.rename(columns=mapped_columns)
            
            # Ensure all fixed fields are present
            for field in self.FIXED_FIELDS:
                if field not in df.columns:
                    if field in ['quantity', 'rate', 'total']:
                        df[field] = 0
                    else:
                        df[field] = field
            
            # Select only fixed fields
            df = df[self.FIXED_FIELDS]
            
            # Clean numeric columns
            for col in ['quantity', 'rate', 'total']:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            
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
                    
                    # Apply header mapping
                    mapped_columns = {}
                    for col in df.columns:
                        clean_col = self.clean_header_cell(col)
                        if clean_col in self.HEADER_MAP:
                            mapped_columns[col] = self.HEADER_MAP[clean_col]
                    
                    if mapped_columns:
                        df = df.rename(columns=mapped_columns)
                    
                    # Ensure all fixed fields are present
                    for field in self.FIXED_FIELDS:
                        if field not in df.columns:
                            if field in ['quantity', 'rate', 'total']:
                                df[field] = 0
                            else:
                                df[field] = field
                    
                    # Select only fixed fields
                    df = df[self.FIXED_FIELDS]
                    
                    # Clean numeric columns
                    for col in ['quantity', 'rate', 'total']:
                        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                    
                    processed_tables.append({
                        "page": table_info["page"],
                        "data": df.to_dict('records')
                    })
            
            # Print vendor details with NULL for empty values
            for field, value in vendor_details.items():
                print(f"{field}: {value if value else 'NULL'}")
            
            # Print table data with NULL for empty values
            for table_index, table_info in enumerate(processed_tables):
                print(f"\nTable {table_index + 1}:")
                for row_index, row in enumerate(table_info['data']):
                    print(f"Row {row_index + 1}:")
                    for field in self.FIXED_FIELDS:
                        value = row.get(field, "")
                        print(f"  {field}: {value if value else 'NULL'}")
            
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