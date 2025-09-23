import pandas as pd
import pdfplumber
import fitz  # PyMuPDF
import re
from datetime import datetime
import os
from io import BytesIO
from collections import defaultdict
from PIL import Image
import pytesseract
import io

class PDFProcessor:
    """
    Clean PDF processing class without GUI or database dependencies
    """
    
    def __init__(self):
        # Enhanced header mapping with civil work support
        self.HEADER_MAP = {
            # Serial number
            "sr": "Serial Number", "no": "Serial Number", "item no": "Serial Number", 
            "sno": "Serial Number", "item number": "Serial Number", "item": "Serial Number", 
            "serial": "Serial Number", "serial no": "Serial Number", "sl no": "Serial Number", 
            "sr no": "Serial Number", "sr.": "Serial Number", "sr.no": "Serial Number",
            "sr no.": "Serial Number",
            
            # Description
            "desc": "description", "spec": "description", "particular": "description", 
            "particulars": "description", "product": "description", "specification": "description",
            "details": "description", "product description": "description", 
            "item description": "description", "description": "description",
            "part": "description", "partic": "description", "particulars": "description",
            "item name": "description", "item": "description", "itemdesc": "description",
            "item description": "description", "item details": "description","Particulars": "description",
            
            # Model -> specification
            "model": "specification", "code": "specification", "model code": "specification", 
            "product code": "specification", "item code": "specification", "sku": "specification", 
            "model no": "specification", "product id": "specification", "part no": "specification",
            "article": "specification", "product number": "specification",
            
            # Quantity
            "qty": "quantity", "qty.": "quantity", "quantity": "quantity", "units": "quantity",
            "unit count": "quantity", "number": "quantity", "count": "quantity", 
            "total qty": "quantity", "area": "quantity", "Area": "quantity",
            "qty": "quantity", "qty.": "quantity","QTY": "quantity",
            "oty": "quantity",
            
            # Rate
            "rate": "rate", "price": "rate", "unit price": "rate", "cost": "rate", 
            "unit cost": "rate", "selling price": "rate", "price per unit": "rate","Discounted Rate": "rate","MRP(Rs)": "rate","MRP": "rate","mrp": "rate",
            
            # Amount -> total
            "amount": "total", "total": "total", "value": "total", "net amount": "total",
            "subtotal": "total", "line total": "total", "item total": "total",
            "amt": "total", "amont": "total",
            
            # Unit
            "unit": "unit", "uom": "unit", "measure": "unit", "unit of measure": "unit",
            "units": "unit",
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
        """Improved header cleaning with better handling of multi-line text"""
        if cell is None:
            return ""
        cell = str(cell).strip().replace('\n', ' ').replace('\r', ' ')
        # Remove multiple spaces and special characters but keep essential punctuation
        cell_clean = re.sub(r'[^\w\s.%/()-]', '', cell.lower())
        cell_clean = re.sub(r'\s+', ' ', cell_clean).strip()
        return cell_clean

    def is_likely_header(self, cell):
        """Enhanced header detection with better matching"""
        cell_clean = self.clean_header_cell(cell)
        if not cell_clean:
            return False
        
        # Direct matches first
        if cell_clean in self.COMMON_HEADERS:
            return True
            
        # Check for civil work specific headers
        civil_headers = ['sr no', 'particulars', 'units', 'qty', 'rate', 'amount', 
                        'description', 'item no', 'item description', 'part no',
                        'quantity', 'unit', 'rate', 'amount', 'total']
        if cell_clean in civil_headers:
            return True
            
        # Check for partial matches
        for hdr in self.COMMON_HEADERS + civil_headers:
            if len(cell_clean) >= 2 and len(hdr) >= 2:
                # Allow partial matches for longer headers
                if (cell_clean in hdr and len(cell_clean) >= len(hdr) * 0.6) or \
                   (hdr in cell_clean and len(hdr) >= len(cell_clean) * 0.6):
                    return True
        
        # Check for common business table headers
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
            r"(?:company|firm|enterprise|corporation|corp|ltd|limited|inc|pvt|associate)\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:pvt\.?\s*ltd|limited|inc|corp|corporation|associate)",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:associates?|studio|designs?|dÃƒÂ©cor|contractor|construction)",
            
            # Vendor/Supplier patterns
            r"vendor\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"supplier\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"from\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"to\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            
            # Header/Title patterns
            r"^([A-Z][A-Za-z\s&.,-]{2,50})\s*(?:\n|\r)",  # First line company name
            r"^([A-Z\s&.,-]{3,50})\s*$",  # All caps company name
            
            # Address-based patterns
            r"([A-Z][A-Za-z\s&.,-]{2,50}),?\s*\d+[,\s]",  # Company before address
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s*(?:road|street|avenue|floor|building)",
            
            # Email-based patterns
            r"([A-Z][A-Za-z\s&.,-]{2,50})@",
            
            # GST-based patterns
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s*gst\s*no",
            r"gst\s*no.*?([A-Z][A-Za-z\s&.,-]{2,50})",
            
            # Civil work specific patterns
            r"(?:civil|construction|contractor|associate|enterprise)\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:associate|contractor|enterprise|construction)",
        ]
        
        # Known vendor names from the documents
        known_vendors = {
            "PSR ASSOCIATE": 95,
            "SHREE DESIGN DÃƒâ€°COR": 90,
            "SHREE DESIGN DECOR": 90,
            "SIDH GRANITES PVT. LTD.": 85,
            "VITA MODERNA": 85,
            "KITCHEN STUDIO": 85,
            "BEAUVUE STILEDIVITA PRIVATE LIMITED": 85,
            "EURO MUMBAI": 80,
            "KKD STUDIO": 80,
            "CIVIL CONTRACTOR": 85,
            "CONSTRUCTION ENTERPRISE": 80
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
                    if candidate.lower() in ['to', 'from', 'date', 'phone', 'email', 'address', 'subject']:
                        continue
                    
                    # Calculate confidence based on various factors
                    confidence = 60
                    
                    # Bonus for certain keywords
                    if any(word in candidate.lower() for word in ['studio', 'design', 'associate', 'pvt', 'ltd', 'contractor', 'construction']):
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
            r'\b\d{2,4}[-.\s]?\d{6,8}\b',  # Simple phone pattern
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
            r'\b\d{1,2}[-\s](?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[-\s]\d{4}\b',
        ]
        
        for pattern in date_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                details["Date"] = matches[0]
                break
        
        # Address extraction
        address_patterns = [
            r'(?:address|addr)\s*:?\s*([A-Za-z0-9\s,.-]{10,100})',
            r'([A-Za-z0-9\s,.-]+(?:road|street|avenue|floor|building|mumbai|delhi|bangalore)[A-Za-z0-9\s,.-]*)',
            r'[A-Z][A-Za-z\s,.-]{10,80}(?:\d{6})',  # Address with pincode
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
        header_words = ['total', 'subtotal', 'grand total', 'amount', 'summary', 'sheet']
        if any(word in text_content for word in header_words):
            # Could be a summary row, check if it has numeric data
            has_numbers = any(re.search(r'\d+', str(cell)) for cell in row)
            return has_numbers
            
        # Check if it's a section header (like "29th Floor")
        if re.search(r'\b(?:floor|room|bedroom|kitchen|bathroom)\b', text_content, re.IGNORECASE):
            return len(text_content) < 50  # Short section headers are valid
            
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

    def process_single_page_tables(self, page, page_num):
        """Process tables from a single page - NEW METHOD"""
        page_tables = []
        
        # Try different table extraction settings for complex layouts
        table_settings = [
            {"vertical_strategy": "lines", "horizontal_strategy": "lines", "snap_tolerance": 8},
            {"vertical_strategy": "text", "horizontal_strategy": "text", "join_tolerance": 5},
            {"explicit_vertical_lines": [], "explicit_horizontal_lines": []},
            {"edge_min_length": 3, "min_words_vertical": 2, "min_words_horizontal": 1},
            {}  # Default settings
        ]
        
        best_tables = []
        for settings in table_settings:
            try:
                tables = page.extract_tables(table_settings=settings)
                if tables and len(tables) > len(best_tables):
                    best_tables = tables
            except:
                continue
        
        # Process the best tables found for this page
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
                        # Clean cell content - handle multi-line text
                        cell_str = str(cell).strip()
                        # Remove excessive whitespace but preserve structure
                        cell_str = re.sub(r'\s+', ' ', cell_str)
                        cleaned_row.append(cell_str)
                processed_table.append(self.pad_row(cleaned_row, max_cols))
            
            if len(processed_table) < 2:
                continue
            
            # Find header row - look for row with most likely headers
            header_scores = []
            for idx, row in enumerate(processed_table[:5]):  # Check first 5 rows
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
                page_tables.append({
                    "page": page_num,
                    "table_index": table_idx,
                    "header": final_header,
                    "data_rows": data_rows,
                    "col_count": len(final_header)
                })
        
        return page_tables

    def extract_tables_with_pdfplumber_enhanced(self, file_path_or_content):
        """Enhanced table extraction with page-wise processing"""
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
                # Process each page separately
                page_tables = self.process_single_page_tables(page, page_num)
                tables_raw.extend(page_tables)
                
        return tables_raw

    def extract_images_with_ocr(self, file_path_or_content):
        """Extract images and perform OCR"""
        images_ocr_results = []
        
        if isinstance(file_path_or_content, str):
            pdf = fitz.open(file_path_or_content)
        else:
            pdf = fitz.open(stream=file_path_or_content, filetype="pdf")
        
        for page_index in range(len(pdf)):
            for img_index, img in enumerate(pdf[page_index].get_images(full=True)):
                xref = img[0]
                base_image = pdf.extract_image(xref)
                image_bytes = base_image["image"]
                image = Image.open(io.BytesIO(image_bytes))
                text = pytesseract.image_to_string(image, config='--psm 6')
                images_ocr_results.append({
                    "page": page_index + 1,
                    "image_index": img_index,
                    "text": text
                })
        
        pdf.close()
        return images_ocr_results

    def merge_tables_by_col_count(self, tables_raw):
        """Enhanced table merging logic - MODIFIED TO PRESERVE PAGE INFO"""
        if not tables_raw:
            return {}
            
        # Group by similar column count but preserve page information
        groups = defaultdict(list)
        for tbl in tables_raw:
            col_count = tbl["col_count"]
            # Find if there's a similar column count group
            matched = False
            for existing_count in groups.keys():
                if abs(existing_count - col_count) <= 2:  # Allow ±2 column difference for complex tables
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

    def get_page_wise_tables(self, tables_raw):
        """NEW METHOD: Get tables organized by page"""
        page_wise_tables = defaultdict(list)
        
        for table in tables_raw:
            page_num = table["page"]
            
            # Process table into DataFrame-like structure
            header = table["header"]
            data_rows = table["data_rows"]
            
            # Apply header mapping
            mapped_header = self.map_common_headers(header)
            
            # Create table data
            table_data = {
                "header": mapped_header,
                "data_rows": data_rows,
                "table_index": table["table_index"],
                "col_count": table["col_count"]
            }
            
            page_wise_tables[page_num].append(table_data)
        
        return dict(page_wise_tables)

    def process_pdf_enhanced(self, file_path_or_content):
        """Enhanced PDF processing with OCR support and page-wise processing"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_path_or_content)
            image_ocr_results = self.extract_images_with_ocr(file_path_or_content)
            image_texts = [result["text"] for result in image_ocr_results]
            
            vendor_details = self.extract_vendor_details(full_text, image_texts)
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_path_or_content)
            
            # Get both merged tables (existing functionality) and page-wise tables (new)
            merged_tables = self.merge_tables_by_col_count(tables_raw)
            page_wise_tables = self.get_page_wise_tables(tables_raw)
            
            if not merged_tables:
                tables_df = pd.DataFrame()
            else:
                # Find the best table (most rows and reasonable column count)
                best_table_key = max(merged_tables.keys(),
                                 key=lambda k: (len(merged_tables[k]["data_rows"]), 
                                               -abs(k - 6)))  # Prefer tables with ~6 columns
                best_table = merged_tables[best_table_key]
                tables_df = pd.DataFrame(best_table["data_rows"], columns=best_table["header"])
                tables_df = tables_df.dropna(how='all').reset_index(drop=True)
                
                # Apply header mapping
                mapped_columns = {}
                for col in tables_df.columns:
                    clean_col = self.clean_header_cell(col)
                    if clean_col in self.HEADER_MAP:
                        mapped_columns[col] = self.HEADER_MAP[clean_col]
                
                if mapped_columns:
                    tables_df = tables_df.rename(columns=mapped_columns)
                
                # Ensure all fixed fields are present
                for field in self.FIXED_FIELDS:
                    if field not in tables_df.columns:
                        if field in ['quantity', 'rate', 'total']:
                            tables_df[field] = 0
                        else:
                            tables_df[field] = ""
                
                # Select only fixed fields
                tables_df = tables_df[self.FIXED_FIELDS]
                
                # Clean numeric columns - handle commas and large numbers
                for col in ['quantity', 'rate', 'total']:
                    if col in tables_df.columns:
                        # Remove commas and convert to numeric
                        tables_df[col] = tables_df[col].apply(
                            lambda x: re.sub(r'[^\d.]', '', str(x)) if isinstance(x, str) else x
                        )
                        tables_df[col] = pd.to_numeric(tables_df[col], errors='coerce').fillna(0)
            
            return {
                "tables": tables_df,
                "vendor_details": vendor_details,
                "image_ocr": image_ocr_results,
                "raw_tables_count": len(tables_raw),
                "merged_tables_count": len(merged_tables),
                "page_wise_tables": page_wise_tables,  # NEW: Page-wise table data
                "pages_processed": len(page_wise_tables)  # NEW: Number of pages with tables
            }
            
        except Exception as e:
            raise Exception(f"Could not process PDF: {e}")

    def process_pdf_page_wise(self, file_path_or_content):
        """NEW METHOD: Process PDF and return page-wise structured data"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_path_or_content)
            image_ocr_results = self.extract_images_with_ocr(file_path_or_content)
            image_texts = [result["text"] for result in image_ocr_results]
            
            vendor_details = self.extract_vendor_details(full_text, image_texts)
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_path_or_content)
            
            # Process each page separately
            page_results = {}
            
            for page_num in set(table["page"] for table in tables_raw):
                page_tables = [t for t in tables_raw if t["page"] == page_num]
                page_dataframes = []
                
                for table in page_tables:
                    # Create DataFrame for each table on this page
                    df = pd.DataFrame(table["data_rows"], columns=table["header"])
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
                                df[field] = ""
                    
                    # Select only fixed fields
                    df = df[self.FIXED_FIELDS]
                    
                    # Clean numeric columns - handle commas and large numbers
                    for col in ['quantity', 'rate', 'total']:
                        if col in df.columns:
                            # Remove commas and convert to numeric
                            df[col] = df[col].apply(
                                lambda x: re.sub(r'[^\d.]', '', str(x)) if isinstance(x, str) else x
                            )
                            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                    
                    page_dataframes.append({
                        "table_index": table["table_index"],
                        "data": df
                    })
                
                page_results[page_num] = page_dataframes
            
            return {
                "vendor_details": vendor_details,
                "page_wise_data": page_results,
                "total_pages_with_tables": len(page_results),
                "total_tables": len(tables_raw),
                "image_ocr": image_ocr_results
            }
            
        except Exception as e:
            raise Exception(f"Error processing PDF page-wise: {str(e)}")

    def process_pdf(self, file_content, vendor_name=""):
        """Process PDF and extract both vendor details and table data - ENHANCED"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_content)
            vendor_details = self.extract_vendor_details(full_text)
            
            # Override vendor name if provided
            if vendor_name:
                vendor_details["Vendor Name"] = vendor_name
            
            # Extract tables with page-wise processing
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_content)
            
            # Process tables into DataFrame format - organize by page
            page_wise_tables = {}
            all_processed_tables = []
            
            for table_info in tables_raw:
                page_num = table_info["page"]
                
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
                                df[field] = ""
                    
                    # Select only fixed fields
                    df = df[self.FIXED_FIELDS]
                    
                    # Clean numeric columns - handle commas and large numbers
                    for col in ['quantity', 'rate', 'total']:
                        if col in df.columns:
                            # Remove commas and convert to numeric
                            df[col] = df[col].apply(
                                lambda x: re.sub(r'[^\d.]', '', str(x)) if isinstance(x, str) else x
                            )
                            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                    
                    table_data = {
                        "page": page_num,
                        "table_index": table_info["table_index"],
                        "data": df.to_dict('records')
                    }
                    
                    # Add to page-wise organization
                    if page_num not in page_wise_tables:
                        page_wise_tables[page_num] = []
                    page_wise_tables[page_num].append(table_data)
                    
                    # Add to overall list (for backward compatibility)
                    all_processed_tables.append(table_data)
            
            return {
                "vendor_details": vendor_details,
                "tables": all_processed_tables,  # Original format for backward compatibility
                "page_wise_tables": page_wise_tables,  # NEW: Page-wise organization
                "total_tables": len(all_processed_tables),
                "pages_with_tables": list(page_wise_tables.keys())  # NEW: List of pages that have tables
            }
            
        except Exception as e:
            raise Exception(f"Error processing PDF: {str(e)}")

    def get_page_data(self, file_content, page_number):
        """NEW METHOD: Get data from a specific page"""
        try:
            result = self.process_pdf(file_content)
            page_wise_tables = result.get("page_wise_tables", {})
            
            if page_number in page_wise_tables:
                return {
                    "vendor_details": result["vendor_details"],
                    "page": page_number,
                    "tables": page_wise_tables[page_number],
                    "table_count": len(page_wise_tables[page_number])
                }
            else:
                return {
                    "vendor_details": result["vendor_details"],
                    "page": page_number,
                    "tables": [],
                    "table_count": 0,
                    "message": f"No tables found on page {page_number}"
                }
                
        except Exception as e:
            raise Exception(f"Error getting data from page {page_number}: {str(e)}")

    def extract_tables_with_pdfplumber(self, file_content):
        """Extract tables from PDF using pdfplumber (simple version) - ENHANCED"""
        tables = []
        
        with pdfplumber.open(BytesIO(file_content)) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                # Process each page separately to ensure we capture all pages
                page_tables = self.process_single_page_tables(page, page_num)
                
                for table_info in page_tables:
                    tables.append({
                        # "page": page_num,
                        # "table_index": table_info["table_index"],
                        "data": [table_info["header"]] + table_info["data_rows"]  # Include header as first row
                    })
        
        return tables