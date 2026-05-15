import pandas as pd
import pdfplumber
import fitz  # PyMuPDF
import re
from datetime import datetime
import os
from io import BytesIO
from collections import defaultdict
from PIL import Image, ImageEnhance, ImageFilter
import pytesseract
import io
import cv2
import numpy as np

class PDFProcessor:
    """
    Clean PDF processing class without GUI or database dependencies
    Requires: pytesseract, opencv-python, and Tesseract-OCR installed on system
    """
    
    def check_tesseract_installation(self):
        """Check if Tesseract OCR is installed and accessible"""
        try:
            pytesseract.get_tesseract_version()
            print("✅ Tesseract OCR is installed and accessible")
            return True
        except Exception as e:
            print(f"❌ WARNING: Tesseract OCR is NOT installed or not in PATH!")
            print(f"   Error: {e}")
            print(f"   OCR fallback for image-based PDFs will NOT work.")
            print(f"\n   📥 INSTALL TESSERACT:")
            print(f"   Windows: Download from https://github.com/UB-Mannheim/tesseract/wiki")
            print(f"   Then add to PATH: C:\\Program Files\\Tesseract-OCR")
            print(f"   Linux: sudo apt-get install tesseract-ocr")
            print(f"   Mac: brew install tesseract\n")
            return False
    
    def __init__(self):
        # Check if Tesseract is installed
        self.tesseract_available = self.check_tesseract_installation()
        # Enhanced header mapping with civil work support
        self.HEADER_MAP = {
            # Serial number
            "sr": "Serial Number", "no": "Serial Number", "item no": "Serial Number", 
            "sno": "Serial Number", "item number": "Serial Number", "item": "Serial Number", 
            "serial": "Serial Number", "serial no": "Serial Number", "sl no": "Serial Number", 
            "sr no": "Serial Number", "sr.": "Serial Number", "sr.no": "Serial Number",
            "sr no.": "Serial Number", "sr. no": "Serial Number",
            
            # Product Name -> description
            "product name": "description", "product": "description", "name": "description",
            
            # Description  
            "desc": "description", "particular": "description", 
            "particulars": "description", "details": "description", "product description": "description", 
            "item description": "description", "description": "description",
            "part": "description", "partic": "description", "particulars": "description",
            "item name": "description", "itemdesc": "description",
            "item details": "description","Particulars": "description",
            
            # Specification (separate from description)
            "spec": "specification", "specification": "specification",
            "model": "specification", "code": "specification", "model code": "specification", 
            "product code": "specification", "item code": "specification", "sku": "specification", 
            "model no": "specification", "product id": "specification", "part no": "specification",
            "article": "specification", "product number": "specification",
            
            # Quantity
            "qty": "quantity", "QTY": "quantity", "qty.": "quantity", "quantity": "quantity",
            "unit count": "quantity", "number": "quantity", "count": "quantity", 
            "total qty": "quantity", "area": "quantity", "Area": "quantity",
            "oty": "quantity", "nos": "quantity", "no.": "quantity", "qnty": "quantity",
            "qtys": "quantity", "quantities": "quantity",
            
            # Rate
            "rate": "rate", "price": "rate", "unit price": "rate", "cost": "rate", 
            "unit cost": "rate", "selling price": "rate", "price per unit": "rate",
            "Discounted Rate": "rate","MRP(Rs)": "rate","MRP": "rate","mrp": "rate",
            
            # Amount -> total
            "amount": "total", "total": "total", "value": "total", "net amount": "total",
            "subtotal": "total", "line total": "total", "item total": "total",
            "amt": "total", "amont": "total",
            
            # Unit
            "unit": "unit", "uom": "unit", "measure": "unit", "unit of measure": "unit",
            
            # Floor
            "floor": "floor", "level": "floor", "storey": "floor",
            
            # Zone
            "zone": "zone", "area": "zone", "section": "zone", "room": "zone",
            
            # Brand
            "brand": "brand", "make": "brand", "manufacturer": "brand",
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
        civil_headers = ['sr no', 'particulars', 'units', 'qty', 'QTY', 'qnty', 'nos', 
                        'rate', 'amount', 'description', 'item no', 'item description', 
                        'part no', 'quantity', 'unit', 'total', 'specification', 'spec',
                        'floor', 'zone', 'brand', 'make']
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
    
    def is_header_row(self, row):
        """Check if a row is a header row based on specific header list"""
        valid_headers = ['sr no', 'particulars', 'units', 'qty', 'QTY', 'qnty', 'nos', 
                        'rate', 'amount', 'description', 'item no', 'item description', 
                        'part no', 'quantity', 'unit', 'total', 'specification', 'spec',
                        'floor', 'zone', 'brand', 'make']
        
        if not row:
            return False
        
        # Count how many cells match known headers
        header_match_count = 0
        for cell in row:
            cell_clean = self.clean_header_cell(cell)
            if cell_clean in valid_headers:
                header_match_count += 1
        
        # If at least 2 cells match known headers, consider it a header row
        return header_match_count >= 2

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

    def is_page_title_row(self, row):
        """Check if row is a page title/header (not table header)"""
        row_text = ' '.join(str(cell) for cell in row).strip().lower()
        
        # Common page title patterns
        page_title_patterns = [
            r'arana\s+designs',
            r'showroom.*office',
            r'date.*\d{4}',
            r'to\s*,?\s*kkd',
            r'estimate\s+of',
            r'summary',
            r'fixed\s+furniture',
            r'^\s*[a-z]\s*$',  # Single letter (like "A", "B", "C" section markers)
        ]
        
        for pattern in page_title_patterns:
            if re.search(pattern, row_text, re.IGNORECASE):
                return True
        
        # Check if row has very few cells with content
        non_empty = sum(1 for cell in row if str(cell).strip())
        if non_empty <= 1:
            return True
        
        return False

    def reconstruct_headers_from_text(self, page_text):
        """Reconstruct table headers from page text (handles multi-line headers)"""
        # Look for common table header patterns in the text
        lines = [line.strip() for line in page_text.split('\n') if line.strip()]
        
        # Find lines with header keywords
        header_keywords = ['sr', 'no', 'product', 'name', 'specification', 'unit', 'qty', 'quantity', 'rate', 'price', 'amount', 'total', 'description']
        
        potential_header_lines = []
        for i, line in enumerate(lines[:20]):  # Check first 20 lines
            line_lower = line.lower()
            keyword_count = sum(1 for kw in header_keywords if kw in line_lower)
            if keyword_count >= 2:
                potential_header_lines.append((i, line, keyword_count))
        
        if not potential_header_lines:
            return None
        
        # Get the best header line
        potential_header_lines.sort(key=lambda x: x[2], reverse=True)
        
        # Try to combine consecutive header lines
        best_idx = potential_header_lines[0][0]
        combined_header = potential_header_lines[0][1]
        
        # Check if next line also contains headers
        if best_idx + 1 < len(lines):
            next_line = lines[best_idx + 1]
            next_line_lower = next_line.lower()
            next_keyword_count = sum(1 for kw in header_keywords if kw in next_line_lower)
            if next_keyword_count >= 2:
                combined_header += " " + next_line
        
        # Split combined header into columns
        headers = re.split(r'\s{2,}', combined_header)
        headers = [h.strip() for h in headers if h.strip()]
        
        if len(headers) >= 3:
            print(f"DEBUG: Reconstructed headers from text: {headers}")
            return headers
        
        return None

    def process_single_page_tables(self, page, page_num):
        """Process tables from a single page with smart header detection"""
        page_tables = []
        
        # Try to get expected headers from page text
        page_text = page.extract_text() or ""
        expected_headers = self.reconstruct_headers_from_text(page_text)
        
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
            
            # Find header row - skip page titles and look for real table headers
            header_scores = []
            for idx, row in enumerate(processed_table[:10]):  # Check first 10 rows
                # Skip page title rows
                if self.is_page_title_row(row):
                    continue
                
                # Score based on header likelihood
                score = sum(1 for cell in row if self.is_likely_header(cell))
                
                # Boost score if row contains specific table header keywords
                row_text = ' '.join(str(cell) for cell in row).lower()
                if any(keyword in row_text for keyword in ['sr', 'no', 'product', 'specification', 'qty', 'rate', 'amount', 'unit']):
                    score += 5
                
                # Check if this row has mostly data (numbers) - probably not header
                numeric_count = sum(1 for cell in row if re.search(r'\d{2,}', str(cell)))
                if numeric_count > len(row) / 2:
                    score -= 3  # Penalize rows with lots of numbers
                
                header_scores.append((idx, score, row))
            
            if not header_scores:
                continue
            
            # Select row with highest header score
            header_scores.sort(key=lambda x: x[1], reverse=True)
            header_row_idx, best_score, header_row = header_scores[0]
            
            print(f"DEBUG: Selected header at row {header_row_idx} (score: {best_score})")
            print(f"DEBUG: Header row content: {header_row[:8]}")  # Show first 8 cells
            
            # If we have expected headers from text and extracted headers don't match well, use expected
            if expected_headers and best_score < 5:
                print(f"DEBUG: Using reconstructed headers from page text instead")
                final_header = self.map_common_headers(expected_headers)
                # Pad to match actual column count
                if len(final_header) < max_cols:
                    final_header.extend([f"col{i+1}" for i in range(len(final_header), max_cols)])
                final_header = final_header[:max_cols]
            else:
                # Extract header and data
                fallback_header = [f"col{i+1}" for i in range(max_cols)]
                header_candidate = processed_table[header_row_idx]
                final_header = self.promote_header_if_possible(header_candidate, fallback_header)
            
            print(f"DEBUG: Final headers: {final_header}")
            
            # Get data rows (skip header and any rows above it)
            data_rows = []
            for row in processed_table[header_row_idx + 1:]:
                # Skip page title rows in data
                if self.is_page_title_row(row):
                    continue
                
                padded_row = self.pad_row(row, len(final_header))
                if self.valid_data_row(padded_row):
                    data_rows.append(padded_row)
            
            print(f"DEBUG: Extracted {len(data_rows)} data rows from this table")
            if data_rows:
                print(f"DEBUG: Sample data row: {data_rows[0][:5]}")  # First 5 cells
            
            if data_rows:  # Only add if we have data rows
                page_tables.append({
                    "page": page_num,
                    "table_index": table_idx,
                    "header": final_header,
                    "data_rows": data_rows,
                    "col_count": len(final_header)
                })
        
        return page_tables

    def extract_table_with_tesseract_data(self, processed_img, page_num):
        """Extract table using Tesseract's detailed data output"""
        try:
            # Get detailed OCR data with bounding boxes
            import pytesseract
            
            # Get data as dictionary with position info
            ocr_data = pytesseract.image_to_data(processed_img, output_type=pytesseract.Output.DICT)
            
            # Group text by lines (similar y-coordinates)
            lines = {}
            for i in range(len(ocr_data['text'])):
                if int(ocr_data['conf'][i]) > 30:  # Confidence threshold
                    text = ocr_data['text'][i].strip()
                    if text:
                        y = ocr_data['top'][i]
                        x = ocr_data['left'][i]
                        
                        # Group by y-coordinate (allow 10px tolerance)
                        line_key = None
                        for existing_y in lines.keys():
                            if abs(existing_y - y) <= 10:
                                line_key = existing_y
                                break
                        
                        if line_key is None:
                            line_key = y
                            lines[line_key] = []
                        
                        lines[line_key].append({
                            'text': text,
                            'x': x,
                            'y': y,
                            'width': ocr_data['width'][i],
                            'height': ocr_data['height'][i]
                        })
            
            # Sort lines by y-coordinate
            sorted_lines = sorted(lines.items(), key=lambda x: x[0])
            
            if len(sorted_lines) < 2:
                return None
            
            # Find header row
            header_idx = -1
            header_cells = []
            for i, (y, words) in enumerate(sorted_lines[:10]):  # Check first 10 lines
                # Sort words by x-coordinate
                words.sort(key=lambda w: w['x'])
                texts = [w['text'] for w in words]
                
                # Check if this looks like a header
                score = sum(1 for t in texts if self.is_likely_header(t))
                if score >= 2:  # At least 2 header-like words
                    header_idx = i
                    header_cells = texts
                    break
            
            if header_idx == -1:
                # No clear header found, use first line
                header_idx = 0
                words = sorted(sorted_lines[0][1], key=lambda w: w['x'])
                header_cells = [w['text'] for w in words]
            
            # Map headers
            mapped_header = self.map_common_headers(header_cells)
            
            # Extract data rows
            data_rows = []
            for i in range(header_idx + 1, len(sorted_lines)):
                y, words = sorted_lines[i]
                words.sort(key=lambda w: w['x'])
                cells = [w['text'] for w in words]
                
                if len(cells) >= 1:
                    # Pad to match header length
                    padded_cells = self.pad_row(cells, len(mapped_header))
                    if self.valid_data_row(padded_cells):
                        data_rows.append(padded_cells)
            
            if data_rows:
                print(f"DEBUG: Tesseract data method found {len(data_rows)} rows with {len(mapped_header)} columns")
                print(f"DEBUG: Headers: {mapped_header}")
                print(f"DEBUG: First row: {data_rows[0]}")
                
                return {
                    "page": page_num,
                    "table_index": 0,
                    "header": mapped_header,
                    "data_rows": data_rows,
                    "col_count": len(mapped_header)
                }
            
        except Exception as e:
            print(f"DEBUG: Tesseract data method failed: {e}")
        
        return None

    def extract_table_from_ocr_text(self, ocr_text, page_num):
        """Extract table structure from OCR text using multiple strategies"""
        if not ocr_text or not ocr_text.strip():
            return None
            
        lines = [line.strip() for line in ocr_text.split('\n') if line.strip()]
        
        if len(lines) < 2:
            return None
        
        print(f"DEBUG: Parsing {len(lines)} lines of OCR text")
        
        # Strategy 1: Split by multiple spaces (3 or more)
        potential_tables = []
        
        # Look for header lines
        for split_pattern in [r'\s{3,}', r'\s{2,}', r'\t+']:
            potential_headers = []
            for i, line in enumerate(lines[:10]):  # Check first 10 lines
                cells = [cell.strip() for cell in re.split(split_pattern, line) if cell.strip()]
                if len(cells) >= 2:
                    score = sum(1 for cell in cells if self.is_likely_header(cell))
                    if score >= 1:  # At least 1 header-like cell
                        potential_headers.append((i, cells, score, split_pattern))
            
            if potential_headers:
                # Get the row with highest header score
                potential_headers.sort(key=lambda x: x[2], reverse=True)
                header_idx, header_cells, score, pattern = potential_headers[0]
                
                print(f"DEBUG: Found potential header at line {header_idx} with score {score}")
                print(f"DEBUG: Header cells: {header_cells}")
                
                # Map headers
                mapped_header = self.map_common_headers(header_cells)
                
                # Extract data rows after header
                data_rows = []
                for line in lines[header_idx + 1:]:
                    cells = [cell.strip() for cell in re.split(pattern, line) if cell.strip()]
                    
                    if len(cells) >= 1:
                        # Pad to match header length
                        padded_cells = self.pad_row(cells, len(mapped_header))
                        if self.valid_data_row(padded_cells):
                            data_rows.append(padded_cells)
                
                if data_rows:
                    potential_tables.append({
                        "page": page_num,
                        "table_index": 0,
                        "header": mapped_header,
                        "data_rows": data_rows,
                        "col_count": len(mapped_header),
                        "score": len(data_rows) * len(mapped_header)
                    })
        
        # Return the table with highest score (most cells)
        if potential_tables:
            best_table = max(potential_tables, key=lambda t: t['score'])
            print(f"DEBUG: Best table has {len(best_table['data_rows'])} rows and {best_table['col_count']} columns")
            return best_table
        
        return None

    def extract_tables_from_image_page(self, pdf_doc, page_num):
        """Extract tables from an image-based PDF page using OCR with multiple strategies"""
        print(f"DEBUG: Attempting OCR-based table extraction for page {page_num}")
        
        if not self.tesseract_available:
            print(f"❌ ERROR: Cannot use OCR - Tesseract is not installed!")
            print(f"   Please install Tesseract OCR to extract data from image-based PDFs")
            return []
        
        try:
            page = pdf_doc.load_page(page_num - 1)
            
            # Render page to image at high resolution
            mat = fitz.Matrix(2.0, 2.0)  # 2x zoom for better OCR
            pix = page.get_pixmap(matrix=mat)
            
            # Convert to PIL Image
            img_data = pix.tobytes("ppm")
            img_pil = Image.open(BytesIO(img_data))
            
            # Preprocess image for better OCR
            processed_img = self.preprocess_image_for_ocr(img_pil)
            
            print(f"DEBUG: Running OCR on page {page_num} image...")
            
            tables = []
            
            # Strategy 1: Try Tesseract data method (with position info)
            print(f"DEBUG: Trying Tesseract data method (with bounding boxes)...")
            table = self.extract_table_with_tesseract_data(processed_img, page_num)
            if table:
                tables.append(table)
                print(f"DEBUG: Tesseract data method successful")
                return tables  # Return immediately if successful
            
            # Strategy 2: Try text-based parsing with different OCR modes
            print(f"DEBUG: Trying text-based OCR parsing...")
            ocr_results = []
            ocr_configs = [
                '--psm 6',  # Uniform block of text
                '--psm 4',  # Single column of text  
                '--psm 3',  # Fully automatic page segmentation
                '--psm 1',  # Automatic page segmentation with OSD
            ]
            
            for config in ocr_configs:
                try:
                    text = pytesseract.image_to_string(processed_img, config=config)
                    if text and len(text.strip()) > 50:
                        ocr_results.append((config, text))
                        print(f"DEBUG: OCR with {config} extracted {len(text)} chars")
                except Exception as e:
                    print(f"DEBUG: OCR config {config} failed: {e}")
                    continue
            
            if not ocr_results:
                print(f"DEBUG: No text extracted from OCR on page {page_num}")
                return []
            
            # Try to extract table from each OCR result
            for config, ocr_text in ocr_results:
                print(f"DEBUG: Parsing OCR text from {config}")
                print(f"DEBUG: OCR text preview (first 500 chars):\n{ocr_text[:500]}")
                
                table = self.extract_table_from_ocr_text(ocr_text, page_num)
                if table and len(table['data_rows']) > 0:
                    tables.append(table)
                    print(f"DEBUG: Extracted table with {len(table['data_rows'])} rows from {config}")
                    break  # Use first successful extraction
            
            return tables
            
        except Exception as e:
            print(f"ERROR: OCR extraction failed for page {page_num}: {e}")
            import traceback
            print(traceback.format_exc())
            return []

    def extract_tables_with_pdfplumber_enhanced(self, file_path_or_content):
        """Enhanced table extraction with cross-page data reading until new header is found"""
        tables_raw = []
        
        if isinstance(file_path_or_content, (str, os.PathLike)):
            # File path
            with open(file_path_or_content, 'rb') as f:
                pdf_bytes = f.read()
        else:
            # Byte content
            pdf_bytes = file_path_or_content
            
        print(f"\n{'='*80}")
        print(f"DEBUG: Starting table extraction from PDF (size: {len(pdf_bytes)} bytes)")
        print(f"{'='*80}\n")
        
        # Open with PyMuPDF for OCR fallback
        pdf_doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            print(f"DEBUG: PDF has {len(pdf.pages)} pages")
            
            # Track active table across pages
            active_table = None
            
            for page_num, page in enumerate(pdf.pages, start=1):
                print(f"\n{'─'*80}")
                print(f"DEBUG: Processing page {page_num}/{len(pdf.pages)}")
                print(f"{'─'*80}")
                
                # Try to find tables on this page
                try:
                    # First, check if there's any text on the page
                    page_text = page.extract_text()
                    has_text = bool(page_text and len(page_text.strip()) > 50)
                    
                    print(f"DEBUG: Page {page_num} text extraction: {'SUCCESS' if has_text else 'NO TEXT'}")
                    
                    if has_text:
                        print(f"DEBUG: Extracted {len(page_text)} characters")
                        print(f"DEBUG: First 300 chars:\n{'-'*40}\n{page_text[:300]}\n{'-'*40}")
                        
                        # Try standard pdfplumber extraction
                        print(f"DEBUG: Attempting pdfplumber table extraction...")
                        page_tables = self.process_single_page_tables(page, page_num)
                        
                        if page_tables:
                            print(f"✅ DEBUG: pdfplumber found {len(page_tables)} table(s) on page {page_num}")
                            
                            # Process each table/row to check for headers
                            for i, tbl in enumerate(page_tables):
                                print(f"   Table {i}: {len(tbl['data_rows'])} rows × {tbl['col_count']} columns")
                                print(f"   Headers: {tbl['header'][:8]}")  # Show first 8
                                
                                # Check if the table header is a valid header row
                                is_valid_header = self.is_header_row(tbl['header'])
                                
                                if is_valid_header:
                                    print(f"   ✅ VALID HEADER detected on page {page_num}")
                                    print(f"      Header: {tbl['header']}")
                                    
                                    # Save previous active table if exists
                                    if active_table is not None:
                                        print(f"   💾 Saving previous table: {len(active_table['data_rows'])} rows from pages {active_table['pages']}")
                                        tables_raw.append(active_table)
                                    
                                    # Start new active table
                                    active_table = {
                                        "page": page_num,
                                        "table_index": tbl["table_index"],
                                        "header": tbl["header"],
                                        "data_rows": [],
                                        "col_count": tbl["col_count"],
                                        "pages": [page_num]
                                    }
                                    
                                    # Add data rows from this table, checking each row
                                    for row in tbl['data_rows']:
                                        # Check if this row is itself a header (new section starts)
                                        if self.is_header_row(row):
                                            print(f"   ⚠️  NEW HEADER found within data rows!")
                                            print(f"      Stopping previous table, starting new one")
                                            # Save current active table
                                            if active_table['data_rows']:  # Only save if has data
                                                tables_raw.append(active_table)
                                            # Start new table with this header
                                            active_table = {
                                                "page": page_num,
                                                "table_index": tbl["table_index"],
                                                "header": row,
                                                "data_rows": [],
                                                "col_count": len(row),
                                                "pages": [page_num]
                                            }
                                        else:
                                            # Regular data row - add to active table
                                            active_table['data_rows'].append(row)
                                    
                                    print(f"   🆕 Started new table with {len(active_table['data_rows'])} data rows")
                                
                                else:
                                    # Not a valid header - could be continuation of active table
                                    if active_table is not None:
                                        print(f"   ➡️  No new header found, continuing with active table")
                                        
                                        # Check header first - might be a duplicate header row
                                        if not self.is_header_row(tbl['header']):
                                            # Header row is data, add it
                                            active_table['data_rows'].append(tbl['header'])
                                        
                                        # Add all data rows, checking each for new headers
                                        for row in tbl['data_rows']:
                                            if self.is_header_row(row):
                                                print(f"   ⚠️  NEW HEADER detected in row: {row[:5]}...")
                                                # Save current table
                                                if active_table['data_rows']:
                                                    print(f"   💾 Saving table: {len(active_table['data_rows'])} rows from pages {active_table['pages']}")
                                                    tables_raw.append(active_table)
                                                # Start new table
                                                active_table = {
                                                    "page": page_num,
                                                    "table_index": tbl["table_index"],
                                                    "header": row,
                                                    "data_rows": [],
                                                    "col_count": len(row),
                                                    "pages": [page_num]
                                                }
                                            else:
                                                active_table['data_rows'].append(row)
                                        
                                        if page_num not in active_table['pages']:
                                            active_table['pages'].append(page_num)
                                        print(f"   ➕ Continued table, now has {len(active_table['data_rows'])} total rows")
                                    else:
                                        # No active table and not a valid header - skip or use with generic headers
                                        print(f"   ⏭️  Skipping table (no valid header and no active table)")
                        else:
                            print(f"⚠️  DEBUG: pdfplumber found NO tables on page {page_num}")
                            # If we have active table, continue (data might be on next page)
                            if active_table:
                                print(f"   ℹ️  Active table continues, checking next page...")
                            else:
                                # Try OCR fallback
                                print(f"⚠️  DEBUG: No active table, trying OCR fallback...")
                                ocr_tables = self.extract_tables_from_image_page(pdf_doc, page_num)
                                if ocr_tables:
                                    print(f"✅ DEBUG: OCR found {len(ocr_tables)} table(s) on page {page_num}")
                                    tables_raw.extend(ocr_tables)
                    else:
                        print(f"📷 DEBUG: Image-based page detected - using OCR")
                        # Image-based PDF - use OCR
                        ocr_tables = self.extract_tables_from_image_page(pdf_doc, page_num)
                        if ocr_tables:
                            print(f"✅ DEBUG: OCR found {len(ocr_tables)} table(s) on page {page_num}")
                            tables_raw.extend(ocr_tables)
                        else:
                            print(f"❌ DEBUG: OCR found no tables on page {page_num}")
                    
                except Exception as e:
                    print(f"❌ ERROR: Failed to process page {page_num}")
                    print(f"Error details: {str(e)}")
                    import traceback
                    print(f"Full traceback:\n{traceback.format_exc()}")
            
            # Save final active table if exists
            if active_table is not None and active_table['data_rows']:
                print(f"\n💾 Saving final active table: {len(active_table['data_rows'])} rows from pages {active_table['pages']}")
                tables_raw.append(active_table)
        
        pdf_doc.close()
        
        print(f"\n{'='*80}")
        print(f"DEBUG: EXTRACTION COMPLETE")
        print(f"Total tables extracted: {len(tables_raw)}")
        if tables_raw:
            for i, tbl in enumerate(tables_raw):
                pages_info = tbl.get('pages', [tbl['page']])
                print(f"  Table {i+1}: Pages {pages_info}, {len(tbl['data_rows'])} rows, {tbl['col_count']} cols")
                print(f"    Header: {tbl['header'][:5]}...")
        else:
            print(f"⚠️  WARNING: NO TABLES WERE EXTRACTED FROM ANY PAGE!")
        print(f"{'='*80}\n")
        
        return tables_raw

    def preprocess_image_for_ocr(self, image):
        """Enhanced image preprocessing for better OCR results using OpenCV"""
        try:
            # Convert PIL image to OpenCV format
            opencv_image = cv2.cvtColor(np.array(image), cv2.COLOR_RGB2BGR)
            
            # Convert to grayscale
            gray = cv2.cvtColor(opencv_image, cv2.COLOR_BGR2GRAY)
            
            # Apply Gaussian blur to reduce noise
            blurred = cv2.GaussianBlur(gray, (5, 5), 0)
            
            # Apply adaptive thresholding
            thresh = cv2.adaptiveThreshold(blurred, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, 
                                         cv2.THRESH_BINARY, 11, 2)
            
            # Morphological operations to clean up the image
            kernel = np.ones((2, 2), np.uint8)
            cleaned = cv2.morphologyEx(thresh, cv2.MORPH_CLOSE, kernel)
            
            # Convert back to PIL format
            processed_image = Image.fromarray(cleaned)
            
            # Enhance contrast
            enhancer = ImageEnhance.Contrast(processed_image)
            enhanced = enhancer.enhance(2.0)
            
            return enhanced
        except Exception as e:
            print(f"Error in image preprocessing: {e}")
            return image

    def extract_text_from_images(self, file_path_or_content):
        """Extract text from images in PDF using OCR - simple version (returns list of texts)"""
        image_texts = []
        
        try:
            if isinstance(file_path_or_content, str):
                doc = fitz.open(file_path_or_content)
            else:
                doc = fitz.open(stream=file_path_or_content, filetype="pdf")
            
            for page_num in range(len(doc)):
                page = doc.load_page(page_num)
                
                # Get images from the page
                image_list = page.get_images()
                
                for img_index, img in enumerate(image_list):
                    try:
                        # Get the image
                        xref = img[0]
                        pix = fitz.Pixmap(doc, xref)
                        
                        # Convert to PIL Image
                        if pix.n - pix.alpha < 4:  # GRAY or RGB
                            img_data = pix.tobytes("ppm")
                            img_pil = Image.open(BytesIO(img_data))
                        else:  # CMYK: convert to RGB first
                            pix = fitz.Pixmap(fitz.csRGB, pix)
                            img_data = pix.tobytes("ppm")
                            img_pil = Image.open(BytesIO(img_data))
                        
                        # Preprocess image for better OCR
                        processed_img = self.preprocess_image_for_ocr(img_pil)
                        
                        # Perform OCR with different configurations
                        ocr_configs = [
                            '--psm 6',  # Uniform block of text
                            '--psm 8',  # Single word
                            '--psm 7',  # Single text line
                            '--psm 13'  # Raw line
                        ]
                        
                        for config in ocr_configs:
                            try:
                                text = pytesseract.image_to_string(processed_img, config=config)
                                if text.strip():
                                    image_texts.append(text.strip())
                                    break  # Use first successful extraction
                            except:
                                continue
                        
                        pix = None  # Clean up
                        
                    except Exception as e:
                        print(f"Error processing image {img_index} on page {page_num}: {e}")
                        continue
            
            doc.close()
            
        except Exception as e:
            print(f"Error extracting text from images: {e}")
        
        return image_texts

    def extract_images_with_ocr(self, file_path_or_content):
        """Extract images and perform OCR with enhanced preprocessing - structured version (returns detailed data)"""
        images_ocr_results = []
        
        if isinstance(file_path_or_content, str):
            pdf = fitz.open(file_path_or_content)
        else:
            pdf = fitz.open(stream=file_path_or_content, filetype="pdf")
        
        for page_index in range(len(pdf)):
            page = pdf.load_page(page_index)
            
            # Get images from the page
            image_list = page.get_images(full=True)
            
            for img_index, img in enumerate(image_list):
                try:
                    # Get the image
                    xref = img[0]
                    pix = fitz.Pixmap(pdf, xref)
                    
                    # Convert to PIL Image
                    if pix.n - pix.alpha < 4:  # GRAY or RGB
                        img_data = pix.tobytes("ppm")
                        img_pil = Image.open(io.BytesIO(img_data))
                    else:  # CMYK: convert to RGB first
                        pix = fitz.Pixmap(fitz.csRGB, pix)
                        img_data = pix.tobytes("ppm")
                        img_pil = Image.open(io.BytesIO(img_data))
                    
                    # Preprocess image for better OCR
                    processed_img = self.preprocess_image_for_ocr(img_pil)
                    
                    # Perform OCR with different configurations
                    ocr_configs = [
                        '--psm 6',  # Uniform block of text
                        '--psm 4',  # Single column of text
                        '--psm 3',  # Fully automatic page segmentation
                        '--psm 11', # Sparse text
                    ]
                    
                    extracted_text = ""
                    for config in ocr_configs:
                        try:
                            text = pytesseract.image_to_string(processed_img, config=config)
                            if text.strip():
                                extracted_text = text.strip()
                                break  # Use first successful extraction
                        except Exception as ocr_error:
                            print(f"OCR config {config} failed: {ocr_error}")
                            continue
                    
                    if extracted_text:
                        images_ocr_results.append({
                            "page": page_index + 1,
                            "image_index": img_index,
                            "text": extracted_text
                        })
                    
                    pix = None  # Clean up
                    
                except Exception as e:
                    print(f"Error processing image {img_index} on page {page_index + 1}: {e}")
                    continue
        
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

    def process_pdf(self, file_content, vendor_name="", columns_to_include=None):
        """Process PDF and extract both vendor details and table data - ENHANCED with column filtering"""
        try:
            # Extract text for vendor details
            full_text = self.extract_text_with_pymupdf(file_content)
            vendor_details = self.extract_vendor_details(full_text)
            
            # Override vendor name if provided
            if vendor_name:
                vendor_details["Vendor Name"] = vendor_name
            
            # Extract tables with page-wise processing
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_content)
            
            print(f"DEBUG: Extracted {len(tables_raw)} raw tables from PDF")
            
            # Process tables into DataFrame format - organize by page
            page_wise_tables = {}
            all_processed_tables = []
            
            for table_info in tables_raw:
                page_num = table_info["page"]
                
                print(f"DEBUG: Processing table on page {page_num} with {len(table_info['data_rows'])} rows")
                
                if table_info["data_rows"]:
                    df = pd.DataFrame(table_info["data_rows"], columns=table_info["header"])
                    
                    print(f"DEBUG: Original columns: {list(df.columns)}")
                    print(f"DEBUG: DataFrame shape: {df.shape}")
                    print(f"DEBUG: First 2 rows before processing:\n{df.head(2)}")
                    
                    # Drop rows that are completely empty
                    df = df.dropna(how='all').reset_index(drop=True)
                    
                    # Check if there's ANY data at all in the dataframe
                    has_any_data = False
                    for col in df.columns:
                        non_empty = df[col].astype(str).str.strip().replace('', pd.NA).notna().sum()
                        if non_empty > 0:
                            has_any_data = True
                            print(f"DEBUG: Column '{col}' has {non_empty} non-empty values")
                            break
                    
                    if not has_any_data:
                        print(f"DEBUG: Table on page {page_num} has NO data - skipping")
                        continue
                    
                    print(f"DEBUG: DataFrame has data, proceeding with processing")
                    
                    # Apply header mapping with duplicate handling
                    mapped_columns = {}
                    used_standard_names = {}
                    
                    for col in df.columns:
                        clean_col = self.clean_header_cell(col)
                        if clean_col in self.HEADER_MAP:
                            standard_name = self.HEADER_MAP[clean_col]
                            
                            # Handle duplicates by adding suffix
                            if standard_name in used_standard_names:
                                used_standard_names[standard_name] += 1
                                unique_name = f"{standard_name}_{used_standard_names[standard_name]}"
                                mapped_columns[col] = unique_name
                            else:
                                used_standard_names[standard_name] = 0
                                mapped_columns[col] = standard_name
                    
                    if mapped_columns:
                        df = df.rename(columns=mapped_columns)
                        print(f"DEBUG: Mapped columns: {mapped_columns}")
                    
                    print(f"DEBUG: Columns after mapping: {list(df.columns)}")
                    
                    # Check for and log any duplicate columns
                    if len(df.columns) != len(set(df.columns)):
                        duplicates = [col for col in df.columns if list(df.columns).count(col) > 1]
                        print(f"WARNING: Duplicate columns detected: {set(duplicates)}")
                        # Make columns unique
                        new_cols = []
                        seen = {}
                        for col in df.columns:
                            if col in seen:
                                seen[col] += 1
                                new_cols.append(f"{col}_{seen[col]}")
                            else:
                                seen[col] = 0
                                new_cols.append(col)
                        df.columns = new_cols
                        print(f"DEBUG: Fixed duplicate columns: {list(df.columns)}")
                    
                    # Determine which fields to use
                    if columns_to_include:
                        # Use provided columns
                        fields_to_use = columns_to_include
                        print(f"DEBUG: Using provided columns: {fields_to_use}")
                    else:
                        # Use fixed fields
                        fields_to_use = self.FIXED_FIELDS
                        print(f"DEBUG: Using FIXED_FIELDS: {fields_to_use}")
                    
                    # First pass: Try to map by column name patterns (before numeric inference)
                    print(f"DEBUG: First pass - mapping by column name patterns...")
                    print(f"DEBUG: Checking {len(df.columns)} columns for pattern matches...")
                    
                    for col in df.columns:
                        col_lower = str(col).lower().strip()
                        col_clean = re.sub(r'[^\w]', '', col_lower)  # Remove all non-alphanumeric
                        
                        print(f"DEBUG:   Analyzing column: '{col}' (clean: '{col_clean}')")
                        
                        # Quantity patterns
                        if 'quantity' not in df.columns:
                            qty_patterns = ['qty', 'qnty', 'nos', 'quantity', 'count']
                            matched_pattern = None
                            for pattern in qty_patterns:
                                if pattern in col_clean:
                                    matched_pattern = pattern
                                    break
                            
                            if matched_pattern:
                                print(f"DEBUG:   ✅ Matched '{col}' to 'quantity' (pattern: '{matched_pattern}')")
                                try:
                                    df['quantity'] = pd.to_numeric(df[col].astype(str).str.replace(',', '').str.replace('/', ''), errors='coerce').fillna(0)
                                    print(f"DEBUG:   Successfully created 'quantity' column from '{col}'")
                                    print(f"DEBUG:   Sample values: {df['quantity'].head(3).tolist()}")
                                except Exception as e:
                                    print(f"DEBUG:   Failed to convert '{col}' to quantity: {e}")
                                    df['quantity'] = 0
                        
                        # Unit patterns  
                        if 'unit' not in df.columns:
                            unit_patterns = ['unit', 'units', 'uom', 'measure']
                            if col_clean in unit_patterns or any(pattern == col_clean for pattern in unit_patterns):
                                print(f"DEBUG: Mapping column '{col}' to 'unit' (pattern match)")
                                df['unit'] = df[col].fillna("")
                        
                        # Floor patterns
                        if 'floor' not in df.columns:
                            floor_patterns = ['floor', 'level', 'storey']
                            if col_clean in floor_patterns:
                                print(f"DEBUG: Mapping column '{col}' to 'floor' (pattern match)")
                                df['floor'] = df[col].fillna("")
                        
                        # Zone patterns  
                        if 'zone' not in df.columns:
                            zone_patterns = ['zone', 'area', 'section', 'room', 'location']
                            if col_clean in zone_patterns:
                                print(f"DEBUG: Mapping column '{col}' to 'zone' (pattern match)")
                                df['zone'] = df[col].fillna("")
                    
                    # Smart column inference - ENHANCED to detect quantity/rate/total patterns
                    print(f"DEBUG: Second pass - smart numeric column inference...")
                    
                    # Collect all numeric columns with their stats
                    numeric_columns = []
                    for col in df.columns:
                        try:
                            # Sample all non-null values for better analysis
                            sample_values = df[col].dropna()
                            if len(sample_values) > 0:
                                # Try to convert to numeric
                                numeric_test = pd.to_numeric(sample_values.astype(str).str.replace(',', ''), errors='coerce')
                                numeric_ratio = numeric_test.notna().sum() / len(sample_values)
                                
                                if numeric_ratio > 0.3:  # At least 30% are numeric
                                    numeric_values = numeric_test.dropna()
                                    if len(numeric_values) > 0:
                                        avg_value = numeric_values.mean()
                                        max_value = numeric_values.max()
                                        min_value = numeric_values.min()
                                        
                                        numeric_columns.append({
                                            'name': col,
                                            'avg': avg_value,
                                            'max': max_value,
                                            'min': min_value,
                                            'numeric_ratio': numeric_ratio
                                        })
                                        print(f"DEBUG: Column '{col}' is numeric - avg: {avg_value:.2f}, min: {min_value}, max: {max_value}, ratio: {numeric_ratio:.2f}")
                        except Exception as e:
                            pass
                    
                    # Sort by average value (ascending)
                    numeric_columns.sort(key=lambda x: x['avg'])
                    
                    print(f"DEBUG: Found {len(numeric_columns)} numeric columns")
                    
                    # Smart mapping based on column position and value ranges
                    if numeric_columns:
                        # Strategy: Typically in invoices - QTY (small), RATE (medium), TOTAL (large)
                        # Find 3 columns that best fit this pattern
                        
                        for nc in numeric_columns:
                            col = nc['name']
                            avg = nc['avg']
                            
                            # Skip if already mapped
                            if col in ['quantity', 'rate', 'total']:
                                continue
                            
                            # Map based on value characteristics
                            # Quantity: typically small numbers (1-1000), usually integers
                            if 'quantity' not in df.columns:
                                if avg < 500 and nc['max'] < 10000:  # Small to medium range
                                    print(f"DEBUG: Mapping '{col}' to 'quantity' (avg={avg:.2f}, max={nc['max']})")
                                    df['quantity'] = pd.to_numeric(df[col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                                    continue
                            
                            # Rate: medium numbers (100-100,000), can be decimal
                            if 'rate' not in df.columns:
                                if 50 <= avg < 100000:
                                    print(f"DEBUG: Mapping '{col}' to 'rate' (avg={avg:.2f})")
                                    df['rate'] = pd.to_numeric(df[col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                                    continue
                            
                            # Total: large numbers (usually > 1000)
                            if 'total' not in df.columns:
                                if avg >= 500:
                                    print(f"DEBUG: Mapping '{col}' to 'total' (avg={avg:.2f})")
                                    df['total'] = pd.to_numeric(df[col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                                    continue
                        
                        # If we still don't have quantity but have numeric columns, use the smallest
                        if 'quantity' not in df.columns and numeric_columns:
                            smallest_col = numeric_columns[0]['name']
                            if smallest_col not in ['rate', 'total']:
                                print(f"DEBUG: Mapping smallest numeric column '{smallest_col}' to 'quantity' as fallback")
                                df['quantity'] = pd.to_numeric(df[smallest_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                        
                        # If we still don't have rate but have numeric columns, use middle one
                        if 'rate' not in df.columns and len(numeric_columns) >= 2:
                            middle_col = numeric_columns[len(numeric_columns)//2]['name']
                            if middle_col not in ['quantity', 'total']:
                                print(f"DEBUG: Mapping middle numeric column '{middle_col}' to 'rate' as fallback")
                                df['rate'] = pd.to_numeric(df[middle_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                        
                        # If we still don't have total but have numeric columns, use the largest
                        if 'total' not in df.columns and numeric_columns:
                            largest_col = numeric_columns[-1]['name']
                            if largest_col not in ['quantity', 'rate']:
                                print(f"DEBUG: Mapping largest numeric column '{largest_col}' to 'total' as fallback")
                                df['total'] = pd.to_numeric(df[largest_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                    
                    # Ensure all required fields are present
                    for field in fields_to_use:
                        if field not in df.columns:
                            if field in ['quantity', 'rate', 'total']:
                                df[field] = 0
                            elif field == 'images':
                                # For images, we need to assign empty list to each row individually
                                df[field] = [[] for _ in range(len(df))]
                                print(f"DEBUG: Added 'images' field as empty list for each row (PDFs don't have embedded images)")
                            else:
                                df[field] = ""
                    
                    # Select only required fields
                    print(f"DEBUG: Selecting fields: {fields_to_use}")
                    print(f"DEBUG: Available columns before selection: {list(df.columns)}")
                    
                    # Only select fields that exist
                    existing_fields = [f for f in fields_to_use if f in df.columns]
                    if not existing_fields:
                        print(f"ERROR: None of the required fields exist in DataFrame")
                        print(f"Required: {fields_to_use}")
                        print(f"Available: {list(df.columns)}")
                        continue
                    
                    df = df[existing_fields]
                    print(f"DEBUG: Selected fields: {list(df.columns)}")
                    
                    # Clean numeric columns - handle commas and large numbers
                    for col in ['quantity', 'rate', 'total']:
                        if col in df.columns:
                            try:
                                # Remove commas and convert to numeric
                                df[col] = df[col].apply(
                                    lambda x: re.sub(r'[^\d.]', '', str(x)) if isinstance(x, str) else x
                                )
                                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                                print(f"DEBUG: Cleaned numeric column '{col}'")
                            except Exception as e:
                                print(f"WARNING: Failed to clean column '{col}': {e}")
                                df[col] = 0
                    
                    # FILTER OUT EMPTY ROWS
                    # A row is considered empty if all string fields are empty and all numeric fields are 0
                    def is_empty_row(row):
                        has_data = False
                        for col, val in row.items():
                            # Skip images field in empty check
                            if col == 'images':
                                continue
                            
                            # Check if the cell has any meaningful data
                            # Handle list values (like images) - check if it's a non-empty list
                            if isinstance(val, list):
                                if len(val) > 0:
                                    has_data = True
                                    break
                                continue
                            
                            # For scalar values, use pd.isna
                            try:
                                if pd.isna(val):
                                    continue
                            except (ValueError, TypeError):
                                # If pd.isna fails, check manually
                                if val is None or val == '':
                                    continue
                            
                            if col in ['quantity', 'rate', 'total']:
                                # For numeric fields, check if non-zero
                                if val != 0 and val != "0":
                                    has_data = True
                                    break
                            else:
                                # For string fields, check if not empty after stripping
                                val_str = str(val).strip()
                                if val_str != "" and val_str.lower() not in ['nan', 'none', 'null', '[]']:
                                    has_data = True
                                    break
                        
                        return not has_data  # Return True if row is empty (no data found)
                    
                    # Filter out empty rows
                    before_filter = len(df)
                    df = df[~df.apply(is_empty_row, axis=1)].reset_index(drop=True)
                    after_filter = len(df)
                    print(f"DEBUG: Filtered {before_filter - after_filter} empty rows (kept {after_filter})")
                    
                    print(f"DEBUG: Rows after filtering empty: {len(df)}")
                    print(f"DEBUG: First 2 rows after filtering:\n{df.head(2)}")
                    
                    if len(df) > 0:  # Only add if there are non-empty rows
                        # Convert to records and handle images field
                        records = df.to_dict('records')
                        
                        # Ensure images field is a list in each record (not scalar)
                        for record in records:
                            if 'images' in record:
                                # If images is not already a list, make it one
                                if not isinstance(record['images'], list):
                                    record['images'] = []
                        
                        table_data = {
                            "page": page_num,
                            "table_index": table_info["table_index"],
                            "data": records
                        }
                        
                        # Add to page-wise organization
                        if page_num not in page_wise_tables:
                            page_wise_tables[page_num] = []
                        page_wise_tables[page_num].append(table_data)
                        
                        # Add to overall list (for backward compatibility)
                        all_processed_tables.append(table_data)
                    else:
                        print(f"DEBUG: Skipping table on page {page_num} - all rows were empty")
            
            print(f"DEBUG: Final result: {len(all_processed_tables)} tables with data")
            
            if len(all_processed_tables) == 0:
                print("WARNING: No tables with data were found in the PDF")
                print("SUGGESTION: The PDF might be:")
                print("  - Image-based (scanned document)")
                print("  - Have complex table structures")
                print("  - Use non-standard formatting")
                print("Consider using OCR or manual extraction")
            
            return {
                "vendor_details": vendor_details,
                "tables": all_processed_tables,  # Original format for backward compatibility
                "page_wise_tables": page_wise_tables,  # NEW: Page-wise organization
                "total_tables": len(all_processed_tables),
                "pages_with_tables": list(page_wise_tables.keys())  # NEW: List of pages that have tables
            }
            
        except Exception as e:
            import traceback
            print(f"ERROR in process_pdf: {traceback.format_exc()}")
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