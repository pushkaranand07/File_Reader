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
        self.HEADER_MAP = {
            "sr": "Serial Number", "no": "Serial Number", "item no": "Serial Number", 
            "sno": "Serial Number", "item number": "Serial Number", "item": "Serial Number", 
            "serial": "Serial Number", "serial no": "Serial Number", "sl no": "Serial Number", 
            "sr no": "Serial Number", "sr.": "Serial Number", "sr.no": "Serial Number",
            
            "desc": "description", "spec": "description", "particular": "description", 
            "particulars": "description", "product": "description", "specification": "description",
            "details": "description", "product description": "description", 
            "item description": "description", "description": "description", "part": "description",
            
            "model": "specification", "code": "specification", "model code": "specification", 
            "product code": "specification", "item code": "specification", "sku": "specification", 
            "model no": "specification", "product id": "specification", "part no": "specification",
            "article": "specification", "product number": "specification",
            
            "qty": "quantity", "qty.": "quantity", "quantity": "quantity", "units": "quantity",
            "unit count": "quantity", "number": "quantity", "count": "quantity", 
            "total qty": "quantity", "area":"quantity", "Area":"quantity","UNITS":"quantity","QTY":"quantity",
            
            "rate": "rate", "price": "rate", "unit price": "rate", "cost": "rate", 
            "unit cost": "rate", "selling price": "rate", "price per unit": "rate"," RATE":"rate",
            
            "amount": "total", "total": "total", "value": "total", "net amount": "total",
            "subtotal": "total", "line total": "total", "item total": "total", "amt": "total",
            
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
        if cell is None:
            return ""
        cell = str(cell).strip().replace('\n', ' ').replace('\r', ' ')
        cell_clean = re.sub(r'[^\w\s.%/()-]', '', cell.lower())
        cell_clean = re.sub(r'\s+', ' ', cell_clean).strip()
        return cell_clean

    def is_likely_header(self, cell):
        cell_clean = self.clean_header_cell(cell)
        if not cell_clean:
            return False
        
        if cell_clean in self.COMMON_HEADERS:
            return True
            
        civil_headers = ['sr no', 'particulars', 'units', 'qty', 'rate', 'amount', 
                        'description', 'item no', 'item description']
        if cell_clean in civil_headers:
            return True
            
        for hdr in self.COMMON_HEADERS + civil_headers:
            if len(cell_clean) >= 2 and len(hdr) >= 2:
                if (cell_clean in hdr or hdr in cell_clean):
                    return True
        
        business_headers = ['name', 'type', 'area', 'location', 'floor', 'opening', 'width', 'height']
        if cell_clean in business_headers:
            return True
            
        return False

    def map_common_headers(self, header):
        standardized = []
        
        for h in header:
            found = False
            clean_h = self.clean_header_cell(h)
            if not clean_h:
                standardized.append("")
                continue

            if clean_h in self.HEADER_MAP:
                standardized.append(self.HEADER_MAP[clean_h])
                found = True
            else:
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
        header = []
        
        for i, cell in enumerate(row):
            cell_content = str(cell).strip() if cell is not None else ""
            
            if not cell_content or "unnamed" in cell_content.lower():
                fallback = fallback_header[i] if i < len(fallback_header) else f"col{i+1}"
                header.append(self.clean_header_cell(fallback))
            else:
                cleaned = self.clean_header_cell(cell)
                header.append(cleaned)
        
        header = self.map_common_headers(header)
        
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
        if isinstance(file_path_or_content, (str, os.PathLike)):
            with open(file_path_or_content, 'rb') as f:
                pdf_bytes = f.read()
        else:
            pdf_bytes = file_path_or_content
            
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pages_text = []
        for i, page in enumerate(doc, start=1):
            text = page.get_text("text")
            pages_text.append(text)
        doc.close()
        return "\n".join(pages_text)

    def extract_vendor_name_advanced(self, text, image_texts=None):
        vendor_info = {
            "name": "",
            "confidence": 0,
            "source": ""
        }
        
        all_texts = [text]
        if image_texts:
            all_texts.extend(image_texts)
        
        combined_text = " ".join(all_texts)
        
        vendor_patterns = [
            r"(?:company|firm|enterprise|corporation|corp|ltd|limited|inc|pvt)\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:pvt\.?\s*ltd|limited|inc|corp|corporation)",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:associates?|studio|designs?|dÃ©cor)",
            r"vendor\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"supplier\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"from\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})",
            r"^([A-Z][A-Za-z\s&.,-]{2,50})\s*(?:\n|\r)",
            r"^([A-Z\s&.,-]{3,50})\s*$",
            r"([A-Z][A-Za-z\s&.,-]{2,50}),?\s*\d+[,\s]",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s*(?:road|street|avenue|floor|building)",
            r"([A-Z][A-Za-z\s&.,-]{2,50})@",
            r"([A-Z][A-Za-z\s&.,-]{2,50})\s*gst\s*no",
            r"gst\s*no.*?([A-Z][A-Za-z\s&.,-]{2,50})",
            r'(?:civil|construction|contractor|associate|enterprise)\s*:?\s*([A-Z][A-Za-z\s&.,-]{2,50})',
            r'([A-Z][A-Za-z\s&.,-]{2,50})\s+(?:associate|contractor|enterprise|construction)',
        ]
        
        known_vendors = {
            "PSR ASSOCIATE": 95,
            "SHREE DESIGN DÃ‰COR": 90,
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
        
        text_upper = combined_text.upper()
        for vendor, confidence in known_vendors.items():
            if vendor.upper() in text_upper:
                if confidence > vendor_info["confidence"]:
                    vendor_info["name"] = vendor
                    vendor_info["confidence"] = confidence
                    vendor_info["source"] = "Known vendor match"
        
        if vendor_info["confidence"] < 80:
            for pattern in vendor_patterns:
                matches = re.finditer(pattern, combined_text, re.IGNORECASE | re.MULTILINE)
                for match in matches:
                    candidate = match.group(1).strip()
                    candidate = re.sub(r'[^\w\s&.,-]', '', candidate).strip()
                    
                    if len(candidate) < 3 or len(candidate) > 50:
                        continue
                    if candidate.lower() in ['to', 'from', 'date', 'phone', 'email', 'address']:
                        continue
                    
                    confidence = 60
                    
                    if any(word in candidate.lower() for word in ['studio', 'design', 'associate', 'pvt', 'ltd']):
                        confidence += 20
                    
                    if candidate[0].isupper():
                        confidence += 10
                    
                    if 10 <= len(candidate) <= 30:
                        confidence += 10
                    
                    if confidence > vendor_info["confidence"]:
                        vendor_info["name"] = candidate
                        vendor_info["confidence"] = confidence
                        vendor_info["source"] = f"Pattern: {pattern[:30]}..."
        
        return vendor_info

    def extract_gst_number(self, text, image_texts=None):
        all_texts = [text]
        if image_texts:
            all_texts.extend(image_texts)
        
        combined_text = " ".join(all_texts)
        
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
        
        vendor_info = self.extract_vendor_name_advanced(text, image_texts)
        details["Vendor Name"] = vendor_info["name"]
        
        details["GST Number"] = self.extract_gst_number(text, image_texts)
        
        phone_patterns = [
            r'\b(?:\+91[-.\s]?)?[789]\d{9}\b',
            r'\b(?:\+91[-.\s]?)?[0-9]{2,4}[-.\s]?[0-9]{7,8}\b',
            r'(?:phone|ph|mob|mobile|tel)\s*:?\s*([\d\s\-+()]{10,15})',
        ]
        
        for pattern in phone_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                phone = re.sub(r'[^\d+]', '', matches[0])
                if len(phone) >= 10:
                    details["Phone"] = matches[0]
                    break
        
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
        
        address_patterns = [
            r'(?:address|addr)\s*:?\s*([A-Za-z0-9\s,.-]{10,100})',
            r'([A-Za-z0-9\s,.-]+(?:road|street|avenue|floor|building|mumbai|delhi|bangalore)[A-Za-z0-9\s,.-]*)',
        ]
        
        for pattern in address_patterns:
            matches = re.findall(pattern, combined_text, re.IGNORECASE)
            if matches:
                address = matches[0].strip()
                if len(address) > 10:
                    details["Address"] = address[:100]
                    break
        
        return details

    def pad_row(self, row, target_length):
        if len(row) >= target_length:
            return row[:target_length]
        return row + [''] * (target_length - len(row))

    def valid_data_row(self, row):
        if not row:
            return False
            
        non_empty = sum(1 for cell in row if str(cell).strip())
        
        if non_empty < 2:
            return False
            
        text_content = ' '.join(str(cell) for cell in row).lower()
        if any(word in text_content for word in ['total', 'subtotal', 'grand total', 'amount']):
            has_numbers = any(re.search(r'\d+', str(cell)) for cell in row)
            return has_numbers
            
        return True

    def remove_empty_columns(self, header, data_rows):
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
        
        new_header = [col for idx, col in enumerate(header) if idx not in to_remove]
        new_data_rows = []
        for row in data_rows:
            new_row = [cell for idx, cell in enumerate(row) if idx not in to_remove]
            new_data_rows.append(new_row)
            
        return new_header, new_data_rows

    def extract_tables_with_pdfplumber_enhanced(self, file_path_or_content):
        tables_raw = []
        
        if isinstance(file_path_or_content, (str, os.PathLike)):
            with open(file_path_or_content, 'rb') as f:
                pdf_bytes = f.read()
        else:
            pdf_bytes = file_path_or_content
            
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            for page_num, page in enumerate(pdf.pages, start=1):
                table_settings = [
                    {"vertical_strategy": "lines", "horizontal_strategy": "lines", "snap_tolerance": 8},
                    {"vertical_strategy": "text", "horizontal_strategy": "text", "join_tolerance": 5},
                    {"explicit_vertical_lines": [], "explicit_horizontal_lines": []},
                    {"edge_min_length": 3, "min_words_vertical": 2, "min_words_horizontal": 1},
                    {}
                ]
                
                best_tables = []
                for settings in table_settings:
                    try:
                        page_tables = page.extract_tables(table_settings=settings)
                        if page_tables and len(page_tables) > len(best_tables):
                            best_tables = page_tables
                    except:
                        continue
                
                for table_idx, table in enumerate(best_tables):
                    if not table or len(table) < 2:
                        continue
                    
                    max_cols = max(len(r) for r in table)
                    if max_cols < 2:
                        continue
                    
                    processed_table = []
                    for row in table:
                        cleaned_row = []
                        for cell in row:
                            if cell is None:
                                cleaned_row.append("")
                            else:
                                cell_str = str(cell).strip()
                                cell_str = re.sub(r'\s+', ' ', cell_str)
                                cleaned_row.append(cell_str)
                        processed_table.append(self.pad_row(cleaned_row, max_cols))
                    
                    if len(processed_table) < 2:
                        continue
                    
                    header_scores = []
                    for idx, row in enumerate(processed_table[:3]):
                        score = sum(1 for cell in row if self.is_likely_header(cell))
                        header_scores.append((idx, score))
                    
                    header_scores.sort(key=lambda x: x[1], reverse=True)
                    header_row_idx = header_scores[0][0] if header_scores[0][1] > 0 else 0
                    
                    fallback_header = [f"col{i+1}" for i in range(max_cols)]
                    header_candidate = processed_table[header_row_idx]
                    final_header = self.promote_header_if_possible(header_candidate, fallback_header)
                    
                    data_rows = []
                    for row in processed_table[header_row_idx + 1:]:
                        padded_row = self.pad_row(row, len(final_header))
                        if self.valid_data_row(padded_row):
                            data_rows.append(padded_row)
                    
                    if data_rows:
                        tables_raw.append({
                            "page": page_num,
                            "table_index": table_idx,
                            "header": final_header,
                            "data_rows": data_rows,
                            "col_count": len(final_header)
                        })
        return tables_raw

    def extract_images_with_ocr(self, file_path_or_content):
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
        if not tables_raw:
            return {}
            
        groups = defaultdict(list)
        for tbl in tables_raw:
            col_count = tbl["col_count"]
            matched = False
            for existing_count in groups.keys():
                if abs(existing_count - col_count) <= 1:
                    groups[existing_count].append(tbl)
                    matched = True
                    break
            if not matched:
                groups[col_count].append(tbl)

        merged_tables = {}
        for col_count, tbls in groups.items():
            if not tbls:
                continue
                
            best_table = max(tbls, key=lambda x: len(x["header"]))
            header = best_table["header"]
            
            merged_rows = []
            for tbl in tbls:
                for row in tbl["data_rows"]:
                    padded_row = self.pad_row(row, len(header))
                    merged_rows.append(padded_row)
                    
            pages = sorted(set(tbl["page"] for tbl in tbls))
            
            clean_header, clean_data_rows = self.remove_empty_columns(header, merged_rows)
            
            if clean_header and clean_data_rows:
                merged_tables[len(clean_header)] = {
                    "header": clean_header,
                    "data_rows": clean_data_rows,
                    "pages": pages,
                    "source_tables": [(tbl["page"], tbl["table_index"]) for tbl in tbls]
                }
        return merged_tables

    def process_pdf_enhanced(self, file_path_or_content):
        try:
            full_text = self.extract_text_with_pymupdf(file_path_or_content)
            image_ocr_results = self.extract_images_with_ocr(file_path_or_content)
            image_texts = [result["text"] for result in image_ocr_results]
            
            vendor_details = self.extract_vendor_details(full_text, image_texts)
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_path_or_content)
            merged_tables = self.merge_tables_by_col_count(tables_raw)
            
            if not merged_tables:
                tables_df = pd.DataFrame()
            else:
                best_table_key = max(merged_tables.keys(),
                                 key=lambda k: len(merged_tables[k]["data_rows"]))
                best_table = merged_tables[best_table_key]
                tables_df = pd.DataFrame(best_table["data_rows"], columns=best_table["header"])
                tables_df = tables_df.dropna(how='all').reset_index(drop=True)
                
                mapped_columns = {}
                for col in tables_df.columns:
                    clean_col = self.clean_header_cell(col)
                    if clean_col in self.HEADER_MAP:
                        mapped_columns[col] = self.HEADER_MAP[clean_col]
                
                if mapped_columns:
                    tables_df = tables_df.rename(columns=mapped_columns)
                
                for field in self.FIXED_FIELDS:
                    if field not in tables_df.columns:
                        if field in ['quantity', 'rate', 'total']:
                            tables_df[field] = 0
                        else:
                            tables_df[field] = ""
                
                tables_df = tables_df[self.FIXED_FIELDS]
                
                for col in ['quantity', 'rate', 'total']:
                    tables_df[col] = pd.to_numeric(tables_df[col], errors='coerce').fillna(0)
            
            return {
                "tables": tables_df,
                "vendor_details": vendor_details,
                "image_ocr": image_ocr_results
            }
            
        except Exception as e:
            raise Exception(f"Could not process PDF: {e}")

    def process_pdf(self, file_content, vendor_name=""):
        try:
            full_text = self.extract_text_with_pymupdf(file_content)
            vendor_details = self.extract_vendor_details(full_text)
            
            if vendor_name:
                vendor_details["Vendor Name"] = vendor_name
            
            tables_raw = self.extract_tables_with_pdfplumber_enhanced(file_content)
            
            processed_tables = []
            for table_info in tables_raw:
                if table_info["data_rows"]:
                    df = pd.DataFrame(table_info["data_rows"], columns=table_info["header"])
                    df = df.dropna(how='all').reset_index(drop=True)
                    
                    mapped_columns = {}
                    for col in df.columns:
                        clean_col = self.clean_header_cell(col)
                        if clean_col in self.HEADER_MAP:
                            mapped_columns[col] = self.HEADER_MAP[clean_col]
                    
                    if mapped_columns:
                        df = df.rename(columns=mapped_columns)
                    
                    for field in self.FIXED_FIELDS:
                        if field not in df.columns:
                            if field in ['quantity', 'rate', 'total']:
                                df[field] = 0
                            else:
                                df[field] = ""
                    
                    df = df[self.FIXED_FIELDS]
                    
                    for col in ['quantity', 'rate', 'total']:
                        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                    
                    processed_tables.append({
                        "page": table_info["page"],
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
        tables = []
        
        with pdfplumber.open(BytesIO(file_content)) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                page_tables = page.extract_tables()
                
                for table_idx, table in enumerate(page_tables):
                    if table and len(table) > 1:
                        tables.append({
                            "page": page_num,
                            "table_index": table_idx,
                            "data": table
                        })
        
        return tables