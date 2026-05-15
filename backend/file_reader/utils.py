import pandas as pd
import io
import re
import base64
import json
from typing import Dict, List, Optional
from datetime import datetime, date
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

def detect_excel_headers(content, sheet_name: Optional[str] = None):
    """
    Enhanced function to detect proper headers in Excel file
    """
    try:
        # Load workbook to analyze structure
        wb = load_workbook(io.BytesIO(content), data_only=True)
        
        # Use specified sheet or active sheet
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.active
        
        # Get first 10 rows with data for header detection
        data_rows = []
        for row in ws.iter_rows(values_only=True, max_row=10):  # Check first 10 rows only
            if any(cell for cell in row if cell is not None and str(cell).strip()):
                data_rows.append([str(cell).strip() if cell is not None else "" for cell in row])
        
        if not data_rows:
            return None, 0
        
        # Look for header row patterns
        header_patterns = [
            r'^s\.?no\.?', r'^sr\.?no\.?', r'^serial', r'^name', r'^item', 
            r'^product', r'^description', r'^qty', r'^quantity', r'^price', 
            r'^rate', r'^unit\s*price', r'^unit[_\s]?rate', r'^amount', r'^total', r'^email', r'^phone', r'^address',
            r'^#', r'^no\.?', r'^floor', r'^zone', r'^brand', r'^unit', r'^colour', r'^dimension',
            r'^image', r'^color', r'^specification', r'^spec'
        ]
        
        best_header_row = 0
        best_score = 0
        
        for row_idx, row in enumerate(data_rows):
            score = 0
            non_empty_cells = 0
            header_matches = 0
            
            for cell in row:
                if cell and len(cell) > 0:
                    non_empty_cells += 1
                    cell_lower = cell.lower().strip()
                    
                    for pattern in header_patterns:
                        if re.match(pattern, cell_lower):
                            score += 3
                            header_matches += 1
                            break
                    
                    if len(cell) < 50 and not cell.isdigit():
                        score += 1
                    
                    if 'unnamed' in cell_lower:
                        score -= 2
            
            if header_matches >= 3:
                score += header_matches * 2
            if non_empty_cells >= 3:
                score += non_empty_cells
            if header_matches >= 4:
                score += 10
            
            if score > best_score and non_empty_cells >= 2:
                best_score = score
                best_header_row = row_idx
        
        return data_rows[best_header_row] if best_score > 0 else None, best_header_row
        
    except Exception as e:
        print(f"Error detecting headers: {e}")
        return None, 0

def clean_column_names(headers):
    """
    Clean and standardize column names
    """
    cleaned_headers = []
    seen_names = set()
    
    for i, header in enumerate(headers):
        if header is None or str(header).strip() == "":
            if i == 0:
                clean_name = "serial number"
            else:
                clean_name = f"Column_{i+1}"
        else:
            clean_name = str(header).strip()
            clean_name = re.sub(r'[\[\]{}()<>?\/\\|~`]', '', clean_name)  
            clean_name = re.sub(r'\s+', '_', clean_name)
            clean_name = clean_name.title()
            
            original_name = clean_name
            counter = 1
            while clean_name in seen_names:
                clean_name = f"{original_name}_{counter}"
                counter += 1
        
        seen_names.add(clean_name)
        cleaned_headers.append(clean_name)
    
    return cleaned_headers

def map_columns_to_standard(columns: List[str]) -> tuple[Dict[str, str], List[str]]:
    """
    Map column names to standard names based on common patterns
    """
    patterns = {
        r's\.?no\.?|sr\.?no\.?|sr|serial|id|#|no\.?': 'serial_number',
        r'name|item|product|description|description_&_specification|title': 'description',
        r'qty|quantity|count|area|Area|number|estimated_total': 'quantity',
        r'price|rate|cost|unit\s*price|unit[_\s]?rate': 'rate',
        r'total|amount|sum|value': 'total',
        r'floor|Floor|level|Level|storey|Storey': 'floor',
        r'zone|Zone|area|Area|section|Section': 'zone',
        r'unit|uom|measurement|size|dimension|Unit': 'unit',
        r'brand|brand|make|manufacturer|company': 'brand',
    }
    
    mapping = {}
    unmapped = []
    
    for col in columns:
        col_lower = col.lower().strip()
        mapped = False
        
        for pattern, standard_name in patterns.items():
            if re.search(pattern, col_lower) or re.search(pattern, col):
                mapping[col] = standard_name
                mapped = True
                break
        
        if not mapped:
            unmapped.append(col)
            mapping[col] = col
    
    return mapping, unmapped

def extract_images_from_excel(content: bytes) -> List[Dict]:
    """
    Extract images from Excel file and return as base64 encoded strings
    """
    try:
        from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
        wb = load_workbook(io.BytesIO(content), data_only=True)
        ws = wb.active
        images = []
        
        if hasattr(ws, '_images'):
            for img in ws._images:
                try:
                    if isinstance(img.anchor, OneCellAnchor):
                        col = img.anchor._from.col
                        row = img.anchor._from.row
                    elif isinstance(img.anchor, TwoCellAnchor):
                        col = img.anchor._from.col
                        row = img.anchor._from.row
                    else:
                        continue
                        
                    image_data = img._data()
                    base64_data = base64.b64encode(image_data).decode('utf-8')
                    
                    img_format = 'png'
                    if image_data.startswith(b'\xff\xd8'):
                        img_format = 'jpeg'
                    elif image_data.startswith(b'GIF8'):
                        img_format = 'gif'
                        
                    images.append({
                        "row": row + 1,
                        "column": get_column_letter(col + 1),
                        "base64_data": base64_data,
                        "format": img_format
                    })
                except Exception:
                    continue
        return images
    except Exception:
        return []

def detect_file_type_from_content(content: bytes, filename: str) -> str:
    """
    Best-effort detection of file type
    """
    name = filename.lower()
    if name.endswith(('.xlsx', '.xls')):
        return 'excel'
    if name.endswith('.csv'):
        return 'csv'
    if name.endswith('.pdf'):
        return 'pdf'

    head = content[:4096]
    try:
        if head.startswith(b'%PDF'):
            return 'pdf'
        if head.startswith(b'PK'):
            if b'xl/' in head or b'[Content_Types].xml' in head:
                return 'excel'
        text_sample = head.decode('utf-8', errors='ignore')
        if ('\n' in text_sample or '\r' in text_sample) and (',' in text_sample or ';' in text_sample or '\t' in text_sample):
            return 'csv'
    except Exception:
        pass
    return 'unknown'

def standardize_record_format(record: dict) -> dict:
    """
    Standardize the record format to include only allowed fields
    """
    allowed_fields = ["floor", "zone", "description", "specification", "brand", "unit", "quantity", "rate", "total", "images"]
    standardized = {field: None for field in allowed_fields}
    
    numeric_fields = ["quantity", "rate", "total"]
    for field in numeric_fields:
        standardized[field] = 0
    
    standardized["images"] = record.get("images", [])
        
    def clean_description(desc):
        if not desc:
            return desc
        cleaned = re.sub(r'\s*-\s*Sheet\d+(?:\s*-\s*Sheet\d+)*\s*$', '', str(desc))
        return cleaned.strip()
    
    field_mappings = {
        'rate': ['rate', 'price', 'unit_price', 'amount', 'unit price', 'unit_rate', 'cost', 'rate_inr', 'selling_price', 'selling_rate'],
        'quantity': ['qty', 'area', 'quantity', 'count', 'number', 'estimated_quantity', 'actual_quantity'],
        'description': ['name', 'item', 'product', 'description', 'title', 'item_description'],
        'specification': ['spec', 'specification', 'details', 'technical_details'],
        'brand': ['brand', 'make', 'manufacturer', 'company'],
        'unit': ['unit', 'uom', 'measurement', 'units'],
        'floor': ['floor', 'level', 'storey'],
        'zone': ['zone', 'area', 'section'],
        'images': ['image', 'images', 'photo', 'img']
    }
    
    for key, value in record.items():
        key_lower = key.lower().replace('_', '').replace(' ', '')
        assigned = False
        
        if key_lower in [f.lower() for f in allowed_fields]:
            field_name = next(f for f in allowed_fields if f.lower() == key_lower)
            if field_name in ["quantity", "rate", "total"]:
                try:
                    standardized[field_name] = float(value) if value is not None and value != "" else 0
                except (ValueError, TypeError):
                    standardized[field_name] = 0
            elif field_name == "description":
                standardized[field_name] = clean_description(value) if value is not None else ""
            elif field_name == "images":
                if isinstance(value, list):
                    standardized[field_name] = [str(item) for item in value if item]
                else:
                    standardized[field_name] = []
            else:
                standardized[field_name] = value or ""
            continue
            
        for std_field, variations in field_mappings.items():
            if any(var.lower().replace('_', '').replace(' ', '') == key_lower for var in variations):
                if std_field in ["quantity", "rate", "total"]:
                    try:
                        standardized[std_field] = float(value) if value is not None and value != "" else 0
                    except (ValueError, TypeError):
                        standardized[std_field] = 0
                elif std_field == "images":
                    if isinstance(value, list):
                        standardized[std_field] = [str(item) for item in value if item]
                    else:
                        standardized[std_field] = []
                else:
                    standardized[std_field] = value or ""
                assigned = True
                break
                
        if not assigned and isinstance(value, str) and len(str(value).strip()) > 0:
            if any(word in key_lower for word in ['name', 'item', 'product', 'description', 'detail']):
                current_desc = standardized['description'] or ""
                cleaned_value = clean_description(value)
                if not current_desc:
                    standardized['description'] = cleaned_value
                else:
                    standardized['description'] = f"{current_desc} - {cleaned_value}"
    
    return standardized
