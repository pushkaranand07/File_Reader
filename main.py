from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
import io
import traceback
import os
from typing import Dict, List, Optional
from openpyxl import load_workbook
import re
import base64
import warnings
import json
import requests
from urllib.parse import urlparse
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from datetime import datetime, date

# Import clean processing classes without UI/DB dependencies
from pdf_processor import PDFProcessor as CleanPDFProcessor
from excel_processor import ExcelProcessor

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Ignore openpyxl warnings about workbook protection
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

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
            print(f"Analyzing headers in sheet: {sheet_name}")
        else:
            ws = wb.active
            print(f"Analyzing headers in active sheet: {ws.title}")
        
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
            r'^#', r'^no\.?', r'^floor', r'^zone', r'^brand', r'^unit', r'^colour', r'^dimension',  # ADDED MORE PATTERNS
            r'^image', r'^color', r'^specification', r'^spec'  # ADDED MORE PATTERNS
        ]
        
        best_header_row = 0
        best_score = 0
        
        # First check: Look for header patterns in first 10 rows
        for row_idx, row in enumerate(data_rows):
            score = 0
            non_empty_cells = 0
            header_matches = 0
            
            for cell in row:
                if cell and len(cell) > 0:
                    non_empty_cells += 1
                    cell_lower = cell.lower().strip()
                    
                    # Check if cell matches header patterns
                    for pattern in header_patterns:
                        if re.match(pattern, cell_lower):
                            score += 3  # Increased weight for pattern matches
                            header_matches += 1
                            break
                    
                    # Additional scoring for common header characteristics
                    if len(cell) < 50 and not cell.isdigit():  # Headers are usually short and not numbers
                        score += 1
                    
                    # Penalty for "Unnamed" columns (indicates generic headers)
                    if 'unnamed' in cell_lower:
                        score -= 2
            
            # Bonus for having multiple header pattern matches
            if header_matches >= 3:
                score += header_matches * 2
            
            # Bonus for having multiple non-empty cells
            if non_empty_cells >= 3:
                score += non_empty_cells
            
            # Extra bonus for rows with many meaningful headers
            if header_matches >= 4:
                score += 10
            
            print(f"Row {row_idx}: score={score}, header_matches={header_matches}, non_empty_cells={non_empty_cells}, cells={row[:5]}...")
            if header_matches > 0:
                print(f"  -> Header matches found: {[cell for cell in row if any(re.match(pattern, cell.lower().strip()) for pattern in header_patterns)]}")
            
            if score > best_score and non_empty_cells >= 2:
                best_score = score
                best_header_row = row_idx
        
        return data_rows[best_header_row] if best_score > 0 else None, best_header_row
        
    except Exception as e:
        error_msg = f"Error detecting headers: {e}"
        print(error_msg)
        import traceback
        print(f"Full traceback: {traceback.format_exc()}")
        return None, 0, error_msg

def clean_column_names(headers):
    """
    Clean and standardize column names
    """
    cleaned_headers = []
    seen_names = set()
    
    for i, header in enumerate(headers):
        if header is None or str(header).strip() == "":
            if i == 0:  # First column is typically serial number
                clean_name = "serial number"
            else:
                clean_name = f"Column_{i+1}"
        else:
            # Clean the header name
            clean_name = str(header).strip()
            clean_name = re.sub(r'[\[\]{}()<>?\/\\|~`]', '', clean_name)  
            clean_name = re.sub(r'\s+', '_', clean_name)  # Replace spaces with underscores
            clean_name = clean_name.title()  # Capitalize
            
            # Handle duplicates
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
    Returns: (mapping_dict, unmapped_columns)
    """
    # Define common patterns for standard column names
    patterns = {
        r's\.?no\.?|sr\.?no\.?|sr|serial|id|#|no\.?': 'serial_number',
        r'name|item|product|description|description_&_specification|title': 'name',
        r'qty|quantity|amount|count|area|Area|number|estimated_total': 'quantity',
        r'price|rate|cost|unit\s*price|unit[_\s]?rate': 'rate',
        r'total|amount|sum|value': 'total',
        r'date|time|created|updated': 'date',
        
        # Contact columns
        r'email|phone|mobile|contact|address': 'contact',
        
        # Category/Type columns
        r'category|type|group|class|division|Sub_-_Trade': 'category',
        
        # Status columns
        r'status|state|condition|stage': 'status',
        
        # Notes/Remarks columns
        r'notes|remarks|comments|description|details': 'notes',
        
        # Location columns
        r'location|place|room': 'location',
        
        # Floor columns
        r'floor|Floor|level|Level|storey|Storey': 'floor',
        
        # Zone columns  
        r'zone|Zone|area|Area|section|Section': 'zone',
        
        # Unit columns
        r'unit|uom|measurement|size|dimension|Unit': 'unit',
        
        # Area/Measurement columns
        r'area|Area|Estimated_Area|Estimated Area': 'area'
    }
    
    mapping = {}
    unmapped = []
    
    for col in columns:
        col_lower = col.lower().strip()
        mapped = False
        
        print(f"Processing column: '{col}' (lowercase: '{col_lower}')")
        
        # Try to match against patterns
        for pattern, standard_name in patterns.items():
            # Check both lowercase and original case
            lower_match = re.search(pattern, col_lower)
            original_match = re.search(pattern, col)
            
            print(f"  Pattern '{pattern}' -> '{standard_name}': lower_match={lower_match}, original_match={original_match}")
            
            if lower_match or original_match:
                mapping[col] = standard_name
                mapped = True
                print(f"  Mapped '{col}' -> '{standard_name}'")
                break
        
        # If no pattern match, keep original name
        if not mapped:
            unmapped.append(col)
            mapping[col] = col  # Keep original name as standard name
            print(f"  No mapping found for '{col}', keeping original name")
    
    return mapping, unmapped

def extract_images_from_excel(content: bytes) -> List[Dict]:
    """
    Extract images from Excel file and return as base64 encoded strings
    """
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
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
                image_data = img._data()
                base64_data = base64.b64encode(image_data).decode('utf-8')
                
                # Determine image format
                img_format = 'png'  # Default to PNG
                if image_data.startswith(b'\xff\xd8'):
                    img_format = 'jpeg'
                elif image_data.startswith(b'GIF8'):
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

def read_csv_with_clean_headers(content: bytes) -> pd.DataFrame:
    """
    Read CSV content into a DataFrame, clean headers, drop empty rows, and reset index.
    """
    try:
        # Preview without headers to detect the true header row
        preview = pd.read_csv(io.BytesIO(content), header=None, nrows=20)
        if preview.empty:
            return preview

        # Normalize preview rows to strings
        data_rows = preview.fillna("").astype(str).applymap(lambda x: x.strip()).values.tolist()

        # Patterns similar to Excel header detection
        header_patterns = [
            r'^s\.?no\.?', r'^sr\.?no\.?', r'^sr$', r'^serial', r'^name', r'^item',
            r'^product', r'^description', r'^description\s*/\s*specification', r'^specification', r'^spec',
            r'^qty$', r'^qty', r'^quantity', r'^price', r'^rate', r'^unit\s*price', r'^unit[_\s]?rate',
            r'^total', r'^image', r'^photo', r'^picture', r'^floor', r'^zone', r'^brand', r'^unit$', r'^uom', r'^dimension', r'^colour', r'^color'
        ]

        def score_row(row: list[str]) -> tuple[int, int, int]:
            score = 0
            non_empty = 0
            matches = 0
            for cell in row:
                if cell:
                    non_empty += 1
                    lower = cell.lower().strip()
                    for pat in header_patterns:
                        if re.match(pat, lower):
                            score += 3
                            matches += 1
                            break
                    if len(cell) < 50 and not lower.isdigit():
                        score += 1
            if matches >= 3:
                score += matches * 2
            if non_empty >= 3:
                score += non_empty
            if matches >= 4:
                score += 10
            return score, non_empty, matches

        # Skip banner rows (<=2 non-empty cells) if next row looks like headers
        chosen_headers = None
        chosen_idx = 0
        for i in range(min(len(data_rows) - 1, 10)):
            row = data_rows[i]
            next_row = data_rows[i + 1]
            non_empty_in_row = sum(1 for c in row if isinstance(c, str) and c.strip())
            _, _, next_matches = score_row(next_row)
            if non_empty_in_row <= 2 and next_matches >= 3:
                chosen_headers = next_row
                chosen_idx = i + 1
                break

        if chosen_headers is None:
            best_score = 0
            best_idx = 0
            for idx, row in enumerate(data_rows[:10]):
                score, non_empty, _ = score_row(row)
                if score > best_score and non_empty >= 2:
                    best_score = score
                    best_idx = idx
            chosen_headers = data_rows[best_idx] if best_score > 0 else None
            chosen_idx = best_idx

        if chosen_headers:
            # Read full CSV without header and build DataFrame from detected header row
            df_raw = pd.read_csv(io.BytesIO(content), header=None)
            start = chosen_idx + 1
            if start < len(df_raw):
                df = df_raw.iloc[start:].reset_index(drop=True)
            else:
                df = pd.DataFrame()

            headers = [str(h).strip() for h in chosen_headers]
            if len(headers) >= len(df.columns):
                df.columns = headers[:len(df.columns)]
            else:
                extended = headers + [f"Column_{i+1}" for i in range(len(headers), len(df.columns))]
                df.columns = extended[:len(df.columns)]
        else:
            # Fallback to pandas default header
            df = pd.read_csv(io.BytesIO(content))

        if df.empty:
            return df

        df.columns = clean_column_names(df.columns)
        df = df.dropna(how='all').reset_index(drop=True)
        return df
    except Exception as e:
        print(f"Error reading CSV: {e}")
        return pd.DataFrame()

def process_csv_content(content: bytes, filename: str, columns_to_include: Optional[List[str]] = None) -> Dict:
    """
    Process CSV content and return a response structure consistent with all-sheets Excel processing.
    Treats the CSV as a single sheet.
    """
    try:
        if not filename.lower().endswith('.csv'):
            raise HTTPException(
                status_code=400,
                detail="Only CSV files (.csv) are allowed for this processor"
            )

        if not content:
            raise HTTPException(
                status_code=400,
                detail="File is empty"
            )

        df = read_csv_with_clean_headers(content)
        if df.empty:
            raise HTTPException(
                status_code=400,
                detail="No data found in CSV file"
            )

        # Optional column filtering using the same mapping strategy
        requested_columns = None
        if columns_to_include:
            available_columns = df.columns.tolist()
            column_mapping, _ = map_columns_to_standard(available_columns)
            matched_columns = []
            column_rename_mapping: Dict[str, str] = {}
            missing_columns = []
            for requested in columns_to_include:
                if requested in available_columns:
                    matched_columns.append(requested)
                    column_rename_mapping[requested] = requested
                else:
                    found = False
                    for actual_col, standard_col in column_mapping.items():
                        if standard_col == requested:
                            matched_columns.append(actual_col)
                            column_rename_mapping[actual_col] = requested
                            found = True
                            break
                    if not found:
                        missing_columns.append(requested)
            if matched_columns:
                df = df[matched_columns]
                if column_rename_mapping:
                    df = df.rename(columns=column_rename_mapping)
                requested_columns = [column_rename_mapping.get(c, c) for c in matched_columns]
                if missing_columns:
                    print(f"CSV missing requested columns: {missing_columns}")

        # Convert to JSON-serializable records
        all_df = df.replace({pd.NaT: None})
        try:
            records = json.loads(all_df.to_json(orient='records', date_format='iso'))
        except Exception:
            records = []
            for _, row in df.iterrows():
                record = {}
                for col, value in row.items():
                    if pd.isna(value):
                        record[col] = None
                    elif isinstance(value, (datetime, date)):
                        record[col] = value.isoformat()
                    else:
                        record[col] = value
                records.append(record)

        # Standardize records to include images field
        standardized_records = [standardize_record_format(record) for record in records]
        
        response: Dict[str, object] = {
            "status": "success",
            "filename": filename,
            "total_sheets": 1,
            "total_records": len(df),
            "all_trade_names": [],
            "data": standardized_records,  # Use standardized records with images field
            "images": []  # CSV files don't have images, but keep for consistency
        }
        if requested_columns is not None:
            response["requested_columns"] = requested_columns
            response["column_mapping_applied"] = True
        return response
    except HTTPException as he:
        raise he
    except Exception as e:
        print(f"Error processing CSV: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

def extract_trade_names_from_excel(content: bytes) -> List[Dict]:
    """
    Extract trade names from merged cells and description text in all sheets/tabs of Excel file
    """
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        trade_names = []
        
        # First, get the actual column headers from the file to avoid excluding valid trade names
        result = detect_excel_headers(content)
        if len(result) == 3:
            detected_headers, _, error_msg = result
            if error_msg:
                print(f"Warning: {error_msg}")
        else:
            detected_headers, _ = result
        column_headers = set()
        if detected_headers:
            column_headers = {str(header).lower().strip() for header in detected_headers if header}
        
        # Define patterns for trade names that might appear in descriptions
        trade_name_patterns = [
            r'\b[A-Z][a-zA-Z\s&]+(?:Systems?|Works?|Services?|Solutions?|Products?|Materials?)\b',
            r'\b[A-Z][a-zA-Z\s]+(?:Coving|Waterproofing|Plumbing|Electrical|HVAC|Painting|Flooring)\b',
            r'\b[A-Z][a-zA-Z0-9\s]+(?:MasterEmaco|MasterSeal|MBCC|BASF|Sika|Mapei|Fosroc)\b',
            r'\b[A-Z][a-zA-Z\s]+(?:Repair|Mortar|Membrane|Coating|Adhesive|Sealant)\b',
            r'\b[A-Z][a-zA-Z\s]+(?:of\s+[a-zA-Z\s]+)\b'  # Patterns like "Waterproofing of open balcony"
        ]
        
        # Scan through all sheets/tabs
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            print(f"Scanning sheet: {sheet_name}")
            
            # Method 1: Scan through all merged cells to find trade names
            for merged_range in ws.merged_cells.ranges:
                # Get the merged cell value
                cell_value = ws.cell(merged_range.min_row, merged_range.min_col).value
                
                if cell_value and isinstance(cell_value, str):
                    # Clean and validate the trade name
                    trade_name = str(cell_value).strip()
                    
                    # Check if it looks like a trade name (not empty, not too short, not too long)
                    if (len(trade_name) > 3 and 
                        len(trade_name) < 100 and 
                        not trade_name.isdigit() and
                        # Only exclude if it's actually a column header in this file
                        trade_name.lower() not in column_headers):
                        
                        trade_names.append({
                            "trade_name": trade_name,
                            "sheet_name": sheet_name,
                            "start_row": merged_range.min_row,
                            "end_row": merged_range.max_row,
                            "start_col": merged_range.min_col,
                            "end_col": merged_range.max_col,
                            "source": "merged_cell"
                        })
                        print(f"Found trade name '{trade_name}' in merged cell in sheet '{sheet_name}' at rows {merged_range.min_row}-{merged_range.max_row}")
            
            # Method 2: Scan description columns for embedded trade names
            # Look for columns that might contain descriptions (usually 4th column or columns with "description" in header)
            description_columns = []
            
            # Check first few rows to identify description columns
            for col in range(1, min(10, ws.max_col + 1)):
                # Check if this column contains long text (descriptions)
                long_text_count = 0
                for row in range(1, min(21, ws.max_row + 1)):
                    cell_value = ws.cell(row, col).value
                    if cell_value and isinstance(cell_value, str) and len(str(cell_value)) > 50:
                        long_text_count += 1
                
                # If more than 50% of cells in this column have long text, it's likely a description column
                if long_text_count > 10:
                    description_columns.append(col)
                    print(f"Identified column {col} as description column in sheet '{sheet_name}'")
            
            # Scan description columns for trade names
            for col in description_columns:
                for row in range(1, min(101, ws.max_row + 1)):  # Scan first 100 rows
                    cell_value = ws.cell(row, col).value
                    
                    if cell_value and isinstance(cell_value, str):
                        description_text = str(cell_value)
                        
                        # Look for trade name patterns in the description
                        for pattern in trade_name_patterns:
                            matches = re.finditer(pattern, description_text)
                            for match in matches:
                                trade_name = match.group().strip()
                                
                                # Validate the trade name
                                if (len(trade_name) > 5 and 
                                    len(trade_name) < 100 and 
                                    not trade_name.isdigit() and
                                    trade_name.lower() not in column_headers and
                                    # Check if it's not already found
                                    not any(t['trade_name'] == trade_name for t in trade_names)):
                                    
                                    trade_names.append({
                                        "trade_name": trade_name,
                                        "sheet_name": sheet_name,
                                        "start_row": row,
                                        "end_row": row,
                                        "start_col": col,
                                        "end_col": col,
                                        "source": "description_text",
                                        "context": description_text[:100] + "..." if len(description_text) > 100 else description_text
                                    })
                                    print(f"Found trade name '{trade_name}' in description text in sheet '{sheet_name}' at row {row}, col {col}")
        
        print(f"Total trade names found across all sheets: {len(trade_names)}")
        return trade_names
    except Exception as e:
        print(f"Error extracting trade names: {e}")
        return []

def extract_trade_names_from_name_column(df, trade_names):
    """
    Extract trade names from the 'name' column and add them to the existing trade names list
    """
    try:
        # Check if 'name' column exists
        name_columns = [col for col in df.columns if 'name' in col.lower()]
        
        if not name_columns:
            print("No 'name' column found in DataFrame")
            return trade_names
        
        print(f"Found name columns: {name_columns}")
        
        for name_col in name_columns:
            # Get unique values from the name column
            unique_names = df[name_col].dropna().unique()
            
            for name_value in unique_names:
                if name_value and isinstance(name_value, str):
                    name_str = str(name_value).strip()
                    
                    # Check if it looks like a trade name
                    if (len(name_str) > 3 and 
                        len(name_str) < 100 and 
                        not name_str.isdigit() and
                        # Check if it's not already in trade names
                        not any(t['trade_name'] == name_str for t in trade_names)):
                        
                        trade_names.append({
                            "trade_name": name_str,
                            "sheet_name": "current_sheet",
                            "start_row": 0,
                            "end_row": 0,
                            "start_col": 0,
                            "end_col": 0,
                            "source": "name_column",
                            "column_name": name_col
                        })
                        print(f"Found trade name '{name_str}' in name column '{name_col}'")
        
        return trade_names
    except Exception as e:
        print(f"Error extracting trade names from name column: {e}")
        return trade_names

def read_excel_with_trade_names(content, sheet_name: Optional[str] = None):
    """
    Read Excel file with trade names and data
    """
    try:
        # Extract trade names from all sheets first
        trade_names = extract_trade_names_from_excel(content)
        print(f"Found trade names from merged cells and descriptions: {[t['trade_name'] for t in trade_names]}")
        
        # Read the Excel file from the specified sheet
        df = read_excel_with_proper_headers(content, sheet_name)
        
        if df.empty:
            return df, trade_names
        
        # Extract additional trade names from name columns
        trade_names = extract_trade_names_from_name_column(df, trade_names)
        print(f"Total trade names after name column extraction: {[t['trade_name'] for t in trade_names]}")
        
        # Add trade name column to DataFrame
        df['trade_name'] = None
        
        # Get the detected header row index for proper offset calculation
        result = detect_excel_headers(content, sheet_name)
        if len(result) == 3:
            detected_headers, header_row_idx, error_msg = result
            if error_msg:
                print(f"Warning: {error_msg}")
        else:
            detected_headers, header_row_idx = result
        
        # Assign trade names to rows based on their position
        for trade in trade_names:
            # Calculate the correct row indices for DataFrame
            # Excel rows are 1-indexed, DataFrame is 0-indexed
            # We need to account for the header row offset
            start_idx = max(0, trade['start_row'] - header_row_idx - 1)
            end_idx = trade['end_row'] - header_row_idx - 1
            
            print(f"Trade '{trade['trade_name']}' at Excel rows {trade['start_row']}-{trade['end_row']}, header_row_idx={header_row_idx}, DataFrame rows would be {start_idx}-{end_idx}")
            
            # Handle different scenarios:
            # 1. If trade name is in header row (start_row <= header_row_idx), assign to all data rows
            if trade['start_row'] <= header_row_idx + 1:
                # Trade name is in or before header row, assign to all data rows
                df['trade_name'] = trade['trade_name']
                print(f"Trade name '{trade['trade_name']}' is in header area, assigned to ALL rows (0-{len(df)-1})")
            # 2. If trade name is in data rows, assign to specific range
            elif start_idx < len(df) and end_idx < len(df) and start_idx <= end_idx:
                # Use loc to assign trade name to the range of rows
                df.loc[start_idx:end_idx, 'trade_name'] = trade['trade_name']
                print(f"Assigned trade name '{trade['trade_name']}' to rows {start_idx}-{end_idx}")
            else:
                print(f"Warning: Trade name '{trade['trade_name']}' at Excel rows {trade['start_row']}-{trade['end_row']} could not be assigned to DataFrame rows {start_idx}-{end_idx} (DataFrame has {len(df)} rows)")
        
        # Verify trade names were assigned
        trade_name_counts = df['trade_name'].value_counts()
        print(f"Trade name distribution in DataFrame: {trade_name_counts.to_dict()}")
        
        # Fallback: If no trade names were assigned to any rows, assign the first trade name to all rows
        if trade_names and df['trade_name'].isna().all():
            print(f"No trade names were assigned to any rows. Assigning first trade name '{trade_names[0]['trade_name']}' to all rows as fallback.")
            df['trade_name'] = trade_names[0]['trade_name']
        
        return df, trade_names
        
    except Exception as e:
        print(f"Error reading Excel with trade names: {e}")
        # Fallback to normal reading
        df = read_excel_with_proper_headers(content, sheet_name)
        return df, []

def read_excel_with_proper_headers(content, sheet_name: Optional[str] = None):
    """
    Read Excel file with enhanced header detection
    """
    try:
        # Step 1: Detect header row
        result = detect_excel_headers(content, sheet_name)
        print(f"ResultHeaderrrrr: {result}")
        if len(result) == 3:
            detected_headers, header_row_idx, error_msg = result
            if error_msg:
                print(f"Warning: {error_msg}")
        else:
            detected_headers, header_row_idx = result
        
        if detected_headers:
            print(f"Detected headers at row {header_row_idx}: {detected_headers}")
            
            # Step 2: Read Excel starting from the detected header row
            df = pd.read_excel(
                io.BytesIO(content), 
                engine='openpyxl',
                header=header_row_idx,  # Use detected header row
                skiprows=None,
                sheet_name=sheet_name
            )
            
            # Handle case where sheet_name doesn't exist (returns dict)
            if isinstance(df, dict):
                print(f"Sheet '{sheet_name}' not found. Available sheets: {list(df.keys())}")
                # Use the first available sheet
                first_sheet = list(df.keys())[0]
                df = df[first_sheet]
                print(f"Using sheet: {first_sheet}")
            
            # Step 3: Clean column names
            if not df.empty:
                # If we still have unnamed columns, use our detected headers
                if any('Unnamed' in str(col) for col in df.columns):
                    # Ensure we have the right number of columns
                    if len(detected_headers) >= len(df.columns):
                        df.columns = detected_headers[:len(df.columns)]
                    else:
                        # Extend detected headers if needed
                        extended_headers = detected_headers + [f"Column_{i}" for i in range(len(detected_headers) + 1, len(df.columns) + 1)]
                        df.columns = extended_headers[:len(df.columns)]
                
                # Clean the column names
                df.columns = clean_column_names(df.columns)
                
                # Remove completely empty rows
                df = df.dropna(how='all')
                
                # Reset index
                df = df.reset_index(drop=True)
                
                print(f"Final columns: {list(df.columns)}")
                return df
        
        # Fallback: Try different header strategies
        print("Using fallback header detection...")
        
        # Try reading without header first to analyze data
        df_no_header = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=None, sheet_name=sheet_name)
        
        # Handle case where sheet_name doesn't exist (returns dict)
        if isinstance(df_no_header, dict):
            print(f"Sheet '{sheet_name}' not found in fallback. Available sheets: {list(df_no_header.keys())}")
            # Use the first available sheet
            first_sheet = list(df_no_header.keys())[0]
            df_no_header = df_no_header[first_sheet]
            print(f"Using sheet: {first_sheet}")
        
        if df_no_header.empty:
            return df_no_header
        
        # Look for the best row to use as headers
        best_header_row = 0
        best_score = 0
        
        for row_idx in range(min(5, len(df_no_header))):
            potential_headers = df_no_header.iloc[row_idx].tolist()
            
            # Check if this row looks like headers
            text_count = sum(1 for cell in potential_headers 
                           if cell is not None and isinstance(cell, str) and len(str(cell).strip()) > 0 and not str(cell).isdigit())
            
            # Count meaningful header patterns
            header_patterns = ['floor', 'zone', 'brand', 'description', 'qty', 'quantity', 'rate', 'total', 'unit', 'colour', 'dimension', 'image', 'color', 'specification', 'spec']
            pattern_matches = 0
            unnamed_count = 0
            
            for cell in potential_headers:
                if cell is not None and isinstance(cell, str):
                    cell_lower = str(cell).lower().strip()
                    if any(pattern in cell_lower for pattern in header_patterns):
                        pattern_matches += 1
                    if 'unnamed' in cell_lower:
                        unnamed_count += 1
            
            # Calculate score
            score = text_count + (pattern_matches * 3) - (unnamed_count * 2)
            
            print(f"Fallback row {row_idx}: text_count={text_count}, pattern_matches={pattern_matches}, unnamed_count={unnamed_count}, score={score}")
            
            if score > best_score and text_count >= len(potential_headers) * 0.4:  # At least 40% text cells
                best_score = score
                best_header_row = row_idx
        
        if best_score > 0:
            # Use the best row as headers
            df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=best_header_row, sheet_name=sheet_name)
            
            # Handle case where sheet_name doesn't exist (returns dict)
            if isinstance(df, dict):
                first_sheet = list(df.keys())[0]
                df = df[first_sheet]
            
            df.columns = clean_column_names(df.columns)
            df = df.dropna(how='all').reset_index(drop=True)
            print(f"Used row {best_header_row} as headers: {list(df.columns)}")
            return df
        
        # Final fallback: create default column names
        df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=0, sheet_name=sheet_name)
        
        # Handle case where sheet_name doesn't exist (returns dict)
        if isinstance(df, dict):
            first_sheet = list(df.keys())[0]
            df = df[first_sheet]
        
        df.columns = [f"Column_{i+1}" for i in range(len(df.columns))]
        df = df.dropna(how='all').reset_index(drop=True)
        print(f"Used default column names: {list(df.columns)}")
        return df
        
    except Exception as e:
        print(f"Error in enhanced Excel reading: {e}")
        # Ultimate fallback
        try:
            df = pd.read_excel(io.BytesIO(content), engine='openpyxl', sheet_name=sheet_name)
            
            # Handle case where sheet_name doesn't exist (returns dict)
            if isinstance(df, dict):
                print(f"Sheet '{sheet_name}' not found in ultimate fallback. Available sheets: {list(df.keys())}")
                first_sheet = list(df.keys())[0]
                df = df[first_sheet]
                print(f"Using sheet: {first_sheet}")
            
            return df
        except Exception as fallback_error:
            print(f"Ultimate fallback also failed: {fallback_error}")
            # Return empty DataFrame
            return pd.DataFrame()

def download_file_from_url(url: str) -> tuple[bytes, str]:
    """
    Download file from URL and return content and filename
    """
    try:
        # Validate URL
        parsed_url = urlparse(url)
        if not parsed_url.scheme or not parsed_url.netloc:
            raise ValueError("Invalid URL format")
        
        # Download file
        response = requests.get(url, timeout=30, stream=True)
        response.raise_for_status()
        
        # Get filename from URL or Content-Disposition header
        filename = None
        if 'content-disposition' in response.headers:
            content_disposition = response.headers['content-disposition']
            if 'filename=' in content_disposition:
                filename = content_disposition.split('filename=')[1].strip('"')
        
        if not filename:
            # Extract filename from URL
            filename = parsed_url.path.split('/')[-1]
            if not filename or '.' not in filename:
                # Infer extension from content-type if available
                content_type = response.headers.get('content-type', '').lower()
                if 'csv' in content_type:
                    filename = "downloaded_file.csv"
                elif 'pdf' in content_type:
                    filename = "downloaded_file.pdf"
                else:
                    filename = "downloaded_file.xlsx"
        
        # Read content
        content = response.content
        
        if not content:
            raise ValueError("Downloaded file is empty")
        
        return content, filename
        
    except requests.exceptions.RequestException as e:
        raise HTTPException(
            status_code=400,
            detail=f"Failed to download file from URL: {str(e)}"
        )

def detect_file_type_from_content(content: bytes, filename: str) -> str:
    """
    Best-effort detection of file type using filename and content signature.
    Returns one of: 'excel', 'csv', 'pdf', 'unknown'.
    """
    name = filename.lower()
    if name.endswith(('.xlsx', '.xls')):
        return 'excel'
    if name.endswith('.csv'):
        return 'csv'
    if name.endswith('.pdf'):
        return 'pdf'

    # Content-based detection
    head = content[:4096]
    try:
        if head.startswith(b'%PDF'):
            return 'pdf'
        # XLSX is a zip; often starts with PK and contains 'xl/' entries
        if head.startswith(b'PK'):
            # Quick heuristic: presence of typical XLSX parts
            if b'xl/' in head or b'[Content_Types].xml' in head:
                return 'excel'
        # Try CSV: decodable text with delimiters and newlines
        text_sample = head.decode('utf-8', errors='ignore')
        if ('\n' in text_sample or '\r' in text_sample) and (',' in text_sample or ';' in text_sample or '\t' in text_sample):
            return 'csv'
    except Exception:
        pass
    return 'unknown'

def process_excel_content(content: bytes, filename: str, vendor_name: str, columns_to_include: Optional[List[str]] = None, sheet_name: Optional[str] = None):
    """
    Process Excel content and return structured data
    """
    try:
        # Validate file extension
        if not filename.lower().endswith(('.xlsx', '.xls','.csv')):
            raise HTTPException(
                status_code=400,
                detail="Only Excel files (.xlsx, .xls,.csv') are allowed"
            )

        # Validate file content
        if not content:
            raise HTTPException(
                status_code=400,
                detail="File is empty"
            )

        # Enhanced Excel reading with proper header detection
        try:
            print(f"Processing Excel file: {filename}")
            df, trade_names = read_excel_with_trade_names(content, sheet_name)
            
            if df.empty:
                raise HTTPException(
                    status_code=400,
                    detail="No data found in Excel file"
                )
                
        except Exception as e:
            error_msg = f"Enhanced reading failed: {str(e)}"
            print(error_msg)
            import traceback
            print(f"Full traceback: {traceback.format_exc()}")
            
            # Fallback to original method
            try:
                df = pd.read_excel(io.BytesIO(content), engine='openpyxl', sheet_name=sheet_name)
                
                # Handle case where sheet_name doesn't exist (returns dict)
                if isinstance(df, dict):
                    print(f"Sheet '{sheet_name}' not found in fallback. Available sheets: {list(df.keys())}")
                    first_sheet = list(df.keys())[0]
                    df = df[first_sheet]
                    print(f"Using sheet: {first_sheet}")
                
                trade_names = []
            except Exception as fallback_error:
                fallback_error_msg = f"Fallback reading also failed: {str(fallback_error)}"
                print(fallback_error_msg)
                try:
                    df = pd.read_excel(io.BytesIO(content), engine='xlrd', sheet_name=sheet_name)
                    
                    # Handle case where sheet_name doesn't exist (returns dict)
                    if isinstance(df, dict):
                        print(f"Sheet '{sheet_name}' not found in xlrd fallback. Available sheets: {list(df.keys())}")
                        first_sheet = list(df.keys())[0]
                        df = df[first_sheet]
                        print(f"Using sheet: {first_sheet}")
                    
                    trade_names = []
                except Exception as final_error:
                    final_error_msg = f"All reading methods failed. Original error: {error_msg}, Fallback error: {fallback_error_msg}, Final error: {str(final_error)}"
                    print(final_error_msg)
                    raise HTTPException(
                        status_code=400,
                        detail=f"Failed to read Excel file: {final_error_msg}"
                    )

        # Always extract images from .xlsx files
        images = []
        if filename.lower().endswith('.xlsx'):
            try:
                images = extract_images_from_excel(content)
                print(f"Extracted {len(images)} images from Excel file")
            except Exception as e:
                print(f"Image extraction failed: {e}")

        # Filter DataFrame to only include specified columns if provided
        if columns_to_include:
            # Check which columns exist in the DataFrame
            available_columns = df.columns.tolist()
            
            # Map available columns to standard names
            column_mapping, unmapped_columns = map_columns_to_standard(available_columns)
            print(f"Column mapping: {column_mapping}")
            print(f"Unmapped columns: {unmapped_columns}")
            
            # Find matching columns using the mapping system
            matched_columns = []
            missing_columns = []
            
            for requested_col in columns_to_include:
                # First, try exact match
                if requested_col in available_columns:
                    matched_columns.append(requested_col)
                else:
                    # Try to find a match using the mapping system
                    found_match = False
                    for actual_col, standard_col in column_mapping.items():
                        if standard_col == requested_col:
                            matched_columns.append(actual_col)
                            found_match = True
                            break
                    
                    if not found_match:
                        missing_columns.append(requested_col)
            
            if missing_columns:
                print(f"Warning: The following requested columns were not found in the file: {missing_columns}")
                print(f"Available columns: {available_columns}")
                print(f"Available standard mappings: {list(column_mapping.values())}")
            
            if matched_columns:
                # Always include trade_name if it exists and wasn't explicitly requested
                if 'trade_name' in df.columns and 'trade_name' not in matched_columns:
                    matched_columns.append('trade_name')
                    print(f"Added trade_name column to matched columns: {matched_columns}")
                
                df = df[matched_columns]
                print(f"Filtered to include only columns: {matched_columns}")
                
                # Rename columns to standard names if possible
                rename_mapping = {}
                for col in matched_columns:
                    standard_name = column_mapping.get(col)
                    if standard_name:
                        rename_mapping[col] = standard_name
                
                if rename_mapping:
                    df = df.rename(columns=rename_mapping)
                    print(f"Renamed columns: {rename_mapping}")
            else:
                raise HTTPException(
                    status_code=400,
                    detail=f"None of the requested columns {columns_to_include} were found in the file. Available columns: {available_columns}. Available standard mappings: {list(column_mapping.values())}"
                )
        else:
            # If no specific columns requested, ensure trade_name is included if it exists
            if 'trade_name' in df.columns:
                print(f"Trade name column found and will be included in all_records: {list(df.columns)}")

        # Convert DataFrame to JSON-serializable format
        try:
            # Convert all records safely
            all_df = df.replace({pd.NaT: None})
            all_records = json.loads(
                all_df.to_json(orient='records', date_format='iso')
            )
            print(f"Successfully converted DataFrame to JSON records. Trade name column present: {'trade_name' in df.columns}")
        except Exception as e:
            print(f"JSON conversion error: {e}")
            # Manual conversion fallback
            all_records = []
            for _, row in df.iterrows():
                record = {}
                for col, value in row.items():
                    if pd.isna(value):
                        record[col] = None
                    elif isinstance(value, (datetime, date)):
                        record[col] = value.isoformat()
                    else:
                        record[col] = value
                all_records.append(record)
            print(f"Manual conversion completed. Trade name column present: {'trade_name' in df.columns}")

        # Log the results
        print(f"Successfully processed Excel file:")
        print(f"- Columns: {list(df.columns)}")
        print(f"- Record count: {len(df)}")
        print(f"- Trade names found: {[t['trade_name'] for t in trade_names]}")
        print(f"- Trade name in DataFrame columns: {'trade_name' in df.columns}")
        print(f"- Sample record: {all_records[0] if all_records else 'None'}")
        if all_records and 'trade_name' in all_records[0]:
            print(f"- Sample record trade_name: {all_records[0]['trade_name']}")
        
        # Assign images to specific records based on row position
        if images and all_records:
            # Create a mapping of Excel row numbers to images
            row_images = {}
            for img in images:
                excel_row = img.get('row', 0)  # Excel rows are 1-indexed
                if excel_row not in row_images:
                    row_images[excel_row] = []
                row_images[excel_row].append({
                    "base64_data": img.get('base64_data', ''),
                    "format": img.get('format', 'png'),
                    "column": img.get('column', ''),
                    "row": img.get('row', 0)
                })
            
            # Assign images to records (DataFrame rows are 0-indexed, Excel rows are 1-indexed)
            for idx, record in enumerate(all_records):
                excel_row = idx + 2  # DataFrame row 0 = Excel row 2 (accounting for header)
                if excel_row in row_images:
                    # Extract just the base64_data strings
                    record['images'] = [img['base64_data'] for img in row_images[excel_row]]
                else:
                    record['images'] = []
            
            print(f"Assigned images to {len([r for r in all_records if r.get('images')])} records")
        
        # Final verification: Check if trade names are in all_records
        if all_records:
            records_with_trade_names = sum(1 for record in all_records if 'trade_name' in record and record['trade_name'] is not None)
            print(f"- Records with trade names: {records_with_trade_names}/{len(all_records)}")
            
            # Show unique trade names in records
            unique_trade_names_in_records = set()
            for record in all_records:
                if 'trade_name' in record and record['trade_name'] is not None:
                    unique_trade_names_in_records.add(record['trade_name'])
            print(f"- Unique trade names in all_records: {list(unique_trade_names_in_records)}")
        
        # Standardize all records to include images field
        standardized_records = [standardize_record_format(record) for record in all_records]
        
        return {
            "status": "success",
            "vendor_name": vendor_name,
            "filename": filename,
            "columns": df.columns.tolist(),
            "record_count": len(df),
            "data": standardized_records,  # Use standardized records with images
            "trade_names": trade_names,
            "trade_names_list": [t['trade_name'] for t in trade_names]
        }

    except HTTPException as he:
        # Re-raise our own HTTP exceptions
        raise he
        
    except Exception as e:
        # Log the full error for debugging
        print(f"Error processing file: {traceback.format_exc()}")
        
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

def extract_vendor_name_from_csv(df: pd.DataFrame, filename: str) -> str:
    """
    Extract vendor name from CSV data or use filename as fallback
    """
    try:
        # Look for common vendor name columns
        vendor_columns = ['vendor', 'vendor_name', 'trade_name', 'company', 'company_name', 'supplier', 'supplier_name']
        
        for col in vendor_columns:
            if col in df.columns:
                # Get the first non-null value
                vendor_value = df[col].dropna().iloc[0] if not df[col].dropna().empty else None
                if vendor_value and str(vendor_value).strip():
                    return str(vendor_value).strip()
        
        # If no vendor column found, try to find it in any column that might contain vendor info
        for col in df.columns:
            if any(keyword in col.lower() for keyword in ['vendor', 'trade', 'company', 'supplier']):
                vendor_value = df[col].dropna().iloc[0] if not df[col].dropna().empty else None
                if vendor_value and str(vendor_value).strip():
                    return str(vendor_value).strip()
        
        # Fallback to filename without extension
        return os.path.splitext(filename)[0]
        
    except Exception as e:
        print(f"Error extracting vendor name from CSV: {e}")
        # Fallback to filename without extension
        return os.path.splitext(filename)[0]

def process_csv_as_single_sheet(content: bytes, filename: str, columns_to_include: Optional[List[str]] = None):
    """
    Process CSV file as a single sheet and return data in the same format as Excel processing
    """
    try:
        print(f"=== Processing CSV as single sheet ===")
        print(f"Filename: {filename}")
        print(f"Columns to include: {columns_to_include}")
        
        # Read CSV data
        df = read_csv_with_clean_headers(content)
        if df.empty:
            raise HTTPException(
                status_code=400,
                detail="No data found in CSV file"
            )

        # Extract vendor name (try to find it in the data or use filename)
        vendor_name = extract_vendor_name_from_csv(df, filename)
        
        # Add trade_name and sheet name to DataFrame
        df['trade_name'] = vendor_name
        df['sheet_name'] = 'Sheet1'  # CSV files are treated as single sheet
        
        # Filter columns if specified
        if columns_to_include:
            print(f"=== COLUMN FILTERING ENABLED ===")
            print(f"Filtering columns to include: {columns_to_include}")
            
            df_columns = df.columns.tolist()
            print(f"Processing CSV with columns: {df_columns}")
            
            # Map available columns to standard names
            column_mapping, unmapped_columns = map_columns_to_standard(df_columns)
            print(f"Column mapping: {column_mapping}")
            print(f"Unmapped columns: {unmapped_columns}")
            
            # Find matching columns using the mapping system
            matched_columns = []
            missing_columns = []
            column_rename_mapping = {}  # Track how to rename columns

            print(f"Columns to include: {columns_to_include}")
            print(f"Available columns in DataFrame: {df_columns}")
            print(f"Column mapping: {column_mapping}")
            
            for requested_col in columns_to_include:
                print(f"Looking for column: '{requested_col}'")
                # First, try exact match
                if requested_col in df_columns:
                    print(f"Found exact match for '{requested_col}'")
                    matched_columns.append(requested_col)
                    column_rename_mapping[requested_col] = requested_col
                    print(f"Exact match found for '{requested_col}' in CSV")
                else:
                    # Try case-insensitive match first
                    found_match = False
                    print(f"Trying case-insensitive match for '{requested_col}' against columns: {df_columns}")
                    for col in df_columns:
                        print(f"  Comparing '{col.lower()}' with '{requested_col.lower()}'")
                        if col.lower() == requested_col.lower():
                            print(f"Found case-insensitive match: '{col}' matches '{requested_col}'")
                            matched_columns.append(col)
                            column_rename_mapping[col] = requested_col
                            found_match = True
                            print(f"Case-insensitive match found for '{requested_col}' -> '{col}' in CSV")
                            break
                    
                    if not found_match:
                        # Try to find a match using the mapping system
                        print(f"Looking for match for '{requested_col}' in column mapping: {column_mapping}")
                        
                        for actual_col, standard_col in column_mapping.items():
                            print(f"Checking if '{standard_col}' == '{requested_col}' or '{actual_col.lower()}' == '{requested_col.lower()}'")
                            if standard_col == requested_col or actual_col.lower() == requested_col.lower():
                                matched_columns.append(actual_col)
                                column_rename_mapping[actual_col] = requested_col
                                found_match = True
                                print(f"Found match: '{actual_col}' -> '{requested_col}' (via standard mapping)")
                                break
                        
                        if not found_match:
                            missing_columns.append(requested_col)
                            print(f"Column '{requested_col}' not found in CSV")
            
            print(f"Matched columns: {matched_columns}")
            print(f"Missing columns: {missing_columns}")
            print(f"Column rename mapping: {column_rename_mapping}")
            
            if missing_columns:
                print(f"WARNING: Some requested columns were not found: {missing_columns}")
            
            if matched_columns:
                # Filter DataFrame to only include matched columns
                df = df[matched_columns]
                
                # Rename columns according to mapping
                if column_rename_mapping:
                    df = df.rename(columns=column_rename_mapping)
                    print(f"Renamed columns: {column_rename_mapping}")
            else:
                print("No columns matched the filter criteria, returning all columns")
        
        # Identify image-like columns
        image_columns = [c for c in df.columns if any(k in c.lower() for k in ['image', 'photo', 'picture'])]

        # Helpers for image handling (lightweight and best-effort)
        def looks_like_data_url(s: str) -> bool:
            return isinstance(s, str) and s.strip().lower().startswith('data:image')

        def is_http_url(s: str) -> bool:
            return isinstance(s, str) and (s.startswith('http://') or s.startswith('https://'))

        def fetch_url_as_base64(url: str) -> Optional[str]:
            try:
                import requests, base64
                resp = requests.get(url, timeout=5)
                if resp.status_code == 200 and resp.content:
                    b64 = base64.b64encode(resp.content).decode('utf-8')
                    # Try to infer mime from url or header
                    mime = resp.headers.get('Content-Type', 'image/png')
                    if not mime or 'image' not in mime:
                        mime = 'image/png'
                    return f"data:{mime};base64,{b64}"
            except Exception as _e:
                pass
            return None

        # Convert to records and attach images array
        all_df = df.replace({pd.NaT: None})
        records = []
        for _, row in all_df.iterrows():
            record = {}
            for col, value in row.items():
                if pd.isna(value):
                    record[col] = None
                elif isinstance(value, (datetime, date)):
                    record[col] = value.isoformat()
                else:
                    record[col] = value

            # Build images array from image-like columns
            images: List[str] = []
            for col in image_columns:
                val = record.get(col)
                if not val:
                    continue
                val_str = str(val).strip()
                if looks_like_data_url(val_str):
                    images.append(val_str)
                elif is_http_url(val_str):
                    b64 = fetch_url_as_base64(val_str)
                    images.append(b64 or val_str)  # fallback to URL if fetch failed
                else:
                    images.append(val_str)
            record['images'] = images
            records.append(record)
        
        # Create sheet data structure consistent with Excel processing
        sheet_data = {
            "sheet_name": "Sheet1",
            "trade_name": vendor_name,
            "columns": df.columns.tolist(),
            "record_count": len(df),
            "records": records,
            "trade_names": [{"sheet_name": "Sheet1", "trade_name": vendor_name}],
            "trade_names_list": [vendor_name]
        }
        
        # Return in the same format as Excel processing
        result = {
            "success": True,
            "message": f"Successfully processed CSV file: {filename}",
            "data": [sheet_data],  # Single sheet for CSV
            "total_sheets": 1,
            "total_records": len(records),
            "images": []  # CSV files don't have images
        }
        
        print(f"=== CSV Processing Complete ===")
        print(f"Processed {len(records)} records from CSV file")
        print(f"Columns: {df.columns.tolist()}")
        
        return result
        
    except Exception as e:
        print(f"Error processing CSV file: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500,
            detail=f"CSV processing error: {str(e)}"
        )

def process_all_sheets_content(content: bytes, filename: str, columns_to_include: Optional[List[str]] = None):
    """
    Process all sheets from Excel content and return structured data for each sheet.
    Also handles CSV files as single sheet.
    """
    try:
        print(f"=== Starting process_all_sheets_content ===")
        print(f"Filename: {filename}")
        print(f"Columns to include: {columns_to_include}")
        print(f"Content length: {len(content)} bytes")
        
        # Validate file extension
        if not filename.lower().endswith(('.xlsx', '.xls','.csv')):
            raise HTTPException(
                status_code=400,
                detail="Only Excel files (.xlsx, .xls) and CSV files (.csv) are allowed"
            )

        # Validate file content
        if not content:
            raise HTTPException(
                status_code=400,
                detail="File is empty"
            )

        # Handle CSV files differently
        if filename.lower().endswith('.csv'):
            print(f"Processing CSV file: {filename}")
            return process_csv_as_single_sheet(content, filename, columns_to_include)

        # Read all sheets with vendor names for Excel files
        print(f"Processing all sheets from Excel file: {filename}")
        all_sheets_data = read_all_sheets_with_vendor_names(content)
        
        if not all_sheets_data:
            raise HTTPException(
                status_code=400,
                detail="No data found in any sheet of the Excel file"
            )

        # Extract images from .xlsx files
        images = []
        if filename.lower().endswith('.xlsx'):
            try:
                images = extract_images_from_excel(content)
            except Exception as e:
                print(f"Image extraction failed: {e}")

        # Filter columns if specified
        if columns_to_include:
            print(f"=== COLUMN FILTERING ENABLED ===")
            print(f"Filtering columns to include: {columns_to_include}")
            for sheet_data in all_sheets_data:
                df_columns = sheet_data["columns"]
                print(f"Processing sheet '{sheet_data['sheet_name']}' with columns: {df_columns}")
                
                # Map available columns to standard names
                column_mapping, unmapped_columns = map_columns_to_standard(df_columns)
                print(f"Column mapping for sheet '{sheet_data['sheet_name']}': {column_mapping}")
                print(f"Unmapped columns: {unmapped_columns}")
                
                # Find matching columns using the mapping system
                matched_columns = []
                missing_columns = []
                column_rename_mapping = {}  # Track how to rename columns

                print(f"Columns to include: {columns_to_include}")
                print(f"Available columns in DataFrame: {df_columns}")
                print(f"Column mapping: {column_mapping}")
                
                for requested_col in columns_to_include:
                    print(f"Looking for column: '{requested_col}'")
                    # First, try exact match
                    if requested_col in df_columns:
                        print(f"Found exact match for '{requested_col}'")
                        matched_columns.append(requested_col)
                        # Keep the original name if it matches exactly
                        column_rename_mapping[requested_col] = requested_col
                        print(f"Exact match found for '{requested_col}' in sheet '{sheet_data['sheet_name']}'")
                    else:
                        # Try case-insensitive match first
                        found_match = False
                        print(f"Trying case-insensitive match for '{requested_col}' against columns: {df_columns}")
                        for col in df_columns:
                            print(f"  Comparing '{col.lower()}' with '{requested_col.lower()}'")
                            if col.lower() == requested_col.lower():
                                print(f"Found case-insensitive match: '{col}' matches '{requested_col}'")
                                matched_columns.append(col)
                                column_rename_mapping[col] = requested_col
                                found_match = True
                                print(f"Case-insensitive match found for '{requested_col}' -> '{col}' in sheet '{sheet_data['sheet_name']}'")
                                break
                        
                        if not found_match:
                            # Try to find a match using the mapping system
                            print(f"Looking for match for '{requested_col}' in column mapping: {column_mapping}")
                            
                            for actual_col, standard_col in column_mapping.items():
                                print(f"Checking if '{standard_col}' == '{requested_col}' or '{actual_col.lower()}' == '{requested_col.lower()}'")
                                if standard_col == requested_col or actual_col.lower() == requested_col.lower():
                                    matched_columns.append(actual_col)
                                    # Rename the actual column to the requested standard name
                                    column_rename_mapping[actual_col] = requested_col
                                    found_match = True
                                    print(f"Found match: '{actual_col}' -> '{requested_col}' (via standard mapping)")
                                    break
                            
                            # Additional check: if standard_col matches requested_col, but actual_col case doesn't match
                            if not found_match:
                                for actual_col, standard_col in column_mapping.items():
                                    if standard_col.lower() == requested_col.lower():
                                        matched_columns.append(actual_col)
                                        column_rename_mapping[actual_col] = requested_col
                                        found_match = True
                                        print(f"Found case-insensitive match via mapping: '{actual_col}' -> '{requested_col}' (standard: '{standard_col}')")
                                        break
                        
                        if not found_match:
                            missing_columns.append(requested_col)
                            print(f"Could not find match for '{requested_col}' in sheet '{sheet_data['sheet_name']}'")
                
                if missing_columns:
                    print(f"Warning: The following requested columns were not found in sheet '{sheet_data['sheet_name']}': {missing_columns}")
                
                if matched_columns:
                    # Always include trade_name, sheet_name if they exist
                    for required_col in ['trade_name', 'sheet_name']:
                        if required_col in df_columns and required_col not in matched_columns:
                            matched_columns.append(required_col)
                            # Keep original names for these special columns
                            column_rename_mapping[required_col] = required_col
                    
                    print(f"Final column mapping for sheet '{sheet_data['sheet_name']}': {column_rename_mapping}")
                    
                    # Filter records to only include matched columns and rename them
                    filtered_records = []
                    for record in sheet_data["records"]:
                        filtered_record = {}
                        for col in matched_columns:
                            if col in record:
                                # Use the renamed column name
                                new_col_name = column_rename_mapping.get(col, col)
                                filtered_record[new_col_name] = record[col]
                        filtered_records.append(filtered_record)
                    
                    sheet_data["records"] = filtered_records
                    # Update columns list to reflect the renamed columns
                    renamed_columns = [column_rename_mapping.get(col, col) for col in matched_columns]
                    sheet_data["columns"] = renamed_columns
                    sheet_data["filtered_columns"] = renamed_columns
                    sheet_data["missing_columns"] = missing_columns
                    sheet_data["column_mapping"] = column_rename_mapping
                    
                    print(f"Filtered sheet '{sheet_data['sheet_name']}' to columns: {renamed_columns}")

        # Calculate totals
        total_records = sum(sheet["record_count"] for sheet in all_sheets_data)
        total_sheets = len(all_sheets_data)
        all_trade_names = list(set(sheet["trade_name"] for sheet in all_sheets_data))
        
        # Combine all records from all sheets
        all_records_combined = []
        for sheet_data in all_sheets_data:
            all_records_combined.extend(sheet_data["records"])
        
        # Assign images to specific records based on row position
        if images and all_records_combined:
            # Create a mapping of Excel row numbers to images
            row_images = {}
            for img in images:
                excel_row = img.get('row', 0)  # Excel rows are 1-indexed
                if excel_row not in row_images:
                    row_images[excel_row] = []
                row_images[excel_row].append({
                    "base64_data": img.get('base64_data', ''),
                    "format": img.get('format', 'png'),
                    "column": img.get('column', ''),
                    "row": img.get('row', 0)
                })
            
            # Assign images to records (DataFrame rows are 0-indexed, Excel rows are 1-indexed)
            for idx, record in enumerate(all_records_combined):
                excel_row = idx + 2  # DataFrame row 0 = Excel row 2 (accounting for header)
                if excel_row in row_images:
                    # Extract just the base64_data strings
                    record['images'] = [img['base64_data'] for img in row_images[excel_row]]
                else:
                    record['images'] = []
            
            print(f"Assigned images to {len([r for r in all_records_combined if r.get('images')])} records")

        # Standardize all records to include images field
        standardized_records = [standardize_record_format(record) for record in all_records_combined]
        
        # Log the results
        print(f"Successfully processed Excel file with all sheets:")
        print(f"- Total sheets: {total_sheets}")
        print(f"- Total records: {total_records}")
        print(f"- Trade names: {all_trade_names}")
        print(f"- Images found: {len(images)}")
        
        for sheet_data in all_sheets_data:
            print(f"- Sheet '{sheet_data['sheet_name']}': {sheet_data['record_count']} records, trade '{sheet_data['trade_name']}'")

        # Prepare response
        response_data = {
            "status": "success",
            "filename": filename,
            "total_sheets": total_sheets,
            "total_records": total_records,
            "all_trade_names": all_trade_names,
            "data": standardized_records
        }
        
        # Add column mapping information if columns were filtered
        if columns_to_include:
            response_data["requested_columns"] = columns_to_include
            response_data["column_mapping_applied"] = True
            # Add sample of column mappings from first sheet
            if all_sheets_data:
                first_sheet = all_sheets_data[0]
                if "column_mapping" in first_sheet:
                    response_data["column_mapping"] = first_sheet["column_mapping"]
                if "missing_columns" in first_sheet:
                    response_data["missing_columns"] = first_sheet["missing_columns"]

        print(f"=== FINAL RESPONSE DATA ===")
        print(f"Response keys: {list(response_data.keys())}")
        if "data" in response_data and response_data["data"]:
            print(f"First record columns: {list(response_data['data'][0].keys())}")
            print(f"Sample first record: {response_data['data'][0]}")

        return response_data

    except HTTPException as he:
        # Re-raise our own HTTP exceptions
        raise he
        
    except Exception as e:
        # Log the full error for debugging
        print(f"Error processing all sheets: {traceback.format_exc()}")
        
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

def get_available_sheets(content: bytes) -> List[str]:
    """
    Get list of available sheet names from Excel file
    """
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        return wb.sheetnames
    except Exception as e:
        print(f"Error getting sheet names: {e}")
        return []

def extract_vendor_name_from_sheet(content: bytes, sheet_name: str) -> str:
    """
    Extract vendor name from a specific sheet in Excel file
    """
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        ws = wb[sheet_name]
        
        # Look for vendor name in common locations
        vendor_name = None
        
        # Method 1: Look for merged cells that might contain vendor name (PRIORITY 1)
        for merged_range in ws.merged_cells.ranges:
            cell_value = ws.cell(merged_range.min_row, merged_range.min_col).value
            if cell_value and isinstance(cell_value, str):
                text = str(cell_value).strip()
                # Check if it looks like a company/vendor name
                if (len(text) > 3 and 
                    len(text) < 100 and 
                    not text.isdigit() and
                    any(word in text.lower() for word in ['ltd', 'inc', 'corp', 'company', 'solutions', 'services', 'systems', 'works', 'enterprises', 'waterproofing', 'plumbing', 'electrical', 'hvac', 'painting', 'flooring', 'civil', 'structural', 'mechanical', 'contractor', 'trading', 'construction'])):
                    vendor_name = text
                    print(f"Found vendor name '{vendor_name}' in merged cell in sheet '{sheet_name}'")
                    return vendor_name
        
        # Method 2: Look for any meaningful text in merged cells (PRIORITY 2)
        for merged_range in ws.merged_cells.ranges:
            cell_value = ws.cell(merged_range.min_row, merged_range.min_col).value
            if cell_value and isinstance(cell_value, str):
                text = str(cell_value).strip()
                # Check if it looks like a vendor name (not too short, not too long, not a number)
                if (len(text) > 3 and 
                    len(text) < 100 and 
                    not text.isdigit() and
                    text[0].isupper() and  # Starts with capital letter
                    ' ' in text and  # Contains spaces (likely a name)
                    not any(word in text.lower() for word in ['total', 'amount', 'quantity', 'rate', 'price', 'description', 'specification', 'unit', 'area', 'floor', 'zone', 'sr', 'sub', 'trade'])):
                    vendor_name = text
                    print(f"Found potential vendor name '{vendor_name}' in merged cell in sheet '{sheet_name}'")
                    return vendor_name
        
        # Method 3: Look in first few rows for vendor-related patterns (PRIORITY 3)
        vendor_patterns = [
            r'vendor\s*name',
            r'company\s*name', 
            r'supplier\s*name',
            r'contractor\s*name',
            r'firm\s*name',
            r'organization\s*name'
        ]
        
        # Check first 10 rows for vendor name patterns
        for row in range(1, min(11, ws.max_row + 1)):
            for col in range(1, min(10, ws.max_col + 1)):
                cell_value = ws.cell(row, col).value
                if cell_value and isinstance(cell_value, str):
                    cell_text = str(cell_value).lower().strip()
                    
                    # Check if cell contains vendor pattern
                    for pattern in vendor_patterns:
                        if re.search(pattern, cell_text):
                            # Look for vendor name in adjacent cells
                            for adj_col in range(col + 1, min(col + 5, ws.max_col + 1)):
                                adj_value = ws.cell(row, adj_col).value
                                if adj_value and isinstance(adj_value, str) and len(str(adj_value).strip()) > 2:
                                    vendor_name = str(adj_value).strip()
                                    print(f"Found vendor name '{vendor_name}' in sheet '{sheet_name}' at row {row}, col {adj_col}")
                                    return vendor_name                 
        # Method 4: Look for cells with company-like patterns in first few rows (PRIORITY 4)
        for row in range(1, min(21, ws.max_row + 1)):
            for col in range(1, min(10, ws.max_col + 1)):
                cell_value = ws.cell(row, col).value
                if cell_value and isinstance(cell_value, str):
                    text = str(cell_value).strip()
                    # Check for company name patterns
                    if (len(text) > 5 and 
                        len(text) < 80 and
                        not text.isdigit() and
                        text[0].isupper() and  # Starts with capital letter
                        any(word in text.lower() for word in ['ltd', 'inc', 'corp', 'company', 'solutions', 'services', 'systems', 'works', 'enterprises', 'waterproofing', 'plumbing', 'electrical', 'hvac', 'painting', 'flooring', 'civil', 'structural', 'mechanical', 'contractor', 'trading', 'construction'])):
                        vendor_name = text
                        print(f"Found vendor name '{vendor_name}' in sheet '{sheet_name}' at row {row}, col {col}")
                        return vendor_name
        
        # Method 5: Look for any text that looks like a vendor name in the first few rows (PRIORITY 5)
        for row in range(1, min(10, ws.max_row + 1)):
            for col in range(1, min(10, ws.max_col + 1)):
                cell_value = ws.cell(row, col).value
                if cell_value and isinstance(cell_value, str):
                    text = str(cell_value).strip()
                    # Check if it looks like a vendor name (not too short, not too long, not a number)
                    if (len(text) > 3 and 
                        len(text) < 100 and 
                        not text.isdigit() and
                        text[0].isupper() and  # Starts with capital letter
                        ' ' in text and  # Contains spaces (likely a name)
                        not any(word in text.lower() for word in ['total', 'amount', 'quantity', 'rate', 'price', 'description', 'specification', 'unit', 'area', 'floor', 'zone', 'sr', 'sub', 'trade', 'estimated', 'actual'])):
                        vendor_name = text
                        print(f"Found potential vendor name '{vendor_name}' in sheet '{sheet_name}' at row {row}, col {col}")
                        return vendor_name
        
        # Method 6: Look for any meaningful text in the first row that could be a vendor name (PRIORITY 6)
        for col in range(1, min(15, ws.max_col + 1)):
            cell_value = ws.cell(1, col).value
            if cell_value and isinstance(cell_value, str):
                text = str(cell_value).strip()
                # Check if it looks like a vendor name
                if (len(text) > 3 and 
                    len(text) < 100 and 
                    not text.isdigit() and
                    text[0].isupper() and  # Starts with capital letter
                    ' ' in text and  # Contains spaces (likely a name)
                    not any(word in text.lower() for word in ['total', 'amount', 'quantity', 'rate', 'price', 'description', 'specification', 'unit', 'area', 'floor', 'zone', 'sr', 'sub', 'trade', 'estimated', 'actual', 'dismantling', 'existing'])):
                    vendor_name = text
                    print(f"Found potential vendor name '{vendor_name}' in first row of sheet '{sheet_name}' at col {col}")
                    return vendor_name
        
        # Method 7: Use sheet name as vendor name ONLY if it looks like a company name (LAST RESORT)
        if (len(sheet_name) > 3 and 
            len(sheet_name) < 50 and
            not sheet_name.isdigit() and
            any(word in sheet_name.lower() for word in ['ltd', 'inc', 'corp', 'company', 'solutions', 'services', 'systems', 'waterproofing', 'plumbing', 'electrical', 'hvac', 'painting', 'flooring', 'civil', 'structural', 'mechanical', 'contractor', 'trading', 'construction'])):
            vendor_name = sheet_name
            print(f"Using sheet name '{sheet_name}' as vendor name (last resort)")
            return vendor_name
        
        # Default: return sheet name if no vendor name found
        print(f"No vendor name found in sheet '{sheet_name}', using sheet name as fallback")
        return sheet_name
        
    except Exception as e:
        print(f"Error extracting vendor name from sheet '{sheet_name}': {e}")
        return sheet_name

def read_all_sheets_with_vendor_names(content: bytes):
    
    """
    Read all sheets from Excel file and extract vendor names from each sheet
    """
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        all_sheets_data = []
        
        for sheet_name in wb.sheetnames:
            print(f"Processing sheet: {sheet_name}")
            
            # Extract vendor name from this sheet
            vendor_name = extract_vendor_name_from_sheet(content, sheet_name)
            
            # Read data from this sheet
            df, trade_names = read_excel_with_trade_names(content, sheet_name)
            
            if not df.empty:
                # Add trade_name and sheet name to DataFrame
                df['trade_name'] = vendor_name
                df['sheet_name'] = sheet_name
                
                # Convert to records
                all_df = df.replace({pd.NaT: None})
                try:
                    records = json.loads(all_df.to_json(orient='records', date_format='iso'))
                except Exception as e:
                    print(f"JSON conversion error for sheet {sheet_name}: {e}")
                    # Manual conversion fallback
                    records = []
                    for _, row in df.iterrows():
                        record = {}
                        for col, value in row.items():
                            if pd.isna(value):
                                record[col] = None
                            elif isinstance(value, (datetime, date)):
                                record[col] = value.isoformat()
                            else:
                                record[col] = value
                        records.append(record)
                
                sheet_data = {
                    "sheet_name": sheet_name,
                    "trade_name": vendor_name,
                    "columns": df.columns.tolist(),
                    "record_count": len(df),
                    "records": records,
                    "trade_names": [t for t in trade_names if t['sheet_name'] == sheet_name],
                    "trade_names_list": [t['trade_name'] for t in trade_names if t['sheet_name'] == sheet_name]
                }
                
                all_sheets_data.append(sheet_data)
                print(f"Processed sheet '{sheet_name}' with {len(df)} records and trade '{vendor_name}'")
            else:
                print(f"Sheet '{sheet_name}' is empty, skipping")
        
        return all_sheets_data
        
    except Exception as e:
        print(f"Error reading all sheets: {e}")
        return []

@app.post("/list-sheets/")
async def list_sheets(request: Request):
    """
    List available sheets in Excel file from URL
    """
    try:
        # Parse JSON body
        body = await request.json()
        file_url = body.get("file_url")
        
        if not file_url:
            raise HTTPException(
                status_code=400,
                detail="file_url is required in JSON body"
            )
        
        # Download file and get sheet names
        content, filename = download_file_from_url(file_url)
        sheet_names = get_available_sheets(content)
        
        return {
            "status": "success",
            "filename": filename,
            "available_sheets": sheet_names,
            "total_sheets": len(sheet_names)
        }
        
    except HTTPException as he:
        raise he
    except json.JSONDecodeError as e:
        raise HTTPException(
            status_code=400,
            detail=f"Invalid JSON format: {str(e)}"
        )
    except Exception as e:
        print(f"Error listing sheets: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

@app.post("/upload/")
async def upload_excel(
    vendor_name: str = Form(...),
    file: UploadFile = File(...),
    columns: Optional[str] = Form(None),
    sheet_name: Optional[str] = Form(None),
):
    try:
        # Read file content
        content = await file.read()
        
        # Parse columns parameter if provided
        columns_to_include = None
        if columns:
            try:
                columns_to_include = json.loads(columns)
                if not isinstance(columns_to_include, list):
                    raise ValueError("Columns must be a list")
            except (json.JSONDecodeError, ValueError) as e:
                raise HTTPException(
                    status_code=400,
                    detail=f"Invalid columns format. Please provide a JSON array of column names. Error: {str(e)}"
                )
        
        # If no sheet_name is specified, process all sheets for Excel or handle CSV
        if not sheet_name:
            print("No sheet_name specified, detecting file type for processing")
            file_type = detect_file_type_from_content(content, file.filename)
            if file_type == 'excel':
                print("Detected Excel file, processing all sheets")
                return process_all_sheets_content(content, file.filename, columns_to_include)
            if file_type == 'csv':
                print("Detected CSV file, processing CSV")
                result = process_csv_content(content, file.filename, columns_to_include)
                # Standardize to match expected item schema
                if result and "data" in result:
                    result["data"] = [standardize_record_format(r) for r in result["data"]]
                return result
            raise HTTPException(status_code=400, detail=f"Unsupported file type for upload: {file.filename}")
        else:
            # Process the content using the shared function for single sheet
            return process_excel_content(content, file.filename, vendor_name, columns_to_include, sheet_name)

    except HTTPException as he:
        # Re-raise our own HTTP exceptions
        raise he
        
    except Exception as e:
        # Log the full error for debugging
        print(f"Error processing file: {traceback.format_exc()}")
        
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

def standardize_record_format(record: dict) -> dict:
    """
    Standardize the record format to include only allowed fields with proper mapping.
    Treats price and rate as the same thing and prioritizes them over total.
    """
    allowed_fields = ["floor", "zone", "description", "specification", "brand", "unit", "quantity", "rate", "total", "images"]
    standardized = {field: "NA" for field in allowed_fields}
    
    # Initialize numeric fields with 0
    numeric_fields = ["quantity", "rate", "total"]
    for field in numeric_fields:
        standardized[field] = 0
    
    # Initialize images as empty list, but preserve existing images if they exist
    standardized["images"] = record.get("images", [])
        
    def clean_description(desc):
        if not desc:
            return desc
        # Remove sheet name patterns like "- Sheet1" or "- Sheet1 - Sheet1"
        cleaned = re.sub(r'\s*-\s*Sheet\d+(?:\s*-\s*Sheet\d+)*\s*$', '', str(desc))
        return cleaned.strip()
    # Set default quantity to "0" instead of "NA"
    
    # Field mapping for common variations
    field_mappings = {
        'rate': ['rate', 'price', 'unit_price','UNIT PRICE','unit price', 'unit_rate', 'cost', 'rate_inr', 'rate_inr_', 'selling_price', 'selling_rate','Unit Price'],  # All price/rate terms map to rate
        'quantity': ['qty','Qty','area','Area','quantity', 'amount', 'count', 'number', 'estimated_quantity', 'actual_quantity', 'estimated_area'],
        'description': ['name', 'item', 'product', 'description', 'title', 'item_description', 'product_description'],
        'specification': ['spec', 'specification', 'details', 'technical_details'],
        'brand': ['brand', 'make', 'manufacturer', 'company'],
        'unit': ['unit', 'uom', 'measurement', 'units','Unit Price'],
        'floor': ['floor', 'Floor', 'Floor_', 'level', 'Level', 'Level_', 'storey', 'Storey', 'Storey_'],
        'zone': ['zone', 'Zone', 'Zone_', 'area', 'Area', 'Area_', 'section', 'Section', 'Section_'],
        'images': ['image', 'images', 'photo', 'photos', 'picture', 'pictures', 'img', 'imgs']
        # Removed 'total' mapping as we want to prioritize price/rate
    }
    
    # Process each field in the input record
    for key, value in record.items():
        key_lower = key.lower().replace('_', '').replace(' ', '')
        assigned = False
        
        # Check if key directly matches an allowed field
        if key_lower in [f.lower() for f in allowed_fields]:
            field_name = next(f for f in allowed_fields if f.lower() == key_lower)
            if field_name in ["quantity", "rate", "total"]:
                try:
                    standardized[field_name] = float(value) if value is not None else 0
                except (ValueError, TypeError):
                    standardized[field_name] = 0
            elif field_name == "description":
                standardized[field_name] = clean_description(value) if value is not None else "NA"
            elif field_name == "images":
                # Handle images field specially - preserve as list of base64 strings
                if isinstance(value, list):
                    # Ensure it's a list of strings (base64 data)
                    standardized[field_name] = [str(item) for item in value if item]
                else:
                    standardized[field_name] = []
            else:
                standardized[field_name] = value or "NA"
            continue
            
        # Check mapped fields
        for std_field, variations in field_mappings.items():
            if any(var.lower().replace('_', '').replace(' ', '') == key_lower for var in variations):
                if std_field in ["quantity", "rate", "total"]:
                    try:
                        standardized[std_field] = float(value) if value is not None else 0
                    except (ValueError, TypeError):
                        standardized[std_field] = 0
                elif std_field == "images":
                    # Handle images field specially - preserve as list of base64 strings
                    if isinstance(value, list):
                        # Ensure it's a list of strings (base64 data)
                        standardized[std_field] = [str(item) for item in value if item]
                    else:
                        standardized[std_field] = []
                else:
                    standardized[std_field] = value or "NA"
                assigned = True
                break
                
        # If no specific mapping and contains descriptive text, add to description
        if not assigned and isinstance(value, str) and len(str(value).strip()) > 0:
            if any(word in key_lower for word in ['name', 'item', 'product', 'description', 'detail']):
                current_desc = standardized['description']
                cleaned_value = clean_description(value)
                if current_desc == "NA":
                    standardized['description'] = cleaned_value
                else:
                    standardized['description'] = clean_description(f"{current_desc} - {cleaned_value}")
    
    return standardized

@app.post("/upload-all-sheets-from-url/")
async def upload_all_sheets_from_url(
    file_url: str = Form(...),
    vendor_name: str = Form(""),
    columns: Optional[str] = Form(None),
):
    """
    Upload file from URL and process using the same logic as /uploades/files/ endpoint
    """
    try:
        print(f"=== upload-all-sheets-from-url endpoint called ===")
        print(f"file_url: {file_url}")
        print(f"vendor_name: {vendor_name}")
        print(f"columns parameter: {columns}")
        
        # Parse columns parameter if provided
        columns_to_include = None
        if columns:
            try:
                columns_to_include = json.loads(columns)
                if not isinstance(columns_to_include, list):
                    raise ValueError("Columns must be a list")
            except (json.JSONDecodeError, ValueError) as e:
                raise HTTPException(
                    status_code=400,
                    detail=f"Invalid columns format. Please provide a JSON array of column names. Error: {str(e)}"
                )
        
        # Download file from URL
        print(f"Downloading file from URL: {file_url}")
        content, filename = download_file_from_url(file_url)
        
        # Determine file type using both filename and content
        file_type = detect_file_type_from_content(content, filename)
        print(f"Detected file type: {file_type}")
        
        # Process based on file type using the same logic as /upload/
        if file_type == 'excel':
            # Process all sheets for Excel files
            try:
                return process_all_sheets_content(content, filename, columns_to_include)
            except Exception as e:
                print(f"Error processing Excel file: {traceback.format_exc()}")
                raise HTTPException(
                    status_code=500,
                    detail=f"Excel processing error: {str(e)}"
                )
                
        elif file_type == 'csv':
            # Process CSV using the CSV processor
            try:
                return process_all_sheets_content(content, filename, columns_to_include)
            except Exception as e:
                print(f"Error processing Excel file: {traceback.format_exc()}")
                raise HTTPException(
                    status_code=500,
                    detail=f"CSV processing error: {str(e)}"
                )


            # try:
            #     result = process_csv_content(content, filename, None)  # columns filtering handled in process_csv_content
            #     # Standardize all records to the required format
            #     standardized_records = [standardize_record_format(item) for item in result.get("data", [])]
                
            #     return {
            #         "file_type": "csv",
            #         "filename": filename,
            #         "status": result["status"],
            #         "vendor_name": vendor_name,
            #         "total_records": result.get("total_records", 0),
            #         "data": standardized_records,
            #         "columns": result.get("columns", []),
            #         "trade_names": []
            #     }
            # except Exception as e:
                print(f"Error processing CSV file: {traceback.format_exc()}")
                raise HTTPException(
                    status_code=500,
                    detail=f"CSV processing error: {str(e)}"
                )
                
        elif file_type == 'pdf':
            # Use PDFProcessor for PDF files
            try:
                result = pdf_processor.process_pdf(content, vendor_name)
                # Flatten table rows into top-level data and omit nested tables
                top_level_data = []
                tables_list = result.get("tables", [])
                if isinstance(tables_list, list):
                    for tbl in tables_list:
                        rows = tbl.get("data") if isinstance(tbl, dict) else None
                        if isinstance(rows, list):
                            top_level_data.extend(rows)
                return {
                    "file_type": "pdf",
                    "filename": filename,
                    "status": "success",
                    "vendor_name": vendor_name,
                    "vendor_details": result["vendor_details"],
                    "data": top_level_data
                }
            except Exception as e:
                print(f"Error processing PDF file: {traceback.format_exc()}")
                raise HTTPException(
                    status_code=500,
                    detail=f"PDF processing error: {str(e)}"
                )
        else:
            raise HTTPException(
                status_code=400,
                detail=f"Unsupported or unknown file type for: {filename}"
            )

    except HTTPException as he:
        raise he
    except Exception as e:
        # Log the full error for debugging
        print(f"Error processing file from URL: {traceback.format_exc()}")
        
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

# Add a test endpoint to check if server is running
@app.get("/")
async def root():
    return {
        "message": "Excel Upload API is running", 
        "status": "healthy",
        "features": {
            "single_sheet_processing": "Process specific sheet with vendor name parameter",
            "all_sheets_processing": "Process all sheets and extract vendor names from each sheet",
            "vendor_name_extraction": "Automatically extract vendor names from sheet content",
            "trade_name_extraction": "Extract trade names from merged cells and descriptions",
            "column_mapping": "Map columns to standard names",
            "image_extraction": "Extract images from Excel files"
        },
        "endpoints": {
            "upload": "/upload/ - Upload file and process single sheet or all sheets",
            "upload_all_sheets_from_url": "/upload-all-sheets-from-url/ - Upload from URL and process all sheets",
            "list_sheets": "/list-sheets/ - List available sheets in Excel file",
            "pdf_upload": "/pdf/upload/ - Upload and process a PDF file",
            "pdf_extract_text": "/pdf/extract-text/ - Extract raw text from PDF file",
            "pdf_extract_tables": "/pdf/extract-tables/ - Extract only table data from PDF file",
            "pdf_extract_vendor_details": "/pdf/extract-vendor-details/ - Extract only vendor details from PDF file"
        }
    }

@app.post("/test-url/")
async def test_url(file_url: str = Form(...)):
    try:
        response = requests.head(file_url, timeout=10)
        if response.status_code == 200:
            content_type = response.headers.get('content-type', '').lower()
            if ('excel' in content_type or 'spreadsheet' in content_type or file_url.endswith(('.xlsx', '.xls'))):
                return {"status": "success", "message": "URL is accessible and contains an Excel file"}
            if ('csv' in content_type or file_url.endswith('.csv')):
                return {"status": "success", "message": "URL is accessible and contains a CSV file"}
            else:
                return {"status": "warning", "message": "URL is accessible but may not contain an Excel file"}
        else:
            return {"status": "error", "message": f"URL returned status code: {response.status_code}"}
    except Exception as e:
        return {"status": "error", "message": f"Error accessing URL: {str(e)}"}

# Use the clean processors directly
PDFProcessor = CleanPDFProcessor

# Initialize processors
pdf_processor = PDFProcessor()
excel_processor = ExcelProcessor()

@app.post("/uploades/files/")
async def unified_upload(
    vendor_name: str = Form(""),
    files: List[UploadFile] = File(...)
):
    try:
        results = []
        pdf_files = []
        excel_files = []
        unsupported_files = []
        for file in files:
            filename = file.filename.lower()
            if filename.endswith('.pdf'):
                pdf_files.append(file)
            elif filename.endswith(('.xlsx', '.xls')):
                excel_files.append(file)
            else:
                unsupported_files.append(file)
        for pdf_file in pdf_files:
            try:
                file_content = await pdf_file.read()
                result = pdf_processor.process_pdf(file_content, vendor_name)
                results.append({
                    "file_type": "pdf",
                    "filename": pdf_file.filename,
                    "status": "success",
                    "vendor_details": result["vendor_details"],
                    # "tables_found": result["total_tables"],
                    "tables": result["tables"]
                })
            except Exception as e:
                results.append({
                    "file_type": "pdf",
                    "filename": pdf_file.filename,
                    "status": "error",
                    "error": str(e)
                })
        if excel_files:
            try:
                excel_files_content = []
                for excel_file in excel_files:
                    content = await excel_file.read()
                    excel_files_content.append({
                        'filename': excel_file.filename,
                        'content': content
                    })
                if len(excel_files) == 1:
                    result = excel_processor.process_single_excel_file(
                        excel_files_content[0]['content'],
                        excel_files_content[0]['filename'],
                        vendor_name
                    )
                    # Standardize all records to the required format
                    standardized_records = [standardize_record_format(item) for item in result.get("data", [])]
                    print("Standardized records:", standardized_records[:2])  # Print first 2 records as sample
                    results.append({
                        "file_type": "excel",
                        "filename": excel_files_content[0]['filename'],
                        "status": result["status"],
                        "vendor_name": result.get("vendor_name", vendor_name),
                        "total_records": result.get("total_records", 0),
                        "data": standardized_records,
                        "columns": result.get("columns", []),
                        "trade_names": result.get("trade_names", [])
                    })
                else:
                    batch_result = excel_processor.process_multiple_excel_files(
                        excel_files_content, vendor_name
                    )
                    results.append({
                        "file_type": "excel_batch",
                        "status": batch_result["status"],
                        "vendor_name": batch_result.get("vendor_name", vendor_name),
                        "total_files": batch_result.get("total_files", 0),
                        "processed_files": batch_result.get("processed_files", 0),
                        "total_records": batch_result.get("total_records", 0),
                        "data": batch_result.get("data", []),
                        "trade_names": batch_result.get("trade_names", []),
                        "processing_summary": batch_result.get("processing_summary", [])
                    })
            except Exception as e:
                for excel_file in excel_files:
                    results.append({
                        "file_type": "excel",
                        "filename": excel_file.filename,
                        "status": "error",
                        "error": str(e)
                    })
        for unsupported_file in unsupported_files:
            results.append({
                "filename": unsupported_file.filename,
                "status": "error",
                "error": "Unsupported file type. Only PDF (.pdf) and Excel (.xlsx, .xls) files are supported."
            })
        total_files = len(files)
        successful_results = [r for r in results if r.get("status") == "success"]
        failed_results = [r for r in results if r.get("status") == "error"]

        # Aggregate all row data at the root level and remove nested data from results
        top_level_data = []
        cleaned_results = []
        for item in results:
            item_copy = dict(item)
            # If PDF tables present, flatten their records
            if "tables" in item_copy and isinstance(item_copy["tables"], list):
                for tbl in item_copy["tables"]:
                    # Each tbl is expected to have a 'data' key with list of rows
                    rows = tbl.get("data") if isinstance(tbl, dict) else None
                    if isinstance(rows, list):
                        top_level_data.extend(rows)
                item_copy.pop("tables", None)
            # If direct data present (e.g., excel), move it to root
            if "data" in item_copy and isinstance(item_copy["data"], list):
                top_level_data.extend(item_copy["data"])
                item_copy.pop("data", None)
            cleaned_results.append(item_copy)

        return {
            "status": "completed",
            "summary": {
                "total_files": total_files,
                "successful_files": len(successful_results),
                "failed_files": len(failed_results),
                "pdf_files": len(pdf_files),
                "excel_files": len(excel_files),
                "unsupported_files": len(unsupported_files)
            },
            "results": cleaned_results,
            "data": top_level_data
        }
    except Exception as e:
        raise HTTPException(
            status_code=500, detail=f"Error processing files: {str(e)}"
        )

def test_column_mapping():
    """Test function to verify column mapping works correctly"""
    print("=== Testing Column Mapping ===")
    
    # Test columns that might be in Excel
    test_columns = ["Floor", "Zone", "Unit", "Qty", "Total"]
    print(f"Test columns: {test_columns}")
    
    column_mapping, unmapped = map_columns_to_standard(test_columns)
    print(f"Column mapping result: {column_mapping}")
    print(f"Unmapped columns: {unmapped}")
    print("=== End Column Mapping Test ===")

if __name__ == "__main__":
    # Run test first
    test_column_mapping()
    
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)