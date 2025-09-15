from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
import io
import traceback
from typing import Dict, List, Optional
from openpyxl import load_workbook
import re
import base64
import warnings
import json
import requests
from urllib.parse import urlparse
from openpyxl.utils import get_column_letter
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
        wb = load_workbook(io.BytesIO(content), data_only=True)
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            print(f"Analyzing headers in sheet: {sheet_name}")
        else:
            ws = wb.active
            print(f"Analyzing headers in active sheet: {ws.title}")
        data_rows = []
        for row in ws.iter_rows(values_only=True, max_row=20):  # Check first 20 rows
            if any(cell for cell in row if cell is not None and str(cell).strip()):
                data_rows.append([str(cell).strip() if cell is not None else "" for cell in row])
        if not data_rows:
            return None, 0
        header_patterns = [
            r'^s\.?no\.?', r'^sr\.?no\.?', r'^serial', r'^name', r'^item',
            r'^product', r'^description', r'^qty', r'^quantity', r'^price',
            r'^rate', r'^amount', r'^total', r'^email', r'^phone', r'^address',
            r'^#', r'^no\.?'
        ]
        best_header_row = 0
        best_score = 0
        for row_idx, row in enumerate(data_rows):
            score = 0
            non_empty_cells = 0
            for cell in row:
                if cell and len(cell) > 0:
                    non_empty_cells += 1
                    cell_lower = cell.lower().strip()
                    for pattern in header_patterns:
                        if re.match(pattern, cell_lower):
                            score += 2
                            break
                    if len(cell) < 50 and not cell.isdigit():
                        score += 1
            if non_empty_cells >= 3:
                score += non_empty_cells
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
            clean_name = "serial number" if i == 0 else f"Column_{i+1}"
        else:
            clean_name = str(header).strip()
            clean_name = re.sub(r'[\[\]{}()<>\?\/\\|~`]', '', clean_name)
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
    Returns: (mapping_dict, unmapped_columns)
    """
    patterns = {
        r's\.?no\.?|sr\.?no\.?|sr|serial|id|#|no\.?': 'serial_number',
        r'name|item|product|description|description_&_specification|title': 'name',
        r'qty|quantity|amount|count|area|Area|number|estimated_total': 'quantity',
        r'price|rate|cost|unit_price|unit_rate': 'price',
        r'total|amount|sum|value': 'total',
        r'date|time|created|updated': 'date',
        r'email|phone|mobile|contact|address': 'contact',
        r'category|type|group|class|division': 'category',
        r'status|state|condition|stage': 'status',
        r'notes|remarks|comments|description|details': 'notes',
        r'location|place|area|zone|floor|room': 'location',
        r'unit|uom|measurement|size|dimension': 'unit'
    }
    mapping = {}
    unmapped = []
    for col in columns:
        col_lower = col.lower().strip()
        mapped = False
        for pattern, standard_name in patterns.items():
            if re.search(pattern, col_lower):
                mapping[col] = standard_name
                mapped = True
                break
        if not mapped:
            unmapped.append(col)
            mapping[col] = col
    return mapping, unmapped

def extract_images_from_excel(content: bytes) -> List[Dict]:
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        ws = wb.active
        images = []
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
            except Exception as img_e:
                print(f"Error processing image: {img_e}")
                continue
        return images
    except Exception as e:
        print(f"Error extracting images: {e}")
        return []

def extract_trade_names_from_excel(content: bytes) -> List[Dict]:
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        trade_names = []
        detected_headers, _ = detect_excel_headers(content)
        column_headers = set()
        if detected_headers:
            column_headers = {str(header).lower().strip() for header in detected_headers if header}
        trade_name_patterns = [
            r'\b[A-Z][a-zA-Z\s&]+(?:Systems?|Works?|Services?|Solutions?|Products?|Materials?)\b',
            r'\b[A-Z][a-zA-Z\s]+(?:Coving|Waterproofing|Plumbing|Electrical|HVAC|Painting|Flooring)\b',
            r'\b[A-Z][a-zA-Z0-9\s]+(?:MasterEmaco|MasterSeal|MBCC|BASF|Sika|Mapei|Fosroc)\b',
            r'\b[A-Z][a-zA-Z\s]+(?:Repair|Mortar|Membrane|Coating|Adhesive|Sealant)\b',
            r'\b[A-Z][a-zA-Z\s]+(?:of\s+[a-zA-Z\s]+)\b'
        ]
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            print(f"Scanning sheet: {sheet_name}")
            for merged_range in ws.merged_cells.ranges:
                cell_value = ws.cell(merged_range.min_row, merged_range.min_col).value
                if cell_value and isinstance(cell_value, str):
                    trade_name = str(cell_value).strip()
                    if (len(trade_name) > 3 and len(trade_name) < 100 and not trade_name.isdigit() and trade_name.lower() not in column_headers):
                        trade_names.append({
                            "trade_name": trade_name,
                            "sheet_name": sheet_name,
                            "start_row": merged_range.min_row,
                            "end_row": merged_range.max_row,
                            "start_col": merged_range.min_col,
                            "end_col": merged_range.max_col,
                            "source": "merged_cell"
                        })
                        print(f"Found trade name '{trade_name}' in merged cell in sheet '{sheet_name}'")
            description_columns = []
            for col in range(1, min(10, ws.max_column + 1)):
                long_text_count = 0
                for row in range(1, min(21, ws.max_row + 1)):
                    cell_value = ws.cell(row, col).value
                    if cell_value and isinstance(cell_value, str) and len(str(cell_value)) > 50:
                        long_text_count += 1
                if long_text_count > 10:
                    description_columns.append(col)
                    print(f"Identified column {col} as description column in sheet '{sheet_name}'")
            for col in description_columns:
                for row in range(1, min(101, ws.max_row + 1)):
                    cell_value = ws.cell(row, col).value
                    if cell_value and isinstance(cell_value, str):
                        description_text = str(cell_value)
                        for pattern in trade_name_patterns:
                            matches = re.finditer(pattern, description_text)
                            for match in matches:
                                trade_name = match.group().strip()
                                if (len(trade_name) > 5 and len(trade_name) < 100 and not trade_name.isdigit() and trade_name.lower() not in column_headers and not any(t['trade_name'] == trade_name for t in trade_names)):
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
    try:
        name_columns = [col for col in df.columns if 'name' in col.lower()]
        if not name_columns:
            print("No 'name' column found in DataFrame")
            return trade_names
        print(f"Found name columns: {name_columns}")
        for name_col in name_columns:
            unique_names = df[name_col].dropna().unique()
            for name_value in unique_names:
                if name_value and isinstance(name_value, str):
                    name_str = str(name_value).strip()
                    if (len(name_str) > 3 and len(name_str) < 100 and not name_str.isdigit() and not any(t['trade_name'] == name_str for t in trade_names)):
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
    try:
        trade_names = extract_trade_names_from_excel(content)
        print(f"Found trade names from merged cells and descriptions: {[t['trade_name'] for t in trade_names]}")
        df = read_excel_with_proper_headers(content, sheet_name)
        if df.empty:
            return df, trade_names
        trade_names = extract_trade_names_from_name_column(df, trade_names)
        print(f"Total trade names after name column extraction: {[t['trade_name'] for t in trade_names]}")
        df['trade_name'] = None
        detected_headers, header_row_idx = detect_excel_headers(content, sheet_name)
        for trade in trade_names:
            start_idx = max(0, trade['start_row'] - header_row_idx - 1)
            end_idx = trade['end_row'] - header_row_idx - 1
            print(f"Trade '{trade['trade_name']}' at Excel rows {trade['start_row']}-{trade['end_row']}, header_row_idx={header_row_idx}, DataFrame rows would be {start_idx}-{end_idx}")
            if trade['start_row'] <= header_row_idx + 1:
                df['trade_name'] = trade['trade_name']
                print(f"Trade name '{trade['trade_name']}' is in header area, assigned to ALL rows (0-{len(df)-1})")
            elif start_idx < len(df) and end_idx < len(df) and start_idx <= end_idx:
                df.loc[start_idx:end_idx, 'trade_name'] = trade['trade_name']
                print(f"Assigned trade name '{trade['trade_name']}' to rows {start_idx}-{end_idx}")
            else:
                print(f"Warning: Trade name '{trade['trade_name']}' at Excel rows {trade['start_row']}-{trade['end_row']} could not be assigned to DataFrame rows {start_idx}-{end_idx} (DataFrame has {len(df)} rows)")
        trade_name_counts = df['trade_name'].value_counts()
        print(f"Trade name distribution in DataFrame: {trade_name_counts.to_dict()}")
        if trade_names and df['trade_name'].isna().all():
            print(f"No trade names were assigned to any rows. Assigning first trade name '{trade_names[0]['trade_name']}' to all rows as fallback.")
            df['trade_name'] = trade_names[0]['trade_name']
        return df, trade_names
    except Exception as e:
        print(f"Error reading Excel with trade names: {e}")
        df = read_excel_with_proper_headers(content, sheet_name)
        return df, []

def read_excel_with_proper_headers(content, sheet_name: Optional[str] = None):
    try:
        detected_headers, header_row_idx = detect_excel_headers(content, sheet_name)
        if detected_headers:
            print(f"Detected headers at row {header_row_idx}: {detected_headers}")
            df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=header_row_idx, sheet_name=sheet_name)
            if isinstance(df, dict):
                first_sheet = list(df.keys())[0]
                df = df[first_sheet]
                print(f"Using sheet: {first_sheet}")
            if any('Unnamed' in str(col) for col in df.columns):
                if len(detected_headers) >= len(df.columns):
                    df.columns = detected_headers[:len(df.columns)]
                else:
                    extended_headers = detected_headers + [f"Column_{i}" for i in range(len(detected_headers) + 1, len(df.columns) + 1)]
                    df.columns = extended_headers[:len(df.columns)]
            df.columns = clean_column_names(df.columns)
            df = df.dropna(how='all').reset_index(drop=True)
            print(f"Final columns: {list(df.columns)}")
            return df
        print("Using fallback header detection...")
        df_no_header = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=None, sheet_name=sheet_name)
        if isinstance(df_no_header, dict):
            first_sheet = list(df_no_header.keys())[0]
            df_no_header = df_no_header[first_sheet]
            print(f"Using sheet: {first_sheet}")
        if df_no_header.empty:
            return df_no_header
        for row_idx in range(min(5, len(df_no_header))):
            potential_headers = df_no_header.iloc[row_idx].tolist()
            text_count = sum(1 for cell in potential_headers if cell is not None and isinstance(cell, str) and len(str(cell).strip()) > 0 and not str(cell).isdigit())
            if text_count >= len(potential_headers) * 0.6:
                df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=row_idx, sheet_name=sheet_name)
                if isinstance(df, dict):
                    first_sheet = list(df.keys())[0]
                    df = df[first_sheet]
                df.columns = clean_column_names(df.columns)
                df = df.dropna(how='all').reset_index(drop=True)
                print(f"Used row {row_idx} as headers: {list(df.columns)}")
                return df
        df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=0, sheet_name=sheet_name)
        if isinstance(df, dict):
            first_sheet = list(df.keys())[0]
            df = df[first_sheet]
        df.columns = [f"Column_{i+1}" for i in range(len(df.columns))]
        df = df.dropna(how='all').reset_index(drop=True)
        print(f"Used default column names: {list(df.columns)}")
        return df
    except Exception as e:
        print(f"Error in enhanced Excel reading: {e}")
        try:
            df = pd.read_excel(io.BytesIO(content), engine='openpyxl', sheet_name=sheet_name)
            if isinstance(df, dict):
                first_sheet = list(df.keys())[0]
                df = df[first_sheet]
            print(f"Using sheet: {first_sheet}")
            return df
        except Exception as fallback_error:
            print(f"Ultimate fallback also failed: {fallback_error}")
            return pd.DataFrame()

def download_file_from_url(url: str) -> tuple[bytes, str]:
    try:
        parsed_url = urlparse(url)
        if not parsed_url.scheme or not parsed_url.netloc:
            raise ValueError("Invalid URL format")
        response = requests.get(url, timeout=30, stream=True)
        response.raise_for_status()
        filename = None
        if 'content-disposition' in response.headers:
            content_disposition = response.headers['content-disposition']
            if 'filename=' in content_disposition:
                filename = content_disposition.split('filename=')[1].strip('"')
        if not filename:
            filename = parsed_url.path.split('/')[-1]
        if not filename or '.' not in filename:
            filename = "downloaded_file.xlsx"
        content = response.content
        if not content:
            raise ValueError("Downloaded file is empty")
        return content, filename
    except requests.exceptions.RequestException as e:
        raise HTTPException(
            status_code=400,
            detail=f"Failed to download file from URL: {str(e)}"
        )
    except Exception as e:
        raise HTTPException(
            status_code=400,
            detail=f"Error processing URL: {str(e)}"
        )

def process_excel_content(content: bytes, filename: str, vendor_name: str, columns_to_include: Optional[List[str]] = None, sheet_name: Optional[str] = None):
    try:
        if not filename.lower().endswith(('.xlsx', '.xls')):
            raise HTTPException(
                status_code=400,
                detail="Only Excel files (.xlsx, .xls) are allowed"
            )
        if not content:
            raise HTTPException(
                status_code=400,
                detail="File is empty"
            )
        try:
            print(f"Processing Excel file: {filename}")
            df, trade_names = read_excel_with_trade_names(content, sheet_name)
            if df.empty:
                raise HTTPException(
                    status_code=400,
                    detail="No data found in Excel file"
                )
        except Exception as e:
            print(f"Enhanced reading failed, trying fallback: {e}")
            try:
                df = pd.read_excel(io.BytesIO(content), engine='openpyxl', sheet_name=sheet_name)
                if isinstance(df, dict):
                    first_sheet = list(df.keys())[0]
                    df = df[first_sheet]
                trade_names = []
            except Exception:
                try:
                    df = pd.read_excel(io.BytesIO(content), engine='xlrd', sheet_name=sheet_name)
                    if isinstance(df, dict):
                        first_sheet = list(df.keys())[0]
                        df = df[first_sheet]
                    trade_names = []
                except Exception as fallback_error:
                    raise HTTPException(
                        status_code=400,
                        detail=f"Failed to read Excel file: {str(fallback_error)}"
                    )
        images = []
        if filename.lower().endswith('.xlsx'):
            try:
                images = extract_images_from_excel(content)
            except Exception as e:
                print(f"Image extraction failed: {e}")
        if columns_to_include:
            available_columns = df.columns.tolist()
            column_mapping, unmapped_columns = map_columns_to_standard(available_columns)
            matched_columns = []
            missing_columns = []
            for requested_col in columns_to_include:
                if requested_col in available_columns:
                    matched_columns.append(requested_col)
                else:
                    found_match = False
                    for actual_col, standard_col in column_mapping.items():
                        if standard_col == requested_col or actual_col.lower() == requested_col.lower():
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
                if 'trade_name' in df.columns and 'trade_name' not in matched_columns:
                    matched_columns.append('trade_name')
                df = df[matched_columns]
                rename_mapping = {}
                for col in matched_columns:
                    standard_name = column_mapping.get(col)
                    if standard_name:
                        rename_mapping[col] = standard_name
                if rename_mapping:
                    df = df.rename(columns=rename_mapping)
            else:
                raise HTTPException(
                    status_code=400,
                    detail=f"None of the requested columns {columns_to_include} were found in the file."
                )
        else:
            if 'trade_name' in df.columns:
                print(f"Trade name column found and will be included in all_records: {list(df.columns)}")
        try:
            all_df = df.replace({pd.NaT: None})
            all_records = json.loads(all_df.to_json(orient='records', date_format='iso'))
            print(f"Successfully converted DataFrame to JSON records. Trade name column present: {'trade_name' in df.columns}")
        except Exception as e:
            print(f"JSON conversion error: {e}")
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
        print(f"Successfully processed Excel file:")
        print(f"- Columns: {list(df.columns)}")
        print(f"- Record count: {len(df)}")
        print(f"- Trade names found: {[t['trade_name'] for t in trade_names]}")
        print(f"- Trade name in DataFrame columns: {'trade_name' in df.columns}")
        print(f"- Sample record: {all_records[0] if all_records else 'None'}")
        if all_records and 'trade_name' in all_records[0]:
            print(f"- Sample record trade_name: {all_records[0]['trade_name']}")
        if all_records:
            records_with_trade_names = sum(1 for record in all_records if 'trade_name' in record and record['trade_name'] is not None)
            print(f"- Records with trade names: {records_with_trade_names}/{len(all_records)}")
        unique_trade_names_in_records = set()
        for record in all_records:
            if 'trade_name' in record and record['trade_name'] is not None:
                unique_trade_names_in_records.add(record['trade_name'])
        print(f"- Unique trade names in all_records: {list(unique_trade_names_in_records)}")
        return {
            "status": "success",
            "vendor_name": vendor_name,
            "filename": filename,
            "columns": df.columns.tolist(),
            "record_count": len(df),
            "all_records": all_records,
            "images": images,
            "trade_names": trade_names,
            "trade_names_list": [t['trade_name'] for t in trade_names]
        }
    except HTTPException as he:
        raise he
    except Exception as e:
        print(f"Error processing file: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

def process_all_sheets_content(content: bytes, filename: str, columns_to_include: Optional[List[str]] = None):
    """
    Process all sheets from Excel content and return structured data for each sheet
    """
    try:
        if not filename.lower().endswith(('.xlsx', '.xls')):
            raise HTTPException(
                status_code=400,
                detail="Only Excel files (.xlsx, .xls) are allowed"
            )
        if not content:
            raise HTTPException(
                status_code=400,
                detail="File is empty"
            )
        print(f"Processing all sheets from Excel file: {filename}")
        all_sheets_data = read_all_sheets_with_vendor_names(content)
        if not all_sheets_data:
            raise HTTPException(
                status_code=400,
                detail="No data found in any sheet of the Excel file"
            )
        images = []
        if filename.lower().endswith('.xlsx'):
            try:
                images = extract_images_from_excel(content)
            except Exception as e:
                print(f"Image extraction failed: {e}")
        if columns_to_include:
            for sheet_data in all_sheets_data:
                df_columns = sheet_data["columns"]
                column_mapping, unmapped_columns = map_columns_to_standard(df_columns)
                matched_columns = []
                missing_columns = []
                for requested_col in columns_to_include:
                    if requested_col in df_columns:
                        matched_columns.append(requested_col)
                    else:
                        found_match = False
                        for actual_col, standard_col in column_mapping.items():
                            if standard_col == requested_col or actual_col.lower() == requested_col.lower():
                                matched_columns.append(actual_col)
                                found_match = True
                                break
                        if not found_match:
                            missing_columns.append(requested_col)
                if missing_columns:
                    print(f"Warning: The following requested columns were not found in sheet '{sheet_data['sheet_name']}': {missing_columns}")
                if matched_columns:
                    for required_col in ['trade_name', 'sheet_name']:
                        if required_col in df_columns and required_col not in matched_columns:
                            matched_columns.append(required_col)
                    filtered_records = []
                    for record in sheet_data["records"]:
                        filtered_record = {col: record.get(col) for col in matched_columns if col in record}
                        filtered_records.append(filtered_record)
                    sheet_data["records"] = filtered_records
                    sheet_data["columns"] = matched_columns
                    sheet_data["filtered_columns"] = matched_columns
                    sheet_data["missing_columns"] = missing_columns
        total_records = sum(sheet["record_count"] for sheet in all_sheets_data)
        total_sheets = len(all_sheets_data)
        all_trade_names = list(set(sheet["trade_name"] for sheet in all_sheets_data))
        all_records_combined = []
        column_renaming_map = {
            "Estimated Quantity": "quantity",
            "Actual Quantity": "quantity",
            "Estimated_Total": "total",
            "Actual_Total": "total",
            "Rate_Inr_": "rate",
            "Estimated_Area": "quantity"
        }
        for sheet_data in all_sheets_data:
            modified_records = []
            for record in sheet_data["records"]:
                new_record = {}
                for key, value in record.items():
                    if key in column_renaming_map:
                        new_key = column_renaming_map[key]
                        new_record[new_key] = value
                    else:
                        new_record[key] = value
                modified_records.append(new_record)
            all_records_combined.extend(modified_records)
        print(f"Successfully processed Excel file with all sheets:")
        print(f"- Total sheets: {total_sheets}")
        print(f"- Total records: {total_records}")
        print(f"- Trade names: {all_trade_names}")
        print(f"- Images found: {len(images)}")
        for sheet_data in all_sheets_data:
            print(f"- Sheet '{sheet_data['sheet_name']}': {sheet_data['record_count']} records, trade '{sheet_data['trade_name']}'")
        return {
            "status": "success",
            "filename": filename,
            "total_sheets": total_sheets,
            "total_records": total_records,
            "all_trade_names": all_trade_names,
            "data": all_records_combined,
            "images": images
        }
    except HTTPException as he:
        raise he
    except Exception as e:
        print(f"Error processing all sheets: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

def get_available_sheets(content: bytes) -> List[str]:
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        return wb.sheetnames
    except Exception as e:
        print(f"Error getting sheet names: {e}")
        return []

def extract_vendor_name_from_sheet(content: bytes, sheet_name: str) -> str:
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        ws = wb[sheet_name]
        vendor_name = None
        for merged_range in ws.merged_cells.ranges:
            cell_value = ws.cell(merged_range.min_row, merged_range.min_col).value
            if cell_value and isinstance(cell_value, str):
                text = str(cell_value).strip()
                if (len(text) > 3 and len(text) < 100 and not text.isdigit() and
                    any(word in text.lower() for word in ['ltd', 'inc', 'corp', 'company', 'solutions',
                                                          'services', 'systems', 'works', 'enterprises',
                                                          'waterproofing', 'plumbing', 'electrical', 'hvac',
                                                          'painting', 'flooring', 'civil', 'structural',
                                                          'mechanical', 'contractor', 'trading', 'construction'])):
                    vendor_name = text
                    print(f"Found vendor name '{vendor_name}' in merged cell in sheet '{sheet_name}'")
                    return vendor_name
        for merged_range in ws.merged_cells.ranges:
            cell_value = ws.cell(merged_range.min_row, merged_range.min_col).value
            if cell_value and isinstance(cell_value, str):
                text = str(cell_value).strip()
                if (len(text) > 3 and len(text) < 100 and not text.isdigit() and text[0].isupper() and
                    ' ' in text and not any(word in text.lower() for word in ['total', 'amount', 'quantity',
                                                                              'rate', 'price', 'description',
                                                                              'specification', 'unit', 'area',
                                                                              'floor', 'zone', 'sr', 'sub', 'trade'])):
                    vendor_name = text
                    print(f"Found potential vendor name '{vendor_name}' in merged cell in sheet '{sheet_name}'")
                    return vendor_name
        vendor_patterns = [
            r'vendor\s*name',
            r'company\s*name',
            r'supplier\s*name',
            r'contractor\s*name',
            r'firm\s*name',
            r'organization\s*name'
        ]
        for row in range(1, min(11, ws.max_row + 1)):
            for col in range(1, min(10, ws.max_column + 1)):
                cell_value = ws.cell(row, col).value
                if cell_value and isinstance(cell_value, str):
                    cell_text = str(cell_value).lower().strip()
                    for pattern in vendor_patterns:
                        if re.search(pattern, cell_text):
                            for adj_col in range(col + 1, min(col + 5, ws.max_column + 1)):
                                adj_value = ws.cell(row, adj_col).value
                                if adj_value and isinstance(adj_value, str) and len(str(adj_value).strip()) > 2:
                                    vendor_name = str(adj_value).strip()
                                    print(f"Found vendor name '{vendor_name}' in sheet '{sheet_name}' at row {row}, col {adj_col}")
                                    return vendor_name
        # Additional methods omitted for brevity and can be included similarly...
        if (len(sheet_name) > 3 and len(sheet_name) < 50 and not sheet_name.isdigit() and
            any(word in sheet_name.lower() for word in ['ltd', 'inc', 'corp', 'company', 'solutions',
                                                        'services', 'systems', 'waterproofing', 'plumbing',
                                                        'electrical', 'hvac', 'painting', 'flooring',
                                                        'civil', 'structural', 'mechanical', 'contractor',
                                                        'trading', 'construction'])):
            vendor_name = sheet_name
            print(f"Using sheet name '{sheet_name}' as vendor name (last resort)")
            return vendor_name
        print(f"No vendor name found in sheet '{sheet_name}', using sheet name as fallback")
        return sheet_name
    except Exception as e:
        print(f"Error extracting vendor name from sheet '{sheet_name}': {e}")
        return sheet_name

def read_all_sheets_with_vendor_names(content: bytes):
    try:
        wb = load_workbook(io.BytesIO(content), data_only=True)
        all_sheets_data = []
        for sheet_name in wb.sheetnames:
            print(f"Processing sheet: {sheet_name}")
            vendor_name = extract_vendor_name_from_sheet(content, sheet_name)
            df, trade_names = read_excel_with_trade_names(content, sheet_name)
            if not df.empty:
                df['trade_name'] = vendor_name
                df['sheet_name'] = sheet_name
                all_df = df.replace({pd.NaT: None})
                try:
                    records = json.loads(all_df.to_json(orient='records', date_format='iso'))
                except Exception as e:
                    print(f"JSON conversion error for sheet {sheet_name}: {e}")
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
    try:
        body = await request.json()
        file_url = body.get("file_url")
        if not file_url:
            raise HTTPException(
                status_code=400,
                detail="file_url is required in JSON body"
            )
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
        content = await file.read()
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
        if not sheet_name:
            print("No sheet_name specified, processing all sheets")
            return process_all_sheets_content(content, file.filename, columns_to_include)
        else:
            return process_excel_content(content, file.filename, vendor_name, columns_to_include, sheet_name)
    except HTTPException as he:
        raise he
    except Exception as e:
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
    allowed_fields = ["floor", "zone", "description", "specification", "brand", "unit", "quantity", "rate", "total"]
    standardized = {field: "NA" for field in allowed_fields}
    
    # Initialize numeric fields with 0
    numeric_fields = ["quantity", "rate", "total"]
    for field in numeric_fields:
        standardized[field] = 0
        
    def clean_description(desc):
        if not desc:
            return desc
        # Remove sheet name patterns like "- Sheet1" or "- Sheet1 - Sheet1"
        cleaned = re.sub(r'\s*-\s*Sheet\d+(?:\s*-\s*Sheet\d+)*\s*$', '', str(desc))
        return cleaned.strip()
    # Set default quantity to "0" instead of "NA"
    
    # Field mapping for common variations
    field_mappings = {
        'rate': ['rate', 'price', 'unit_price','UNIT PRICE','unit price', 'unit_rate', 'cost', 'rate_inr', 'rate_inr_', 'selling_price', 'selling_rate'],  # All price/rate terms map to rate
        'quantity': ['qty','area','Area','quantity', 'amount', 'count', 'number', 'estimated_quantity', 'actual_quantity', 'estimated_area'],
        'description': ['name', 'item', 'product', 'description', 'title', 'item_description', 'product_description'],
        'specification': ['spec', 'specification', 'details', 'technical_details'],
        'brand': ['brand', 'make', 'manufacturer', 'company'],
        'unit': ['unit', 'uom', 'measurement', 'units']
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
    columns: Optional[str] = Form(None),
):
    try:
        print(f"Downloading file from URL: {file_url}")
        content, filename = download_file_from_url(file_url)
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
        result = process_all_sheets_content(content, filename, columns_to_include)
        # Standardize all records in the result
        if result and "data" in result:
            standardized_records = [standardize_record_format(record) for record in result["data"]]
            result["data"] = standardized_records
        return result
    except HTTPException as he:
        raise he
    except Exception as e:
        print(f"Error processing all sheets from URL: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500,
            detail=f"Internal server error: {str(e)}"
        )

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
            if 'excel' in content_type or 'spreadsheet' in content_type or file_url.endswith(('.xlsx', '.xls')):
                return {"status": "success", "message": "URL is accessible and contains an Excel file"}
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
                    "tables_found": result["total_tables"],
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
                        "images": result.get("images", []),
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
                        "images": batch_result.get("images", []),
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
            "results": results
        }
    except Exception as e:
        raise HTTPException(
            status_code=500, detail=f"Error processing files: {str(e)}"
        )

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
