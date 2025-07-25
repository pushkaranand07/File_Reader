from fastapi import FastAPI, UploadFile, File, Form, HTTPException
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
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, TwoCellAnchor
from datetime import datetime, date

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Ignore openpyxl warnings about workbook protection
warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

def detect_excel_headers(content):
    """
    Enhanced function to detect proper headers in Excel file
    """
    try:
        # Load workbook to analyze structure
        wb = load_workbook(io.BytesIO(content), data_only=True)
        ws = wb.active
        
        # Get all rows with data
        data_rows = []
        for row in ws.iter_rows(values_only=True, max_row=20):  # Check first 20 rows
            if any(cell for cell in row if cell is not None and str(cell).strip()):
                data_rows.append([str(cell).strip() if cell is not None else "" for cell in row])
        
        if not data_rows:
            return None, 0
        
        # Look for header row patterns
        header_patterns = [
            r'^s\.?no\.?', r'^sr\.?no\.?', r'^serial', r'^name', r'^item', 
            r'^product', r'^description', r'^qty', r'^quantity', r'^price', 
            r'^rate', r'^amount', r'^total', r'^email', r'^phone', r'^address',
            r'^#', r'^no\.?'  # ADDED PATTERN FOR "#"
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
                    
                    # Check if cell matches header patterns
                    for pattern in header_patterns:
                        if re.match(pattern, cell_lower):
                            score += 2
                            break
                    
                    # Additional scoring for common header characteristics
                    if len(cell) < 50 and not cell.isdigit():  # Headers are usually short and not numbers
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

def read_excel_with_proper_headers(content):
    """
    Read Excel file with enhanced header detection
    """
    try:
        # Step 1: Detect header row
        detected_headers, header_row_idx = detect_excel_headers(content)
        
        if detected_headers:
            print(f"Detected headers at row {header_row_idx}: {detected_headers}")
            
            # Step 2: Read Excel starting from the detected header row
            df = pd.read_excel(
                io.BytesIO(content), 
                engine='openpyxl',
                header=header_row_idx,  # Use detected header row
                skiprows=None
            )
            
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
        df_no_header = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=None)
        
        if df_no_header.empty:
            return df_no_header
        
        # Look for the best row to use as headers
        for row_idx in range(min(5, len(df_no_header))):
            potential_headers = df_no_header.iloc[row_idx].tolist()
            
            # Check if this row looks like headers
            text_count = sum(1 for cell in potential_headers 
                           if cell is not None and isinstance(cell, str) and len(str(cell).strip()) > 0 and not str(cell).isdigit())
            
            if text_count >= len(potential_headers) * 0.6:  # At least 60% text cells
                # Use this row as headers
                df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=row_idx)
                df.columns = clean_column_names(df.columns)
                df = df.dropna(how='all').reset_index(drop=True)
                print(f"Used row {row_idx} as headers: {list(df.columns)}")
                return df
        
        # Final fallback: create default column names
        df = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=0)
        df.columns = [f"Column_{i+1}" for i in range(len(df.columns))]
        df = df.dropna(how='all').reset_index(drop=True)
        print(f"Used default column names: {list(df.columns)}")
        return df
        
    except Exception as e:
        print(f"Error in enhanced Excel reading: {e}")
        # Ultimate fallback
        df = pd.read_excel(io.BytesIO(content), engine='openpyxl')
        return df

@app.post("/upload/")
async def upload_excel(
    vendor_name: str = Form(...),
    file: UploadFile = File(...),
):
    try:
        # Validate file extension first
        if not file.filename.lower().endswith(('.xlsx', '.xls')):
            raise HTTPException(
                status_code=400,
                detail="Only Excel files (.xlsx, .xls) are allowed"
            )

        # Read file content
        content = await file.read()
        
        # Validate file content
        if not content:
            raise HTTPException(
                status_code=400,
                detail="Uploaded file is empty"
            )

        # Enhanced Excel reading with proper header detection
        try:
            print(f"Processing Excel file: {file.filename}")
            df = read_excel_with_proper_headers(content)
            
            if df.empty:
                raise HTTPException(
                    status_code=400,
                    detail="No data found in Excel file"
                )
                
        except Exception as e:
            print(f"Enhanced reading failed, trying fallback: {e}")
            # Fallback to original method
            try:
                df = pd.read_excel(io.BytesIO(content), engine='openpyxl')
            except Exception:
                try:
                    df = pd.read_excel(io.BytesIO(content), engine='xlrd')
                except Exception as fallback_error:
                    raise HTTPException(
                        status_code=400,
                        detail=f"Failed to read Excel file: {str(fallback_error)}"
                    )

        # Always extract images from .xlsx files
        images = []
        if file.filename.lower().endswith('.xlsx'):
            try:
                images = extract_images_from_excel(content)
            except Exception as e:
                print(f"Image extraction failed: {e}")

        # Convert DataFrame to JSON-serializable format
        try:
            # Convert sample records safely
            sample_df = df.head(5).replace({pd.NaT: None})
            sample_records = json.loads(
                sample_df.to_json(orient='records', date_format='iso')
            )
        except Exception as e:
            print(f"JSON conversion error: {e}")
            # Manual conversion fallback
            sample_records = []
            for _, row in df.head(5).iterrows():
                record = {}
                for col, value in row.items():
                    if pd.isna(value):
                        record[col] = None
                    elif isinstance(value, (datetime, date)):
                        record[col] = value.isoformat()
                    else:
                        record[col] = value
                sample_records.append(record)

        # Log the results
        print(f"Successfully processed Excel file:")
        print(f"- Columns: {list(df.columns)}")
        print(f"- Record count: {len(df)}")
        print(f"- Sample record: {sample_records[0] if sample_records else 'None'}")
        
        return {
            "status": "success",
            "vendor_name": vendor_name,
            "filename": file.filename,
            "columns": df.columns.tolist(),
            "record_count": len(df),
            "sample_records": sample_records,
            "images": images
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

# Add a test endpoint to check if server is running
@app.get("/")
async def root():
    return {"message": "Excel Upload API is running", "status": "healthy"}

# Add an endpoint to test header detection on uploaded file
@app.post("/test-headers/")
async def test_headers(file: UploadFile = File(...)):
    try:
        content = await file.read()
        detected_headers, header_row = detect_excel_headers(content)
        
        return {
            "detected_headers": detected_headers,
            "header_row_index": header_row,
            "filename": file.filename
        }
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))