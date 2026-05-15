# Excel Upload API - All Sheets Processing

This enhanced version of the Excel Upload API now supports processing all sheets from Excel files and automatically extracting trade names from each sheet.

## New Features

### 1. All Sheets Processing
- Process all sheets in an Excel file at once
- Automatically extract trade names from each sheet
- Combine data from all sheets into a unified response

### 2. Automatic Trade Name Extraction
The API now automatically extracts trade names from each sheet using multiple methods:

1. **Pattern Matching**: Looks for cells containing trade-related keywords like "vendor name", "company name", "supplier name", etc.
2. **Merged Cells**: Searches merged cells for company-like names
3. **Company Patterns**: Identifies text that looks like company names (contains words like "Ltd", "Inc", "Corp", "Solutions", "Services", etc.)
4. **Sheet Name Fallback**: Uses the sheet name as trade name if it looks like a company name

### 3. Enhanced Data Structure
Each sheet's data includes:
- `sheet_name`: Name of the sheet
- `trade_name`: Extracted trade name
- `records`: All data records from the sheet
- `trade_names`: Trade names found in the sheet
- `columns`: Column names in the sheet

## New Endpoints

### 1. Upload All Sheets from URL
```
POST /upload-all-sheets-from-url/
```
- Process Excel file from URL and extract all sheets
- Parameters:
  - `file_url`: URL of the Excel file
  - `columns` (optional): JSON array of column names to include

## Enhanced Existing Endpoints

The existing endpoints now support all-sheets processing when no `sheet_name` is specified:

### Modified Endpoints
- `/upload/` - Now processes all sheets if no `sheet_name` is provided

## Usage Examples

### 1. Process All Sheets from URL
```bash
curl -X POST "http://localhost:8000/upload-all-sheets-from-url/" \
  -F "file_url=https://example.com/file.xlsx" \
  -F 'columns=["serial_number", "name", "quantity", "price"]'
```

## Response Format

### All Sheets Processing Response
```json
{
  "status": "success",
  "filename": "file.xlsx",
  "total_sheets": 3,
  "total_records": 150,
  "all_trade_names": ["Company A", "Company B", "Company C"],
  "sheets_data": [
    {
      "sheet_name": "Sheet1",
      "trade_name": "Company A",
      "columns": ["serial_number", "name", "quantity", "price", "trade_name", "sheet_name"],
      "record_count": 50,
      "records": [...],
      "trade_names": ["Trade1", "Trade2"],
      "trade_names_list": ["Trade1", "Trade2"]
    },
    {
      "sheet_name": "Sheet2", 
      "trade_name": "Company B",
      "columns": ["serial_number", "name", "quantity", "price", "trade_name", "sheet_name"],
      "record_count": 50,
      "records": [...],
      "trade_names": ["Trade3"],
      "trade_names_list": ["Trade3"]
    }
  ],
  "all_records_combined": [...],
  "images": [...]
}
```

## Backward Compatibility

All existing functionality remains unchanged:
- Specifying a `sheet_name` parameter still processes only that sheet
- The `vendor_name` parameter is still used when processing single sheets
- All existing endpoints continue to work as before

## Trade Name Extraction Logic

The API uses the following priority order to extract trade names:

1. **Pattern Matching**: Searches for cells containing trade-related keywords and extracts the adjacent cell value
2. **Merged Cells**: Looks for company-like names in merged cells
3. **Company Patterns**: Identifies text that matches company name patterns
4. **Sheet Name**: Uses the sheet name if it looks like a company name
5. **Fallback**: Uses the sheet name as the trade name

## Testing

Use the provided test script to verify the functionality:

```bash
python test_all_sheets.py
```

Make sure to replace the example URLs with actual Excel file URLs for testing.

## Benefits

1. **Automated Processing**: No need to manually specify trade names for each sheet
2. **Complete Data**: Get all data from all sheets in one request
3. **Trade Intelligence**: Smart extraction of trade names from sheet content
4. **Flexible**: Can still process single sheets when needed
5. **Backward Compatible**: Existing code continues to work unchanged 