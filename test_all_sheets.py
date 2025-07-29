#!/usr/bin/env python3
"""
Test script to demonstrate the new all-sheets functionality
"""

import requests
import json

# API base URL
BASE_URL = "http://localhost:8000"

def test_upload_all_sheets():
    """Test uploading a file and processing all sheets"""
    print("=== Testing Upload All Sheets ===")
    
    # Test with a sample Excel file URL (replace with actual URL)
    test_url = "https://example.com/sample.xlsx"  # Replace with actual URL
    
    # Test the new endpoint
    url = f"{BASE_URL}/upload-all-sheets-from-url-json/"
    payload = {
        "file_url": test_url,
        "columns": ["serial_number", "name", "quantity", "price", "total"]
    }
    
    try:
        response = requests.post(url, json=payload)
        if response.status_code == 200:
            result = response.json()
            print("✅ Success! All sheets processed")
            print(f"Total sheets: {result.get('total_sheets')}")
            print(f"Total records: {result.get('total_records')}")
            print(f"Trade names: {result.get('all_trade_names')}")
            
            # Show details for each sheet
            for sheet_data in result.get('sheets_data', []):
                print(f"\nSheet: {sheet_data['sheet_name']}")
                print(f"  Trade: {sheet_data['trade_name']}")
                print(f"  Records: {sheet_data['record_count']}")
                print(f"  Trade names: {sheet_data['trade_names_list']}")
        else:
            print(f"❌ Error: {response.status_code}")
            print(response.text)
    except Exception as e:
        print(f"❌ Exception: {e}")

def test_analyze_vendor_names():
    """Test analyzing trade names across all sheets"""
    print("\n=== Testing Analyze Trade Names ===")
    
    # Test with a sample Excel file URL (replace with actual URL)
    test_url = "https://example.com/sample.xlsx"  # Replace with actual URL
    
    url = f"{BASE_URL}/analyze-vendor-names/"
    payload = {
        "file_url": test_url
    }
    
    try:
        response = requests.post(url, json=payload)
        if response.status_code == 200:
            result = response.json()
            print("✅ Success! Trade names analyzed")
            print(f"Unique trades: {result.get('unique_trade_names')}")
            print(f"Total sheets: {result.get('total_sheets')}")
            
            # Show trade groups
            for trade, sheets in result.get('trade_groups', {}).items():
                print(f"\nTrade: {trade}")
                for sheet in sheets:
                    print(f"  Sheet: {sheet['sheet_name']} ({sheet['record_count']} records)")
        else:
            print(f"❌ Error: {response.status_code}")
            print(response.text)
    except Exception as e:
        print(f"❌ Exception: {e}")

def test_backward_compatibility():
    """Test that existing endpoints still work with sheet_name parameter"""
    print("\n=== Testing Backward Compatibility ===")
    
    # Test with a sample Excel file URL (replace with actual URL)
    test_url = "https://example.com/sample.xlsx"  # Replace with actual URL
    
    url = f"{BASE_URL}/upload-from-url-json/"
    payload = {
        "file_url": test_url,
        "vendor_name": "Test Vendor",
        "sheet_name": "Sheet1",  # Specify a sheet name
        "columns": ["serial_number", "name", "quantity"]
    }
    
    try:
        response = requests.post(url, json=payload)
        if response.status_code == 200:
            result = response.json()
            print("✅ Success! Single sheet processed (backward compatibility)")
            print(f"Vendor: {result.get('vendor_name')}")
            print(f"Records: {result.get('record_count')}")
        else:
            print(f"❌ Error: {response.status_code}")
            print(response.text)
    except Exception as e:
        print(f"❌ Exception: {e}")

def test_api_info():
    """Test the root endpoint to see API information"""
    print("\n=== Testing API Info ===")
    
    try:
        response = requests.get(f"{BASE_URL}/")
        if response.status_code == 200:
            result = response.json()
            print("✅ API is running")
            print(f"Status: {result.get('status')}")
            print("Features:")
            for feature, description in result.get('features', {}).items():
                print(f"  - {feature}: {description}")
            print("Endpoints:")
            for endpoint, description in result.get('endpoints', {}).items():
                print(f"  - {endpoint}: {description}")
        else:
            print(f"❌ Error: {response.status_code}")
    except Exception as e:
        print(f"❌ Exception: {e}")

if __name__ == "__main__":
    print("Testing Excel Upload API - All Sheets Functionality")
    print("=" * 60)
    
    # Test API info first
    test_api_info()
    
    # Test new functionality
    test_upload_all_sheets()
    test_analyze_vendor_names()
    test_backward_compatibility()
    
    print("\n" + "=" * 60)
    print("Testing completed!")
    print("\nTo use the new functionality:")
    print("1. Upload a file without specifying sheet_name to process all sheets")
    print("2. Use /upload-all-sheets/ endpoints for explicit all-sheets processing")
    print("3. Use /analyze-vendor-names/ to analyze vendor names across all sheets")
    print("4. Existing endpoints still work with sheet_name parameter for backward compatibility") 