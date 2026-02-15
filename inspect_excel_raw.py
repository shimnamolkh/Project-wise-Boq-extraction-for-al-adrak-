import pandas as pd
import sys
import os

def inspect_raw(file_path):
    try:
        xls = pd.ExcelFile(file_path)
        
        # Inspect the second sheet (index 1) as the first one 'FLY' is likely a cover
        sheet_name = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
        print(f"Inspecting Sheet: {sheet_name}")
        
        # Read without header to see the grid
        df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        
        print("\nFirst 20 rows of raw data:")
        print(df.head(20))
        
    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python inspect_excel_raw.py <excel_file_path>")
        sys.exit(1)
        
    file_path = sys.argv[1]
    
    if os.path.exists(file_path):
        inspect_raw(file_path)
    else:
        print(f"File not found: {file_path}")
