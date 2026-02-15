import pandas as pd
import sys
import os

def inspect_file(file_path):
    try:
        # Read the first sheet to understand structure
        xls = pd.ExcelFile(file_path)
        print(f"Sheet names: {xls.sheet_names}")
        
        # Read first sheet
        df = pd.read_excel(xls, sheet_name=0)
        print("\nFirst Sheet Columns:")
        print(df.columns.tolist())
        print("\nFirst 10 rows of data:")
        print(df.head(10))
        
        # Check another sheet if available to see if structure is consistent
        if len(xls.sheet_names) > 1:
            df2 = pd.read_excel(xls, sheet_name=1)
            print("\nSecond Sheet Columns:")
            print(df2.columns.tolist())
            print("\nSecond Sheet First 5 rows:")
            print(df2.head(5))
            
    except Exception as e:
        print(f"Error reading file: {e}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python inspect_excel.py <excel_file_path>")
        sys.exit(1)
        
    file_path = sys.argv[1]
    
    if os.path.exists(file_path):
        inspect_file(file_path)
    else:
        print(f"File not found: {file_path}")
