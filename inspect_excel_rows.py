import pandas as pd
import sys
import os

def inspect_rows(file_path):
    try:
        xls = pd.ExcelFile(file_path)
        sheet_name = xls.sheet_names[1] if len(xls.sheet_names) > 1 else xls.sheet_names[0]
        
        df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        
        print(f"Sheet: {sheet_name}")
        print("Rows 0-29:")
        for i in range(30):
            if i < len(df):
                # Print row index and values, filtering out NaNs for clarity
                row_vals = [str(x) for x in df.iloc[i].tolist() if pd.notna(x)]
                print(f"Row {i}: {row_vals}")

    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python inspect_excel_rows.py <excel_file_path>")
        sys.exit(1)
        
    file_path = sys.argv[1]
    
    if os.path.exists(file_path):
        inspect_rows(file_path)
    else:
        print(f"File not found: {file_path}")
