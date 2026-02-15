import pandas as pd

import sys
import os

def find_header_and_preview(file_path):
    try:
        xls = pd.ExcelFile(file_path)
        # We'll check all sheets to be safe, or just the relevant ones
        for sheet_name in xls.sheet_names:
            print(f"--- Analyzing Sheet: {sheet_name} ---")
            df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            
            header_row_idx = None
            
            # Search for a row that looks like a header
            for i in range(min(50, len(df))): # Check first 50 rows
                row_values = [str(val).lower() for val in df.iloc[i].tolist() if pd.notna(val)]
                row_str = " ".join(row_values)
                
                # Criteria: must have 'description' or 'particulars' AND 'unit' or 'qty' or 'rate'
                if ('description' in row_str or 'particular' in row_str) and \
                   ('unit' in row_str or 'qty' in row_str or 'quantity' in row_str or 'rate' in row_str or 'amount' in row_str):
                    header_row_idx = i
                    print(f"Found potential header at row {i}: {df.iloc[i].tolist()}")
                    break
            
            if header_row_idx is not None:
                # Reload with correct header
                df_clean = pd.read_excel(xls, sheet_name=sheet_name, header=header_row_idx)
                print("Columns found:", df_clean.columns.tolist())
                print("First 5 rows of data:")
                print(df_clean.head(5))
            else:
                print("Could not identify a standard header row in first 50 rows.")
            print("\n")
            
    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python find_header.py <excel_file_path>")
        sys.exit(1)
        
    file_path = sys.argv[1]
    
    if os.path.exists(file_path):
        find_header_and_preview(file_path)
    else:
        print(f"File not found: {file_path}")
