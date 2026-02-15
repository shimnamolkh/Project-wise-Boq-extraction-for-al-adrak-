import pandas as pd
import os
import re

def get_col(cols, keywords, default_idx):
    for i, col in enumerate(cols):
        if any(k in str(col).lower() for k in keywords):
            return col
    if default_idx < len(cols): return cols[default_idx]
    return None

import sys

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python debug_extraction_v2.py <excel_file_path>")
        sys.exit(1)

    test_file = sys.argv[1]

    if os.path.exists(test_file):
        xls = pd.ExcelFile(test_file)
        for sheet_name in xls.sheet_names:
            print(f"\n--- Sheet: {sheet_name} ---")
            try:
                df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
            except Exception as e:
                print(f"Error reading sheet {sheet_name}: {e}")
                continue
            
            # Find header
            header_idx = None
            for r in range(min(20, len(df_raw))):
                row_values = [str(val).lower() for val in df_raw.iloc[r].tolist() if pd.notna(val)]
                row_str = " ".join(row_values)
                if ('description' in row_str or 'particular' in row_str) and \
                   ('unit' in row_str or 'qty' in row_str or 'rate' in row_str or 'amount' in row_str):
                    header_idx = r
                    break
            
            if header_idx is not None:
                print(f"Header found at row index: {header_idx}")
                df = pd.read_excel(xls, sheet_name=sheet_name, header=header_idx)
                df.columns = [str(c).strip() for c in df.columns]
                cols = df.columns.tolist()
                print(f"Detected Columns: {cols}")
                
                pc_col = get_col(cols, ['project', 'projectcode'], 8)
                bc_col = get_col(cols, ['boq', 'boqcategory'], 9)
                print(f"Mapped ProjectCode Col: '{pc_col}'")
                print(f"Mapped BOQCategory Col: '{bc_col}'")
                
                if pc_col and pc_col in df.columns:
                    print(f"Sample ProjectCode data (first 5 non-null):")
                    print(df[pc_col].dropna().head().to_string())
                else:
                    print(f"ProjectCode column '{pc_col}' not found in DataFrame.")

                if bc_col and bc_col in df.columns:
                    print(f"Sample BOQCategory data (first 5 non-null):")
                    print(df[bc_col].dropna().head().to_string())
                else:
                    print(f"BOQCategory column '{bc_col}' not found in DataFrame.")
            else:
                print("Header not found in this sheet.")
    else:
        print(f"File not found: {test_file}")
