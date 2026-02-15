import pandas as pd
import re
import os
import glob

def is_item_id(val):
    """Checks if a value is an alphabetic item identifier."""
    if pd.isna(val) or val == "":
        return False
    s = str(val).strip()
    # Matches single or multiple letters/numbers optionally followed by . or )
    return bool(re.match(r'^[A-Za-z0-9]{1,3}[.)]?$', s))

def find_header_row(df):
    """Finds the row index of the header."""
    for r in range(min(100, len(df))):
        row_values = [str(val).lower() for val in df.iloc[r].tolist() if pd.notna(val)]
        row_str = " ".join(row_values)
        if ('description' in row_str or 'particular' in row_str) and \
           ('unit' in row_str or 'qty' in row_str or 'rate' in row_str or 'amount' in row_str):
            return r
    return None

def process_file(input_file):
    print(f"Processing file: {input_file}")
    file_rows = []

    # Use pandas with xlrd for .xls, openpyxl for .xlsx
    try:
        xls = pd.ExcelFile(input_file)
    except Exception as e:
        print(f"Error opening file {input_file}: {e}")
        return []

    for sheet_name in xls.sheet_names:
        print(f"  Scanning sheet: {sheet_name}")

        # Read raw to find header
        try:
            df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        except Exception as e:
            print(f"    Error reading sheet {sheet_name}: {e}")
            continue

        header_idx = find_header_row(df_raw)

        if header_idx is None:
            print(f"    Skipping {sheet_name}: No header found.")
            continue

        # Read with correct header
        df = pd.read_excel(xls, sheet_name=sheet_name, header=header_idx)

        # Normalize columns
        df.columns = [str(c).strip() for c in df.columns]
        cols = df.columns.tolist()

        # Map columns
        def get_col(keywords, default_idx):
            for i, col in enumerate(cols):
                if any(k in col.lower() for k in keywords):
                    return col
            if default_idx < len(cols): return cols[default_idx]
            return None

        col_map = {}
        col_map['id'] = get_col(['item', 'no', 'item id'], 0) # Changed 'code' to 'item id' to avoid conflict with project code
        col_map['desc'] = get_col(['description', 'particular'], 1)
        col_map['unit'] = get_col(['unit'], 2)
        col_map['qty'] = get_col(['qty', 'quantity'], 3)
        col_map['rate'] = get_col(['rate', 'price'], 4)
        col_map['amount'] = get_col(['amount', 'total'], 7)
        col_map['project_code'] = get_col(['project', 'projectcode'], 8)
        col_map['boq_category'] = get_col(['boq', 'boqcategory'], 9)
        
        print(f"    Detected Columns in DataFrame: {df.columns.tolist()}")
        print(f"    Mapped ProjectCode Col: '{col_map['project_code']}'")
        print(f"    Mapped BOQCategory Col: '{col_map['boq_category']}'")
        
        if col_map['project_code'] and col_map['project_code'] in df.columns:
             print(f"    ProjectCode sample: {df[col_map['project_code']].dropna().head(3).tolist()}")
        else:
             print("    WARNING: ProjectCode column NOT found or NOT mapped!")

        if col_map['boq_category'] and col_map['boq_category'] in df.columns:
             print(f"    BOQCategory sample: {df[col_map['boq_category']].dropna().head(3).tolist()}")
        else:
             print("    WARNING: BOQCategory column NOT found or NOT mapped!")

        current_subcategory = None
        current_note = None

        for idx, row in df.iterrows():
            item_id = row.get(col_map['id'])
            desc = row.get(col_map['desc'])
            unit = row.get(col_map['unit'])
            qty = row.get(col_map['qty'])
            rate = row.get(col_map['rate'])
            amount = row.get(col_map['amount'])
            
            # Use 'project_code' and 'boq_category' from the map, handling if they are None
            project_code = row.get(col_map['project_code']) if col_map.get('project_code') else None
            boq_category = row.get(col_map['boq_category']) if col_map.get('boq_category') else None

            desc_str = str(desc).strip() if pd.notna(desc) else ""

            def is_empty(v):
                return pd.isna(v) or str(v).strip() == ""

            data_is_empty = is_empty(unit) and is_empty(qty) and is_empty(rate) and is_empty(amount)
            item_id_is_empty = not is_item_id(item_id)

            if not item_id_is_empty:
                # Case 1: It is an Item (Has Item ID)
                file_rows.append({
                    'Source File': os.path.basename(input_file),
                    'Category': sheet_name,
                    'SubCategory': current_subcategory,
                    'Item': desc_str,
                    'Original ID': item_id,
                    'Unit': unit,
                    'Quantity': qty,
                    'Rate': rate,
                    'Amount': amount,
                    'Notes': current_note,
                    'ProjectCode': project_code,
                    'BOQCategory': boq_category
                })
                current_note = None # Reset note
            elif item_id_is_empty and data_is_empty and desc_str:
                # Case 2: Text Row
                text_len = len(desc_str)

                if text_len > 100:
                    # Treat as Note
                    if current_note:
                        current_note += " " + desc_str
                    else:
                        current_note = desc_str
                elif text_len < 100:
                    # Treat as SubCategory
                    current_subcategory = desc_str
                    current_note = None # Reset note

                    # Add SubCategory row itself
                    file_rows.append({
                        'Source File': os.path.basename(input_file),
                        'Category': sheet_name,
                        'SubCategory': current_subcategory,
                        'Item': None,
                        'Original ID': None,
                        'Unit': None,
                        'Quantity': None,
                        'Rate': None,
                        'Amount': None,
                        'Notes': None,
                        'ProjectCode': project_code,
                        'BOQCategory': boq_category
                    })
                else:
                    # Gap between 50 and 65. Defaulting to Note.
                    if current_note:
                        current_note += " " + desc_str
                    else:
                        current_note = desc_str

    return file_rows

def consolidate_all_files(directory, output_file):
    all_rows = []

    # Find all Excel files
    files = glob.glob(os.path.join(directory, "*.xls")) + glob.glob(os.path.join(directory, "*.xlsx"))

    # Filter out temp files and the output file itself
    files = [f for f in files if not os.path.basename(f).startswith('~') and
             'consolidated' not in os.path.basename(f).lower() and
             os.path.abspath(f) != os.path.abspath(output_file)]

    print(f"Found {len(files)} files to process: {[os.path.basename(f) for f in files]}")

    for file_path in files:
        rows = process_file(file_path)
        all_rows.extend(rows)

    # Save Output
    if all_rows:
        out_df = pd.DataFrame(all_rows, columns=[
            'Source File', 'Category', 'SubCategory', 'Item', 'Original ID', 'Unit', 'Quantity', 'Rate', 'Amount', 'Notes', 'ProjectCode', 'BOQCategory'
        ])
        out_df.to_excel(output_file, index=False)
        print(f"Consolidated file saved to: {output_file}")
    else:
        print("No data found to consolidate.")

import sys

if __name__ == "__main__":
    # Current directory
    current_dir = os.getcwd()
    
    if len(sys.argv) > 1:
        output_filename = sys.argv[1]
    else:
        output_filename = os.path.join(current_dir, 'Consolidated_All_Files.xlsx')
        
    consolidate_all_files(current_dir, output_filename)
