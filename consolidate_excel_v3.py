import pandas as pd
import re
import os

def is_item_id(val):
    """Checks if a value is an alphabetic item identifier."""
    if pd.isna(val) or val == "":
        return False
    s = str(val).strip()
    # Matches single or multiple letters/numbers optionally followed by . or )
    return bool(re.match(r'^[A-Za-z0-9]{1,3}[.)]?$', s))

def find_header_row(df):
    """Finds the row index of the header."""
    for r in range(min(50, len(df))):
        row_values = [str(val).lower() for val in df.iloc[r].tolist() if pd.notna(val)]
        row_str = " ".join(row_values)
        if ('description' in row_str or 'particular' in row_str) and \
           ('unit' in row_str or 'qty' in row_str or 'rate' in row_str or 'amount' in row_str):
            return r
    return None

def consolidate_excel(input_file, output_file):
    print(f"Processing file: {input_file}")
    
    # Use pandas with xlrd for .xls
    try:
        xls = pd.ExcelFile(input_file)
    except Exception as e:
        print(f"Error opening file: {e}")
        return

    output_rows = []

    for sheet_name in xls.sheet_names:
        print(f"  Scanning sheet: {sheet_name}")
        
        # Read raw to find header
        df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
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
        col_map = {}
        def get_col(keywords, default_idx):
            for i, col in enumerate(cols):
                if any(k in col.lower() for k in keywords):
                    return col
            if default_idx < len(cols): return cols[default_idx]
            return None

        col_map['id'] = get_col(['item', 'no', 'code'], 0)
        col_map['desc'] = get_col(['description', 'particular'], 1)
        col_map['unit'] = get_col(['unit'], 2)
        col_map['qty'] = get_col(['qty', 'quantity'], 3)
        col_map['rate'] = get_col(['rate', 'price'], 4)
        col_map['amount'] = get_col(['amount', 'total'], 7)
        
        current_subcategory = None
        current_note = None
        
        for idx, row in df.iterrows():
            item_id = row.get(col_map['id'])
            desc = row.get(col_map['desc'])
            unit = row.get(col_map['unit'])
            qty = row.get(col_map['qty'])
            rate = row.get(col_map['rate'])
            amount = row.get(col_map['amount'])
            
            desc_str = str(desc).strip() if pd.notna(desc) else ""
            
            # Check if Data columns are empty (null or empty string)
            # We consider 0 as data, so we check strictly for None/NaN/Empty
            def is_empty(v):
                return pd.isna(v) or str(v).strip() == ""
            
            data_is_empty = is_empty(unit) and is_empty(qty) and is_empty(rate) and is_empty(amount)
            item_id_is_empty = not is_item_id(item_id)
            
            if not item_id_is_empty:
                # Case 1: It is an Item (Has Item ID)
                output_rows.append({
                    'Category': sheet_name,
                    'SubCategory': current_subcategory,
                    'Item': desc_str,
                    'Original ID': item_id,
                    'Unit': unit,
                    'Quantity': qty,
                    'Rate': rate,
                    'Amount': amount,
                    'Notes': current_note
                })
                current_note = None # Reset note so it doesn't repeat for subsequent items
            elif item_id_is_empty and data_is_empty and desc_str:
                # Case 2: Text Row (No ID, No Data, Has Description)
                text_len = len(desc_str)
                
                if text_len > 65:
                    # Treat as Note
                    if current_note:
                        current_note += " " + desc_str
                    else:
                        current_note = desc_str
                elif text_len < 50:
                    # Treat as SubCategory
                    current_subcategory = desc_str
                    current_note = None # Reset note for new group
                    
                    # Add SubCategory row itself
                    output_rows.append({
                        'Category': sheet_name,
                        'SubCategory': current_subcategory,
                        'Item': None,
                        'Original ID': None,
                        'Unit': None,
                        'Quantity': None,
                        'Rate': None,
                        'Amount': None,
                        'Notes': None
                    })
                else:
                    # Gap between 50 and 65. 
                    # Defaulting to Note.
                    if current_note:
                        current_note += " " + desc_str
                    else:
                        current_note = desc_str

    # Save Output
    out_df = pd.DataFrame(output_rows, columns=[
        'Category', 'SubCategory', 'Item', 'Original ID', 'Unit', 'Quantity', 'Rate', 'Amount', 'Notes'
    ])
    
    out_df.to_excel(output_file, index=False)
    print(f"Consolidated file saved to: {output_file}")

import sys

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python consolidate_excel_v3.py <input_file> [output_file]")
    else:
        input_file = sys.argv[1]
        if len(sys.argv) > 2:
            output_file = sys.argv[2]
        else:
            base_name = os.path.splitext(input_file)[0]
            output_file = f"{base_name}_consolidated.xlsx"
            
        if os.path.exists(input_file):
            consolidate_excel(input_file, output_file)
        else:
            print(f"File not found: {input_file}")
