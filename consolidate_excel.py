import pandas as pd
import re
import os

def is_item_id(val):
    """
    Checks if a value is an alphabetic item identifier (e.g., A, B, A., A)).
    """
    if pd.isna(val):
        return False
    s = str(val).strip()
    # Matches single or multiple letters optionally followed by . or )
    # Also allowing for simple numbers if that's how they are, but user said "alphabetic"
    # We will be flexible: 1-3 chars, letters or roman numerals
    return bool(re.match(r'^[A-Za-z0-9]{1,3}[.)]?$', s))

def find_header_row(df):
    """Finds the index of the header row based on keywords."""
    for i in range(min(50, len(df))):
        row_values = [str(val).lower() for val in df.iloc[i].tolist() if pd.notna(val)]
        row_str = " ".join(row_values)
        if ('description' in row_str or 'particular' in row_str) and \
           ('unit' in row_str or 'qty' in row_str or 'rate' in row_str or 'amount' in row_str):
            return i
    return None

def consolidate_excel(input_file, output_file):
    xls = pd.ExcelFile(input_file)
    output_rows = []
    
    print(f"Processing file: {input_file}")
    
    for sheet_name in xls.sheet_names:
        print(f"  Scanning sheet: {sheet_name}")
        # Read raw first to find header
        df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
        
        header_idx = find_header_row(df_raw)
        if header_idx is None:
            print(f"    Skipping sheet '{sheet_name}': No valid header found.")
            continue
            
        # Read with correct header
        df = pd.read_excel(xls, sheet_name=sheet_name, header=header_idx)
        
        # Normalize columns
        df.columns = [str(c).strip() for c in df.columns]
        cols = df.columns.tolist()
        
        # Map columns
        col_map = {}
        def get_col_by_keyword(keywords, default_idx=None):
            for i, col in enumerate(cols):
                c_lower = col.lower()
                if any(k in c_lower for k in keywords):
                    return col
            if default_idx is not None and default_idx < len(cols):
                return cols[default_idx]
            return None

        # Based on inspection: ['Item', 'Description', 'Unit', 'Qty', 'Rate', ..., 'Amount']
        col_map['id'] = get_col_by_keyword(['item', 'no', 'code'], 0)
        col_map['desc'] = get_col_by_keyword(['description', 'particular'], 1)
        col_map['unit'] = get_col_by_keyword(['unit'], 2)
        col_map['qty'] = get_col_by_keyword(['qty', 'quantity'], 3)
        col_map['rate'] = get_col_by_keyword(['rate', 'price'], 4)
        col_map['amount'] = get_col_by_keyword(['amount', 'total'], 7) # Default to 7 based on inspection
        
        print(f"    Mapped columns: {col_map}")

        current_subcategory = None
        current_note = None
        
        for idx, row in df.iterrows():
            item_id = row.get(col_map['id'])
            desc = row.get(col_map['desc'])
            unit = row.get(col_map['unit'])
            qty = row.get(col_map['qty'])
            rate = row.get(col_map['rate'])
            amount = row.get(col_map['amount'])
            
            # Clean up description
            if pd.isna(desc):
                desc_str = ""
            else:
                desc_str = str(desc).strip()
            
            # Check if row has data (Unit, Qty, Rate, Amount)
            # This helps distinguish headers/notes from items that might be missing an ID
            has_data = any(pd.notna(x) and str(x).strip() != "" for x in [unit, qty, rate, amount])

            if is_item_id(item_id):
                # It is an Item
                new_row = {
                    'Category': sheet_name,
                    'SubCategory': current_subcategory,
                    'Item': desc_str,
                    'Original ID': item_id,
                    'Unit': unit,
                    'Quantity': qty,
                    'Rate': rate,
                    'Amount': amount,
                    'Notes': current_note # Attach the captured note
                }
                output_rows.append(new_row)
            elif desc_str and not has_data:
                # It's a header, subcategory, or note
                # Heuristic based on user input:
                # SubCategory: "word or 2 word" (short)
                # Note: "long sentence"
                
                # Clean up special chars for word counting
                clean_text = re.sub(r'[^\w\s]', '', desc_str)
                word_count = len(clean_text.split())
                
                # Threshold: User said "word or 2 word". 
                # We'll use <= 4 to cover "Sub Structure Works" etc.
                if word_count <= 4:
                    # Treat as SubCategory
                    current_subcategory = desc_str
                    current_note = None # Reset note when new subcategory starts
                else:
                    # Treat as Note
                    # User said "descriptions will be in between... add it to notes session"
                    if current_note:
                        current_note += " " + desc_str
                    else:
                        current_note = desc_str

    # Create Final DataFrame
    out_df = pd.DataFrame(output_rows, columns=[
        'Category', 'SubCategory', 'Item', 'Original ID', 'Unit', 'Quantity', 'Rate', 'Amount', 'Notes'
    ])
    
    out_df.to_excel(output_file, index=False)
    print(f"Consolidated file saved to: {output_file}")

import sys

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python consolidate_excel.py <input_file> [output_file]")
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
