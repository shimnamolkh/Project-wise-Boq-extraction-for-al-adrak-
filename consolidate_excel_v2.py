import xlrd
import pandas as pd
import re
import os

def is_item_id(val):
    """Checks if a value is an alphabetic item identifier."""
    if val is None or val == "":
        return False
    s = str(val).strip()
    return bool(re.match(r'^[A-Za-z0-9]{1,3}[.)]?$', s))

def find_header_row_xlrd(sheet):
    """Finds the row index of the header."""
    for r in range(min(50, sheet.nrows)):
        row_values = [str(sheet.cell(r, c).value).lower() for c in range(sheet.ncols)]
        row_str = " ".join(row_values)
        if ('description' in row_str or 'particular' in row_str) and \
           ('unit' in row_str or 'qty' in row_str or 'rate' in row_str or 'amount' in row_str):
            return r
    return None

def get_col_map_xlrd(sheet, header_row_idx):
    """Maps column names to indices."""
    col_map = {}
    header_values = [str(sheet.cell(header_row_idx, c).value).strip() for c in range(sheet.ncols)]
    
    def find_idx(keywords, default=None):
        for i, val in enumerate(header_values):
            v_lower = val.lower()
            if any(k in v_lower for k in keywords):
                return i
        return default

    col_map['id'] = find_idx(['item', 'no', 'code'], 0)
    col_map['desc'] = find_idx(['description', 'particular'], 1)
    col_map['unit'] = find_idx(['unit'], 2)
    col_map['qty'] = find_idx(['qty', 'quantity'], 3)
    col_map['rate'] = find_idx(['rate', 'price'], 4)
    # Amount is often further to the right, sometimes 'Total Amount'
    col_map['amount'] = find_idx(['amount', 'total'], 7) 
    
    return col_map

def consolidate_excel(input_file, output_file):
    print(f"Opening file with formatting info: {input_file}")
    try:
        wb = xlrd.open_workbook(input_file, formatting_info=True)
    except Exception as e:
        print(f"Error opening file: {e}")
        return

    output_rows = []

    for sheet in wb.sheets():
        print(f"  Processing sheet: {sheet.name}")
        
        header_idx = find_header_row_xlrd(sheet)
        if header_idx is None:
            print(f"    Skipping {sheet.name}: No header found.")
            continue
            
        col_map = get_col_map_xlrd(sheet, header_idx)
        print(f"    Column Map: {col_map}")
        
        current_subcategory = None
        current_note = None
        
        # Start iterating from the row after header
        for r in range(header_idx + 1, sheet.nrows):
            # Helper to get cell value safely
            def get_val(col_key):
                idx = col_map.get(col_key)
                if idx is not None and idx < sheet.ncols:
                    return sheet.cell(r, idx).value
                return None

            item_id = get_val('id')
            desc = get_val('desc')
            unit = get_val('unit')
            qty = get_val('qty')
            rate = get_val('rate')
            amount = get_val('amount')
            
            # Clean description
            desc_str = str(desc).strip() if desc is not None else ""
            
            # Check for Data Presence
            # We treat 0 as data, but empty string/None as no data
            has_data = False
            for val in [unit, qty, rate, amount]:
                if val is not None and str(val).strip() != "":
                    has_data = True
                    break
            
            # Check Formatting for Description Column
            is_bold = False
            is_underlined = False
            desc_col_idx = col_map.get('desc')
            
            if desc_col_idx is not None and desc_col_idx < sheet.ncols:
                cell = sheet.cell(r, desc_col_idx)
                xf = wb.xf_list[cell.xf_index]
                font = wb.font_list[xf.font_index]
                is_bold = font.bold
                is_underlined = (font.underline_type != 0)

            # Logic Implementation
            if is_item_id(item_id):
                # It is an Item
                output_rows.append({
                    'Category': sheet.name,
                    'SubCategory': current_subcategory,
                    'Item': desc_str,
                    'Original ID': item_id,
                    'Unit': unit,
                    'Quantity': qty,
                    'Rate': rate,
                    'Amount': amount,
                    'Notes': current_note
                })
            elif desc_str:
                # It has text but no ID. Check if SubCategory or Note.
                
                # User Rule: "sub category will be bold most of the time underlined ... dont limit number of words"
                # Also implied: SubCategories usually don't have data (Unit/Qty/etc) on the same row in this context
                
                if (is_bold or is_underlined) and not has_data:
                    # It is a SubCategory
                    current_subcategory = desc_str
                    current_note = None # Reset note for new group
                    
                    # Add as a row itself (optional, but good for structure)
                    output_rows.append({
                        'Category': sheet.name,
                        'SubCategory': current_subcategory,
                        'Item': None,
                        'Original ID': None,
                        'Unit': None,
                        'Quantity': None,
                        'Rate': None,
                        'Amount': None,
                        'Notes': desc_str # Heading as note
                    })
                elif not has_data:
                    # Text, No ID, No Data, Not Bold/Underlined -> Note
                    if current_note:
                        current_note += " " + desc_str
                    else:
                        current_note = desc_str
                # Else: It has data but no ID? Might be a continuation or error. Ignore for now.

    # Create DataFrame and Save
    out_df = pd.DataFrame(output_rows, columns=[
        'Category', 'SubCategory', 'Item', 'Original ID', 'Unit', 'Quantity', 'Rate', 'Amount', 'Notes'
    ])
    
    out_df.to_excel(output_file, index=False)
    print(f"Consolidated file saved to: {output_file}")

import sys

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python consolidate_excel_v2.py <input_file> [output_file]")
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
