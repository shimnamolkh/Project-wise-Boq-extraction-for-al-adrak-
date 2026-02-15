import xlrd

import xlrd
import sys
import os

def inspect_formatting(file_path):
    try:
        # formatting_info=True is required to get font styles
        wb = xlrd.open_workbook(file_path, formatting_info=True)
        # Scan sheets to find one with content, default to first or second
        sheet = wb.sheet_by_index(1) if wb.nsheets > 1 else wb.sheet_by_index(0)
        
        print(f"Inspecting Sheet: {sheet.name}")
        
        # We need to find the Description column index again roughly
        # Let's just scan the first 50 rows and print columns that look like descriptions along with their style
        
        for row_idx in range(50):
            for col_idx in range(sheet.ncols):
                cell = sheet.cell(row_idx, col_idx)
                val = cell.value
                xf_index = cell.xf_index
                xf = wb.xf_list[xf_index]
                font = wb.font_list[xf.font_index]
                
                # Check if text
                if isinstance(val, str) and len(val.strip()) > 0:
                    is_bold = font.bold
                    is_underlined = font.underline_type != 0
                    
                    if is_bold or is_underlined:
                        print(f"Row {row_idx}, Col {col_idx}: '{val}' | Bold: {is_bold}, Underline: {is_underlined}")

    except Exception as e:
        print(f"Error: {e}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python inspect_formatting.py <excel_file_path>")
        sys.exit(1)
        
    file_path = sys.argv[1]
    
    if os.path.exists(file_path):
        inspect_formatting(file_path)
    else:
        print(f"File not found: {file_path}")
