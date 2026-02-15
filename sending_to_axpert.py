import pandas as pd
import oracledb as cx_Oracle
import sys
import os
from consolidate_excel_v4 import process_file

# --- DB Config ---
DB_CONFIG = {
    "dsn": cx_Oracle.makedsn("172.16.1.53", 1522, service_name="adraktest"),
    "user": "ADK2011_TEST",
    "password": "log"
}

def upload_dataframe_to_oracle(df):
    """
    Uploads a DataFrame to the global Oracle DB connection.
    Expected columns in df:
    'Source File', 'Category', 'SubCategory', 'Item', 'Original ID', 
    'Unit', 'Quantity', 'Rate', 'Amount', 'Notes', 'ProjectCode', 'BOQCategory'
    
    (Columns will be renamed and cleaned internally)
    """
    if df.empty:
        print("DataFrame is empty. Nothing to upload.")
        return False

    # Work on a copy
    df = df.copy()

    # Rename columns to match Oracle table
    # Only rename if they match the expected Excel output format
    rename_map = {
        "Source File": "source_file",
        "Category": "category",
        "SubCategory": "subcategory",
        "Item": "item",
        "Original ID": "original_id",
        "Unit": "unit",
        "Quantity": "qty",
        "Rate": "rate",
        "Amount": "amount",
        "Notes": "notes",
        "ProjectCode": "project_code",
        "BOQCategory": "boq_category"
    }
    df.rename(columns=rename_map, inplace=True)
    
    # Ensure all required columns exist
    required_cols = [
        "source_file", "category", "subcategory", "original_id", "item",
        "unit", "qty", "rate", "amount", "notes", "project_code", "boq_category"
    ]
    
    # Check if we have the columns now
    missing_cols = [c for c in required_cols if c not in df.columns]
    if missing_cols:
        print(f"Error: Missing columns in DataFrame for upload: {missing_cols}")
        print(f"Available columns: {df.columns.tolist()}")
        return False

    # Reorder columns
    df = df[required_cols]
    
    # --- Clean numeric columns ---
    numeric_cols = ["qty", "rate", "amount"]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col].astype(str).str.strip().replace('', '0'), errors="coerce")
    df[numeric_cols] = df[numeric_cols].fillna(0).astype(float)
    
    # --- Trim string columns ---
    string_cols = ["source_file", "category", "subcategory", "original_id", "item", "unit", "notes", "project_code", "boq_category"]
    for col in string_cols:
        df[col] = df[col].astype(str).str.strip()
    
    # --- Connect to Oracle ---
    try:
        connection = cx_Oracle.connect(
            user=DB_CONFIG["user"], 
            password=DB_CONFIG["password"], 
            dsn=DB_CONFIG["dsn"]
        )
        cursor = connection.cursor()
        
        # --- Insert SQL ---
        insert_sql = """
        INSERT INTO item_details (
            source_file, category, subcategory, original_id, item,
            unit, qty, rate, amount, notes, project_code, boq_category
        ) VALUES (
            :source_file, :category, :subcategory, :original_id, :item,
            :unit, :qty, :rate, :amount, :notes, :project_code, :boq_category
        )
        """
        
        # --- Execute batch insert ---
        cursor.executemany(insert_sql, df.to_dict(orient="records"))
        connection.commit()
        
        print(f"Successfully uploaded {len(df)} rows to Oracle DB!")
        
        cursor.close()
        connection.close()
        return True

    except Exception as e:
        print(f"Oracle Upload Error: {e}")
        return False

def process_and_upload(file_path):
    print(f"Processing file: {file_path}")
    if not os.path.exists(file_path):
        print("File not found.")
        return

    # Try reading as already consolidated format
    try:
        df = pd.read_excel(file_path)
        # Check if it has key columns, e.g., 'ProjectCode' and 'Source File'
        if 'ProjectCode' in df.columns and 'Source File' in df.columns:
            print("File appears to be already processed/consolidated.")
            upload_dataframe_to_oracle(df)
            return
    except Exception as e:
        pass # Fall through to processing

    # If not consolidated, process it
    print("Extracting data from raw file...")
    rows = process_file(file_path)
    if rows:
        df_new = pd.DataFrame(rows)
        upload_dataframe_to_oracle(df_new)
    else:
        print("No data extracted.")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        input_path = sys.argv[1]
        process_and_upload(input_path)
    else:
        print("Usage: python sending_to_axpert.py <excel_file_path>")

