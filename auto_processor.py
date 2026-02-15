import time
import os
import shutil
import pandas as pd
import oracledb as cx_Oracle
from consolidate_excel_v4 import process_file

# --- Configurations ---
WATCH_DIR = os.environ.get("AXP_WATCH_DIR", r"C:\Axpimage")
SAVED_DIR = os.path.join(WATCH_DIR, "Saved")
FAILED_DIR = os.path.join(WATCH_DIR, "Failed")
OUTPUT_EXCEL = os.environ.get("AXP_OUTPUT_EXCEL", r"d:\Desktop\xl\Consolidated_All_Files.xlsx")

# Axpert DB Config
DB_CONFIG = {
    "dsn": cx_Oracle.makedsn("172.16.1.53", 1522, service_name="adraktest"),
    "user": "ADK2011_TEST",
    "password": "log"
}

def setup_dirs():
    """Ensure destination directories exist."""
    if not os.path.exists(SAVED_DIR):
        os.makedirs(SAVED_DIR)
    if not os.path.exists(FAILED_DIR):
        os.makedirs(FAILED_DIR)

def generate_boq_id(project_code, sequence_num):
    """Helper to format BOQ ID."""
    p_code = str(project_code).strip()
    if not p_code or p_code.lower() == 'nan':
        p_code = "UNKNOWN"
    return f"BOQ-{p_code}-{sequence_num:05d}"

def backfill_boq_ids():
    """Checks existing consolidated Excel and generates BOQID for rows that lack it."""
    if not os.path.exists(OUTPUT_EXCEL):
        return

    try:
        df = pd.read_excel(OUTPUT_EXCEL)
        changed = False
        
        # Ensure ID column exists
        if 'BOQID' not in df.columns:
            df['BOQID'] = None
            changed = True
            
        # Ensure Status column exists
        if 'AxpertStatus' not in df.columns:
            df['AxpertStatus'] = 1 # Assume old rows are processed
            changed = True

        # Process rows
        for i, row in df.iterrows():
            current_id = str(row.get('BOQID', '')).strip()
            if not current_id or current_id.lower() == 'nan':
                # Generate ID based on row index (1-based)
                df.at[i, 'BOQID'] = generate_boq_id(row.get('ProjectCode'), i + 1)
                changed = True
        
        if changed:
            df.to_excel(OUTPUT_EXCEL, index=False)
            print(f"Backfilled BOQIDs in {OUTPUT_EXCEL}.")
            
    except Exception as e:
        print(f"Error backfilling BOQIDs: {e}")

def append_to_consolidated_excel(new_rows):
    """Appends new rows to the existing consolidated Excel file with AxpertStatus=0 and BOQID."""
    if not new_rows:
        return
    
    new_df = pd.DataFrame(new_rows)
    
    # Initialize AxpertStatus as 0 (Pending) for new rows
    new_df['AxpertStatus'] = 0
    
    # --- BOQID Generation Logic ---
    start_seq = 0
    existing_df = pd.DataFrame() # Default empty

    if os.path.exists(OUTPUT_EXCEL):
        try:
            existing_df = pd.read_excel(OUTPUT_EXCEL)
            start_seq = len(existing_df)
            
            # Helper: ensure columns exist in existing_df to avoid concat mismatches
            if 'BOQID' not in existing_df.columns: existing_df['BOQID'] = None
            if 'AxpertStatus' not in existing_df.columns: existing_df['AxpertStatus'] = 1
            
        except Exception as e:
            print(f"Error reading existing Excel: {e}. Starting fresh.")
    
    # Generate BOQID for new rows
    boq_ids = []
    for i in range(len(new_df)):
        seq_num = start_seq + i + 1
        boq_ids.append(generate_boq_id(new_df.iloc[i].get('ProjectCode'), seq_num))
        
    new_df['BOQID'] = boq_ids
    
    # Ensure columns match the expected structure
    expected_columns = [
        'Source File', 'Category', 'SubCategory', 'Item', 'Original ID', 
        'Unit', 'Quantity', 'Rate', 'Amount', 'Notes', 'ProjectCode', 
        'BOQCategory', 'AxpertStatus', 'BOQID'
    ]
    # Reindex to ensure order and presence of columns
    new_df = new_df.reindex(columns=expected_columns)

    if not existing_df.empty:
        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        combined_df = new_df
    
    combined_df.to_excel(OUTPUT_EXCEL, index=False)
    print(f"Updated {OUTPUT_EXCEL} with {len(new_rows)} new rows (AxpertStatus=0).")

def upload_df_to_axpert(df_to_upload):
    """Uploads a DataFrame to Axpert. Checks for existing BOQIDs before inserting."""
    if df_to_upload.empty:
        return True
        
    # --- Transformation Logic ---
    df = df_to_upload.copy()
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
        "BOQCategory": "boq_category",
        "BOQID": "BOQID"
    }
    df.rename(columns=rename_map, inplace=True)
    
    # Ensure all required columns exist
    required_cols = [
        "source_file", "category", "subcategory", "original_id", "item",
        "unit", "qty", "rate", "amount", "notes", "project_code", "boq_category", "BOQID"
    ]
    for col in required_cols:
        if col not in df.columns:
            df[col] = None 

    df = df[required_cols]

    # Clean numeric columns
    numeric_cols = ["qty", "rate", "amount"]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col].astype(str).str.strip().replace('', '0'), errors="coerce")
    df[numeric_cols] = df[numeric_cols].fillna(0).astype(float)

    # Clean string columns
    string_cols = ["source_file", "category", "subcategory", "original_id", "item", "unit", "notes", "project_code", "boq_category", "BOQID"]
    for col in string_cols:
        df[col] = df[col].astype(str).str.strip()

    # --- DB Connection & Check ---
    try:
        connection = cx_Oracle.connect(
            user=DB_CONFIG["user"],
            password=DB_CONFIG["password"],
            dsn=DB_CONFIG["dsn"]
        )
        cursor = connection.cursor()
        
        # 1. Identity IDs to check
        ids_to_check = df['BOQID'].dropna().unique().tolist()
        existing_ids = set()
        
        # 2. Check existence in DB
        # Doing generic check: SELECT BOQID FROM item_details WHERE BOQID = :id
        check_sql = "SELECT BOQID FROM item_details WHERE BOQID = :bid"
        
        for bid in ids_to_check:
            cursor.execute(check_sql, bid=bid)
            result = cursor.fetchone()
            if result:
                existing_ids.add(bid)
                
        if existing_ids:
            print(f"Skipping {len(existing_ids)} rows that already exist in DB (BOQIDs: {list(existing_ids)[:3]}...).")
            
        # 3. Filter DataFrame
        df_final = df[~df['BOQID'].isin(existing_ids)]
        
        if df_final.empty:
            print("All rows already exist in Axpert. Skipping insert.")
            cursor.close()
            connection.close()
            return True

        insert_sql = """
        INSERT INTO item_details (
            source_file, category, subcategory, original_id, item,
            unit, qty, rate, amount, notes, project_code, boq_category, BOQID
        ) VALUES (
            :source_file, :category, :subcategory, :original_id, :item,
            :unit, :qty, :rate, :amount, :notes, :project_code, :boq_category, :BOQID
        )
        """
        
        data_to_insert = df_final.to_dict(orient="records")
        cursor.executemany(insert_sql, data_to_insert)
        connection.commit()
        print(f"Successfully uploaded {len(data_to_insert)} new rows to Axpert.")
        
        cursor.close()
        connection.close()
        return True
        
    except Exception as e:
        print(f"DB Upload Error: {e}")
        return False

def process_pending_uploads():
    """Reads the consolidated Excel, uploads rows with AxpertStatus=0, updates to 1."""
    if not os.path.exists(OUTPUT_EXCEL):
        return

    try:
        df = pd.read_excel(OUTPUT_EXCEL)
        
        # If columns missing, they should have been added by backfill, but safe check
        if 'AxpertStatus' not in df.columns: return

        # Filter pending rows
        pending_mask = (df['AxpertStatus'] == 0)
        pending_df = df[pending_mask]
        
        if pending_df.empty:
            print("No pending rows to upload.")
            return

        print(f"Found {len(pending_df)} pending rows to upload.")
        
        # Upload
        success = upload_df_to_axpert(pending_df)
        
        if success:
            # Update status to 1
            df.loc[pending_mask, 'AxpertStatus'] = 1
            df.to_excel(OUTPUT_EXCEL, index=False)
            print("Updated AxpertStatus to 1 for uploaded rows.")
        else:
            print("Upload failed. Keeping AxpertStatus as 0.")
            
    except Exception as e:
        print(f"Error processing pending uploads: {e}")

def move_file(file_path, status):
    """Moves the file to Saved or Failed directory. Handles duplicates."""
    filename = os.path.basename(file_path)
    if status == 'success':
        dest = os.path.join(SAVED_DIR, filename)
    else:
        dest = os.path.join(FAILED_DIR, filename)
    
    # Handle duplicate filenames in destination
    if os.path.exists(dest):
        base, ext = os.path.splitext(filename)
        timestamp = int(time.time())
        dest_filename = f"{base}_{timestamp}{ext}"
        dest = os.path.join(os.path.dirname(dest), dest_filename)

    try:
        shutil.move(file_path, dest)
        print(f"Moved file to {dest}")
    except Exception as e:
        print(f"Error moving file {file_path}: {e}")

def process_and_move(file_path):
    print(f"\n--- Processing {file_path} ---")
    
    # Step 1: Extract
    try:
        rows = process_file(file_path)
        if not rows:
            print("No data extracted (empty or format mismatch).")
            move_file(file_path, 'failed')
            return
            
        print(f"Extracted {len(rows)} rows.")
    except Exception as e:
        print(f"Extraction Error: {e}")
        move_file(file_path, 'failed')
        return

    # Step 2: Save to Excel (Status=0)
    try:
        append_to_consolidated_excel(rows)
    except Exception as e:
        print(f"Excel Save Error: {e}")
        move_file(file_path, 'failed')
        return

    # Step 3: Attempt Upload (Process Pending)
    # Even if this specific file's rows fail to upload now (e.g. DB error), 
    # they are saved in Excel with Status 0.
    # We move the file to Saved because we successfully extracted and saved it.
    process_pending_uploads()
    move_file(file_path, 'success')

def monitor_loop():
    print(f"Auto-Processor Started. Watching {WATCH_DIR}...")
    setup_dirs()
    
    # Backfill missing BOQIDs in existing excel
    backfill_boq_ids()
    
    # Initial check for any pending uploads from previous runs
    process_pending_uploads()
    
    while True:
        try:
            # Check for files
            if not os.path.exists(WATCH_DIR):
                print(f"Watch directory {WATCH_DIR} not found.")
                time.sleep(10)
                continue

            files = [f for f in os.listdir(WATCH_DIR) 
                     if os.path.isfile(os.path.join(WATCH_DIR, f))]
            
            for file_name in files:
                # Basic filter
                if file_name.startswith('~'): continue
                if not (file_name.lower().endswith('.xls') or file_name.lower().endswith('.xlsx')): continue
                
                file_path = os.path.join(WATCH_DIR, file_name)
                
                # Check locked/busy
                try:
                    with open(file_path, 'rb'):
                        pass
                except IOError:
                    # File likely locked
                    continue
                
                process_and_move(file_path)
                
        except Exception as e:
            print(f"Monitor Loop Error: {e}")
        
        time.sleep(5)

if __name__ == "__main__":
    monitor_loop()
