import oracledb as cx_Oracle

DB_CONFIG = {
    "dsn": cx_Oracle.makedsn("172.16.1.53", 1522, service_name="adraktest"),
    "user": "ADK2011_TEST",
    "password": "log"
}

try:
    connection = cx_Oracle.connect(
        user=DB_CONFIG["user"],
        password=DB_CONFIG["password"],
        dsn=DB_CONFIG["dsn"]
    )
    cursor = connection.cursor()
    
    table_name = "ITEM_DETAILS" # Oracle stores table names in uppercase by default
    
    # Query column names
    sql = "SELECT column_name FROM user_tab_columns WHERE table_name = :tn"
    cursor.execute(sql, tn=table_name)
    
    columns = [row[0] for row in cursor.fetchall()]
    print("Columns in ITEM_DETAILS:")
    for col in columns:
        print(f"  {col}")
        
    cursor.close()
    connection.close()
    
except Exception as e:
    print(f"Error: {e}")
