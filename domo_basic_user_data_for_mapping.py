import pysftp
import os
import io
import re
from datetime import datetime, date
from dotenv import load_dotenv
import pyodbc
import openpyxl

# Load credentials from .env file
load_dotenv()

# --- 1. CONFIGURATION ---
# SFTP Server Details
SFTP_HOST = "ftp.astra-university.csod.com"
SFTP_USER = "astra-university"
SFTP_PATH = "/Reports/"
SFTP_PASS = os.environ.get("SFTP_PASS")

# Azure SQL Server Details
SQL_UID = os.environ.get("Azure_SQL_id")
SQL_PWD = os.environ.get("Azure_SQL_password")
SQL_SERVER = "astra-sql1.database.windows.net"
SQL_DATABASE = "Cornerstone_Astra"
SQL_DRIVER = "{ODBC Driver 17 for SQL Server}"

SQL_TABLE_NAME_TRUNCATE = "dbo.domo_basic_user_data_for_mapping"

# --- Check for missing environment variables ---
if not all([SFTP_PASS, SQL_UID, SQL_PWD]):
    raise ValueError("One or more required environment variables are not set in your .env file or system.")

SQL_CONNECTION_STRING = (
    f"DRIVER={SQL_DRIVER};"
    f"SERVER={SQL_SERVER};"
    f"DATABASE={SQL_DATABASE};"
    f"UID={SQL_UID};"
    f"PWD={SQL_PWD};"
    "Encrypt=yes;"
    "TrustServerCertificate=no;"
    "Connection Timeout=30;"
)

cnopts = pysftp.CnOpts()
cnopts.hostkeys = None

def sanitize_column_name(col_name):
    """Sanitizes a string to be a valid SQL column name."""
    return re.sub(r'[^a-zA-Z0-9_]', '', col_name.replace(' ', ''))

def get_file_datetime(filename):
    """Extracts datetime from a filename."""
    pattern = re.compile(r'(\d{8})_(\d{2})_(\d{2})_(\d{2})')
    match = pattern.search(filename)
    if match:
        timestamp_str = "".join(match.groups())
        try:
            return datetime.strptime(timestamp_str, '%Y%m%d%H%M%S')
        except ValueError:
            return None
    return None

def find_latest_file(files):
    """Finds the most recent file based on the datetime in its name."""
    latest_file, latest_datetime = None, None
    for f in files:
        current_datetime = get_file_datetime(f)
        if current_datetime and (latest_datetime is None or current_datetime > latest_datetime):
            latest_datetime, latest_file = current_datetime, f
    return latest_file

def infer_sql_type(values):
    """Infers the best SQL Server data type by scanning a column's values."""
    has_int = False
    has_float = False
    has_datetime = False
    has_date = False
    has_str = False
    max_str_len = 0

    for val in values:
        if val is None:
            continue
        if isinstance(val, datetime):
            has_datetime = True
        elif isinstance(val, date):
            has_date = True
        elif isinstance(val, bool):
            has_str = True  # Treat bools as strings to be safe
        elif isinstance(val, int):
            has_int = True
        elif isinstance(val, float):
            has_float = True
        elif isinstance(val, str):
            has_str = True
            max_str_len = max(max_str_len, len(val))

    # If mixed types or strings present, use NVARCHAR
    if has_str:
        length = max(255, ((max_str_len // 50) + 1) * 50)  # Round up to nearest 50
        return f"NVARCHAR({length})"
    if has_datetime:
        return "DATETIME"
    if has_date:
        return "DATE"
    if has_float:
        return "FLOAT"
    if has_int:
        return "INT"
    # All NULLs — default to NVARCHAR
    return "NVARCHAR(255)"

def ensure_table_exists(cursor, table_name, headers, data):
    """Checks if the SQL table exists. If not, infers column types from the data and creates it."""
    schema, tbl = table_name.split('.', 1)
    cursor.execute(
        "SELECT 1 FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_SCHEMA = ? AND TABLE_NAME = ?",
        (schema, tbl)
    )
    if cursor.fetchone():
        print(f"Table {table_name} already exists.")
        return

    print(f"Table {table_name} does not exist. Inferring column types from data...")

    col_defs = []
    for col_idx, header in enumerate(headers):
        col_values = [row[col_idx] for row in data if col_idx < len(row)]
        sql_type = infer_sql_type(col_values)
        col_defs.append(f"[{header}] {sql_type}")
        print(f"  {header}: {sql_type}")

    create_sql = f"CREATE TABLE {table_name} (\n    " + ",\n    ".join(col_defs) + "\n)"
    print(f"\nCreating table {table_name}...")
    cursor.execute(create_sql)
    print("Table created successfully.")

def insert_data_into_sql(data, headers, table_name, cursor):
    """Inserts data into an SQL table with better error handling."""
    cols = ','.join([f'[{c}]' for c in headers])
    vals_placeholder = ','.join(['?' for _ in headers])
    insert_sql = f"INSERT INTO {table_name} ({cols}) VALUES ({vals_placeholder})"

    print(f"Inserting {len(data)} rows into {table_name}...")

    # Try batch insert first
    try:
        cursor.fast_executemany = True
        cursor.executemany(insert_sql, data)
        print(f"Data insertion into {table_name} complete.")
    except pyodbc.Error as e:
        print(f"Batch insert failed with error: {e}")
        print("Attempting row-by-row insertion to identify problematic rows...")

        # Fall back to row-by-row insertion for better error identification
        cursor.fast_executemany = False
        successful_rows = 0
        failed_rows = []

        for i, row in enumerate(data):
            try:
                cursor.execute(insert_sql, row)
                successful_rows += 1
            except pyodbc.Error as row_error:
                failed_rows.append((i, row, str(row_error)))
                if len(failed_rows) <= 5:  # Only print first 5 errors
                    print(f"  Error on row {i}: {row_error}")
                    print(f"  Row data: {row[:5]}...")  # Show first 5 columns

        if failed_rows:
            print(f"\nSummary: {successful_rows} rows inserted successfully, {len(failed_rows)} rows failed.")
            if len(failed_rows) > 5:
                print(f"  (Showed first 5 of {len(failed_rows)} errors)")
            raise Exception(f"Failed to insert {len(failed_rows)} rows. See details above.")
        else:
            print(f"All {successful_rows} rows inserted successfully.")

def process_sftp_files():
    """Connects to SFTP, processes the latest file, and updates the SQL table."""
    TARGET_REPORT_PREFIX = "DOMO_Basic_User_Data_For_Mapping"

    try:
        print(f"Connecting to SFTP server: {SFTP_HOST}...")
        with pysftp.Connection(SFTP_HOST, username=SFTP_USER, password=SFTP_PASS, cnopts=cnopts) as sftp:
            sftp.cwd(SFTP_PATH)

            # Filter for only the specific reports
            print(f"Searching for files starting with '{TARGET_REPORT_PREFIX}'...")
            all_files = sftp.listdir()
            filenames = [
                f for f in all_files
                if f.lower().startswith(TARGET_REPORT_PREFIX.lower()) and f.lower().endswith('.xlsx')
            ]

            if not (latest_file := find_latest_file(filenames)):
                print("Could not determine the latest file. No files processed.")
                return

            print(f"\nLatest file identified: {latest_file}. Starting process...")
            file_datetime = get_file_datetime(latest_file)
            report_date = file_datetime.date()

            mem_file = io.BytesIO()
            sftp.getfo(latest_file, mem_file)
            mem_file.seek(0)

            print("Reading Excel file from sheet 'DOMO Basic User Data For Mappin'...")
            workbook = openpyxl.load_workbook(mem_file, read_only=True, data_only=True)

            sheet_name = "DOMO Basic User Data For Mappin"
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"Sheet '{sheet_name}' not found in the Excel file.")

            sheet = workbook[sheet_name]

            # Read headers from the 9th row
            rows_iter = sheet.iter_rows(min_row=9)

            try:
                header_row = next(rows_iter)
            except StopIteration:
                print(f"File '{latest_file}' appears to be empty (no header row at row 9). Aborting.")
                return

            headers = [sanitize_column_name(cell.value) for cell in header_row if cell.value is not None]

            # Read data rows after the header
            data = [[cell.value for cell in row] for row in rows_iter]

            if not data:
                print(f"No data rows found after the header in '{latest_file}'. Aborting.")
                return

            print(f"Read {len(data)} data rows with {len(headers)} columns.")

            # Add SourceReportDate to headers and data
            headers.append('SourceReportDate')
            for row in data:
                row.append(report_date)
            print(f"Added 'SourceReportDate' column with value: {report_date}")

            # --- DATABASE OPERATIONS ---
            with pyodbc.connect(SQL_CONNECTION_STRING, autocommit=False) as cnxn:
                cursor = cnxn.cursor()
                print(f"Successfully connected to Azure SQL Database: {SQL_DATABASE}")

                print("-" * 20)
                print(f"Processing data for table: {SQL_TABLE_NAME_TRUNCATE}")
                ensure_table_exists(cursor, SQL_TABLE_NAME_TRUNCATE, headers, data)
                cnxn.commit()
                cursor.execute(f"TRUNCATE TABLE {SQL_TABLE_NAME_TRUNCATE}")
                insert_data_into_sql(data, headers, SQL_TABLE_NAME_TRUNCATE, cursor)
                cnxn.commit()
                print("Table processing complete.")
                print("-" * 20)

    except Exception as e:
        print(f"An unexpected error occurred: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    process_sftp_files()
