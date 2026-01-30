import pysftp
import os
import io
import re
from datetime import datetime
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

SQL_TABLE_NAME_TRUNCATE = "dbo.active_records_user"
# -- Monthly table variable removed --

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

def clean_date_value(value):
    """Validates a single datetime value for SQL Server compatibility."""
    # Handle None/NULL values
    if value is None:
        return None
    
    # If it's already a datetime object
    if isinstance(value, datetime):
        # Check if the year is within SQL Server's valid DATETIME range
        if 1753 <= value.year <= 9999:
            return value
        else:
            print(f"Warning: Date {value} is outside SQL Server DATETIME range. Setting to NULL.")
            return None
    
    # If it's a string, try to parse it
    if isinstance(value, str):
        try:
            parsed_date = datetime.strptime(value, '%Y-%m-%d %H:%M:%S')
            if 1753 <= parsed_date.year <= 9999:
                return parsed_date
            else:
                print(f"Warning: Date {value} is outside SQL Server DATETIME range. Setting to NULL.")
                return None
        except ValueError:
            # Try other common date formats
            for fmt in ['%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y']:
                try:
                    parsed_date = datetime.strptime(value, fmt)
                    if 1753 <= parsed_date.year <= 9999:
                        return parsed_date
                    else:
                        print(f"Warning: Date {value} is outside SQL Server DATETIME range. Setting to NULL.")
                        return None
                except ValueError:
                    continue
            print(f"Warning: Could not parse date value: {value}. Setting to NULL.")
            return None
    
    # For any other type, return None
    print(f"Warning: Unexpected date type {type(value)} for value {value}. Setting to NULL.")
    return None

def clean_data(data, headers):
    """
    Cleans the data in-place using a more robust validation method.
    """
    try:
        last_access_date_idx = headers.index('UserUserLastAccess')
        modified_date_idx = headers.index('UserModifiedDate')
        creation_date_idx = headers.index('UserUserCreationDate')
        orig_hire_date_idx = headers.index('UserUserOrigHireDate')
    except ValueError as e:
        raise ValueError(f"A required column is missing from the Excel file: {e}")

    # Keep track of problematic rows for debugging
    problematic_rows = []
    
    for i, row in enumerate(data):
        
        # Clean the date columns using the new, more reliable helper function
        original_last_access = row[last_access_date_idx]
        original_modified_date = row[modified_date_idx]
        original_creation_date = row[creation_date_idx]
        original_hire_date = row[orig_hire_date_idx]
        
        row[last_access_date_idx] = clean_date_value(row[last_access_date_idx])
        row[modified_date_idx] = clean_date_value(row[modified_date_idx])
        row[creation_date_idx] = clean_date_value(row[creation_date_idx])
        row[orig_hire_date_idx] = clean_date_value(row[orig_hire_date_idx])
        
        # Track problematic rows for debugging
        if (original_last_access is not None and row[last_access_date_idx] is None) or \
           (original_modified_date is not None and row[modified_date_idx] is None) or \
           (original_creation_date is not None and row[creation_date_idx] is None) or \
           (original_hire_date is not None and row[orig_hire_date_idx] is None) :
            problematic_rows.append((i, original_last_access, original_modified_date, original_creation_date, original_hire_date))
    
    if problematic_rows:
        print(f"\nFound {len(problematic_rows)} rows with problematic dates that were set to NULL.")
        if len(problematic_rows) <= 10:
            for row_idx, last_access, modified, creation, orig_hire in problematic_rows:
                print(f"  Row {row_idx}: LastAccess={last_access}, ModifiedDate={modified}, CreationDate={creation}, OrigHireDate={orig_hire}")
        else:
            print(f"  (Showing first 10 of {len(problematic_rows)} problematic rows)")
            for row_idx, last_access, modified, creation, orig_hire in problematic_rows:
                print(f"  Row {row_idx}: LastAccess={last_access}, ModifiedDate={modified}, CreationDate={creation}, OrigHireDate={orig_hire}")
        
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
    """
    Connects to SFTP, finds the earliest 'Active Records by Users' report for each month, 
    and appends any missing months' data to the archive table.
    """
    # --- ADD THIS LINE: Define the specific report prefix to look for ---
    TARGET_REPORT_PREFIX = "DOMO_Active_Records_(User)_Report"


    """Connects to SFTP, processes the latest file, and updates the weekly SQL table."""
    try:
        print(f"Connecting to SFTP server: {SFTP_HOST}...")
        with pysftp.Connection(SFTP_HOST, username=SFTP_USER, password=SFTP_PASS, cnopts=cnopts) as sftp:
            sftp.cwd(SFTP_PATH)

            # Filter for only the specific "Active Users" reports.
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

            print("Reading Excel file from sheet 'DOMO Active Records (User) Repo'...")
            workbook = openpyxl.load_workbook(mem_file, read_only=True, data_only=True)
            
            sheet_name = "DOMO Active Records (User) Repo"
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
            print("Cleaning data before SQL insertion...")
            clean_data(data, headers)
            print("Data cleaning complete.")

            # Add SourceReportDate to headers and data
            headers.append('SourceReportDate')
            for row in data:
                row.append(report_date)
            print(f"Added 'SourceReportDate' column with value: {report_date}")

            # --- DATABASE OPERATIONS ---
            with pyodbc.connect(SQL_CONNECTION_STRING, autocommit=False) as cnxn:
                cursor = cnxn.cursor()
                print(f"Successfully connected to Azure SQL Database: {SQL_DATABASE}")

                # Operation 1: Process data for the weekly table
                print("-" * 20)
                print(f"Processing data for table: {SQL_TABLE_NAME_TRUNCATE}")
                cursor.execute(f"TRUNCATE TABLE {SQL_TABLE_NAME_TRUNCATE}")
                insert_data_into_sql(data, headers, SQL_TABLE_NAME_TRUNCATE, cursor)
                cnxn.commit()
                print("Weekly table processing complete.")
                print("-" * 20)
                
                # --- Monthly append logic has been removed ---

    except Exception as e:
        print(f"An unexpected error occurred: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    process_sftp_files()