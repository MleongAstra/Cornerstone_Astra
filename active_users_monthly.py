import pysftp
import os
import io
import re
from datetime import datetime
from dotenv import load_dotenv
import pyodbc
import openpyxl
from collections import defaultdict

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

SQL_TABLE_NAME_APPEND = "dbo.active_users_monthly"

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

def clean_date_value(value):
    """Validates a single datetime value for SQL Server compatibility."""
    if value is None: return None
    if isinstance(value, datetime):
        return value if 1753 <= value.year <= 9999 else None
    if isinstance(value, str):
        for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y'):
            try:
                parsed_date = datetime.strptime(value, fmt)
                return parsed_date if 1753 <= parsed_date.year <= 9999 else None
            except ValueError: continue
    return None

def clean_data(data, headers):
    """Cleans the data in-place."""
    try:
        req_approvals_idx = headers.index('RequiredApprovals')
        user_last_access_idx = headers.index('UserLastAccess')
        activation_start_date_idx = headers.index('ActivationStartdate')
    except ValueError as e:
        raise ValueError(f"A required column is missing from the Excel file: {e}")
    for row in data:
        try:
            row[req_approvals_idx] = int(float(row[req_approvals_idx])) if row[req_approvals_idx] is not None else 0
        except (ValueError, TypeError):
            row[req_approvals_idx] = 0
        row[user_last_access_idx] = clean_date_value(row[user_last_access_idx])
        row[activation_start_date_idx] = clean_date_value(row[activation_start_date_idx])

def insert_data_into_sql(data, headers, table_name, cursor):
    """Inserts data into an SQL table."""
    cols = ','.join([f'[{c}]' for c in headers])
    vals_placeholder = ','.join(['?' for _ in headers])
    insert_sql = f"INSERT INTO {table_name} ({cols}) VALUES ({vals_placeholder})"
    print(f"Inserting {len(data)} rows into {table_name}...")
    try:
        cursor.fast_executemany = True
        cursor.executemany(insert_sql, data)
        print("Data insertion complete.")
    except pyodbc.Error as e:
        print(f"Batch insert failed: {e}. Attempting row-by-row insertion...")
        cursor.fast_executemany = False
        for i, row in enumerate(data):
            try:
                cursor.execute(insert_sql, row)
            except pyodbc.Error as row_error:
                print(f"Failed to insert row {i}: {row[:5]}... Error: {row_error}")
        print("Row-by-row insertion attempt complete.")

def process_monthly_archive():
    """
    Connects to SFTP, finds the earliest 'Active Users' report for each month, 
    and appends any missing months' data to the archive table.
    """
    # --- ADD THIS LINE: Define the specific report prefix to look for ---
    TARGET_REPORT_PREFIX = "Active_Users_by_OpCo_Last_Access_Date"

    try:
        print(f"Connecting to SFTP server: {SFTP_HOST}...")
        with pysftp.Connection(SFTP_HOST, username=SFTP_USER, password=SFTP_PASS, cnopts=cnopts) as sftp:
            sftp.cwd(SFTP_PATH)
            
            # --- MODIFIED SECTION ---
            # Filter for only the specific "Active Users" reports.
            print(f"Searching for files starting with '{TARGET_REPORT_PREFIX}'...")
            all_files = sftp.listdir()
            filenames = [
                f for f in all_files 
                if f.lower().startswith(TARGET_REPORT_PREFIX.lower()) and f.lower().endswith('.xlsx')
            ]
            
            if not filenames:
                print(f"No files matching the prefix '{TARGET_REPORT_PREFIX}' were found.")
                return
            
            print(f"Found {len(filenames)} relevant report(s).")
            # --- END OF MODIFIED SECTION ---


            # --- 1. Group all relevant files by month (YYYY-MM) ---
            files_by_month = defaultdict(list)
            for f in filenames:
                dt = get_file_datetime(f)
                if dt:
                    files_by_month[dt.strftime('%Y-%m')].append(f)
            
            if not files_by_month:
                print("No valid report files found on SFTP server.")
                return

            # --- 2. Find the single earliest file for each month ---
            earliest_file_for_each_month = []
            for month, file_list in files_by_month.items():
                earliest_file = min(file_list, key=get_file_datetime)
                earliest_file_for_each_month.append(earliest_file)
            
            print(f"\nFound {len(earliest_file_for_each_month)} months with relevant reports in the SFTP folder.")
            
            # --- 3. Get months already processed from the database ---
            with pyodbc.connect(SQL_CONNECTION_STRING, autocommit=False) as cnxn:
                cursor = cnxn.cursor()
                print(f"Successfully connected to Azure SQL Database: {SQL_DATABASE}")
                
                query = f"SELECT DISTINCT CONVERT(char(7), SourceReportDate, 120) FROM {SQL_TABLE_NAME_APPEND}"
                cursor.execute(query)
                processed_months = {row[0] for row in cursor.fetchall()}
                print(f"Found {len(processed_months)} months already in the archive table.")

                # --- 4. Process each earliest file if its month is not already archived ---
                files_to_add_count = 0
                for filename in sorted(earliest_file_for_each_month):
                    file_datetime = get_file_datetime(filename)
                    report_date = file_datetime.date()
                    month_key = file_datetime.strftime('%Y-%m')
                    
                    print("-" * 30)
                    if month_key in processed_months:
                        print(f"Skipping '{filename}': Month {month_key} is already in the database.")
                        continue
                    
                    files_to_add_count += 1
                    print(f"Processing '{filename}': Month {month_key} is new.")

                    mem_file = io.BytesIO()
                    sftp.getfo(filename, mem_file)
                    mem_file.seek(0)

                    workbook = openpyxl.load_workbook(mem_file, read_only=True, data_only=True)
                    # This sheet name is now safe because we've filtered the files
                    sheet_name = "Active Users by OpCo Last A (2)"
                    if sheet_name not in workbook.sheetnames:
                        # This error is still good to have, in case a correct file is malformed
                        raise ValueError(f"Sheet '{sheet_name}' not found in '{filename}'.")
                    
                    sheet = workbook[sheet_name]
                    rows_iter = sheet.iter_rows(min_row=9)
                    header_row = next(rows_iter)
                    headers = [sanitize_column_name(cell.value) for cell in header_row if cell.value is not None]
                    data = [[cell.value for cell in row] for row in rows_iter]

                    if not data:
                        print(f"No data rows found in '{filename}'. Skipping.")
                        continue
                    
                    clean_data(data, headers)
                    
                    headers.append('SourceReportDate')
                    for row in data:
                        row.append(report_date)

                    insert_data_into_sql(data, headers, SQL_TABLE_NAME_APPEND, cursor)
                    cnxn.commit()
                    print(f"Successfully committed data for month {month_key}.")
                
                print("-" * 30)
                if files_to_add_count == 0:
                    print("No new months to add. The archive is up to date.")
                else:
                    print(f"Finished processing. Appended data for {files_to_add_count} new month(s).")

    except Exception as e:
        print(f"\nAn unexpected error occurred: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    process_monthly_archive()