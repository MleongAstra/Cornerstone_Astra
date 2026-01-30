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

# Configuration
SFTP_HOST = "ftp.astra-university.csod.com"
SFTP_USER = "astra-university"
SFTP_PATH = "/Reports/"
SFTP_PASS = os.environ.get("SFTP_PASS")

SQL_UID = os.environ.get("Azure_SQL_id")
SQL_PWD = os.environ.get("Azure_SQL_password")
SQL_SERVER = "astra-sql1.database.windows.net"
SQL_DATABASE = "Cornerstone_Astra"
SQL_DRIVER = "{ODBC Driver 17 for SQL Server}"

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

# Define all scripts to check
SCRIPTS_CONFIG = [
    {
        "name": "active_users_current",
        "script": "active_users_current.py",
        "table": "dbo.active_users_current",
        "report_prefix": "Active_Users_by_OpCo_Last_Access_Date",
        "sheet_name": "Active Users by OpCo Last A (2)",
        "adds_source_date": True
    },
    {
        "name": "active_users_monthly",
        "script": "active_users_monthly.py",
        "table": "dbo.active_users_monthly",
        "report_prefix": "Active_Users_by_OpCo_Last_Access_Date",
        "sheet_name": "Active Users by OpCo Last A (2)",
        "adds_source_date": True
    },
    {
        "name": "training_subj_completion",
        "script": "training_subj_completion.py",
        "table": "dbo.training_subject_completion",
        "report_prefix": "DOMO_-_Training_Subject_Completion_Report",
        "sheet_name": "DOMO - Training Subject Complet",
        "adds_source_date": True
    },
    {
        "name": "active_records",
        "script": "active_records.py",
        "table": "dbo.active_records_user",
        "report_prefix": "DOMO_Active_Records_(User)_Report",
        "sheet_name": "DOMO Active Records (User) Repo",
        "adds_source_date": True
    },
    {
        "name": "curriculum_transcript_status",
        "script": "curriculum_transcript_status.py",
        "table": "dbo.curriculum_transcript_status",
        "report_prefix": "DOMO_Curriculum_Transcript_Status_Report",
        "sheet_name": "DOMO Curriculum Transcript Stat",
        "adds_source_date": True
    },
    {
        "name": "opco_learning_obj_perf",
        "script": "opco_learning_obj_perf.py",
        "table": "dbo.opco_learning_obj_perf",
        "report_prefix": "DOMO_OpCo_Learning_Object_Performance",
        "sheet_name": "DOMO OpCo Learning Object Perfo",
        "adds_source_date": True
    }
]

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

def get_sql_columns(table_name, cursor):
    """Get column names from SQL table."""
    schema, table = table_name.split('.')
    query = """
    SELECT COLUMN_NAME
    FROM INFORMATION_SCHEMA.COLUMNS
    WHERE TABLE_NAME = ? AND TABLE_SCHEMA = ?
    ORDER BY ORDINAL_POSITION
    """
    cursor.execute(query, (table, schema))
    return [row[0] for row in cursor.fetchall()]

def get_excel_columns(sftp, report_prefix, sheet_name):
    """Get column names from Excel file on SFTP."""
    all_files = sftp.listdir()

    if report_prefix:
        filenames = [
            f for f in all_files
            if f.lower().startswith(report_prefix.lower()) and f.lower().endswith('.xlsx')
        ]
    else:
        filenames = [f for f in all_files if f.lower().endswith('.xlsx')]

    latest_file = find_latest_file(filenames)
    if not latest_file:
        return None, None

    mem_file = io.BytesIO()
    sftp.getfo(latest_file, mem_file)
    mem_file.seek(0)

    workbook = openpyxl.load_workbook(mem_file, read_only=True, data_only=True)

    if sheet_name not in workbook.sheetnames:
        return latest_file, None

    sheet = workbook[sheet_name]
    rows_iter = sheet.iter_rows(min_row=9)

    try:
        header_row = next(rows_iter)
    except StopIteration:
        return latest_file, None

    headers = [sanitize_column_name(cell.value) for cell in header_row if cell.value is not None]
    return latest_file, headers

def check_script(config, sftp, cnxn):
    """Check a single script for column mismatches."""
    print("\n" + "=" * 80)
    print(f"CHECKING: {config['name']}")
    print("=" * 80)
    print(f"Script:        {config['script']}")
    print(f"SQL Table:     {config['table']}")
    print(f"Report Prefix: {config['report_prefix'] or 'ANY (latest .xlsx)'}")
    print(f"Sheet Name:    {config['sheet_name']}")
    print("-" * 80)

    # Get Excel columns
    try:
        sftp.cwd(SFTP_PATH)
        filename, excel_cols = get_excel_columns(sftp, config['report_prefix'], config['sheet_name'])

        if not filename:
            print("❌ ERROR: No matching Excel file found on SFTP")
            return False

        if excel_cols is None:
            print(f"❌ ERROR: Sheet '{config['sheet_name']}' not found in {filename}")
            return False

        print(f"Excel File:    {filename}")
        print(f"Excel Columns: {len(excel_cols)}")

        # Add SourceReportDate if script adds it
        if config['adds_source_date']:
            excel_cols.append('SourceReportDate')
            print(f"  (After adding SourceReportDate: {len(excel_cols)} columns)")

    except Exception as e:
        print(f"❌ ERROR reading Excel file: {e}")
        return False

    # Get SQL columns
    try:
        cursor = cnxn.cursor()
        sql_cols = get_sql_columns(config['table'], cursor)
        print(f"SQL Columns:   {len(sql_cols)}")
    except Exception as e:
        print(f"❌ ERROR reading SQL table: {e}")
        return False

    # Compare columns
    excel_set = set(excel_cols)
    sql_set = set(sql_cols)

    in_excel_not_sql = excel_set - sql_set
    in_sql_not_excel = sql_set - excel_set

    if len(excel_cols) == len(sql_cols) and not in_excel_not_sql and not in_sql_not_excel:
        print("\n✅ STATUS: COLUMNS MATCH - No issues found")
        return True
    else:
        print("\n⚠️  STATUS: COLUMN MISMATCH DETECTED")
        print("-" * 80)

        if len(excel_cols) != len(sql_cols):
            print(f"Column count mismatch: Excel has {len(excel_cols)}, SQL has {len(sql_cols)}")

        if in_excel_not_sql:
            print(f"\n❌ Columns in EXCEL but NOT in SQL ({len(in_excel_not_sql)}):")
            for col in sorted(in_excel_not_sql):
                print(f"   - {col}")

        if in_sql_not_excel:
            print(f"\n❌ Columns in SQL but NOT in EXCEL ({len(in_sql_not_excel)}):")
            for col in sorted(in_sql_not_excel):
                print(f"   - {col}")

        return False

def main():
    """Main function to check all scripts."""
    print("\n" + "=" * 80)
    print("COMPREHENSIVE COLUMN MISMATCH CHECKER")
    print("=" * 80)
    print(f"Checking {len(SCRIPTS_CONFIG)} scripts for column mismatches...")

    results = {}

    try:
        print(f"\nConnecting to SFTP server: {SFTP_HOST}...")
        with pysftp.Connection(SFTP_HOST, username=SFTP_USER, password=SFTP_PASS, cnopts=cnopts) as sftp:
            print(f"Connecting to Azure SQL Database: {SQL_DATABASE}...")
            with pyodbc.connect(SQL_CONNECTION_STRING) as cnxn:
                for config in SCRIPTS_CONFIG:
                    results[config['name']] = check_script(config, sftp, cnxn)

    except Exception as e:
        print(f"\n❌ FATAL ERROR: {e}")
        import traceback
        traceback.print_exc()
        return

    # Summary
    print("\n" + "=" * 80)
    print("SUMMARY")
    print("=" * 80)

    passed = sum(1 for v in results.values() if v)
    failed = sum(1 for v in results.values() if not v)

    for name, status in results.items():
        status_icon = "✅" if status else "❌"
        status_text = "OK" if status else "MISMATCH"
        print(f"{status_icon} {name:35} {status_text}")

    print("-" * 80)
    print(f"Total: {len(results)} | Passed: {passed} | Failed: {failed}")
    print("=" * 80)

    if failed > 0:
        print("\n⚠️  ACTION REQUIRED: Column mismatches detected!")
        print("For each failed script, you need to:")
        print("  1. Add missing columns to the SQL table (ALTER TABLE)")
        print("  2. Update the corresponding .sql schema file")
        print("  3. Optionally update the Python script if it excludes columns")
    else:
        print("\n✅ All scripts are in sync with their SQL tables!")

if __name__ == "__main__":
    main()
