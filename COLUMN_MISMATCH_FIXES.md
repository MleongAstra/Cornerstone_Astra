# Column Mismatch Fixes - Summary

## Issues Found

The comprehensive check identified 3 scripts with column mismatches:

### 1. active_users_current.py
- **Issue**: Script was picking up wrong Excel files (any .xlsx file)
- **Cause**: Missing report prefix filter
- **Impact**: Script failed to find the correct sheet

### 2. training_subj_completion.py
- **Issue**: 2 columns missing from SQL table
- **Missing Columns**:
  - `TranscriptStatus` (NVARCHAR(MAX))
  - `TranscriptCompletedDate` (DATETIME2)
- **Impact**: Script would fail on insert due to column count mismatch

### 3. curriculum_transcript_status.py
- **Issue**: 1 column missing from SQL table
- **Missing Column**:
  - `TranscriptTranscriptStatusGroup` (NVARCHAR(MAX))
- **Impact**: Script would fail on insert due to column count mismatch

---

## Files Modified

### SQL Schema Files Updated
1. ✅ `SQL/training_subject_completion.sql` - Added 2 columns
2. ✅ `SQL/curriculum_transcript_status.sql` - Added 1 column

### Python Scripts Updated
1. ✅ `active_users_current.py` - Added report prefix filter
2. ✅ `training_subj_completion.py` - Added clean_data function for date handling

### SQL Migration Scripts Created
1. ✅ `SQL/fix_all_column_mismatches.sql` - ALTER TABLE statements for all fixes

---

## Execution Steps

### Step 1: Run the SQL Migration Script
Execute on Azure SQL Database: Cornerstone_Astra

```bash
# Option 1: Using sqlcmd
sqlcmd -S astra-sql1.database.windows.net -d Cornerstone_Astra -U %Azure_SQL_id% -P %Azure_SQL_password% -i "SQL/fix_all_column_mismatches.sql"

# Option 2: Copy and paste into Azure Portal Query Editor or SSMS
```

Or run this directly:
```sql
-- Add to training_subject_completion
ALTER TABLE [dbo].[training_subject_completion]
ADD [TranscriptStatus] NVARCHAR(MAX) NULL;

ALTER TABLE [dbo].[training_subject_completion]
ADD [TranscriptCompletedDate] DATETIME2(7) NULL;

-- Add to curriculum_transcript_status
ALTER TABLE [dbo].[curriculum_transcript_status]
ADD [TranscriptTranscriptStatusGroup] NVARCHAR(MAX) NULL;
```

### Step 2: Verify Column Additions
Run the comprehensive checker again:

```bash
python check_all_column_mismatches.py
```

Expected output:
```
✅ active_users_current         OK
✅ active_users_monthly         OK
✅ training_subj_completion     OK
✅ active_records               OK
✅ curriculum_transcript_status OK
✅ opco_learning_obj_perf       OK

Total: 6 | Passed: 6 | Failed: 0
```

### Step 3: Test Each Script
Run each script to ensure they work correctly:

```bash
python active_users_current.py
python training_subj_completion.py
python curriculum_transcript_status.py
```

---

## Technical Details

### training_subj_completion.py Changes
- Added `clean_date_value()` function for SQL Server date validation
- Added `clean_data()` function to handle `TranscriptCompletedDate` column
- Added data cleaning step before SQL insertion

### active_users_current.py Changes
- Added `TARGET_REPORT_PREFIX = "Active_Users_by_OpCo_Last_Access_Date"`
- Changed file filter from `*.xlsx` to specific prefix filter
- Now matches the same filtering logic as `active_users_monthly.py`

### curriculum_transcript_status.py Changes
- No changes needed - existing `clean_data()` function handles text columns automatically
- New column is NVARCHAR(MAX), no special handling required

---

## Prevention

To prevent future column mismatches:

1. **Run the checker regularly** after Excel report template updates:
   ```bash
   python check_all_column_mismatches.py
   ```

2. **When adding columns to SQL**:
   - Update the corresponding `.sql` schema file
   - Run ALTER TABLE on the database
   - Test the Python script

3. **Monitor for errors** like:
   - "Invalid column name"
   - "Column count mismatch"
   - "Wrong sheet name"

---

## Rollback (if needed)

If you need to rollback the column additions:

```sql
-- Remove from training_subject_completion
ALTER TABLE [dbo].[training_subject_completion]
DROP COLUMN [TranscriptStatus];

ALTER TABLE [dbo].[training_subject_completion]
DROP COLUMN [TranscriptCompletedDate];

-- Remove from curriculum_transcript_status
ALTER TABLE [dbo].[curriculum_transcript_status]
DROP COLUMN [TranscriptTranscriptStatusGroup];
```

Then revert the Python and SQL schema file changes using git:
```bash
git checkout active_users_current.py
git checkout training_subj_completion.py
git checkout SQL/training_subject_completion.sql
git checkout SQL/curriculum_transcript_status.sql
```
