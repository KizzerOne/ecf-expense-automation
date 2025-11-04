# Fix: Primary Files from Duplicate Pairs Incorrectly Skipped

## Problem
Primary files from duplicate pairs were being incorrectly skipped during processing, causing:
- Missing expenses in Excel output
- Mismatch between file count and bill numbers
- Files with same bill number prefix but only one in Excel (e.g., two "B9" files but only one B9 expense)

## Root Cause
The duplicate detection logic in `src/expense_processor.py` had a mismatch:
- Primary file selection used sorted order: `files_sorted[0]` (by filename length, then path)
- Duplicate skip set construction used unsorted order: `dup_files[1:]` (assuming index 0 is primary)
- This caused primary files to sometimes be added to the skip set and incorrectly skipped

## Solution
Fixed the duplicate file tracking logic:

1. **Added explicit primary file tracking**: Created `primary_files_set` to track primary files separately from duplicates
2. **Consistent sorting**: Used the same sorting logic (`sorted(files, key=lambda f: (len(Path(f).name), f))`) when building both sets
3. **Explicit skip logic**: Check if file is in `primary_files_set` first (should NOT skip), then check `duplicate_files_set` (should skip)

### Changes in `src/expense_processor.py`:

**Before:**
```python
# Create a set of normalized duplicate file paths for quick lookup
duplicate_files_set = set()
for dup_files in duplicates_map.values():
    for dup_file in dup_files[1:]:  # Skip primary file (first one)
        duplicate_files_set.add(str(Path(dup_file).resolve()))
```

**After:**
```python
# Create a set of normalized duplicate file paths for quick lookup
# IMPORTANT: Only add files that are NOT the primary file
duplicate_files_set = set()
primary_files_set = set()  # Track primary files to ensure they're not skipped
for expense_key, dup_files in duplicates_map.items():
    if len(dup_files) > 1:
        # Sort to match the logic used when selecting primary
        files_sorted = sorted(dup_files, key=lambda f: (len(Path(f).name), f))
        primary_file = files_sorted[0]
        duplicate_files = files_sorted[1:]
        
        # Add primary file to set to ensure it's NOT skipped
        primary_files_set.add(str(Path(primary_file).resolve()))
        primary_files_set.add(primary_file)  # Also add original path
        
        # Only add duplicate files (not primary) to skip set
        for dup_file in duplicate_files:
            duplicate_files_set.add(str(Path(dup_file).resolve()))
            duplicate_files_set.add(dup_file)  # Also add original path
```

**Skip logic updated:**
```python
# Check if this is a primary file (should NOT be skipped)
if pdf_path_normalized in primary_files_set or str(pdf_path) in primary_files_set:
    # This is a primary file, process it
    pass
elif pdf_path_normalized in duplicate_files_set or str(pdf_path) in duplicate_files_set:
    # This is a duplicate file (not primary), skip it
    print(f"Skipping duplicate file: {Path(pdf_path).name}")
    continue
```

## Verification
Tested with `D:\ECF-expense\ECF_Chen_Yichi_202510`:

**Before fix:**
- Total receipts: 17
- Bill numbers: B1 to B17
- `B9-485_Cherry.pdf` (485 CNY) was skipped
- Two files with "B9" in name but only one B9 expense in Excel

**After fix:**
- Total receipts: 18 ✅
- Bill numbers: B1 to B18 ✅
- `B9-485_Cherry.pdf` is now processed: "OK Processed (cached): B9-485_Cherry.pdf"
- Both expenses correctly included: B13 (218 CNY) and B14 (485 CNY) ✅

## Files Changed
- `src/expense_processor.py`: Fixed duplicate file tracking and skip logic

## Impact
- ✅ All primary files from duplicate pairs are now correctly processed
- ✅ No missing expenses in Excel output
- ✅ Bill numbers match actual expense count
- ✅ No breaking changes to existing functionality

