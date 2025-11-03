# ECF Expense Processing Flow

## Complete Process Flow

### Phase 1: File Discovery & Organization
1. **Find PDFs** - Scan directory for all PDF files
2. **Sort by Category** - Pre-sort files by category hint (Transportation → Meals → Mobile → Others)
3. **Match DiDi Pairs** - Identify invoice + travel detail pairs (same amount/date)

### Phase 2: Data Extraction
4. **Process Files in Order** - Extract data from each PDF:
   - Regular files: Extract → Normalize → Store
   - DiDi pairs: Extract invoice + travel → Combine → Store as one expense
5. **Store File Associations** - Track which files belong to which expense (via `_source_files`)

### Phase 3: Final Organization
6. **Sort Expenses by Category** - Sort by actual category (Transportation → Meals → Mobile → Others)
7. **Assign Final Bill Numbers** - Sequential assignment: B1, B2, B3... (one per expense)

### Phase 4: Excel Output
8. **Write to Excel** - Fill Excel with sorted expenses, bill numbers assigned

### Phase 5: File Renaming (After Excel)
9. **Rename Files Using Excel Data**:
   - Use expense data that was written to Excel (bill numbers, dates, vendors, amounts)
   - Regular expenses: One file → One bill number
   - DiDi pairs: Two files → Same bill number (e.g., B1_file.pdf and B1_file_1.pdf)
   - Filenames align with Excel: `B1_YYYYMMDD_Vendor_Category_AmountCNY.pdf`

## Key Principles

1. **Excel First, Then Rename**: Excel is filled first, then files are renamed based on Excel data
2. **Bill Number Alignment**: Excel bill numbers = Filename bill numbers
3. **Category Order**: Both files in folder and Excel rows follow: Transportation → Meals → Mobile → Others
4. **DiDi Pair Sharing**: Invoice and travel detail files always share the same bill number
5. **Single Rename Pass**: Files are renamed once after Excel is filled, using the exact data that went into Excel

