"""Excel .xls writer using Windows COM (Excel automation)"""
from typing import List, Dict, Optional
from pathlib import Path

try:
    import win32com.client as win32
except Exception as e:
    win32 = None

from .excel_analyzer import ExcelAnalyzer
from .excel_knowledge_base import ExcelKnowledgeBase
from .auto_filler import AutoFiller
from .user_prompter import UserPrompter
from .deepseek_service import DeepSeekService


class ExcelWriterXls:
    """Write expense data into an existing .xls file via Excel COM"""

    def __init__(self, sheet_name: str = "Expense Details", deepseek_api=None, knowledge_base_path: str = "excel_format_knowledge.json", use_direct_fill: bool = False, debug_output: bool = True, autofit_columns: bool = True):
        self.sheet_name = sheet_name
        self.columns = [
            'Receipt Number',
            'Date',
            'Vendor',
            'Description',
            'Amount',
            'Category',
            'Invoice Number',
            'Currency',
            'Notes'
        ]
        self.deepseek_api = deepseek_api
        self.excel_analyzer = ExcelAnalyzer(deepseek_api) if deepseek_api else None
        self.knowledge_base = ExcelKnowledgeBase(knowledge_base_path)
        self.use_direct_fill = use_direct_fill
        self.debug_output = debug_output
        self.autofit_columns = autofit_columns
        # Initialize DeepSeek service if API is available
        self.deepseek_service = None
        if deepseek_api:
            self.deepseek_service = DeepSeekService(deepseek_api, enable_cache=False)
        # Initialize user_prompter and auto_filler to None (will be set when knowledge is loaded)
        self.user_prompter = None
        self.auto_filler = None
        self._knowledge_loaded = False  # Flag to track if knowledge has been loaded

    def _ensure_knowledge_loaded(self) -> Optional[Dict]:
        """
        Ensure knowledge is loaded synchronously before proceeding.
        This method blocks until knowledge loading is complete.
        
        Returns:
            Loaded knowledge dictionary or None if not available
        """
        if self._knowledge_loaded:
            # Knowledge already loaded, return cached knowledge
            return self.knowledge_base.knowledge
        
        # Load knowledge synchronously (blocks until complete)
        knowledge = self.knowledge_base.load_knowledge()
        self._knowledge_loaded = True
        
        return knowledge
    
    def _initialize_from_knowledge(self, knowledge: Dict):
        """
        Initialize user_prompter and auto_filler from knowledge.
        This MUST be called after knowledge is loaded and before any code uses them.
        
        Args:
            knowledge: Loaded knowledge dictionary
        """
        # Initialize auto-filler and user prompter from knowledge
        # This happens synchronously and blocks until complete
        if 'auto_fill_rules' in knowledge:
            try:
                self.auto_filler = AutoFiller(knowledge.get('auto_fill_rules', {}))
                print("  Auto-filler initialized from knowledge base")
            except Exception as e:
                print(f"  Warning: Could not initialize auto-filler: {e}")
                self.auto_filler = None
        else:
            self.auto_filler = None
        
        if 'user_prompt_rules' in knowledge:
            try:
                # Use non-interactive mode by default (can be changed if needed)
                self.user_prompter = UserPrompter(knowledge.get('user_prompt_rules', {}), non_interactive=True)
                print("  User prompter initialized from knowledge base")
            except Exception as e:
                print(f"  Warning: Could not initialize user prompter: {e}")
                self.user_prompter = None
        else:
            self.user_prompter = None
    
    def _save_debug_version(self, wb, xls_full: str, stage_name: str):
        """Save a debug version of Excel file at each stage"""
        if not self.debug_output:
            return
        
        try:
            debug_path = Path(xls_full).parent / f"{Path(xls_full).stem}_debug_{stage_name}{Path(xls_full).suffix}"
            wb.SaveAs(str(debug_path))
            print(f"  [DEBUG] Saved stage '{stage_name}': {debug_path.name}")
        except Exception as e:
            print(f"  [DEBUG] Warning: Could not save debug file for stage '{stage_name}': {e}")
    
    def write_expenses_to_xls(self, xls_path: str, expenses: List[Dict], progress_callback=None):
        """
        Write expenses to Excel file
        
        Args:
            xls_path: Path to Excel file
            expenses: List of expense dictionaries
            progress_callback: Optional callback function(current, total, expense_info) for progress updates
        """
        if win32 is None:
            raise RuntimeError("pywin32 is required to write .xls via Excel. Please install pywin32.")

        xls_full = str(Path(xls_path).resolve())

        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        try:
            # NEW METHOD: Direct fill using DeepSeek (no learning step)
            if self.use_direct_fill and self.deepseek_service:
                try:
                    print("Using direct DeepSeek fill (no knowledge learning)...")
                    self._fill_excel_directly_with_deepseek(excel, xls_full, expenses)
                    return
                except Exception as e:
                    print(f"Warning: Direct fill failed: {e}")
                    print("Falling back to knowledge-based method...")
                    # Continue to old method below
            
            # OLD METHOD: Use stored knowledge or learn
            structure = None
            # Ensure knowledge is loaded synchronously before proceeding
            knowledge = self._ensure_knowledge_loaded()
            
            if knowledge:
                print("Using stored Excel format knowledge...")
                
                # Use comprehensive knowledge structure
                if 'excel_mapping' in knowledge:
                    em = knowledge['excel_mapping']
                    column_mappings_raw = em.get('column_mappings', {})
                    # Store full mapping info for later use
                    self.column_mappings_full = column_mappings_raw
                    
                    # Convert to simple format for compatibility
                    column_mapping = {}
                    for field, mapping_info in column_mappings_raw.items():
                        if isinstance(mapping_info, dict):
                            column_mapping[field] = mapping_info.get('column', '')
                        else:
                            column_mapping[field] = mapping_info
                    
                    structure = {
                        'target_sheet': em.get('target_sheet', self.sheet_name),
                        'header_row': em.get('header_row', 1),
                        'data_start_row': em.get('data_start_row', 2),
                        'column_mapping': column_mapping
                    }
                elif 'excel_structure' in knowledge:
                    self.column_mappings_full = None
                    excel_struct = knowledge['excel_structure']
                    structure = {
                        'target_sheet': excel_struct.get('target_sheet', self.sheet_name),
                        'header_row': excel_struct.get('header_row', 1),
                        'data_start_row': excel_struct.get('data_start_row', 2),
                        'column_mapping': excel_struct.get('column_mapping', {})
                    }
                else:
                    structure = None
                
                # Update sheet name from knowledge
                if structure and structure.get('target_sheet'):
                    self.sheet_name = structure['target_sheet']
                
                if structure:
                    print(f"Loaded structure: target_sheet={self.sheet_name}, header_row={structure['header_row']}")
                
                # Initialize auto-filler and user prompter - MUST happen before any code uses them
                self._initialize_from_knowledge(knowledge)
            
            else:
                # Fallback: Analyze Excel structure with DeepSeek if available
                if self.excel_analyzer:
                    try:
                        print("Analyzing Excel structure with DeepSeek (knowledge base not found)...")
                        excel_structure = self.excel_analyzer.analyze_excel_structure(xls_full)
                        if excel_structure and 'sheets' in excel_structure:
                            # Find the target sheet structure
                            target_sheet = self.sheet_name
                            if target_sheet in excel_structure['sheets']:
                                structure = excel_structure['sheets'][target_sheet].get('structure')
                            elif excel_structure['sheet_names']:
                                # Use first sheet if target not found
                                first_sheet = excel_structure['sheet_names'][0]
                                structure = excel_structure['sheets'][first_sheet].get('structure')
                                target_sheet = first_sheet
                                self.sheet_name = target_sheet
                            
                            if structure:
                                print(f"Found Excel structure: {structure}")
                    except Exception as e:
                        print(f"Warning: Could not analyze Excel structure: {e}, using default format")
            
            # Open or create workbook
            if Path(xls_full).exists():
                wb = excel.Workbooks.Open(xls_full)
            else:
                wb = excel.Workbooks.Add()
                # Ensure at least one sheet exists
                try:
                    ws_tmp = wb.Worksheets(1)
                except Exception:
                    wb.Worksheets.Add()
                wb.SaveAs(xls_full)
            

            # Find the target sheet (do not create a new sheet; overwrite in the same sheet)
            try:
                ws = wb.Worksheets(self.sheet_name)
            except Exception:
                # Fallback to first sheet if the named sheet does not exist
                ws = wb.Worksheets(1)
                self.sheet_name = ws.Name

            # Determine column mapping from structure or default
            if structure and 'column_mapping' in structure:
                column_mapping_raw = structure['column_mapping']
                # Parse column mappings (handle complex ones like "A_B", "J_K_L_M", etc.)
                column_mapping = {}
                for field, col_spec in column_mapping_raw.items():
                    if isinstance(col_spec, str):
                        # Take first column if multiple (e.g., "A_B" -> "A", "J_K_L_M" -> "J")
                        col_letter = col_spec.split('_')[0].split('-')[0]
                        # Skip if marked as not_explicit
                        if col_letter.lower() not in ['not', 'none', '']:
                            column_mapping[field] = col_letter
                    else:
                        column_mapping[field] = col_spec
                header_row = structure.get('header_row', 1)
                data_start_row = structure.get('data_start_row', header_row + 1)
            else:
                # Default mapping
                column_mapping = {
                    'receipt_number': 'A',
                    'date': 'B',
                    'vendor': 'C',
                    'description': 'D',
                    'amount': 'E',
                    'category': 'F',
                    'invoice_number': 'G',
                    'currency': 'H',
                    'notes': 'I'
                }
                header_row = 1
                data_start_row = 2

            # Find start row
            used_rows = ws.UsedRange.Rows.Count if ws.UsedRange is not None else 0
            has_header = False
            if used_rows >= header_row:
                try:
                    first_cell = ws.Cells(header_row, 1).Value
                    if isinstance(first_cell, str) and ("Receipt" in first_cell or "Date" in first_cell or "日期" in first_cell):
                        has_header = True
                except Exception:
                    has_header = False

            # Determine starting row just below header
            current_row = header_row
            if not has_header:
                # Write header row if needed (based on structure or default)
                if structure and 'column_mapping' in structure:
                    for col_name, col_letter in column_mapping.items():
                        if col_letter:
                            col_num = self._letter_to_number(col_letter)
                            ws.Cells(current_row, col_num).Value = self._format_column_name(col_name)
                else:
                    for col_idx, col_name in enumerate(self.columns, start=1):
                        ws.Cells(current_row, col_idx).Value = col_name
            
            # Clear existing data rows under header to overwrite figures
            # IMPORTANT: Preserve ALL formulas (especially total_amount calculations)
            # Use data_start_row from structure if available
            if 'data_start_row' not in locals():
                data_start_row = header_row + 1
            
            # First, scan for formula columns to preserve them
            formula_columns = set()  # Track columns that contain formulas
            try:
                if used_rows >= data_start_row:
                    # Check first few data rows to identify formula columns
                    sample_rows = min(5, max(1, used_rows - data_start_row + 1))
                    max_cols = min(ws.UsedRange.Columns.Count if ws.UsedRange else 26, 26)  # A-Z
                    for row in range(data_start_row, data_start_row + sample_rows):
                        for col_num in range(1, max_cols + 1):
                            try:
                                cell = ws.Cells(row, col_num)
                                if cell.HasFormula:
                                    col_letter = self._number_to_letter(col_num)
                                    formula_columns.add(col_letter)
                            except Exception:
                                continue
            except Exception as e:
                print(f"  Note: Could not scan for formulas: {e}")
            
            # Identify columns we will write to (from column_mapping)
            columns_to_clear = set()
            if 'column_mapping' in locals() and column_mapping:
                columns_to_clear.update(column_mapping.values())
            
            # Always preserve total_amount column (S) - it typically contains formulas
            formula_columns.add('S')  # total_amount column
            
            # Detect last data row - find where data section ends and footer begins
            # Footer typically starts with empty row, summary rows with formulas, or constant info
            last_data_row = data_start_row  # Default to start row if no data
            try:
                if used_rows >= data_start_row:
                    # Find the last row with actual expense data (has values in key columns)
                    # Scan backwards from used_rows to find where data section ends
                    key_data_cols = ['A', 'B', 'C', 'F']  # Date, date, project, receipt number
                    footer_indicators = ['合计', 'Total', '总计', 'Signature', '签名', 'Approved', '批准']
                    
                    for row in range(used_rows, data_start_row - 1, -1):
                        # Check if this row looks like footer (has footer indicators or formulas in many cells)
                        is_footer = False
                        formula_count = 0
                        empty_count = 0
                        
                        # Check for footer text indicators
                        for col_num in range(1, min(10, ws.UsedRange.Columns.Count + 1 if ws.UsedRange else 10)):
                            try:
                                cell_val = ws.Cells(row, col_num).Value
                                if cell_val and isinstance(cell_val, str):
                                    if any(indicator in cell_val for indicator in footer_indicators):
                                        is_footer = True
                                        break
                                if ws.Cells(row, col_num).HasFormula:
                                    formula_count += 1
                                elif cell_val is None or cell_val == "":
                                    empty_count += 1
                            except Exception:
                                continue
                        
                        # If this row is clearly footer, data ends before it
                        if is_footer:
                            last_data_row = row - 1
                            break
                        
                        # Check if this row has data (at least one key column filled)
                        has_data = False
                        for col_letter in key_data_cols:
                            try:
                                col_num = self._letter_to_number(col_letter)
                                cell_val = ws.Cells(row, col_num).Value
                                if cell_val is not None and cell_val != "":
                                    has_data = True
                                    last_data_row = row
                                    break
                            except Exception:
                                continue
                        
                        if has_data:
                            break
                    
                    # If we found a last data row, use it; otherwise use used_rows conservatively
                    if last_data_row < data_start_row:
                        last_data_row = data_start_row
            except Exception as e:
                print(f"  Note: Could not detect last data row: {e}, using all rows")
                last_data_row = used_rows
            
            # Clear only data cells in the data section (not footer rows), preserving formulas
            try:
                if last_data_row >= data_start_row and columns_to_clear:
                    # Only clear specific columns we'll write to, cell by cell
                    # Check for formulas before clearing
                    cleared_count = 0
                    preserved_count = 0
                    # Only clear up to last_data_row (preserve footer rows below)
                    for row in range(data_start_row, last_data_row + 1):
                        for col_letter in columns_to_clear:
                            if not col_letter or col_letter in formula_columns:
                                continue  # Skip formula columns entirely
                            col_num = self._letter_to_number(col_letter)
                            try:
                                cell = ws.Cells(row, col_num)
                                # Double-check: preserve cells with formulas
                                if cell.HasFormula:
                                    preserved_count += 1
                                    continue
                                # Only clear cells without formulas
                                cell.ClearContents()
                                cleared_count += 1
                            except Exception:
                                continue
                    if cleared_count > 0 or preserved_count > 0:
                        print(f"  Cleared {cleared_count} data cells (rows {data_start_row}-{last_data_row}), preserved {preserved_count} formula cells")
                    if last_data_row < used_rows:
                        print(f"  Preserved footer rows {last_data_row + 1}-{used_rows} (constants and formulas)")
                elif last_data_row >= data_start_row:
                    # Fallback: if we don't have column mapping, be conservative
                    # Only clear common data columns, avoid formula columns
                    data_cols = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R']
                    # Exclude formula columns (S and any others detected)
                    cleared_count = 0
                    preserved_count = 0
                    # Only clear up to last_data_row (preserve footer rows)
                    for row in range(data_start_row, last_data_row + 1):
                        for col_letter in data_cols:
                            if col_letter in formula_columns:
                                continue  # Skip formula columns
                            col_num = self._letter_to_number(col_letter)
                            try:
                                cell = ws.Cells(row, col_num)
                                if cell.HasFormula:
                                    preserved_count += 1
                                    continue
                                cell.ClearContents()
                                cleared_count += 1
                            except Exception:
                                continue
                    if cleared_count > 0:
                        print(f"  Cleared {cleared_count} data cells (rows {data_start_row}-{last_data_row}), preserved {preserved_count} formula cells")
                    if last_data_row < used_rows:
                        print(f"  Preserved footer rows {last_data_row + 1}-{used_rows} (constants and formulas)")
            except Exception as e:
                print(f"  Warning: Could not clear existing data rows: {e}")
                pass
            
            current_row = data_start_row

            # Ensure knowledge is loaded and user_prompter/auto_filler are initialized before using them
            # This is a safety check - they should already be initialized above, but ensure it here too
            if not self._knowledge_loaded:
                knowledge = self._ensure_knowledge_loaded()
                if knowledge:
                    self._initialize_from_knowledge(knowledge)

            # Apply user prompts if needed
            if self.user_prompter:
                print("\nChecking for fields requiring user input...")
                expenses = self.user_prompter.batch_prompt(expenses)
            
            # Write data rows according to structure
            for idx, expense in enumerate(expenses, start=1):
                row = current_row + idx - 1
                
                # Update progress
                if progress_callback:
                    bill_num = expense.get('receipt_number', f'B{idx}')
                    vendor = expense.get('vendor', 'Unknown')
                    expense_info = f"{bill_num} - {vendor}"
                    progress_callback(idx, len(expenses), expense_info)
                
                # Apply auto-fill rules
                auto_filled = {}
                if self.auto_filler:
                    auto_filled = self.auto_filler.apply_auto_fill(expense, idx, column_mapping)
                
                
                # Map expense data based on comprehensive knowledge
                # Start with extracted data
                expense_data = {
                    'receipt_number': expense.get('receipt_number'),
                    'from_date': expense.get('date'),  # Map to from_date
                    'to_date': expense.get('date'),  # Use same date for both initially
                    'project_code': None,  # Will be auto-filled
                    'customer_name': expense.get('category') or 'Technical visit',
                    'transport_mode': expense.get('vendor'),
                    'description': expense.get('description'),
                    'amount': expense.get('amount'),
                    'category': expense.get('category'),
                    'invoice_number': expense.get('invoice_number'),
                }

                # Category-specific amount splits and field assignments
                cat_lower = (expense.get('category') or '').lower()
                category_specific_fields = set()  # Track which fields should be written for this category
                
                if 'transport' in cat_lower:
                    # Transportation: Split into pre-tax and VAT
                    total = expense.get('amount') or expense.get('total_amount', 0)
                    if expense.get('amount_excluding_vat') is not None:
                        expense_data['business_transport_amount'] = expense.get('amount_excluding_vat')
                    elif expense.get('vat_amount') is not None:
                        # Calculate pre-tax from total and VAT
                        vat = expense.get('vat_amount')
                        expense_data['business_transport_amount'] = float(total) - float(vat)
                    else:
                        # Fallback: Calculate VAT (6%) and split
                        try:
                            total_val = float(total)
                            vat = round(total_val * 0.06 / 1.06, 2)
                            expense_data['business_transport_amount'] = round(total_val - vat, 2)
                            expense_data['business_transport_vat'] = vat
                        except:
                            expense_data['business_transport_amount'] = total
                    
                    if expense.get('vat_amount') is not None:
                        expense_data['business_transport_vat'] = expense.get('vat_amount')
                    
                    # Mark transport fields as valid for this expense
                    category_specific_fields = {'business_transport_amount', 'business_transport_vat'}
                    # Clear other category amounts
                    expense_data.pop('business_meal_amount', None)
                    expense_data.pop('mobile_phone_amount', None)
                    expense_data.pop('business_hotel_amount', None)
                    expense_data.pop('others_amount', None)
                    
                elif 'meal' in cat_lower:
                    # Meals: Use total amount (no VAT split)
                    if expense.get('total_amount') is not None:
                        expense_data['business_meal_amount'] = expense.get('total_amount')
                    elif expense.get('amount') is not None:
                        expense_data['business_meal_amount'] = expense.get('amount')
                    
                    # Mark meal fields as valid
                    category_specific_fields = {'business_meal_amount'}
                    # Clear other category amounts
                    expense_data.pop('business_transport_amount', None)
                    expense_data.pop('business_transport_vat', None)
                    expense_data.pop('mobile_phone_amount', None)
                    expense_data.pop('business_hotel_amount', None)
                    expense_data.pop('others_amount', None)
                    
                elif 'mobile' in cat_lower:
                    # Mobile: Use total amount
                    expense_data['mobile_phone_amount'] = expense.get('amount') or expense.get('total_amount')
                    # Mark mobile field as valid
                    category_specific_fields = {'mobile_phone_amount'}
                    # Clear other category amounts
                    expense_data.pop('business_transport_amount', None)
                    expense_data.pop('business_transport_vat', None)
                    expense_data.pop('business_meal_amount', None)
                    expense_data.pop('business_hotel_amount', None)
                    expense_data.pop('others_amount', None)
                    
                elif 'hotel' in cat_lower:
                    expense_data['business_hotel_amount'] = expense.get('amount') or expense.get('total_amount')
                    category_specific_fields = {'business_hotel_amount'}
                    # Clear other category amounts
                    expense_data.pop('business_transport_amount', None)
                    expense_data.pop('business_transport_vat', None)
                    expense_data.pop('business_meal_amount', None)
                    expense_data.pop('mobile_phone_amount', None)
                    expense_data.pop('others_amount', None)
                    
                else:
                    # Other category
                    expense_data['others_amount'] = expense.get('amount') or expense.get('total_amount')
                    category_specific_fields = {'others_amount'}
                    # Clear other category amounts
                    expense_data.pop('business_transport_amount', None)
                    expense_data.pop('business_transport_vat', None)
                    expense_data.pop('business_meal_amount', None)
                    expense_data.pop('mobile_phone_amount', None)
                    expense_data.pop('business_hotel_amount', None)
                
                # Apply auto-fill values
                for field_name, auto_data in auto_filled.items():
                    col = auto_data.get('column')
                    value = auto_data.get('value')
                    expense_data[field_name] = value
                
                # Apply defaults based on expense type
                if self.auto_filler and hasattr(self.auto_filler, 'auto_fill_rules'):
                    defaults_by_type = self.auto_filler.auto_fill_rules.get('default_values_by_type', {})
                    expense_category = expense.get('category', '').lower()
                    for exp_type, defaults in defaults_by_type.items():
                        if exp_type.lower() in expense_category or expense_category in exp_type.lower():
                            for field_name, default_value in defaults.items():
                                if field_name not in expense_data or not expense_data.get(field_name):
                                    expense_data[field_name] = default_value
                
                # Write to Excel using comprehensive column mappings
                # Use full mappings if available, otherwise use simple mapping
                if hasattr(self, 'column_mappings_full') and self.column_mappings_full:
                    mappings_to_use = self.column_mappings_full
                else:
                    # Fallback to simple mapping
                    mappings_to_use = {k: {'column': v} if isinstance(v, str) else v 
                                     for k, v in column_mapping.items()}
                
                # Category-specific amount fields (should only write for matching category)
                category_amount_fields = {
                    'business_transport_amount', 'business_transport_vat',
                    'business_meal_amount',
                    'mobile_phone_amount',
                    'business_hotel_amount',
                    'others_amount'
                }
                
                for field_name, mapping_info in mappings_to_use.items():
                    if isinstance(mapping_info, dict):
                        col_letter = mapping_info.get('column')
                    else:
                        col_letter = mapping_info
                    
                    # Skip if column mapping is null or empty
                    if not col_letter or col_letter.lower() in ['null', 'none', '']:
                        continue
                    
                    # IMPORTANT: Only write category-specific amount fields if they match the expense category
                    if field_name in category_amount_fields:
                        if field_name not in category_specific_fields:
                            # Skip writing this field - it doesn't match the expense category
                            continue
                    
                    try:
                        col_num = self._letter_to_number(col_letter)
                        
                        # Get value from expense_data (includes auto-filled and extracted)
                        value = expense_data.get(field_name)
                        
                        # Handle special field mappings
                        if field_name == 'receipt_number' and not value:
                            value = f"B{idx}"  # Generate sequential number
                        
                        # Skip null/empty values
                        if value is None or value == '':
                            continue
                        
                        # Format value according to field type
                        if 'amount' in field_name.lower() or 'vat' in field_name.lower():
                            try:
                                value = float(value)
                            except:
                                pass
                        elif 'date' in field_name.lower():
                            # Keep date as string (Excel will interpret it)
                            pass
                        
                        # Write value to cell
                        ws.Cells(row, col_num).Value = value
                    except Exception as e:
                        print(f"  Warning: Could not write {field_name} to column {col_letter}: {e}")
                        continue
                
                
                # Apply fixed auto-fill values that don't depend on expense data
                if self.auto_filler:
                    fixed_values = self.auto_filler.auto_fill_rules.get('fixed_values', {})
                    for field_name, field_rule in fixed_values.items():
                        if field_rule.get('always_apply', True):
                            col = field_rule.get('column')
                            val = field_rule.get('value')
                            # Handle fixed values in specific rows (like header row info)
                            if col and val and isinstance(col, str) and len(col) > 1:
                                # Check if it's a row-specific cell (e.g., "A3", "C3")
                                if col[1:].isdigit():
                                    fixed_row = int(col[1:])
                                    fixed_col = self._letter_to_number(col[0])
                                    ws.Cells(fixed_row, fixed_col).Value = val
                            elif col and val:
                                # Regular column fill
                                try:
                                    col_num = self._letter_to_number(col)
                                    ws.Cells(row, col_num).Value = val
                                except:
                                    pass

            
            # Autofit columns (if enabled)
            if self.autofit_columns:
                print("Applying column autofit...")
                ws.Columns.AutoFit()
            else:
                print("Column autofit disabled (preserving original column widths)")

            wb.Save()
            wb.Close()
        finally:
            excel.Quit()
    
    def _letter_to_number(self, col_letter: str) -> int:
        """Convert Excel column letter (A, B, C) to number (1, 2, 3)"""
        if isinstance(col_letter, int):
            return col_letter
        
        col_letter = str(col_letter).upper()
        result = 0
        for char in col_letter:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result
    
    def _format_column_name(self, field_name: str) -> str:
        """Format field name to readable column name"""
        name_map = {
            'receipt_number': 'Receipt Number',
            'date': 'Date',
            'vendor': 'Vendor',
            'description': 'Description',
            'amount': 'Amount',
            'category': 'Category',
            'invoice_number': 'Invoice Number',
            'currency': 'Currency',
            'notes': 'Notes'
        }
        return name_map.get(field_name, field_name.title())
    
    def _get_excel_text_content(self, ws) -> str:
        """Get text representation of Excel content for context"""
        try:
            used_range = ws.UsedRange
            if used_range is None:
                return ""
            
            rows = []
            for row_idx in range(1, min(used_range.Rows.Count + 1, 25)):  # First 25 rows
                row_data = []
                for col_idx in range(1, min(used_range.Columns.Count + 1, 20)):  # First 20 cols
                    try:
                        val = ws.Cells(row_idx, col_idx).Value
                        if val is not None:
                            row_data.append(str(val))
                        else:
                            row_data.append("")
                    except:
                        row_data.append("")
                rows.append(f"Row {row_idx}: {' | '.join(row_data)}")
            
            return "\n".join(rows)
        except Exception as e:
            return f"Error reading Excel: {e}"
    
    def _fill_excel_directly_with_deepseek(self, excel, xls_path: str, expenses: List[Dict]):
        """
        Direct fill method: Parse Excel with DeepSeek, provide both parsed data to DeepSeek, fill directly
        """
        import pandas as pd
        
        # Step 1: Parse Excel structure and content using DeepSeek
        print("Parsing Excel structure and content with DeepSeek...")
        
        # Read Excel file
        xls_file = pd.ExcelFile(xls_path)
        target_sheet_name = self.sheet_name
        if target_sheet_name not in xls_file.sheet_names:
            target_sheet_name = xls_file.sheet_names[0]
            self.sheet_name = target_sheet_name
        
        # Read Excel content as DataFrame
        df = pd.read_excel(xls_file, sheet_name=target_sheet_name, header=None, nrows=50)
        
        # Convert DataFrame to text representation for DeepSeek
        excel_content_lines = []
        excel_content_lines.append(f"Excel Sheet: {target_sheet_name}")
        excel_content_lines.append(f"Dimensions: {df.shape[0]} rows x {df.shape[1]} columns")
        excel_content_lines.append("\nContent (first 30 rows):")
        
        for idx in range(min(30, len(df))):
            row_data = []
            for col_idx in range(min(20, len(df.columns))):
                val = df.iloc[idx, col_idx]
                if pd.notna(val):
                    row_data.append(str(val))
                else:
                    row_data.append("")
            excel_content_lines.append(f"Row {idx+1}: {' | '.join(row_data)}")
        
        excel_text_content = "\n".join(excel_content_lines)
        
        # Use DeepSeek to parse Excel structure
        excel_structure_prompt = f"""Analyze this Excel expense claim form and describe its structure:

{excel_text_content}

Please provide a JSON response describing:
{{
  "target_sheet": "sheet name",
  "header_row": row_number_where_headers_are,
  "data_start_row": row_number_where_data_should_start,
  "column_descriptions": {{
    "column_A": "what column A contains",
    "column_B": "what column B contains",
    ...
  }},
  "key_cells": {{
    "A3": "what cell A3 contains",
    "G3": "what cell G3 contains",
    ...
  }},
  "formatting_notes": "any important formatting or structure notes"
}}

Return ONLY valid JSON:"""
        
        try:
            excel_structure_response = self.deepseek_api._make_request(excel_structure_prompt, max_tokens=2000)
            if excel_structure_response and 'choices' in excel_structure_response:
                content = excel_structure_response['choices'][0]['message']['content'].strip()
                # Clean JSON
                if content.startswith('```json'):
                    content = content[7:]
                if content.startswith('```'):
                    content = content[3:]
                if content.endswith('```'):
                    content = content[:-3]
                content = content.strip()
                
                import json
                excel_structure_parsed = json.loads(content)
                
                # Format structure as text for the fill prompt
                excel_structure_text = json.dumps(excel_structure_parsed, indent=2, ensure_ascii=False)
            else:
                # Fallback: create basic structure text
                excel_structure_text = f"""Excel Structure:
- Sheet: {target_sheet_name}
- Estimated header row: Row 5
- Estimated data start row: Row 7
- Content shown above"""
        except Exception as e:
            print(f"Warning: Could not parse Excel structure with DeepSeek: {e}")
            excel_structure_text = f"""Excel Structure:
- Sheet: {target_sheet_name}
- Content: {excel_text_content[:500]}"""
        
        # Step 2: Provide parsed PDF expenses + parsed Excel structure to DeepSeek for filling
        print("Requesting DeepSeek to fill Excel based on parsed data...")
        fill_instructions = self.deepseek_service.fill_excel_directly(
            parsed_expenses=expenses,
            excel_text_content=excel_text_content,
            excel_structure_text=excel_structure_text
        )
        
        if not fill_instructions:
            raise Exception("DeepSeek did not return fill instructions")
        
        # Step 3: Apply fill instructions to Excel
        print("Applying DeepSeek fill instructions to Excel...")
        
        # Open Excel file for writing
        wb = excel.Workbooks.Open(xls_path)
        try:
            ws = wb.Worksheets(target_sheet_name)
        except:
            ws = wb.Worksheets(1)
        
        # Get data start row from structure if available
        try:
            import json
            structure_info = json.loads(excel_structure_text)
            data_start_row = structure_info.get('data_start_row', 7)
        except:
            data_start_row = 7
        
        # Write fixed values first
        fixed_values = fill_instructions.get('fixed_values', {})
        for cell_ref, value in fixed_values.items():
            try:
                # Parse cell reference (e.g., "A3" -> row=3, col=A)
                col_letter = cell_ref[0]
                row_num = int(cell_ref[1:])
                col_num = self._letter_to_number(col_letter)
                ws.Cells(row_num, col_num).Value = value
            except Exception as e:
                print(f"  Warning: Could not write fixed value {cell_ref}={value}: {e}")
        
        # Write data rows
        data_rows = fill_instructions.get('data_rows', [])
        for row_data in data_rows:
            row_num = row_data.get('row', data_start_row)
            cells = row_data.get('cells', {})
            
            for col_letter, value in cells.items():
                try:
                    col_num = self._letter_to_number(col_letter)
                    ws.Cells(row_num, col_num).Value = value
                except Exception as e:
                    print(f"  Warning: Could not write cell {col_letter}{row_num}={value}: {e}")
            
            data_start_row = row_num + 1  # Next row
        
        # Autofit columns
        try:
            ws.Columns.AutoFit()
        except:
            pass
        
        wb.Save()
        wb.Close()
        print(f"Excel filled directly by DeepSeek. {len(data_rows)} rows written.")
    
    def _number_to_letter(self, col_num: int) -> str:
        """Convert column number (1, 2, 3) to letter (A, B, C)"""
        result = ""
        while col_num > 0:
            col_num -= 1
            result = chr(65 + (col_num % 26)) + result
            col_num //= 26
        return result


