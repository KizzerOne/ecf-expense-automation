"""Main entry point for ECF Expense Claim Automation Tool"""
import argparse
import sys
from pathlib import Path
from src.config_loader import Config
from src.expense_processor import ExpenseProcessor
from src.excel_writer import ExcelWriter
from src.excel_writer_xls import ExcelWriterXls
import shutil

def main():
    """Main function"""
    parser = argparse.ArgumentParser(
        description='ECF Expense Claim Automation Tool - Extract expense info from PDFs and fill Excel forms'
    )
    parser.add_argument(
        '--input',
        type=str,
        help='Input directory containing PDF receipts'
    )
    parser.add_argument(
        '--output',
        type=str,
        help='Output Excel file path'
    )
    parser.add_argument(
        '--config',
        type=str,
        default='config.yaml',
        help='Path to configuration file (default: config.yaml)'
    )
    parser.add_argument(
        '--rename',
        action='store_true',
        help='Rename PDF files based on extracted content'
    )
    parser.add_argument(
        '--rename-only',
        action='store_true',
        help='Only rename files, do not generate Excel output'
    )
    
    args = parser.parse_args()
    
    # Load configuration
    try:
        config = Config(config_path=args.config)
    except Exception as e:
        print(f"Error loading configuration: {e}")
        sys.exit(1)
    
    # Override config with command line arguments
    input_directory = args.input or config.get('input_directory')
    output_excel = args.output or config.get('output_excel')
    
    if not input_directory:
        print("Error: Input directory not specified. Use --input or set in config.yaml")
        sys.exit(1)
    
    if not Path(input_directory).exists():
        print(f"Error: Input directory does not exist: {input_directory}")
        sys.exit(1)
    
    print("=" * 60)
    print("ECF Expense Claim Automation Tool")
    print("=" * 60)
    print(f"Input directory: {input_directory}")
    print(f"Output file: {output_excel}")
    
    # Determine rename mode
    rename_files = args.rename or config.get('rename_files', False)
    rename_only = args.rename_only
    
    # Check DeepSeek API configuration
    if config.get('use_deepseek'):
        if hasattr(config, 'deepseek_api_key') and config.deepseek_api_key:
            masked_key = config.deepseek_api_key[:10] + "..." + config.deepseek_api_key[-5:] if len(config.deepseek_api_key) > 15 else "***"
            print(f"Using DeepSeek API for intelligent extraction (Key: {masked_key})")
        else:
            print("WARNING: DeepSeek API enabled but API key not found!")
            print("   Set DEEPSEEK_API_KEY environment variable or create .env file")
            if rename_only or rename_files:
                print("   File renaming requires DeepSeek API!")
                sys.exit(1)
            print("   Falling back to rule-based parsers only")
    else:
        if rename_only or rename_files:
            print("ERROR: File renaming requires DeepSeek API to be enabled!")
            print("   Set 'use_deepseek: true' in config.yaml and provide API key")
            sys.exit(1)
        print("Using rule-based parsers (DeepSeek API disabled in config)")
    
    print("-" * 60)
    
    try:
        # Initialize processor
        processor = ExpenseProcessor(config)
        
        # Handle rename-only mode
        if rename_only:
            print("\n" + "=" * 60)
            print("RENAME MODE: Renaming PDF files only")
            print("=" * 60)
            renamed_files = processor.rename_files_in_directory(input_directory)
            
            if renamed_files:
                print("\nRenamed files:")
                for old_name, new_name in renamed_files.items():
                    print(f"  {old_name} -> {new_name}")
            
            print("\n" + "=" * 60)
            print("Rename complete!")
            print("=" * 60)
            return
        
        # STEP 1: Process PDFs - Extract data only (no renaming yet)
        expenses = processor.process_directory(input_directory, rename_files=False)
        
        if not expenses:
            print("No expenses found or processed. Exiting.")
            return
        
        # STEP 2: Sort expenses by category order (Transportation → Meals → Mobile → Others)
        order_map = { 'transportation': 0, 'meals': 1, 'mobile': 2 }
        def sort_key(e):
            cat = (e.get('category') or '').lower()
            return order_map.get(cat, 3)
        expenses.sort(key=sort_key)
        print(f"Sorted {len(expenses)} expenses by category: Transportation → Meals → Mobile → Others")
        
        # STEP 3: Assign final bill numbers sequentially (B1, B2, B3...)
        # Each expense gets one bill number, DiDi pairs share the same number for both files
        for idx, expense in enumerate(expenses, start=1):
            expense['receipt_number'] = f"B{idx}"
        print(f"Assigned bill numbers: B1 to B{len(expenses)}")
        
        print("-" * 60)
        print(f"Successfully processed {len(expenses)} receipts/invoices")
        print("-" * 60)
        
        # Write to Excel (supports .xls via COM)
        if Path(output_excel).suffix.lower() == '.xls':
            print("Writing to .xls via Excel automation (no overwrite)...")
            # Find the XLS file in the directory (since name may change)
            output_dir = Path(output_excel).parent
            xls_files = list(output_dir.glob("*.xls"))
            
            # Find the original XLS (exclude _filled files)
            original_xls = None
            for xls_file in xls_files:
                if "_filled" not in xls_file.stem:
                    original_xls = xls_file
                    break
            
            if original_xls and original_xls.exists():
                # Create suffixed version that references the source file name
                source_name = original_xls.stem
                dest_xls = original_xls.with_name(f"{source_name}_filled{original_xls.suffix}")
                
                # Remove existing filled file if it exists (may be locked)
                if dest_xls.exists():
                    try:
                        dest_xls.unlink()
                    except Exception as e:
                        print(f"Warning: Could not remove existing filled file: {e}")
                        # Try with a timestamp suffix instead
                        from datetime import datetime
                        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                        dest_xls = original_xls.with_name(f"{source_name}_filled_{timestamp}{original_xls.suffix}")
                
                try:
                    shutil.copyfile(original_xls, dest_xls)
                    target_xls_path = str(dest_xls)
                    print(f"Found source XLS: {original_xls.name}")
                    print(f"Creating filled version: {dest_xls.name} (references source: {source_name})")
                except Exception as e:
                    print(f"Error copying file: {e}")
                    # Fallback: work directly on original (not recommended but will try)
                    print("Warning: Working on original file directly")
                    target_xls_path = str(original_xls)
            else:
                # Fallback: use the provided output path
                src_xls = Path(output_excel)
                source_name = src_xls.stem
                if src_xls.exists():
                    dest_xls = src_xls.with_name(f"{source_name}_filled{src_xls.suffix}")
                    shutil.copyfile(src_xls, dest_xls)
                    target_xls_path = str(dest_xls)
                    print(f"Using provided XLS: {src_xls.name}")
                    print(f"Creating filled version: {dest_xls.name} (references source: {source_name})")
                else:
                    # Create new file with suffix referencing the intended name
                    dest_xls = src_xls.with_name(f"{source_name}_filled{src_xls.suffix}")
                    target_xls_path = str(dest_xls)
                    print(f"Creating new XLS: {dest_xls.name} (references: {source_name})")

            # Pass DeepSeek API for structure analysis
            deepseek_api_for_writer = None
            if processor.deepseek_api:
                deepseek_api_for_writer = processor.deepseek_api
            xls_writer = ExcelWriterXls(
                sheet_name=config.get('sheet_name', 'Expense Details'),
                deepseek_api=deepseek_api_for_writer,
                knowledge_base_path=config.get('knowledge_base_file', 'excel_format_knowledge.json'),
                autofit_columns=config.get('autofit_columns', False)  # Disable by default to preserve format
            )
            xls_writer.write_expenses_to_xls(target_xls_path, expenses)
            source_ref = original_xls.name if original_xls and original_xls.exists() else Path(output_excel).name
            print(f"\nExpense data written to: {Path(target_xls_path).name}")
            print(f"  (Source file: {source_ref})")
            
            # STEP 4: Rename files using Excel data (after Excel is filled)
            # This ensures filenames match exactly what's in Excel
            if rename_files and processor.file_renamer:
                print("\n" + "=" * 60)
                print("Renaming files based on Excel data...")
                print("=" * 60)
                renamed_count = 0
                for expense in expenses:
                    source_files = expense.get('_source_files', [])
                    final_bill = expense.get('receipt_number', '')
                    
                    if source_files and final_bill:
                        # All files for this expense get the SAME bill number
                        # For DiDi pairs (2 files), both invoice and travel share the same bill number
                        for file_path in source_files:
                            try:
                                file_path_obj = Path(file_path)
                                if file_path_obj.exists():
                                    # Create rename data with data from Excel (expense list)
                                    rename_data = expense.copy()
                                    rename_data['receipt_number'] = final_bill
                                    
                                    # For transportation pairs, use file-specific metadata if available
                                    file_metadata = expense.get('_file_metadata', {})
                                    if str(file_path_obj) in file_metadata:
                                        # Merge file-specific metadata (vendor, amount, etc.) with expense data
                                        file_specific = file_metadata[str(file_path_obj)]
                                        rename_data.update(file_specific)
                                    
                                    # Rename file using Excel data
                                    processor.file_renamer.rename_pdf_with_expense_data(str(file_path_obj), rename_data)
                                    renamed_count += 1
                            except Exception as e:
                                print(f"  Warning: Could not rename {Path(file_path).name}: {e}")
                print(f"Renamed {renamed_count} file(s) - DiDi pairs share same bill number")
                print("File names now align with Excel bill numbers and order")
        else:
            excel_writer = ExcelWriter(
                output_path=output_excel,
                sheet_name=config.get('sheet_name', 'Expense Details')
            )
            
            # Check for template
            template_path = config.get('excel_template')
            if template_path and Path(template_path).exists():
                print(f"Using template: {template_path}")
                excel_writer.write_expenses(expenses, template_path=template_path)
            else:
                excel_writer.write_expenses(expenses)
            
            # STEP 4: Rename files using Excel data (for .xlsx files too)
            if rename_files and processor.file_renamer:
                print("\n" + "=" * 60)
                print("Renaming files based on Excel data...")
                print("=" * 60)
                renamed_count = 0
                for expense in expenses:
                    source_files = expense.get('_source_files', [])
                    final_bill = expense.get('receipt_number', '')
                    
                    if source_files and final_bill:
                        for file_path in source_files:
                            try:
                                file_path_obj = Path(file_path)
                                if file_path_obj.exists():
                                    rename_data = expense.copy()
                                    rename_data['receipt_number'] = final_bill
                                    processor.file_renamer.rename_pdf_with_expense_data(str(file_path_obj), rename_data)
                                    renamed_count += 1
                            except Exception as e:
                                print(f"  Warning: Could not rename {Path(file_path).name}: {e}")
                print(f"Renamed {renamed_count} file(s) - DiDi pairs share same bill number")
                print("File names now align with Excel bill numbers and order")
        
        print(f"\nExpense data written to: {output_excel}")
        print("\nSummary:")
        total_amount = sum(e.get('amount', 0) or 0 for e in expenses)
        print(f"  Total receipts: {len(expenses)}")
        print(f"  Total amount: {total_amount:.2f} {config.get('currency', 'CNY')}")
        
        # Print API usage summary if DeepSeek was used
        if processor.deepseek_api and processor.api_monitor:
            processor.api_monitor.print_summary()
        
        print("\n" + "=" * 60)
        print("Processing complete!")
        print("=" * 60)
        
    except Exception as e:
        print(f"\nError: {str(e)}")
        import traceback
        traceback.print_exc()
        sys.exit(1)

if __name__ == "__main__":
    main()


