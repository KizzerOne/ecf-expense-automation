"""Main entry point for ECF Expense Claim Automation Tool"""
import argparse
import sys
import os
from pathlib import Path
from src.config_loader import Config
from src.expense_processor import ExpenseProcessor
from src.excel_writer import ExcelWriter
from src.excel_writer_xls import ExcelWriterXls
import shutil
import tkinter as tk
from tkinter import filedialog
from src.progress_window import ProgressWindow
import threading

def select_folder_gui():
    """Open a GUI dialog to select a folder"""
    # Create a root window and hide it
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    root.attributes('-topmost', True)  # Bring dialog to front
    
    # Open folder selection dialog
    folder = filedialog.askdirectory(
        title='Select Folder Containing PDF Receipts',
        mustexist=True
    )
    
    root.destroy()  # Clean up
    return folder

def select_excel_template_gui():
    """Open a GUI dialog to select an Excel template file"""
    # Create a root window and hide it
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    root.attributes('-topmost', True)  # Bring dialog to front
    
    # Open file selection dialog for Excel files
    template_file = filedialog.askopenfilename(
        title='Select Excel Template File',
        filetypes=[
            ('Excel Files', '*.xls *.xlsx'),
            ('Excel 97-2003', '*.xls'),
            ('Excel 2007+', '*.xlsx'),
            ('All Files', '*.*')
        ],
        mustexist=True
    )
    
    root.destroy()  # Clean up
    return template_file if template_file else None

def convert_xlsx_to_xls(xlsx_path: str, xls_path: str):
    """Convert .xlsx file to .xls format using Excel COM"""
    try:
        import win32com.client as win32
        excel = win32.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        # Open .xlsx file
        wb = excel.Workbooks.Open(str(Path(xlsx_path).resolve()))
        
        # Save as .xls (Excel 97-2003 format)
        wb.SaveAs(str(Path(xls_path).resolve()), FileFormat=43)  # 43 = xlExcel8 (.xls)
        
        wb.Close()
        excel.Quit()
        return True
    except Exception as e:
        print(f"Error converting .xlsx to .xls: {e}")
        return False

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
    parser.add_argument(
        '--no-gui',
        action='store_true',
        help='Disable GUI folder selection dialog (use command line or config only)'
    )
    
    args = parser.parse_args()
    
    # For .exe mode: auto-detect current directory and find existing .xls files
    current_dir = Path.cwd()
    is_exe_mode = getattr(sys, 'frozen', False)  # Check if running as .exe
    
    # Load configuration (create default if not exists in exe mode)
    config_path = args.config
    if is_exe_mode and not Path(config_path).exists():
        # In .exe mode, use current directory as default
        config_path = current_dir / 'config.yaml'
        if not config_path.exists():
            # Create minimal default config for .exe
            default_config = {
                'input_directory': '.',
                'output_excel': './ECF.xls',
                'rename_files': True,
                'use_deepseek': True,
                'sheet_name': 'Expense Details',
                'date_format': '%Y-%m-%d',
                'currency': 'CNY',
                'knowledge_base_file': 'excel_format_knowledge.json',
                'autofit_columns': False,
                'api_log_file': 'logs/deepseek_api_calls.jsonl'
            }
            # Try to load with defaults, config_loader will handle missing file
            pass
    
    try:
        config = Config(config_path=config_path)
    except Exception as e:
        if is_exe_mode:
            # In exe mode, use sensible defaults
            class DefaultConfig:
                def __init__(self):
                    self.deepseek_api_key = None
                    # Try to load from environment
                    import os
                    self.deepseek_api_key = os.getenv('DEEPSEEK_API_KEY') or os.getenv('OPENAI_API_KEY')
                
                def get(self, key, default=None):
                    defaults = {
                        'input_directory': '.',
                        'output_excel': './ECF.xls',
                        'rename_files': True,
                        'use_deepseek': True,
                        'sheet_name': 'Expense Details',
                        'date_format': '%Y-%m-%d',
                        'currency': 'CNY',
                        'knowledge_base_file': 'excel_format_knowledge.json',
                        'autofit_columns': False,
                        'api_log_file': 'logs/deepseek_api_calls.jsonl'
                    }
                    return defaults.get(key, default)
            config = DefaultConfig()
            print(f"Running in standalone mode (no config.yaml found, using defaults)")
        else:
            print(f"Error loading configuration: {e}")
            sys.exit(1)
    
    # Override config with command line arguments
    # If --input is not provided and GUI is enabled, show folder selection dialog
    if not args.input and not args.no_gui:
        print("No input directory specified. Opening folder selection dialog...")
        try:
            selected_folder = select_folder_gui()
            if selected_folder:
                input_directory = selected_folder
                print(f"Selected folder: {input_directory}")
            else:
                print("No folder selected. Exiting.")
                sys.exit(0)
        except Exception as e:
            print(f"Error opening folder selection dialog: {e}")
            print("Please specify input directory using --input or set in config.yaml")
            sys.exit(1)
    else:
        # Use command line argument if provided, otherwise fall back to config
        input_directory = args.input or config.get('input_directory')
    
    output_excel = args.output or config.get('output_excel')
    
    # Resolve input directory first
    input_dir_path = Path(input_directory).resolve() if input_directory else None
    
    # Auto-detect existing .xls file in input directory (for both .exe and script mode)
    template_file = None
    if not args.output:
        # First, try to find .xls files in the input directory
        if input_dir_path and input_dir_path.exists():
            xls_files = list(input_dir_path.glob("*.xls"))
            # Find the original XLS (exclude _filled files)
            for xls_file in xls_files:
                if "_filled" not in xls_file.stem:
                    output_excel = str(xls_file)
                    print(f"Auto-detected existing XLS file in input directory: {xls_file.name}")
                    break
        
        # If not found in input directory, try current directory
        if not output_excel or output_excel == config.get('output_excel') or Path(output_excel).suffix.lower() == '.xlsx':
            current_dir = Path.cwd()
            xls_files = list(current_dir.glob("*.xls"))
            for xls_file in xls_files:
                if "_filled" not in xls_file.stem:
                    output_excel = str(xls_file)
                    print(f"Auto-detected existing XLS file in current directory: {xls_file.name}")
                    break
        
        # If still no .xls found, ask user to select a template
        if not output_excel or Path(output_excel).suffix.lower() == '.xlsx':
            if input_dir_path and input_dir_path.exists():
                # Ask user to select a template file
                if not args.no_gui:
                    print("No existing .xls file found. Please select an Excel template file...")
                    try:
                        template_file = select_excel_template_gui()
                        if template_file and Path(template_file).exists():
                            # Copy template to input directory with a new name
                            dir_name = input_dir_path.name
                            template_path = Path(template_file)
                            
                            # Determine output format based on template
                            if template_path.suffix.lower() == '.xlsx':
                                # Convert .xlsx to .xls for output
                                output_excel = str(input_dir_path / f"{dir_name}.xls")
                                print(f"Template selected: {template_path.name}")
                                print(f"Will create new file: {Path(output_excel).name} (converted from .xlsx template)")
                            else:
                                # Use .xls template directly
                                output_excel = str(input_dir_path / f"{dir_name}.xls")
                                print(f"Template selected: {template_path.name}")
                                print(f"Will create new file: {Path(output_excel).name}")
                        else:
                            print("No template selected. Exiting.")
                            sys.exit(0)
                    except Exception as e:
                        print(f"Error opening template selection dialog: {e}")
                        print("Please specify template using --output or set in config.yaml")
                        sys.exit(1)
                else:
                    # No GUI mode: use default name
                    dir_name = input_dir_path.name
                    output_excel = str(input_dir_path / f"{dir_name}.xls")
                    print(f"No existing .xls found and GUI disabled, will create: {Path(output_excel).name}")
            else:
                output_excel = str(Path.cwd() / "ECF.xls")
                print(f"No existing .xls found, will create: {Path(output_excel).name}")
    
    # Auto-detect for .exe mode
    if is_exe_mode:
        # Use current directory as input if not specified
        if not args.input and (not input_directory or input_directory == '.'):
            input_directory = '.'
    
    if not input_directory:
        print("Error: Input directory not specified. Use --input or set in config.yaml")
        sys.exit(1)
    
    # Resolve relative paths to current directory
    input_directory = str(Path(input_directory).resolve())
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
    
    # Check LLM API configuration (DeepSeek or Qwen)
    use_deepseek = config.get('use_deepseek', False)
    use_qwen = config.get('use_qwen', False)
    prefer_qwen = config.get('prefer_qwen', False)
    
    # Try to get API keys from config object or environment
    deepseek_key = None
    qwen_key = None
    
    if hasattr(config, 'deepseek_api_key'):
        deepseek_key = config.deepseek_api_key
    if not deepseek_key:
        deepseek_key = os.getenv('DEEPSEEK_API_KEY') or os.getenv('OPENAI_API_KEY')
        if deepseek_key and hasattr(config, 'deepseek_api_key'):
            config.deepseek_api_key = deepseek_key
    
    if hasattr(config, 'qwen_api_key'):
        qwen_key = config.qwen_api_key
    if not qwen_key:
        qwen_key = os.getenv('QWEN_API_KEY') or os.getenv('DASHSCOPE_API_KEY')
        if qwen_key and hasattr(config, 'qwen_api_key'):
            config.qwen_api_key = qwen_key
    
    # Determine which API to use
    has_llm_api = False
    if prefer_qwen and qwen_key:
        has_llm_api = True
        masked_key = qwen_key[:10] + "..." + qwen_key[-5:] if len(qwen_key) > 15 else "***"
        print(f"Using Qwen API (Alibaba Cloud DashScope) for intelligent extraction (Key: {masked_key})")
    elif use_deepseek and deepseek_key:
        has_llm_api = True
        masked_key = deepseek_key[:10] + "..." + deepseek_key[-5:] if len(deepseek_key) > 15 else "***"
        print(f"Using DeepSeek API for intelligent extraction (Key: {masked_key})")
    elif use_qwen and qwen_key:
        has_llm_api = True
        masked_key = qwen_key[:10] + "..." + qwen_key[-5:] if len(qwen_key) > 15 else "***"
        print(f"Using Qwen API (Alibaba Cloud DashScope) for intelligent extraction (Key: {masked_key})")
    elif (use_deepseek or use_qwen) and not (deepseek_key or qwen_key):
        print("WARNING: LLM API enabled but no API key found!")
        print("   For DeepSeek: Set DEEPSEEK_API_KEY environment variable or create .env file")
        print("   For Qwen: Set QWEN_API_KEY or DASHSCOPE_API_KEY environment variable or create .env file")
        print("   .env file should be in the same directory as the executable")
        print("   Format: DEEPSEEK_API_KEY=your_api_key_here")
        print("   Format: QWEN_API_KEY=your_api_key_here")
        if rename_only or rename_files:
            print("   File renaming requires an LLM API!")
            sys.exit(1)
        print("   Falling back to rule-based parsers only")
    else:
        if rename_only or rename_files:
            print("ERROR: File renaming requires an LLM API (DeepSeek or Qwen) to be enabled!")
            print("   Set 'use_deepseek: true' or 'use_qwen: true' in config.yaml and provide API key")
            sys.exit(1)
        print("Using rule-based parsers (LLM API disabled in config)")
    
    print("-" * 60)
    
    # Create progress window (runs in main thread, updates via root.update())
    progress_window = None
    if not args.no_gui:
        try:
            progress_window = ProgressWindow("Processing Expenses")
            # Update the window to make it appear
            progress_window.root.update()
        except Exception as e:
            print(f"Warning: Could not create progress window: {e}")
            progress_window = None
    
    try:
        # Initialize processor
        if progress_window:
            progress_window.update_progress(5, "Initializing processor...")
        processor = ExpenseProcessor(config)
        if progress_window:
            progress_window.process_events()
        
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
        if progress_window:
            progress_window.update_progress(5, "Scanning PDF files...")
        
        # Create progress callback for file processing
        def file_progress_callback(current, total, filename):
            """Callback to update progress during file processing"""
            if progress_window:
                # Map to 5-45% range (40% for PDF processing)
                base_progress = 5
                progress_range = 40
                progress = base_progress + (current / total) * progress_range
                progress_window.update_file_progress(current, total, filename, "Processing PDFs")
        
        expenses = processor.process_directory(input_directory, rename_files=False, progress_callback=file_progress_callback)
        if progress_window:
            progress_window.process_events()
        
        if not expenses:
            print("No expenses found or processed. Exiting.")
            if progress_window:
                progress_window.show_completion("No expenses found", "No PDF files were processed.")
                import time
                time.sleep(2)  # Give time for message box to appear
            return
        
        # STEP 2: Sort expenses by category order (Transportation → Meals → Mobile → Others)
        if progress_window:
            progress_window.update_progress(50, f"Sorting {len(expenses)} expenses by category...")
        order_map = { 'transportation': 0, 'meals': 1, 'mobile': 2 }
        def sort_key(e):
            cat = (e.get('category') or '').lower()
            return order_map.get(cat, 3)
        expenses.sort(key=sort_key)
        print(f"Sorted {len(expenses)} expenses by category: Transportation → Meals → Mobile → Others")
        
        # STEP 3: Assign final bill numbers sequentially (B1, B2, B3...)
        # Each expense gets one bill number, DiDi pairs share the same number for both files
        if progress_window:
            progress_window.update_progress(55, "Assigning bill numbers...")
        for idx, expense in enumerate(expenses, start=1):
            expense['receipt_number'] = f"B{idx}"
        print(f"Assigned bill numbers: B1 to B{len(expenses)}")
        
        print("-" * 60)
        print(f"Successfully processed {len(expenses)} receipts/invoices")
        print("-" * 60)
        
        # Write to Excel (supports .xls via COM)
        # If a template was selected, copy it to the input directory first
        if template_file and Path(template_file).exists():
            template_path = Path(template_file)
            output_excel_path = Path(output_excel)
            
            # Copy template to input directory
            try:
                if template_path.suffix.lower() == '.xlsx':
                    # For .xlsx templates, copy and convert to .xls
                    temp_xlsx = output_excel_path.with_suffix('.xlsx')
                    shutil.copy2(template_path, temp_xlsx)
                    print(f"Copied template {template_path.name} to {temp_xlsx.name}")
                    
                    # Convert .xlsx to .xls using Excel COM
                    print(f"Converting .xlsx template to .xls format...")
                    if convert_xlsx_to_xls(str(temp_xlsx), str(output_excel_path)):
                        print(f"Successfully converted to {output_excel_path.name}")
                        # Clean up temporary .xlsx file
                        try:
                            temp_xlsx.unlink()
                        except:
                            pass
                        output_excel = str(output_excel_path)
                    else:
                        print(f"Warning: Could not convert .xlsx to .xls, will try to use .xlsx directly")
                        output_excel = str(temp_xlsx)
                else:
                    # Direct copy for .xls templates
                    shutil.copy2(template_path, output_excel_path)
                    print(f"Copied template {template_path.name} to {output_excel_path.name}")
                    output_excel = str(output_excel_path)
            except Exception as e:
                print(f"Warning: Could not copy template: {e}")
                print(f"Will try to use template directly: {template_path}")
                # Fallback: use template directly
                output_excel = str(template_path)
        
        # Force .xls format to preserve template formatting
        output_excel_path = Path(output_excel)
        if output_excel_path.suffix.lower() == '.xlsx':
            # Convert .xlsx to .xls
            output_excel = str(output_excel_path.with_suffix('.xls'))
            print(f"Converting output format from .xlsx to .xls to preserve template formatting")
        
        if Path(output_excel).suffix.lower() == '.xls':
            if progress_window:
                progress_window.update_progress(60, "Preparing Excel file...")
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

            # Pass LLM API for structure analysis (DeepSeek or Qwen)
            llm_api_for_writer = None
            if processor.llm_api:
                llm_api_for_writer = processor.llm_api
            # Create progress callback for Excel writing
            def excel_progress_callback(current, total, expense_info=""):
                """Callback to update progress during Excel writing"""
                if progress_window:
                    # Map to 50-85% range (35% for Excel writing)
                    base_progress = 50
                    progress_range = 35
                    progress = base_progress + (current / total) * progress_range
                    if expense_info:
                        progress_window.update_file_progress(current, total, expense_info, "Writing to Excel")
                    else:
                        progress_window.update_progress(progress, f"Writing to Excel: {current} of {total} expenses")
            
            if progress_window:
                progress_window.update_progress(50, f"Preparing to write {len(expenses)} expenses to Excel...")
            xls_writer = ExcelWriterXls(
                sheet_name=config.get('sheet_name', 'Expense Details'),
                deepseek_api=llm_api_for_writer,  # Accepts either DeepSeek or Qwen API
                knowledge_base_path=config.get('knowledge_base_file', 'excel_format_knowledge.json'),
                autofit_columns=config.get('autofit_columns', False)  # Disable by default to preserve format
            )
            xls_writer.write_expenses_to_xls(target_xls_path, expenses, progress_callback=excel_progress_callback)
            if progress_window:
                progress_window.update_progress(85, "Excel file written successfully")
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
                total_files_to_rename = sum(len(exp.get('_source_files', [])) for exp in expenses)
                current_file = 0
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
                                    # Update progress
                                    current_file += 1
                                    if progress_window:
                                        # Map to 85-95% range (10% for renaming)
                                        base_progress = 85
                                        progress_range = 10
                                        progress = base_progress + (current_file / total_files_to_rename) * progress_range if total_files_to_rename > 0 else 85
                                        progress_window.update_file_progress(current_file, total_files_to_rename, file_path_obj.name, "Renaming files")
                                    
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
        
        # Show completion message
        if progress_window:
            output_file_name = Path(output_excel).name
            # Try to find the _filled version if it exists
            output_dir = Path(output_excel).parent
            filled_files = list(output_dir.glob("*_filled.xls"))
            if filled_files:
                output_file_name = filled_files[0].name
            summary_text = f"Total receipts: {len(expenses)}\nTotal amount: {total_amount:.2f} {config.get('currency', 'CNY')}\n\nOutput file: {output_file_name}"
            progress_window.show_completion("Processing Complete!", summary_text)
            # Keep window open for a bit to show completion
            import time
            time.sleep(1)
        
    except Exception as e:
        print(f"\nError: {str(e)}")
        import traceback
        traceback.print_exc()
        if progress_window:
            progress_window.show_completion("Error occurred", f"An error occurred during processing:\n\n{str(e)}")
        sys.exit(1)

if __name__ == "__main__":
    main()



