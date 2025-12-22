"""Main expense processing logic"""
import json
import re
import traceback
from pathlib import Path
from typing import List, Dict, Optional
from .pdf_extractor import PDFExtractor
from .deepseek_api import DeepSeekAPI
from .qwen_api import QwenAPI
from .deepseek_service import DeepSeekService
from .config_loader import Config
from .file_renamer import FileRenamer
from .parsers import (
    GenericParser, DidiParser, YueDaoParser,
    CoffeeParser, MobileParser
)
from .normalization import normalize_expense
from .excel_knowledge_base import ExcelKnowledgeBase
from .transportation_matcher import TransportationMatcher

class ExpenseProcessor:
    """Main processor for expense receipts and invoices"""
    
    def __init__(self, config: Config):
        """
        Initialize expense processor
        
        Args:
            config: Configuration object
        """
        self.config = config
        self.pdf_extractor = PDFExtractor()
        
        # Track API failures
        self.api_failures = []
        self.api_success_count = 0
        self.api_failure_count = 0
        
        # Initialize API monitor
        from .api_monitor import APIMonitor
        log_file = config.get('api_log_file', 'logs/deepseek_api_calls.jsonl')
        self.api_monitor = APIMonitor(log_file=log_file)
        
        # Initialize LLM API (DeepSeek or Qwen) and Service
        self.llm_api = None  # Unified API instance (DeepSeek or Qwen)
        self.deepseek_api = None  # Keep for backward compatibility
        self.qwen_api = None
        self.llm_service = None  # Unified service instance
        self.deepseek_service = None  # Keep for backward compatibility
        
        # Determine which API to use based on config
        prefer_qwen = config.get('prefer_qwen', False)
        use_qwen = config.get('use_qwen', False)
        use_deepseek = config.get('use_deepseek', True)
        
        # Check for API keys
        deepseek_key = getattr(config, 'deepseek_api_key', '') if hasattr(config, 'deepseek_api_key') else ''
        qwen_key = getattr(config, 'qwen_api_key', '') if hasattr(config, 'qwen_api_key') else ''
        
        # Initialize Qwen API if preferred or as fallback
        if (prefer_qwen or use_qwen) and qwen_key:
            try:
                model_fallbacks = config.get('qwen_model_fallbacks', None)
                self.qwen_api = QwenAPI(
                    api_key=qwen_key,
                    model=config.get('qwen_model', 'qwen-plus'),
                    api_url=config.get('qwen_api_url', 'https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions'),
                    monitor=self.api_monitor,
                    model_fallbacks=model_fallbacks
                )
                self.llm_api = self.qwen_api
                enable_cache = config.get('qwen_cache', False)
                self.llm_service = DeepSeekService(self.qwen_api, enable_cache=enable_cache)
                self.deepseek_service = self.llm_service  # For backward compatibility
                print("Using Qwen API (Alibaba Cloud DashScope)")
            except Exception as e:
                print(f"Warning: Failed to initialize Qwen API: {e}")
                self.qwen_api = None
        
        # Initialize DeepSeek API if not using Qwen or as primary
        if not self.llm_api and use_deepseek and deepseek_key:
            try:
                model_fallbacks = config.get('deepseek_model_fallbacks', None)
                self.deepseek_api = DeepSeekAPI(
                    api_key=deepseek_key,
                    model=config.get('deepseek_model', 'deepseek-chat'),
                    api_url=config.get('deepseek_api_url', 'https://api.deepseek.com/v1/chat/completions'),
                    monitor=self.api_monitor,
                    model_fallbacks=model_fallbacks
                )
                self.llm_api = self.deepseek_api
                enable_cache = config.get('deepseek_cache', False)
                self.llm_service = DeepSeekService(self.deepseek_api, enable_cache=enable_cache)
                self.deepseek_service = self.llm_service  # For backward compatibility
                print("Using DeepSeek API")
            except Exception as e:
                print(f"Warning: Failed to initialize DeepSeek API: {e}")
                self.deepseek_api = None
        
        # Initialize Qwen as fallback if DeepSeek is primary but Qwen is available
        if self.llm_api and not self.qwen_api and use_qwen and qwen_key:
            try:
                model_fallbacks = config.get('qwen_model_fallbacks', None)
                self.qwen_api = QwenAPI(
                    api_key=qwen_key,
                    model=config.get('qwen_model', 'qwen-plus'),
                    api_url=config.get('qwen_api_url', 'https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions'),
                    monitor=self.api_monitor,
                    model_fallbacks=model_fallbacks
                )
                print("Qwen API initialized as fallback")
            except Exception as e:
                print(f"Warning: Failed to initialize Qwen API as fallback: {e}")
                self.qwen_api = None
        
        # Initialize file renamer if LLM API is available
        self.file_renamer = None
        if self.llm_api:
            self.file_renamer = FileRenamer(self.llm_api, config)
        
        # Initialize Transportation matcher for ALL transportation expenses (DiDi and others)
        # All transportation expenses use the same processing with LocationA-LocationB description format
        self.transportation_matcher = None
        if self.llm_api:
            self.transportation_matcher = TransportationMatcher(self.llm_api)
            # Load learned matching knowledge
            try:
                kb = ExcelKnowledgeBase()
                knowledge = kb.load_knowledge() or {}
                if 'transportation_matching' in knowledge:
                    self.transportation_matcher.matching_knowledge = knowledge['transportation_matching']
            except Exception:
                pass
        
        # Initialize parsers
        self.parsers = {
            'didi': DidiParser(),
            'yuedao': YueDaoParser(),
            'coffee': CoffeeParser(),
            'mobile': MobileParser(),
            'generic': GenericParser()
        }
    
    def rename_files_in_directory(self, directory: str) -> Dict[str, str]:
        """
        Rename all PDF files in a directory based on extracted content
        
        Args:
            directory: Directory containing PDF files
            
        Returns:
            Dictionary mapping old filenames to new filenames
        """
        if not self.file_renamer:
            print("WARNING: File renaming requires DeepSeek API to be configured")
            return {}
        
        pdf_files = self.pdf_extractor.find_pdfs(directory)
        renamed_files = {}
        
        print(f"Found {len(pdf_files)} PDF files to rename...")
        print("Using DeepSeek API to extract content and generate descriptive filenames...")
        print("-" * 60)
        
        for pdf_path in pdf_files:
            try:
                original_path = Path(pdf_path)
                original_name = original_path.name
                
                # Extract text
                pdf_text = self.pdf_extractor.extract_text(pdf_path)
                
                # Rename using DeepSeek
                new_path = self.file_renamer.rename_pdf_with_deepseek(pdf_path, pdf_text)
                
                if new_path:
                    renamed_files[original_name] = Path(new_path).name
                
            except Exception as e:
                print(f"ERROR renaming {Path(pdf_path).name}: {str(e)}")
        
        print("-" * 60)
        print(f"Renamed {len(renamed_files)} out of {len(pdf_files)} files")
        
        return renamed_files
    
    def process_directory(self, directory: str, rename_files: bool = False, progress_callback=None) -> List[Dict]:
        """
        Process all PDFs in a directory - extracts data only, no renaming
        Renaming happens after Excel is filled, using Excel data
        
        Args:
            directory: Directory containing PDF files
            rename_files: Ignored - renaming happens after Excel filling
            progress_callback: Optional callback function(current, total, filename) for progress updates
            
        Returns:
            List of parsed expense dictionaries with _source_files tracking original PDF paths
        """
        pdf_files = self.pdf_extractor.find_pdfs(directory)
        expenses = []
        
        # Reset counters
        self.api_failures = []
        self.api_success_count = 0
        self.api_failure_count = 0
        
        print(f"Found {len(pdf_files)} PDF files to process...")
        if rename_files:
            print("File renaming is enabled - files will be renamed based on extracted content")
        
        # Sort files by category BEFORE processing to ensure correct order
        # Quick category detection from filename or content
        def get_file_category_hint(pdf_path):
            """Quickly detect category from filename"""
            filename_lower = Path(pdf_path).name.lower()
            if 'didi' in filename_lower or '滴滴' in filename_lower or 'transportation' in filename_lower or 'transport' in filename_lower:
                return 'transportation'
            elif 'meal' in filename_lower or 'restaurant' in filename_lower or 'coffee' in filename_lower:
                return 'meals'
            elif 'mobile' in filename_lower or 'phone' in filename_lower:
                return 'mobile'
            return 'other'
        
        # Sort files by category order: Transportation, Meals, Mobile, Others
        category_order = {'transportation': 0, 'meals': 1, 'mobile': 2, 'other': 3}
        pdf_files.sort(key=lambda f: category_order.get(get_file_category_hint(f), 3))
        
        print(f"Files sorted by category order: Transportation -> Meals -> Mobile -> Others")
        
        # DO NOT assign bill numbers yet - will be assigned after sorting expenses
        # We only track files and extract data here
        
        # Match ALL transportation invoice-travel pairs (DiDi and others - same processing)
        transport_pairs = {}
        processed_pdfs = set()  # Track which PDFs we've already processed
        
        if self.transportation_matcher:
            transport_pairs = self.transportation_matcher.match_transportation_pairs(pdf_files)
            if transport_pairs:
                print(f"Found {len(transport_pairs)} transportation invoice-travel pairs to combine")
                for pair_key, (inv_path, trav_path) in transport_pairs.items():
                    if inv_path and trav_path:
                        print(f"  Pair {pair_key}: {Path(inv_path).name} + {Path(trav_path).name}")
            else:
                print("  No transportation pairs detected (files may not match expected patterns)")
        
        observed_addresses = []
        # Track progress: count unique expenses (pairs count as 1 expense, single files count as 1 expense)
        # Each pair uses 2 files but creates 1 expense, so: total = total_files - pairs_count
        total_expenses = len(pdf_files) - len(transport_pairs) if transport_pairs else len(pdf_files)
        current_expense = 0
        
        for pdf_path in pdf_files:
            # Skip if already processed as part of a transportation pair
            if str(pdf_path) in processed_pdfs:
                continue
            
            # Check if this PDF is part of a transportation pair
            pdf_name = Path(pdf_path).name
            is_transport_pair_member = False
            pair_key = None
            
            # Check all pairs to see if this file is in any pair
            # Normalize paths for comparison (use absolute paths)
            if self.transportation_matcher and transport_pairs:
                pdf_path_normalized = str(Path(pdf_path).resolve())
                for key, (inv_path, trav_path) in transport_pairs.items():
                    inv_normalized = str(Path(inv_path).resolve())
                    trav_normalized = str(Path(trav_path).resolve())
                    if inv_normalized == pdf_path_normalized or trav_normalized == pdf_path_normalized:
                        is_transport_pair_member = True
                        pair_key = key
                        break
            
            if is_transport_pair_member:
                # Process transportation pair (invoice + travel details)
                invoice_path, travel_path = transport_pairs[pair_key]
                
                if invoice_path and travel_path:
                    # Update progress for pair
                    current_expense += 1
                    if progress_callback:
                        pair_name = f"{Path(invoice_path).name} + {Path(travel_path).name}"
                        progress_callback(current_expense, total_expenses, pair_name)
                    
                    try:
                        # Process invoice
                        invoice_data = self.process_pdf(invoice_path, rename_file=False)
                        # Process travel details
                        travel_data = self.process_pdf(travel_path, rename_file=False)
                        
                        # Extract raw travel text efficiently for description formatting
                        # Extract more text to ensure all trips are captured
                        travel_text = None
                        if self.pdf_extractor:
                            try:
                                travel_text = self.pdf_extractor.extract_text(str(travel_path))[:5000]
                            except Exception:
                                pass
                        
                        if invoice_data and travel_data:
                            # Combine using transportation matcher (pass travel_text for efficient formatting)
                            combined = self.transportation_matcher.combine_transportation_data(
                                invoice_data, travel_data, travel_text=travel_text
                            )
                            
                            # Apply normalization
                            combined = normalize_expense(combined)
                            
                            # Collect addresses
                            for addr_field in ['from_location', 'to_location', 'pickup_location', 'dropoff_location', 'address']:
                                if combined.get(addr_field):
                                    observed_addresses.append(str(combined.get(addr_field)))
                            
                            # Store file paths (will assign bill number after sorting)
                            # Index 0 = invoice, Index 1 = travel details
                            combined['_source_files'] = [str(invoice_path), str(travel_path)]
                            combined['_is_travel_file'] = {str(invoice_path): False, str(travel_path): True}  # Map to identify travel file
                            # Store individual file metadata for proper renaming
                            # Each file should use its own vendor/description when renaming
                            combined['_file_metadata'] = {
                                str(invoice_path): {
                                    'vendor': invoice_data.get('vendor', ''),
                                    'amount': invoice_data.get('amount') or invoice_data.get('total_amount', ''),
                                    'date': invoice_data.get('date', ''),
                                    'category': 'Transportation'
                                },
                                str(travel_path): {
                                    'vendor': travel_data.get('vendor', invoice_data.get('vendor', '')),  # Prefer travel vendor, fallback to invoice
                                    'amount': travel_data.get('amount') or invoice_data.get('total_amount', ''),
                                    'date': travel_data.get('date', invoice_data.get('date', '')),
                                    'category': 'Transportation',
                                    'is_travel': True
                                }
                            }
                            
                            expenses.append(combined)
                            processed_pdfs.add(str(invoice_path))
                            processed_pdfs.add(str(travel_path))
                            
                            print(f"OK Processed transportation pair: {Path(invoice_path).name} + {Path(travel_path).name} -> Combined into 1 expense")
                        else:
                            # Fallback: process individually
                            if invoice_data:
                                invoice_data = normalize_expense(invoice_data)
                                expenses.append(invoice_data)
                                processed_pdfs.add(str(invoice_path))
                            if travel_data:
                                travel_data = normalize_expense(travel_data)
                                expenses.append(travel_data)
                                processed_pdfs.add(str(travel_path))
                    except Exception as e:
                        print(f"ERROR processing transportation pair: {str(e)}")
                        # Fallback: process individually
                        try:
                            expense = self.process_pdf(pdf_path, rename_file=rename_files)
                            if expense:
                                expense = normalize_expense(expense)
                                expenses.append(expense)
                                processed_pdfs.add(str(pdf_path))
                        except Exception as e2:
                            print(f"ERROR processing {Path(pdf_path).name}: {str(e2)}")
            else:
                # Regular processing (non-DiDi pair)
                # Update progress
                current_expense += 1
                if progress_callback:
                    progress_callback(current_expense, total_expenses, Path(pdf_path).name)
                
                try:
                    expense = self.process_pdf(pdf_path, rename_file=False)  # Don't rename yet, we'll do it after assigning bill number
                    if expense:
                        # Apply normalization (mask vendors, English, VAT split, addresses)
                        expense = normalize_expense(expense)
                        
                        # Store file path (will assign bill number after sorting)
                        expense['_source_files'] = [str(pdf_path)]
                        
                        # Collect addresses for enrichment
                        for addr_field in ['from_location', 'to_location', 'pickup_location', 'dropoff_location', 'address']:
                            if expense.get(addr_field):
                                observed_addresses.append(str(expense.get(addr_field)))
                        
                        expenses.append(expense)
                        
                        print(f"OK Processed: {Path(pdf_path).name}")
                except Exception as e:
                    print(f"ERROR processing {Path(pdf_path).name}: {str(e)}")
        
        # Optionally enrich address abbreviations with DeepSeek Service and update knowledge
        try:
            if self.deepseek_service and observed_addresses:
                kb = ExcelKnowledgeBase()
                kb_data = kb.load_knowledge() or {}
                
                # Use service method for address learning
                unique_addresses = list(set(observed_addresses))
                known_mappings = kb_data.get('address_normalization', {}).get('abbreviations', {})
                
                enrichment = self.deepseek_service.learn_address_abbreviations(
                    unique_addresses,
                    known_mappings if known_mappings else None
                )
                
                if enrichment:
                    kb_data.setdefault('address_normalization', {})
                    kb_data['address_normalization'] = enrichment
                    kb.save_knowledge(kb_data)
        except Exception:
            pass

        # Show API failure summary if any
        self._show_api_failure_summary()
        
        return expenses
    
    def process_pdf(self, pdf_path: str, rename_file: bool = False) -> Optional[Dict]:
        """
        Process a single PDF file
        
        Args:
            pdf_path: Path to PDF file
            rename_file: Whether to rename the file based on content
            
        Returns:
            Dictionary with parsed expense information
        """
        # Extract text from PDF
        pdf_text = self.pdf_extractor.extract_text(pdf_path)
        filename = Path(pdf_path).name
        current_pdf_path = pdf_path
        
        # Try LLM Service first if available (preferred method - DeepSeek or Qwen)
        if self.llm_service:
            try:
                # Load knowledge base for context
                kb = ExcelKnowledgeBase()
                knowledge = kb.load_knowledge()
                
                # Use smart extraction with context
                expense_data = self.llm_service.smart_extract_with_context(
                    pdf_text=pdf_text,
                    filename=filename,
                    knowledge_base=knowledge,
                    previous_expenses=None  # Could pass previous expenses for pattern learning
                )
                
                # Normalize response fields - map different field names to standard format
                if expense_data:
                    # Map total_amount to amount if amount is missing
                    if 'total_amount' in expense_data and 'amount' not in expense_data:
                        expense_data['amount'] = expense_data['total_amount']
                    # Also check amount_excluding_vat + vat_amount if amount is missing
                    elif 'amount_excluding_vat' in expense_data and 'amount' not in expense_data:
                        amount_excl = expense_data.get('amount_excluding_vat', 0) or 0
                        vat = expense_data.get('vat_amount', 0) or 0
                        expense_data['amount'] = amount_excl + vat
                    # Normalize date field (receipt_date -> date)
                    if 'receipt_date' in expense_data and 'date' not in expense_data:
                        expense_data['date'] = expense_data['receipt_date']
                
                if expense_data and expense_data.get('amount'):
                    self.api_success_count += 1
                    
                    # Rename file if requested
                    if rename_file and self.file_renamer:
                        new_path = self.file_renamer.rename_pdf_with_deepseek(current_pdf_path, pdf_text)
                        if new_path:
                            current_pdf_path = new_path
                    
                    return expense_data
                else:
                    # API returned but no amount found
                    self.api_failure_count += 1
                    self.api_failures.append({
                        'file': filename,
                        'error': 'No amount extracted from response',
                        'type': 'parsing'
                    })
            except Exception as e:
                error_msg = str(e)
                # If it's a 400 error (bad request), try simpler extraction method
                if '400' in error_msg or 'Bad Request' in error_msg:
                    try:
                        # Fallback to simpler extraction without knowledge base
                        expense_data = self.llm_service.extract_expense_with_template(
                            pdf_text=pdf_text,
                            filename=filename,
                            template_name="standard"
                        )
                        
                        # Normalize response fields
                        if expense_data:
                            if 'total_amount' in expense_data and 'amount' not in expense_data:
                                expense_data['amount'] = expense_data['total_amount']
                            elif 'amount_excluding_vat' in expense_data and 'amount' not in expense_data:
                                amount_excl = expense_data.get('amount_excluding_vat', 0) or 0
                                vat = expense_data.get('vat_amount', 0) or 0
                                expense_data['amount'] = amount_excl + vat
                            if 'receipt_date' in expense_data and 'date' not in expense_data:
                                expense_data['date'] = expense_data['receipt_date']
                        
                        if expense_data and expense_data.get('amount'):
                            self.api_success_count += 1
                            if rename_file and self.file_renamer:
                                new_path = self.file_renamer.rename_pdf_with_deepseek(current_pdf_path, pdf_text)
                                if new_path:
                                    current_pdf_path = new_path
                            return expense_data
                    except Exception as e2:
                        # If fallback also fails, continue to next fallback method
                        pass
                # Continue to next fallback method
                pass
        
        # Fallback: Try LLM API directly if available (legacy method)
        if self.llm_api:
            try:
                # Use enhanced extraction with comprehensive rules
                expense_data = self._extract_with_comprehensive_rules(pdf_text, filename)
                if expense_data and expense_data.get('amount'):
                    self.api_success_count += 1
                    
                    # Rename file if requested
                    if rename_file and self.file_renamer:
                        new_path = self.file_renamer.rename_pdf_with_deepseek(current_pdf_path, pdf_text)
                        if new_path:
                            current_pdf_path = new_path
                    
                    return expense_data
                else:
                    # API returned but no amount found
                    self.api_failure_count += 1
                    self.api_failures.append({
                        'file': filename,
                        'error': 'No amount extracted from response',
                        'type': 'parsing'
                    })
            except Exception as e:
                # Track the failure
                self.api_failure_count += 1
                error_msg = str(e)
                error_type = 'unknown'
                
                if 'Authentication' in error_msg or '401' in error_msg:
                    error_type = 'authentication'
                elif 'Rate limit' in error_msg or '429' in error_msg:
                    error_type = 'rate_limit'
                elif 'Connection' in error_msg:
                    error_type = 'connection'
                elif 'timeout' in error_msg.lower():
                    error_type = 'timeout'
                elif 'HTTP' in error_msg:
                    error_type = 'http_error'
                
                self.api_failures.append({
                    'file': filename,
                    'error': error_msg,
                    'type': error_type
                })
                
                # Alert the user
                api_name = "Qwen" if self.qwen_api and self.llm_api == self.qwen_api else "DeepSeek"
                print(f"\nALERT: {api_name} API call failed for {filename}")
                print(f"   Error: {error_msg}")
                
                # Try Qwen as fallback if DeepSeek failed and Qwen is available
                if self.llm_api == self.deepseek_api and self.qwen_api:
                    try:
                        print(f"   Trying Qwen API as fallback...")
                        # Temporarily switch to Qwen
                        original_llm_api = self.llm_api
                        original_llm_service = self.llm_service
                        self.llm_api = self.qwen_api
                        self.llm_service = DeepSeekService(self.qwen_api, enable_cache=False)
                        
                        # Try extraction with Qwen
                        expense_data = self.llm_service.extract_expense_with_template(
                            pdf_text=pdf_text,
                            filename=filename,
                            template_name="standard"
                        )
                        
                        # Normalize response fields
                        if expense_data:
                            if 'total_amount' in expense_data and 'amount' not in expense_data:
                                expense_data['amount'] = expense_data['total_amount']
                            elif 'amount_excluding_vat' in expense_data and 'amount' not in expense_data:
                                amount_excl = expense_data.get('amount_excluding_vat', 0) or 0
                                vat = expense_data.get('vat_amount', 0) or 0
                                expense_data['amount'] = amount_excl + vat
                            if 'receipt_date' in expense_data and 'date' not in expense_data:
                                expense_data['date'] = expense_data['receipt_date']
                        
                        if expense_data and expense_data.get('amount'):
                            self.api_success_count += 1
                            print(f"   Qwen API fallback succeeded!")
                            # Restore original API
                            self.llm_api = original_llm_api
                            self.llm_service = original_llm_service
                            return expense_data
                        else:
                            # Restore original API
                            self.llm_api = original_llm_api
                            self.llm_service = original_llm_service
                    except Exception as qwen_error:
                        # Restore original API
                        if 'original_llm_api' in locals():
                            self.llm_api = original_llm_api
                        if 'original_llm_service' in locals():
                            self.llm_service = original_llm_service
                        print(f"   Qwen API fallback also failed: {qwen_error}")
                
                print(f"   Falling back to rule-based parser...\n")
        
        # Fallback to rule-based parser
        parser = self._select_parser(filename)
        expense_data = parser.parse(pdf_text, filename)
        
        return expense_data if expense_data.get('amount') else None
    
    def _show_api_failure_summary(self):
        """Show summary of API failures at the end"""
        if self.api_failure_count > 0:
            print("\n" + "=" * 60)
            print("LLM API FAILURE SUMMARY")
            print("=" * 60)
            print(f"Total API failures: {self.api_failure_count}")
            print(f"Total API successes: {self.api_success_count}")
            
            # Group failures by type
            failure_types = {}
            for failure in self.api_failures:
                failure_type = failure['type']
                if failure_type not in failure_types:
                    failure_types[failure_type] = []
                failure_types[failure_type].append(failure['file'])
            
            print("\nFailure breakdown:")
            for failure_type, files in failure_types.items():
                print(f"  {failure_type}: {len(files)} file(s)")
                if len(files) <= 5:
                    for file in files:
                        print(f"    - {file}")
                else:
                    for file in files[:3]:
                        print(f"    - {file}")
                    print(f"    ... and {len(files) - 3} more")
            
            # Show first error details for each type
            print("\nError details:")
            shown_types = set()
            for failure in self.api_failures:
                if failure['type'] not in shown_types:
                    print(f"  [{failure['type']}] {failure['error']}")
                    shown_types.add(failure['type'])
            
            print("\n" + "=" * 60)
            print("Note: All failed API calls were processed using rule-based parsers.")
            print("=" * 60 + "\n")
    
    def _extract_with_comprehensive_rules(self, pdf_text: str, filename: str) -> Optional[Dict]:
        """Extract expense info using comprehensive extraction rules from knowledge base"""
        # Load knowledge base to get extraction rules
        from .excel_knowledge_base import ExcelKnowledgeBase
        kb = ExcelKnowledgeBase()
        knowledge = kb.load_knowledge()
        
        if knowledge and 'extraction_rules' in knowledge:
            # Use comprehensive extraction rules
            extraction_rules = knowledge['extraction_rules']
            required_fields = extraction_rules.get('required_fields', [])
            
            # Build enhanced prompt with extraction rules
            rules_text = "\n".join([
                f"- {field['field_name']}: {field.get('extraction_method', 'extract from PDF')}"
                for field in required_fields[:8]  # Limit to avoid huge prompts
            ])
            
            enhanced_prompt = f"""Extract expense information from this PDF receipt using these specific rules:

EXTRACTION RULES:
{rules_text}

PDF CONTENT:
{pdf_text[:3000]}

FILENAME: {filename}

Extract ALL required fields according to the rules above. Return JSON with:
- receipt_date: date from PDF (YYYY-MM-DD format)
- invoice_number: invoice/receipt number
- vendor_name: name of vendor/merchant
- expense_type: category (Transportation, Meals, Mobile, etc.)
- amount_excluding_vat: amount before tax (if applicable)
- vat_amount: tax amount (if applicable)  
- total_amount: total amount including tax
- description: description or trip details

Return ONLY valid JSON:"""
            
            try:
                response = self.llm_api._make_request(enhanced_prompt, max_tokens=2000)
                content = None
                if response and 'choices' in response and len(response['choices']) > 0:
                    content = response['choices'][0]['message']['content'].strip()
                    # Clean JSON
                    if content.startswith('```json'):
                        content = content[7:]
                    if content.startswith('```'):
                        content = content[3:]
                    if content.endswith('```'):
                        content = content[:-3]
                    content = content.strip()
                    
                    extracted = json.loads(content)
                    
                    # Extract amount - try multiple field names and formats
                    amount_value = None
                    for field in ['total_amount', 'amount_excluding_vat', 'amount', 'total', 'price', 'sum']:
                        val = extracted.get(field)
                        if val is not None:
                            # Handle string amounts (e.g., "446.75" or "446.75 CNY")
                            if isinstance(val, str):
                                # Extract numeric value from string
                                num_match = re.search(r'[\d.]+', val.replace(',', ''))
                                if num_match:
                                    try:
                                        amount_value = float(num_match.group())
                                        break
                                    except (ValueError, AttributeError):
                                        pass
                            elif isinstance(val, (int, float)):
                                amount_value = float(val)
                                break
                    
                    # DEBUG: Log when amount extraction fails
                    if amount_value is None:
                        debug_dir = Path("logs")
                        debug_dir.mkdir(exist_ok=True)
                        debug_file = debug_dir / f"deepseek_response_debug_{filename.replace('/', '_').replace('\\', '_')}.json"
                        debug_info = {
                            'filename': filename,
                            'raw_response': content[:5000],  # First 5000 chars
                            'parsed_json': extracted,
                            'available_fields': list(extracted.keys()),
                            'amount_fields_checked': ['total_amount', 'amount_excluding_vat', 'amount', 'total', 'price', 'sum'],
                            'amount_field_values': {f: extracted.get(f) for f in ['total_amount', 'amount_excluding_vat', 'amount', 'total', 'price', 'sum']}
                        }
                        try:
                            with open(debug_file, 'w', encoding='utf-8') as f:
                                json.dump(debug_info, f, ensure_ascii=False, indent=2)
                            print(f"  DEBUG: Amount extraction failed for {filename}. Response saved to {debug_file}")
                        except Exception as debug_e:
                            print(f"  DEBUG: Could not save debug info: {debug_e}")
                    
                    # Map to standard format
                    mapped_data = {
                        'date': extracted.get('receipt_date') or extracted.get('date'),
                        'vendor': extracted.get('vendor_name') or extracted.get('vendor'),
                        'description': extracted.get('description'),
                        'amount': amount_value,
                        'category': extracted.get('expense_type') or extracted.get('category'),
                        'invoice_number': extracted.get('invoice_number'),
                        'currency': 'CNY'
                    }
                    
                    return mapped_data if mapped_data.get('amount') is not None else None
            except json.JSONDecodeError as e:
                # Log parsing error with raw response for debugging
                debug_dir = Path("logs")
                debug_dir.mkdir(exist_ok=True)
                debug_file = debug_dir / f"deepseek_json_error_{filename.replace('/', '_').replace('\\', '_')}.txt"
                try:
                    with open(debug_file, 'w', encoding='utf-8') as f:
                        f.write(f"Filename: {filename}\n")
                        f.write(f"JSON Decode Error: {e}\n")
                        f.write(f"\nResponse structure: {type(response).__name__}\n")
                        if response:
                            f.write(f"Response keys: {list(response.keys()) if isinstance(response, dict) else 'N/A'}\n")
                        if content:
                            f.write(f"\nRaw Response Content (first 10000 chars):\n")
                            f.write(f"{content[:10000]}\n")
                        else:
                            f.write(f"\nNo content extracted from response\n")
                    print(f"  DEBUG: JSON decode error for {filename}. Raw response saved to {debug_file}")
                except Exception as debug_e:
                    print(f"  DEBUG: Could not save debug info: {debug_e}")
                # Fallback to standard extraction
                pass
            except Exception as e:
                # Log other errors with context for debugging
                debug_dir = Path("logs")
                debug_dir.mkdir(exist_ok=True)
                debug_file = debug_dir / f"deepseek_error_{filename.replace('/', '_').replace('\\', '_')}.txt"
                try:
                    with open(debug_file, 'w', encoding='utf-8') as f:
                        f.write(f"Filename: {filename}\n")
                        f.write(f"Error Type: {type(e).__name__}\n")
                        f.write(f"Error Message: {e}\n")
                        f.write(f"\nTraceback:\n{traceback.format_exc()}\n")
                        if 'response' in locals() and response:
                            f.write(f"\nResponse structure: {type(response).__name__}\n")
                            f.write(f"Response keys: {list(response.keys()) if isinstance(response, dict) else str(response)[:1000]}\n")
                        if 'content' in locals() and content:
                            f.write(f"\nRaw Response Content (first 10000 chars):\n")
                            f.write(f"{content[:10000]}\n")
                    print(f"  DEBUG: Extraction error for {filename}. Details saved to {debug_file}")
                except Exception as debug_e:
                    print(f"  DEBUG: Could not save debug info: {debug_e}")
                # Fallback to standard extraction
                pass
        
        # Fallback to standard extraction
        return self.llm_api.extract_expense_info(pdf_text, filename) if self.llm_api else None
    
    def _select_parser(self, filename: str):
        """
        Select appropriate parser based on filename
        
        Args:
            filename: PDF filename
            
        Returns:
            Parser instance
        """
        filename_lower = filename.lower()
        
        if 'didi' in filename_lower or '滴滴' in filename_lower:
            return self.parsers['didi']
        elif 'yuedao' in filename_lower or '悦道' in filename_lower:
            return self.parsers['yuedao']
        elif 'coffee' in filename_lower:
            return self.parsers['coffee']
        elif 'mobile' in filename_lower:
            return self.parsers['mobile']
        else:
            return self.parsers['generic']


