"""Main expense processing logic"""
from pathlib import Path
from typing import List, Dict, Optional
from .pdf_extractor import PDFExtractor
from .deepseek_api import DeepSeekAPI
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
        
        # Initialize DeepSeek API and Service if configured
        self.deepseek_api = None
        self.deepseek_service = None
        if config.get('use_deepseek') and hasattr(config, 'deepseek_api_key') and config.deepseek_api_key:
            self.deepseek_api = DeepSeekAPI(
                api_key=config.deepseek_api_key,
                model=config.get('deepseek_model', 'deepseek-chat'),
                api_url=config.get('deepseek_api_url', 'https://api.deepseek.com/v1/chat/completions'),
                monitor=self.api_monitor  # Pass monitor to track API calls
            )
            # Initialize service layer with optional caching
            enable_cache = config.get('deepseek_cache', False)
            self.deepseek_service = DeepSeekService(self.deepseek_api, enable_cache=enable_cache)
        
        # Initialize file renamer if DeepSeek is available
        self.file_renamer = None
        if self.deepseek_api:
            self.file_renamer = FileRenamer(self.deepseek_api, config)
        
        # Initialize Transportation matcher for ALL transportation expenses (DiDi and others)
        # All transportation expenses use the same processing with LocationA-LocationB description format
        # Note: TransportationMatcher uses self.deepseek_api which already has the monitor attached
        self.transportation_matcher = None
        if self.deepseek_api:
            self.transportation_matcher = TransportationMatcher(self.deepseek_api)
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
    
    def process_directory(self, directory: str, rename_files: bool = False) -> List[Dict]:
        """
        Process all PDFs in a directory - extracts data only, no renaming
        Renaming happens after Excel is filled, using Excel data
        
        Args:
            directory: Directory containing PDF files
            rename_files: Ignored - renaming happens after Excel filling
            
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
        
        # Try DeepSeek Service first if available (preferred method)
        if self.deepseek_service:
            try:
                # Load knowledge base for context
                kb = ExcelKnowledgeBase()
                knowledge = kb.load_knowledge()
                
                # Use smart extraction with context
                expense_data = self.deepseek_service.smart_extract_with_context(
                    pdf_text=pdf_text,
                    filename=filename,
                    knowledge_base=knowledge,
                    previous_expenses=None  # Could pass previous expenses for pattern learning
                )
                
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
                # Fallback to old method if service fails
                pass
        
        # Fallback: Try DeepSeek API directly if available (legacy method)
        if self.deepseek_api:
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
                print(f"\nALERT: DeepSeek API call failed for {filename}")
                print(f"   Error: {error_msg}")
                print(f"   Falling back to rule-based parser...\n")
        
        # Fallback to rule-based parser
        parser = self._select_parser(filename)
        expense_data = parser.parse(pdf_text, filename)
        
        return expense_data if expense_data.get('amount') else None
    
    def _show_api_failure_summary(self):
        """Show summary of API failures at the end"""
        if self.api_failure_count > 0:
            print("\n" + "=" * 60)
            print("DEEPSEEK API FAILURE SUMMARY")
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
                response = self.deepseek_api._make_request(enhanced_prompt, max_tokens=2000)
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
                    
                    import json
                    extracted = json.loads(content)
                    
                    # Map to standard format
                    mapped_data = {
                        'date': extracted.get('receipt_date') or extracted.get('date'),
                        'vendor': extracted.get('vendor_name') or extracted.get('vendor'),
                        'description': extracted.get('description'),
                        'amount': extracted.get('total_amount') or extracted.get('amount_excluding_vat') or extracted.get('amount'),
                        'category': extracted.get('expense_type') or extracted.get('category'),
                        'invoice_number': extracted.get('invoice_number'),
                        'currency': 'CNY'
                    }
                    
                    return mapped_data if mapped_data.get('amount') else None
            except Exception as e:
                # Fallback to standard extraction
                pass
        
        # Fallback to standard extraction
        return self.deepseek_api.extract_expense_info(pdf_text, filename) if self.deepseek_api else None
    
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


