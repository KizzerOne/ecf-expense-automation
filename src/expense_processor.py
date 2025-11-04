"""Main expense processing logic"""
import json
import re
import traceback
from pathlib import Path
from typing import List, Dict, Optional, Set, Tuple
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
    
    def _extract_duplicate_key_fields(self, pdf_path: str) -> Optional[Dict]:
        """
        Extract key identifying fields from PDF using DeepSeek for duplicate detection
        
        Args:
            pdf_path: Path to PDF file
            
        Returns:
            Dictionary with key identifying fields (vendor, amount, date, invoice_number) or None if extraction fails
        """
        try:
            # Extract text
            pdf_text = self.pdf_extractor.extract_text(pdf_path)
            if not pdf_text or len(pdf_text.strip()) < 10:
                return None
            
            filename = Path(pdf_path).name
            
            # Use DeepSeek to extract key identifying fields
            if self.deepseek_service:
                # Quick extraction focused on duplicate detection fields
                prompt = f"""Analyze this receipt/invoice PDF and extract ONLY the key identifying fields to detect duplicates.
These fields uniquely identify if two receipts are the same document (even if filenames differ).

PDF filename: {filename}
PDF text (first 3000 characters):
{pdf_text[:3000]}

Extract and return JSON with these fields:
{{
  "vendor": "vendor/merchant name (normalized)",
  "amount": numeric_amount_value,
  "date": "YYYY-MM-DD",
  "invoice_number": "invoice/receipt number if available, else null",
  "description": "brief description (first 50 chars)"
}}

IMPORTANT:
- vendor: Normalize to English if possible (e.g., "滴滴出行" -> "DiDi")
- amount: Extract the TOTAL amount as a numeric value (not text)
- date: Use YYYY-MM-DD format
- invoice_number: Extract if visible, use null if not found
- description: Brief description to help distinguish similar receipts

Return ONLY valid JSON, no additional text:"""
                
                try:
                    response = self.deepseek_api._make_request(prompt, max_tokens=500)
                    if response and 'choices' in response:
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
                        fields = json.loads(content)
                        
                        # Validate and normalize
                        result = {
                            'vendor': str(fields.get('vendor', '')).strip().lower() if fields.get('vendor') else None,
                            'amount': float(fields.get('amount', 0)) if fields.get('amount') else None,
                            'date': str(fields.get('date', '')).strip() if fields.get('date') else None,
                            'invoice_number': str(fields.get('invoice_number', '')).strip() if fields.get('invoice_number') else None,
                            'description': str(fields.get('description', '')).strip()[:50] if fields.get('description') else None
                        }
                        
                        # Must have at least vendor+amount+date to be useful for duplicate detection
                        if result['vendor'] and result['amount'] and result['date']:
                            return result
                except Exception as e:
                    # Fallback to rule-based extraction if DeepSeek fails
                    pass
            
            # Fallback: Use rule-based parser for key fields
            parser = self._select_parser(filename)
            expense_data = parser.parse(pdf_text[:2000], filename)
            
            if expense_data:
                return {
                    'vendor': str(expense_data.get('vendor', '')).strip().lower() if expense_data.get('vendor') else None,
                    'amount': float(expense_data.get('amount', 0)) if expense_data.get('amount') else None,
                    'date': str(expense_data.get('date', '')).strip() if expense_data.get('date') else None,
                    'invoice_number': str(expense_data.get('invoice_number', '')).strip() if expense_data.get('invoice_number') else None,
                    'description': str(expense_data.get('description', '')).strip()[:50] if expense_data.get('description') else None
                }
            
            return None
        except Exception as e:
            return None
    
    def _are_same_expense(self, fields1: Dict, fields2: Dict, threshold: float = 0.01) -> bool:
        """
        Determine if two expense records represent the same receipt/invoice
        
        Args:
            fields1: Key identifying fields from first PDF
            fields2: Key identifying fields from second PDF
            threshold: Amount difference threshold (default 0.01 for rounding differences)
            
        Returns:
            True if they appear to be the same expense
        """
        # Must have at least vendor, amount, and date to compare
        if not fields1.get('vendor') or not fields2.get('vendor'):
            return False
        if not fields1.get('amount') or not fields2.get('amount'):
            return False
        if not fields1.get('date') or not fields2.get('date'):
            return False
        
        # Compare vendor (normalized, case-insensitive)
        vendor1 = fields1['vendor'].lower().strip()
        vendor2 = fields2['vendor'].lower().strip()
        if vendor1 != vendor2:
            return False
        
        # Compare date (exact match required)
        if fields1['date'] != fields2['date']:
            return False
        
        # Compare amount (allow small difference for rounding)
        amount_diff = abs(float(fields1['amount']) - float(fields2['amount']))
        if amount_diff > threshold:
            return False
        
        # If invoice numbers are available, they must match
        inv1 = fields1.get('invoice_number')
        inv2 = fields2.get('invoice_number')
        if inv1 and inv2:
            if inv1.strip().lower() != inv2.strip().lower():
                return False
        
        # All key fields match - likely the same expense
        return True
    
    def detect_duplicates(self, pdf_files: List[str], delete_duplicates: bool = False) -> Tuple[List[str], Dict[str, List[str]], Dict[str, Dict]]:
        """
        Detect duplicate files using DeepSeek-based semantic comparison of expense data
        Also extracts and caches full expense data for reuse
        
        Args:
            pdf_files: List of PDF file paths
            
        Returns:
            Tuple of (unique_files, duplicates_map, extracted_data_cache) where:
            - unique_files: List of file paths to process (one per unique expense)
            - duplicates_map: Dictionary mapping expense key to list of files with that expense
            - extracted_data_cache: Dictionary mapping file_path -> extracted expense data (for reuse)
        """
        print("Checking for duplicate files using DeepSeek-based content analysis...")
        
        if not self.deepseek_service and not self.pdf_extractor:
            print("  Warning: DeepSeek API not available, cannot perform robust duplicate detection")
            print("  Processing all files (may result in duplicate expenses)")
            return pdf_files, {}, {}
        
        # Extract key identifying fields from each PDF
        # OPTIMIZATION: Also extract full expense data to avoid re-extraction later
        file_fields: Dict[str, Optional[Dict]] = {}  # file_path -> extracted_fields
        extracted_data_cache: Dict[str, Dict] = {}  # file_path -> full extracted expense data
        
        # Normalize all paths to absolute for consistent cache keys
        pdf_files_normalized = [str(Path(p).resolve()) for p in pdf_files]
        
        print(f"  Extracting expense data from {len(pdf_files)} files (will reuse for duplicate detection and main processing)...")
        for pdf_path in pdf_files_normalized:
            try:
                # OPTIMIZATION: Extract full expense data once, extract key fields from it
                # This avoids making two separate API calls per file
                if self.deepseek_service:
                    pdf_text = self.pdf_extractor.extract_text(pdf_path)
                    filename = Path(pdf_path).name
                    
                    # Extract full expense data
                    kb = ExcelKnowledgeBase()
                    knowledge = kb.load_knowledge()
                    full_expense_data = self.deepseek_service.smart_extract_with_context(
                        pdf_text=pdf_text,
                        filename=filename,
                        knowledge_base=knowledge,
                        previous_expenses=None
                    )
                    
                    if full_expense_data:
                        # Cache full data for reuse
                        extracted_data_cache[pdf_path] = full_expense_data
                        
                        # Extract key fields from full data for duplicate detection
                        fields = {
                            'vendor': str(full_expense_data.get('vendor', '')).strip().lower() if full_expense_data.get('vendor') else None,
                            'amount': float(full_expense_data.get('amount', 0)) if full_expense_data.get('amount') else None,
                            'date': str(full_expense_data.get('date', '')).strip() if full_expense_data.get('date') else None,
                            'invoice_number': str(full_expense_data.get('invoice_number', '')).strip() if full_expense_data.get('invoice_number') else None,
                            'description': str(full_expense_data.get('description', '')).strip()[:50] if full_expense_data.get('description') else None
                        }
                        file_fields[pdf_path] = fields if (fields['vendor'] and fields['amount'] and fields['date']) else None
                        
                        if file_fields[pdf_path]:
                            print(f"    {Path(pdf_path).name}: vendor={fields.get('vendor')}, amount={fields.get('amount')}, date={fields.get('date')} [full data cached]")
                        else:
                            print(f"    {Path(pdf_path).name}: extracted but missing key fields")
                    else:
                        # Fallback to key fields only if full extraction fails
                        fields = self._extract_duplicate_key_fields(pdf_path)
                        file_fields[pdf_path] = fields
                        if fields:
                            print(f"    {Path(pdf_path).name}: vendor={fields.get('vendor')}, amount={fields.get('amount')}, date={fields.get('date')} [key fields only]")
                else:
                    # No DeepSeek, use key fields only
                    fields = self._extract_duplicate_key_fields(pdf_path)
                    file_fields[pdf_path] = fields
                    if fields:
                        print(f"    {Path(pdf_path).name}: vendor={fields.get('vendor')}, amount={fields.get('amount')}, date={fields.get('date')}")
            except Exception as e:
                print(f"    Warning: Could not extract fields from {Path(pdf_path).name}: {e}")
                file_fields[pdf_path] = None
        
        # Group files by matching expense data
        expense_groups: Dict[str, List[str]] = {}  # expense_key -> list of file paths
        duplicates_map: Dict[str, List[str]] = {}  # expense_key -> list of duplicate files
        
        for pdf_path, fields in file_fields.items():
            if not fields:
                # Can't determine if duplicate, treat as unique
                expense_key = f"unique_{pdf_path}"
                expense_groups.setdefault(expense_key, []).append(pdf_path)
                continue
            
            # Try to match with existing expense groups
            matched = False
            for expense_key, existing_files in expense_groups.items():
                # Compare with first file in group (representative)
                representative_path = existing_files[0]
                representative_fields = file_fields.get(representative_path)
                
                if representative_fields and self._are_same_expense(fields, representative_fields):
                    # Same expense - add to group
                    expense_groups[expense_key].append(pdf_path)
                    matched = True
                    break
            
            if not matched:
                # New expense - create new group
                expense_key = f"{fields.get('vendor', 'unknown')}_{fields.get('amount', 0)}_{fields.get('date', 'unknown')}"
                expense_groups[expense_key] = [pdf_path]
        
        # Identify duplicates and select primary files
        # IMPORTANT: Exclude invoice-travel pairs from duplicate detection
        unique_files = []
        duplicates_found = False
        potential_pairs = []  # Track potential invoice-travel pairs to exclude from duplicates
        
        for expense_key, files in expense_groups.items():
            if len(files) > 1:
                # Check if these might be invoice-travel pairs (same vendor, amount, date, but different file types)
                # For transportation expenses, invoice and travel details often have same vendor/amount/date
                rep_fields = file_fields.get(files[0], {})
                vendor = rep_fields.get('vendor', '').lower()
                
                # Check if this is a transportation vendor
                is_transportation = any(keyword in vendor for keyword in ['didi', '滴滴', 'yuedao', '悦道', 'transport', 'taxi'])
                
                if is_transportation and len(files) == 2:
                    # This might be an invoice-travel pair, check file types
                    file_types = []
                    for f in files:
                        try:
                            text = self.pdf_extractor.extract_text(str(f))[:1000].lower()
                            # Check for invoice indicators
                            has_invoice = '发票号码' in text or '发票代码' in text or '电子发票' in text
                            # Check for travel indicators
                            has_travel = '行程' in text and ('起点' in text or '终点' in text or '上车时间' in text)
                            
                            if has_invoice and not has_travel:
                                file_types.append(('invoice', f))
                            elif has_travel and not has_invoice:
                                file_types.append(('travel', f))
                            else:
                                file_types.append(('unknown', f))
                        except:
                            file_types.append(('unknown', f))
                    
                    # If we have one invoice and one travel, it's a pair, not a duplicate
                    invoice_files = [f for t, f in file_types if t == 'invoice']
                    travel_files = [f for t, f in file_types if t == 'travel']
                    
                    if len(invoice_files) == 1 and len(travel_files) == 1:
                        # This is an invoice-travel pair, not a duplicate - exclude from duplicates
                        potential_pairs.append((invoice_files[0], travel_files[0]))
                        print(f"  INVOICE-TRAVEL PAIR (not duplicate): {rep_fields.get('vendor', 'Unknown')} - {rep_fields.get('amount', 0)} - {rep_fields.get('date', 'Unknown')}")
                        print(f"    Invoice: {Path(invoice_files[0]).name}")
                        print(f"    Travel: {Path(travel_files[0]).name}")
                        # Add both files to unique_files - they'll be matched later
                        unique_files.extend(files)
                        continue
                
                # True duplicate expense detected (not an invoice-travel pair)
                duplicates_found = True
                # Prefer file with shorter name or first in list
                files_sorted = sorted(files, key=lambda f: (len(Path(f).name), f))
                primary_file = files_sorted[0]
                duplicate_files = files_sorted[1:]
                
                # Use normalized path for consistency
                unique_files.append(primary_file)
                duplicates_map[expense_key] = files
                
                # Get representative fields for display
                rep_fields = file_fields.get(primary_file, {})
                print(f"  DUPLICATE DETECTED: {len(files)} files represent the same expense")
                print(f"    Expense: {rep_fields.get('vendor', 'Unknown')} - {rep_fields.get('amount', 0)} - {rep_fields.get('date', 'Unknown')}")
                print(f"    Primary file: {Path(primary_file).name}")
                print(f"    Duplicate files:")
                for dup_file in duplicate_files:
                    print(f"      - {Path(dup_file).name}")
                    # Delete duplicate file if requested
                    if delete_duplicates:
                        try:
                            dup_path = Path(dup_file)
                            if dup_path.exists():
                                dup_path.unlink()
                                print(f"      Deleted duplicate file: {Path(dup_file).name}")
                            else:
                                print(f"      Warning: Duplicate file not found (may have been deleted): {Path(dup_file).name}")
                        except Exception as e:
                            print(f"      Warning: Could not delete duplicate file {Path(dup_file).name}: {e}")
            else:
                # Unique expense - use normalized path
                unique_files.append(files[0])
        
        if not duplicates_found:
            print("  No duplicate expenses found (all files represent unique expenses)")
        else:
            print(f"  Filtered {len(pdf_files)} files down to {len(unique_files)} unique expenses")
        
        # Return cache of extracted data for reuse (only for unique files)
        # Normalize unique file paths to match cache keys
        cached_data_for_unique = {}
        for unique_file in unique_files:
            unique_file_normalized = str(Path(unique_file).resolve())
            # Find matching cache key (handle path variations)
            cache_key = None
            for cached_path in extracted_data_cache.keys():
                if str(Path(cached_path).resolve()) == unique_file_normalized:
                    cache_key = cached_path
                    break
            if cache_key and cache_key in extracted_data_cache:
                cached_data_for_unique[unique_file] = extracted_data_cache[cache_key]
        
        print(f"  Cached full expense data for {len(cached_data_for_unique)}/{len(unique_files)} unique files (will skip re-extraction)")
        
        return unique_files, duplicates_map, cached_data_for_unique
    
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
        
        # Detect and remove duplicate files (same content, different filenames)
        # OPTIMIZATION: Also get cached extracted data to avoid re-extraction
        # Always delete duplicates to clean up the directory (they're truly duplicate files)
        unique_pdf_files, duplicates_map, extracted_data_cache = self.detect_duplicates(pdf_files, delete_duplicates=True)
        if len(unique_pdf_files) < len(pdf_files):
            print(f"Filtered {len(pdf_files)} files down to {len(unique_pdf_files)} unique expenses")
            # Normalize all unique file paths for consistent processing
            pdf_files = unique_pdf_files
        else:
            print(f"All {len(pdf_files)} files are unique")
        
        # Store cache for reuse in processing
        self._extracted_data_cache = extracted_data_cache
        
        # Create a set of normalized duplicate file paths for quick lookup
        # IMPORTANT: Only add files that are NOT the primary file
        # For each duplicate group, the first file (index 0) is the primary, rest are duplicates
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
            # OPTIMIZATION: Pass extracted data cache to avoid re-extraction
            transport_pairs = self.transportation_matcher.match_transportation_pairs(pdf_files, extracted_data_cache)
            if transport_pairs:
                print(f"Found {len(transport_pairs)} transportation invoice-travel pairs to combine")
                for pair_key, (inv_path, trav_path) in transport_pairs.items():
                    if inv_path and trav_path:
                        print(f"  Pair {pair_key}: {Path(inv_path).name} + {Path(trav_path).name}")
            else:
                print("  No transportation pairs detected (files may not match expected patterns)")
        
        observed_addresses = []
        for pdf_path in pdf_files:
            # Skip if this is a duplicate file (not the primary one)
            pdf_path_normalized = str(Path(pdf_path).resolve())
            
            # Check if this is a primary file (should NOT be skipped)
            if pdf_path_normalized in primary_files_set or str(pdf_path) in primary_files_set:
                # This is a primary file, process it
                pass
            elif pdf_path_normalized in duplicate_files_set or str(pdf_path) in duplicate_files_set:
                # This is a duplicate file (not primary), skip it
                print(f"Skipping duplicate file: {Path(pdf_path).name}")
                continue
            
            # Skip if already processed as part of a transportation pair (normalize path for check)
            if pdf_path_normalized in processed_pdfs or str(pdf_path) in processed_pdfs:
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
                        # OPTIMIZATION: Check cache first to avoid re-extraction
                        # Normalize paths for cache lookup
                        invoice_path_normalized = str(Path(invoice_path).resolve())
                        travel_path_normalized = str(Path(travel_path).resolve())
                        
                        invoice_cache_key = None
                        travel_cache_key = None
                        
                        for cached_path in self._extracted_data_cache.keys():
                            if str(Path(cached_path).resolve()) == invoice_path_normalized:
                                invoice_cache_key = cached_path
                            if str(Path(cached_path).resolve()) == travel_path_normalized:
                                travel_cache_key = cached_path
                        
                        if invoice_cache_key and invoice_cache_key in self._extracted_data_cache:
                            invoice_data = self._extracted_data_cache[invoice_cache_key]
                        else:
                            invoice_data = self.process_pdf(invoice_path, rename_file=False)
                        
                        if travel_cache_key and travel_cache_key in self._extracted_data_cache:
                            travel_data = self._extracted_data_cache[travel_cache_key]
                        else:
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
                            # Normalize paths when adding to processed set
                            processed_pdfs.add(str(Path(invoice_path).resolve()))
                            processed_pdfs.add(str(Path(travel_path).resolve()))
                            processed_pdfs.add(str(invoice_path))  # Also add original for compatibility
                            processed_pdfs.add(str(travel_path))
                            
                            print(f"OK Processed transportation pair: {Path(invoice_path).name} + {Path(travel_path).name} -> Combined into 1 expense")
                        else:
                            # Fallback: process individually
                            if invoice_data:
                                invoice_data = normalize_expense(invoice_data)
                                expenses.append(invoice_data)
                                processed_pdfs.add(str(Path(invoice_path).resolve()))
                                processed_pdfs.add(str(invoice_path))
                            if travel_data:
                                travel_data = normalize_expense(travel_data)
                                expenses.append(travel_data)
                                processed_pdfs.add(str(Path(travel_path).resolve()))
                                processed_pdfs.add(str(travel_path))
                    except Exception as e:
                        print(f"ERROR processing transportation pair: {str(e)}")
                        # Fallback: process individually
                        try:
                            expense = self.process_pdf(pdf_path, rename_file=rename_files)
                            if expense:
                                expense = normalize_expense(expense)
                                expenses.append(expense)
                                processed_pdfs.add(pdf_path_normalized)
                                processed_pdfs.add(str(pdf_path))
                        except Exception as e2:
                            print(f"ERROR processing {Path(pdf_path).name}: {str(e2)}")
            else:
                # Regular processing (non-transportation pair)
                try:
                    # OPTIMIZATION: Check cache first to avoid re-extraction
                    # Normalize path for cache lookup (handle both absolute and relative paths)
                    pdf_path_normalized = str(Path(pdf_path).resolve())
                    cache_key = None
                    for cached_path in self._extracted_data_cache.keys():
                        if str(Path(cached_path).resolve()) == pdf_path_normalized:
                            cache_key = cached_path
                            break
                    
                    if cache_key and cache_key in self._extracted_data_cache:
                        expense = self._extracted_data_cache[cache_key]
                        print(f"OK Processed (cached): {Path(pdf_path).name}")
                        from_cache = True
                    else:
                        expense = self.process_pdf(pdf_path, rename_file=False)  # Don't rename yet, we'll do it after assigning bill number
                        from_cache = False
                    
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
                        
                        # Only print "OK Processed" if not from cache (cache already printed its message)
                        if not from_cache:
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
                
                if expense_data:
                    # Extract amount - try multiple field names (same logic as _extract_with_comprehensive_rules)
                    amount_value = None
                    if 'amount' in expense_data and expense_data['amount'] is not None:
                        amount_value = expense_data['amount']
                    else:
                        # Try alternative field names
                        for field in ['total_amount', 'amount_excluding_vat', 'total', 'price', 'sum']:
                            val = expense_data.get(field)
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
                    
                    # Normalize amount field in response
                    if amount_value is not None:
                        expense_data['amount'] = amount_value
                        self.api_success_count += 1
                        
                        # Rename file if requested
                        if rename_file and self.file_renamer:
                            new_path = self.file_renamer.rename_pdf_with_deepseek(current_pdf_path, pdf_text)
                            if new_path:
                                current_pdf_path = new_path
                        
                        return expense_data
                    else:
                        # API returned but no amount found in any field
                        self.api_failure_count += 1
                        self.api_failures.append({
                            'file': filename,
                            'error': 'No amount extracted from response',
                            'type': 'parsing'
                        })
                        # Save debug info
                        debug_dir = Path("logs")
                        debug_dir.mkdir(exist_ok=True)
                        debug_file = debug_dir / f"deepseek_response_debug_{filename.replace('/', '_').replace('\\', '_')}.json"
                        try:
                            with open(debug_file, 'w', encoding='utf-8') as f:
                                json.dump({
                                    'filename': filename,
                                    'response_fields': list(expense_data.keys()),
                                    'amount_fields_checked': ['amount', 'total_amount', 'amount_excluding_vat', 'total', 'price', 'sum'],
                                    'amount_field_values': {f: expense_data.get(f) for f in ['amount', 'total_amount', 'amount_excluding_vat', 'total', 'price', 'sum']},
                                    'full_response': expense_data
                                }, f, ensure_ascii=False, indent=2)
                            print(f"  DEBUG: Amount extraction failed for {filename}. Response saved to {debug_file}")
                        except Exception as debug_e:
                            print(f"  DEBUG: Could not save debug info: {debug_e}")
                else:
                    # No data returned from API
                    self.api_failure_count += 1
                    self.api_failures.append({
                        'file': filename,
                        'error': 'No response from API',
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
                        
                        # Log API configuration for debugging
                        if self.deepseek_api:
                            f.write(f"\nAPI Configuration:\n")
                            f.write(f"  Model: {getattr(self.deepseek_api, 'model', 'N/A')}\n")
                            f.write(f"  API URL: {getattr(self.deepseek_api, 'api_url', 'N/A')}\n")
                            f.write(f"  Has API Key: {bool(getattr(self.deepseek_api, 'api_key', None))}\n")
                        
                        # Log request details if available
                        if 'enhanced_prompt' in locals():
                            f.write(f"\nPrompt Length: {len(enhanced_prompt)}\n")
                            f.write(f"Prompt Preview (first 500 chars):\n{enhanced_prompt[:500]}\n")
                            f.write(f"\nPrompt Preview (last 500 chars):\n{enhanced_prompt[-500:]}\n")
                        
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


