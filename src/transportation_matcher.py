"""Train and match transportation invoices with travel detail receipts (all vendors)"""
from pathlib import Path
from typing import Dict, List, Tuple, Optional
from .pdf_extractor import PDFExtractor
from .deepseek_api import DeepSeekAPI
import json

class TransportationMatcher:
    """Learn and match transportation invoices with their corresponding travel detail receipts for ALL vendors"""
    
    def __init__(self, deepseek_api: DeepSeekAPI):
        """
        Initialize Transportation matcher
        
        Args:
            deepseek_api: DeepSeekAPI instance for training
        """
        self.deepseek_api = deepseek_api
        self.pdf_extractor = PDFExtractor()
        self.matching_knowledge = {}
    
    def train_from_samples(self, sample_folders: List[str]) -> Dict:
        """
        Train on sample folders (202507, 202509) to learn transportation invoice-to-travel-details mapping
        
        Args:
            sample_folders: List of folder paths containing sample PDFs and Excel files
            
        Returns:
            Dictionary with learned matching knowledge
        """
        print("Training transportation invoice-to-travel-details matching...")
        print("-" * 60)
        
        all_samples = []
        
        # Collect PDFs and Excel files from sample folders
        for folder_path in sample_folders:
            folder = Path(folder_path)
            if not folder.exists():
                print(f"  Warning: Sample folder not found: {folder_path}")
                continue
            
            # Find Excel file
            excel_files = list(folder.glob("*.xls")) + list(folder.glob("*.xlsx"))
            if not excel_files:
                print(f"  Warning: No Excel file found in {folder_path}")
                continue
            
            excel_path = excel_files[0]
            
            # Find ALL transportation PDFs (not just DiDi)
            transport_pdfs = []
            for pdf_path in folder.glob("*.pdf"):
                try:
                    # Extract text to determine category
                    text = self.pdf_extractor.extract_text(str(pdf_path))[:1000].lower()
                    filename = pdf_path.name.lower()
                    
                    # Check if it's a transportation-related file
                    # Look for transportation indicators in content or filename
                    is_transport = (
                        '运输服务' in text or 'transportation' in text or
                        '滴滴' in filename or 'didi' in filename or
                        '悦道' in filename or 'yuedao' in filename or
                        '行程' in filename or 'trip' in filename or
                        '发票' in filename or 'invoice' in filename
                    ) and (
                        '发票' in text or 'invoice' in text or
                        '行程' in text or 'trip' in text or
                        '起点' in text or '终点' in text
                    )
                    
                    if is_transport:
                        transport_pdfs.append(pdf_path)
                except Exception:
                    continue
            
            if not transport_pdfs:
                print(f"  No transportation PDFs found in {folder_path}")
                continue
            
            print(f"  Processing {folder_path}: {len(transport_pdfs)} transportation PDFs, 1 Excel file")
            
            # Group PDFs by bill number
            pdfs_by_bill = {}
            for pdf_path in transport_pdfs:
                # Extract bill number from filename (B1, B2, etc.)
                bill_match = self._extract_bill_number(pdf_path.name)
                if bill_match:
                    bill_num = bill_match
                    if bill_num not in pdfs_by_bill:
                        pdfs_by_bill[bill_num] = []
                    pdfs_by_bill[bill_num].append(pdf_path)
            
            # For each bill number, check if we have both invoice and travel details
            for bill_num, pdfs in pdfs_by_bill.items():
                invoice_pdf = None
                travel_pdf = None
                
                for pdf_path in pdfs:
                    filename = pdf_path.name.lower()
                    text = self.pdf_extractor.extract_text(str(pdf_path))[:500].lower()
                    
                    # Identify invoice vs travel details by content
                    is_invoice = ('发票' in text or '发票号码' in text or 
                                 '价税合计' in text or '税额' in text or
                                 '金额' in text or ('tax' in text and 'amount' in text) or
                                 'invoice' in filename)
                    is_travel = ('行程' in text or '起点' in text or '终点' in text or
                               '出发' in text or '到达' in text or
                               '上车时间' in text or '下车时间' in text or
                               'trip' in filename or 'travel' in filename)
                    
                    if is_invoice and not is_travel:
                        invoice_pdf = pdf_path
                    elif is_travel and not is_invoice:
                        travel_pdf = pdf_path
                
                if invoice_pdf and travel_pdf:
                    # Extract text from both PDFs
                    try:
                        invoice_text = self.pdf_extractor.extract_text(str(invoice_pdf))[:2000]
                        travel_text = self.pdf_extractor.extract_text(str(travel_pdf))[:2000]
                        
                        all_samples.append({
                            'bill_number': bill_num,
                            'invoice_pdf': invoice_pdf.name,
                            'travel_pdf': travel_pdf.name,
                            'invoice_text': invoice_text,
                            'travel_text': travel_text,
                            'folder': folder_path
                        })
                        print(f"    Found matching pair for {bill_num}: {invoice_pdf.name} + {travel_pdf.name}")
                    except Exception as e:
                        print(f"    Error processing {bill_num}: {e}")
        
        print("-" * 60)
        print(f"Collected {len(all_samples)} transportation invoice-travel pairs")
        
        # Train with DeepSeek on these samples
        if all_samples:
            self.matching_knowledge = self._train_with_deepseek(all_samples, excel_path)
            return self.matching_knowledge
        else:
            print("  No matching pairs found for training")
            return {}
    
    def _extract_bill_number(self, filename: str) -> Optional[str]:
        """Extract bill number (B1, B2, etc.) from filename"""
        import re
        match = re.search(r'^([B]\d+)-', filename, re.IGNORECASE)
        if match:
            return match.group(1).upper()
        return None
    
    def _train_with_deepseek(self, samples: List[Dict], excel_path: Path) -> Dict:
        """
        Train DeepSeek to understand transportation invoice-to-travel-details relationship
        
        Args:
            samples: List of sample dictionaries with invoice-travel pairs
            excel_path: Path to Excel file for reference
            
        Returns:
            Learned matching knowledge
        """
        # Build training prompt
        samples_text = ""
        for idx, sample in enumerate(samples[:10], 1):  # Limit to first 10 for prompt size
            samples_text += f"""
SAMPLE {idx} (Bill Number: {sample['bill_number']}):
- Invoice PDF: {sample['invoice_pdf']}
  Content preview: {sample['invoice_text'][:500]}...
- Travel Details PDF: {sample['travel_pdf']}
  Content preview: {sample['travel_text'][:500]}...
"""
        
        prompt = f"""You are analyzing expense claim files to understand how transportation invoices (for ALL vendors: DiDi, YueDao, etc.) relate to travel detail receipts.

CONTEXT:
- Transportation expenses come in TWO separate PDFs for many vendors:
  1. Invoice (发票): Contains billing information (amount, VAT, invoice number, dates)
  2. Travel Details (行程报销单): Contains trip information (routes, times, locations, passenger info)

This applies to ALL transportation vendors, not just DiDi (滴滴出行):
- DiDi (滴滴出行)
- YueDao (悦道用车)
- Other transportation service providers

EXAMPLES FROM SAMPLE FOLDERS:
{samples_text}

YOUR TASK:
Learn the relationship between invoices and travel details to understand:
1. How to identify which invoice matches which travel details (they share the same bill number: B1, B2, etc.)
2. What information comes from the invoice vs. travel details
3. How to combine them when filling Excel:
   - Invoice provides: amount, VAT, invoice date, invoice number
   - Travel details provide: trip dates, locations (from/to), trip count, description text

MAPPING RULES:
- Both PDFs have the same bill number prefix (B1-, B2-, etc.) in their filenames
- Invoice filename pattern: "B{{bill}}-{{vendor}}电子发票.pdf" or "B{{bill}}-{{vendor}}电子发票_*.pdf"
- Travel details filename pattern: "B{{bill}}-{{vendor}}行程报销单.pdf" or "B{{bill}}-{{vendor}}行程报销单_*.pdf"
- When filling Excel, combine both:
  - Use invoice for: business_transport_amount, business_transport_vat, invoice_number, date
  - Use travel details for: description (trip details), from_date/to_date (trip dates), trip locations

Return JSON with learned knowledge:
{{
  "matching_rules": {{
    "how_to_match": "Invoices and travel details share the same bill number prefix (B1, B2, etc.) in filename, applies to ALL transportation vendors",
    "invoice_filename_pattern": "B{{bill_number}}-{{vendor}}电子发票.pdf or similar for any transportation vendor",
    "travel_filename_pattern": "B{{bill_number}}-{{vendor}}行程报销单.pdf or similar for any transportation vendor",
    "identifier": "bill_number_prefix_in_filename",
    "applies_to": "ALL transportation vendors (DiDi, YueDao, etc.)"
  }},
  "data_sources": {{
    "invoice_provides": ["amount_excluding_vat", "vat_amount", "total_amount", "invoice_number", "invoice_date"],
    "travel_details_provides": ["trip_dates", "trip_locations", "trip_count", "route_details", "description_text"]
  }},
  "excel_mapping": {{
    "from_invoice": {{
      "business_transport_amount": "amount_excluding_vat from invoice",
      "business_transport_vat": "vat_amount from invoice",
      "invoice_number": "invoice_number from invoice",
      "date": "invoice_date from invoice"
    }},
    "from_travel_details": {{
      "description": "combined trip details (routes, times, locations) from travel receipt",
      "from_date": "trip start date from travel receipt",
      "to_date": "trip end date from travel receipt"
    }}
  }},
  "confidence": "high/medium/low based on sample consistency"
}}

Return ONLY valid JSON:"""
        
        try:
            response = self.deepseek_api._make_request(
                prompt,
                max_tokens=2000
            )
            
            # Extract content from API response
            if isinstance(response, dict):
                if 'choices' in response and len(response['choices']) > 0:
                    response_text = response['choices'][0]['message']['content']
                else:
                    raise Exception("Invalid response format from DeepSeek API")
            else:
                response_text = str(response)
            
            # Parse JSON response
            response_text = response_text.strip()
            if response_text.startswith('```json'):
                response_text = response_text[7:]
            if response_text.startswith('```'):
                response_text = response_text[3:]
            if response_text.endswith('```'):
                response_text = response_text[:-3]
            response_text = response_text.strip()
            
            knowledge = json.loads(response_text)
            print("  Successfully learned transportation matching rules from samples")
            return knowledge
            
        except Exception as e:
            print(f"  Warning: Error training with DeepSeek: {e}")
            # Return default knowledge based on observed patterns
            return {
                "matching_rules": {
                    "how_to_match": "Invoices and travel details share the same bill number prefix (B1, B2, etc.) in filename, applies to ALL transportation vendors",
                    "invoice_filename_pattern": "B{bill_number}-{vendor}电子发票.pdf or B{bill_number}-{vendor}电子发票_*.pdf for any transportation vendor",
                    "travel_filename_pattern": "B{bill_number}-{vendor}行程报销单.pdf or B{bill_number}-{vendor}行程报销单_*.pdf for any transportation vendor",
                    "identifier": "bill_number_prefix_in_filename",
                    "applies_to": "ALL transportation vendors (DiDi, YueDao, etc.)"
                },
                "data_sources": {
                    "invoice_provides": ["amount_excluding_vat", "vat_amount", "total_amount", "invoice_number", "invoice_date"],
                    "travel_details_provides": ["trip_dates", "trip_locations", "trip_count", "route_details", "description_text"]
                },
                "excel_mapping": {
                    "from_invoice": {
                        "business_transport_amount": "amount_excluding_vat from invoice",
                        "business_transport_vat": "vat_amount from invoice",
                        "invoice_number": "invoice_number from invoice",
                        "date": "invoice_date from invoice"
                    },
                    "from_travel_details": {
                        "description": "combined trip details (routes, times, locations) from travel receipt",
                        "from_date": "trip start date from travel receipt",
                        "to_date": "trip end date from travel receipt"
                    }
                },
                "confidence": "high"
            }
    
    def match_transportation_pairs(self, pdf_files: List[str]) -> Dict[str, Tuple[Optional[str], Optional[str]]]:
        """
        Match transportation invoice PDFs with their corresponding travel detail PDFs (for ALL vendors)
        
        Args:
            pdf_files: List of PDF file paths
            
        Returns:
            Dictionary mapping identifier -> (invoice_path, travel_path)
        """
        pairs = {}
        pdf_extractor = PDFExtractor()
        import re
        
        # First, identify transportation files by content (not vendor name)
        transport_files = []
        for pdf_path in pdf_files:
            try:
                text = pdf_extractor.extract_text(str(pdf_path))[:1000].lower()
                filename = Path(pdf_path).name.lower()
                
                # Check if it's a transportation-related file by content
                # Use stronger indicators to detect transportation documents
                has_invoice_indicators = ('发票号码' in text or '发票代码' in text or 
                                        '价税合计' in text or '税额' in text)
                has_travel_indicators = ('行程' in text and ('起点' in text or '终点' in text)) or \
                                      ('上车时间' in text or '下车时间' in text)
                
                # Transportation category indicators
                is_transport_category = (
                    '运输服务' in text or 'transportation' in text or
                    '滴滴' in filename or 'didi' in filename or
                    '悦道' in filename or 'yuedao' in filename or
                    '第三方网约车' in filename
                )
                
                # Include if it's either a transportation invoice or travel details
                if (has_invoice_indicators and is_transport_category) or has_travel_indicators:
                    transport_files.append(pdf_path)
            except Exception:
                continue
        
        if not transport_files:
            return pairs
        
        # Group files by amount and date (key matching strategy)
        # This works even if files already have different bill numbers
        files_by_amount_date = {}
        
        for pdf_path in transport_files:
            filename = Path(pdf_path).name
            try:
                # Extract amount from filename (look for pattern like "55.56CNY" or "438.31CNY")
                amount_match = re.search(r'([\d.]+)CNY', filename, re.IGNORECASE)
                # Also try to extract date from filename
                date_match = re.search(r'(\d{8})', filename)
                
                if amount_match:
                    amount_key = amount_match.group(1)
                    if date_match:
                        date_key = date_match.group(1)
                        key = f"{date_key}_{amount_key}"
                    else:
                        # Use just amount if no date found
                        key = f"AMOUNT_{amount_key}"
                    
                    if key not in files_by_amount_date:
                        files_by_amount_date[key] = []
                    files_by_amount_date[key].append(pdf_path)
            except Exception:
                pass
        
        # Also try to match files without amount in filename by content similarity
        # This handles cases where files were renamed without preserving amounts
        files_without_amount = [f for f in transport_files if f not in [f2 for files in files_by_amount_date.values() for f2 in files]]
        
        # Group unmatched files by content similarity (same vendor + similar content)
        if len(files_without_amount) >= 2:
            unmatched_by_vendor = {}
            for pdf_path in files_without_amount:
                try:
                    text = pdf_extractor.extract_text(str(pdf_path))[:500]
                    filename = Path(pdf_path).name
                    
                    # Extract vendor name from filename or content
                    vendor_key = 'unknown'
                    if '悦道' in filename or 'yuedao' in filename.lower():
                        vendor_key = 'yuedao'
                    elif 'didi' in filename.lower() or '滴滴' in filename:
                        vendor_key = 'didi'
                    
                    if vendor_key not in unmatched_by_vendor:
                        unmatched_by_vendor[vendor_key] = []
                    unmatched_by_vendor[vendor_key].append(pdf_path)
                except Exception:
                    continue
            
            # For each vendor, try to pair files
            for vendor_key, vendor_files in unmatched_by_vendor.items():
                if len(vendor_files) == 2:
                    # Try to identify invoice vs travel
                    invoice_candidate = None
                    travel_candidate = None
                    
                    for pdf_path in vendor_files:
                        try:
                            text = pdf_extractor.extract_text(str(pdf_path))[:1000].lower()
                            has_invoice_number = '发票号码' in text or '发票代码' in text
                            has_trip_table = '行程' in text and ('起点' in text or '终点' in text)
                            
                            if has_invoice_number and not has_trip_table:
                                invoice_candidate = pdf_path
                            elif has_trip_table and not has_invoice_number:
                                travel_candidate = pdf_path
                        except Exception:
                            continue
                    
                    if invoice_candidate and travel_candidate:
                        key = f"CONTENT_{vendor_key}_{len(pairs)}"
                        pairs[key] = (invoice_candidate, travel_candidate)
                    elif len(vendor_files) == 2:
                        # Last resort: assume first is invoice, second is travel
                        key = f"CONTENT_{vendor_key}_{len(pairs)}"
                        pairs[key] = (vendor_files[0], vendor_files[1])
        
        # Process files grouped by amount/date (works for both original and renamed files)
        for key, files in files_by_amount_date.items():
            if len(files) >= 2:
                invoice_candidate = None
                travel_candidate = None
                
                # Try to identify by content
                for pdf_path in files:
                    try:
                        text = pdf_extractor.extract_text(str(pdf_path))[:1000].lower()
                        filename_lower = Path(pdf_path).name.lower()
                        
                        # Check content for invoice vs travel indicators
                        # Use stronger indicators to prioritize classification
                        # Invoice indicators (stronger)
                        has_invoice_number = '发票号码' in text or '发票代码' in text
                        has_invoice_header = '增值税发票' in text or '电子发票' in text or '普通发票' in text
                        has_tax_info = '税额' in text or '税率' in text or '价税合计' in text
                        has_seller_buyer = '销售方' in text or '购买方' in text or '销货方' in text
                        
                        # Travel indicators (stronger)
                        has_trip_table = '行程' in text and ('起点' in text or '终点' in text)
                        has_trip_details = ('上车时间' in text or '下车时间' in text or 
                                          '出发地' in text or '到达地' in text)
                        has_trip_count = '共' in text and '行程' in text
                        
                        # Calculate confidence scores
                        invoice_score = sum([
                            3 if has_invoice_number else 0,
                            3 if has_invoice_header else 0,
                            2 if has_tax_info else 0,
                            2 if has_seller_buyer else 0,
                            1 if '发票' in text else 0
                        ])
                        
                        travel_score = sum([
                            4 if has_trip_table else 0,
                            3 if has_trip_details else 0,
                            2 if has_trip_count else 0,
                            1 if ('起点' in text or '终点' in text) else 0
                        ])
                        
                        # Classify based on higher score
                        is_primarily_invoice = invoice_score > travel_score
                        is_primarily_travel = travel_score > invoice_score
                        
                        if is_primarily_invoice and not is_primarily_travel:
                            invoice_candidate = pdf_path
                        elif is_primarily_travel and not is_primarily_invoice:
                            travel_candidate = pdf_path
                        elif is_primarily_invoice and invoice_candidate is None:
                            invoice_candidate = pdf_path
                        elif is_primarily_travel and travel_candidate is None:
                            travel_candidate = pdf_path
                    except Exception:
                        continue
                
                if invoice_candidate and travel_candidate:
                    # Use the key as identifier (will be replaced with sequential bill number later)
                    pairs[key] = (invoice_candidate, travel_candidate)
                elif len(files) == 2:
                    # If we have exactly 2 files and couldn't determine, assume first is invoice, second is travel
                    pairs[key] = (files[0], files[1])
        
        return pairs
    
    def _format_description_from_trips(self, travel_text: str) -> str:
        """
        Format transportation description from travel details text using learned format
        Uses DeepSeek to extract individual trips efficiently
        
        Args:
            travel_text: Text extracted from travel details PDF
            
        Returns:
            Formatted description with each trip on a separate line: "LocationA-LocationB"
        """
        # Load learned format from knowledge base
        try:
            from .excel_knowledge_base import ExcelKnowledgeBase
            kb = ExcelKnowledgeBase()
            knowledge = kb.load_knowledge() or {}
            desc_format = knowledge.get('transportation_matching', {}).get('description_format', {})
        except Exception:
            desc_format = {}
        
        # Use DeepSeek to extract and format trips efficiently
        # Extract ALL trips, not just one
        # Load learned description patterns
        try:
            import json
            learning_file = Path('description_learning.json')
            if learning_file.exists():
                with open(learning_file, 'r', encoding='utf-8') as f:
                    learning_data = json.load(f)
                    transport_rules = learning_data.get('transportation_description_rules', {})
                    format_guide = transport_rules.get('format_guidelines', '')
                    extraction_instructions = learning_data.get('extraction_instructions', '')
            else:
                format_guide = ""
                extraction_instructions = ""
        except:
            format_guide = ""
            extraction_instructions = ""
        
        prompt = f"""Extract ALL individual trips from transportation travel details and format them according to the required format.

TRAVEL DETAILS TEXT:
{travel_text[:4000]}

REQUIRED FORMAT (learned from user corrections):
- List EVERY trip found in the travel details
- Each trip on a separate line
- Format: "LocationA-LocationB" (hyphen-separated, no arrows or 'to')
- Use the EXACT location names as they appear in the trip table
- Look for columns labeled '起点' (start/departure) and '终点' (end/arrival), or '出发地' (departure) and '到达地' (arrival)
- Extract the main location name, removing district prefixes (e.g., "杨浦区|阳光城滨江悦东门" -> "阳光城滨江悦东门")
- No dates or times (only locations)
- No amounts, invoice numbers, or administrative information

{format_guide}

{extraction_instructions}

IMPORTANT:
- You MUST extract and list ALL trips found in the document
- Do not skip any trips
- If there are multiple trips in a table or list, include every single one
- Count the total number of trips and make sure all are included
- Use the exact location names from the PDF as they appear in the '起点'/'终点' or '出发地'/'到达地' columns
- For locations with district/area prefixes separated by "|" (e.g., "杨浦区|阳光城滨江悦东门"), use the part after the "|"
- For locations with multiple parts separated by "-" or other separators, use the main location name

TASK:
1. Carefully read through the entire travel details text
2. Identify the trip table with columns for departure and arrival locations
3. For each row in the table, extract the departure location (起点/出发地) and arrival location (终点/到达地)
4. Clean the location names: remove district prefixes (e.g., "杨浦区|"), keep the main location name
5. Format ALL trips as "Origin-Destination" on separate lines
6. Count the total number of trips and verify all are included

Return ONLY the formatted description, one trip per line. Include ALL trips:
LocationA-LocationB
LocationC-LocationD
LocationE-LocationF
LocationG-LocationH
... (continue for ALL trips)

IMPORTANT: Extract and list EVERY trip found in the document. Do not miss any. Use exact location names from the PDF."""
        
        try:
            # Increase max_tokens to handle multiple trips
            response = self.deepseek_api._make_request(prompt, max_tokens=1000)
            
            # Extract content
            if isinstance(response, dict):
                if 'choices' in response and len(response['choices']) > 0:
                    formatted_desc = response['choices'][0]['message']['content'].strip()
                else:
                    # Fallback to original description
                    return travel_text[:500] if travel_text else ""
            else:
                formatted_desc = str(response).strip()
            
            # Clean up response (remove markdown code blocks if present)
            if formatted_desc.startswith('```'):
                lines = formatted_desc.split('\n')
                formatted_desc = '\n'.join(lines[1:-1]) if len(lines) > 2 else formatted_desc
            
            return formatted_desc
            
        except Exception as e:
            # Fallback: return original description if extraction fails
            return travel_text[:500] if travel_text else ""
    
    def combine_transportation_data(self, invoice_data: Dict, travel_data: Dict, travel_text: str = None) -> Dict:
        """
        Combine invoice and travel details data for Excel
        
        Args:
            invoice_data: Expense data from invoice PDF
            travel_data: Expense data from travel details PDF
            travel_text: Optional raw text from travel details PDF (for efficient formatting)
            
        Returns:
            Combined expense data
        """
        combined = {}
        
        # Use invoice data for financial fields
        # Calculate total amount (pre-tax + VAT) for summary purposes
        total_amount = invoice_data.get('total_amount') or invoice_data.get('amount')
        amount_excl = invoice_data.get('amount_excluding_vat')
        vat = invoice_data.get('vat_amount')
        
        # If we have pre-tax and VAT, calculate total
        if amount_excl is not None and vat is not None:
            total_amount = float(amount_excl) + float(vat)
        # If we only have total_amount, use it
        elif total_amount is None:
            # Fallback: try to calculate from pre-tax or VAT if available
            if amount_excl is not None:
                # Estimate VAT (6% for transportation)
                estimated_vat = float(amount_excl) * 0.06
                total_amount = float(amount_excl) + estimated_vat
            elif vat is not None:
                # Estimate pre-tax from VAT (VAT = pre-tax * 0.06, so pre-tax = VAT / 0.06)
                estimated_pre_tax = float(vat) / 0.06
                total_amount = estimated_pre_tax + float(vat)
        
        combined.update({
            'amount_excluding_vat': amount_excl,
            'vat_amount': vat,
            'total_amount': total_amount,
            'amount': total_amount,  # Set amount field for summary calculation
            'invoice_number': invoice_data.get('invoice_number'),
            'date': invoice_data.get('date'),
            'vendor': invoice_data.get('vendor', 'Transportation Service'),
            'category': 'Transportation'
        })
        
        # Use travel details for trip information
        if travel_data:
            # Format description using learned format (each trip as "LocationA-LocationB")
            if travel_text:
                # Use raw text for better extraction
                combined['description'] = self._format_description_from_trips(travel_text)
            elif travel_data.get('description'):
                # Fallback to extracted description
                combined['description'] = self._format_description_from_trips(travel_data.get('description', ''))
            else:
                # Last resort: use invoice description
                combined['description'] = invoice_data.get('description', '')
            
            # Use trip dates if available
            if travel_data.get('trip_dates'):
                combined['trip_dates'] = travel_data.get('trip_dates')
            
            if travel_data.get('trip_locations'):
                combined['trip_locations'] = travel_data.get('trip_locations')
        else:
            # No travel data, use invoice description
            combined['description'] = invoice_data.get('description', '')
        
        return combined

