"""Store and retrieve Excel format knowledge from DeepSeek analysis"""
import json
from pathlib import Path
from typing import Dict, Optional
from .deepseek_api import DeepSeekAPI
from .pdf_extractor import PDFExtractor
from .comprehensive_trainer import ComprehensiveTrainer

class ExcelKnowledgeBase:
    """Store learned Excel format mappings from sample analysis"""
    
    def __init__(self, knowledge_file: str = "excel_format_knowledge.json"):
        """
        Initialize knowledge base
        
        Args:
            knowledge_file: Path to store knowledge JSON file
        """
        self.knowledge_file = Path(knowledge_file)
        self.knowledge = None
    
    def load_knowledge(self) -> Optional[Dict]:
        """Load stored knowledge from file"""
        if self.knowledge_file.exists():
            try:
                with open(self.knowledge_file, 'r', encoding='utf-8') as f:
                    self.knowledge = json.load(f)
                return self.knowledge
            except Exception as e:
                print(f"Warning: Could not load knowledge base: {e}")
                return None
        return None
    
    def save_knowledge(self, knowledge: Dict):
        """Save knowledge to file"""
        try:
            with open(self.knowledge_file, 'w', encoding='utf-8') as f:
                json.dump(knowledge, f, indent=2, ensure_ascii=False)
            self.knowledge = knowledge
            print(f"Knowledge base saved to: {self.knowledge_file}")
        except Exception as e:
            print(f"Warning: Could not save knowledge base: {e}")

    def enrich_addresses_with_deepseek(self, deepseek_api: DeepSeekAPI, observed_addresses: list) -> Dict:
        """
        Legacy method - kept for backward compatibility
        Use DeepSeekService.learn_address_abbreviations() instead
        """
        if not observed_addresses:
            return {}
        try:
            # Use the old method for backward compatibility
            from .deepseek_service import DeepSeekService
            service = DeepSeekService(deepseek_api, enable_cache=False)
            return service.learn_address_abbreviations(observed_addresses[:20], None)
        except Exception as e:
            print(f"Warning: Address enrichment failed: {e}")
            return {}
    
    def learn_from_sample(self, sample_dir: str, sample_excel: str, deepseek_api: DeepSeekAPI) -> Dict:
        """
        Learn from a single sample (kept for backward compatibility)
        """
        return self.learn_from_multiple_samples([(sample_dir, sample_excel)], deepseek_api)
    
    def learn_from_multiple_samples(self, sample_pairs: list, deepseek_api: DeepSeekAPI) -> Dict:
        """
        Learn Excel format from multiple sample pairs for better accuracy
        
        Args:
            sample_pairs: List of (directory, excel_file) tuples
            deepseek_api: DeepSeek API instance
            
        Returns:
            Dictionary with learned knowledge
        """
        print(f"\n{'='*60}")
        print("LEARNING EXCEL FORMAT FROM MULTIPLE SAMPLES")
        print(f"{'='*60}")
        
        pdf_extractor = PDFExtractor()
        all_pdf_texts = []
        all_excel_samples = {}
        sample_paths = []
        
        # Process each sample pair
        for sample_dir, sample_excel in sample_pairs:
            print(f"\nProcessing: {sample_dir}")
            print(f"  Excel: {sample_excel}")
            
            if not Path(sample_dir).exists():
                print(f"  Warning: Directory not found, skipping")
                continue
            if not Path(sample_excel).exists():
                print(f"  Warning: Excel not found, skipping")
                continue
            
            # Extract sample PDFs
            sample_pdfs = pdf_extractor.find_pdfs(sample_dir)
            print(f"  Found {len(sample_pdfs)} PDFs")
            
            # Extract text from sample PDFs (more samples for better training)
            for pdf_path in sample_pdfs[:8]:  # Use up to 8 PDFs per sample
                try:
                    pdf_text = pdf_extractor.extract_text(pdf_path)
                    all_pdf_texts.append({
                        'filename': Path(pdf_path).name,
                        'source': Path(sample_dir).name,
                        'text': pdf_text[:2500]  # More text for better context
                    })
                    print(f"    Extracted: {Path(pdf_path).name}")
                except Exception as e:
                    print(f"    Warning: Could not extract {Path(pdf_path).name}: {e}")
            
            # Read sample Excel structure
            import pandas as pd
            try:
                xls = pd.ExcelFile(sample_excel)
                for sheet_name in xls.sheet_names[:2]:
                    df = pd.read_excel(xls, sheet_name=sheet_name, header=None, nrows=25)
                    key = f"{Path(sample_excel).stem}_{sheet_name}"
                    all_excel_samples[key] = self._dataframe_to_text(df)
                    print(f"  Analyzed sheet: {sheet_name}")
                sample_paths.append(sample_excel)
            except Exception as e:
                print(f"  Warning: Could not read Excel structure: {e}")
        
        print(f"\n{'='*60}")
        print(f"Total samples: {len(sample_pairs)}")
        print(f"Total PDFs analyzed: {len(all_pdf_texts)}")
        print(f"Total Excel sheets analyzed: {len(all_excel_samples)}")
        print(f"{'='*60}")
        
        # Use comprehensive trainer for better understanding
        trainer = ComprehensiveTrainer(deepseek_api)
        knowledge = trainer.train_comprehensive_mapping(sample_pairs)
        
        # Also get structure mapping (for backward compatibility)
        structure_knowledge = self._learn_with_deepseek_multi(
            all_pdf_texts,
            all_excel_samples,
            sample_paths,
            deepseek_api
        )
        
        # Merge comprehensive knowledge with structure
        if 'excel_structure' in structure_knowledge:
            knowledge['excel_structure'] = structure_knowledge['excel_structure']
        
        # Save learned knowledge
        self.save_knowledge(knowledge)
        
        return knowledge
    
    def _dataframe_to_text(self, df) -> str:
        """Convert DataFrame to text representation"""
        import pandas as pd
        lines = [f"Shape: {df.shape[0]} rows x {df.shape[1]} columns"]
        for idx, row in df.head(15).iterrows():
            row_data = [str(val) if pd.notna(val) else "" for val in row.values[:15]]
            lines.append(f"Row {idx+1}: {' | '.join(row_data)}")
        return "\n".join(lines)
    
    def _learn_with_deepseek_multi(self, pdf_samples: list, excel_samples: dict, excel_paths: list, deepseek_api: DeepSeekAPI) -> Dict:
        """Use DeepSeek to learn from multiple samples for better accuracy"""
        
        pdf_examples = "\n\n".join([
            f"PDF {i+1} from {s.get('source', 'unknown')} ({s['filename']}):\n{s['text']}" 
            for i, s in enumerate(pdf_samples)
        ])
        
        excel_examples = "\n\n".join([
            f"{name}:\n{content}" 
            for name, content in excel_samples.items()
        ])
        
        prompt = f"""You are analyzing expense claim Excel forms and their relationship to PDF receipts/invoices.

I have MULTIPLE sample pairs of PDF receipts and Excel expense claim forms from different months (202507 and 202509).
Please carefully analyze ALL samples together to understand the EXACT format and mapping.

SAMPLE PDF RECEIPTS (from multiple months):
{pdf_examples}

SAMPLE EXCEL STRUCTURES (from multiple months):
{excel_examples}

Excel files analyzed: {', '.join([Path(p).name for p in excel_paths])}

CRITICAL: Analyze ALL samples together to find:
1. CONSISTENT patterns across all samples
2. The EXACT column mappings (not approximations)
3. The PRECISE row where data starts
4. How PDF information maps to Excel format
5. Any differences between samples and what's consistent

Please provide a JSON response with PRECISE information:
{{
  "excel_structure": {{
    "target_sheet": "exact sheet name (must match all samples)",
    "header_row": exact_row_number_for_headers,
    "data_start_row": exact_row_number_where_data_starts,
    "column_mapping": {{
      "receipt_number": "exact_column_letter (e.g., F, not F_G)",
      "date": "exact_column_letter (e.g., A or B, not A_B)",
      "vendor": "exact_column_letter",
      "description": "exact_column_letter",
      "amount": "exact_column_letter",
      "category": "exact_column_letter",
      "invoice_number": "exact_column_letter or null",
      "currency": "exact_column_letter or null"
    }},
    "special_formatting": "detailed notes about formatting",
    "consistent_patterns": "patterns found across ALL samples"
  }},
  "pdf_to_excel_mapping": {{
    "how_date_appears_in_pdf": "precise description",
    "how_amount_appears_in_pdf": "precise description",
    "how_vendor_appears_in_pdf": "precise description",
    "extraction_rules": "specific rules for extracting info from PDFs"
  }},
  "validation": {{
    "sample_consistency": "notes on what's consistent across samples",
    "confidence_level": "high/medium/low based on sample consistency"
  }}
}}

IMPORTANT: Provide EXACT column letters (single letters like A, B, C, F, J), not ranges.
If multiple columns are involved, specify the PRIMARY column used.

Return ONLY valid JSON, no additional text:"""

        try:
            response = deepseek_api._make_request(prompt)
            
            if response and 'choices' in response and len(response['choices']) > 0:
                content = response['choices'][0]['message']['content'].strip()
                
                # Clean JSON response
                if content.startswith('```json'):
                    content = content[7:]
                if content.startswith('```'):
                    content = content[3:]
                if content.endswith('```'):
                    content = content[:-3]
                content = content.strip()
                
                import json
                knowledge = json.loads(content)
                
                # Add metadata
                knowledge['metadata'] = {
                    'source_samples': excel_paths,
                    'total_pdfs_analyzed': len(pdf_samples),
                    'total_sheets_analyzed': len(excel_samples),
                    'learning_method': 'multi_sample_analysis'
                }
                
                return knowledge
            else:
                raise Exception("Invalid response from DeepSeek")
                
        except Exception as e:
            print(f"Error learning from DeepSeek: {e}")
            # Return default structure
            return self._get_default_structure()
    
    def _learn_with_deepseek(self, pdf_samples: list, excel_samples: dict, excel_path: str, deepseek_api: DeepSeekAPI) -> Dict:
        """Use DeepSeek to learn the mapping between PDF content and Excel format"""
        
        pdf_examples = "\n\n".join([
            f"PDF {i+1} ({s['filename']}):\n{s['text']}" 
            for i, s in enumerate(pdf_samples)
        ])
        
        excel_examples = "\n\n".join([
            f"Sheet: {name}\n{content}" 
            for name, content in excel_samples.items()
        ])
        
        prompt = f"""Analyze the relationship between PDF receipt/invoice content and Excel expense claim format.

I have sample PDF receipts and a sample Excel expense claim form. Please analyze and learn:
1. How PDF information maps to Excel columns
2. The structure and format of the Excel file
3. Where each type of information (date, amount, vendor, etc.) goes in Excel
4. Any special formatting or patterns

SAMPLE PDF RECEIPTS:
{pdf_examples}

SAMPLE EXCEL STRUCTURE:
{excel_examples}

Excel file path: {excel_path}

Please provide a JSON response with:
{{
  "excel_structure": {{
    "target_sheet": "sheet name where expenses go",
    "header_row": row_number_for_headers,
    "data_start_row": row_number_where_data_starts,
    "column_mapping": {{
      "receipt_number": "column_letter_or_description",
      "date": "column_letter",
      "vendor": "column_letter",
      "description": "column_letter",
      "amount": "column_letter",
      "category": "column_letter",
      "invoice_number": "column_letter",
      "currency": "column_letter"
    }},
    "special_formatting": "any special formatting notes",
    "patterns": "any patterns noticed (e.g., receipt numbers like B1, B2)"
  }},
  "pdf_to_excel_mapping": {{
    "how_date_appears_in_pdf": "description",
    "how_amount_appears_in_pdf": "description",
    "how_vendor_appears_in_pdf": "description",
    "extraction_notes": "any notes about extracting info from PDFs"
  }},
  "general_notes": "overall understanding of the format"
}}

Return ONLY valid JSON, no additional text:"""

        try:
            response = deepseek_api._make_request(prompt)
            
            if response and 'choices' in response and len(response['choices']) > 0:
                content = response['choices'][0]['message']['content'].strip()
                
                # Clean JSON response
                if content.startswith('```json'):
                    content = content[7:]
                if content.startswith('```'):
                    content = content[3:]
                if content.endswith('```'):
                    content = content[:-3]
                content = content.strip()
                
                import json
                knowledge = json.loads(content)
                
                # Add metadata
                knowledge['metadata'] = {
                    'source_sample': excel_path,
                    'sample_pdfs_count': len(pdf_samples)
                }
                
                return knowledge
            else:
                raise Exception("Invalid response from DeepSeek")
                
        except Exception as e:
            print(f"Error learning from DeepSeek: {e}")
            # Return default structure
            return self._get_default_structure()
    
    def _get_default_structure(self) -> Dict:
        """Get default structure when learning fails"""
        return {
            'excel_structure': {
                'target_sheet': 'Sheet1',
                'header_row': 1,
                'data_start_row': 2,
                'column_mapping': {
                    'receipt_number': 'A',
                    'date': 'B',
                    'vendor': 'C',
                    'description': 'D',
                    'amount': 'E',
                    'category': 'F',
                    'invoice_number': 'G',
                    'currency': 'H'
                }
            },
            'pdf_to_excel_mapping': {},
            'general_notes': 'Default structure (learning failed)'
        }

