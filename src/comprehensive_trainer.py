"""Comprehensive training system for Excel format understanding"""
from pathlib import Path
from typing import Dict, List, Optional
import json
from .deepseek_api import DeepSeekAPI
from .pdf_extractor import PDFExtractor

class ComprehensiveTrainer:
    """Train DeepSeek to understand comprehensive Excel format requirements"""
    
    def __init__(self, deepseek_api: DeepSeekAPI):
        self.deepseek_api = deepseek_api
        self.pdf_extractor = PDFExtractor()
    
    def train_comprehensive_mapping(self, sample_pairs: List[tuple]) -> Dict:
        """
        Comprehensive training on what to extract, how to map, auto-fill, and user prompts
        
        Args:
            sample_pairs: List of (pdf_directory, excel_file) tuples
            
        Returns:
            Comprehensive knowledge dictionary
        """
        print(f"\n{'='*60}")
        print("COMPREHENSIVE TRAINING")
        print(f"{'='*60}")
        
        all_pdf_data = []
        all_excel_data = []
        
        # Collect data from all samples
        for pdf_dir, excel_file in sample_pairs:
            print(f"\nProcessing: {Path(pdf_dir).name}")
            
            # Extract PDFs and their content (limit to reduce prompt size)
            pdfs = self.pdf_extractor.find_pdfs(pdf_dir)
            for pdf_path in pdfs[:6]:  # Use up to 6 per sample for comprehensive training
                try:
                    pdf_text = self.pdf_extractor.extract_text(pdf_path)
                    # Limit text to essential parts to avoid timeout
                    all_pdf_data.append({
                        'filename': Path(pdf_path).name,
                        'text': pdf_text[:2000],  # Reduced for large prompts
                        'source': Path(pdf_dir).name
                    })
                except Exception as e:
                    print(f"  Warning: Could not extract {Path(pdf_path).name}: {e}")
            
            # Read Excel structure
            try:
                import pandas as pd
                xls = pd.ExcelFile(excel_file)
                for sheet_name in xls.sheet_names[:2]:
                    df = pd.read_excel(xls, sheet_name=sheet_name, header=None, nrows=30)
                    excel_text = self._df_to_text(df, sheet_name)
                    all_excel_data.append({
                        'file': Path(excel_file).name,
                        'sheet': sheet_name,
                        'content': excel_text
                    })
            except Exception as e:
                print(f"  Warning: Could not read Excel: {e}")
        
        print(f"\nTotal PDFs: {len(all_pdf_data)}")
        print(f"Total Excel sheets: {len(all_excel_data)}")
        
        # Comprehensive training with DeepSeek
        knowledge = self._train_with_deepseek(all_pdf_data, all_excel_data, sample_pairs)
        
        return knowledge
    
    def _df_to_text(self, df, sheet_name: str) -> str:
        """Convert DataFrame to detailed text"""
        import pandas as pd
        lines = [f"Sheet: {sheet_name}"]
        lines.append(f"Rows: {df.shape[0]}, Columns: {df.shape[1]}")
        lines.append("\nFull content:")
        for idx, row in df.iterrows():
            row_vals = [str(v) if pd.notna(v) else "" for v in row.values]
            lines.append(f"R{idx+1}: {' | '.join(row_vals[:20])}")
        return "\n".join(lines)
    
    def _train_with_deepseek(self, pdf_data: List[Dict], excel_data: List[Dict], sample_pairs: List[tuple]) -> Dict:
        """Comprehensive training with DeepSeek"""
        
        # Limit examples to avoid timeout
        pdf_examples = "\n\n".join([
            f"[PDF {i+1} from {p['source']}] {p['filename']}\n{p['text']}"
            for i, p in enumerate(pdf_data[:12])  # Limit to 12 PDFs total
        ])
        
        excel_examples = "\n\n".join([
            f"[Excel {i+1}] {e['file']} - {e['sheet']}\n{e['content']}"
            for i, e in enumerate(excel_data)
        ])
        
        prompt = f"""Analyze expense claim Excel forms from PDF receipts. Understand FOUR aspects:

1. WHAT TO EXTRACT from PDFs (required fields, patterns)
2. HOW TO MAP to Excel (exact columns, rows)
3. WHAT TO AUTO-FILL (fixed values, calculated fields, sequences)
4. WHAT TO ASK USER (missing/unclear fields)

PDF SAMPLES ({len(pdf_data)}):
{pdf_examples}

EXCEL SAMPLES ({len(excel_data)}):
{excel_examples}

Provide JSON with:

1. WHAT INFORMATION TO EXTRACT from PDFs:
   - What specific fields are needed from receipts/invoices?
   - How do these fields appear in different PDF types?
   - What patterns indicate specific information?

2. HOW TO MAP TO EXCEL:
   - Exact column letters for each extracted field
   - Row structure (header row, data start row)
   - Sheet names and organization
   - Format requirements (dates, numbers, text)

3. INFORMATION TO ADD AUTOMATICALLY:
   - Fixed values that should be auto-filled (e.g., Project Code: C.0020090.1)
   - Calculated fields (e.g., VAT amounts, totals)
   - Sequential numbers (e.g., Receipt numbers B1, B2, B3...)
   - Default values based on expense type

4. INFORMATION TO ASK USER:
   - Fields that are often missing or unclear
   - Fields that need user confirmation
   - Fields that vary and can't be reliably extracted

Provide a comprehensive JSON response:

{{
  "extraction_rules": {{
    "required_fields": [
      {{
        "field_name": "date",
        "pdf_patterns": ["how it appears in PDFs"],
        "extraction_method": "description",
        "required": true
      }},
      // ... all required fields
    ],
    "optional_fields": [
      // fields that may or may not be present
    ],
    "extraction_priority": "order of extraction steps"
  }},
  
  "excel_mapping": {{
    "target_sheet": "exact sheet name",
    "header_row": exact_row_number,
    "data_start_row": exact_row_number,
    "column_mappings": {{
      "receipt_number": {{
        "column": "exact_letter",
        "auto_generate": true,
        "format": "B{{index}}"
      }},
      "date": {{
        "column": "exact_letter",
        "format": "date_format_required",
        "validation": "rules"
      }},
      // ... all field mappings
    }},
    "row_structure": "description of how rows are organized"
  }},
  
  "auto_fill_rules": {{
    "fixed_values": {{
      "project_code": {{
        "column": "exact_letter",
        "value": "fixed_value",
        "always_apply": true
      }},
      // ... all fixed auto-fill values
    }},
    "calculated_fields": {{
      "vat_amount": {{
        "column": "exact_letter",
        "calculation": "description",
        "when_apply": "conditions"
      }},
      // ... calculated fields
    }},
    "sequential_fields": {{
      "receipt_number": {{
        "column": "exact_letter",
        "pattern": "B1, B2, B3...",
        "start_index": 1
      }}
    }},
    "default_values_by_type": {{
      "transportation": {{
        "column": "value pairs"
      }},
      "meals": {{
        "column": "value pairs"
      }}
    }}
  }},
  
  "user_prompt_rules": {{
    "always_ask": [
      {{
        "field": "field_name",
        "reason": "why user input needed",
        "column": "exact_letter",
        "prompt_text": "question to ask user"
      }}
    ],
    "ask_if_missing": [
      {{
        "field": "field_name",
        "column": "exact_letter",
        "when": "conditions when to ask",
        "prompt_text": "question"
      }}
    ],
    "ask_if_unclear": [
      // fields that need confirmation when ambiguous
    ]
  }},
  
  "validation_rules": {{
    "required_for_completion": ["list of fields"],
    "quality_checks": ["validation rules"],
    "error_handling": "how to handle missing/invalid data"
  }}
}}

CRITICAL: Be VERY specific and precise. Use EXACT column letters, EXACT row numbers.
Analyze patterns across ALL samples to find consistency.

Return ONLY valid JSON, no additional text:"""

        try:
            # Increase max_tokens for comprehensive training
            original_max_tokens = self.deepseek_api._make_request.__defaults__ if hasattr(self.deepseek_api._make_request, '__defaults__') else None
            
            response = self.deepseek_api._make_request(prompt, max_tokens=4000)
            
            if response and 'choices' in response and len(response['choices']) > 0:
                content = response['choices'][0]['message']['content'].strip()
                
                # Clean JSON - handle multiple markdown formats
                if content.startswith('```json'):
                    content = content[7:]
                elif content.startswith('```'):
                    content = content[3:]
                if content.endswith('```'):
                    content = content[:-3]
                content = content.strip()
                
                # Try to extract JSON from response (handle partial JSON)
                try:
                    knowledge = json.loads(content)
                except json.JSONDecodeError as e:
                    print(f"Warning: JSON parsing error: {e}")
                    print(f"Attempting to extract JSON from response...")
                    # Try to extract JSON object from text
                    import re
                    # Look for JSON object with nested braces
                    json_match = re.search(r'\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}', content, re.DOTALL)
                    if json_match:
                        try:
                            knowledge = json.loads(json_match.group())
                            print("Successfully extracted JSON from response")
                        except Exception as e2:
                            print(f"Failed to parse extracted JSON: {e2}")
                            # Save raw response for debugging
                            with open("deepseek_response_debug.txt", "w", encoding="utf-8") as f:
                                f.write(content)
                            print("Raw response saved to deepseek_response_debug.txt for debugging")
                            raise Exception(f"Could not parse JSON from response: {e}")
                    else:
                        raise Exception(f"Could not find JSON in response: {e}")
                
                # Add metadata
                knowledge['metadata'] = {
                    'samples_analyzed': len(sample_pairs),
                    'pdfs_analyzed': len(pdf_data),
                    'excel_sheets_analyzed': len(excel_data),
                    'training_type': 'comprehensive'
                }
                
                return knowledge
            else:
                raise Exception("Invalid response from DeepSeek")
                
        except Exception as e:
            print(f"Error in comprehensive training: {e}")
            import traceback
            traceback.print_exc()
            return self._get_default_comprehensive_knowledge()
    
    def _get_default_comprehensive_knowledge(self) -> Dict:
        """Default comprehensive knowledge structure"""
        return {
            'extraction_rules': {
                'required_fields': [],
                'optional_fields': [],
                'extraction_priority': 'standard'
            },
            'excel_mapping': {
                'target_sheet': 'Sheet1',
                'header_row': 5,
                'data_start_row': 7,
                'column_mappings': {}
            },
            'auto_fill_rules': {
                'fixed_values': {},
                'calculated_fields': {},
                'sequential_fields': {},
                'default_values_by_type': {}
            },
            'user_prompt_rules': {
                'always_ask': [],
                'ask_if_missing': [],
                'ask_if_unclear': []
            },
            'validation_rules': {
                'required_for_completion': [],
                'quality_checks': [],
                'error_handling': 'skip'
            }
        }

