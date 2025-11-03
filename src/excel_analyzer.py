"""Analyze Excel file structure using DeepSeek API"""
import pandas as pd
from pathlib import Path
from typing import Dict, List, Optional
from .deepseek_api import DeepSeekAPI

class ExcelAnalyzer:
    """Analyze Excel file structure and map columns using DeepSeek"""
    
    def __init__(self, deepseek_api: DeepSeekAPI):
        """
        Initialize Excel analyzer
        
        Args:
            deepseek_api: DeepSeekAPI instance
        """
        self.deepseek_api = deepseek_api
    
    def analyze_excel_structure(self, excel_path: str) -> Dict:
        """
        Analyze Excel file structure using DeepSeek
        
        Args:
            excel_path: Path to Excel file
            
        Returns:
            Dictionary with Excel structure information
        """
        try:
            # Read Excel file
            xls = pd.ExcelFile(excel_path)
            sheets_info = {}
            
            for sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, header=None, nrows=20)
                
                # Convert to text representation for DeepSeek
                excel_text = self._dataframe_to_text(df, sheet_name)
                
                # Use DeepSeek to analyze structure
                structure = self._analyze_with_deepseek(excel_text, sheet_name)
                
                sheets_info[sheet_name] = {
                    'raw_df': df,
                    'structure': structure,
                    'columns': df.columns.tolist() if len(df) > 0 else []
                }
            
            return {
                'sheets': sheets_info,
                'sheet_names': xls.sheet_names
            }
            
        except Exception as e:
            raise Exception(f"Error analyzing Excel structure: {str(e)}")
    
    def _dataframe_to_text(self, df: pd.DataFrame, sheet_name: str) -> str:
        """Convert DataFrame to text representation"""
        lines = [f"Sheet: {sheet_name}"]
        lines.append(f"Shape: {df.shape[0]} rows x {df.shape[1]} columns")
        lines.append("")
        lines.append("Content (first 20 rows):")
        
        # Show first 20 rows
        for idx, row in df.head(20).iterrows():
            row_data = [str(val) if pd.notna(val) else "" for val in row.values]
            lines.append(f"Row {idx+1}: {' | '.join(row_data)}")
        
        return "\n".join(lines)
    
    def _analyze_with_deepseek(self, excel_text: str, sheet_name: str) -> Dict:
        """
        Use DeepSeek to analyze Excel structure and determine mapping
        
        Args:
            excel_text: Text representation of Excel content
            sheet_name: Name of the sheet
            
        Returns:
            Dictionary with structure analysis
        """
        prompt = f"""Analyze this Excel file structure and determine how to map expense data.

Excel content:
{excel_text}

Please provide a JSON response with:
- target_sheet: Which sheet should receive expense data (sheet name)
- header_row: Row number where column headers are (1-indexed, 0 if no headers)
- column_mapping: Dictionary mapping expense fields to Excel column letters/indices:
  - date: column for transaction date
  - amount: column for amount
  - vendor: column for vendor/merchant name
  - description: column for description
  - category: column for category
  - invoice_number: column for invoice number
  - receipt_number: column for receipt number (like B1, B2, etc.)
  
For column_mapping, use column letters (A, B, C, etc.) if you can identify them, or use indices (1, 2, 3, etc.) if columns are numbered.

If the Excel has a specific format or structure, describe it.

Return ONLY valid JSON, no additional text:"""

        try:
            response = self.deepseek_api._make_request(prompt)
            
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
                structure = json.loads(content)
                return structure
            else:
                # Fallback to default structure
                return self._default_structure()
                
        except Exception as e:
            print(f"Warning: DeepSeek analysis failed: {e}, using default structure")
            return self._default_structure()
    
    def _default_structure(self) -> Dict:
        """Default Excel structure if DeepSeek fails"""
        return {
            'target_sheet': 'Expense Details',
            'header_row': 1,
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
        }
    
    def map_expense_to_excel_format(self, expenses: List[Dict], structure: Dict) -> List[List]:
        """
        Map expense data to match Excel format
        
        Args:
            expenses: List of expense dictionaries
            structure: Excel structure from analysis
            
        Returns:
            List of rows ready to write to Excel
        """
        mapping = structure.get('column_mapping', {})
        rows = []
        
        for idx, expense in enumerate(expenses, start=1):
            row = []
            
            # Map each field according to structure
            receipt_num = f"B{idx}"
            row.append(receipt_num if 'receipt_number' in mapping else expense.get('receipt_number', receipt_num))
            row.append(expense.get('date'))
            row.append(expense.get('vendor'))
            row.append(expense.get('description'))
            row.append(expense.get('amount'))
            row.append(expense.get('category'))
            row.append(expense.get('invoice_number'))
            row.append(expense.get('currency', 'CNY'))
            row.append(expense.get('notes', ''))
            
            rows.append(row)
        
        return rows

