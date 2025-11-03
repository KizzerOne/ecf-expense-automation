"""Parser for mobile phone fee receipts"""
from .generic_parser import GenericParser
from typing import Dict
import re

class MobileParser(GenericParser):
    """Parser for mobile service fee invoices"""
    
    def parse(self, text: str, filename: str = "") -> Dict:
        """
        Parse mobile fee invoice
        
        Args:
            text: Extracted text from PDF
            filename: PDF filename
            
        Returns:
            Dictionary with parsed expense information
        """
        result = super().parse(text, filename)
        
        # Override with mobile-specific parsing
        result['category'] = 'Communication'
        result['vendor'] = 'Mobile Service Provider'
        
        # Extract month from filename
        month_match = re.search(r'(June|July|August|September|Aug|Sep|Jun|Jul)', filename, re.IGNORECASE)
        if month_match:
            month = month_match.group(1)
            result['description'] = f'Mobile phone fee - {month}'
        else:
            result['description'] = 'Mobile phone fee'
        
        return result


