"""Parser for coffee expense receipts"""
from .generic_parser import GenericParser
from typing import Dict

class CoffeeParser(GenericParser):
    """Parser for coffee shop receipts"""
    
    def parse(self, text: str, filename: str = "") -> Dict:
        """
        Parse coffee receipt
        
        Args:
            text: Extracted text from PDF
            filename: PDF filename
            
        Returns:
            Dictionary with parsed expense information
        """
        result = super().parse(text, filename)
        
        # Override with coffee-specific parsing
        result['category'] = 'Meals'
        result['description'] = 'Coffee expense'
        
        # Try to extract vendor from filename
        if 'MMT' in filename:
            result['vendor'] = 'MMT'
        elif 'Pigent' in filename:
            result['vendor'] = 'Pigent'
        else:
            result['vendor'] = 'Coffee Shop'
        
        return result


