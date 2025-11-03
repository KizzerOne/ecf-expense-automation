"""Parser for Didi (滴滴出行) receipts and invoices"""
from .generic_parser import GenericParser
import re
from typing import Dict

class DidiParser(GenericParser):
    """Parser for Didi ride-hailing receipts"""
    
    def parse(self, text: str, filename: str = "") -> Dict:
        """
        Parse Didi receipt/invoice
        
        Args:
            text: Extracted text from PDF
            filename: PDF filename
            
        Returns:
            Dictionary with parsed expense information
        """
        result = super().parse(text, filename)
        
        # Override with Didi-specific parsing
        result['vendor'] = 'Didi (滴滴出行)'
        result['category'] = 'Transportation'
        
        # Try to extract trip details
        trip_match = re.search(r'行程|Trip|Route', text, re.IGNORECASE)
        if trip_match:
            result['description'] = 'Didi ride-hailing trip'
        
        return result


