"""Parser for YueDao (悦道用车) receipts and invoices"""
from .generic_parser import GenericParser
from typing import Dict

class YueDaoParser(GenericParser):
    """Parser for YueDao ride-hailing receipts"""
    
    def parse(self, text: str, filename: str = "") -> Dict:
        """
        Parse YueDao receipt/invoice
        
        Args:
            text: Extracted text from PDF
            filename: PDF filename
            
        Returns:
            Dictionary with parsed expense information
        """
        result = super().parse(text, filename)
        
        # Override with YueDao-specific parsing
        result['vendor'] = 'YueDao (悦道用车)'
        result['category'] = 'Transportation'
        result['description'] = 'YueDao ride-hailing service'
        
        return result


