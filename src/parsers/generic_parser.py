"""Generic parser for receipts and invoices"""
import re
from datetime import datetime
from typing import Dict, Optional

class GenericParser:
    """Generic parser for extracting expense information"""
    
    def __init__(self):
        """Initialize parser patterns"""
        self.date_patterns = [
            r'(\d{4})[年\-/](\d{1,2})[月\-/](\d{1,2})',  # 2024年1月15日
            r'(\d{4})-(\d{2})-(\d{2})',  # 2024-01-15
            r'(\d{2})/(\d{2})/(\d{4})',  # 15/01/2024
        ]
        
        self.amount_patterns = [
            # Prioritize total amounts (most reliable)
            r'价税合计.*?[¥￥]\s*(\d+\.?\d*)',  # Total including tax (价税合计)
            r'合计[：:]\s*[¥￥]?\s*(\d+\.?\d*)',  # Total (合计)
            r'总计[：:]\s*[¥￥]?\s*(\d+\.?\d*)',  # Grand total (总计)
            r'金额[：:]\s*[¥￥]?\s*(\d+\.?\d*)',  # Amount (金额)
            r'[¥￥]\s*(\d+\.?\d*)',  # Any amount with currency symbol
            r'(\d+\.?\d*)\s*元',  # Amount with 元
        ]
    
    def parse(self, text: str, filename: str = "") -> Dict:
        """
        Parse receipt/invoice text
        
        Args:
            text: Extracted text from PDF
            filename: PDF filename for context
            
        Returns:
            Dictionary with parsed expense information
        """
        result = {
            'date': None,
            'amount': None,
            'vendor': None,
            'description': self._extract_description(filename),
            'category': self._infer_category(filename),
            'invoice_number': self._extract_invoice_number(text),
            'currency': 'CNY'
        }
        
        # Extract date
        result['date'] = self._extract_date(text)
        
        # Extract amount
        result['amount'] = self._extract_amount(text)
        
        # Extract vendor
        result['vendor'] = self._extract_vendor(text, filename)
        
        return result
    
    def _extract_date(self, text: str) -> Optional[str]:
        """Extract date from text"""
        for pattern in self.date_patterns:
            match = re.search(pattern, text)
            if match:
                try:
                    groups = match.groups()
                    if len(groups) == 3:
                        year, month, day = groups
                        date_str = f"{year}-{month.zfill(2)}-{day.zfill(2)}"
                        # Validate date
                        datetime.strptime(date_str, "%Y-%m-%d")
                        return date_str
                except:
                    continue
        return None
    
    def _extract_amount(self, text: str) -> Optional[float]:
        """Extract amount from text, prioritizing total amounts"""
        # First, try to find total amounts explicitly (most reliable)
        total_patterns = [
            r'价税合计.*?[¥￥]\s*(\d+\.?\d*)',  # Total including tax (价税合计)
            r'合计[：:]\s*[¥￥]?\s*(\d+\.?\d*)',  # Total (合计)
            r'总计[：:]\s*[¥￥]?\s*(\d+\.?\d*)',  # Grand total (总计)
        ]
        
        for pattern in total_patterns:
            match = re.search(pattern, text, re.DOTALL | re.IGNORECASE)
            if match:
                try:
                    amount_str = match.group(1)
                    amount = float(amount_str)
                    # Validate: total should be reasonable (not negative, not too large)
                    if amount > 0 and amount < 1000000:
                        return amount
                except:
                    continue
        
        # Fallback to other patterns
        for pattern in self.amount_patterns:
            if pattern not in total_patterns:  # Skip patterns we already tried
                match = re.search(pattern, text)
                if match:
                    try:
                        amount_str = match.group(1)
                        amount = float(amount_str)
                        # Validate: amount should be reasonable
                        if amount > 0 and amount < 1000000:
                            return amount
                    except:
                        continue
        return None
    
    def _extract_vendor(self, text: str, filename: str) -> Optional[str]:
        """Extract vendor name from text or filename"""
        # Try common vendor keywords
        vendors = ['滴滴', 'Didi', '悦道', 'YueDao', 'Coffee', 'Mobile']
        for vendor in vendors:
            if vendor.lower() in text.lower() or vendor.lower() in filename.lower():
                return vendor
        return None
    
    def _extract_invoice_number(self, text: str) -> Optional[str]:
        """Extract invoice number from text"""
        patterns = [
            r'发票号码[：:]\s*([A-Z0-9]+)',
            r'发票代码[：:]\s*([A-Z0-9]+)',
            r'Invoice\s*[Nn]o[.:]\s*([A-Z0-9]+)',
        ]
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                return match.group(1)
        return None
    
    def _extract_description(self, filename: str) -> str:
        """Extract description from filename"""
        # Remove common prefixes and extensions
        desc = filename.replace('.pdf', '').replace('B1-', '').replace('B2-', '').replace('B3-', '')
        return desc.strip()
    
    def _infer_category(self, filename: str) -> str:
        """Infer category from filename"""
        filename_lower = filename.lower()
        if 'didi' in filename_lower or '滴滴' in filename_lower:
            return 'Transportation'
        elif 'yuedao' in filename_lower or '悦道' in filename_lower:
            return 'Transportation'
        elif 'coffee' in filename_lower:
            return 'Meals'
        elif 'mobile' in filename_lower:
            return 'Communication'
        else:
            return 'Other'


