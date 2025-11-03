"""Rename PDF files based on extracted content using DeepSeek API"""
import os
from pathlib import Path
from typing import Optional, Dict
from datetime import datetime
import re

class FileRenamer:
    """Rename PDF files based on extracted expense information"""
    
    def __init__(self, deepseek_api, config):
        """
        Initialize file renamer
        
        Args:
            deepseek_api: DeepSeekAPI instance
            config: Configuration object
        """
        self.deepseek_api = deepseek_api
        self.config = config
    
    def generate_filename(self, expense_data: Dict, original_filename: str) -> str:
        """
        Generate a descriptive filename from expense data
        
        Args:
            expense_data: Dictionary with expense information
            original_filename: Original PDF filename
            
        Returns:
            New filename (without extension)
        """
        # Extract bill number (receipt number) - should be at the start like "B1", "B2", etc.
        bill_number = None
        receipt_number = expense_data.get('receipt_number', '')
        if receipt_number:
            # Check if it's in format B1, B2, B3, etc. (require B prefix)
            bill_match = re.match(r'^([B]\d+)$', str(receipt_number).strip().upper())
            if bill_match:
                bill_number = bill_match.group(1)
        
        # Also try to extract from original filename (in case it already has B1-, B2-, etc.)
        if not bill_number:
            filename_bill_match = re.search(r'^([B]\d+)-', original_filename, re.IGNORECASE)
            if filename_bill_match:
                bill_number = filename_bill_match.group(1).upper()
        
        # Extract components
        date = expense_data.get('date', '')
        vendor = expense_data.get('vendor', '')
        amount = expense_data.get('amount', '')
        description = expense_data.get('description', '')
        category = expense_data.get('category', '')
        
        # Clean vendor name for filename
        if vendor:
            vendor_clean = self._clean_for_filename(vendor)
        else:
            vendor_clean = 'Unknown'
        
        # Format date
        if date:
            try:
                # Parse date and format
                date_obj = datetime.strptime(date, "%Y-%m-%d")
                date_str = date_obj.strftime("%Y%m%d")
            except:
                date_str = date.replace('-', '')[:8] if len(date) >= 10 else ''
        else:
            date_str = ''
        
        # Format amount
        amount_str = ''
        if amount:
            try:
                amount_float = float(amount)
                # Format as integer if whole number, otherwise 2 decimals
                if amount_float == int(amount_float):
                    amount_str = str(int(amount_float))
                else:
                    amount_str = f"{amount_float:.2f}".rstrip('0').rstrip('.')
            except:
                amount_str = str(amount).replace('.', '')
        
        # Build filename components
        parts = []
        
        # BILL NUMBER FIRST (if available) - this is the requirement
        if bill_number:
            parts.append(bill_number)
        
        # Date next (if no bill number, date goes first)
        if date_str and not bill_number:
            parts.append(date_str)
        
        # Vendor (important identifier)
        if vendor_clean and vendor_clean != 'Unknown':
            parts.append(vendor_clean)
        
        # If we have nothing meaningful yet, add placeholder
        if len(parts) == 0:
            parts.append('NO_DATE' if not date_str else date_str)
        
        # Category (shortened) - only if meaningful
        if category and category != 'Other' and len(category) > 0:
            category_short = category[:10] if len(category) <= 10 else category.split()[0]
            if category_short not in parts:
                parts.append(category_short)
        
        # Description (only if vendor is missing or very generic)
        if description and not vendor_clean:
            desc_clean = self._clean_for_filename(description)
            if desc_clean and len(desc_clean) > 0 and len(desc_clean) < 30:
                parts.append(desc_clean[:25])
        
        # Amount at end (always include if available)
        if amount_str:
            parts.append(f"{amount_str}CNY")
        
        # Join parts - ensure we have at least something
        if len(parts) > 0:
            new_filename = '_'.join(parts)
        else:
            # Fallback: use original name without extension
            new_filename = Path(original_filename).stem
        
        # Ensure filename is valid and not too long
        new_filename = self._sanitize_filename(new_filename)
        
        return new_filename
    
    def rename_pdf_with_deepseek(self, pdf_path: str, pdf_text: str) -> Optional[str]:
        """
        Rename PDF file based on DeepSeek extraction
        
        Args:
            pdf_path: Path to PDF file
            pdf_text: Extracted text from PDF
            
        Returns:
            New file path if renamed, None otherwise
        """
        if not self.deepseek_api:
            return None
        
        original_path = Path(pdf_path)
        original_filename = original_path.name
        
        try:
            # Extract expense info using DeepSeek
            expense_data = self.deepseek_api.extract_expense_info(pdf_text, original_filename)
            
            if not expense_data:
                print(f"  ⚠️ Could not extract info for renaming: {original_filename}")
                return None
            
            # Generate new filename
            new_filename_base = self.generate_filename(expense_data, original_filename)
            new_filename = f"{new_filename_base}.pdf"
            new_path = original_path.parent / new_filename
            
            # Check if target file already exists
            # For transportation pairs, use _details suffix for the second file (travel details)
            if new_path.exists() and new_path != original_path:
                # Check if this is a transportation expense (likely a pair)
                is_transportation = expense_data.get('category', '').lower() in ['transportation', 'transport']
                source_files = expense_data.get('_source_files', [])
                is_pair = len(source_files) > 1 if source_files else False
                
                if is_transportation and is_pair:
                    # Use _details suffix for transportation travel details file
                    new_filename = f"{new_filename_base}_details.pdf"
                    new_path = original_path.parent / new_filename
                    # If _details also exists, fall back to numbered suffix
                    counter = 2
                    while new_path.exists() and new_path != original_path:
                        new_filename = f"{new_filename_base}_{counter}.pdf"
                        new_path = original_path.parent / new_filename
                        counter += 1
                else:
                    # Regular collision handling with numbered suffix
                    counter = 1
                    while new_path.exists() and new_path != original_path:
                        new_filename = f"{new_filename_base}_{counter}.pdf"
                        new_path = original_path.parent / new_filename
                        counter += 1
            
            # Rename file
            if new_path != original_path:
                original_path.rename(new_path)
                print(f"  Renamed: {original_filename}")
                print(f"    -> {new_filename}")
                return str(new_path)
            
        except Exception as e:
            print(f"  ERROR renaming {original_filename}: {str(e)}")
            return None
        
        return None
    
    def rename_pdf_with_expense_data(self, pdf_path: str, expense_data: Dict) -> Optional[str]:
        """
        Rename PDF file using already extracted expense data (includes bill number)
        
        Args:
            pdf_path: Path to PDF file
            expense_data: Dictionary with expense information (including receipt_number)
            
        Returns:
            New file path if renamed, None otherwise
        """
        if not expense_data:
            return None
        
        original_path = Path(pdf_path)
        original_filename = original_path.name
        
        try:
            # Generate new filename from expense data
            new_filename_base = self.generate_filename(expense_data, original_filename)
            
            # Check if this is a transportation expense with a pair, and if this is the travel details file
            is_transportation = expense_data.get('category', '').lower() in ['transportation', 'transport']
            source_files = expense_data.get('_source_files', [])
            is_pair = len(source_files) > 1 if source_files else False
            is_travel_file_map = expense_data.get('_is_travel_file', {})
            is_travel_file = is_travel_file_map.get(str(pdf_path), False)
            
            # For transportation pairs, add _details suffix to travel details file
            if is_transportation and is_pair and is_travel_file:
                new_filename = f"{new_filename_base}_details.pdf"
            else:
                new_filename = f"{new_filename_base}.pdf"
            
            new_path = original_path.parent / new_filename
            
            # Check if target file already exists and handle collisions
            if new_path.exists() and new_path != original_path:
                # For transportation travel details, try numbered suffix after _details
                if is_transportation and is_pair and is_travel_file:
                    counter = 2
                    while new_path.exists() and new_path != original_path:
                        new_filename = f"{new_filename_base}_details_{counter}.pdf"
                        new_path = original_path.parent / new_filename
                        counter += 1
                else:
                    # Regular collision handling with numbered suffix
                    counter = 1
                    while new_path.exists() and new_path != original_path:
                        new_filename = f"{new_filename_base}_{counter}.pdf"
                        new_path = original_path.parent / new_filename
                        counter += 1
            
            # Rename file
            if new_path != original_path:
                original_path.rename(new_path)
                print(f"  Renamed: {original_filename}")
                print(f"    -> {new_filename}")
                return str(new_path)
            
        except Exception as e:
            print(f"  ERROR renaming {original_filename}: {str(e)}")
            return None
        
        return None
    
    def _clean_for_filename(self, text: str) -> str:
        """Clean text for use in filename"""
        if not text:
            return ''
        
        # Remove special characters
        text = re.sub(r'[<>:"/\\|?*]', '', text)
        # Remove extra spaces
        text = re.sub(r'\s+', ' ', text).strip()
        # Replace spaces with underscores
        text = text.replace(' ', '_')
        # Limit length
        if len(text) > 30:
            text = text[:30]
        
        return text
    
    def _sanitize_filename(self, filename: str) -> str:
        """Sanitize filename to ensure it's valid"""
        # Remove invalid characters
        invalid_chars = '<>:"/\\|?*'
        for char in invalid_chars:
            filename = filename.replace(char, '_')
        
        # Limit total length (Windows limit is 255, but keep it shorter)
        if len(filename) > 200:
            filename = filename[:200]
        
        # Remove leading/trailing dots and spaces (Windows doesn't allow)
        filename = filename.strip('. ')
        
        # Ensure it's not empty
        if not filename:
            filename = 'unnamed'
        
        return filename

