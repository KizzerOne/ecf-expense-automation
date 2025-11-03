"""Excel file writer for expense claims"""
import pandas as pd
from pathlib import Path
from typing import List, Dict, Optional
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

class ExcelWriter:
    """Write expense data to Excel files"""
    
    def __init__(self, output_path: str, sheet_name: str = "Expense Details"):
        """
        Initialize Excel writer
        
        Args:
            output_path: Path to output Excel file
            sheet_name: Name of the sheet to write to
        """
        self.output_path = output_path
        self.sheet_name = sheet_name
        self.columns = [
            'Receipt Number',
            'Date',
            'Vendor',
            'Description',
            'Amount',
            'Category',
            'Invoice Number',
            'Currency',
            'Notes'
        ]
    
    def write_expenses(self, expenses: List[Dict], template_path: Optional[str] = None):
        """
        Write expense data to Excel file
        
        Args:
            expenses: List of expense dictionaries
            template_path: Optional path to Excel template file
        """
        # Create DataFrame
        df_data = []
        for idx, expense in enumerate(expenses, start=1):
            df_data.append({
                'Receipt Number': f"B{idx}",
                'Date': expense.get('date'),
                'Vendor': expense.get('vendor'),
                'Description': expense.get('description'),
                'Amount': expense.get('amount'),
                'Category': expense.get('category'),
                'Invoice Number': expense.get('invoice_number'),
                'Currency': expense.get('currency', 'CNY'),
                'Notes': expense.get('notes', '')
            })
        
        df = pd.DataFrame(df_data)
        
        # Write to Excel
        if template_path and Path(template_path).exists():
            # Append to existing template
            self._write_to_template(df, template_path)
        else:
            # Create new Excel file
            with pd.ExcelWriter(self.output_path, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name=self.sheet_name, index=False)
            
            # Format the Excel file
            self._format_excel()
    
    def _write_to_template(self, df: pd.DataFrame, template_path: str):
        """
        Write data to existing Excel template
        
        Args:
            df: DataFrame with expense data
            template_path: Path to template Excel file
        """
        # Load template
        wb = openpyxl.load_workbook(template_path)
        
        # Find or create sheet
        if self.sheet_name in wb.sheetnames:
            ws = wb[self.sheet_name]
        else:
            ws = wb.create_sheet(self.sheet_name)
        
        # Find starting row (after headers if they exist)
        start_row = 1
        if ws.max_row > 0:
            # Check if headers exist
            first_row = [cell.value for cell in ws[1]]
            if 'Date' in first_row or 'Vendor' in first_row:
                start_row = ws.max_row + 1
        
        # Write data
        for idx, row in df.iterrows():
            for col_idx, col_name in enumerate(self.columns, start=1):
                cell = ws.cell(row=start_row + idx, column=col_idx)
                cell.value = row[col_name]
        
        # Save
        wb.save(self.output_path)
    
    def _format_excel(self):
        """Format the Excel file with styles"""
        try:
            wb = openpyxl.load_workbook(self.output_path)
            ws = wb[self.sheet_name]
            
            # Header formatting
            header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF")
            
            for col_idx, col_name in enumerate(self.columns, start=1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            
            # Auto-adjust column widths
            for col_idx in range(1, len(self.columns) + 1):
                column_letter = get_column_letter(col_idx)
                ws.column_dimensions[column_letter].width = 15
            
            # Freeze header row
            ws.freeze_panes = "A2"
            
            wb.save(self.output_path)
        except Exception as e:
            print(f"Warning: Could not format Excel file: {e}")


