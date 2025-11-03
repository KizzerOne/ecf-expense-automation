"""Auto-fill fields based on learned rules"""
from typing import Dict, List

class AutoFiller:
    """Auto-fill Excel fields based on rules from knowledge base"""
    
    def __init__(self, auto_fill_rules: Dict):
        """
        Initialize auto-filler
        
        Args:
            auto_fill_rules: Rules from knowledge base for auto-filling
        """
        self.auto_fill_rules = auto_fill_rules
    
    def apply_auto_fill(self, expense: Dict, expense_index: int, excel_mapping: Dict) -> Dict:
        """
        Apply auto-fill rules to expense data
        
        Args:
            expense: Expense dictionary
            expense_index: Index of expense (for sequential fields)
            excel_mapping: Excel column mapping
            
        Returns:
            Dictionary with auto-filled fields and their column positions
        """
        auto_filled = {}
        
        # Fixed values (always apply)
        fixed_values = self.auto_fill_rules.get('fixed_values', {})
        for field_name, field_rule in fixed_values.items():
            if field_rule.get('always_apply', True):
                column = field_rule.get('column')
                value = field_rule.get('value')
                if column and value:
                    auto_filled[field_name] = {
                        'column': column,
                        'value': value
                    }
        
        # Sequential fields (like receipt numbers)
        sequential_fields = self.auto_fill_rules.get('sequential_fields', {})
        for field_name, field_rule in sequential_fields.items():
            column = field_rule.get('column')
            pattern = field_rule.get('pattern', 'B{index}')
            start_index = field_rule.get('start_index', 1)
            
            if column and pattern:
                # Generate value based on pattern
                index = start_index + expense_index - 1
                value = pattern.replace('{index}', str(index))
                
                auto_filled[field_name] = {
                    'column': column,
                    'value': value
                }
        
        # Default values by expense type
        default_by_type = self.auto_fill_rules.get('default_values_by_type', {})
        expense_category = expense.get('category', '').lower()
        
        for exp_type, defaults in default_by_type.items():
            if exp_type.lower() in expense_category or expense_category in exp_type.lower():
                for field_name, value in defaults.items():
                    if field_name not in auto_filled:  # Don't override existing
                        auto_filled[field_name] = {
                            'column': None,  # Will be looked up from mapping
                            'value': value
                        }
        
        # Calculated fields
        calculated_fields = self.auto_fill_rules.get('calculated_fields', {})
        for field_name, field_rule in calculated_fields.items():
            if self._should_calculate(field_rule, expense):
                calculation = field_rule.get('calculation', '')
                column = field_rule.get('column')
                
                if column and calculation:
                    value = self._calculate_value(calculation, expense)
                    if value is not None:
                        auto_filled[field_name] = {
                            'column': column,
                            'value': value
                        }
        
        return auto_filled
    
    def _should_calculate(self, field_rule: Dict, expense: Dict) -> bool:
        """Determine if calculation should be applied"""
        when_apply = field_rule.get('when_apply', 'always')
        
        if when_apply == 'always':
            return True
        
        # Check conditions
        conditions = when_apply.split(' and ')
        for condition in conditions:
            if '=' in condition:
                field, expected = condition.split('=')
                if expense.get(field.strip()) != expected.strip():
                    return False
        
        return True
    
    def _calculate_value(self, calculation: str, expense: Dict) -> float:
        """Calculate field value based on formula"""
        try:
            # Simple calculations (can be extended)
            if 'vat' in calculation.lower():
                # Calculate VAT if needed
                amount = expense.get('amount', 0)
                if amount:
                    # Assume 6% VAT for services in China
                    vat_rate = 0.06
                    vat = float(amount) * vat_rate / (1 + vat_rate)
                    return round(vat, 2)
            
            # Add more calculation types as needed
            return None
        except Exception:
            return None

