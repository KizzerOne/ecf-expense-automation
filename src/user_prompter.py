"""Handle user prompts for missing or unclear information"""
from typing import Dict, Optional, List

class UserPrompter:
    """Prompt user for missing or unclear expense information"""
    
    def __init__(self, prompt_rules: Dict, non_interactive: bool = False):
        """
        Initialize user prompter
        
        Args:
            prompt_rules: Rules from knowledge base about when to prompt
            non_interactive: If True, skip prompts and use defaults
        """
        self.prompt_rules = prompt_rules
        self.user_responses = {}  # Cache user responses
        self.non_interactive = non_interactive
    
    def prompt_for_missing_info(self, expense: Dict, expense_index: int) -> Dict:
        """
        Prompt user for missing or unclear information
        
        Args:
            expense: Expense dictionary with extracted data
            expense_index: Index of the expense (for context)
            
        Returns:
            Updated expense dictionary with user-provided values
        """
        always_ask = self.prompt_rules.get('always_ask', [])
        ask_if_missing = self.prompt_rules.get('ask_if_missing', [])
        
        updated_expense = expense.copy()
        
        # Always ask fields
        for field_rule in always_ask:
            field_name = field_rule.get('field')
            if field_name:
                prompt_text = field_rule.get('prompt_text', f"Please provide {field_name}")
                current_value = expense.get(field_name)
                
                # Check if we already have this value cached for this expense
                cache_key = f"{expense_index}_{field_name}"
                if cache_key not in self.user_responses:
                    if self.non_interactive:
                        # Non-interactive mode: use default or existing value
                        default_value = field_rule.get('default_value', '')
                        if not current_value:
                            updated_expense[field_name] = default_value or f"Auto-filled {field_name}"
                        else:
                            updated_expense[field_name] = current_value
                    else:
                        try:
                            user_input = input(f"\n[{expense_index}] {prompt_text}: ").strip()
                            if user_input:
                                self.user_responses[cache_key] = user_input
                                updated_expense[field_name] = user_input
                            else:
                                # Use existing value or keep None
                                updated_expense[field_name] = current_value
                        except (EOFError, KeyboardInterrupt):
                            # Fallback to non-interactive mode
                            default_value = field_rule.get('default_value', '')
                            if not current_value:
                                updated_expense[field_name] = default_value or f"Auto-filled {field_name}"
                            else:
                                updated_expense[field_name] = current_value
                else:
                    updated_expense[field_name] = self.user_responses[cache_key]
        
        # Ask if missing fields
        for field_rule in ask_if_missing:
            field_name = field_rule.get('field')
            current_value = expense.get(field_name)
            
            # Check if field is missing or unclear
            should_ask = False
            if not current_value or current_value == '' or current_value is None:
                should_ask = True
            elif field_rule.get('when'):
                # Check conditional rules
                when_condition = field_rule.get('when', '').lower()
                if 'unclear' in when_condition and isinstance(current_value, str) and len(current_value) < 3:
                    should_ask = True
            
            if should_ask:
                prompt_text = field_rule.get('prompt_text', f"Please provide {field_name}")
                cache_key = f"{expense_index}_{field_name}"
                
                if cache_key not in self.user_responses:
                    if self.non_interactive:
                        # Use default or existing value
                        default_value = field_rule.get('default_value', current_value)
                        updated_expense[field_name] = default_value
                    else:
                        try:
                            user_input = input(f"\n[{expense_index}] {prompt_text} (current: {current_value or 'N/A'}): ").strip()
                            if user_input:
                                self.user_responses[cache_key] = user_input
                                updated_expense[field_name] = user_input
                            else:
                                updated_expense[field_name] = current_value
                        except (EOFError, KeyboardInterrupt):
                            # Fallback: use default or existing
                            default_value = field_rule.get('default_value', current_value)
                            updated_expense[field_name] = default_value
        
        return updated_expense
    
    def batch_prompt(self, expenses: List[Dict]) -> List[Dict]:
        """
        Prompt for all expenses in batch (can show summary first)
        
        Args:
            expenses: List of expense dictionaries
            
        Returns:
            List of updated expense dictionaries
        """
        if not self.non_interactive:
            print("\n" + "=" * 60)
            print("USER INPUT REQUIRED")
            print("=" * 60)
            print(f"Found {len(expenses)} expenses that may need user input.")
            print("Please provide missing information when prompted.")
            print("-" * 60)
        else:
            print(f"\nProcessing {len(expenses)} expenses in non-interactive mode (using defaults)...")
        
        updated_expenses = []
        for idx, expense in enumerate(expenses, start=1):
            updated = self.prompt_for_missing_info(expense, idx)
            updated_expenses.append(updated)
        
        return updated_expenses

