"""Enhanced LLM API service layer with improved methods and utilities"""
from typing import Dict, List, Optional, Any, Callable, Union
from .deepseek_api import DeepSeekAPI
from .qwen_api import QwenAPI
import json
import re
from pathlib import Path


class DeepSeekService:
    """
    Enhanced service layer for LLM APIs (DeepSeek or Qwen) with:
    - Structured prompt templates
    - Batch processing support
    - Response caching (optional)
    - Better error handling
    - Response validation and parsing
    """
    
    def __init__(self, api: Union[DeepSeekAPI, QwenAPI], enable_cache: bool = False):
        """
        Initialize LLM service
        
        Args:
            api: DeepSeekAPI or QwenAPI instance
            enable_cache: Whether to enable response caching
        """
        self.api = api
        self.cache = {} if enable_cache else None
        self.description_learning = self._load_description_learning()
    
    def _load_description_learning(self) -> Dict:
        """Load learned description patterns from file"""
        try:
            learning_file = Path('description_learning.json')
            if learning_file.exists():
                with open(learning_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
        except Exception:
            pass
        return {}
    
    def extract_expense_with_template(
        self, 
        pdf_text: str, 
        filename: str = "",
        template_name: str = "standard",
        custom_fields: Optional[Dict] = None
    ) -> Dict[str, Any]:
        """
        Extract expense info using structured templates
        
        Args:
            pdf_text: PDF text content
            filename: PDF filename
            template_name: Template to use (standard, detailed, minimal)
            custom_fields: Custom fields to extract
            
        Returns:
            Extracted expense dictionary
        """
        templates = {
            "standard": {
                "fields": [
                    "date (YYYY-MM-DD)",
                    "amount (numeric)",
                    "vendor (normalized English name)",
                    "category (Transportation/Meals/Mobile/Other)",
                    "description",
                    "invoice_number",
                    "amount_excluding_vat",
                    "vat_amount"
                ],
                "instructions": "Extract standard expense fields. Normalize vendor names to English."
            },
            "detailed": {
                "fields": [
                    "date",
                    "amount",
                    "vendor",
                    "category",
                    "description",
                    "invoice_number",
                    "amount_excluding_vat",
                    "vat_amount",
                    "from_location",
                    "to_location",
                    "pickup_time",
                    "dropoff_time"
                ],
                "instructions": "Extract all available expense details including locations and timestamps."
            },
            "minimal": {
                "fields": ["date", "amount", "vendor", "category"],
                "instructions": "Extract only essential fields."
            }
        }
        
        template = templates.get(template_name, templates["standard"])
        fields = template["fields"]
        if custom_fields:
            fields.extend(custom_fields)
        
        # Build description extraction instructions from learned patterns
        description_instructions = self._build_description_instructions()
        
        prompt = f"""Extract expense information from this receipt/invoice using the following template:

TEMPLATE: {template_name}
INSTRUCTIONS: {template["instructions"]}

REQUIRED FIELDS:
{chr(10).join(f"- {field}" for field in fields)}

ADDITIONAL RULES:
- All output must be in English
- Dates must be in YYYY-MM-DD format
- Amounts must be numeric values only
- Vendor names should be normalized (e.g., restaurants -> "Restaurant", DiDi companies -> "DiDi")
- Categories: Transportation, Meals, Mobile, Other
- IMPORTANT: Coffee expenses should be categorized as "Meals", not "Other"
- For Transportation expenses, split amount into amount_excluding_vat and vat_amount (6% VAT for DiDi)

{description_instructions}

Filename: {filename}

Receipt Text:
{pdf_text[:4000]}

IMPORTANT FOR MEAL DESCRIPTIONS:
- Look for the '备注' (notes/remarks) field in the PDF
- If '备注' contains a pattern like 'Company Name (person name)' or 'Company Name person name' (e.g., '上汽海外出行 zhouxiangyu' or '上汽海外出行(zhouxiangyu)' or '智元机器人 (pengsiwei)'), extract it
- Format meal descriptions as: 'Service Name - Company Name (person name)' when this pattern is found
- Examples: '餐饮服务 - 上汽海外出行 (zhouxiangyu)', '餐饮服务 - 智元机器人 (pengsiwei)'

Return ONLY valid JSON matching this structure:
{{
  "date": "YYYY-MM-DD",
  "amount": number,
  "vendor": "normalized English name",
  "category": "Transportation|Meals|Mobile|Other",
  "description": "string",
  "invoice_number": "string or null",
  "amount_excluding_vat": number or null,
  "vat_amount": number or null,
  "currency": "CNY"
}}

Return ONLY valid JSON, no additional text:"""
        
        return self._extract_and_parse(prompt)
    
    def batch_extract_expenses(
        self,
        pdf_data_list: List[Dict[str, str]],
        progress_callback: Optional[Callable] = None
    ) -> List[Dict[str, Any]]:
        """
        Extract expenses from multiple PDFs in batch
        
        Args:
            pdf_data_list: List of dicts with 'text' and 'filename' keys
            progress_callback: Optional callback function(current, total)
            
        Returns:
            List of extracted expense dictionaries
        """
        results = []
        total = len(pdf_data_list)
        
        for idx, pdf_data in enumerate(pdf_data_list, 1):
            try:
                expense = self.extract_expense_with_template(
                    pdf_data.get('text', ''),
                    pdf_data.get('filename', ''),
                    template_name='standard'
                )
                results.append(expense)
                
                if progress_callback:
                    progress_callback(idx, total)
                    
            except Exception as e:
                # Add error info but continue processing
                results.append({
                    'error': str(e),
                    'filename': pdf_data.get('filename', 'unknown')
                })
        
        return results
    
    def analyze_excel_structure(
        self,
        excel_content: str,
        pdf_samples: Optional[List[str]] = None
    ) -> Dict[str, Any]:
        """
        Analyze Excel structure with context from PDF samples
        
        Args:
            excel_content: Text representation of Excel structure
            pdf_samples: Optional list of PDF text samples for context
            
        Returns:
            Dictionary with analyzed Excel structure
        """
        pdf_context = ""
        if pdf_samples:
            pdf_context = f"\n\nSAMPLE PDF CONTEXT:\n{chr(10).join(pdf_samples[:3])}"
        
        prompt = f"""Analyze this Excel expense claim form structure:

EXCEL STRUCTURE:
{excel_content[:2000]}
{pdf_context}

Provide a JSON response with:
{{
  "target_sheet": "sheet name",
  "header_row": row_number,
  "data_start_row": row_number,
  "column_mapping": {{
    "receipt_number": "column_letter",
    "from_date": "column_letter",
    "to_date": "column_letter",
    "project_code": "column_letter",
    "customer_name": "column_letter",
    "transport_mode": "column_letter",
    "description": "column_letter",
    "business_transport_amount": "column_letter",
    "business_transport_vat": "column_letter",
    "business_meal_amount": "column_letter",
    "business_meal_vat": "column_letter",
    "mobile_phone_amount": "column_letter",
    "others_amount": "column_letter",
    "total_amount": "column_letter"
  }},
  "format_notes": "any formatting requirements"
}}

Return ONLY valid JSON:"""
        
        return self._extract_and_parse(prompt)
    
    def learn_address_abbreviations(
        self,
        address_list: List[str],
        known_mappings: Optional[Dict[str, str]] = None
    ) -> Dict[str, Any]:
        """
        Learn address abbreviations from observed addresses
        
        Args:
            address_list: List of observed addresses
            known_mappings: Known mappings (e.g., {"阳光城": "Home", "T9": "T9"})
            
        Returns:
            Dictionary with abbreviations and rules
        """
        known_str = ""
        if known_mappings:
            known_str = f"\nKNOWN MAPPINGS:\n{json.dumps(known_mappings, indent=2, ensure_ascii=False)}"
        
        prompt = f"""Analyze these addresses and create abbreviation rules:

OBSERVED ADDRESSES:
{chr(10).join(address_list[:30])}
{known_str}

REQUIREMENTS:
1. Company office addresses -> "T9"
2. Addresses containing "阳光城" -> "Home"
3. Create additional short English abbreviations for recurring locations
4. All outputs must be in English

Return JSON:
{{
  "abbreviations": {{
    "阳光城": "Home",
    "example_office_address": "T9",
    "other_location": "ShortName"
  }},
  "rules": [
    "If contains 阳光城 -> Home",
    "If looks like company/office -> T9",
    "Other patterns..."
  ]
}}

Return ONLY valid JSON:"""
        
        return self._extract_and_parse(prompt)
    
    def smart_extract_with_context(
        self,
        pdf_text: str,
        filename: str,
        knowledge_base: Optional[Dict] = None,
        previous_expenses: Optional[List[Dict]] = None
    ) -> Dict[str, Any]:
        """
        Extract expense with context from knowledge base and previous expenses
        
        Args:
            pdf_text: PDF text
            filename: PDF filename
            knowledge_base: Optional knowledge base dict for context
            previous_expenses: Optional list of previous expenses for pattern learning
            
        Returns:
            Extracted expense dictionary
        """
        kb_context = ""
        if knowledge_base:
            extraction_rules = knowledge_base.get('extraction_rules', {})
            if extraction_rules:
                # Limit knowledge base context to avoid prompt length issues
                kb_json = json.dumps(extraction_rules, indent=2, ensure_ascii=False)
                kb_context = f"\nLEARNED EXTRACTION RULES:\n{kb_json[:800]}"
        
        pattern_context = ""
        if previous_expenses:
            # Show patterns from previous expenses
            categories = [e.get('category') for e in previous_expenses[:5] if e.get('category')]
            vendors = [e.get('vendor') for e in previous_expenses[:5] if e.get('vendor')]
            pattern_context = f"\nPATTERNS FROM PREVIOUS EXPENSES:\n- Common categories: {', '.join(set(categories))}\n- Common vendors: {', '.join(set(vendors))}"
        
        # Limit PDF text to ensure total prompt stays within limits
        # DeepSeek API typically has limits around 32k tokens, but we'll be conservative
        pdf_text_limit = 3500  # Increased to ensure 备注 field is included
        
        # Build description extraction instructions
        description_instructions = self._build_description_instructions()
        
        prompt = f"""Extract expense information with intelligent context awareness:

{kb_context}
{pattern_context}

{description_instructions}

CURRENT RECEIPT:
Filename: {filename}
Text: {pdf_text[:pdf_text_limit]}

CRITICAL FOR MEAL DESCRIPTIONS:
- Check the '备注' (notes/remarks) field in the PDF text above
- Look for patterns like 'Company Name (person name)' or 'Company Name person name'
- Examples: '上汽海外出行 zhouxiangyu', '上汽海外出行(zhouxiangyu)', '智元机器人 (pengsiwei)'
- If found, format as: 'Service Name - Company Name (person name)'
- Examples: '餐饮服务 - 上汽海外出行 (zhouxiangyu)', '餐饮服务 - 智元机器人 (pengsiwei)'

Apply learned patterns and extract:
- date, amount, vendor (normalized), category, description
- For DiDi/Transportation: split into amount_excluding_vat and vat_amount
- Use consistent vendor naming from patterns
- All output in English

Return ONLY valid JSON:"""
        
        # Check prompt length and warn if too long
        prompt_length = len(prompt)
        if prompt_length > 8000:  # Conservative limit
            # Fallback to simpler extraction without knowledge base if prompt is too long
            prompt = f"""Extract expense information from this receipt:

Filename: {filename}
Text: {pdf_text[:3000]}

Extract:
- date (YYYY-MM-DD)
- amount (numeric)
- vendor (normalized English name)
- category (Transportation/Meals/Mobile/Other)
- description
- For Transportation: amount_excluding_vat and vat_amount

Return ONLY valid JSON:"""
        
        return self._extract_and_parse(prompt)
    
    def validate_and_fix_json(self, response_text: str) -> Optional[Dict]:
        """
        Validate and fix JSON responses from API
        
        Args:
            response_text: Raw response text
            
        Returns:
            Parsed JSON dictionary or None if unfixable
        """
        # Clean markdown code blocks
        text = response_text.strip()
        if text.startswith('```json'):
            text = text[7:]
        if text.startswith('```'):
            text = text[3:]
        if text.endswith('```'):
            text = text[:-3]
        text = text.strip()
        
        # Try direct parsing
        try:
            return json.loads(text)
        except json.JSONDecodeError:
            pass
        
        # Try to extract JSON object from text
        json_match = re.search(r'\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}', text, re.DOTALL)
        if json_match:
            try:
                return json.loads(json_match.group())
            except json.JSONDecodeError:
                pass
        
        # Try to fix common issues
        try:
            # Fix trailing commas
            text = re.sub(r',\s*}', '}', text)
            text = re.sub(r',\s*]', ']', text)
            # Fix unquoted keys
            text = re.sub(r'(\w+):', r'"\1":', text)
            return json.loads(text)
        except:
            pass
        
        return None
    
    def _extract_and_parse(self, prompt: str, max_tokens: int = 2000) -> Dict[str, Any]:
        """
        Internal method to make API request and parse response
        
        Args:
            prompt: Prompt text
            max_tokens: Maximum tokens for response
            
        Returns:
            Parsed response dictionary
        """
        # Check cache if enabled
        cache_key = f"{prompt[:100]}_{max_tokens}"
        if self.cache is not None and cache_key in self.cache:
            return self.cache[cache_key]
        
        try:
            response = self.api._make_request(prompt, max_tokens=max_tokens)
            
            if response and 'choices' in response and len(response['choices']) > 0:
                content = response['choices'][0]['message']['content'].strip()
                
                # Validate and parse JSON
                parsed = self.validate_and_fix_json(content)
                
                if parsed:
                    # Cache if enabled
                    if self.cache is not None:
                        self.cache[cache_key] = parsed
                    return parsed
                else:
                    raise Exception(f"Failed to parse JSON from response: {content[:200]}")
            else:
                raise Exception("Invalid response structure from API")
                
        except Exception as e:
            raise Exception(f"DeepSeek service error: {str(e)}")
    
    def _build_description_instructions(self) -> str:
        """Build description extraction instructions from learned patterns"""
        if not self.description_learning:
            return ""
        
        instructions = ["\nDESCRIPTION EXTRACTION GUIDELINES (learned from user corrections):"]
        
        transport_rules = self.description_learning.get('transportation_description_rules', {})
        if transport_rules:
            instructions.append("\nFor Transportation expenses:")
            required = transport_rules.get('required_elements', [])
            if required:
                instructions.append(f"  REQUIRED elements: {', '.join(required)}")
            format_guide = transport_rules.get('format_guidelines', '')
            if format_guide:
                instructions.append(f"  Format: {format_guide}")
            examples = transport_rules.get('examples', [])
            if examples:
                instructions.append(f"  Examples: {examples[0] if examples else ''}")
        
        meals_rules = self.description_learning.get('meals_description_rules', {})
        if meals_rules:
            instructions.append("\nFor Meals expenses:")
            required = meals_rules.get('required_elements', [])
            if required:
                instructions.append(f"  REQUIRED elements: {', '.join(required)}")
            format_guide = meals_rules.get('format_guidelines', '')
            if format_guide:
                instructions.append(f"  Format: {format_guide}")
            examples = meals_rules.get('examples', [])
            if examples:
                instructions.append(f"  Examples: {examples[0] if examples else ''}")
        
        general = self.description_learning.get('general_guidelines', [])
        if general:
            instructions.append("\nGeneral guidelines:")
            for guideline in general[:5]:  # Limit to 5 most important
                instructions.append(f"  - {guideline}")
        
        extraction_instructions = self.description_learning.get('extraction_instructions', '')
        if extraction_instructions:
            instructions.append(f"\nDetailed extraction instructions:\n{extraction_instructions}")
        
        return "\n".join(instructions)
    
    def clear_cache(self):
        """Clear response cache if enabled"""
        if self.cache is not None:
            self.cache.clear()
    
    def get_cache_stats(self) -> Dict:
        """Get cache statistics if caching is enabled"""
        if self.cache is None:
            return {"enabled": False}
        return {
            "enabled": True,
            "size": len(self.cache),
            "keys": list(self.cache.keys())[:10]  # Sample keys
        }
    
    def fill_excel_directly(
        self,
        parsed_expenses: List[Dict[str, Any]],
        excel_text_content: str,
        excel_structure_text: str
    ) -> Dict[str, Any]:
        """
        Directly fill Excel by providing DeepSeek with parsed PDF data and Excel content.
        No learning step - DeepSeek analyzes both and fills Excel directly.
        
        Args:
            parsed_expenses: List of expense dictionaries (already parsed from PDFs)
            excel_text_content: Full text representation of Excel file content
            excel_structure_text: Text description of Excel structure (headers, rows, etc.)
            
        Returns:
            Dictionary with fill instructions:
                - data_rows: List of dicts with row_number -> {column_letter: value}
                - fixed_values: Dict of fixed cell values (e.g., header info)
                - notes: Any special instructions
        """
        # Format parsed expenses for prompt
        expenses_text = ""
        for idx, exp in enumerate(parsed_expenses, 1):
            exp_str = json.dumps(exp, indent=2, ensure_ascii=False)
            expenses_text += f"\nExpense #{idx} (from PDF):\n{exp_str}\n"
        
        prompt = f"""You are filling an Excel expense claim form. I will provide you with:
1. Parsed expense data extracted from PDF receipts (using DeepSeek)
2. Excel file structure and content (parsed using DeepSeek)

Your task: Analyze both the PDF data and Excel structure, then determine exactly which values go into which Excel cells.

PARSED EXPENSE DATA FROM PDFs ({len(parsed_expenses)} expenses):
{expenses_text}

EXCEL STRUCTURE AND CONTENT:
{excel_structure_text}

EXCEL FILE CONTENT (for cell reference):
{excel_text_content[:3000]}

INSTRUCTIONS:
Based on the parsed PDF expense data and Excel structure, fill the Excel form:
1. Match each expense to the appropriate Excel rows (starting from data_start_row)
2. Map expense fields to Excel columns based on column descriptions
3. For Transportation expenses:
   - Split amount into pre-tax amount and VAT (6% VAT rate)
   - Use appropriate transport columns
4. For Meals:
   - Put total amount in meal columns
   - Calculate VAT if needed
5. For Mobile:
   - Put amount in mobile phone column
6. Generate sequential receipt numbers (B1, B2, B3...) 
7. Fill fixed values from key_cells if specified
8. All text output must be in English
9. Sort expenses: Transportation first, then Meals, then Mobile, then Others
10. Use the Excel structure information to determine exact row and column positions

Return JSON with exact cell mapping:
{{
  "data_rows": [
    {{
      "row": 7,
      "cells": {{
        "A": "2024-07-24",
        "B": "24/07/2024",
        "C": "C.0020090.1",
        "D": "Technical visit",
        "E": "Taxi(DiDi)",
        "F": "B1",
        "G": "Description text",
        "I": 52.23,
        "J": 3.33,
        "Q": 55.56
      }}
    }},
    ...
  ],
  "fixed_values": {{
    "A3": "Yichi Chen",
    "G3": "159259",
    "K3": "Shanghai",
    "M3": "CTO",
    "R3": "RMB"
  }},
  "notes": "Any special instructions or warnings"
}}

IMPORTANT:
- Provide exact column letters (A, B, C, etc.) and row numbers
- Include ALL expenses in data_rows
- Sort by category: Transportation -> Meals -> Mobile -> Others
- Ensure amounts are properly split for VAT (Transportation uses pre-tax + VAT, Meals use total + VAT)

Return ONLY valid JSON:"""
        
        # Use longer timeout for large direct fill requests
        try:
            # Temporarily increase timeout for this large request
            original_timeout = getattr(self.api, '_default_timeout', 30)
            self.api._default_timeout = 180  # 3 minutes for large requests
            
            result = self._extract_and_parse(prompt, max_tokens=4000)
            
            # Restore timeout
            self.api._default_timeout = original_timeout
            
            return result
        except Exception as e:
            # Restore timeout on error
            if hasattr(self.api, '_default_timeout'):
                self.api._default_timeout = getattr(self, '_original_timeout', 30)
            raise

