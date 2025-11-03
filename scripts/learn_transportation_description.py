"""Efficiently learn transportation description format from sample Excel files"""
from pathlib import Path
import json
from src.deepseek_api import DeepSeekAPI
from src.config_loader import Config
import pandas as pd

def extract_transportation_descriptions(excel_path: Path, max_rows: int = 10) -> list:
    """
    Extract transportation descriptions from Excel file efficiently
    Only reads relevant rows and columns, skips headers
    """
    try:
        # Read from row 7 onwards (skip headers), up to row 30
        # header=None means no header row, skiprows=6 means skip first 6 rows (0-5), so start at row 6 (0-indexed = row 7)
        df = pd.read_excel(excel_path, sheet_name='Sheet1', header=None, skiprows=6, nrows=25)
        
        descriptions = []
        # Column G (index 6) is description, Column K (index 10) is transport amount
        for idx, row in df.iterrows():
            try:
                # Check if this is a transportation row (has amount in transport column K, index 10)
                transport_amount_val = row.get(10)  # Column K (0-indexed)
                
                # Try to convert to float, skip if not numeric
                try:
                    if pd.notna(transport_amount_val):
                        transport_amount = float(transport_amount_val)
                    else:
                        transport_amount = 0
                except (ValueError, TypeError):
                    transport_amount = 0
                
                description = row.get(6)  # Column G (0-indexed)
                
                # Skip if no transport amount or description
                if transport_amount > 0 and pd.notna(description) and str(description).strip():
                    # Also check receipt number (Column F, index 5)
                    receipt_num = row.get(5)
                    # Check date columns (A=0, B=1)
                    from_date = row.get(0)
                    to_date = row.get(1)
                    
                    descriptions.append({
                        'row': idx + 7,  # Add 7 to get actual Excel row (since we skipped 6 rows and start at 0)
                        'receipt_number': str(receipt_num) if pd.notna(receipt_num) else '',
                        'from_date': str(from_date) if pd.notna(from_date) else '',
                        'to_date': str(to_date) if pd.notna(to_date) else '',
                        'description': str(description).strip() if pd.notna(description) else '',
                        'transport_amount': transport_amount
                    })
            except Exception as e:
                # Skip problematic rows
                continue
            
            # Limit to max_rows to be efficient
            if len(descriptions) >= max_rows:
                break
        
        return descriptions
    except Exception as e:
        print(f"Error reading {excel_path.name}: {e}")
        import traceback
        traceback.print_exc()
        return []

def train_description_format(descriptions: list, deepseek_api: DeepSeekAPI) -> dict:
    """
    Train DeepSeek to understand the required description format
    Uses minimal data - only descriptions, not full PDF content
    """
    if not descriptions:
        return {}
    
    # Build concise training prompt
    examples_text = ""
    for idx, desc in enumerate(descriptions[:8], 1):  # Limit to 8 examples
        examples_text += f"""
Example {idx} (Receipt {desc.get('receipt_number', 'N/A')}):
- Description: {desc.get('description', '')[:300]}
- Transport Amount: {desc.get('transport_amount', 0)}
- Date Range: {desc.get('from_date', '')} to {desc.get('to_date', '')}
"""
    
    prompt = f"""You are analyzing transportation expense descriptions in Excel files to understand the required format.

EXAMPLES OF ACTUAL DESCRIPTIONS FROM EXCEL FILES:
{examples_text}

YOUR TASK:
Analyze these descriptions and determine:
1. What format is used for listing trips?
2. How are individual trips structured? (e.g., "starting point -> ending point")
3. What details are included per trip? (locations, dates, times?)
4. How are multiple trips separated? (line breaks, commas, etc.)
5. What language is used? (English, Chinese, mixed?)

OBSERVATIONS:
- These descriptions come from Column G in Excel expense forms
- They correspond to transportation expenses (taxi, ride-hailing services like DiDi)
- Each expense may contain multiple individual trips
- The format should clearly show each trip separately

Return JSON with learned format rules:
{{
  "description_format": {{
    "structure": "How trips are listed (e.g., one per line, separated by commas)",
    "trip_format": "Format for each trip (e.g., 'starting_location -> ending_location')",
    "includes": ["list of what each trip entry includes: locations, dates, times, etc."],
    "separator": "How multiple trips are separated (e.g., newline, comma, semicolon)",
    "language": "Language used (English, Chinese, or mixed)"
  }},
  "example_good": "Example of correctly formatted description",
  "example_bad": "Example of incorrectly formatted description (if any found)",
  "rules": [
    "Rule 1: Each trip should be listed separately",
    "Rule 2: Format should be consistent",
    "Rule 3: ... (add more rules based on examples)"
  ]
}}

Return ONLY valid JSON:"""
    
    try:
        response = deepseek_api._make_request(prompt, max_tokens=1500)
        
        # Extract content from response
        if isinstance(response, dict):
            if 'choices' in response and len(response['choices']) > 0:
                response_text = response['choices'][0]['message']['content']
            else:
                raise Exception("Invalid response format")
        else:
            response_text = str(response)
        
        # Parse JSON
        response_text = response_text.strip()
        if response_text.startswith('```json'):
            response_text = response_text[7:]
        if response_text.startswith('```'):
            response_text = response_text[3:]
        if response_text.endswith('```'):
            response_text = response_text[:-3]
        response_text = response_text.strip()
        
        knowledge = json.loads(response_text)
        return knowledge
        
    except Exception as e:
        print(f"Error training with DeepSeek: {e}")
        return {}

def main():
    """Main training function"""
    print("=" * 60)
    print("Learning Transportation Description Format")
    print("=" * 60)
    
    # Load config
    config = Config()
    
    # Initialize DeepSeek API
    deepseek_api = None
    if config.get('use_deepseek') and hasattr(config, 'deepseek_api_key') and config.deepseek_api_key:
        deepseek_api = DeepSeekAPI(
            api_key=config.deepseek_api_key,
            model=config.get('deepseek_model', 'deepseek-chat'),
            api_url=config.get('deepseek_api_url', 'https://api.deepseek.com/v1/chat/completions')
        )
    else:
        print("Error: DeepSeek API key not configured")
        return
    
    # Find sample Excel files
    sample_folders = [
        "ECF_Chen Yichi_202507/ECF_Chen Yichi_202507",
        "ECF_Chen_Yichi_202509/ECF_Chen_Yichi_202509"
    ]
    
    all_descriptions = []
    
    # Extract descriptions from both samples (efficient - only reads relevant rows)
    for folder_path in sample_folders:
        folder = Path(folder_path)
        if not folder.exists():
            print(f"Warning: Folder not found: {folder_path}")
            continue
        
        excel_files = list(folder.glob("*.xls")) + list(folder.glob("*.xlsx"))
        if not excel_files:
            print(f"Warning: No Excel file found in {folder_path}")
            continue
        
        excel_path = excel_files[0]
        print(f"\nExtracting transportation descriptions from: {excel_path.name}")
        
        descriptions = extract_transportation_descriptions(excel_path, max_rows=10)
        print(f"  Found {len(descriptions)} transportation descriptions")
        
        all_descriptions.extend(descriptions)
    
    if not all_descriptions:
        print("\nNo transportation descriptions found in sample files")
        return
    
    print(f"\nTotal descriptions collected: {len(all_descriptions)}")
    
    # Train with DeepSeek (single API call with all examples)
    print("\nTraining DeepSeek on description format...")
    knowledge = train_description_format(all_descriptions, deepseek_api)
    
    if knowledge:
        # Save to knowledge base
        kb_path = Path("excel_format_knowledge.json")
        kb_data = {}
        
        if kb_path.exists():
            with open(kb_path, 'r', encoding='utf-8') as f:
                kb_data = json.load(f)
        
        # Store under transportation_matching or update existing
        if 'transportation_matching' not in kb_data:
            kb_data['transportation_matching'] = {}
        
        kb_data['transportation_matching']['description_format'] = knowledge
        
        with open(kb_path, 'w', encoding='utf-8') as f:
            json.dump(kb_data, f, indent=2, ensure_ascii=False)
        
        print("\n" + "=" * 60)
        print("Description format learned and saved!")
        print("=" * 60)
        print("\nLearned format:")
        print(json.dumps(knowledge, indent=2, ensure_ascii=False))
    else:
        print("\nFailed to learn description format")

if __name__ == "__main__":
    main()

