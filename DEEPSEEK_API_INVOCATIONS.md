# DeepSeek API Invocation Points

This document tracks all locations where DeepSeek API is called in the codebase.

## Summary
- **Total Files Using DeepSeek API**: 9 files
- **Total API Call Points**: 12 locations

## Detailed Breakdown

### 1. `src/transportation_matcher.py` (2 calls)
- **Line 242**: Training matching rules from sample Excel files
  - Method: `_train_with_deepseek`
  - Purpose: Learn how to match transportation invoices with travel details
  - `max_tokens`: Default (1000)
  
- **Line 560**: Formatting travel description from trips
  - Method: `_format_description_from_trips`
  - Purpose: Extract ALL individual trips and format as "LocationA-LocationB"
  - `max_tokens`: 1000

### 2. `src/expense_processor.py` (2 calls)
- **Line 510**: Comprehensive extraction with context
  - Method: `_extract_with_comprehensive_rules`
  - Purpose: Smart extraction using learned knowledge base
  - `max_tokens`: 2000
  
- **Line 542**: Basic expense info extraction
  - Method: `extract_expense_info` (via DeepSeekAPI)
  - Purpose: Fallback extraction if service layer fails
  - `max_tokens`: Default (1000)

### 3. `src/file_renamer.py` (1 call)
- **Line 151**: Extract info for file renaming
  - Method: `extract_expense_info` (via DeepSeekAPI)
  - Purpose: Extract expense info to generate descriptive filename
  - `max_tokens`: Default (1000)

### 4. `src/deepseek_service.py` (1 call)
- **Line 385**: Smart extraction with context
  - Method: `smart_extract_with_context`
  - Purpose: High-level extraction with knowledge base context
  - `max_tokens`: Configurable parameter

### 5. `src/comprehensive_trainer.py` (1 call)
- **Line 246**: Comprehensive training
  - Method: `_train_with_deepseek`
  - Purpose: Learn extraction rules, Excel mapping, auto-fill rules, and user prompts
  - `max_tokens`: 4000

### 6. `src/excel_analyzer.py` (1 call)
- **Line 106**: Analyze Excel structure
  - Method: `analyze_excel_structure`
  - Purpose: Understand Excel layout, headers, and column mappings
  - `max_tokens`: Default (1000)

### 7. `src/deepseek_api.py` (1 call)
- **Line 62**: Core API request method
  - Method: `_make_request`
  - Purpose: Base method for all API calls (called by extract_expense_info)
  - `max_tokens`: Configurable, default 1000

### 8. `src/excel_knowledge_base.py` (2 calls)
- **Line 234**: Learn Excel format from single sample
  - Method: `_learn_with_deepseek`
  - Purpose: Learn Excel structure and mappings from one Excel file
  - `max_tokens`: Default (1000)
  
- **Line 328**: Learn from multiple samples
  - Method: `_learn_with_deepseek_multi`
  - Purpose: Comprehensive training from multiple sample folders
  - `max_tokens`: Default (1000)

### 9. `src/excel_writer_xls.py` (1 call)
- **Line 725**: Direct Excel filling (currently disabled)
  - Method: `_fill_excel_directly_with_deepseek`
  - Purpose: Fill Excel directly via DeepSeek (alternative to knowledge-based method)
  - `max_tokens`: 2000
  - **Note**: This method is currently disabled (`use_direct_fill=False`)

## API Call Statistics (from last run)
- **Total API Calls**: 25
- **Successful**: 25
- **Failed**: 0
- **Total Time**: 156.394 seconds
- **Average Time**: 6.256 seconds
- **Min Time**: 3.058 seconds
- **Max Time**: 8.999 seconds

## Notes
- All API calls go through `DeepSeekAPI._make_request()` which handles retries, error handling, and monitoring
- API calls are monitored via `APIMonitor` class (logs to `logs/deepseek_api_calls.jsonl`)
- Most calls use the default `max_tokens=1000`, with some exceptions:
  - Comprehensive training: 4000 tokens
  - Direct Excel filling: 2000 tokens
  - Travel description formatting: 1000 tokens
  - Smart extraction: 2000 tokens

