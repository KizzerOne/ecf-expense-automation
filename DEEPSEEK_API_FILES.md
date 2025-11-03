# DeepSeek API Invocation - Python Files

This document lists all Python files where DeepSeek API is called.

## Summary
**Total Files**: 9 Python files invoke DeepSeek API
**Total Call Points**: 13 API invocation locations

---

## Files That Call DeepSeek API

### 1. `src/deepseek_api.py`
**Purpose**: Core API wrapper class
- **Line 62**: `_make_request()` - Base method called by `extract_expense_info()`
- This is the foundation - all other API calls eventually go through this

---

### 2. `src/expense_processor.py`
**Purpose**: Main expense processing logic
- **Line 531**: `self.deepseek_api._make_request()` - Comprehensive extraction with context
  - Used in: `_extract_with_comprehensive_rules()`
  - `max_tokens`: 2000
  
- **Line 563**: `self.deepseek_api.extract_expense_info()` - Fallback extraction
  - Used when DeepSeek Service fails
  - `max_tokens`: Default (1000)

---

### 3. `src/transportation_matcher.py`
**Purpose**: Match and combine transportation invoice-travel pairs
- **Line 242**: `self.deepseek_api._make_request()` - Train matching rules
  - Used in: `_train_with_deepseek()`
  - Learns how to match invoices with travel details
  - `max_tokens`: Default (1000)
  
- **Line 560**: `self.deepseek_api._make_request()` - Format travel description
  - Used in: `_format_description_from_trips()`
  - Extracts ALL trips and formats as "LocationA-LocationB"
  - `max_tokens`: 1000

---

### 4. `src/file_renamer.py`
**Purpose**: Rename PDF files based on extracted content
- **Line 151**: `self.deepseek_api.extract_expense_info()` - Extract info for renaming
  - Used in: `rename_pdf_with_deepseek()`
  - Extracts expense data to generate descriptive filenames
  - `max_tokens`: Default (1000)

---

### 5. `src/deepseek_service.py`
**Purpose**: High-level service layer for DeepSeek operations
- **Line 385**: `self.api._make_request()` - Smart extraction with context
  - Used in: `smart_extract_with_context()`
  - Wrapper for intelligent extraction using knowledge base
  - `max_tokens`: Configurable parameter

---

### 6. `src/comprehensive_trainer.py`
**Purpose**: Train DeepSeek on comprehensive rules
- **Line 246**: `self.deepseek_api._make_request()` - Comprehensive training
  - Used in: `_train_with_deepseek()`
  - Learns extraction rules, Excel mapping, auto-fill, and user prompts
  - `max_tokens`: 4000 (largest call)

---

### 7. `src/excel_analyzer.py`
**Purpose**: Analyze Excel file structure
- **Line 106**: `self.deepseek_api._make_request()` - Analyze Excel structure
  - Used in: `analyze_excel_structure()`
  - Understands Excel layout, headers, and column mappings
  - `max_tokens`: Default (1000)

---

### 8. `src/excel_knowledge_base.py`
**Purpose**: Learn and store Excel format knowledge
- **Line 234**: `deepseek_api._make_request()` - Learn from single sample
  - Used in: `_learn_with_deepseek()`
  - Learns Excel structure from one Excel file
  - `max_tokens`: Default (1000)
  
- **Line 328**: `deepseek_api._make_request()` - Learn from multiple samples
  - Used in: `_learn_with_deepseek_multi()`
  - Comprehensive training from multiple sample folders
  - `max_tokens`: Default (1000)

---

### 9. `src/excel_writer_xls.py`
**Purpose**: Write expense data to Excel files
- **Line 725**: `self.deepseek_api._make_request()` - Direct Excel filling (currently disabled)
  - Used in: `_fill_excel_directly_with_deepseek()`
  - Alternative method to fill Excel directly via DeepSeek
  - `max_tokens`: 2000
  - **Note**: This method is currently disabled (`use_direct_fill=False`)

---

## API Call Flow

```
DeepSeekAPI._make_request() [deepseek_api.py]
    ↓
Various callers:
    ├─ expense_processor.py → Smart extraction & fallback
    ├─ transportation_matcher.py → Train matching & format trips
    ├─ file_renamer.py → Extract for renaming
    ├─ deepseek_service.py → Service layer wrapper
    ├─ comprehensive_trainer.py → Comprehensive training
    ├─ excel_analyzer.py → Analyze Excel structure
    ├─ excel_knowledge_base.py → Learn Excel format
    └─ excel_writer_xls.py → Direct Excel filling (disabled)
```

---

## API Usage Statistics (Last Run)

- **Total API Calls**: 28
- **Successful**: 28
- **Failed**: 0
- **Total Time**: 168.081 seconds
- **Average Time**: 6.003 seconds per call
- **Min Time**: 1.910 seconds
- **Max Time**: 9.869 seconds

---

## Notes

1. All API calls go through `DeepSeekAPI._make_request()` which handles:
   - Retries (max 3 attempts)
   - Error handling
   - API monitoring via `APIMonitor`
   - Timeout management

2. Most calls use default `max_tokens=1000`, with exceptions:
   - Comprehensive training: 4000 tokens
   - Smart extraction: 2000 tokens
   - Direct Excel filling: 2000 tokens
   - Travel description: 1000 tokens

3. API calls are logged to `logs/deepseek_api_calls.jsonl` for monitoring and debugging.

