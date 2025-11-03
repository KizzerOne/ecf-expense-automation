# Setup Guide

## Quick Start

### 1. Install Dependencies

```bash
pip install -r requirements.txt
```

### 2. Configure DeepSeek API Key

The tool can use DeepSeek API for intelligent PDF extraction. To use it:

1. **Create a `.env` file** in the project root:
   ```
   DEEPSEEK_API_KEY=your_actual_api_key_here
   ```

2. **Or set environment variable** (Windows PowerShell):
   ```powershell
   $env:DEEPSEEK_API_KEY="your_actual_api_key_here"
   ```

3. **Or set environment variable** (Windows CMD):
   ```cmd
   set DEEPSEEK_API_KEY=your_actual_api_key_here
   ```

The tool will automatically detect and use the API key from environment variables. If no API key is found, it will fall back to rule-based parsers.

### 3. Configure Input/Output

Edit `config.yaml` to set your input directory and output file paths:

```yaml
input_directory: "ECF_Chen_Yichi_202509/ECF_Chen_Yichi_202509"
output_excel: "expense_claim_output.xlsx"
```

### 4. Run the Tool

```bash
python main.py
```

Or with command line arguments:

```bash
python main.py --input "path/to/receipts" --output "output.xlsx"
```

## DeepSeek API Usage

The DeepSeek API integration provides:

- **Intelligent Extraction**: Better accuracy in extracting expense information
- **Handles Variations**: Works with different receipt formats automatically
- **Language Support**: Handles both Chinese and English receipts

If DeepSeek API is unavailable or fails, the tool automatically falls back to rule-based parsers.

## Testing

To test with a single PDF:

```python
from src.config_loader import Config
from src.expense_processor import ExpenseProcessor

config = Config()
processor = ExpenseProcessor(config)
expense = processor.process_pdf("path/to/receipt.pdf")
print(expense)
```

## Building Executable

1. Ensure DeepSeek API key is set in environment or `.env` file
2. Run:
   ```bash
   build.bat
   ```
3. Find the executable in `dist/ECF_Expense_Tool.exe`
4. Copy `config.yaml` to the same folder as the `.exe` file

Note: The `.env` file is not bundled with the executable. Users need to set the environment variable separately or provide their own API key.


