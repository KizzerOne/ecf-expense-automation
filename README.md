# ECF Expense Claim Automation Tool

A Python-based automation tool that extracts expense information from receipts and invoices (PDF files) and automatically fills expense claim forms (Excel files).

## Overview

This tool automates the tedious process of manually entering expense details from PDF receipts and invoices into expense claim forms. It analyzes PDF documents, extracts relevant information (dates, amounts, vendors, descriptions), and populates Excel expense claim templates.

## Features

- **PDF Text Extraction**: Extracts text from receipt and invoice PDF files
- **Intelligent File Renaming**: Uses DeepSeek API to extract content and rename PDF files with descriptive names
  - Format: `YYYYMMDD_Vendor_Category_AmountCNY.pdf`
  - Example: `20240915_Didi_Transportation_4500CNY.pdf`
- **Vendor-Specific Parsing**: Intelligent parsing for different vendors:
  - Didi (滴滴出行) - ride-hailing receipts and invoices
  - YueDao (悦道用车) - ride-hailing services
  - Coffee expenses (various vendors)
  - Mobile phone fees
  - General invoices and receipts
- **Excel Integration**: Automatically fills expense claim Excel templates
- **Batch Processing**: Processes multiple PDFs in a directory
- **Standalone Executable**: Can be packaged as a Windows `.exe` file for easy distribution

## Project Structure

```
ECF-expense/
├── README.md                 # This file
├── requirements.txt           # Python dependencies
├── config.yaml               # Configuration file
├── excel_format_knowledge.json # Learned Excel format knowledge
├── main.py                   # Main entry point
├── build.bat                 # Build script for executable
├── src/                      # Core source code
│   ├── __init__.py
│   ├── config_loader.py       # Configuration loader
│   ├── pdf_extractor.py       # PDF text extraction
│   ├── deepseek_api.py        # DeepSeek API integration
│   ├── deepseek_service.py   # DeepSeek service layer
│   ├── api_monitor.py         # API usage monitoring
│   ├── expense_processor.py   # Main processing orchestration
│   ├── file_renamer.py        # Intelligent file renaming
│   ├── transportation_matcher.py # Transportation invoice-travel pairing
│   ├── normalization.py       # Data normalization
│   ├── excel_analyzer.py      # Excel structure analysis
│   ├── excel_knowledge_base.py # Excel knowledge management
│   ├── excel_writer.py        # Excel writer (.xlsx)
│   ├── excel_writer_xls.py    # Excel writer (.xls via COM)
│   ├── comprehensive_trainer.py # Comprehensive training system
│   ├── auto_filler.py         # Auto-fill rules
│   ├── user_prompter.py       # User prompting system
│   └── parsers/               # PDF parsers
│       ├── __init__.py
│       ├── generic_parser.py  # Generic parser
│       ├── didi_parser.py      # DiDi parser
│       ├── yuedao_parser.py    # YueDao parser
│       ├── coffee_parser.py    # Coffee parser
│       └── mobile_parser.py    # Mobile fee parser
├── scripts/                   # Training and utility scripts
│   ├── learn_excel_format.py  # Train Excel format from samples
│   └── learn_transportation_description.py # Train description format
├── logs/                      # Log files (API calls, etc.)
└── ECF_Chen_*_*/             # Sample data folders (training/test)
```

## Requirements

- Python 3.8 or higher
- Windows OS (for .exe build)

## Installation

1. **Clone or download this repository**

2. **Install Python dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

   Dependencies include:
   - `pymupdf` - PDF text extraction
   - `pandas` - Data manipulation
   - `openpyxl` - Excel file handling
   - `pyyaml` - Configuration file parsing
   - `pyinstaller` - For building executable (optional)

## Usage

### Running as Python Script

1. **Configure the tool** by editing `config.yaml`:
   ```yaml
   input_directory: "ECF_Chen_Yichi_202509/ECF_Chen_Yichi_202509"
   output_excel: "expense_report.xlsx"
   output_directory: "processed_receipts"
   ```

2. **Run the main script:**
   ```bash
   python main.py
   ```

3. **Or specify directories via command line:**
   ```bash
   python main.py --input "path/to/receipts" --output "path/to/output.xlsx"
   ```

4. **To rename PDF files based on extracted content:**
   ```bash
   python main.py --rename-only --input "path/to/receipts"
   ```
   
   Or rename files while processing:
   ```bash
   python main.py --input "path/to/receipts" --output "output.xlsx" --rename
   ```

### Using the Executable (.exe)

After building (see Build Instructions below), simply double-click the `.exe` file and follow the prompts, or run from command line:
```bash
expense_claim_tool.exe --input "path/to/receipts" --output "path/to/output.xlsx"
```

To rename files:
```bash
expense_claim_tool.exe --rename-only --input "path/to/receipts"
```

## Build Instructions (Creating .exe File)

### Prerequisites

1. **Install PyInstaller:**
   ```bash
   pip install pyinstaller
   ```

2. **Ensure all dependencies are installed:**
   ```bash
   pip install -r requirements.txt
   ```

### Building the Executable

1. **Create a build script** (`build.bat` or run manually):
   ```bash
   pyinstaller --onefile --windowed --name="ECF_Expense_Tool" --icon=icon.ico main.py
   ```

   Or for a console application (to see output):
   ```bash
   pyinstaller --onefile --name="ECF_Expense_Tool" main.py
   ```

2. **Advanced build with hidden imports** (if needed):
   ```bash
   pyinstaller --onefile ^
       --name="ECF_Expense_Tool" ^
       --add-data "config.yaml;." ^
       --hidden-import=pymupdf ^
       --hidden-import=pandas ^
       --hidden-import=openpyxl ^
       --hidden-import=yaml ^
       main.py
   ```

3. **Find your executable:**
   - The `.exe` file will be in the `dist/` directory
   - Copy it along with `config.yaml` to the same folder for distribution

### Build Options Explained

- `--onefile`: Creates a single executable file
- `--windowed` or `--noconsole`: Hides the console window (GUI mode)
- `--name`: Specifies the output executable name
- `--icon`: Adds a custom icon (requires `.ico` file)
- `--add-data`: Includes additional files (like config.yaml)
- `--hidden-import`: Explicitly includes modules that PyInstaller might miss

## Configuration

Edit `config.yaml` to customize behavior:

```yaml
# Input/Output Settings
input_directory: "path/to/receipts"
output_excel: "expense_claim.xlsx"
output_directory: "processed"

# Processing Settings
batch_mode: true
overwrite_existing: false

# Excel Template Settings
excel_template: "template.xlsx"  # Optional template file
sheet_name: "Expense Details"

# Parsing Settings
date_format: "%Y-%m-%d"
currency: "CNY"
```

## Supported Receipt Types

The tool recognizes and parses the following receipt/invoice types:

1. **Didi (滴滴出行)**
   - Trip receipts (行程报销单)
   - Electronic invoices (电子发票)

2. **YueDao (悦道用车)**
   - Third-party ride-hailing receipts
   - Electronic invoices

3. **Coffee Expenses**
   - Various coffee shop receipts (MMT, Pigent, etc.)

4. **Mobile Phone Fees**
   - Monthly mobile service invoices

5. **General Invoices**
   - Auto manufacturers (LiAuto, Nio, Cherry, etc.)
   - General business invoices

## Output Format

The tool generates an Excel file with the following columns:
- Receipt Number
- Date
- Vendor
- Description
- Amount
- Category
- Notes

## Troubleshooting

### Common Issues

1. **"Module not found" error after building .exe**
   - Add missing modules using `--hidden-import` flag

2. **PDF text extraction fails**
   - Ensure PDFs are not image-only (scanned). The tool works best with text-based PDFs.

3. **Excel file locked or in use**
   - Close any Excel files that might be open before running the tool

4. **Parsing accuracy issues**
   - Review the vendor-specific parsers and adjust regex patterns as needed

## Contributing

To add support for new receipt types:

1. Create a new parser in `src/parsers/`
2. Implement the parsing logic
3. Register the parser in `expense_processor.py`

## License

[Specify your license here]

## Author

Created for automating expense claim processing.

## Version History

- **v1.0.0** - Initial release with basic PDF extraction and Excel generation


