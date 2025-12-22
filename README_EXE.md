# ECF Expense Tool - Executable Version

## Quick Start

1. **Copy `ECF_Expense_Tool.exe`** to your expense folder (or any folder)
2. **Set API Key** (choose one method):
   - **Method 1**: Set environment variable
     ```batch
     setx DEEPSEEK_API_KEY "your-api-key-here"
     ```
   - **Method 2**: Create `.env` file in the same folder as the .exe:
     ```
     DEEPSEEK_API_KEY=your-api-key-here
     ```
3. **Place your PDF receipts** in a folder
4. **(Optional)** Place Excel template (.xls) in the same folder
5. **Run `ECF_Expense_Tool.exe`**
6. **Use GUI dialogs** to:
   - Select folder containing PDFs
   - Select Excel template (if no .xls found)

## Requirements

- **Windows 10/11** (64-bit)
- **Microsoft Excel** installed (required for .xls file writing)
- **DEEPSEEK_API_KEY** (set as environment variable or in .env file)

## Features

- ✅ **GUI Folder Selection** - Select folder with PDF receipts
- ✅ **GUI Template Selection** - Select Excel template if needed
- ✅ **Automatic Processing** - Extracts data from PDFs
- ✅ **Smart Matching** - Matches transportation invoice-travel pairs
- ✅ **Excel Writing** - Fills Excel forms automatically
- ✅ **File Renaming** - Renames PDFs based on extracted data

## Usage

### Basic Usage:
1. Run `ECF_Expense_Tool.exe`
2. Select folder containing PDF receipts when prompted
3. If no Excel template found, select template file when prompted
4. Wait for processing to complete
5. Check the generated `*_filled.xls` file

### Command Line Options:
```batch
ECF_Expense_Tool.exe --input "C:\path\to\pdfs" --output "output.xls"
ECF_Expense_Tool.exe --no-gui --input "C:\path\to\pdfs"
ECF_Expense_Tool.exe --rename  # Enable file renaming
```

## File Output

- **Filled Excel**: `{original_name}_filled.xls` (in the same folder as PDFs)
- **Renamed PDFs**: Files renamed to match Excel bill numbers (if enabled)

## Troubleshooting

### Excel COM Error
- **Solution**: Ensure Microsoft Excel is installed
- Close any open Excel instances
- Try running as Administrator

### API Key Not Found
- **Solution**: Set `DEEPSEEK_API_KEY` environment variable
- OR create `.env` file with: `DEEPSEEK_API_KEY=your-key`

### No PDFs Found
- **Solution**: Ensure PDF files are in the selected folder
- Check that files have `.pdf` extension

### Template Not Found
- **Solution**: Use GUI dialog to select template file
- OR place `.xls` template in the same folder as PDFs

## Notes

- The .exe is **standalone** - no Python installation needed
- All dependencies are bundled in the .exe
- File size: ~50-100 MB (includes Python runtime)
- First run may be slower (extracting bundled files)

