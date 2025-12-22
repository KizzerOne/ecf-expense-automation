@echo off
REM Build script for creating Windows executable
echo Building ECF Expense Claim Tool executable...

REM Install PyInstaller if not already installed
py -3 -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple pyinstaller==6.16.0

REM Build executable with all necessary dependencies
py -3 -m PyInstaller --onefile --console ^
    --name="ECF_Expense_Tool" ^
    --add-data "excel_format_knowledge.json;." ^
    --collect-all win32com ^
    --collect-all pywintypes ^
    --hidden-import=win32com.client ^
    --hidden-import=win32com ^
    --hidden-import=pywintypes ^
    --hidden-import=pandas ^
    --hidden-import=openpyxl ^
    --hidden-import=yaml ^
    --hidden-import=dotenv ^
    --hidden-import=requests ^
    --hidden-import=pypdf ^
    --hidden-import=json ^
    --hidden-import=re ^
    --hidden-import=datetime ^
    --hidden-import=shutil ^
    --hidden-import=src.expense_processor ^
    --hidden-import=src.excel_writer_xls ^
    --hidden-import=src.file_renamer ^
    --hidden-import=src.transportation_matcher ^
    --hidden-import=src.deepseek_api ^
    --hidden-import=src.config_loader ^
    --hidden-import=src.parsers.generic_parser ^
    --hidden-import=src.parsers.didi_parser ^
    --hidden-import=src.parsers.yuedao_parser ^
    --hidden-import=src.parsers.coffee_parser ^
    --hidden-import=src.parsers.mobile_parser ^
    main.py

echo.
echo Build complete! Executable is in the dist\ folder.
echo.
echo To use the .exe:
echo 1. Copy ECF_Expense_Tool.exe to your expense folder (e.g., 202511)
echo 2. Ensure excel_format_knowledge.json is in the same folder
echo 3. Set DEEPSEEK_API_KEY environment variable or create .env file
echo 4. Place PDF files in the same folder
echo 5. Run the .exe - it will auto-detect existing .xls files
pause


