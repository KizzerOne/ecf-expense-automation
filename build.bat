@echo off
REM Build script for creating Windows executable
echo Building ECF Expense Claim Tool executable...

REM Install PyInstaller if not already installed
pip install pyinstaller

REM Build executable
pyinstaller --onefile ^
    --name="ECF_Expense_Tool" ^
    --add-data "config.yaml;." ^
    --hidden-import=pymupdf ^
    --hidden-import=pandas ^
    --hidden-import=openpyxl ^
    --hidden-import=yaml ^
    --hidden-import=dotenv ^
    --hidden-import=requests ^
    main.py

echo.
echo Build complete! Executable is in the dist\ folder.
echo Copy config.yaml to the same folder as the .exe file.
pause


