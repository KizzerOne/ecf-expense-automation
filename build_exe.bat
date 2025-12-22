@echo off
REM Build script for creating Windows executable
REM This creates a standalone .exe that can run on any Windows computer

echo ========================================
echo Building ECF Expense Claim Tool
echo ========================================
echo.

REM Check if Python is available (try both 'python' and 'py')
python --version >nul 2>&1
if errorlevel 1 (
    py --version >nul 2>&1
    if errorlevel 1 (
        echo ERROR: Python is not installed or not in PATH
        echo Please install Python 3.8 or higher
        pause
        exit /b 1
    )
    set PYTHON_CMD=py
) else (
    set PYTHON_CMD=python
)

echo Step 1: Installing/Updating PyInstaller...
%PYTHON_CMD% -m pip install --upgrade pip
%PYTHON_CMD% -m pip install pyinstaller

echo.
echo Step 2: Checking required data files...
if not exist "excel_format_knowledge.json" (
    echo WARNING: excel_format_knowledge.json not found. It will be created at runtime if needed.
)
if not exist "description_learning.json" (
    echo INFO: description_learning.json not found. It will be created when you run the learning script.
)

echo.
echo Step 3: Building executable with PyInstaller...
echo This may take several minutes...
echo.

REM Clean previous builds
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"

REM Build using the spec file
%PYTHON_CMD% -m PyInstaller ECF_Expense_Tool.spec

if errorlevel 1 (
    echo.
    echo ERROR: Build failed!
    echo Check the error messages above.
    pause
    exit /b 1
)

echo.
echo ========================================
echo Build Complete!
echo ========================================
echo.
echo Executable location: dist\ECF_Expense_Tool.exe
echo.
echo To use on another computer:
echo 1. Copy dist\ECF_Expense_Tool.exe to the target computer
echo 2. The .exe is standalone - no Python installation needed
echo 3. Set DEEPSEEK_API_KEY environment variable or create .env file
echo 4. Place PDF files and Excel template in a folder
echo 5. Run the .exe - it will show GUI dialogs to select folder and template
echo.
echo Note: The target computer must have Microsoft Excel installed
echo       (for .xls file writing via COM automation)
echo.
pause

