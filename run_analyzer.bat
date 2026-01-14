@echo off
REM Access Database Analyzer - Windows Batch Script
REM This script provides an easy way to run the analyzer from Windows

setlocal enabledelayedexpansion

echo.
echo ========================================
echo Access Database Analyzer
echo ========================================
echo.

REM Check if Python is installed
python --version >nul 2>&1
if errorlevel 1 (
    echo Error: Python is not installed or not in PATH
    echo Please install Python 3.7+ from https://www.python.org/
    pause
    exit /b 1
)

REM Check if required packages are installed
python -c "import pypyodbc" >nul 2>&1
if errorlevel 1 (
    echo Installing required packages...
    pip install -r requirements.txt
    if errorlevel 1 (
        echo Error: Failed to install packages
        pause
        exit /b 1
    )
)

REM Parse command line arguments or prompt user
if "%1"=="" (
    echo Please provide the path to your Access database file.
    echo.
    set /p db_path="Enter database path: "
) else (
    set "db_path=%1"
)

REM Check if file exists
if not exist "!db_path!" (
    echo Error: Database file not found: !db_path!
    pause
    exit /b 1
)

REM Set default output file if not provided
if "%2"=="" (
    set "output_file=database_documentation.docx"
) else (
    set "output_file=%2"
)

REM Set format if provided
if "%3"=="" (
    set "format=docx"
) else (
    set "format=%3"
)

echo.
echo Analyzing database: !db_path!
echo Output file: !output_file!
echo Format: !format!
echo.

REM Run the analyzer
python main.py -db "!db_path!" -o "!output_file!" -format !format! -v

if errorlevel 1 (
    echo.
    echo Error: Analysis failed
    pause
    exit /b 1
)

echo.
echo Success! Documentation saved to: !output_file!
pause
