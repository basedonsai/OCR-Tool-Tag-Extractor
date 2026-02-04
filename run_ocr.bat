@echo off
setlocal enabledelayedexpansion

REM ============================================================================
REM OCR TOOL - SINGLE BATCH FILE
REM ============================================================================
REM Purpose: Install dependencies and run OCR extraction
REM Usage: Double-click this file
REM ============================================================================

REM Get script directory (handle paths with spaces and special chars)
set "SCRIPT_DIR=%~dp0"
set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"

echo ============================================================================
echo OCR Tool - Equipment Tag/ID Extractor
echo ============================================================================
echo.

REM ============================================================================
REM CHECK PYTHON
REM ============================================================================
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found!
    echo.
    echo Please install Python 3.8+ from: https://www.python.org/downloads/
    echo Make sure to check "Add Python to PATH" during installation.
    echo.
    pause
    exit /b 1
)

echo [OK] Python found
echo.

REM ============================================================================
REM INSTALL DEPENDENCIES
REM ============================================================================
echo Checking required Python packages...

REM Check if pillow is installed
python -c "from PIL import Image" >nul 2>&1
if errorlevel 1 (
    echo Installing pillow...
    pip install pillow -q
    if errorlevel 1 (
        echo [ERROR] Failed to install pillow
        pause
        exit /b 1
    )
)
echo [OK] pillow

REM Check if pytesseract is installed
python -c "import pytesseract" >nul 2>&1
if errorlevel 1 (
    echo Installing pytesseract...
    pip install pytesseract -q
    if errorlevel 1 (
        echo [ERROR] Failed to install pytesseract
        pause
        exit /b 1
    )
)
echo [OK] pytesseract

REM Check if pdf2image is installed (optional)
python -c "from pdf2image import convert_from_path" >nul 2>&1
if errorlevel 1 (
    echo Installing pdf2image...
    pip install pdf2image -q
    if errorlevel 1 (
        echo [ERROR] Failed to install pdf2image
        pause
        exit /b 1
    )
)
echo [OK] pdf2image

REM Check if openpyxl is installed
python -c "from openpyxl import Workbook" >nul 2>&1
if errorlevel 1 (
    echo Installing openpyxl...
    pip install openpyxl -q
    if errorlevel 1 (
        echo [ERROR] Failed to install openpyxl
        pause
        exit /b 1
    )
)
echo [OK] openpyxl

echo.
echo All dependencies installed.
echo.

REM ============================================================================
REM CHECK TESSERACT
REM ============================================================================
echo Checking Tesseract OCR...
tesseract --version >nul 2>&1
if errorlevel 1 (
    echo [WARNING] Tesseract OCR not found!
    echo.
    echo Please install Tesseract from:
    echo https://github.com/UB-Mannheim/tesseract/wiki
    echo.
    echo After installation, add Tesseract to PATH.
    echo.
    pause
) else (
    for /f "tokens=1" %%a in ('tesseract --version 2^>nul') do set TESS_VERSION=%%a
    echo [OK] Tesseract found: %TESS_VERSION%
)
echo.

REM ============================================================================
REM RUN OCR
REM ============================================================================
echo Running OCR extraction...
echo.

REM Run Python script with quotes around paths
python "%SCRIPT_DIR%\ocr_convert.py" --input "%SCRIPT_DIR%\input" --output "%SCRIPT_DIR%\output" --config "%SCRIPT_DIR%\extraction_config.xml"

if errorlevel 1 (
    echo.
    echo [ERROR] OCR extraction failed.
    echo Please check:
    echo 1. Input folder contains PDF or image files
    echo 2. Tesseract OCR is installed
    echo 3. extraction_config.xml is valid XML
    echo.
    pause
    exit /b 1
)

echo.
echo ============================================================================
echo Complete!
echo ============================================================================
echo.
echo Check the output folder for extracted_*.xlsx
echo.
pause
endlocal
exit /b 0
