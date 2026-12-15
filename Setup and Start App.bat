@echo off
title Word to PDF Converter - Setup
cd /d "%~dp0"

echo Step 1 of 2: Installing the helper packages (needs internet, only the first time).
echo.
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo.
    echo The install did not work. Check your internet connection, then run this file again.
    echo.
    pause
    exit /b 1
)

echo.
echo Step 2 of 2: Starting the app...
start "" pythonw "%~dp0word_to_pdf.py"
exit /b 0
