@echo off
cd /d "%~dp0"
title Hardware Collection Tool v0.1

echo ================================================
echo    Hardware Collection Tool v0.1
echo ================================================
echo.

REM Check Python
where python >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo [ERROR] Python not found. Please install Python 3.8+
    pause
    exit /b 1
)

REM Check/install dependencies
echo [CHECK] Python dependencies...
python -c "import openpyxl, docx, openai, markitdown, win32com" 2>nul
if %ERRORLEVEL% NEQ 0 (
    echo [INFO] Installing dependencies...
    python -m pip install -r requirements.txt -q
    if %ERRORLEVEL% NEQ 0 (
        echo [ERROR] Dependency installation failed.
        echo Please run: pip install -r requirements.txt
        pause
        exit /b 1
    )
    echo [DONE] Dependencies installed.
)

echo.
REM Launch main program (interactive loop, press q to exit)
python collect_hardware.py
