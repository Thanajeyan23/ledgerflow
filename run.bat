@echo off
setlocal
cd /d "%~dp0"

echo ============================================
echo   LedgerFlow - GST GSTR-1 to Excel Launcher
echo ============================================

if not exist ".venv\Scripts\python.exe" (
    echo Creating Python virtual environment...
    python -m venv .venv
    if errorlevel 1 (
        echo.
        echo [ERROR] Python 3.11+ was not found on PATH.
        echo Please install Python from https://www.python.org/downloads/ and check "Add Python to PATH".
        pause
        exit /b 1
    )
    echo Installing dependencies...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\pip.exe" install -r requirements.txt
    if errorlevel 1 (
        echo.
        echo [ERROR] Failed to install required packages.
        pause
        exit /b 1
    )
)

echo Launching LedgerFlow...
start "" ".venv\Scripts\pythonw.exe" main.py
endlocal
