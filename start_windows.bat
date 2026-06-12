@echo off
REM ── Vanvest Trading Portal Launcher (Windows) ──────────────────────────────
cd /d "%~dp0"

echo.
echo =============================================
echo   Vanvest Trading Statement Portal
echo =============================================

REM Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python not found. Please install Python 3.8+ from python.org
    pause
    exit /b 1
)

REM Create virtual env if missing
if not exist "venv" (
    echo   Creating virtual environment...
    python -m venv venv
)

REM Activate and install deps
call venv\Scripts\activate.bat
echo   Checking dependencies...
pip install -q -r requirements.txt

echo.
echo   Starting server -^> http://localhost:5050
echo   Press Ctrl+C to stop.
echo =============================================
echo.

python app.py
pause
