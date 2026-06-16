@echo off
echo ============================================
echo    LinkedIn Automation - Setup ^& Run
echo ============================================

REM Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python 3.9+
    pause
    exit /b 1
)

REM Create virtual env if not exists
if not exist "venv\" (
    echo [INFO] Creating virtual environment...
    python -m venv venv
)

REM Activate venv
call venv\Scripts\activate.bat

REM Install dependencies
echo [INFO] Installing dependencies...
pip install -r requirements.txt -q

REM Run automation
echo [INFO] Starting LinkedIn Automation...
python linkedin_automation.py

call venv\Scripts\deactivate.bat
pause
