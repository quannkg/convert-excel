@echo off
echo ====================================
echo    EXCEL CONVERSION TOOL - H01 TSC
echo ====================================
echo.
echo [1/2] Checking Python...
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python not found!
    echo Please install Python 3.8+ first.
    echo Download: https://www.python.org/downloads/
    pause
    exit /b 1
)
echo [2/2] Installing requirements...
pip install -r requirements.txt
echo.
echo ====================================
echo     STARTING EXCEL CONVERSION TOOL
echo ====================================
echo.
python src/main.py
pause
