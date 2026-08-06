@echo off
cd /d "%~dp0"
echo Closing budget.xlsx in Excel (if open)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0_excel_close.ps1"
echo.
if not exist "venv\Scripts\python.exe" (
    echo Creating venv...
    python -m venv venv
)
venv\Scripts\python.exe -c "import playwright" >nul 2>nul
if errorlevel 1 (
    echo Installing Playwright...
    venv\Scripts\python.exe -m pip install -r requirements.txt
)
venv\Scripts\python.exe main.py
echo.
pause
