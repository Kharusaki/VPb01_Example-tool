@echo off
cd /d "%~dp0"
echo Closing budget.xlsx in Excel (if open)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0_excel_close.ps1"
echo.
if not exist "venv\Scripts\python.exe" (
    echo Venv not found. Run the install script first.
    pause
    exit /b 1
)
venv\Scripts\python.exe create_template.py
echo.
pause
