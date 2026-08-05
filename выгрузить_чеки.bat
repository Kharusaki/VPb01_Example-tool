@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === Парсер чеков Х5 Клуб ===
echo.
venv\Scripts\python.exe main.py
echo.
echo Готово. Откройте Чеки.xlsx
pause
