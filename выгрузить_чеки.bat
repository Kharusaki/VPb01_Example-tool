@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo === Парсер чеков Х5 Клуб ===
echo.
if not exist "venv\Scripts\python.exe" (
    echo Окружение не найдено. Создаю...
    python -m venv venv
)
venv\Scripts\python.exe -c "import playwright" >nul 2>nul
if errorlevel 1 (
    echo Ставлю Playwright (нужен для открытия Edge)...
    venv\Scripts\python.exe -m pip install -r requirements.txt
)
echo.
venv\Scripts\python.exe main.py
echo.
echo Откройте Чеки.xlsx — обновите данные, если файл открыт.
pause
