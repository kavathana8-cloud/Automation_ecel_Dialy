@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [ERROR] Virtual environment not found. Creating .venv and installing packages...
    python -m venv .venv
    .venv\Scripts\pip.exe install -r requirements.txt
)

if not exist ".env" (
    echo [WARNING] File .env not found! Copying .env.example to .env ...
    copy .env.example .env >nul
    echo Please open .env and fill in TELEGRAM_BOT_TOKEN and GEMINI_API_KEY, then run again.
    notepad .env
    pause
    exit /b 1
)

echo ========================================================
echo   Starting Telegram Bot + AI Agent + Excel Automation
echo   Press Ctrl+C to stop
echo ========================================================
.venv\Scripts\python.exe main.py
pause
