@echo off
chcp 65001 >nul
cd /d "%~dp0"

if exist "venv\Scripts\python.exe" (
    "venv\Scripts\python.exe" -m web_app.server --host 0.0.0.0 --port 8000 --open
) else (
    python -m web_app.server --host 0.0.0.0 --port 8000 --open
)
pause
