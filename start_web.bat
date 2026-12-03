@echo off
pushd "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

if exist "python\python.exe" (
    "python\python.exe" -m web_app.server --host 0.0.0.0 --port 8000 --open
) else if exist "venv\Scripts\python.exe" (
    "venv\Scripts\python.exe" -m web_app.server --host 0.0.0.0 --port 8000 --open
) else (
    python -m web_app.server --host 0.0.0.0 --port 8000 --open
)
if errorlevel 1 pause
popd
