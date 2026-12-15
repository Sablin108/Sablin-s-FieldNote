@echo off
cd /d "%~dp0"
set "PYTHON_LAUNCHER="
where py >nul 2>&1
if not errorlevel 1 (
    py -3 -c "import sys" >nul 2>&1
    if not errorlevel 1 set "PYTHON_LAUNCHER=py -3"
)
if not defined PYTHON_LAUNCHER set "PYTHON_LAUNCHER=python"
if not exist ".venv\Scripts\python.exe" (
    %PYTHON_LAUNCHER% -m venv .venv
    if errorlevel 1 exit /b 1
)
".venv\Scripts\python.exe" -c "import openpyxl, reportlab, PIL, docx, certifi" >nul 2>nul
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 exit /b 1
)
".venv\Scripts\python.exe" app.py
