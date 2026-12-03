@echo off
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo Python not found. Please install Python 3.10+ and run: pip install openpyxl
  pause & exit /b 1
)
python -X utf8 app\main.py
if errorlevel 1 pause
