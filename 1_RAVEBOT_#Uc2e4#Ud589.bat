@echo off
chcp 65001 > nul
cd /d "%~dp0"

where py > nul 2>&1
if %errorlevel%==0 (
  py -c "import openpyxl, gspread, google.auth" > nul 2>&1
  if errorlevel 1 py -m pip install openpyxl gspread google-auth
  py ravebot.py
) else (
  python -c "import openpyxl, gspread, google.auth" > nul 2>&1
  if errorlevel 1 python -m pip install openpyxl gspread google-auth
  python ravebot.py
)

if errorlevel 1 pause
