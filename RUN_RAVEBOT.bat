@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -m pip install --disable-pip-version-check openpyxl gspread google-auth
if errorlevel 1 (
  echo.
  echo Required package installation failed.
  pause
  exit /b 1
)
py ravebot.py
if errorlevel 1 pause
