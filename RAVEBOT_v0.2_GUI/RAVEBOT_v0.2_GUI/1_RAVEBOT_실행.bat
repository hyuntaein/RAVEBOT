@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (
  py -3 ravebot_gui.py
) else (
  python ravebot_gui.py
)
if errorlevel 1 (
  echo.
  echo RAVEBOT 실행 중 오류가 발생했습니다.
  echo 이 화면을 캡처해서 보내주세요.
  pause
)
