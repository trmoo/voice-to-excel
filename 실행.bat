@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo 처음 실행이라 설치부터 합니다.
  call 설치.bat
  if errorlevel 1 exit /b 1
)
".venv\Scripts\python.exe" app.py
pause
