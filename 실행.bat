@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo 처음 실행이라 설치부터 합니다.
  rem 「현재 폴더에서 프로그램을 찾지 않게」 막아 둔 PC 에서도 되도록 전체 경로로 부른다
  call "%~dp0설치.bat"
  if errorlevel 1 exit /b 1
)
".venv\Scripts\python.exe" app.py
pause
