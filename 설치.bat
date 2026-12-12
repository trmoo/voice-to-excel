@echo off
chcp 65001 >nul
cd /d "%~dp0"
rem 파이썬 3.10 이상이 있어야 한다 — https://www.python.org 에서 설치할 때 「Add python.exe to PATH」 를 꼭 켤 것
where python >nul 2>nul
if errorlevel 1 (
  echo 파이썬을 찾지 못했습니다. python.org 에서 설치하고 「Add python.exe to PATH」 를 켠 뒤 다시 실행하세요.
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" python -m venv .venv
rem requirements.txt 의 한글 주석을 pip 가 CP949 로 읽다 죽지 않게 UTF-8 모드로 설치한다
set PYTHONUTF8=1
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo 설치에 실패했습니다. 인터넷 연결을 확인하세요.
  pause
  exit /b 1
)
echo 설치를 마쳤습니다.
