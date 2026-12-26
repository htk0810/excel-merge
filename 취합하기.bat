@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  echo 처음 실행이라 필요한 도구를 설치합니다. 인터넷이 필요합니다.
  py -3 -m venv .venv
  .venv\Scripts\python.exe -m pip install -q --disable-pip-version-check openpyxl==3.1.5
  if errorlevel 1 (
    rmdir /s /q .venv
    echo 설치하지 못했습니다. 인터넷과 Python 3.10 이상이 있는지 확인해 주세요.
    pause
    exit /b 1
  )
)
.venv\Scripts\python.exe 취합.py
pause
