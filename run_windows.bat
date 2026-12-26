@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
    echo [거래추적기] 처음 실행입니다. 필요한 패키지를 설치합니다...
    python -m venv .venv
    if errorlevel 1 (
        echo Python 3.11 이상이 필요합니다. https://www.python.org 에서 설치 후 다시 실행해 주세요.
        pause
        exit /b 1
    )
    .venv\Scripts\python.exe -m pip install --upgrade pip >nul
    .venv\Scripts\pip.exe install -r requirements.txt
)

set PYTHONPATH=%~dp0src
.venv\Scripts\python.exe -m tx_tracker
pause
