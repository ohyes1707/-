@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3.11 -m pip install --upgrade pip
py -3.11 -m pip install -r requirements.txt
if errorlevel 1 (
  echo 설치 중 오류가 발생했습니다.
  pause
  exit /b 1
)
echo 설치가 완료되었습니다.
pause