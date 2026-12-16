@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
echo WEHAGO 카드매입 변환기 v3 - 필수 구성요소 설치
py -m pip install --upgrade pip
py -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo 설치 중 오류가 발생했습니다.
  pause
  exit /b 1
)
echo.
echo 설치가 완료되었습니다. run.bat으로 프로그램을 실행하세요.
pause