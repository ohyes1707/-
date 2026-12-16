@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
where pythonw >nul 2>nul
if not errorlevel 1 (
  start "" pythonw "%~dp0WEHAGO_카드매입변환기.py"
  exit /b 0
)
where pyw >nul 2>nul
if not errorlevel 1 (
  start "" pyw "%~dp0WEHAGO_카드매입변환기.py"
  exit /b 0
)
echo Python Windows GUI 실행기(pythonw)를 찾을 수 없습니다.
echo install.bat을 먼저 실행하거나 Python을 다시 설치해 주세요.
pause