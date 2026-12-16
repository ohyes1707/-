@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
py -3.11 -m pip install --upgrade pip
py -3.11 -m pip install -r requirements.txt pytest pyinstaller
if errorlevel 1 goto :error
echo 설치 완료. Google Chrome이 설치되어 있는지 확인하세요.
pause
exit /b 0
:error
echo 설치 실패. Python 3.11 x64 설치 여부를 확인하세요.
pause
exit /b 1