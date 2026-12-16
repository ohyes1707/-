@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
py -3.11 -m pip install --upgrade pip
py -3.11 -m pip install -r requirements.txt pytest pyinstaller
if errorlevel 1 goto :error
py -3.11 -m pytest -q test_v4.py
if errorlevel 1 goto :error
py -3.11 -m PyInstaller --noconfirm --clean WEHAGO_카드매입자동수집기_v4.spec
if errorlevel 1 goto :error
if not exist "배포" mkdir "배포"
copy /Y "dist\WEHAGO_카드매입자동수집기_v4.exe" "배포\WEHAGO_카드매입자동수집기_v4.exe"
echo Build complete: 배포\WEHAGO_카드매입자동수집기_v4.exe
pause
exit /b 0
:error
echo Build failed. Check the error above.
pause
exit /b 1
