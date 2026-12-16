@echo off
setlocal
chcp 65001 >nul
cd /d "%~dp0"
py -3.11 -m pip install --upgrade pip
py -3.11 -m pip install -r requirements.txt pytest pyinstaller
if errorlevel 1 goto :error
py -3.11 -m pytest -q test_v6.py
if errorlevel 1 goto :error
py -3.11 -m PyInstaller --noconfirm --clean WEHAGO_카드매입변환기_v6.spec
if errorlevel 1 goto :error
if not exist "배포" mkdir "배포"
copy /Y "dist\WEHAGO_카드매입변환기_v6.exe" "배포\WEHAGO_카드매입변환기_v6.exe"
echo Build complete: 배포\WEHAGO_카드매입변환기_v6.exe
pause
exit /b 0
:error
echo Build failed. Check the error above.
pause
exit /b 1