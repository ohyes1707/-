@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul
echo [1/3] Build tools install...
py -m pip install --upgrade pip
py -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :error
echo [2/3] Windows GUI EXE build...
py -m PyInstaller --noconfirm --clean WEHAGO_카드매입변환기.spec
if errorlevel 1 goto :error
echo [3/3] Copy finished EXE...
if not exist "배포" mkdir "배포"
copy /Y "dist\WEHAGO_카드매입변환기_v3.exe" "배포\WEHAGO_카드매입변환기_v3.exe"
echo.
echo Build complete: 배포\WEHAGO_카드매입변환기_v3.exe
pause
exit /b 0
:error
echo.
echo Build failed. Check the error above.
pause
exit /b 1