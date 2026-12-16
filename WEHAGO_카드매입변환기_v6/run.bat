@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3.11 WEHAGO_카드매입변환기_v6.py
if errorlevel 1 pause