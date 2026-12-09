@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PROTOCOL_UI=tk
py -3 main.py %*
if errorlevel 1 pause
