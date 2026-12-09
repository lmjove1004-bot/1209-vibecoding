@echo off
chcp 65001 >nul
echo MQ4 PE gap file automation - please wait (1~2 min)...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0gapauto.ps1"
echo.
pause
