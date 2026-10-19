@echo off
rem Custom Toolbar - installer (ASCII only; Chinese lives in the .ps1)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
echo.
pause
