@echo off
rem Custom Toolbar - uninstaller (ASCII only)
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1"
echo.
pause
