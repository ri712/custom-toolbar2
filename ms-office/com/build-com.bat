@echo off
rem Build the COM add-in without touching this machine's execution policy.
rem (build-com.ps1 needs to run even when the policy is "Restricted", which is the
rem  default on a fresh Windows / a machine that has never run PowerShell scripts.)
rem ASCII only -- this file is synced across machines with different code pages.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0build-com.ps1"
echo.
pause
