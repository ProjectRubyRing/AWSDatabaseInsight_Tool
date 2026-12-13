@echo off
setlocal
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -STA -ExecutionPolicy RemoteSigned -File "%~dp0DatabaseInsights.ps1"
if errorlevel 1 (
    echo Could not run DatabaseInsights.ps1. See README.md.
    pause
    exit /b 1
)
