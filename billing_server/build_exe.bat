@echo off
title Build Standalone BillingServer.exe
cd /d "%~dp0"
echo =================================================================
echo   Building Standalone BillingServer.exe...
echo =================================================================
python build_exe.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Build failed. Make sure Python 3.10+ is installed.
)
pause
