@echo off
title Enterprise Billing ^& Statement Suite - LAN Server
cd /d "%~dp0"
echo =================================================================
echo   Starting Enterprise Billing LAN Server...
echo =================================================================
python start_server.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo =================================================================
    echo Server process stopped (Exit Code: %ERRORLEVEL%).
    echo Please review the error message displayed above.
    echo If 'python' is not recognized, ensure Python 3.10+ is added to PATH.
    echo =================================================================
    pause
)
