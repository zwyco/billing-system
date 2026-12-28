@echo off
setlocal enabledelayedexpansion
title Create Billing System Desktop App Launcher (Win 7 / 10 / 11)
echo =================================================================
echo   Create Billing System Desktop Launcher for Staff PCs
echo   Works 100%% Offline over Office Ethernet LAN (Win 7 / 10 / 11)
echo =================================================================
echo.

set /p SERVER_IP="Enter Server PC LAN IP Address (e.g. 192.168.1.100): "
if "%SERVER_IP%"=="" (
    echo Error: Server IP cannot be empty.
    pause
    exit /b
)

set /p SERVER_PORT="Enter Server Port [Default 8888]: "
if "%SERVER_PORT%"=="" set SERVER_PORT=8888

set TARGET_URL=http://%SERVER_IP%:%SERVER_PORT%/
set LAUNCHER_BAT=%USERPROFILE%\Desktop\Billing System.bat
set SHORTCUT_URL=%USERPROFILE%\Desktop\Billing System (Browser).url

(
echo @echo off
echo REM Launches Billing System in clean Standalone App Window Mode (no URL bar)
echo if exist "%%ProgramFiles(x86)%%\Microsoft\Edge\Application\msedge.exe" ^(
echo     start "" "%%ProgramFiles(x86)%%\Microsoft\Edge\Application\msedge.exe" --app=%TARGET_URL%
echo     exit /b
echo ^)
echo if exist "%%ProgramFiles%%\Microsoft\Edge\Application\msedge.exe" ^(
echo     start "" "%%ProgramFiles%%\Microsoft\Edge\Application\msedge.exe" --app=%TARGET_URL%
echo     exit /b
echo ^)
echo if exist "%%ProgramFiles%%\Google\Chrome\Application\chrome.exe" ^(
echo     start "" "%%ProgramFiles%%\Google\Chrome\Application\chrome.exe" --app=%TARGET_URL%
echo     exit /b
echo ^)
echo if exist "%%ProgramFiles(x86)%%\Google\Chrome\Application\chrome.exe" ^(
echo     start "" "%%ProgramFiles(x86)%%\Google\Chrome\Application\chrome.exe" --app=%TARGET_URL%
echo     exit /b
echo ^)
echo start "" "%TARGET_URL%"
) > "%LAUNCHER_BAT%"

(
echo [InternetShortcut]
echo URL=%TARGET_URL%
echo IconIndex=13
echo IconFile=%%SystemRoot%%\system32\shell32.dll
) > "%SHORTCUT_URL%"

echo.
echo =================================================================
echo [SUCCESS] Desktop App Launcher created!
echo   1. "%LAUNCHER_BAT%"  (Opens as clean Standalone App Window)
echo   2. "%SHORTCUT_URL%"  (Standard Browser Shortcut)
echo =================================================================
pause
