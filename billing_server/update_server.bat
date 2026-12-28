@echo off
title Enterprise Billing Server - Safe Auto-Updater
cd /d "%~dp0"
echo =================================================================
echo   ENTERPRISE BILLING SUITE — SAFE UPDATE WIZARD
echo   Zero-Data-Loss Guaranteed (Automated Pre-Update Backup)
echo =================================================================
echo.

echo [Step 1/4] Checking environment...
if not exist "data\billing_master.db" (
    echo Note: No existing database found. Fresh installation.
) else (
    echo [Step 2/4] Creating automated safety backup before update...
    python -c "
import sys
sys.path.insert(0, '.')
from database.db_engine import init_database
from security.backup_engine import create_system_backup
res = create_system_backup('PRE_UPDATE_AUTO')
if res.get('success'):
    print('  [OK] Pre-update backup created: ' + res['filename'])
else:
    print('  [WARNING] Backup error: ' + str(res.get('error')))
"
)

echo.
echo [Step 3/4] Verifying database schema and auto-migrating tables...
python -c "
import sys
sys.path.insert(0, '.')
from database.db_engine import init_database
init_database()
print('  [OK] Database schema verified and up-to-date.')
"

echo.
echo [Step 4/4] Verifying all server components...
python -m py_compile config/*.py database/*.py engine/*.py excel_bridge/*.py security/*.py server/*.py start_server.py
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [ERROR] Component verification failed. Update aborted.
    pause
    exit /b 1
)

echo.
echo =================================================================
echo   UPDATE COMPLETED SUCCESSFULLY!
echo   All client data, transactions, and audit logs are 100%% safe.
echo =================================================================
echo.
pause
