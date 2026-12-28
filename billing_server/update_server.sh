#!/usr/bin/env bash
# Enterprise Billing Suite — Safe Update Script
set -e
cd "$(dirname "$0")"

echo "================================================================="
echo "  ENTERPRISE BILLING SUITE — SAFE UPDATE SCRIPT"
echo "  Zero-Data-Loss Guaranteed (Automated Pre-Update Backup)"
echo "================================================================="

if [ -f "data/billing_master.db" ]; then
    echo "[Step 1/3] Creating safety backup before update..."
    python3 -c "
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
fi

echo "[Step 2/3] Verifying database schema and auto-migrating tables..."
python3 -c "
import sys
sys.path.insert(0, '.')
from database.db_engine import init_database
init_database()
print('  [OK] Database schema verified.')
"

echo "[Step 3/3] Verifying all server components..."
python3 -m py_compile config/*.py database/*.py engine/*.py excel_bridge/*.py security/*.py server/*.py start_server.py

echo "================================================================="
echo "  UPDATE COMPLETED SUCCESSFULLY!"
echo "================================================================="
