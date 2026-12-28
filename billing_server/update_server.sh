#!/usr/bin/env bash
# Billing Desk — Safe Update Script (reads active DB_PATH, aborts on backup failure)
set -e
cd "$(dirname "$0")"

echo "================================================================="
echo "  BILLING DESK — SAFE UPDATE SCRIPT"
echo "  Zero-Data-Loss Guaranteed (Automated Pre-Update Backup)"
echo "================================================================="

echo "[Step 1/4] Checking active database path and creating safety backup..."
python3 -c "
import os, sys
sys.path.insert(0, '.')
from config.app_config import DB_PATH
from security.backup_engine import create_system_backup
print('  [*] Active DB_PATH:', DB_PATH)
if not os.path.exists(DB_PATH):
    print('  [*] No existing database found. Fresh installation.')
    sys.exit(0)
res = create_system_backup('PRE_UPDATE_AUTO')
if not res.get('success'):
    print('  [ERROR] Pre-update backup FAILED:', res.get('error'))
    sys.exit(1)
print('  [OK] Pre-update backup created:', res['filename'])
"

echo "[Step 2/4] Verifying database schema and auto-migrating tables..."
python3 -c "
import sys
sys.path.insert(0, '.')
from database.db_engine import init_database
init_database()
print('  [OK] Database schema verified.')
"

echo "[Step 3/4] Compiling and verifying all server Python components..."
python3 -m compileall -q config database engine excel_bridge security server start_server.py

echo "[Step 4/4] Verifying database and SHA-256 audit chain integrity..."
python3 -c "
import sys
sys.path.insert(0, '.')
from security.backup_engine import verify_database_and_audit_integrity
ig = verify_database_and_audit_integrity()
if not ig.get('healthy'):
    print('  [ERROR] Integrity warnings:', ig.get('tamper_warnings'))
    sys.exit(1)
print('  [OK] SQLite integrity OK; verified', ig.get('audit_records_verified'), 'audit block(s).')
"

echo "================================================================="
echo "  UPDATE COMPLETED SUCCESSFULLY!"
echo "================================================================="
