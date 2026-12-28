"""
db_engine.py — Thread-Safe SQLite Connection Manager & Auto-Migrator
Guarantees zero-data-loss schema upgrades across future versions.
"""
from __future__ import annotations

import sqlite3
import os
import json
import hashlib
import secrets
import datetime
from contextlib import contextmanager
from typing import Generator, Optional

from config.app_config import DB_PATH
from config.master_settings import DEFAULT_COMPANIES, DEFAULT_SERVICES, DEFAULT_BANKS, ClockGuardian
from database.schema import (
    SQL_SCHEMA, DEFAULT_STAFF_PERMISSIONS, ADMIN_ALL_PERMISSIONS,
    DEFAULT_USER_PREFERENCES
)

PBKDF2_ITERATIONS = 600000
LEGACY_PBKDF2_ITERATIONS = 120000
PBKDF2_PREFIX = "pbkdf2_sha256$"


def get_connection() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=15.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA busy_timeout = 15000;")
    return conn


@contextmanager
def get_db() -> Generator[sqlite3.Connection, None, None]:
    conn = get_connection()
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def hash_password(password: str, salt: Optional[str] = None, iterations: int = PBKDF2_ITERATIONS) -> tuple[str, str]:
    if not salt:
        salt = os.urandom(16).hex()
    pwd_bytes = password.encode("utf-8")
    salt_bytes = bytes.fromhex(salt)
    dk = hashlib.pbkdf2_hmac("sha256", pwd_bytes, salt_bytes, int(iterations))
    return f"{PBKDF2_PREFIX}{int(iterations)}${dk.hex()}", salt


def verify_password(password: str, stored_hash: str, salt: str) -> bool:
    """Verifies both modern 600k-iteration versioned hashes and legacy 120k-iteration raw hex hashes."""
    if not password or not stored_hash or not salt:
        return False
    try:
        salt_bytes = bytes.fromhex(salt)
    except ValueError:
        return False
    pwd_bytes = password.encode("utf-8")

    if stored_hash.startswith(PBKDF2_PREFIX):
        parts = stored_hash.split("$")
        if len(parts) != 3:
            return False
        try:
            iterations = int(parts[1])
        except ValueError:
            return False
        expected_hex = parts[2]
        dk = hashlib.pbkdf2_hmac("sha256", pwd_bytes, salt_bytes, iterations).hex()
        return secrets.compare_digest(expected_hex, dk)

    # Backward compatibility with legacy 120,000-iteration raw hex hashes
    legacy_dk = hashlib.pbkdf2_hmac("sha256", pwd_bytes, salt_bytes, LEGACY_PBKDF2_ITERATIONS).hex()
    return secrets.compare_digest(stored_hash, legacy_dk)


def _ensure_column(conn: sqlite3.Connection, table: str, col_name: str, col_def: str):
    cur = conn.cursor()
    cur.execute(f"PRAGMA table_info({table})")
    existing_cols = {row["name"] for row in cur.fetchall()}
    if col_name not in existing_cols:
        cur.execute(f"ALTER TABLE {table} ADD COLUMN {col_name} {col_def}")


def seed_factory_master_data(conn: sqlite3.Connection, overwrite: bool = False):
    cur = conn.cursor()
    comp_map = {}
    for comp in DEFAULT_COMPANIES.values():
        comp_map[comp["code"]] = comp["name"]
        if overwrite:
            cur.execute("""
                INSERT INTO companies (code, name, reg_no, address, phone, email, is_active)
                VALUES (?, ?, ?, ?, ?, ?, 1)
                ON CONFLICT(code) DO UPDATE SET
                    name = excluded.name, reg_no = excluded.reg_no, address = excluded.address,
                    phone = excluded.phone, email = excluded.email, is_active = 1
            """, (comp["code"], comp["name"], comp["reg_no"], comp["address"], comp["phone"], comp["email"]))
        else:
            cur.execute("""
                INSERT OR IGNORE INTO companies (code, name, reg_no, address, phone, email, is_active)
                VALUES (?, ?, ?, ?, ?, ?, 1)
            """, (comp["code"], comp["name"], comp["reg_no"], comp["address"], comp["phone"], comp["email"]))

    for srv in DEFAULT_SERVICES.values():
        pfxs = srv["prefixes"]
        pfx_inv = pfxs[0] if len(pfxs) > 0 else ""
        pfx_cn = pfxs[1] if len(pfxs) > 1 else ""
        pfx_col = pfxs[2] if len(pfxs) > 2 else ""
        if overwrite:
            cur.execute("""
                INSERT INTO departments (code, name, firm_code, ref_prefix_inv, ref_prefix_cn, ref_prefix_col, ref_mode, default_particular, is_active)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1)
                ON CONFLICT(code) DO UPDATE SET
                    name = excluded.name, firm_code = excluded.firm_code,
                    ref_prefix_inv = excluded.ref_prefix_inv, ref_prefix_cn = excluded.ref_prefix_cn,
                    ref_prefix_col = excluded.ref_prefix_col, ref_mode = excluded.ref_mode,
                    default_particular = excluded.default_particular, is_active = 1
            """, (srv["code"], srv["name"], srv["firm_code"], pfx_inv, pfx_cn, pfx_col, srv["ref_mode"], srv["default_particular"]))
        else:
            cur.execute("""
                INSERT OR IGNORE INTO departments (code, name, firm_code, ref_prefix_inv, ref_prefix_cn, ref_prefix_col, ref_mode, default_particular, is_active)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1)
            """, (srv["code"], srv["name"], srv["firm_code"], pfx_inv, pfx_cn, pfx_col, srv["ref_mode"], srv["default_particular"]))

    for b in DEFAULT_BANKS:
        acc_name = comp_map.get(b["firm_code"], b["bank_name"])
        if overwrite:
            cur.execute("""
                INSERT INTO bank_accounts (firm_code, bank_name, account_no, account_name, label, is_active)
                VALUES (?, ?, ?, ?, ?, 1)
                ON CONFLICT(label) DO UPDATE SET
                    firm_code = excluded.firm_code, bank_name = excluded.bank_name,
                    account_no = excluded.account_no, account_name = excluded.account_name, is_active = 1
            """, (b["firm_code"], b["bank_name"], b["account_no"], acc_name, b["label"]))
        else:
            cur.execute("""
                INSERT OR IGNORE INTO bank_accounts (firm_code, bank_name, account_no, account_name, label, is_active)
                VALUES (?, ?, ?, ?, ?, 1)
            """, (b["firm_code"], b["bank_name"], b["account_no"], acc_name, b["label"]))


def _migrate_transactions_table_if_needed():
    """
    Safely rebuilds the `transactions` table if an existing database still has
    `ON DELETE CASCADE` or lacks the Dr/Cr CHECK constraint.
    Uses SQLite's safe table-rebuild protocol with foreign_keys toggled outside transactions.
    """
    conn = sqlite3.connect(DB_PATH, timeout=15.0, isolation_level=None)
    conn.row_factory = sqlite3.Row
    try:
        conn.execute("PRAGMA busy_timeout = 15000;")
        cur = conn.cursor()
        cur.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='transactions'")
        row = cur.fetchone()
        if not row or not row["sql"]:
            return
        tx_sql_upper = row["sql"].upper()
        needs_rebuild = (
            "ON DELETE CASCADE" in tx_sql_upper
            or "NOT (DR > 0 AND CR > 0)" not in tx_sql_upper
        )
        if not needs_rebuild:
            cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_tx_ref_unique ON transactions(UPPER(ref_no));")
            return

        conn.execute("PRAGMA foreign_keys = OFF;")
        try:
            conn.execute("BEGIN IMMEDIATE;")
            cur.execute("DROP TABLE IF EXISTS _transactions_new;")
            cur.execute("""
                CREATE TABLE _transactions_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE RESTRICT,
                    client_code TEXT NOT NULL,
                    company_name TEXT NOT NULL,
                    tx_date TEXT NOT NULL,
                    firm_code TEXT NOT NULL REFERENCES companies(code),
                    service_code TEXT NOT NULL REFERENCES departments(code),
                    tx_type TEXT NOT NULL CHECK(tx_type IN ('Invoice', 'CreditNote', 'Collection')),
                    ref_no TEXT NOT NULL,
                    particular TEXT,
                    dr REAL NOT NULL DEFAULT 0.0,
                    cr REAL NOT NULL DEFAULT 0.0,
                    bank_account TEXT,
                    remark TEXT,
                    source_file TEXT,
                    source_sheet TEXT,
                    source_row INTEGER,
                    import_batch_id INTEGER DEFAULT 0,
                    is_voided INTEGER DEFAULT 0,
                    void_reason TEXT DEFAULT '',
                    created_by TEXT,
                    created_at TEXT NOT NULL,
                    updated_by TEXT DEFAULT '',
                    updated_at TEXT DEFAULT '',
                    CHECK(dr >= 0 AND cr >= 0 AND NOT (dr > 0 AND cr > 0))
                )
            """)
            cur.execute("""
                INSERT INTO _transactions_new (
                    id, client_id, client_code, company_name, tx_date, firm_code, service_code,
                    tx_type, ref_no, particular, dr, cr, bank_account, remark,
                    source_file, source_sheet, source_row, import_batch_id,
                    is_voided, void_reason, created_by, created_at, updated_by, updated_at
                )
                SELECT
                    id, client_id, client_code, company_name, tx_date, firm_code, service_code,
                    tx_type, ref_no, particular,
                    COALESCE(dr, 0.0), COALESCE(cr, 0.0),
                    bank_account, remark,
                    source_file, source_sheet, source_row, COALESCE(import_batch_id, 0),
                    COALESCE(is_voided, 0), COALESCE(void_reason, ''),
                    created_by, created_at, COALESCE(updated_by, ''), COALESCE(updated_at, '')
                FROM transactions
            """)
            cur.execute("DROP TABLE transactions;")
            cur.execute("ALTER TABLE _transactions_new RENAME TO transactions;")
            cur.execute("CREATE INDEX IF NOT EXISTS idx_tx_client_date ON transactions(client_code, tx_date);")
            cur.execute("CREATE INDEX IF NOT EXISTS idx_tx_ref ON transactions(ref_no);")
            cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_tx_ref_unique ON transactions(UPPER(ref_no));")
            cur.execute("CREATE INDEX IF NOT EXISTS idx_tx_firm ON transactions(firm_code);")
            cur.execute("CREATE INDEX IF NOT EXISTS idx_tx_service ON transactions(service_code);")
            cur.execute("CREATE INDEX IF NOT EXISTS idx_tx_date ON transactions(tx_date);")
            conn.execute("COMMIT;")
        except Exception:
            if conn.in_transaction:
                try:
                    conn.execute("ROLLBACK;")
                except Exception:
                    pass
            raise
        finally:
            conn.execute("PRAGMA foreign_keys = ON;")

        fk_issues = cur.execute("PRAGMA foreign_key_check(transactions);").fetchall()
        if fk_issues:
            raise RuntimeError(f"Foreign key check failed after transactions migration: {len(fk_issues)} issue(s).")
    finally:
        conn.close()


def init_database():
    """Initializes schema, enables WAL mode once, runs non-destructive migrations, and seeds defaults."""
    with get_db() as conn:
        conn.execute("PRAGMA journal_mode = WAL;")
        conn.executescript(SQL_SCHEMA)

        # Non-destructive column upgrades for existing databases
        _ensure_column(conn, "bank_accounts", "account_name", "TEXT DEFAULT ''")
        _ensure_column(conn, "clients", "custom_fields_json", "TEXT DEFAULT '{}'")
        _ensure_column(conn, "transactions", "import_batch_id", "INTEGER DEFAULT 0")
        _ensure_column(conn, "transactions", "is_voided", "INTEGER DEFAULT 0")
        _ensure_column(conn, "transactions", "void_reason", "TEXT DEFAULT ''")
        _ensure_column(conn, "transactions", "updated_by", "TEXT DEFAULT ''")
        _ensure_column(conn, "transactions", "updated_at", "TEXT DEFAULT ''")
        _ensure_column(conn, "users", "staff_id", "TEXT DEFAULT ''")
        _ensure_column(conn, "users", "permissions_json", "TEXT DEFAULT '{}'")
        _ensure_column(conn, "users", "preferences_json", "TEXT DEFAULT '{}'")

    # Safe table-rebuild migration for existing DBs with ON DELETE CASCADE or missing CHECK/UNIQUE
    _migrate_transactions_table_if_needed()

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='sessions'")
        sess_row = cur.fetchone()
        if sess_row and sess_row["sql"] and "REFERENCES users" in sess_row["sql"]:
            cur.execute("ALTER TABLE sessions RENAME TO _sessions_old")
            cur.execute("""
                CREATE TABLE sessions (
                    token TEXT PRIMARY KEY,
                    username TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    last_active TEXT NOT NULL
                )
            """)
            cur.execute("INSERT INTO sessions (token, username, created_at, last_active) SELECT token, username, created_at, last_active FROM _sessions_old")
            cur.execute("DROP TABLE _sessions_old")

        seed_factory_master_data(conn, overwrite=False)

        cur.execute("SELECT code, name FROM companies")
        cmap = {r["code"]: r["name"] for r in cur.fetchall()}
        cur.execute("SELECT id, firm_code, bank_name, account_name FROM bank_accounts")
        for brow in cur.fetchall():
            if not brow["account_name"]:
                cur.execute("UPDATE bank_accounts SET account_name = ? WHERE id = ?", (cmap.get(brow["firm_code"], brow["bank_name"]), brow["id"]))

        now_iso = datetime.datetime.now().isoformat()
        admin_perms_str = json.dumps(ADMIN_ALL_PERMISSIONS)
        default_user_perms_str = json.dumps(DEFAULT_STAFF_PERMISSIONS)
        default_prefs_str = json.dumps(DEFAULT_USER_PREFERENCES)

        cur.execute("SELECT id, permissions_json, staff_id FROM users WHERE LOWER(username) = 'admin'")
        adm = cur.fetchone()
        if not adm:
            admin_hash, admin_salt = hash_password("8888")
            cur.execute("""
                INSERT INTO users (username, staff_id, display_name, password_hash, salt, role, is_admin, is_active, allowed_services, permissions_json, preferences_json, created_at)
                VALUES ('admin', 'ADM-01', 'Administrator (Boss)', ?, ?, 'admin', 1, 1, 'ALL', ?, ?, ?)
            """, (admin_hash, admin_salt, admin_perms_str, default_prefs_str, now_iso))
        else:
            cur.execute("UPDATE users SET permissions_json = ?, staff_id = COALESCE(NULLIF(staff_id,''), 'ADM-01') WHERE id = ?", (admin_perms_str, adm["id"]))

        cur.execute("SELECT value FROM system_settings WHERE key = 'seeded_individual_users_v1'")
        if not cur.fetchone():
            for idx in range(1, 5):
                uname = f"user{idx}"
                sid = f"ID-{idx:03d}"
                cur.execute("SELECT id FROM users WHERE LOWER(username) = ?", (uname,))
                if not cur.fetchone():
                    u_hash, u_salt = hash_password(f"123{idx}")
                    cur.execute("""
                        INSERT INTO users (username, staff_id, display_name, password_hash, salt, role, is_admin, is_active, allowed_services, permissions_json, preferences_json, created_at)
                        VALUES (?, ?, ?, ?, ?, 'viewer', 0, 1, '', ?, ?, ?)
                    """, (uname, sid, f"Staff User {idx}", u_hash, u_salt, default_user_perms_str, default_prefs_str, now_iso))
            cur.execute("INSERT OR REPLACE INTO system_settings (key, value, updated_at) VALUES ('seeded_individual_users_v1', '1', ?)", (now_iso,))

        # Seed default human-friendly System Name & Subtitle
        cur.execute("INSERT OR IGNORE INTO system_settings (key, value, updated_at) VALUES ('brand_title', 'Billing Desk', ?)", (now_iso,))
        cur.execute("INSERT OR IGNORE INTO system_settings (key, value, updated_at) VALUES ('brand_subtitle', 'Client Accounts & Statements | 客户账务台', ?)", (now_iso,))
        cur.execute("INSERT OR IGNORE INTO system_settings (key, value, updated_at) VALUES ('tx_delete_mode', 'soft_void', ?)", (now_iso,))

        # Seed 2 helpful default Custom Client Columns once (FYE & PIC) so staff see how practical custom columns work
        cur.execute("SELECT value FROM system_settings WHERE key = 'seeded_custom_cols_v1'")
        if not cur.fetchone():
            cur.execute("""
                INSERT OR IGNORE INTO client_custom_columns (col_key, col_label, placeholder, show_in_table, sort_order, is_active, created_at)
                VALUES ('fye', 'Year End (FYE)', 'e.g. 31 Dec', 1, 10, 1, ?),
                       ('pic', 'Staff PIC', 'e.g. Sarah / Audit Team', 1, 20, 1, ?)
            """, (now_iso, now_iso))
            cur.execute("INSERT OR REPLACE INTO system_settings (key, value, updated_at) VALUES ('seeded_custom_cols_v1', '1', ?)", (now_iso,))

        cur.execute("SELECT value FROM system_settings WHERE key = 'accounting_year_override'")
        row = cur.fetchone()
        if row and row["value"]:
            try:
                ClockGuardian.set_accounting_year_override(int(row["value"]))
            except Exception:
                pass
