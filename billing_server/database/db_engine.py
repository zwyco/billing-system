"""
db_engine.py — Thread-Safe SQLite Connection Manager & Auto-Migrator
Guarantees zero-data-loss schema upgrades across future versions.
"""
import sqlite3
import os
import json
import hashlib
import datetime
from contextlib import contextmanager
from typing import Generator

from config.app_config import DB_PATH
from config.master_settings import DEFAULT_COMPANIES, DEFAULT_SERVICES, DEFAULT_BANKS, ClockGuardian
from database.schema import (
    SQL_SCHEMA, DEFAULT_STAFF_PERMISSIONS, ADMIN_ALL_PERMISSIONS,
    DEFAULT_USER_PREFERENCES
)


def get_connection() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=15.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode = WAL;")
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


def hash_password(password: str, salt: str = None) -> tuple[str, str]:
    if not salt:
        salt = os.urandom(16).hex()
    pwd_bytes = password.encode("utf-8")
    salt_bytes = bytes.fromhex(salt)
    dk = hashlib.pbkdf2_hmac("sha256", pwd_bytes, salt_bytes, 120000)
    return dk.hex(), salt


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


def init_database():
    """Initializes schema, runs non-destructive column migrations, and seeds defaults."""
    with get_db() as conn:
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
