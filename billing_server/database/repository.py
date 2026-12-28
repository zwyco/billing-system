"""
repository.py — Complete Data Access Layer for Billing Desk
Covers:
  - System Brand & General Settings
  - Granular User Permissions & Personal Display Preferences (Text Size, Theme, Presets 1/2/3)
  - Dynamic Custom Columns on Client Master
  - Clients & Consolidated Multi-Department Transactions (Edit / Soft-Void / Restore)
  - Import Batch History & 1-Click Rollback/Undo
  - Setting Preset Slots (1/2/3) + Factory Defaults + Tamper-Evident Audit Trail
"""
import re
import json
import difflib
import datetime
import hashlib
import sqlite3
import threading
from contextlib import contextmanager
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from typing import List, Dict, Any, Optional, Tuple, Generator

from database.db_engine import get_db, get_connection, hash_password, seed_factory_master_data
from database.schema import (
    DEFAULT_STAFF_PERMISSIONS, ADMIN_ALL_PERMISSIONS,
    LEGACY_PERMISSION_MAP, DEFAULT_USER_PREFERENCES
)
from security.auth import normalize_permissions_dict, parse_user_preferences
from config.master_settings import ClockGuardian, DEFAULT_COMPANIES
from engine.fifo_aging import calculate_fifo_aging, parse_date

_AUDIT_LOCK = threading.Lock()
_PENNY = Decimal("0.01")
_ZERO = Decimal("0.00")


@contextmanager
def _use_conn(conn: Optional[sqlite3.Connection] = None) -> Generator[sqlite3.Connection, None, None]:
    """Reuses an existing ACID transaction connection if supplied, otherwise opens a fresh get_db()."""
    if conn is not None:
        yield conn
    else:
        with get_db() as new_conn:
            yield new_conn


def _validate_tx_amounts(tx_type: str, dr: Any, cr: Any) -> Tuple[float, float]:
    if tx_type not in ("Invoice", "CreditNote", "Collection"):
        raise ValueError(f"Invalid transaction type '{tx_type}'.")
    try:
        dr_dec = Decimal(str(0 if dr is None else dr)).quantize(_PENNY, rounding=ROUND_HALF_UP)
        cr_dec = Decimal(str(0 if cr is None else cr)).quantize(_PENNY, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, TypeError) as exc:
        raise ValueError("Debit and Credit amounts must be valid numbers.") from exc
    if dr_dec < _ZERO or cr_dec < _ZERO:
        raise ValueError("Debit and Credit amounts must be non-negative.")
    if dr_dec > _ZERO and cr_dec > _ZERO:
        raise ValueError("A transaction cannot have both Debit (Dr) and Credit (Cr) greater than zero.")
    if dr_dec == _ZERO and cr_dec == _ZERO:
        raise ValueError("Transaction amount must be greater than zero.")
    if tx_type == "Invoice" and not (dr_dec > _ZERO and cr_dec == _ZERO):
        raise ValueError("Invoice transactions must have Debit (Dr) > 0 and Credit (Cr) = 0.")
    if tx_type in ("CreditNote", "Collection") and not (cr_dec > _ZERO and dr_dec == _ZERO):
        raise ValueError(f"{tx_type} transactions must have Credit (Cr) > 0 and Debit (Dr) = 0.")
    return float(dr_dec), float(cr_dec)


class SystemSettingsRepository:
    @staticmethod
    def get(key: str, default: str = "", conn: Optional[sqlite3.Connection] = None) -> str:
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT value FROM system_settings WHERE key = ?", (key,))
            row = cur.fetchone()
            return row["value"] if row else default

    @staticmethod
    def set(key: str, value: str):
        now_iso = datetime.datetime.now().isoformat()
        with get_db() as conn:
            conn.execute(
                "INSERT OR REPLACE INTO system_settings (key, value, updated_at) VALUES (?, ?, ?)",
                (key, str(value), now_iso)
            )

    @staticmethod
    def get_brand_info() -> Dict[str, str]:
        return {
            "brand_title": SystemSettingsRepository.get("brand_title", "Billing Desk") or "Billing Desk",
            "brand_subtitle": SystemSettingsRepository.get("brand_subtitle", "Client Accounts & Statements | 客户账务台"),
        }

    @staticmethod
    def set_brand_info(title: str, subtitle: str):
        clean_t = title.strip() or "Billing Desk"
        clean_s = subtitle.strip()
        SystemSettingsRepository.set("brand_title", clean_t)
        SystemSettingsRepository.set("brand_subtitle", clean_s)

    @staticmethod
    def get_general_settings() -> Dict[str, Any]:
        brand = SystemSettingsRepository.get_brand_info()
        return {
            "accounting_year_override": ClockGuardian.get_accounting_year_override() or "",
            "tx_delete_mode": SystemSettingsRepository.get("tx_delete_mode", "soft_void"),
            **brand,
        }


class CompanyRepository:
    @staticmethod
    def get_all(include_inactive: bool = False) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            if include_inactive:
                cur.execute("SELECT * FROM companies ORDER BY code ASC")
            else:
                cur.execute("SELECT * FROM companies WHERE is_active = 1 ORDER BY code ASC")
            return [dict(r) for r in cur.fetchall()]

    @staticmethod
    def get_map(include_inactive: bool = True) -> Dict[str, Dict[str, Any]]:
        rows = CompanyRepository.get_all(include_inactive=include_inactive)
        if not rows:
            return dict(DEFAULT_COMPANIES)
        return {r["code"].upper(): r for r in rows}

    @staticmethod
    def save_company(code: str, name: str, reg_no: str = "", address: str = "",
                     phone: str = "", email: str = "", is_active: int = 1) -> Dict[str, Any]:
        c_code = code.strip().upper()
        if not c_code or not name.strip():
            raise ValueError("Company Code and Name are required.")
        with get_db() as conn:
            conn.execute("""
                INSERT INTO companies (code, name, reg_no, address, phone, email, is_active)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(code) DO UPDATE SET
                    name = excluded.name, reg_no = excluded.reg_no, address = excluded.address,
                    phone = excluded.phone, email = excluded.email, is_active = excluded.is_active
            """, (c_code, name.strip(), reg_no.strip(), address.strip(), phone.strip(), email.strip(), int(bool(is_active))))
        return {"code": c_code}


class BankRepository:
    @staticmethod
    def get_all(include_inactive: bool = False) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            if include_inactive:
                cur.execute("SELECT * FROM bank_accounts ORDER BY id ASC")
            else:
                cur.execute("SELECT * FROM bank_accounts WHERE is_active = 1 ORDER BY id ASC")
            return [dict(r) for r in cur.fetchall()]

    @staticmethod
    def save_bank(bank_id: Optional[int], firm_code: str, bank_name: str, account_no: str,
                  account_name: str = "", label: str = "", is_active: int = 1) -> Dict[str, Any]:
        f_code = (firm_code or "ALL").strip().upper()
        b_name = bank_name.strip()
        acc_no = (account_no or "-").strip()
        if not b_name:
            raise ValueError("Bank Name is required.")
        lbl = label.strip() or (f"{f_code} - {b_name[:8].strip()} {acc_no}".strip() if acc_no != "-" else b_name.upper())
        acc_holder = account_name.strip() or CompanyRepository.get_map().get(f_code, {}).get("name", b_name)

        with get_db() as conn:
            cur = conn.cursor()
            if bank_id:
                cur.execute("""
                    UPDATE bank_accounts
                    SET firm_code = ?, bank_name = ?, account_no = ?, account_name = ?, label = ?, is_active = ?
                    WHERE id = ?
                """, (f_code, b_name, acc_no, acc_holder, lbl, int(bool(is_active)), int(bank_id)))
                return {"id": int(bank_id), "label": lbl}
            else:
                cur.execute("""
                    INSERT INTO bank_accounts (firm_code, bank_name, account_no, account_name, label, is_active)
                    VALUES (?, ?, ?, ?, ?, ?)
                    ON CONFLICT(label) DO UPDATE SET
                        firm_code = excluded.firm_code, bank_name = excluded.bank_name,
                        account_no = excluded.account_no, account_name = excluded.account_name,
                        is_active = excluded.is_active
                """, (f_code, b_name, acc_no, acc_holder, lbl, int(bool(is_active))))
                return {"id": cur.lastrowid, "label": lbl}

    @staticmethod
    def delete_bank(bank_id: int):
        with get_db() as conn:
            conn.execute("DELETE FROM bank_accounts WHERE id = ?", (int(bank_id),))


class ClientCustomColumnRepository:
    """Manages user-defined extra columns on Client Master (e.g. FYE, Staff PIC, Tax File No)."""

    @staticmethod
    def get_all(include_inactive: bool = False) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            if include_inactive:
                cur.execute("SELECT * FROM client_custom_columns ORDER BY sort_order ASC, id ASC")
            else:
                cur.execute("SELECT * FROM client_custom_columns WHERE is_active = 1 ORDER BY sort_order ASC, id ASC")
            return [dict(r) for r in cur.fetchall()]

    @staticmethod
    def save_column(col_id: Optional[int], col_label: str, placeholder: str = "",
                    show_in_table: bool = True, is_active: bool = True,
                    conn: Optional[sqlite3.Connection] = None) -> Dict[str, Any]:
        lbl = col_label.strip()
        if not lbl:
            raise ValueError("Column Label is required.")
        RESERVED = {"CLIENT CODE", "COMPANY NAME", "CO. NO. (NEW)", "REG NO", "ATTN", "ADDRESS", "PHONE", "EMAIL", "NET BALANCE (RM)"}
        if lbl.upper() in RESERVED:
            raise ValueError(f"'{lbl}' is already a built-in Client Master column.")

        now_iso = datetime.datetime.now().isoformat()
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            if col_id:
                cur.execute("""
                    UPDATE client_custom_columns
                    SET col_label = ?, placeholder = ?, show_in_table = ?, is_active = ?
                    WHERE id = ?
                """, (lbl, placeholder.strip(), int(bool(show_in_table)), int(bool(is_active)), int(col_id)))
                cur.execute("SELECT col_key FROM client_custom_columns WHERE id = ?", (int(col_id),))
                row = cur.fetchone()
                return {"id": int(col_id), "col_key": row["col_key"] if row else "", "col_label": lbl}
            else:
                base_key = re.sub(r"[^a-z0-9_]", "_", lbl.lower()).strip("_") or "custom_col"
                col_key = base_key
                suffix = 2
                while True:
                    cur.execute("SELECT id FROM client_custom_columns WHERE col_key = ?", (col_key,))
                    if not cur.fetchone():
                        break
                    col_key = f"{base_key}_{suffix}"
                    suffix += 1
                cur.execute("""
                    INSERT INTO client_custom_columns (col_key, col_label, placeholder, show_in_table, sort_order, is_active, created_at)
                    VALUES (?, ?, ?, ?, 50, ?, ?)
                """, (col_key, lbl, placeholder.strip(), int(bool(show_in_table)), int(bool(is_active)), now_iso))
                return {"id": cur.lastrowid, "col_key": col_key, "col_label": lbl}

    @staticmethod
    def delete_column(col_id: int):
        with get_db() as conn:
            conn.execute("DELETE FROM client_custom_columns WHERE id = ?", (int(col_id),))


class UserRepository:
    @staticmethod
    def get_all() -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT id, username, staff_id, display_name, role, is_admin, is_active, allowed_services, permissions_json, preferences_json, created_at
                FROM users
                ORDER BY is_admin DESC, id ASC
            """)
            out = []
            for r in cur.fetchall():
                d = dict(r)
                d["is_admin"] = bool(d["is_admin"])
                d["is_active"] = bool(d["is_active"])
                d["permissions"] = normalize_permissions_dict(d.get("permissions_json"), d["is_admin"])
                d["preferences"] = parse_user_preferences(d.get("preferences_json"))
                if d["is_admin"]:
                    d["allowed_services"] = "ALL"
                d.pop("permissions_json", None)
                d.pop("preferences_json", None)
                out.append(d)
            return out

    @staticmethod
    def get_login_roster() -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT username, staff_id, display_name, is_admin FROM users WHERE is_active = 1 ORDER BY is_admin DESC, id ASC")
            return [
                {
                    "username": r["username"],
                    "staff_id": r["staff_id"] or "",
                    "display_name": r["display_name"],
                    "is_admin": bool(r["is_admin"]),
                }
                for r in cur.fetchall()
            ]

    @staticmethod
    def update_personal_preferences(username: str, action: str = "save",
                                    font_scale: str = "100", density: str = "comfortable",
                                    theme: str = "clean", slot: Optional[int] = None,
                                    slot_label: str = "") -> Dict[str, Any]:
        """Allows ANY logged-in employee to adjust text size, row spacing, eye-care theme, and personal Slots 1/2/3."""
        u_clean = username.strip().lower()
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT id, preferences_json FROM users WHERE LOWER(username) = ?", (u_clean,))
            row = cur.fetchone()
            if not row:
                raise ValueError("User not found.")
            prefs = parse_user_preferences(row["preferences_json"])

            if action == "restore_default":
                slots_keep = prefs.get("slots", {})
                prefs = json.loads(json.dumps(DEFAULT_USER_PREFERENCES))
                prefs["slots"] = slots_keep
            elif action == "save_slot" and slot in (1, 2, 3):
                if str(font_scale) in ("92", "100", "112", "125"):
                    prefs["font_scale"] = str(font_scale)
                if density in ("compact", "comfortable"):
                    prefs["density"] = density
                if theme in ("clean", "warm", "contrast"):
                    prefs["theme"] = theme
                prefs.setdefault("slots", {})[str(slot)] = {
                    "label": slot_label.strip() or f"My Display {slot}",
                    "font_scale": prefs["font_scale"],
                    "density": prefs["density"],
                    "theme": prefs["theme"],
                    "saved_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
                }
            elif action == "load_slot" and slot in (1, 2, 3):
                saved = prefs.get("slots", {}).get(str(slot))
                if not saved:
                    raise ValueError(f"Personal Slot {slot} is empty.")
                prefs["font_scale"] = saved.get("font_scale", "100")
                prefs["density"] = saved.get("density", "comfortable")
                prefs["theme"] = saved.get("theme", "clean")
            else:
                if str(font_scale) in ("92", "100", "112", "125"):
                    prefs["font_scale"] = str(font_scale)
                if density in ("compact", "comfortable"):
                    prefs["density"] = density
                if theme in ("clean", "warm", "contrast"):
                    prefs["theme"] = theme

            cur.execute("UPDATE users SET preferences_json = ? WHERE id = ?", (json.dumps(prefs), row["id"]))
            return prefs

    @staticmethod
    def save_user(user_id: Optional[int], username: str, display_name: str,
                  staff_id: str = "", is_admin: bool = False, is_active: bool = True,
                  allowed_services: str = "", permissions: Optional[Dict[str, Any]] = None,
                  new_pin: Optional[str] = None) -> Dict[str, Any]:
        uname = re.sub(r"[^a-zA-Z0-9_.-]", "", username.strip().lower())
        if not uname:
            raise ValueError("Valid username is required.")
        dname = display_name.strip() or uname
        sid = staff_id.strip().upper()
        now_iso = datetime.datetime.now().isoformat()

        normalized = normalize_permissions_dict(permissions or {}, is_admin=is_admin)
        # Store only canonical granular keys in DB
        perms_to_store = {k: bool(normalized.get(k, False)) for k in DEFAULT_STAFF_PERMISSIONS}

        if is_admin:
            role = "admin"
            srv_clean = "ALL"
        else:
            any_write = any(perms_to_store.get(k) for k in ("clients_add", "clients_edit", "clients_import", "tx_add", "tx_edit_own", "tx_edit_any", "tx_import"))
            role = "staff" if any_write else "viewer"
            if str(allowed_services).strip().upper() == "ALL":
                srv_clean = "ALL"
            else:
                parts = [p.strip().upper() for p in str(allowed_services or "").split(",") if p.strip()]
                srv_clean = ",".join(dict.fromkeys(parts))

        perms_json = json.dumps(perms_to_store)

        with get_db() as conn:
            cur = conn.cursor()
            if user_id:
                cur.execute("SELECT * FROM users WHERE id = ?", (int(user_id),))
                existing = cur.fetchone()
                if not existing:
                    raise ValueError("User account not found.")

                if existing["is_admin"] and (not is_admin or not is_active):
                    cur.execute("SELECT COUNT(*) FROM users WHERE is_admin = 1 AND is_active = 1 AND id != ?", (int(user_id),))
                    if cur.fetchone()[0] == 0:
                        raise ValueError("Cannot disable or demote the last active Administrator.")

                cur.execute("SELECT id FROM users WHERE LOWER(username) = ? AND id != ?", (uname, int(user_id)))
                if cur.fetchone():
                    raise ValueError(f"Username '{uname}' is already taken.")
                if sid:
                    cur.execute("SELECT id FROM users WHERE LOWER(staff_id) = ? AND id != ?", (sid.lower(), int(user_id)))
                    if cur.fetchone():
                        raise ValueError(f"Staff ID '{sid}' is already assigned.")

                old_uname = existing["username"].lower()
                cur.execute("""
                    UPDATE users
                    SET username = ?, staff_id = ?, display_name = ?, role = ?, is_admin = ?,
                        is_active = ?, allowed_services = ?, permissions_json = ?
                    WHERE id = ?
                """, (uname, sid, dname, role, int(bool(is_admin)), int(bool(is_active)), srv_clean, perms_json, int(user_id)))

                if old_uname != uname:
                    cur.execute("UPDATE sessions SET username = ? WHERE LOWER(username) = ?", (uname, old_uname))
                if not is_active:
                    cur.execute("DELETE FROM sessions WHERE LOWER(username) = ?", (uname,))

                if new_pin and new_pin.strip():
                    pin_clean = new_pin.strip()
                    min_pin = 8 if is_admin else 4
                    if len(pin_clean) < min_pin:
                        raise ValueError(f"Security PIN must be at least {min_pin} characters.")
                    phash, psalt = hash_password(pin_clean)
                    cur.execute("UPDATE users SET password_hash = ?, salt = ? WHERE id = ?", (phash, psalt, int(user_id)))
                    cur.execute("DELETE FROM sessions WHERE LOWER(username) = ? OR LOWER(username) = ?", (uname, old_uname))

                return {"id": int(user_id), "username": uname, "action": "updated"}
            else:
                pin_val = (new_pin or "").strip()
                min_pin = 8 if is_admin else 4
                if len(pin_val) < min_pin:
                    raise ValueError(f"Initial Security PIN (min. {min_pin} chars) is required.")
                cur.execute("SELECT id FROM users WHERE LOWER(username) = ?", (uname,))
                if cur.fetchone():
                    raise ValueError(f"Username '{uname}' already exists.")
                if sid:
                    cur.execute("SELECT id FROM users WHERE LOWER(staff_id) = ?", (sid.lower(),))
                    if cur.fetchone():
                        raise ValueError(f"Staff ID '{sid}' is already assigned.")

                phash, psalt = hash_password(pin_val)
                cur.execute("""
                    INSERT INTO users (username, staff_id, display_name, password_hash, salt, role, is_admin, is_active, allowed_services, permissions_json, preferences_json, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (uname, sid, dname, phash, psalt, role, int(bool(is_admin)), int(bool(is_active)), srv_clean, perms_json, json.dumps(DEFAULT_USER_PREFERENCES), now_iso))
                return {"id": cur.lastrowid, "username": uname, "action": "created"}

    @staticmethod
    def delete_user(user_id: int):
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM users WHERE id = ?", (int(user_id),))
            u = cur.fetchone()
            if not u:
                raise ValueError("User not found.")
            if u["is_admin"]:
                cur.execute("SELECT COUNT(*) FROM users WHERE is_admin = 1 AND is_active = 1 AND id != ?", (int(user_id),))
                if cur.fetchone()[0] == 0:
                    raise ValueError("Cannot delete the last active Administrator.")
            cur.execute("DELETE FROM sessions WHERE LOWER(username) = ?", (u["username"].lower(),))
            cur.execute("DELETE FROM users WHERE id = ?", (int(user_id),))


def _unpack_client_row(row) -> Dict[str, Any]:
    d = dict(row)
    raw_cf = d.get("custom_fields_json") or "{}"
    try:
        cf = json.loads(raw_cf) if isinstance(raw_cf, str) else raw_cf
        d["custom_fields"] = cf if isinstance(cf, dict) else {}
    except Exception:
        d["custom_fields"] = {}
    return d


class ClientRepository:
    @staticmethod
    def get_count() -> int:
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM clients WHERE is_active = 1")
            row = cur.fetchone()
            return row[0] if row else 0

    @staticmethod
    def get_all(search: Optional[str] = None, limit: Optional[int] = 2000, include_inactive: bool = False,
                allowed_services: Optional[List[str]] = None) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            active_clause = "1=1" if include_inactive else "c.is_active = 1"
            limit_sql = " LIMIT ?" if (limit is not None and int(limit) > 0) else ""

            tx_scope_sql = "COALESCE(t.is_voided, 0) = 0"
            tx_scope_params: List[Any] = []
            if allowed_services is not None and "ALL" not in allowed_services:
                if len(allowed_services) == 0:
                    tx_scope_sql = "0=1"
                else:
                    placeholders = ",".join(["?"] * len(allowed_services))
                    tx_scope_sql = f"COALESCE(t.is_voided, 0) = 0 AND UPPER(t.service_code) IN ({placeholders})"
                    tx_scope_params = [s.upper() for s in allowed_services]

            # Repeats once for each CASE expression (total_dr, total_cr, balance dr, balance cr, tx_count)
            case_params = tx_scope_params * 5

            if search:
                pattern = f"%{search.strip()}%"
                params: List[Any] = case_params + [pattern, pattern, pattern, pattern, pattern]
                if limit_sql:
                    params.append(int(limit))
                cur.execute(f"""
                    SELECT c.*, 
                           COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.dr ELSE 0 END), 0.0) as total_dr,
                           COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.cr ELSE 0 END), 0.0) as total_cr,
                           (COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.dr ELSE 0 END), 0.0) -
                            COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.cr ELSE 0 END), 0.0)) as current_balance,
                           SUM(CASE WHEN {tx_scope_sql} AND t.id IS NOT NULL THEN 1 ELSE 0 END) as tx_count
                    FROM clients c
                    LEFT JOIN transactions t ON c.id = t.client_id
                    WHERE {active_clause}
                      AND (c.client_code LIKE ? OR c.company_name LIKE ? OR c.co_new LIKE ? OR c.attn LIKE ? OR c.custom_fields_json LIKE ?)
                    GROUP BY c.id
                    ORDER BY c.client_code ASC{limit_sql}
                """, params)
            else:
                params = case_params + ([int(limit)] if limit_sql else [])
                cur.execute(f"""
                    SELECT c.*, 
                           COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.dr ELSE 0 END), 0.0) as total_dr,
                           COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.cr ELSE 0 END), 0.0) as total_cr,
                           (COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.dr ELSE 0 END), 0.0) -
                            COALESCE(SUM(CASE WHEN {tx_scope_sql} THEN t.cr ELSE 0 END), 0.0)) as current_balance,
                           SUM(CASE WHEN {tx_scope_sql} AND t.id IS NOT NULL THEN 1 ELSE 0 END) as tx_count
                    FROM clients c
                    LEFT JOIN transactions t ON c.id = t.client_id
                    WHERE {active_clause}
                    GROUP BY c.id
                    ORDER BY c.client_code ASC{limit_sql}
                """, params)
            return [_unpack_client_row(row) for row in cur.fetchall()]

    @staticmethod
    def get_by_code(code: str, include_inactive: bool = False,
                    conn: Optional[sqlite3.Connection] = None) -> Optional[Dict[str, Any]]:
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            q = "SELECT * FROM clients WHERE UPPER(client_code) = UPPER(?)"
            if not include_inactive:
                q += " AND is_active = 1"
            cur.execute(q, (code.strip(),))
            row = cur.fetchone()
            return _unpack_client_row(row) if row else None

    @staticmethod
    def get_by_name(name: str, include_inactive: bool = False,
                    conn: Optional[sqlite3.Connection] = None) -> Optional[Dict[str, Any]]:
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            q = "SELECT * FROM clients WHERE UPPER(company_name) = UPPER(?)"
            if not include_inactive:
                q += " AND is_active = 1"
            cur.execute(q, (name.strip(),))
            row = cur.fetchone()
            return _unpack_client_row(row) if row else None

    @staticmethod
    def check_duplicate_or_similar(name: str, co_new: str = "", ignore_code: str = "") -> List[str]:
        warnings = []
        name_clean = name.strip().upper()
        norm_name = re.sub(r"[^A-Z0-9]", "", re.sub(r"\b(SDN|BHD|BERHAD|PLT|ENTERPRISE|TRADING|SERVICES|CO)\b", "", name_clean))
        reg_clean = re.sub(r"[^A-Z0-9]", "", str(co_new or "").upper())

        clients = ClientRepository.get_all(limit=5000)
        for c in clients:
            if ignore_code and c["client_code"].upper() == ignore_code.upper():
                continue
            ex_name = c["company_name"].upper()
            ex_reg = re.sub(r"[^A-Z0-9]", "", str(c.get("co_new") or "").upper())

            if reg_clean and len(reg_clean) >= 6 and reg_clean == ex_reg:
                warnings.append(f"Identical SSM Reg No ({c.get('co_new')}): {c['client_code']} — {c['company_name']}")
                continue
            if name_clean == ex_name:
                warnings.append(f"Exact Same Name: {c['client_code']} — {c['company_name']}")
                continue
            norm_ex = re.sub(r"[^A-Z0-9]", "", re.sub(r"\b(SDN|BHD|BERHAD|PLT|ENTERPRISE|TRADING|SERVICES|CO)\b", "", ex_name))
            if norm_name and norm_ex and norm_name == norm_ex:
                warnings.append(f"Nearly Identical Name: {c['client_code']} — {c['company_name']}")
            else:
                ratio = difflib.SequenceMatcher(None, name_clean, ex_name).ratio()
                if ratio >= 0.85:
                    warnings.append(f"Similar Name ({int(ratio * 100)}% match): {c['client_code']} — {c['company_name']}")
        return warnings[:5]

    @staticmethod
    def generate_next_code(conn: Optional[sqlite3.Connection] = None) -> str:
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT client_code FROM clients")
            max_num = 100
            for row in cur.fetchall():
                m = re.search(r"(\d+)$", row[0])
                if m:
                    max_num = max(max_num, int(m.group(1)))
            return f"C-{max_num + 1:03d}"

    @classmethod
    def save_or_update(cls, code: Optional[str], name: str, co_new: str = "",
                       attn: str = "", address: str = "", phone: str = "",
                       email: str = "", custom_fields: Optional[Dict[str, Any]] = None,
                       conn: Optional[sqlite3.Connection] = None) -> Dict[str, Any]:
        now_iso = datetime.datetime.now().isoformat()
        name_clean = name.strip()
        if not name_clean:
            raise ValueError("Company Name is required.")

        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            existing = None
            if code and code.strip():
                cur.execute("SELECT * FROM clients WHERE UPPER(client_code) = UPPER(?)", (code.strip(),))
                existing = cur.fetchone()
            if not existing and name_clean:
                cur.execute("SELECT * FROM clients WHERE UPPER(company_name) = UPPER(?)", (name_clean,))
                existing = cur.fetchone()

            if existing:
                c_id = existing["id"]
                c_code = existing["client_code"]
                merged_cf = {}
                try:
                    merged_cf = json.loads(existing["custom_fields_json"] or "{}")
                except Exception:
                    merged_cf = {}
                if isinstance(custom_fields, dict):
                    for k, v in custom_fields.items():
                        merged_cf[str(k)] = str(v or "").strip()

                cur.execute("""
                    UPDATE clients 
                    SET company_name = ?, co_new = ?, attn = ?, address = ?, phone = ?, email = ?,
                        custom_fields_json = ?, is_active = 1, updated_at = ?
                    WHERE id = ?
                """, (name_clean, co_new.strip(), attn.strip(), address.strip(), phone.strip(), email.strip(), json.dumps(merged_cf), now_iso, c_id))
                cur.execute("UPDATE transactions SET company_name = ? WHERE client_id = ?", (name_clean, c_id))
                return {"id": c_id, "code": c_code, "action": "updated"}
            else:
                final_code = code.strip().upper() if code and code.strip() else cls.generate_next_code(conn=db_conn)
                clean_cf = {str(k): str(v or "").strip() for k, v in (custom_fields or {}).items()}
                cur.execute("""
                    INSERT INTO clients (client_code, company_name, co_new, attn, address, phone, email, custom_fields_json, is_active, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?)
                """, (final_code, name_clean, co_new.strip(), attn.strip(), address.strip(), phone.strip(), email.strip(), json.dumps(clean_cf), now_iso, now_iso))
                return {"id": cur.lastrowid, "code": final_code, "action": "created"}

    @staticmethod
    def deactivate_client(code: str, conn: Optional[sqlite3.Connection] = None) -> Dict[str, Any]:
        now_iso = datetime.datetime.now().isoformat()
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT id, client_code FROM clients WHERE UPPER(client_code) = UPPER(?)", (code.strip(),))
            row = cur.fetchone()
            if not row:
                raise ValueError(f"Client '{code}' not found.")
            cur.execute("UPDATE clients SET is_active = 0, updated_at = ? WHERE id = ?", (now_iso, row["id"]))
            return {"code": row["client_code"], "action": "deactivated"}


class TransactionRepository:
    @staticmethod
    def get_by_id(tx_id: int, conn: Optional[sqlite3.Connection] = None) -> Optional[Dict[str, Any]]:
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT * FROM transactions WHERE id = ?", (int(tx_id),))
            row = cur.fetchone()
            return dict(row) if row else None

    @staticmethod
    def get_by_ref(ref_no: str, conn: Optional[sqlite3.Connection] = None) -> Optional[Dict[str, Any]]:
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT * FROM transactions WHERE UPPER(ref_no) = UPPER(?)", (ref_no.strip(),))
            row = cur.fetchone()
            return dict(row) if row else None

    @staticmethod
    def add_transaction(client_code: str, tx_date: str, firm_code: str,
                        service_code: str, tx_type: str, ref_no: str,
                        particular: str = "", dr: float = 0.0, cr: float = 0.0,
                        bank_account: str = "", remark: str = "",
                        source_file: str = "WEB_ENTRY", source_sheet: str = "",
                        source_row: int = 0, created_by: str = "staff",
                        import_batch_id: int = 0, allow_overwrite: bool = False,
                        conn: Optional[sqlite3.Connection] = None) -> int:
        now_iso = datetime.datetime.now().isoformat()
        ref_clean = (ref_no or "").strip()
        if not ref_clean:
            raise ValueError("Reference No is required.")
        if tx_type not in ("Invoice", "CreditNote", "Collection"):
            raise ValueError(f"Invalid transaction type '{tx_type}'.")
        norm_date = parse_date(tx_date).strftime("%Y-%m-%d")
        dr_val, cr_val = _validate_tx_amounts(tx_type, dr, cr)

        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT id, client_code, company_name FROM clients WHERE UPPER(client_code) = UPPER(?)", (client_code.strip(),))
            client_row = cur.fetchone()
            if not client_row:
                raise ValueError(f"Client code '{client_code}' not found in Master Client Directory.")

            client_id = client_row["id"]
            resolved_client_code = client_row["client_code"]
            company_name = client_row["company_name"]
            f_up = (firm_code or "").strip().upper()
            s_up = (service_code or "").strip().upper()

            cur.execute("SELECT code FROM companies WHERE UPPER(code) = ?", (f_up,))
            comp_row = cur.fetchone()
            if not comp_row:
                raise ValueError(f"Unknown company/firm code '{f_up}'. Configure it in Settings first.")
            f_up = comp_row["code"]

            cur.execute("SELECT code, firm_code FROM departments WHERE UPPER(code) = ?", (s_up,))
            dept_row = cur.fetchone()
            if not dept_row:
                raise ValueError(f"Unknown department/service code '{s_up}'. Configure it in Settings first.")
            s_up = dept_row["code"]
            if dept_row["firm_code"] and dept_row["firm_code"].upper() != f_up.upper():
                raise ValueError(
                    f"Firm '{f_up}' does not match department '{s_up}' (configured under firm '{dept_row['firm_code']}')."
                )

            cur.execute("SELECT id FROM transactions WHERE UPPER(ref_no) = UPPER(?)", (ref_clean,))
            existing_tx = cur.fetchone()

            if existing_tx:
                if not allow_overwrite:
                    raise ValueError(f"Duplicate Reference No '{ref_clean}' already exists.")
                cur.execute("""
                    UPDATE transactions SET
                        client_id = ?, client_code = ?, company_name = ?, tx_date = ?,
                        firm_code = ?, service_code = ?, tx_type = ?, particular = ?,
                        dr = ?, cr = ?, bank_account = ?, remark = ?,
                        source_file = ?, source_sheet = ?, source_row = ?,
                        import_batch_id = ?, is_voided = 0, void_reason = '',
                        updated_by = ?, updated_at = ?
                    WHERE id = ?
                """, (
                    client_id, resolved_client_code, company_name, norm_date, f_up,
                    s_up, tx_type, (particular or "").strip(),
                    dr_val, cr_val, (bank_account or "").strip(), (remark or "").strip(),
                    source_file, source_sheet, source_row, int(import_batch_id),
                    created_by, now_iso, existing_tx["id"]
                ))
                return existing_tx["id"]
            else:
                cur.execute("""
                    INSERT INTO transactions (
                        client_id, client_code, company_name, tx_date, firm_code, service_code,
                        tx_type, ref_no, particular, dr, cr, bank_account, remark,
                        source_file, source_sheet, source_row, import_batch_id,
                        is_voided, void_reason, created_by, created_at, updated_by, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, '', ?, ?, '', '')
                """, (
                    client_id, resolved_client_code, company_name, norm_date, f_up,
                    s_up, tx_type, ref_clean, (particular or "").strip(),
                    dr_val, cr_val, (bank_account or "").strip(), (remark or "").strip(),
                    source_file, source_sheet, source_row, int(import_batch_id), created_by, now_iso
                ))
                return cur.lastrowid

    @staticmethod
    def update_transaction(tx_id: int, client_code: str, tx_date: str, firm_code: str,
                           service_code: str, tx_type: str, ref_no: str,
                           particular: str, dr: float, cr: float,
                           bank_account: str, remark: str, updated_by: str,
                           restore_voided: bool = False,
                           conn: Optional[sqlite3.Connection] = None) -> Dict[str, Any]:
        now_iso = datetime.datetime.now().isoformat()
        ref_clean = (ref_no or "").strip()
        if not ref_clean:
            raise ValueError("Reference No is required.")
        if tx_type not in ("Invoice", "CreditNote", "Collection"):
            raise ValueError(f"Invalid transaction type '{tx_type}'.")
        norm_date = parse_date(tx_date).strftime("%Y-%m-%d")
        dr_val, cr_val = _validate_tx_amounts(tx_type, dr, cr)

        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("SELECT * FROM transactions WHERE id = ?", (int(tx_id),))
            if not cur.fetchone():
                raise ValueError("Transaction not found.")

            cur.execute("SELECT id, client_code, company_name FROM clients WHERE UPPER(client_code) = UPPER(?)", (client_code.strip(),))
            c_row = cur.fetchone()
            if not c_row:
                raise ValueError(f"Client '{client_code}' not found.")

            f_up = (firm_code or "").strip().upper()
            s_up = (service_code or "").strip().upper()
            cur.execute("SELECT code FROM companies WHERE UPPER(code) = ?", (f_up,))
            comp_row = cur.fetchone()
            if not comp_row:
                raise ValueError(f"Unknown company/firm code '{f_up}'.")
            cur.execute("SELECT code, firm_code FROM departments WHERE UPPER(code) = ?", (s_up,))
            dept_row = cur.fetchone()
            if not dept_row:
                raise ValueError(f"Unknown department/service code '{s_up}'.")
            if dept_row["firm_code"] and dept_row["firm_code"].upper() != comp_row["code"].upper():
                raise ValueError(
                    f"Firm '{comp_row['code']}' does not match department '{dept_row['code']}' (configured under firm '{dept_row['firm_code']}')."
                )

            cur.execute("SELECT id FROM transactions WHERE UPPER(ref_no) = UPPER(?) AND id != ?", (ref_clean, int(tx_id)))
            if cur.fetchone():
                raise ValueError(f"Reference No '{ref_clean}' is already used by another transaction.")

            void_clause = ", is_voided = 0, void_reason = ''" if restore_voided else ""
            cur.execute(f"""
                UPDATE transactions
                SET client_id = ?, client_code = ?, company_name = ?, tx_date = ?,
                    firm_code = ?, service_code = ?, tx_type = ?, ref_no = ?,
                    particular = ?, dr = ?, cr = ?, bank_account = ?, remark = ?,
                    updated_by = ?, updated_at = ?{void_clause}
                WHERE id = ?
            """, (
                c_row["id"], c_row["client_code"], c_row["company_name"], norm_date,
                comp_row["code"], dept_row["code"], tx_type, ref_clean,
                (particular or "").strip(), dr_val, cr_val,
                (bank_account or "").strip(), (remark or "").strip(), updated_by, now_iso, int(tx_id)
            ))
            return {"id": int(tx_id), "ref_no": ref_clean}

    @staticmethod
    def void_or_delete_transaction(tx_id: int, username: str, reason: str = "", force_hard_delete: bool = False,
                                   conn: Optional[sqlite3.Connection] = None) -> Dict[str, Any]:
        now_iso = datetime.datetime.now().isoformat()
        with _use_conn(conn) as db_conn:
            mode = SystemSettingsRepository.get("tx_delete_mode", "soft_void", conn=db_conn)
            hard = force_hard_delete or (mode == "hard_delete")
            cur = db_conn.cursor()
            cur.execute("SELECT * FROM transactions WHERE id = ?", (int(tx_id),))
            tx = cur.fetchone()
            if not tx:
                raise ValueError("Transaction not found.")
            ref_no = tx["ref_no"]
            if hard:
                cur.execute("DELETE FROM transactions WHERE id = ?", (int(tx_id),))
                return {"id": int(tx_id), "ref_no": ref_no, "mode": "deleted"}
            else:
                cur.execute("""
                    UPDATE transactions
                    SET is_voided = 1, void_reason = ?, updated_by = ?, updated_at = ?
                    WHERE id = ?
                """, (reason.strip() or "Voided via Ledger", username, now_iso, int(tx_id)))
                return {"id": int(tx_id), "ref_no": ref_no, "mode": "voided"}

    @staticmethod
    def restore_voided_transaction(tx_id: int, username: str) -> Dict[str, Any]:
        now_iso = datetime.datetime.now().isoformat()
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT ref_no FROM transactions WHERE id = ?", (int(tx_id),))
            tx = cur.fetchone()
            if not tx:
                raise ValueError("Transaction not found.")
            cur.execute("""
                UPDATE transactions
                SET is_voided = 0, void_reason = '', updated_by = ?, updated_at = ?
                WHERE id = ?
            """, (username, now_iso, int(tx_id)))
            return {"id": int(tx_id), "ref_no": tx["ref_no"], "mode": "restored"}

    @staticmethod
    def get_ledger(search: str = "", service_code: str = "", firm_code: str = "",
                   tx_type: str = "", start_date: str = "", end_date: str = "",
                   created_by: str = "",
                   allowed_services: Optional[List[str]] = None,
                   include_voided: bool = False,
                   limit: Optional[int] = 100, offset: int = 0) -> Tuple[List[Dict[str, Any]], int]:
        with get_db() as conn:
            cur = conn.cursor()
            where_clauses = ["1=1"]
            params: List[Any] = []

            if not include_voided:
                where_clauses.append("COALESCE(is_voided, 0) = 0")

            if allowed_services is not None and "ALL" not in allowed_services:
                if len(allowed_services) == 0:
                    return [], 0
                placeholders = ",".join(["?"] * len(allowed_services))
                where_clauses.append(f"UPPER(service_code) IN ({placeholders})")
                params.extend([s.upper() for s in allowed_services])

            if search:
                pattern = f"%{search.strip()}%"
                where_clauses.append("(client_code LIKE ? OR company_name LIKE ? OR ref_no LIKE ? OR particular LIKE ?)")
                params.extend([pattern, pattern, pattern, pattern])
            if service_code:
                where_clauses.append("UPPER(service_code) = ?")
                params.append(service_code.upper())
            if firm_code:
                where_clauses.append("UPPER(firm_code) = ?")
                params.append(firm_code.upper())
            if tx_type:
                where_clauses.append("tx_type = ?")
                params.append(tx_type)
            if start_date:
                where_clauses.append("tx_date >= ?")
                params.append(start_date)
            if end_date:
                where_clauses.append("tx_date <= ?")
                params.append(end_date)
            if created_by:
                where_clauses.append("LOWER(created_by) = ?")
                params.append(created_by.strip().lower())

            where_str = " AND ".join(where_clauses)
            cur.execute(f"SELECT COUNT(*) FROM transactions WHERE {where_str}", params)
            total_count = cur.fetchone()[0]

            if limit is not None and int(limit) > 0:
                cur.execute(f"""
                    SELECT * FROM transactions 
                    WHERE {where_str}
                    ORDER BY tx_date DESC, id DESC
                    LIMIT ? OFFSET ?
                """, params + [int(limit), int(offset)])
            else:
                cur.execute(f"""
                    SELECT * FROM transactions 
                    WHERE {where_str}
                    ORDER BY tx_date DESC, id DESC
                """, params)
            return [dict(r) for r in cur.fetchall()], total_count

    @staticmethod
    def get_transactions_for_client(client_code: str, as_at_date: Optional[str] = None,
                                    firm_codes: Optional[List[str]] = None,
                                    allowed_services: Optional[List[str]] = None) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            query = "SELECT * FROM transactions WHERE UPPER(client_code) = UPPER(?) AND COALESCE(is_voided, 0) = 0"
            params: List[Any] = [client_code.strip()]
            if as_at_date:
                query += " AND tx_date <= ?"
                params.append(as_at_date)
            if firm_codes:
                placeholders = ",".join(["?"] * len(firm_codes))
                query += f" AND UPPER(firm_code) IN ({placeholders})"
                params.extend([f.upper() for f in firm_codes])
            if allowed_services is not None and "ALL" not in allowed_services:
                if len(allowed_services) == 0:
                    return []
                placeholders = ",".join(["?"] * len(allowed_services))
                query += f" AND UPPER(service_code) IN ({placeholders})"
                params.extend([s.upper() for s in allowed_services])
            query += " ORDER BY tx_date ASC, id ASC"
            cur.execute(query, params)
            return [dict(row) for row in cur.fetchall()]

    @staticmethod
    def get_next_ref_no(service_code: str, tx_type: str, entry_date: Optional[datetime.date] = None) -> str:
        d = parse_date(entry_date) if entry_date is not None else ClockGuardian.get_server_date()
        override_year = ClockGuardian.get_accounting_year_override()
        eff_year = override_year if override_year else d.year
        eff_ym = f"{eff_year:04d}{d.month:02d}"

        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM departments WHERE UPPER(code) = UPPER(?)", (service_code.upper(),))
            dept = cur.fetchone()

            pfx = f"{service_code.upper()}-"
            ref_mode = "YYYYMM_2"
            if dept:
                ref_mode = dept["ref_mode"] or "YYYYMM_2"
                if tx_type == "CreditNote":
                    pfx = dept["ref_prefix_cn"] or f"{service_code.upper()}CN-"
                elif tx_type == "Collection":
                    pfx = dept["ref_prefix_col"] or f"{service_code.upper()}C-"
                else:
                    pfx = dept["ref_prefix_inv"] or f"{service_code.upper()}-"

            pfx_upper = pfx.upper()
            cur.execute("SELECT ref_no FROM transactions WHERE UPPER(ref_no) LIKE ?", (f"{pfx_upper}%",))
            max_serial = 0
            eff_year_str = str(eff_year)
            for r in cur.fetchall():
                ref_str = str(r[0]).strip()
                if not ref_str.upper().startswith(pfx_upper):
                    continue
                tail = ref_str[len(pfx):]
                if not tail.isdigit():
                    continue
                if ref_mode == "YYYYMM_2":
                    if len(tail) >= 8 and tail[:6] == eff_ym:
                        max_serial = max(max_serial, int(tail[6:]))
                else:
                    if len(tail) == 8 and tail[:4] == eff_year_str:
                        max_serial = max(max_serial, int(tail[4:]))

            next_ser = max_serial + 1
            return f"{pfx}{eff_ym}{next_ser:02d}" if ref_mode == "YYYYMM_2" else f"{pfx}{eff_year}{next_ser:04d}"

    @staticmethod
    def get_dashboard_summary(allowed_services: Optional[List[str]] = None) -> Dict[str, Any]:
        as_at = ClockGuardian.get_server_date()
        as_at_str = as_at.strftime("%Y-%m-%d")
        scope_sql = "COALESCE(is_voided, 0) = 0 AND tx_date <= ?"
        scope_params: List[Any] = [as_at_str]
        if allowed_services is not None and "ALL" not in allowed_services:
            if len(allowed_services) == 0:
                scope_sql = "0=1"
                scope_params = []
            else:
                placeholders = ",".join(["?"] * len(allowed_services))
                scope_sql = f"COALESCE(is_voided, 0) = 0 AND tx_date <= ? AND UPPER(service_code) IN ({placeholders})"
                scope_params = [as_at_str] + [s.upper() for s in allowed_services]

        with get_db() as conn:
            cur = conn.cursor()
            cur.execute(f"""
                SELECT firm_code, SUM(dr) as total_dr, SUM(cr) as total_cr, (SUM(dr) - SUM(cr)) as balance
                FROM transactions WHERE {scope_sql} GROUP BY firm_code
            """, scope_params)
            firm_stats = {r["firm_code"]: dict(r) for r in cur.fetchall()}

            cur.execute(f"SELECT COUNT(*) as tx_count, SUM(dr) as total_dr, SUM(cr) as total_cr FROM transactions WHERE {scope_sql}", scope_params)
            grand = dict(cur.fetchone())
            grand_balance = round((grand["total_dr"] or 0.0) - (grand["total_cr"] or 0.0), 2)

            cur.execute("SELECT COUNT(*) FROM clients WHERE is_active = 1")
            client_count = cur.fetchone()[0]

            cur.execute(f"""
                SELECT client_code, company_name, (SUM(dr) - SUM(cr)) as outstanding
                FROM transactions WHERE {scope_sql}
                GROUP BY client_code, company_name HAVING outstanding > 0.01
                ORDER BY outstanding DESC LIMIT 5
            """, scope_params)
            top_debtors = [dict(r) for r in cur.fetchall()]

            # Single query instead of N+1 connections per client (consistent as_at_str cutoff)
            cur.execute(f"""
                SELECT * FROM transactions
                WHERE {scope_sql}
                ORDER BY client_code ASC, tx_date ASC, id ASC
            """, scope_params)
            txs_by_client: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
            for row in cur.fetchall():
                d_row = dict(row)
                txs_by_client[d_row["client_code"].upper()].append(d_row)

            total_buckets = {"current": _ZERO, "days_30": _ZERO, "days_60": _ZERO, "days_90": _ZERO, "total": _ZERO}
            for client_txs in txs_by_client.values():
                res = calculate_fifo_aging(client_txs, as_at)
                for k in total_buckets:
                    total_buckets[k] += Decimal(str(res["buckets"][k]))

            buckets_out = {k: float(v.quantize(_PENNY, rounding=ROUND_HALF_UP)) for k, v in total_buckets.items()}

            return {
                "client_count": client_count,
                "tx_count": grand["tx_count"] or 0,
                "grand_dr": round(grand["total_dr"] or 0.0, 2),
                "grand_cr": round(grand["total_cr"] or 0.0, 2),
                "grand_balance": grand_balance,
                "firm_stats": firm_stats,
                "top_debtors": top_debtors,
                "aging_buckets": buckets_out,
            }


class ImportBatchRepository:
    """Tracks every confirmed Excel Upload Batch and enables 1-Click Rollback/Undo."""

    @staticmethod
    def create_batch(batch_type: str, filename: str, username: str,
                     added_count: int, edited_count: int, deleted_count: int,
                     undo_payload: Dict[str, Any],
                     conn: Optional[sqlite3.Connection] = None) -> int:
        now_iso = datetime.datetime.now().isoformat()
        with _use_conn(conn) as db_conn:
            cur = db_conn.cursor()
            cur.execute("""
                INSERT INTO import_batches (batch_type, filename, username, created_at, added_count, edited_count, deleted_count, undo_payload_json, is_undone)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0)
            """, (batch_type, filename, username, now_iso, added_count, edited_count, deleted_count, json.dumps(undo_payload)))
            return cur.lastrowid

    @staticmethod
    def update_undo_payload(batch_id: int, undo_payload: Dict[str, Any]):
        with get_db() as conn:
            conn.execute("UPDATE import_batches SET undo_payload_json = ? WHERE id = ?", (json.dumps(undo_payload), int(batch_id)))

    @staticmethod
    def get_recent(limit: int = 20) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("""
                SELECT id, batch_type, filename, username, created_at, added_count, edited_count, deleted_count, is_undone, undone_by, undone_at
                FROM import_batches ORDER BY id DESC LIMIT ?
            """, (limit,))
            return [dict(r) for r in cur.fetchall()]

    @staticmethod
    def undo_batch(batch_id: int, username: str) -> Dict[str, Any]:
        now_iso = datetime.datetime.now().isoformat()
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM import_batches WHERE id = ?", (int(batch_id),))
            b = cur.fetchone()
            if not b:
                raise ValueError("Import batch not found.")
            if b["is_undone"]:
                raise ValueError("This import batch was already undone.")

            payload = json.loads(b["undo_payload_json"] or "{}")
            b_type = b["batch_type"]
            preserved_clients: List[int] = []
            restored_missing_rows = 0
            warnings: List[str] = []

            if b_type == "CLIENTS":
                for cid in payload.get("added_ids", []):
                    cid_int = int(cid)
                    cur.execute("SELECT COUNT(*) FROM transactions WHERE client_id = ?", (cid_int,))
                    tx_cnt = cur.fetchone()[0]
                    if tx_cnt > 0:
                        # Never delete a client that has financial transactions; deactivate instead
                        cur.execute("UPDATE clients SET is_active = 0, updated_at = ? WHERE id = ?", (now_iso, cid_int))
                        preserved_clients.append(cid_int)
                        warnings.append(f"Client ID #{cid_int} has {tx_cnt} transaction(s); deactivated instead of deleted.")
                    else:
                        cur.execute("DELETE FROM clients WHERE id = ?", (cid_int,))
                for snap in payload.get("previous_rows", []):
                    cur.execute("""
                        UPDATE clients SET company_name = ?, co_new = ?, attn = ?, address = ?, phone = ?, email = ?,
                            custom_fields_json = ?, is_active = ?, updated_at = ?
                        WHERE id = ?
                    """, (
                        snap["company_name"], snap.get("co_new", ""), snap.get("attn", ""),
                        snap.get("address", ""), snap.get("phone", ""), snap.get("email", ""),
                        snap.get("custom_fields_json", "{}"), int(snap.get("is_active", 1)), now_iso, int(snap["id"])
                    ))
                    cur.execute("UPDATE transactions SET company_name = ? WHERE client_id = ?", (snap["company_name"], int(snap["id"])))
            elif b_type == "BILLING":
                for tid in payload.get("added_ids", []):
                    tid_int = int(tid)
                    cur.execute("SELECT ref_no, updated_at, updated_by FROM transactions WHERE id = ?", (tid_int,))
                    t_row = cur.fetchone()
                    if not t_row:
                        continue
                    if t_row["updated_at"]:
                        warnings.append(
                            f"Skipped deleting imported transaction #{tid_int} ({t_row['ref_no']}): manually modified afterward by '{t_row['updated_by']}'."
                        )
                        continue
                    cur.execute("DELETE FROM transactions WHERE id = ?", (tid_int,))
                for snap in payload.get("previous_rows", []):
                    snap_id = int(snap["id"])
                    cur.execute("SELECT id FROM transactions WHERE id = ?", (snap_id,))
                    if cur.fetchone():
                        cur.execute("""
                            UPDATE transactions SET client_id = ?, client_code = ?, company_name = ?, tx_date = ?,
                                firm_code = ?, service_code = ?, tx_type = ?, ref_no = ?, particular = ?,
                                dr = ?, cr = ?, bank_account = ?, remark = ?, is_voided = ?, void_reason = ?,
                                updated_by = ?, updated_at = ?
                            WHERE id = ?
                        """, (
                            snap["client_id"], snap["client_code"], snap["company_name"], snap["tx_date"],
                            snap["firm_code"], snap["service_code"], snap["tx_type"], snap["ref_no"],
                            snap.get("particular", ""), float(snap.get("dr") or 0), float(snap.get("cr") or 0),
                            snap.get("bank_account", ""), snap.get("remark", ""),
                            int(snap.get("is_voided", 0)), snap.get("void_reason", ""),
                            username, now_iso, snap_id
                        ))
                    else:
                        # Row was hard-deleted after batch creation: safely re-insert if FKs and ref_no allow
                        cur.execute("SELECT id FROM clients WHERE id = ?", (int(snap["client_id"]),))
                        has_client = cur.fetchone() is not None
                        cur.execute("SELECT code FROM companies WHERE code = ?", (snap["firm_code"],))
                        has_firm = cur.fetchone() is not None
                        cur.execute("SELECT code FROM departments WHERE code = ?", (snap["service_code"],))
                        has_dept = cur.fetchone() is not None
                        cur.execute("SELECT id FROM transactions WHERE UPPER(ref_no) = UPPER(?)", (snap["ref_no"],))
                        ref_conflict = cur.fetchone() is not None

                        if has_client and has_firm and has_dept and not ref_conflict:
                            cur.execute("""
                                INSERT INTO transactions (
                                    id, client_id, client_code, company_name, tx_date, firm_code, service_code,
                                    tx_type, ref_no, particular, dr, cr, bank_account, remark,
                                    source_file, source_sheet, source_row, import_batch_id,
                                    is_voided, void_reason, created_by, created_at, updated_by, updated_at
                                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """, (
                                snap_id, snap["client_id"], snap["client_code"], snap["company_name"], snap["tx_date"],
                                snap["firm_code"], snap["service_code"], snap["tx_type"], snap["ref_no"],
                                snap.get("particular", ""), float(snap.get("dr") or 0), float(snap.get("cr") or 0),
                                snap.get("bank_account", ""), snap.get("remark", ""),
                                snap.get("source_file", ""), snap.get("source_sheet", ""), int(snap.get("source_row") or 0),
                                int(snap.get("import_batch_id") or 0), int(snap.get("is_voided", 0)),
                                snap.get("void_reason", ""), snap.get("created_by", username),
                                snap.get("created_at") or now_iso, username, now_iso
                            ))
                            restored_missing_rows += 1
                        else:
                            warnings.append(
                                f"Skipped restoring hard-deleted transaction #{snap_id} ({snap.get('ref_no', '')}): missing reference or conflicting ref_no."
                            )

            cur.execute("UPDATE import_batches SET is_undone = 1, undone_by = ?, undone_at = ? WHERE id = ?", (username, now_iso, int(batch_id)))
            return {
                "batch_id": int(batch_id),
                "batch_type": b_type,
                "filename": b["filename"],
                "preserved_clients": preserved_clients,
                "restored_missing_rows": restored_missing_rows,
                "warnings": warnings,
            }


class ReportRepository:
    @staticmethod
    def get_full_aged_debtors_report(as_at_date: Optional[str] = None,
                                     allowed_services: Optional[List[str]] = None) -> List[Dict[str, Any]]:
        as_at = parse_date(as_at_date) if as_at_date else ClockGuardian.get_server_date()
        as_at_str = as_at.strftime("%Y-%m-%d")
        if allowed_services is not None and "ALL" not in allowed_services and len(allowed_services) == 0:
            return []

        txs_by_client: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT id, client_code, company_name, co_new, attn, is_active FROM clients ORDER BY client_code ASC")
            clients = [dict(r) for r in cur.fetchall()]

            query = """
                SELECT * FROM transactions
                WHERE COALESCE(is_voided, 0) = 0 AND tx_date <= ?
            """
            params: List[Any] = [as_at_str]
            if allowed_services is not None and "ALL" not in allowed_services:
                placeholders = ",".join(["?"] * len(allowed_services))
                query += f" AND UPPER(service_code) IN ({placeholders})"
                params.extend([s.upper() for s in allowed_services])
            query += " ORDER BY client_code ASC, tx_date ASC, id ASC"
            cur.execute(query, params)
            for row in cur.fetchall():
                d_row = dict(row)
                txs_by_client[d_row["client_code"].upper()].append(d_row)

        report_rows = []
        for c in clients:
            txs = txs_by_client.get(c["client_code"].upper(), [])
            if not txs:
                continue
            fifo = calculate_fifo_aging(txs, as_at)
            b = fifo["buckets"]
            net_bal = fifo["net_balance"]
            if abs(Decimal(str(net_bal))) >= _PENNY or Decimal(str(b["total"])) >= _PENNY:
                report_rows.append({
                    "client_code": c["client_code"],
                    "company_name": c["company_name"],
                    "co_new": c.get("co_new") or "",
                    "attn": c.get("attn") or "",
                    "is_active": bool(c.get("is_active", 1)),
                    "current": b["current"],
                    "days_30": b["days_30"],
                    "days_60": b["days_60"],
                    "days_90": b["days_90"],
                    "on_account_credit": fifo["on_account_credit"],
                    "total_dr": fifo["total_dr"],
                    "total_cr": fifo["total_cr"],
                    "net_balance": net_bal,
                })
        report_rows.sort(key=lambda x: x["net_balance"], reverse=True)
        return report_rows

    @staticmethod
    def get_bank_reconciliation_report(start_date: str = "", end_date: str = "",
                                       allowed_services: Optional[List[str]] = None) -> List[Dict[str, Any]]:
        if allowed_services is not None and "ALL" not in allowed_services and len(allowed_services) == 0:
            return []
        with get_db() as conn:
            cur = conn.cursor()
            query = """
                SELECT COALESCE(NULLIF(bank_account, ''), 'UNSPECIFIED') as bank_account,
                       firm_code, COUNT(id) as count, SUM(cr) as total_collected
                FROM transactions
                WHERE tx_type = 'Collection' AND COALESCE(is_voided, 0) = 0
            """
            params: List[Any] = []
            if allowed_services is not None and "ALL" not in allowed_services:
                placeholders = ",".join(["?"] * len(allowed_services))
                query += f" AND UPPER(service_code) IN ({placeholders})"
                params.extend([s.upper() for s in allowed_services])
            if start_date:
                query += " AND tx_date >= ?"
                params.append(start_date)
            if end_date:
                query += " AND tx_date <= ?"
                params.append(end_date)
            query += " GROUP BY bank_account, firm_code ORDER BY total_collected DESC"
            cur.execute(query, params)
            return [dict(r) for r in cur.fetchall()]


class DepartmentRepository:
    @staticmethod
    def get_all(include_inactive: bool = False) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            if include_inactive:
                cur.execute("SELECT * FROM departments ORDER BY code ASC")
            else:
                cur.execute("SELECT * FROM departments WHERE is_active = 1 ORDER BY code ASC")
            return [dict(r) for r in cur.fetchall()]

    @staticmethod
    def save_department(code: str, name: str, firm_code: str,
                        ref_prefix_inv: str = "", ref_prefix_cn: str = "",
                        ref_prefix_col: str = "", ref_mode: str = "YYYYMM_2",
                        default_particular: str = "", is_active: int = 1) -> Dict[str, Any]:
        c_code = code.strip().upper()
        if not c_code or not name.strip():
            raise ValueError("Department Code and Name are required.")
        with get_db() as conn:
            cur = conn.cursor()
            pfx_inv = ref_prefix_inv.strip().upper() or f"{c_code}-"
            pfx_cn = ref_prefix_cn.strip().upper() or f"{c_code}CN-"
            pfx_col = ref_prefix_col.strip().upper() or f"{c_code}C-"

            cur.execute("""
                INSERT INTO departments (code, name, firm_code, ref_prefix_inv, ref_prefix_cn, ref_prefix_col, ref_mode, default_particular, is_active)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(code) DO UPDATE SET
                    name = excluded.name, firm_code = excluded.firm_code,
                    ref_prefix_inv = excluded.ref_prefix_inv, ref_prefix_cn = excluded.ref_prefix_cn,
                    ref_prefix_col = excluded.ref_prefix_col, ref_mode = excluded.ref_mode,
                    default_particular = excluded.default_particular, is_active = excluded.is_active
            """, (c_code, name.strip(), firm_code.strip().upper(), pfx_inv, pfx_cn, pfx_col, ref_mode, default_particular.strip(), int(bool(is_active))))
            return {"success": True, "code": c_code}


class PresetRepository:
    @staticmethod
    def get_slots_info() -> List[Dict[str, Any]]:
        slots = []
        for idx in (1, 2, 3):
            raw = SystemSettingsRepository.get(f"config_preset_slot_{idx}", "")
            if raw:
                try:
                    data = json.loads(raw)
                    slots.append({
                        "slot": idx,
                        "is_saved": True,
                        "label": data.get("label") or f"Setting Preset {idx}",
                        "saved_at": data.get("saved_at", ""),
                        "saved_by": data.get("saved_by", ""),
                        "counts": {
                            "companies": len(data.get("companies", [])),
                            "banks": len(data.get("banks", [])),
                            "departments": len(data.get("departments", [])),
                        }
                    })
                    continue
                except Exception:
                    pass
            slots.append({"slot": idx, "is_saved": False, "label": f"Empty Slot {idx}", "saved_at": "", "saved_by": ""})
        return slots

    @staticmethod
    def save_slot(slot: int, label: str, username: str) -> Dict[str, Any]:
        if slot not in (1, 2, 3):
            raise ValueError("Preset slot must be 1, 2, or 3.")
        now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        snapshot = {
            "slot": slot,
            "label": label.strip() or f"Setting Preset {slot}",
            "saved_at": now_str,
            "saved_by": username,
            "companies": CompanyRepository.get_all(include_inactive=True),
            "banks": BankRepository.get_all(include_inactive=True),
            "departments": DepartmentRepository.get_all(include_inactive=True),
            "custom_columns": ClientCustomColumnRepository.get_all(include_inactive=True),
            "general": SystemSettingsRepository.get_general_settings(),
        }
        SystemSettingsRepository.set(f"config_preset_slot_{slot}", json.dumps(snapshot))
        return {"slot": slot, "label": snapshot["label"], "saved_at": now_str}

    @staticmethod
    def load_slot(slot: int) -> Dict[str, Any]:
        if slot not in (1, 2, 3):
            raise ValueError("Preset slot must be 1, 2, or 3.")
        raw = SystemSettingsRepository.get(f"config_preset_slot_{slot}", "")
        if not raw:
            raise ValueError(f"Setting Slot {slot} is currently empty.")
        snapshot = json.loads(raw)

        with get_db() as conn:
            cur = conn.cursor()
            snap_comp_codes = []
            for c in snapshot.get("companies", []):
                snap_comp_codes.append(c["code"])
                cur.execute("""
                    INSERT INTO companies (code, name, reg_no, address, phone, email, is_active)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(code) DO UPDATE SET
                        name = excluded.name, reg_no = excluded.reg_no, address = excluded.address,
                        phone = excluded.phone, email = excluded.email, is_active = excluded.is_active
                """, (c["code"], c["name"], c.get("reg_no", ""), c.get("address", ""), c.get("phone", ""), c.get("email", ""), int(c.get("is_active", 1))))
            if snap_comp_codes:
                placeholders = ",".join(["?"] * len(snap_comp_codes))
                cur.execute(f"UPDATE companies SET is_active = 0 WHERE code NOT IN ({placeholders})", snap_comp_codes)

            cur.execute("DELETE FROM bank_accounts")
            for b in snapshot.get("banks", []):
                cur.execute("""
                    INSERT INTO bank_accounts (firm_code, bank_name, account_no, account_name, label, is_active)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (b["firm_code"], b["bank_name"], b["account_no"], b.get("account_name", ""), b["label"], int(b.get("is_active", 1))))

            snap_dept_codes = []
            for d in snapshot.get("departments", []):
                snap_dept_codes.append(d["code"])
                cur.execute("""
                    INSERT INTO departments (code, name, firm_code, ref_prefix_inv, ref_prefix_cn, ref_prefix_col, ref_mode, default_particular, is_active)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(code) DO UPDATE SET
                        name = excluded.name, firm_code = excluded.firm_code,
                        ref_prefix_inv = excluded.ref_prefix_inv, ref_prefix_cn = excluded.ref_prefix_cn,
                        ref_prefix_col = excluded.ref_prefix_col, ref_mode = excluded.ref_mode,
                        default_particular = excluded.default_particular, is_active = excluded.is_active
                """, (d["code"], d["name"], d["firm_code"], d.get("ref_prefix_inv", ""), d.get("ref_prefix_cn", ""), d.get("ref_prefix_col", ""), d.get("ref_mode", "YYYYMM_2"), d.get("default_particular", ""), int(d.get("is_active", 1))))
            if snap_dept_codes:
                placeholders = ",".join(["?"] * len(snap_dept_codes))
                cur.execute(f"UPDATE departments SET is_active = 0 WHERE code NOT IN ({placeholders})", snap_dept_codes)

            if "custom_columns" in snapshot:
                now_iso = datetime.datetime.now().isoformat()
                cur.execute("DELETE FROM client_custom_columns")
                for col in snapshot.get("custom_columns", []):
                    cur.execute("""
                        INSERT INTO client_custom_columns (col_key, col_label, placeholder, show_in_table, sort_order, is_active, created_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                    """, (
                        col["col_key"], col["col_label"], col.get("placeholder", ""),
                        int(col.get("show_in_table", 1)), int(col.get("sort_order", 50)),
                        int(col.get("is_active", 1)), col.get("created_at") or now_iso
                    ))

        gen = snapshot.get("general", {})
        yr = gen.get("accounting_year_override")
        if yr:
            ClockGuardian.set_accounting_year_override(int(yr))
            SystemSettingsRepository.set("accounting_year_override", str(yr))
        else:
            ClockGuardian.set_accounting_year_override(None)
            SystemSettingsRepository.set("accounting_year_override", "")
        if gen.get("tx_delete_mode"):
            SystemSettingsRepository.set("tx_delete_mode", gen["tx_delete_mode"])
        if gen.get("brand_title"):
            SystemSettingsRepository.set_brand_info(gen["brand_title"], gen.get("brand_subtitle", ""))
        return {"slot": slot, "label": snapshot.get("label")}

    @staticmethod
    def restore_factory_defaults() -> Dict[str, Any]:
        with get_db() as conn:
            conn.execute("DELETE FROM bank_accounts")
            seed_factory_master_data(conn, overwrite=True)
        ClockGuardian.set_accounting_year_override(None)
        SystemSettingsRepository.set("accounting_year_override", "")
        SystemSettingsRepository.set("tx_delete_mode", "soft_void")
        SystemSettingsRepository.set_brand_info("Billing Desk", "Client Accounts & Statements | 客户账务台")
        return {"restored": True}

    @staticmethod
    def manage_sample_data(action: str, username: str) -> Dict[str, Any]:
        if action == "clear_transactions":
            with get_db() as conn:
                conn.execute("DELETE FROM transactions")
            return {"message": "All transactions cleared. Clients and settings preserved."}
        elif action == "clear_all_business_data":
            with get_db() as conn:
                conn.execute("DELETE FROM transactions")
                conn.execute("DELETE FROM clients")
            return {"message": "All sample clients and transactions cleared. System is clean for live office data."}
        elif action == "seed_demo_data":
            demo_clients = [
                ("C-101", "A&M GLOBAL HOLDINGS SDN BHD", "202301000111", "Mr. Adam", "Lot 1, Jalan Ampang, 50450 Kuala Lumpur", {"fye": "31 Dec", "pic": "Sarah"}),
                ("C-102", "BRIGHT VISION TRADING SDN BHD", "202201000222", "Ms. Brenda", "Suite 2-3, Menara Centara, 50100 Kuala Lumpur", {"fye": "30 Jun", "pic": "Jason"}),
                ("C-103", "CYBERTECH SOLUTIONS (M) SDN BHD", "202101000333", "Mr. Charlie", "Wisma Selangor Dredging, 55000 Kuala Lumpur", {"fye": "31 Dec", "pic": "Audit Team"}),
                ("C-104", "DYNAMIC ENTERPRISE", "202401000444", "Ms. Diana", "Plaza Damas, Seri Hartamas, 50480 Kuala Lumpur", {"fye": "31 Mar", "pic": "Sarah"}),
                ("C-105", "EAGLE WING LOGISTICS SDN BHD", "202001000555", "Mr. Edmund", "Subang Business Centre, 47610 Subang Jaya", {"fye": "31 Dec", "pic": "Tax Team"}),
            ]
            for code, name, reg, attn, addr, cf in demo_clients:
                ClientRepository.save_or_update(code=code, name=name, co_new=reg, attn=attn, address=addr, custom_fields=cf)

            yr = ClockGuardian.get_effective_year()
            demo_txs = [
                ("C-101", f"{yr}-01-15", "CO1", "AR", "Invoice", f"AR-{yr}0101", f"ANNUAL RETURN & SEC RET FEE {yr}", 850.0, 0.0, "CO1 - BANK A 8810492731"),
                ("C-101", f"{yr}-02-10", "CO2", "AUD", "Invoice", f"AUD-{yr}0001", f"STATUTORY AUDIT FEE {yr}", 2500.0, 0.0, "CO2 - BANK B 5548291036"),
                ("C-101", f"{yr}-03-05", "CO2", "TAX", "Invoice", f"TAX-{yr}0001", f"CORPORATE TAX COMPUTATION {yr}", 1200.0, 0.0, "CO2 - BANK B 5548291036"),
                ("C-101", f"{yr}-03-20", "CO1", "AR", "Collection", f"ARC-{yr}0301", f"PAYMENT FOR AR-{yr}0101", 0.0, 850.0, "CO1 - BANK A 8810492731"),
                ("C-102", f"{yr}-02-12", "CO1", "AFS", "Invoice", f"AFS-{yr}0001", f"FINANCIAL STATEMENT COMPILATION {yr}", 1500.0, 0.0, "CO1 - BANK B 5592837410"),
                ("C-102", f"{yr}-04-01", "CO1", "AFS", "CreditNote", f"AFSCN-{yr}0001", f"SPECIAL REBATE FOR AFS-{yr}0001", 0.0, 200.0, ""),
                ("C-103", f"{yr}-01-20", "CO2", "AUD", "Invoice", f"AUD-{yr}0002", f"STATUTORY AUDIT FEE {yr}", 3200.0, 0.0, "CO2 - BANK C 2273918465"),
            ]
            for c_code, dt, firm, svc, ttype, ref, desc, dr, cr, bank in demo_txs:
                TransactionRepository.add_transaction(
                    client_code=c_code, tx_date=dt, firm_code=firm, service_code=svc,
                    tx_type=ttype, ref_no=ref, particular=desc, dr=dr, cr=cr,
                    bank_account=bank, source_file="DEMO_SEEDER", created_by=username,
                    allow_overwrite=True
                )
            return {"message": f"Loaded {len(demo_clients)} sample clients & {len(demo_txs)} multi-department transactions."}
        else:
            raise ValueError("Unknown data management action.")


class AuditRepository:
    @staticmethod
    def append_log(username: str, action: str, target: str = "", details: str = ""):
        with _AUDIT_LOCK:
            now_iso = datetime.datetime.now().isoformat()
            conn = get_connection()
            conn.isolation_level = None
            try:
                conn.execute("BEGIN IMMEDIATE;")
                cur = conn.cursor()
                cur.execute("SELECT curr_hash FROM audit_trail ORDER BY id DESC LIMIT 1")
                prev_row = cur.fetchone()
                prev_hash = prev_row[0] if prev_row else "GENESIS_BLOCK"

                payload = f"{now_iso}|{username}|{action}|{target}|{details}|{prev_hash}"
                curr_hash = hashlib.sha256(payload.encode("utf-8")).hexdigest()

                cur.execute("""
                    INSERT INTO audit_trail (timestamp, username, action, target, details, prev_hash, curr_hash)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (now_iso, username, action, target, details, prev_hash, curr_hash))
                conn.execute("COMMIT;")
            except Exception:
                try:
                    conn.execute("ROLLBACK;")
                except Exception:
                    pass
                raise
            finally:
                conn.close()

    @staticmethod
    def get_recent(limit: Optional[int] = 100) -> List[Dict[str, Any]]:
        with get_db() as conn:
            cur = conn.cursor()
            if limit is not None and int(limit) > 0:
                cur.execute("SELECT * FROM audit_trail ORDER BY id DESC LIMIT ?", (int(limit),))
            else:
                cur.execute("SELECT * FROM audit_trail ORDER BY id DESC")
            return [dict(r) for r in cur.fetchall()]
