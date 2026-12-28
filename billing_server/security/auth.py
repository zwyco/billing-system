"""
auth.py — Granular Module × Action Permission & Session Manager
Supports:
  - Per-Module Read / Add / Edit / Delete / Export / Import permissions
  - Backward compatibility with legacy permission keys
  - Departmental "Folder-Style" service isolation
  - Personal User UI Preferences (Text Size, Theme, Density, Presets 1/2/3)
"""
from __future__ import annotations

import json
import secrets
import datetime
from typing import Optional, Dict, Any, List

from database.db_engine import get_db, hash_password, verify_password, PBKDF2_PREFIX
from database.schema import (
    DEFAULT_STAFF_PERMISSIONS, ADMIN_ALL_PERMISSIONS,
    LEGACY_PERMISSION_MAP, DEFAULT_USER_PREFERENCES
)
from config.app_config import SESSION_TIMEOUT_MINUTES


def normalize_permissions_dict(raw_input: Any, is_admin: bool = False) -> Dict[str, bool]:
    """Resolves granular permission flags, translating any legacy keys smoothly."""
    if is_admin:
        out = dict(ADMIN_ALL_PERMISSIONS)
        for leg_k, new_k in LEGACY_PERMISSION_MAP.items():
            out[leg_k] = out[new_k]
        return out

    perms = dict(DEFAULT_STAFF_PERMISSIONS)
    parsed = {}
    if isinstance(raw_input, str) and raw_input.strip():
        try:
            parsed = json.loads(raw_input)
        except Exception:
            parsed = {}
    elif isinstance(raw_input, dict):
        parsed = raw_input

    if isinstance(parsed, dict):
        # First map legacy keys if present
        if "edit_clients" in parsed:
            v = bool(parsed["edit_clients"])
            for k in ("clients_add", "clients_edit", "clients_delete", "clients_import"):
                perms.setdefault(k, v)
                if k not in parsed:
                    perms[k] = v
        if "view_clients" in parsed and "clients_view" not in parsed:
            perms["clients_view"] = bool(parsed["view_clients"])
            perms["clients_export"] = bool(parsed["view_clients"])
        if "view_ledger" in parsed and "tx_view" not in parsed:
            perms["tx_view"] = bool(parsed["view_ledger"])
            perms["tx_export"] = bool(parsed["view_ledger"])
        if "create_billing" in parsed and "tx_add" not in parsed:
            perms["tx_add"] = bool(parsed["create_billing"])
            perms["tx_import"] = bool(parsed["create_billing"])
        if "edit_own_tx" in parsed and "tx_edit_own" not in parsed:
            perms["tx_edit_own"] = bool(parsed["edit_own_tx"])
        if "edit_any_tx" in parsed and "tx_edit_any" not in parsed:
            perms["tx_edit_any"] = bool(parsed["edit_any_tx"])
            if "tx_delete" not in parsed:
                perms["tx_delete"] = bool(parsed["edit_any_tx"])
        if "generate_statements" in parsed and "stmt_view" not in parsed:
            perms["stmt_view"] = bool(parsed["generate_statements"])
            perms["stmt_export"] = bool(parsed["generate_statements"])
        if "view_reports" in parsed and "rep_view" not in parsed:
            perms["rep_view"] = bool(parsed["view_reports"])
            perms["rep_export"] = bool(parsed["view_reports"])
        if "download_resources" in parsed and "tpl_download" not in parsed:
            perms["tpl_download"] = bool(parsed["download_resources"])

        # Apply explicit granular keys (takes highest priority)
        for k in DEFAULT_STAFF_PERMISSIONS:
            if k in parsed:
                perms[k] = bool(parsed[k])

    # Expose legacy aliases alongside granular keys for seamless UI & API checks
    for leg_k, new_k in LEGACY_PERMISSION_MAP.items():
        perms[leg_k] = perms.get(new_k, False)
    return perms


def parse_user_preferences(raw_prefs: Any) -> Dict[str, Any]:
    prefs = json.loads(json.dumps(DEFAULT_USER_PREFERENCES))
    if not raw_prefs:
        return prefs
    try:
        parsed = json.loads(raw_prefs) if isinstance(raw_prefs, str) else raw_prefs
        if isinstance(parsed, dict):
            if str(parsed.get("font_scale")) in ("92", "100", "112", "125"):
                prefs["font_scale"] = str(parsed["font_scale"])
            if parsed.get("density") in ("compact", "comfortable"):
                prefs["density"] = parsed["density"]
            if parsed.get("theme") in ("clean", "warm", "contrast"):
                prefs["theme"] = parsed["theme"]
            if isinstance(parsed.get("slots"), dict):
                prefs["slots"] = parsed["slots"]
    except Exception:
        pass
    return prefs


def parse_allowed_services(raw_services: Optional[str], is_admin: bool = False) -> List[str]:
    if is_admin:
        return ["ALL"]
    if not raw_services:
        return []
    s = raw_services.strip().upper()
    if s == "ALL":
        return ["ALL"]
    return [x.strip() for x in s.split(",") if x.strip()]


def user_can_access_service(user: Optional[Dict[str, Any]], service_code: Optional[str]) -> bool:
    if not user:
        return False
    if user.get("is_admin"):
        return True
    allowed = user.get("allowed_services_list") or parse_allowed_services(user.get("allowed_services"), False)
    if "ALL" in allowed:
        return True
    if not service_code:
        return len(allowed) > 0
    return service_code.strip().upper() in allowed


def has_permission(user: Optional[Dict[str, Any]], perm_key: str, service_code: Optional[str] = None) -> bool:
    if not user:
        return False
    if user.get("is_admin"):
        return True
    perms = user.get("permissions") or normalize_permissions_dict(user.get("permissions_json"), False)
    resolved_key = LEGACY_PERMISSION_MAP.get(perm_key, perm_key)
    if not perms.get(resolved_key, False):
        return False
    if service_code is not None:
        return user_can_access_service(user, service_code)
    return True


def _format_user_profile(row) -> Dict[str, Any]:
    d = dict(row)
    is_adm = bool(d.get("is_admin"))
    perms = normalize_permissions_dict(d.get("permissions_json"), is_adm)
    prefs = parse_user_preferences(d.get("preferences_json"))
    allowed_list = parse_allowed_services(d.get("allowed_services"), is_adm)
    return {
        "id": d["id"],
        "username": d["username"],
        "staff_id": d.get("staff_id") or "",
        "display_name": d["display_name"],
        "role": "admin" if is_adm else d["role"],
        "is_admin": is_adm,
        "allowed_services": "ALL" if is_adm else (d.get("allowed_services") or ""),
        "allowed_services_list": allowed_list,
        "permissions": perms,
        "preferences": prefs,
    }


def verify_credentials(identifier: str, password: str) -> Optional[Dict[str, Any]]:
    ident_clean = identifier.strip().lower()
    if not ident_clean or not password:
        return None
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            SELECT * FROM users 
            WHERE (LOWER(username) = ? OR (staff_id != '' AND LOWER(staff_id) = ?))
              AND is_active = 1
        """, (ident_clean, ident_clean))
        user = cur.fetchone()
        if not user:
            return None

        if verify_password(password, user["password_hash"], user["salt"]):
            # Seamlessly upgrade legacy 120k-iteration hashes to 600k on successful login
            if not str(user["password_hash"]).startswith(PBKDF2_PREFIX):
                new_hash, new_salt = hash_password(password)
                cur.execute("UPDATE users SET password_hash = ?, salt = ? WHERE id = ?", (new_hash, new_salt, user["id"]))
            return _format_user_profile(user)
    return None


def create_session(username: str) -> str:
    token = secrets.token_hex(32)
    now = datetime.datetime.now()
    now_iso = now.isoformat()
    cutoff_iso = (now - datetime.timedelta(minutes=SESSION_TIMEOUT_MINUTES)).isoformat()
    with get_db() as conn:
        conn.execute("DELETE FROM sessions WHERE last_active < ?", (cutoff_iso,))
        conn.execute("""
            INSERT OR REPLACE INTO sessions (token, username, created_at, last_active)
            VALUES (?, ?, ?, ?)
        """, (token, username.lower(), now_iso, now_iso))
    return token


def get_session_user(token: Optional[str]) -> Optional[Dict[str, Any]]:
    if not token or len(token) < 16:
        return None
    now = datetime.datetime.now()
    now_iso = now.isoformat()

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("""
            SELECT s.token, s.last_active, u.*
            FROM sessions s
            JOIN users u ON LOWER(s.username) = LOWER(u.username)
            WHERE s.token = ? AND u.is_active = 1
        """, (token,))
        row = cur.fetchone()
        if not row:
            return None

        last_active = datetime.datetime.fromisoformat(row["last_active"])
        elapsed_sec = (now - last_active).total_seconds()
        if elapsed_sec / 60.0 > SESSION_TIMEOUT_MINUTES:
            cur.execute("DELETE FROM sessions WHERE token = ?", (token,))
            return None

        # Throttle session writes to avoid unnecessary write contention on every GET request
        if elapsed_sec > 300.0:
            cur.execute("UPDATE sessions SET last_active = ? WHERE token = ?", (now_iso, token))
        profile = _format_user_profile(row)
        profile["token"] = token
        return profile


def destroy_session(token: Optional[str]):
    if token:
        with get_db() as conn:
            conn.execute("DELETE FROM sessions WHERE token = ?", (token,))


def change_user_password(target_username: str, new_password: str,
                         current_password: Optional[str] = None,
                         requesting_user: Optional[Dict[str, Any]] = None) -> tuple[bool, str]:
    target_u = target_username.strip().lower()
    if len(new_password) < 4:
        return False, "Security PIN must be at least 4 characters."

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT * FROM users WHERE LOWER(username) = ?", (target_u,))
        user = cur.fetchone()
        if not user:
            return False, f"User '{target_username}' not found."

        if bool(user["is_admin"]) and len(new_password) < 8:
            return False, "Administrator PIN/password must be at least 8 characters."

        is_admin = requesting_user.get("is_admin", False) if requesting_user else False
        is_self = requesting_user and requesting_user.get("username", "").lower() == target_u

        if not is_admin and not is_self:
            return False, "Unauthorized. Only administrators can reset other users' PINs."

        if is_self:
            if not current_password:
                return False, "Current security PIN is required to change your own PIN."
            if not verify_password(current_password, user["password_hash"], user["salt"]):
                return False, "Incorrect current security PIN."

        new_hash, new_salt = hash_password(new_password)
        cur.execute("UPDATE users SET password_hash = ?, salt = ? WHERE LOWER(username) = ?", (new_hash, new_salt, target_u))

        caller_token = requesting_user.get("token") if requesting_user else None
        if is_self and caller_token:
            cur.execute("DELETE FROM sessions WHERE LOWER(username) = ? AND token != ?", (target_u, caller_token))
        else:
            cur.execute("DELETE FROM sessions WHERE LOWER(username) = ?", (target_u,))
        return True, f"Security PIN for '{user['username']}' updated successfully."
