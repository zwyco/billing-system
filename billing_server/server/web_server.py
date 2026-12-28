"""
web_server.py — Multi-Threaded Offline LAN Server for Billing Desk
Supports:
  - Granular Per-Module × Per-Action Permissions + Departmental Folder Isolation
  - 2-Step Smart Excel Upload Diff Preview & Selective Apply + 1-Click Batch Undo
  - Dynamic Custom Columns on Client Master
  - Personal User Display Preferences (Text Size, Density, Theme, Slots 1/2/3)
  - SHA-256 Tamper Integrity Check, Encrypted Off-Site Vault (.ebak), & Full Readable Master Excel Databook
"""
import os
import re
import sys
import json
import time
import secrets
import threading
import urllib.parse
import http.server
import socketserver
import datetime
from typing import Dict, Any, Tuple, Optional, List

from config.app_config import (
    BASE_DIR, DOCS_DIR, BACKUP_DIR, SERVER_HOST, SERVER_PORT, get_lan_ip,
    UPLOADS_DIR, DB_PATH, STATIC_DIR, TEMPLATES_DIR, get_storage_diagnostics, save_server_config
)
from config.master_settings import ClockGuardian
from database.db_engine import init_database
from database.repository import (
    ClientRepository, ClientCustomColumnRepository, TransactionRepository,
    ReportRepository, AuditRepository, DepartmentRepository, CompanyRepository,
    BankRepository, UserRepository, PresetRepository, SystemSettingsRepository,
    ImportBatchRepository
)
from security.auth import (
    verify_credentials, create_session, get_session_user, destroy_session,
    change_user_password, has_permission, user_can_access_service
)
from security.backup_engine import (
    create_system_backup, create_encrypted_backup_file, decrypt_vault_bytes,
    verify_database_and_audit_integrity, list_backups
)
from engine.fifo_aging import calculate_fifo_aging, parse_date
from excel_bridge.importer import (
    import_client_master_file, import_department_billing_file,
    preview_client_master_diff, apply_client_master_diff,
    preview_billing_sheet_diff, apply_billing_sheet_diff
)
from excel_bridge.exporter import (
    generate_statement_excel, generate_batch_statements_zip,
    export_boss_aged_debtors_excel, export_bank_reconciliation_excel,
    export_master_ledger_excel, export_client_master_excel,
    export_full_readable_databook_excel
)
from excel_bridge.template_maker import (
    generate_client_master_template, generate_department_billing_template,
    generate_all_templates_zip, generate_sample_training_client_master,
    generate_sample_training_billing_sheet
)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_POST_BYTES = 25 * 1024 * 1024  # 25 MB upload / request body cap
PENDING_DIFF_TTL_SECONDS = 1800    # 30 minutes
DECRYPTED_VAULT_TTL_SECONDS = 600  # 10 minutes
LOGIN_MAX_FAILS = 5
LOGIN_IP_MAX_FAILS = 20            # Per-IP cap across all usernames to stop PIN spraying
LOGIN_LOCKOUT_SECONDS = 300        # 5 minutes
LOGIN_ATTEMPTS_MAX_KEYS = 500      # Bounded memory cap for in-memory rate-limit maps

# Thread-safe staged diff previews (bound to owner_username + 30-min expiry)
_PENDING_DIFFS: Dict[str, Dict[str, Any]] = {}
_PENDING_DIFFS_LOCK = threading.Lock()

# Thread-safe in-memory decrypted vault ZIPs (one-time download, never written plaintext to BACKUP_DIR)
_DECRYPTED_VAULTS: Dict[str, Dict[str, Any]] = {}
_DECRYPTED_VAULTS_LOCK = threading.Lock()

# Thread-safe in-memory login rate limiter keyed by (client_ip, identifier) and by client_ip
_LOGIN_ATTEMPTS: Dict[Tuple[str, str], Dict[str, Any]] = {}
_LOGIN_IP_ATTEMPTS: Dict[str, Dict[str, Any]] = {}
_LOGIN_LOCK = threading.Lock()


def _store_pending_diff(owner_username: str, payload: Dict[str, Any]) -> str:
    now = time.time()
    with _PENDING_DIFFS_LOCK:
        # Prune expired entries first
        expired = [k for k, v in _PENDING_DIFFS.items() if v.get("expires_at", 0) <= now]
        for k in expired:
            _PENDING_DIFFS.pop(k, None)
        if len(_PENDING_DIFFS) >= 50:
            oldest_key = next(iter(_PENDING_DIFFS.keys()))
            _PENDING_DIFFS.pop(oldest_key, None)
        token = secrets.token_hex(16)
        _PENDING_DIFFS[token] = {
            **payload,
            "owner_username": owner_username.strip().lower(),
            "expires_at": now + PENDING_DIFF_TTL_SECONDS,
        }
        return token


def _pop_pending_diff(token: str, owner_username: str) -> Tuple[Optional[Dict[str, Any]], int, str]:
    now = time.time()
    owner_clean = owner_username.strip().lower()
    with _PENDING_DIFFS_LOCK:
        entry = _PENDING_DIFFS.get(token)
        if not entry:
            return None, 400, "Preview expired or already applied. Please upload file again."
        if entry.get("expires_at", 0) <= now:
            _PENDING_DIFFS.pop(token, None)
            return None, 400, "Preview expired (30-minute limit). Please upload file again."
        if entry.get("owner_username") != owner_clean:
            return None, 403, "Permission Denied: Preview token belongs to another user."
        _PENDING_DIFFS.pop(token, None)
        return entry, 200, ""


def _store_decrypted_vault(owner_username: str, zip_bytes: bytes) -> str:
    now = time.time()
    fname = f"Decrypted_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_{secrets.token_hex(4)}.zip"
    with _DECRYPTED_VAULTS_LOCK:
        expired = [k for k, v in _DECRYPTED_VAULTS.items() if v.get("expires_at", 0) <= now]
        for k in expired:
            _DECRYPTED_VAULTS.pop(k, None)
        _DECRYPTED_VAULTS[fname] = {
            "bytes": zip_bytes,
            "owner_username": owner_username.strip().lower(),
            "expires_at": now + DECRYPTED_VAULT_TTL_SECONDS,
        }
    return fname


def _pop_decrypted_vault(fname: str, owner_username: str) -> Optional[bytes]:
    now = time.time()
    owner_clean = owner_username.strip().lower()
    with _DECRYPTED_VAULTS_LOCK:
        entry = _DECRYPTED_VAULTS.get(fname)
        if not entry:
            return None
        if entry.get("expires_at", 0) <= now:
            _DECRYPTED_VAULTS.pop(fname, None)
            return None
        if entry.get("owner_username") != owner_clean:
            return None
        _DECRYPTED_VAULTS.pop(fname, None)
        return entry["bytes"]


def _prune_login_maps_locked(now: float):
    """Prunes expired entries and enforces a hard memory cap on rate-limit dicts (caller holds _LOGIN_LOCK)."""
    for store in (_LOGIN_ATTEMPTS, _LOGIN_IP_ATTEMPTS):
        expired = [
            k for k, rec in store.items()
            if (rec.get("locked_until", 0) and rec["locked_until"] <= now)
            or (not rec.get("locked_until", 0) and now - rec.get("first_fail", 0) > LOGIN_LOCKOUT_SECONDS)
        ]
        for k in expired:
            store.pop(k, None)
        if len(store) > LOGIN_ATTEMPTS_MAX_KEYS:
            overflow = len(store) - LOGIN_ATTEMPTS_MAX_KEYS
            for k in list(store.keys())[:overflow]:
                store.pop(k, None)


def _check_login_rate_limit(client_ip: str, identifier: str) -> int:
    key = (client_ip, identifier.strip().lower())
    now = time.time()
    with _LOGIN_LOCK:
        _prune_login_maps_locked(now)
        wait_sec = 0
        for rec in (_LOGIN_ATTEMPTS.get(key), _LOGIN_IP_ATTEMPTS.get(client_ip)):
            if not rec:
                continue
            locked_until = rec.get("locked_until", 0)
            if locked_until > now:
                wait_sec = max(wait_sec, int(locked_until - now) + 1)
        return wait_sec


def _record_login_failure(client_ip: str, identifier: str) -> Tuple[int, bool]:
    key = (client_ip, identifier.strip().lower())
    now = time.time()
    with _LOGIN_LOCK:
        _prune_login_maps_locked(now)
        rec = _LOGIN_ATTEMPTS.get(key)
        if not rec or now - rec.get("first_fail", 0) > LOGIN_LOCKOUT_SECONDS:
            rec = {"count": 0, "first_fail": now, "locked_until": 0}
        rec["count"] += 1
        if rec["count"] >= LOGIN_MAX_FAILS:
            rec["locked_until"] = now + LOGIN_LOCKOUT_SECONDS
        _LOGIN_ATTEMPTS[key] = rec

        ip_rec = _LOGIN_IP_ATTEMPTS.get(client_ip)
        if not ip_rec or now - ip_rec.get("first_fail", 0) > LOGIN_LOCKOUT_SECONDS:
            ip_rec = {"count": 0, "first_fail": now, "locked_until": 0}
        ip_rec["count"] += 1
        if ip_rec["count"] >= LOGIN_IP_MAX_FAILS:
            ip_rec["locked_until"] = now + LOGIN_LOCKOUT_SECONDS
        _LOGIN_IP_ATTEMPTS[client_ip] = ip_rec

        locked = (rec["count"] >= LOGIN_MAX_FAILS) or (ip_rec["count"] >= LOGIN_IP_MAX_FAILS)
        return rec["count"], locked


def _clear_login_failures(client_ip: str, identifier: str):
    key = (client_ip, identifier.strip().lower())
    with _LOGIN_LOCK:
        _LOGIN_ATTEMPTS.pop(key, None)


def _parse_int_param(query: Dict[str, List[str]], name: str, default: int,
                     min_val: int = 0, max_val: int = 10000) -> int:
    raw = query.get(name, [None])[0]
    if raw is None or str(raw).strip() == "":
        return default
    try:
        val = int(str(raw).strip())
    except ValueError as exc:
        raise ValueError(f"Invalid integer parameter '{name}': {raw!r}") from exc
    return max(min_val, min(max_val, val))


def _re_search_disposition(key: str, header: str) -> Optional[str]:
    m = re.search(r'\b' + key + r'=(?:"([^"]+)"|([^\s;]+))', header)
    return (m.group(1) or m.group(2)) if m else None


def _parse_multipart(body_bytes: bytes, boundary_bytes: bytes) -> Tuple[Dict[str, str], Dict[str, Tuple[str, bytes]]]:
    fields = {}
    files = {}
    for part in body_bytes.split(b"--" + boundary_bytes):
        if not part or part == b"--\r\n" or part == b"--":
            continue
        hdr_sep = part.find(b"\r\n\r\n")
        if hdr_sep == -1:
            continue
        hdr_raw = part[:hdr_sep].decode("utf-8", errors="replace")
        content = part[hdr_sep + 4:]
        # Strip ONLY the single CRLF delimiter preceding the next multipart boundary (never strip file payload bytes!)
        if content.endswith(b"\r\n"):
            content = content[:-2]
        name_match = _re_search_disposition("name", hdr_raw)
        filename_match = _re_search_disposition("filename", hdr_raw)
        if filename_match:
            files[name_match] = (filename_match, content)
        elif name_match:
            fields[name_match] = content.decode("utf-8", errors="replace").strip()
    return fields, files


def _user_scoped_services(user: Dict[str, Any]) -> Optional[List[str]]:
    if user.get("is_admin"):
        return None
    allowed = user.get("allowed_services_list", [])
    if "ALL" in allowed:
        return None
    return allowed


class BillingRequestHandler(http.server.BaseHTTPRequestHandler):
    timeout = 30  # Prevent hung worker threads if a LAN/Wi-Fi client drops mid-upload

    def log_message(self, format, *args):
        sys.stderr.write(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {args[0]} {args[1]}\n")

    def _get_cookie(self, name: str) -> Optional[str]:
        cookie_hdr = self.headers.get("Cookie", "")
        for part in cookie_hdr.split(";"):
            if "=" in part:
                k, v = part.strip().split("=", 1)
                if k == name:
                    return v
        return None

    def _get_user(self) -> Optional[Dict[str, Any]]:
        return get_session_user(self._get_cookie("session_token"))

    def _send_security_headers(self):
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "same-origin")

    def _send_json(self, data: Any, status: int = 200, cookie: Optional[str] = None):
        body = json.dumps(data).encode("utf-8")
        self.send_response(status)
        self._send_security_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if cookie:
            self.send_header("Set-Cookie", cookie)
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, content: bytes, mime_type: str = "application/octet-stream",
                    as_attachment: bool = False, download_name: str = "download.bin"):
        self.send_response(200)
        self._send_security_headers()
        self.send_header("Content-Type", mime_type)
        self.send_header("Content-Length", str(len(content)))
        self.send_header("Cache-Control", "no-store")
        if as_attachment:
            safe_fname = os.path.basename(download_name).replace('"', "'")
            self.send_header("Content-Disposition", f'attachment; filename="{safe_fname}"')
        self.end_headers()
        self.wfile.write(content)

    def _send_file(self, file_path: str, mime_type: str = "application/octet-stream",
                   as_attachment: bool = False, download_name: Optional[str] = None,
                   delete_after: bool = False):
        if not os.path.exists(file_path):
            self.send_error(404, "File Not Found")
            return
        try:
            size = os.path.getsize(file_path)
            self.send_response(200)
            self._send_security_headers()
            self.send_header("Content-Type", mime_type)
            self.send_header("Content-Length", str(size))
            if as_attachment:
                fname = os.path.basename(download_name or file_path).replace('"', "'")
                self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
            self.end_headers()
            with open(file_path, "rb") as f:
                while chunk := f.read(65536):
                    self.wfile.write(chunk)
        finally:
            if delete_after:
                try:
                    os.remove(file_path)
                except Exception:
                    pass

    def _render_template(self, template_name: str):
        path = os.path.join(TEMPLATES_DIR, template_name)
        if not os.path.exists(path):
            self.send_error(404, "Template Not Found")
            return
        with open(path, "rb") as f:
            content = f.read()
        self.send_response(200)
        self._send_security_headers()
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def _redirect(self, target: str):
        self.send_response(302)
        self._send_security_headers()
        self.send_header("Location", target)
        self.end_headers()

    def _require_admin(self, user: Optional[Dict[str, Any]]) -> bool:
        if not user or not user.get("is_admin", False):
            if self.path.startswith("/api/"):
                self._send_json({"success": False, "error": "Access Denied: Administrator role required."}, status=403)
            else:
                self._redirect("/dashboard?error=access_denied")
            return False
        return True

    def _require_perm(self, user: Optional[Dict[str, Any]], perm_key: str, service_code: Optional[str] = None) -> bool:
        if not has_permission(user, perm_key, service_code):
            if self.path.startswith("/api/"):
                self._send_json({"success": False, "error": f"Permission Denied: '{perm_key}' required."}, status=403)
            else:
                self._redirect("/dashboard?error=access_denied")
            return False
        return True

    def _check_same_origin(self) -> bool:
        """CSRF defense for older browsers (e.g. Windows 7) lacking SameSite=Lax: validates Origin/Referer against Host."""
        host = (self.headers.get("Host") or "").strip().lower()
        if not host:
            return True
        origin = (self.headers.get("Origin") or "").strip()
        if origin:
            if origin.lower() == "null":
                self._send_json({"success": False, "error": "Forbidden: Cross-origin request blocked."}, status=403)
                return False
            parsed_orig = urllib.parse.urlparse(origin)
            if parsed_orig.netloc.lower() != host:
                self._send_json({"success": False, "error": "Forbidden: Cross-origin request blocked."}, status=403)
                return False
            return True
        referer = (self.headers.get("Referer") or "").strip()
        if referer:
            parsed_ref = urllib.parse.urlparse(referer)
            if parsed_ref.netloc and parsed_ref.netloc.lower() != host:
                self._send_json({"success": False, "error": "Forbidden: Cross-origin request blocked."}, status=403)
                return False
        return True

    # --- GET HANDLER ---
    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        query = urllib.parse.parse_qs(parsed.query)

        if path.startswith("/static/"):
            rel_path = os.path.normpath(path[8:]).lstrip("/\\")
            static_root = os.path.abspath(STATIC_DIR)
            f_path = os.path.abspath(os.path.join(static_root, rel_path))
            if os.path.commonpath([static_root, f_path]) != static_root:
                self.send_error(403, "Forbidden")
                return
            mime = "text/css" if path.endswith(".css") else ("application/javascript" if path.endswith(".js") else "text/plain")
            self._send_file(f_path, mime)
            return

        if path == "/login":
            self._render_template("login.html")
            return
        if path == "/api/public/login-roster":
            # Do not enumerate active usernames or admin flags before authentication
            self._send_json({
                "success": True,
                "brand": SystemSettingsRepository.get_brand_info(),
            })
            return

        user = self._get_user()
        if not user:
            if path.startswith("/api/"):
                self._send_json({"success": False, "error": "Session expired or not logged in.", "auth_required": True}, status=401)
            else:
                self._redirect("/login")
            return

        # --- HTML PAGES (Streamlined Human Navigation) ---
        if path in ("/", "/dashboard"):
            self._render_template("dashboard.html")
            return
        elif path == "/clients":
            if not self._require_perm(user, "clients_view"): return
            self._render_template("clients.html")
            return
        elif path == "/billing":
            if not (has_permission(user, "tx_add") or has_permission(user, "tx_import")):
                self._redirect("/dashboard?error=access_denied")
                return
            self._render_template("billing_entry.html")
            return
        elif path == "/ledger":
            if not self._require_perm(user, "tx_view"): return
            self._render_template("ledger.html")
            return
        elif path == "/statements":
            if not self._require_perm(user, "stmt_view"): return
            self._render_template("statements.html")
            return
        elif path in ("/files", "/resources", "/excel-bridge"):
            # Unified Files & Templates Hub (combines old Excel Bridge + Resources cleanly!)
            self._render_template("resources.html")
            return
        elif path == "/reports":
            if not self._require_perm(user, "rep_view"): return
            self._render_template("reports.html")
            return
        elif path == "/settings":
            # Open to ALL users! (Normal users get Personal Display/PIN settings; Admin also gets Admin tabs)
            self._render_template("settings.html")
            return

        # --- API GET ENDPOINTS ---
        if path == "/api/current-user":
            self._send_json({
                "success": True,
                "user": user,
                "brand": SystemSettingsRepository.get_brand_info(),
                "server_date": ClockGuardian.get_server_date().strftime("%Y-%m-%d"),
                "year_override": ClockGuardian.get_accounting_year_override(),
            })
            return

        elif path == "/api/dashboard":
            is_admin = bool(user.get("is_admin", False))
            can_reports = has_permission(user, "rep_view")
            if is_admin or can_reports:
                summary = TransactionRepository.get_dashboard_summary(allowed_services=_user_scoped_services(user))
                storage_info = get_storage_diagnostics() if is_admin else None
            else:
                my_recent, my_total = TransactionRepository.get_ledger(
                    created_by=user["username"],
                    allowed_services=user.get("allowed_services_list", []),
                    limit=5
                )
                summary = {
                    "is_staff_view": True,
                    "client_count": ClientRepository.get_count(),
                    "my_tx_count": my_total,
                    "my_recent": my_recent,
                    "server_online": True,
                }
                storage_info = None

            self._send_json({
                "success": True,
                "user": user,
                "brand": SystemSettingsRepository.get_brand_info(),
                "summary": summary,
                "storage": storage_info,
                "server_date": ClockGuardian.get_server_date().strftime("%Y-%m-%d"),
                "year_override": ClockGuardian.get_accounting_year_override(),
            })
            return

        elif path == "/api/companies":
            inc_inact = query.get("all", ["0"])[0] == "1" and bool(user.get("is_admin"))
            self._send_json({"success": True, "companies": CompanyRepository.get_all(include_inactive=inc_inact)})
            return

        elif path == "/api/banks":
            inc_inact = query.get("all", ["0"])[0] == "1" and bool(user.get("is_admin"))
            self._send_json({"success": True, "banks": BankRepository.get_all(include_inactive=inc_inact)})
            return

        elif path == "/api/departments":
            inc_inact = query.get("all", ["0"])[0] == "1" and bool(user.get("is_admin"))
            depts = DepartmentRepository.get_all(include_inactive=inc_inact)
            if query.get("scoped", ["0"])[0] == "1" and not user.get("is_admin"):
                allowed = user.get("allowed_services_list", [])
                if "ALL" not in allowed:
                    depts = [d for d in depts if d["code"].upper() in allowed]
            self._send_json({"success": True, "departments": depts})
            return

        elif path == "/api/client-columns":
            if not self._require_perm(user, "clients_view"): return
            inc_all = query.get("all", ["0"])[0] == "1" and has_permission(user, "clients_columns")
            self._send_json({"success": True, "columns": ClientCustomColumnRepository.get_all(include_inactive=inc_all)})
            return

        elif path == "/api/users":
            if not self._require_admin(user): return
            self._send_json({"success": True, "users": UserRepository.get_all()})
            return

        elif path == "/api/clients":
            if not self._require_perm(user, "clients_view"): return
            q = query.get("q", [""])[0]
            try:
                limit = _parse_int_param(query, "limit", default=2000, min_val=1, max_val=10000)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400); return
            self._send_json({
                "success": True,
                "clients": ClientRepository.get_all(search=q, limit=limit, allowed_services=_user_scoped_services(user)),
                "custom_columns": ClientCustomColumnRepository.get_all(include_inactive=False),
            })
            return

        elif path == "/api/clients/check-similar":
            if not self._require_perm(user, "clients_view"): return
            warnings = ClientRepository.check_duplicate_or_similar(
                query.get("name", [""])[0],
                query.get("co_new", [""])[0],
                ignore_code=query.get("ignore", [""])[0]
            )
            self._send_json({"success": True, "warnings": warnings})
            return

        elif path == "/api/ledger":
            mine_only = query.get("mine", ["0"])[0] == "1"
            if mine_only:
                if not (has_permission(user, "tx_add") or has_permission(user, "tx_view")):
                    self._send_json({"success": False, "error": "Permission Denied"}, status=403)
                    return
            else:
                if not self._require_perm(user, "tx_view"): return

            try:
                limit = _parse_int_param(query, "limit", default=50, min_val=1, max_val=5000)
                offset = _parse_int_param(query, "offset", default=0, min_val=0, max_val=1000000)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400); return

            rows, total = TransactionRepository.get_ledger(
                search=query.get("q", [""])[0],
                service_code=query.get("service", [""])[0],
                firm_code=query.get("firm", [""])[0],
                tx_type=query.get("type", [""])[0],
                start_date=query.get("start", [""])[0],
                end_date=query.get("end", [""])[0],
                created_by=user["username"] if mine_only else "",
                allowed_services=user.get("allowed_services_list", ["ALL"]),
                include_voided=(query.get("voided", ["0"])[0] == "1"),
                limit=limit,
                offset=offset,
            )
            self._send_json({"success": True, "rows": rows, "total": total})
            return

        elif path == "/api/ref-next":
            srv = query.get("service", ["AR"])[0].strip().upper()
            if not user_can_access_service(user, srv):
                self._send_json({"success": False, "error": f"Permission Denied: no folder access to department '{srv}'."}, status=403); return
            tx_type = query.get("type", ["Invoice"])[0]
            raw_d = query.get("date", [""])[0]
            try:
                d_val = parse_date(raw_d) if raw_d else ClockGuardian.get_server_date()
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400); return
            self._send_json({"success": True, "next_ref": TransactionRepository.get_next_ref_no(srv, tx_type, d_val)})
            return

        elif path == "/api/statements/preview":
            if not self._require_perm(user, "stmt_view"): return
            code = query.get("code", [""])[0]
            as_at = query.get("date", [ClockGuardian.get_server_date().strftime("%Y-%m-%d")])[0]
            firms_raw = query.get("firms", [""])[0]
            firms = [f.strip() for f in firms_raw.split(",") if f.strip()] or None

            client = ClientRepository.get_by_code(code, include_inactive=True)
            if not client:
                self._send_json({"success": False, "error": f"Client code '{code}' not found."})
                return

            try:
                as_at_parsed = parse_date(as_at)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400); return

            allowed_svcs = _user_scoped_services(user)
            txs = TransactionRepository.get_transactions_for_client(
                code, as_at_parsed.strftime("%Y-%m-%d"), firms, allowed_services=allowed_svcs
            )
            fifo = calculate_fifo_aging(txs, as_at_parsed)
            running_bal = 0.0
            display_txs = []
            for t in txs:
                running_bal += (float(t.get("dr") or 0.0) - float(t.get("cr") or 0.0))
                display_txs.append({**t, "running_bal": round(running_bal, 2)})

            self._send_json({
                "success": True, "client": client, "as_at_date": as_at,
                "transactions": display_txs, "fifo": fifo,
            })
            return

        elif path == "/api/statements/download":
            if not self._require_perm(user, "stmt_export"): return
            code = query.get("code", [""])[0]
            as_at = query.get("date", [ClockGuardian.get_server_date().strftime("%Y-%m-%d")])[0]
            firms = [f.strip() for f in query.get("firms", [""])[0].split(",") if f.strip()] or None
            try:
                allowed_svcs = _user_scoped_services(user)
                out_path = generate_statement_excel(code, as_at, firms, allowed_services=allowed_svcs)
                clean_name = f"{code.strip().upper()}_Statement_{parse_date(as_at).strftime('%Y%m%d')}.xlsx"
                self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=clean_name, delete_after=True)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        elif path == "/api/reports/aged-debtors":
            if not self._require_perm(user, "rep_view"): return
            try:
                date_str = query.get("date", [""])[0]
                norm_d = parse_date(date_str).strftime("%Y-%m-%d") if date_str else ""
                rows = ReportRepository.get_full_aged_debtors_report(norm_d, allowed_services=_user_scoped_services(user))
                self._send_json({"success": True, "rows": rows})
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/reports/bank-recon":
            if not self._require_perm(user, "rep_view"): return
            try:
                s_raw = query.get("start", [""])[0]
                e_raw = query.get("end", [""])[0]
                s_norm = parse_date(s_raw).strftime("%Y-%m-%d") if s_raw else ""
                e_norm = parse_date(e_raw).strftime("%Y-%m-%d") if e_raw else ""
                rows = ReportRepository.get_bank_reconciliation_report(s_norm, e_norm, allowed_services=_user_scoped_services(user))
                self._send_json({"success": True, "rows": rows})
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/reports/download-aged-debtors":
            if not self._require_perm(user, "rep_export"): return
            try:
                date_str = query.get("date", [""])[0]
                as_at = parse_date(date_str) if date_str else ClockGuardian.get_server_date()
                out_path = export_boss_aged_debtors_excel(as_at.strftime("%Y-%m-%d"), allowed_services=_user_scoped_services(user))
                self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=f"Boss_Aged_Debtors_Report_{as_at.strftime('%Y%m%d')}.xlsx", delete_after=True)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        elif path == "/api/reports/download-bank-recon":
            if not self._require_perm(user, "rep_export"): return
            try:
                s_raw = query.get("start", [""])[0]
                e_raw = query.get("end", [""])[0]
                s_norm = parse_date(s_raw).strftime("%Y-%m-%d") if s_raw else ""
                e_norm = parse_date(e_raw).strftime("%Y-%m-%d") if e_raw else ""
                out_path = export_bank_reconciliation_excel(s_norm, e_norm, allowed_services=_user_scoped_services(user))
                srv_d = ClockGuardian.get_server_date().strftime("%Y%m%d")
                self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=f"Bank_Reconciliation_Report_{srv_d}.xlsx", delete_after=True)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        elif path == "/api/reports/download-ledger":
            if not self._require_perm(user, "tx_export"): return
            try:
                svc_q = query.get("service", [""])[0]
                out_path = export_master_ledger_excel(
                    search=query.get("q", [""])[0],
                    service_code=svc_q,
                    firm_code=query.get("firm", [""])[0],
                    tx_type=query.get("type", [""])[0],
                    start_date=query.get("start", [""])[0],
                    end_date=query.get("end", [""])[0],
                    allowed_services=user.get("allowed_services_list", ["ALL"]),
                    include_voided=(query.get("voided", ["0"])[0] == "1"),
                )
                tag = f"_{svc_q.upper()}" if svc_q else ""
                srv_d = ClockGuardian.get_server_date().strftime("%Y%m%d")
                self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=f"Billing_Ledger{tag}_Export_{srv_d}.xlsx", delete_after=True)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        elif path == "/api/excel/export-client-master":
            if not self._require_perm(user, "clients_export"): return
            try:
                out_path = export_client_master_excel(allowed_services=_user_scoped_services(user))
                srv_d = ClockGuardian.get_server_date().strftime("%Y%m%d")
                self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=f"CLIENT_MASTER_EXPORT_{srv_d}.xlsx", delete_after=True)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        # --- FILES & TEMPLATES CENTER ---
        elif path == "/api/resources/catalog":
            all_depts = DepartmentRepository.get_all(include_inactive=False)
            allowed = user.get("allowed_services_list", [])
            visible_depts = all_depts if (user.get("is_admin") or "ALL" in allowed) else [d for d in all_depts if d["code"].upper() in allowed]
            self._send_json({
                "success": True,
                "departments": visible_depts,
                "companies": CompanyRepository.get_all(include_inactive=False),
                "permissions": user.get("permissions", {}),
                "is_admin": bool(user.get("is_admin")),
                "client_count": ClientRepository.get_count(),
            })
            return

        elif path == "/api/excel/templates/client-master":
            if not self._require_perm(user, "tpl_download"): return
            out_path = generate_client_master_template(unique_temp=True)
            self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name="Template Client Master.xlsx", delete_after=True)
            return

        elif path == "/api/excel/templates/department-billing":
            if not self._require_perm(user, "tpl_download"): return
            svc = query.get("service", [None])[0]
            svc_up = (svc or "").strip().upper()
            if svc_up == "ALL":
                if not (user.get("is_admin") or "ALL" in user.get("allowed_services_list", [])):
                    self._send_json({"success": False, "error": "Permission Denied: 'ALL' departments access required."}, status=403); return
                dl_name = "Template Invoice - All Departments.xlsx"
            elif svc_up and svc_up != "STANDARD":
                if not user_can_access_service(user, svc_up):
                    self._send_json({"success": False, "error": f"Permission Denied: no folder access to department '{svc_up}'."}, status=403); return
                dl_name = f"Template Invoice - {svc_up}.xlsx"
            else:
                dl_name = "Template Invoice.xlsx"
            out_path = generate_department_billing_template(svc, unique_temp=True)
            self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=dl_name, delete_after=True)
            return

        elif path == "/api/excel/templates/all-zip":
            if not self._require_perm(user, "tpl_download"): return
            allowed = _user_scoped_services(user)
            out_path = generate_all_templates_zip(allowed_services=allowed, unique_temp=True)
            self._send_file(out_path, mime_type="application/zip", as_attachment=True, download_name="Template Invoice Pack.zip", delete_after=True)
            return

        elif path == "/api/excel/samples/client-master":
            if not self._require_perm(user, "tpl_download"): return
            out_path = generate_sample_training_client_master(unique_temp=True)
            self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name="Sample Client Master.xlsx", delete_after=True)
            return

        elif path == "/api/excel/samples/billing":
            if not self._require_perm(user, "tpl_download"): return
            out_path = generate_sample_training_billing_sheet(unique_temp=True)
            self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name="Sample Template Invoice.xlsx", delete_after=True)
            return

        elif path == "/api/docs/download":
            fname = os.path.basename(query.get("file", ["USER_GUIDE.txt"])[0])
            allowed_docs = {"USER_GUIDE.txt", "ADMIN_GUIDE.txt", "MAINTAINER_GUIDE.txt", "README.md"}
            if fname not in allowed_docs:
                self.send_error(403, "Forbidden document"); return
            if fname in ("ADMIN_GUIDE.txt", "MAINTAINER_GUIDE.txt") and not user.get("is_admin"):
                self.send_error(403, "Administrator access required"); return
            cand1 = os.path.join(DOCS_DIR, fname)
            cand2 = os.path.join(BASE_DIR, fname)
            self._send_file(cand1 if os.path.exists(cand1) else cand2, mime_type="text/plain; charset=utf-8", as_attachment=True)
            return

        # --- ADMIN SECURITY, INTEGRITY, IMPORT BATCHES & FULL READABLE DATABOOK ---
        elif path == "/api/settings/storage-info":
            if not self._require_admin(user): return
            self._send_json({
                "success": True,
                "storage": get_storage_diagnostics(),
                "general": SystemSettingsRepository.get_general_settings(),
            })
            return

        elif path == "/api/settings/verify-integrity":
            if not self._require_admin(user): return
            self._send_json({"success": True, "integrity": verify_database_and_audit_integrity()})
            return

        elif path == "/api/settings/export-full-databook":
            if not self._require_admin(user): return
            try:
                out_path = export_full_readable_databook_excel()
                srv_d = ClockGuardian.get_server_date().strftime("%Y%m%d")
                dl_name = f"FULL_READABLE_MASTER_DATABOOK_{srv_d}.xlsx"
                AuditRepository.append_log(user["username"], "FULL_DATABOOK_EXPORTED", dl_name)
                self._send_file(out_path, mime_type=XLSX_MIME, as_attachment=True, download_name=dl_name, delete_after=True)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        elif path == "/api/import-batches":
            if not self._require_admin(user): return
            self._send_json({"success": True, "batches": ImportBatchRepository.get_recent(limit=25)})
            return

        elif path == "/api/settings/presets":
            if not self._require_admin(user): return
            self._send_json({"success": True, "slots": PresetRepository.get_slots_info()})
            return

        elif path == "/api/settings/backups":
            if not self._require_admin(user): return
            self._send_json({"success": True, "backups": list_backups()})
            return

        elif path == "/api/settings/backups/download":
            if not self._require_admin(user): return
            fname = os.path.basename(query.get("file", [""])[0])
            if not (fname.endswith(".zip") or fname.endswith(".ebak")):
                self.send_error(400, "Invalid backup filename"); return
            if fname.startswith("Decrypted_"):
                mem_zip = _pop_decrypted_vault(fname, user["username"])
                if mem_zip is None:
                    self.send_error(404, "Unlocked vault expired or already downloaded."); return
                self._send_bytes(mem_zip, mime_type="application/zip", as_attachment=True, download_name=fname)
                return
            self._send_file(os.path.join(BACKUP_DIR, fname), mime_type="application/octet-stream", as_attachment=True)
            return

        elif path == "/api/settings/audit-logs":
            if not self._require_admin(user): return
            try:
                limit = _parse_int_param(query, "limit", default=100, min_val=1, max_val=5000)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400); return
            self._send_json({"success": True, "logs": AuditRepository.get_recent(limit=limit)})
            return

        self.send_error(404, "Endpoint Not Found")

    # --- POST HANDLER ---
    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        content_type = self.headers.get("Content-Type", "")
        try:
            content_length = int(self.headers.get("Content-Length", 0))
        except ValueError:
            self._send_json({"success": False, "error": "Invalid Content-Length header."}, status=400)
            return
        if content_length < 0 or content_length > MAX_POST_BYTES:
            self._send_json(
                {"success": False, "error": "Payload Too Large: maximum allowed upload/request size is 25 MB."},
                status=413
            )
            return
        body = self.rfile.read(content_length)

        if path == "/api/login":
            try:
                data = json.loads(body.decode("utf-8"))
                ident = str(data.get("username", "")).strip()
                client_ip = self.client_address[0] if self.client_address else "unknown"
                wait_sec = _check_login_rate_limit(client_ip, ident)
                if wait_sec > 0:
                    self._send_json(
                        {"success": False, "error": f"Too many failed login attempts. Try again in {wait_sec} seconds."},
                        status=429
                    )
                    return

                user = verify_credentials(ident, data.get("password", ""))
                if user:
                    _clear_login_failures(client_ip, ident)
                    token = create_session(user["username"])
                    cookie = f"session_token={token}; Path=/; HttpOnly; SameSite=Lax"
                    AuditRepository.append_log(user["username"], "LOGIN_SUCCESS", "LAN_WEB")
                    self._send_json({"success": True, "user": user}, cookie=cookie)
                else:
                    _, locked = _record_login_failure(client_ip, ident)
                    if locked:
                        self._send_json(
                            {"success": False, "error": "Too many failed login attempts. Login temporarily locked for 5 minutes."},
                            status=429
                        )
                    else:
                        self._send_json({"success": False, "error": "Invalid Username/Staff ID or Security PIN."}, status=401)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        user = self._get_user()
        if not user:
            self._send_json({"success": False, "error": "Unauthorized session.", "auth_required": True}, status=401)
            return
        if not self._check_same_origin():
            return

        if path == "/api/logout":
            destroy_session(self._get_cookie("session_token"))
            self._send_json({"success": True}, cookie="session_token=; Path=/; Expires=Thu, 01 Jan 1970 00:00:00 GMT")
            return

        # --- PERSONAL DISPLAY SETTINGS & SLOTS 1/2/3 (FOR ALL USERS!) ---
        elif path == "/api/user/preferences":
            try:
                data = json.loads(body.decode("utf-8"))
                prefs = UserRepository.update_personal_preferences(
                    username=user["username"],
                    action=data.get("action", "save"),
                    font_scale=str(data.get("font_scale", "100")),
                    density=data.get("density", "comfortable"),
                    theme=data.get("theme", "clean"),
                    slot=int(data["slot"]) if data.get("slot") else None,
                    slot_label=data.get("slot_label", ""),
                )
                self._send_json({"success": True, "preferences": prefs})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        # --- CLIENT MASTER & CUSTOM COLUMNS ---
        elif path == "/api/clients":
            try:
                data = json.loads(body.decode("utf-8"))
                code_in = (data.get("code") or "").strip()
                existing = ClientRepository.get_by_code(code_in, include_inactive=True) if code_in else None
                if not existing and data.get("name"):
                    existing = ClientRepository.get_by_name(data["name"], include_inactive=True)

                req_perm = "clients_edit" if existing else "clients_add"
                if not self._require_perm(user, req_perm): return

                res = ClientRepository.save_or_update(
                    code=code_in,
                    name=data.get("name", ""),
                    co_new=data.get("co_new", ""),
                    attn=data.get("attn", ""),
                    address=data.get("address", ""),
                    phone=data.get("phone", ""),
                    email=data.get("email", ""),
                    custom_fields=data.get("custom_fields", {}),
                )
                AuditRepository.append_log(user["username"], f"CLIENT_{res['action'].upper()}", res["code"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/clients/deactivate":
            if not self._require_perm(user, "clients_delete"): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = ClientRepository.deactivate_client(data.get("code", ""))
                AuditRepository.append_log(user["username"], "CLIENT_DEACTIVATED", res["code"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/client-columns":
            if not self._require_perm(user, "clients_columns"): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = ClientCustomColumnRepository.save_column(
                    col_id=data.get("id"),
                    col_label=data.get("col_label", ""),
                    placeholder=data.get("placeholder", ""),
                    show_in_table=bool(data.get("show_in_table", True)),
                    is_active=bool(data.get("is_active", True)),
                )
                AuditRepository.append_log(user["username"], "CUSTOM_COLUMN_SAVED", res["col_label"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/client-columns/delete":
            if not self._require_perm(user, "clients_columns"): return
            try:
                data = json.loads(body.decode("utf-8"))
                ClientCustomColumnRepository.delete_column(int(data["id"]))
                AuditRepository.append_log(user["username"], "CUSTOM_COLUMN_DELETED", str(data["id"]))
                self._send_json({"success": True})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        # --- BILLING & LEDGER ---
        elif path == "/api/billing":
            try:
                data = json.loads(body.decode("utf-8"))
                srv = data.get("service_code", "").strip().upper()
                if not self._require_perm(user, "tx_add", srv): return

                tx_id = TransactionRepository.add_transaction(
                    client_code=data["client_code"],
                    tx_date=data["tx_date"],
                    firm_code=data["firm_code"],
                    service_code=srv,
                    tx_type=data["tx_type"],
                    ref_no=data["ref_no"],
                    particular=data.get("particular", ""),
                    dr=float(data.get("dr") or 0.0),
                    cr=float(data.get("cr") or 0.0),
                    bank_account=data.get("bank_account", ""),
                    remark=data.get("remark", ""),
                    created_by=user["username"]
                )
                AuditRepository.append_log(user["username"], "TRANSACTION_ADDED", data["ref_no"], f"Dept:{srv} Dr:{data.get('dr')} Cr:{data.get('cr')}")
                self._send_json({"success": True, "id": tx_id})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/transactions/update":
            try:
                data = json.loads(body.decode("utf-8"))
                tx_id = int(data["id"])
                existing = TransactionRepository.get_by_id(tx_id)
                if not existing:
                    self._send_json({"success": False, "error": "Transaction not found."}, status=404); return

                target_srv = data.get("service_code", existing["service_code"]).strip().upper()
                can_any = has_permission(user, "tx_edit_any", existing["service_code"]) and user_can_access_service(user, target_srv)
                can_own = (
                    has_permission(user, "tx_edit_own", existing["service_code"])
                    and user_can_access_service(user, target_srv)
                    and (existing.get("created_by") or "").lower() == user["username"].lower()
                )
                if not (can_any or can_own):
                    self._send_json({"success": False, "error": "Permission Denied: You cannot edit this transaction."}, status=403); return

                res = TransactionRepository.update_transaction(
                    tx_id=tx_id, client_code=data["client_code"], tx_date=data["tx_date"],
                    firm_code=data["firm_code"], service_code=target_srv, tx_type=data["tx_type"],
                    ref_no=data["ref_no"], particular=data.get("particular", ""),
                    dr=float(data.get("dr") or 0.0), cr=float(data.get("cr") or 0.0),
                    bank_account=data.get("bank_account", ""), remark=data.get("remark", ""),
                    updated_by=user["username"]
                )
                AuditRepository.append_log(user["username"], "TRANSACTION_UPDATED", res["ref_no"], f"ID:{tx_id}")
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/transactions/void":
            try:
                data = json.loads(body.decode("utf-8"))
                tx_id = int(data["id"])
                existing = TransactionRepository.get_by_id(tx_id)
                if not existing:
                    self._send_json({"success": False, "error": "Transaction not found."}, status=404); return

                if not has_permission(user, "tx_delete", existing["service_code"]):
                    self._send_json({"success": False, "error": "Permission Denied: 'Delete / Void' permission required."}, status=403); return

                force_hard = bool(data.get("hard_delete")) and bool(user.get("is_admin"))
                res = TransactionRepository.void_or_delete_transaction(tx_id, user["username"], data.get("reason", ""), force_hard)
                AuditRepository.append_log(user["username"], f"TRANSACTION_{res['mode'].upper()}", res["ref_no"], data.get("reason", ""))
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/transactions/restore":
            try:
                data = json.loads(body.decode("utf-8"))
                tx_id = int(data["id"])
                existing = TransactionRepository.get_by_id(tx_id)
                if not existing:
                    self._send_json({"success": False, "error": "Transaction not found."}, status=404); return
                if not self._require_perm(user, "tx_delete", existing["service_code"]): return
                res = TransactionRepository.restore_voided_transaction(tx_id, user["username"])
                AuditRepository.append_log(user["username"], "TRANSACTION_RESTORED", res["ref_no"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        # --- SMART 2-STEP EXCEL DIFF APPLY & BATCH UNDO ---
        elif path == "/api/excel/apply-client-master":
            if not self._require_perm(user, "clients_import"): return
            try:
                data = json.loads(body.decode("utf-8"))
                staged, err_st, err_msg = _pop_pending_diff(data.get("preview_id", ""), user["username"])
                if not staged:
                    self._send_json({"success": False, "error": err_msg}, status=err_st); return
                if staged.get("type") != "CLIENTS":
                    self._send_json({"success": False, "error": "Invalid preview token type."}, status=400); return

                res = apply_client_master_diff(
                    changes=staged["changes"],
                    selected_ids=data.get("selected_ids"),
                    new_custom_columns=staged.get("new_custom_columns", []),
                    filename=staged["filename"],
                    username=user["username"],
                    can_add=has_permission(user, "clients_add"),
                    can_edit=has_permission(user, "clients_edit"),
                    can_delete=has_permission(user, "clients_delete"),
                    can_manage_cols=has_permission(user, "clients_columns"),
                )
                self._send_json(res)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/excel/apply-billing-sheet":
            if not self._require_perm(user, "tx_import"): return
            try:
                data = json.loads(body.decode("utf-8"))
                staged, err_st, err_msg = _pop_pending_diff(data.get("preview_id", ""), user["username"])
                if not staged:
                    self._send_json({"success": False, "error": err_msg}, status=err_st); return
                if staged.get("type") != "BILLING":
                    self._send_json({"success": False, "error": "Invalid preview token type."}, status=400); return
                if staged.get("errors"):
                    self._send_json({
                        "success": False,
                        "error": f"Cannot apply billing sheet containing {len(staged['errors'])} invalid row error(s). Fix them in Excel and re-upload.",
                        "errors": staged["errors"],
                    }, status=400)
                    return

                allowed = _user_scoped_services(user)
                res = apply_billing_sheet_diff(
                    changes=staged["changes"],
                    selected_ids=data.get("selected_ids"),
                    filename=staged["filename"],
                    username=user["username"],
                    can_add=has_permission(user, "tx_add"),
                    can_edit_own=has_permission(user, "tx_edit_own"),
                    can_edit_any=has_permission(user, "tx_edit_any"),
                    can_delete=has_permission(user, "tx_delete"),
                    allowed_services=allowed,
                    can_add_client=has_permission(user, "clients_add"),
                )
                self._send_json(res)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/import-batches/undo":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = ImportBatchRepository.undo_batch(int(data["batch_id"]), user["username"])
                AuditRepository.append_log(user["username"], "IMPORT_BATCH_UNDONE", f"Batch #{res['batch_id']} ({res['filename']})")
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/statements/batch":
            if not self._require_perm(user, "stmt_export"): return
            try:
                data = json.loads(body.decode("utf-8"))
                client_codes = data.get("client_codes", [])
                if not client_codes:
                    self._send_json({"success": False, "error": "No clients selected."}, status=400); return
                as_at = data.get("as_at_date", ClockGuardian.get_server_date().strftime("%Y-%m-%d"))
                allowed_svcs = _user_scoped_services(user)
                zip_path = generate_batch_statements_zip(client_codes, as_at, data.get("firms"), allowed_services=allowed_svcs)
                AuditRepository.append_log(user["username"], "BATCH_STATEMENTS_GENERATED", f"{len(client_codes)} clients")
                dl_name = f"Statements_Batch_{parse_date(as_at).strftime('%Y%m%d')}.zip"
                self._send_file(zip_path, mime_type="application/zip", as_attachment=True, download_name=dl_name, delete_after=True)
            except ValueError as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        # --- ADMIN SETTINGS, ENCRYPTED VAULT & USERS ---
        elif path == "/api/settings/change-pin":
            try:
                data = json.loads(body.decode("utf-8"))
                target_u = (data.get("username") or user["username"]).strip().lower()
                if not user.get("is_admin", False) and target_u != user["username"].lower():
                    self._send_json({"success": False, "error": "Access Denied."}, status=403); return
                ok, msg = change_user_password(target_u, data.get("new_password", ""), data.get("current_password", ""), user)
                if ok:
                    AuditRepository.append_log(user["username"], "USER_PIN_CHANGED", target_u)
                    self._send_json({"success": True, "message": msg})
                else:
                    self._send_json({"success": False, "error": msg}, status=400)
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/users":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = UserRepository.save_user(
                    user_id=data.get("id"), username=data.get("username", ""),
                    display_name=data.get("display_name", ""), staff_id=data.get("staff_id", ""),
                    is_admin=bool(data.get("is_admin", False)), is_active=bool(data.get("is_active", True)),
                    allowed_services=data.get("allowed_services", ""), permissions=data.get("permissions", {}),
                    new_pin=data.get("new_pin", "")
                )
                AuditRepository.append_log(user["username"], f"USER_{res['action'].upper()}", res["username"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/users/delete":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                uid = int(data["id"])
                if uid == user["id"]:
                    self._send_json({"success": False, "error": "Cannot delete your own active account."}, status=400); return
                UserRepository.delete_user(uid)
                AuditRepository.append_log(user["username"], "USER_DELETED", f"ID:{uid}")
                self._send_json({"success": True})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/companies":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = CompanyRepository.save_company(
                    data.get("code", ""), data.get("name", ""), data.get("reg_no", ""),
                    data.get("address", ""), data.get("phone", ""), data.get("email", ""), data.get("is_active", 1)
                )
                AuditRepository.append_log(user["username"], "COMPANY_SAVED", res["code"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/banks":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = BankRepository.save_bank(
                    data.get("id"), data.get("firm_code", "CO1"), data.get("bank_name", ""),
                    data.get("account_no", ""), data.get("account_name", ""), data.get("label", ""), data.get("is_active", 1)
                )
                AuditRepository.append_log(user["username"], "BANK_SAVED", res["label"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/banks/delete":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                BankRepository.delete_bank(int(data["id"]))
                AuditRepository.append_log(user["username"], "BANK_DELETED", str(data["id"]))
                self._send_json({"success": True})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/departments":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = DepartmentRepository.save_department(
                    data.get("code", ""), data.get("name", ""), data.get("firm_code", "CO1"),
                    data.get("ref_prefix_inv", ""), data.get("ref_prefix_cn", ""), data.get("ref_prefix_col", ""),
                    data.get("ref_mode", "YYYYMM_2"), data.get("default_particular", ""), data.get("is_active", 1)
                )
                AuditRepository.append_log(user["username"], "DEPARTMENT_SAVED", res["code"])
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/year-override":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                yr_val = str(data.get("year") or "").strip()
                if yr_val:
                    ClockGuardian.set_accounting_year_override(int(yr_val))
                    SystemSettingsRepository.set("accounting_year_override", yr_val)
                    AuditRepository.append_log(user["username"], "YEAR_OVERRIDE_SET", yr_val)
                    self._send_json({"success": True, "message": f"Accounting Year Override set to {yr_val}"})
                else:
                    ClockGuardian.set_accounting_year_override(None)
                    SystemSettingsRepository.set("accounting_year_override", "")
                    AuditRepository.append_log(user["username"], "YEAR_OVERRIDE_CLEARED")
                    self._send_json({"success": True, "message": "Accounting Year Override cleared."})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/general":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                if "tx_delete_mode" in data:
                    mode = data["tx_delete_mode"]
                    if mode not in ("soft_void", "hard_delete"):
                        raise ValueError("Invalid tx_delete_mode")
                    SystemSettingsRepository.set("tx_delete_mode", mode)
                if "brand_title" in data:
                    SystemSettingsRepository.set_brand_info(data.get("brand_title", ""), data.get("brand_subtitle", ""))
                AuditRepository.append_log(user["username"], "GENERAL_SETTINGS_UPDATED")
                self._send_json({"success": True, "general": SystemSettingsRepository.get_general_settings()})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/server-config":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                cfg = save_server_config(port=data.get("port"), custom_data_dir=data.get("custom_data_dir"))
                AuditRepository.append_log(user["username"], "SERVER_CONFIG_SAVED", cfg.get("custom_data_dir") or "DEFAULT_DATA_DIR")
                base_msg = "Server folder & port saved to server_config.json. Restart server to apply new path/port."
                if cfg.get("warning"):
                    base_msg = f"{base_msg}\n\nWARNING: {cfg['warning']}"
                self._send_json({
                    "success": True, "config": cfg,
                    "warning": cfg.get("warning", ""),
                    "message": base_msg
                })
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/presets/save":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = PresetRepository.save_slot(int(data.get("slot", 1)), data.get("label", ""), user["username"])
                AuditRepository.append_log(user["username"], "PRESET_SAVED", f"Slot {res['slot']}: {res['label']}")
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/presets/load":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                res = PresetRepository.load_slot(int(data.get("slot", 1)))
                AuditRepository.append_log(user["username"], "PRESET_LOADED", f"Slot {res['slot']}: {res.get('label')}")
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/restore-defaults":
            if not self._require_admin(user): return
            try:
                bk = create_system_backup(username=f"{user['username']}_PRE_RESTORE")
                if not bk.get("success"):
                    self._send_json({"success": False, "error": f"Pre-restore safety backup failed ({bk.get('error', 'unknown')}). Operation aborted."}, status=500); return
                res = PresetRepository.restore_factory_defaults()
                AuditRepository.append_log(user["username"], "FACTORY_SETTINGS_RESTORED")
                self._send_json({"success": True, "message": "Settings restored to factory defaults (backup created; client & transaction data preserved).", **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/sample-data":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                action = data.get("action", "")
                bk = create_system_backup(username=f"{user['username']}_PRE_{action.upper()}")
                if not bk.get("success"):
                    self._send_json({"success": False, "error": f"Safety backup failed ({bk.get('error', 'unknown')}). Operation aborted."}, status=500); return
                res = PresetRepository.manage_sample_data(action, user["username"])
                AuditRepository.append_log(user["username"], f"DATA_{action.upper()}")
                self._send_json({"success": True, **res})
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        elif path == "/api/settings/backup":
            if not self._require_admin(user): return
            try:
                self._send_json(create_system_backup(username=user["username"]))
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=500)
            return

        elif path == "/api/settings/encrypted-backup":
            if not self._require_admin(user): return
            try:
                data = json.loads(body.decode("utf-8"))
                ebak_path = create_encrypted_backup_file(data.get("passphrase", ""), username=user["username"])
                self._send_json({
                    "success": True,
                    "filename": os.path.basename(ebak_path),
                    "size_bytes": os.path.getsize(ebak_path),
                })
            except Exception as e:
                self._send_json({"success": False, "error": str(e)}, status=400)
            return

        # --- MULTIPART UPLOADS (Smart Preview Diffs + Direct Uploads + Encrypted Vault Unlock) ---
        elif "multipart/form-data" in content_type:
            if "boundary=" not in content_type:
                self._send_json({"success": False, "error": "Malformed multipart request: missing boundary parameter."}, status=400)
                return
            raw_b = content_type.split("boundary=", 1)[1].split(";")[0].strip().strip('"').strip("'")
            if not raw_b:
                self._send_json({"success": False, "error": "Malformed multipart request: empty boundary parameter."}, status=400)
                return
            fields, files = _parse_multipart(body, raw_b.encode("utf-8"))

            if path == "/api/excel/preview-client-master":
                if not self._require_perm(user, "clients_import"): return
                if "file" not in files:
                    self._send_json({"success": False, "error": "No file uploaded."}, status=400); return
                fname, fbytes = files["file"]
                saved_path = os.path.join(UPLOADS_DIR, f"preview_cm_{datetime.datetime.now().strftime('%Y%m%d%H%M%S_%f')}_{secrets.token_hex(4)}.xlsx")
                try:
                    with open(saved_path, "wb") as f:
                        f.write(fbytes)
                    detect_del = fields.get("detect_missing") == "1" and has_permission(user, "clients_delete")
                    prev = preview_client_master_diff(saved_path, detect_missing_deletes=detect_del)
                finally:
                    try:
                        if os.path.exists(saved_path):
                            os.remove(saved_path)
                    except Exception:
                        pass
                if not prev.get("success"):
                    self._send_json(prev, status=400); return
                token = _store_pending_diff(user["username"], {
                    "type": "CLIENTS",
                    "filename": fname,
                    "changes": prev["changes"],
                    "new_custom_columns": prev["summary"].get("new_custom_columns", []),
                })
                self._send_json({
                    **prev,
                    "preview_id": token,
                    "filename": fname,
                    "user_caps": {
                        "can_add": has_permission(user, "clients_add"),
                        "can_edit": has_permission(user, "clients_edit"),
                        "can_delete": has_permission(user, "clients_delete"),
                    }
                })
                return

            elif path == "/api/excel/preview-billing-sheet":
                if not self._require_perm(user, "tx_import"): return
                if "file" not in files:
                    self._send_json({"success": False, "error": "No file uploaded."}, status=400); return
                fname, fbytes = files["file"]
                firm = fields.get("firm_code", "CO1")
                service = fields.get("service_code", "AR")
                saved_path = os.path.join(UPLOADS_DIR, f"preview_bill_{datetime.datetime.now().strftime('%Y%m%d%H%M%S_%f')}_{secrets.token_hex(4)}.xlsx")
                try:
                    with open(saved_path, "wb") as f:
                        f.write(fbytes)
                    allowed = _user_scoped_services(user)
                    detect_del = fields.get("detect_missing") == "1" and has_permission(user, "tx_delete")
                    prev = preview_billing_sheet_diff(saved_path, firm, service, allowed, detect_missing_deletes=detect_del)
                finally:
                    try:
                        if os.path.exists(saved_path):
                            os.remove(saved_path)
                    except Exception:
                        pass
                if not prev.get("success"):
                    self._send_json(prev, status=400); return
                token = _store_pending_diff(user["username"], {
                    "type": "BILLING",
                    "filename": fname,
                    "changes": prev["changes"],
                    "errors": prev.get("errors", []),
                })
                self._send_json({
                    **prev,
                    "preview_id": token,
                    "filename": fname,
                    "user_caps": {
                        "can_add": has_permission(user, "tx_add"),
                        "can_edit": has_permission(user, "tx_edit_any") or has_permission(user, "tx_edit_own"),
                        "can_delete": has_permission(user, "tx_delete"),
                    }
                })
                return

            elif path == "/api/excel/upload-client-master":
                if not self._require_perm(user, "clients_import"): return
                if "file" not in files:
                    self._send_json({"success": False, "error": "No file uploaded."}, status=400); return
                fname, fbytes = files["file"]
                saved_path = os.path.join(UPLOADS_DIR, f"cm_upload_{datetime.datetime.now().strftime('%Y%m%d%H%M%S_%f')}_{secrets.token_hex(4)}.xlsx")
                try:
                    with open(saved_path, "wb") as f:
                        f.write(fbytes)
                    sync_b = bool(user.get("is_admin")) and fields.get("sync_banks") == "1"
                    res = import_client_master_file(
                        saved_path, username=user["username"], sync_banks=sync_b,
                        can_add=has_permission(user, "clients_add"),
                        can_edit=has_permission(user, "clients_edit"),
                        can_delete=has_permission(user, "clients_delete"),
                        can_manage_cols=has_permission(user, "clients_columns"),
                    )
                    self._send_json(res, status=200 if res.get("success") else 400)
                except Exception as e:
                    self._send_json({"success": False, "error": str(e)}, status=400)
                finally:
                    try:
                        if os.path.exists(saved_path):
                            os.remove(saved_path)
                    except Exception:
                        pass
                return

            elif path == "/api/excel/upload-billing-sheet":
                if not self._require_perm(user, "tx_import"): return
                if "file" not in files:
                    self._send_json({"success": False, "error": "No file uploaded."}, status=400); return
                fname, fbytes = files["file"]
                firm = fields.get("firm_code", "CO1")
                service = fields.get("service_code", "AR")
                saved_path = os.path.join(UPLOADS_DIR, f"{firm}_{service}_upload_{datetime.datetime.now().strftime('%Y%m%d%H%M%S_%f')}_{secrets.token_hex(4)}.xlsx")
                try:
                    with open(saved_path, "wb") as f:
                        f.write(fbytes)
                    allowed = _user_scoped_services(user)
                    res = import_department_billing_file(
                        saved_path, firm, service, user["username"], allowed,
                        can_add=has_permission(user, "tx_add"),
                        can_edit_own=has_permission(user, "tx_edit_own"),
                        can_edit_any=has_permission(user, "tx_edit_any"),
                        can_delete=has_permission(user, "tx_delete"),
                        can_add_client=has_permission(user, "clients_add"),
                    )
                    self._send_json(res, status=200 if res.get("success") else 400)
                except Exception as e:
                    self._send_json({"success": False, "error": str(e)}, status=400)
                finally:
                    try:
                        if os.path.exists(saved_path):
                            os.remove(saved_path)
                    except Exception:
                        pass
                return

            elif path == "/api/settings/decrypt-vault":
                if not self._require_admin(user): return
                if "file" not in files:
                    self._send_json({"success": False, "error": "No .ebak file uploaded."}, status=400); return
                fname, fbytes = files["file"]
                passphrase = fields.get("passphrase", "")
                try:
                    zip_bytes = decrypt_vault_bytes(fbytes, passphrase)
                    mem_fname = _store_decrypted_vault(user["username"], zip_bytes)
                    AuditRepository.append_log(user["username"], "ENCRYPTED_VAULT_DECRYPTED", fname)
                    self._send_json({
                        "success": True,
                        "decrypted_filename": mem_fname,
                        "size_kb": round(len(zip_bytes) / 1024, 1),
                        "message": "Passphrase verified & authentic! Click Download Unlocked ZIP (one-time download; no plaintext copy kept on disk)."
                    })
                except Exception as e:
                    self._send_json({"success": False, "error": str(e)}, status=400)
                return

        self.send_error(404, "Endpoint Not Found")


class ThreadedBillingServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def run_server(host: str = SERVER_HOST, port: int = SERVER_PORT):
    init_database()
    brand = SystemSettingsRepository.get_brand_info()
    lan_ip = get_lan_ip()

    print("=" * 65)
    print(f"  {brand['brand_title'].upper()} — OFFLINE LAN SERVER")
    print("  100% Offline | Multi-Department Consolidation | ACID SQLite")
    print("=" * 65)

    server = ThreadedBillingServer((host, port), BillingRequestHandler)
    print(f"[*] Database: {DB_PATH}")
    print(f"[*] Server running on port {port}")
    print(f"[*] Access Locally:       http://localhost:{port}")
    print(f"[*] Access via Office LAN: http://{lan_ip}:{port}")
    print("=" * 65)
    print("Press Ctrl+C to stop the server.\n")

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping server...")
        server.server_close()
