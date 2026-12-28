"""
app_config.py — Application Configuration for Billing & Statement Server
Supports 100% offline LAN operation across Windows (7/10/11), macOS, and Linux.
"""
import os
import sys
import json
import socket
from typing import Optional, Dict, Any

# Base application paths
if getattr(sys, "frozen", False):
    EXE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    BUNDLE_DIR = getattr(sys, "_MEIPASS", EXE_DIR)
    BASE_DIR = EXE_DIR
    STATIC_DIR = os.path.join(BUNDLE_DIR, "web", "static")
    TEMPLATES_DIR = os.path.join(BUNDLE_DIR, "web", "templates")
    _bundle_docs = os.path.join(BUNDLE_DIR, "docs")
    DOCS_DIR = _bundle_docs if os.path.isdir(_bundle_docs) else os.path.join(BASE_DIR, "docs")
else:
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    STATIC_DIR = os.path.join(BASE_DIR, "web", "static")
    TEMPLATES_DIR = os.path.join(BASE_DIR, "web", "templates")
    DOCS_DIR = os.path.join(BASE_DIR, "docs")

# Network and storage configuration file
CONFIG_JSON_PATH = os.path.join(BASE_DIR, "server_config.json")
_default_port = 8888
_default_host = "0.0.0.0"
_custom_data_dir = None

def load_raw_server_config() -> Dict[str, Any]:
    if os.path.exists(CONFIG_JSON_PATH):
        try:
            with open(CONFIG_JSON_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {"port": _default_port, "host": _default_host, "custom_data_dir": ""}

_cfg = load_raw_server_config()
_default_port = int(_cfg.get("port", _default_port))
_default_host = str(_cfg.get("host", _default_host) or "0.0.0.0")
_raw_custom_dir = str(_cfg.get("custom_data_dir") or "").strip()

if _raw_custom_dir:
    try:
        os.makedirs(_raw_custom_dir, exist_ok=True)
        if os.path.isdir(_raw_custom_dir):
            _custom_data_dir = os.path.abspath(_raw_custom_dir)
    except Exception:
        _custom_data_dir = None

# Data directories (defaults to BASE_DIR/data or configured central server folder)
DATA_DIR = _custom_data_dir if _custom_data_dir else os.path.join(BASE_DIR, "data")
BACKUP_DIR = os.path.join(DATA_DIR, "_backups")
DB_PATH = os.path.join(DATA_DIR, "billing_master.db")
EXCEL_EXPORTS_DIR = os.path.join(DATA_DIR, "exports")
UPLOADS_DIR = os.path.join(DATA_DIR, "uploads")
TEMPLATES_STORAGE_DIR = os.path.join(DATA_DIR, "templates")

SERVER_HOST = os.environ.get("BILLING_SERVER_HOST", _default_host)
SERVER_PORT = int(os.environ.get("BILLING_SERVER_PORT", _default_port))

SESSION_TIMEOUT_MINUTES = 240
SECRET_KEY = os.environ.get("BILLING_SECRET_KEY", "BILLING_DESK_LAN_DEFAULT_KEY")

for d in (DATA_DIR, BACKUP_DIR, EXCEL_EXPORTS_DIR, UPLOADS_DIR, TEMPLATES_STORAGE_DIR):
    os.makedirs(d, exist_ok=True)


def save_server_config(port: Optional[int] = None, custom_data_dir: Optional[str] = None) -> Dict[str, Any]:
    """Saves port and/or custom central server data folder into server_config.json."""
    cfg = load_raw_server_config()
    warning = ""
    if port is not None:
        p = int(port)
        if p < 1024 or p > 65535:
            raise ValueError("Port must be between 1024 and 65535.")
        cfg["port"] = p
    if custom_data_dir is not None:
        clean_dir = custom_data_dir.strip()
        if clean_dir:
            abs_dir = os.path.abspath(clean_dir)
            os.makedirs(abs_dir, exist_ok=True)
            cfg["custom_data_dir"] = abs_dir
            if not os.path.exists(os.path.join(abs_dir, "billing_master.db")):
                warning = (
                    f"Target folder '{abs_dir}' does not currently contain 'billing_master.db'. "
                    "Copy your existing database file there before restarting, or a fresh database will be created."
                )
        else:
            cfg["custom_data_dir"] = ""
    cfg.setdefault("host", "0.0.0.0")
    cfg["note"] = "Restart server after changing port or custom_data_dir. Leave custom_data_dir empty to use billing_server/data."
    with open(CONFIG_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)
    out = dict(cfg)
    if warning:
        out["warning"] = warning
    return out


def get_lan_ip() -> str:
    """Detects primary LAN IP address for office workstations to connect (works 100% offline)."""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        # UDP connect does not send packets or need internet; selects active LAN interface
        s.connect(("192.168.1.1", 80))
        ip = s.getsockname()[0]
        s.close()
        if ip and not ip.startswith("127."):
            return ip
    except Exception:
        pass
    try:
        ip = socket.gethostbyname(socket.gethostname())
        if ip:
            return ip
    except Exception:
        pass
    return "127.0.0.1"


def get_storage_diagnostics() -> dict:
    """Returns detailed diagnostics about where files and databases are stored."""
    db_size = os.path.getsize(DB_PATH) if os.path.exists(DB_PATH) else 0
    backup_files = [
        f for f in os.listdir(BACKUP_DIR)
        if f.startswith("Billing_") and (f.endswith(".zip") or f.endswith(".ebak"))
    ] if os.path.exists(BACKUP_DIR) else []
    last_backup = sorted(backup_files, reverse=True)[0] if backup_files else None
    cfg = load_raw_server_config()

    return {
        "storage_mode": "Custom Central Server Folder" if cfg.get("custom_data_dir") else "Default Server Data Folder",
        "active_data_dir": os.path.abspath(DATA_DIR),
        "configured_custom_data_dir": cfg.get("custom_data_dir") or "",
        "configured_port": cfg.get("port", SERVER_PORT),
        "lan_ip": get_lan_ip(),
        "lan_url": f"http://{get_lan_ip()}:{SERVER_PORT}",
        "database_file": os.path.abspath(DB_PATH),
        "database_size_bytes": db_size,
        "database_size_kb": round(db_size / 1024, 1),
        "database_engine": "SQLite 3 (WAL Mode, ACID Safe, Offline LAN)",
        "backup_directory": os.path.abspath(BACKUP_DIR),
        "backup_count": len(backup_files),
        "last_backup_file": last_backup,
        "exports_directory": os.path.abspath(EXCEL_EXPORTS_DIR),
        "templates_directory": os.path.abspath(TEMPLATES_STORAGE_DIR),
        "server_root": os.path.abspath(BASE_DIR),
    }
