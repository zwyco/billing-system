"""
schema.py — Relational Database Schema for Billing Desk (Client Accounts & Statements)
Supports:
  - Granular Per-Module × Per-Action Permissions (Read / Add / Edit / Delete / Export / Import)
  - Dynamic Custom Columns on Client Master
  - Personal User Display Settings & Presets (Text Size, Density, Theme, Slots 1/2/3)
  - Excel Import Batch History & 1-Click Rollback/Undo
  - Tamper-Evident SHA-256 Audit Hash Chain
"""

# Granular Per-Module × Per-Action Permission Flags
DEFAULT_STAFF_PERMISSIONS = {
    # Clients Module
    "clients_view": True,          # Default ON: Everyone can view the unified Master Client List
    "clients_add": False,          # Add new clients
    "clients_edit": False,         # Edit existing client info
    "clients_delete": False,       # Deactivate / delete clients
    "clients_export": False,       # Download live Client Master Excel
    "clients_import": False,       # Upload & apply Client Master Excel changes
    "clients_columns": False,      # Add / manage custom columns on Client Master

    # Billing & Transactions Module (Scoped to user's assigned Department Folders)
    "tx_view": False,              # View Billing Ledger for assigned departments
    "tx_add": False,               # Record new Invoice / Credit Note / Collection
    "tx_edit_own": False,          # Edit own recorded transactions
    "tx_edit_any": False,          # Edit any transaction in assigned departments
    "tx_delete": False,            # Void / Delete transactions
    "tx_export": False,            # Export Ledger to Excel
    "tx_import": False,            # Upload & apply Billing Excel sheets

    # Client Statements Module
    "stmt_view": False,            # Preview client statements & FIFO aging
    "stmt_export": False,          # Download statement Excel & Batch ZIP

    # Templates & File Center
    "tpl_download": True,          # Default ON: Download blank Excel templates & user manual

    # Executive Boss Reports
    "rep_view": False,             # View Aged Debtors & Bank Reconciliation on screen
    "rep_export": False,           # Export Financial Reports to Excel
}

# Backward-compatibility aliases so older tests/UI checks keep working smoothly
LEGACY_PERMISSION_MAP = {
    "view_clients": "clients_view",
    "edit_clients": "clients_edit",
    "view_ledger": "tx_view",
    "create_billing": "tx_add",
    "edit_own_tx": "tx_edit_own",
    "edit_any_tx": "tx_edit_any",
    "generate_statements": "stmt_view",
    "view_reports": "rep_view",
    "download_resources": "tpl_download",
}

ADMIN_ALL_PERMISSIONS = {k: True for k in DEFAULT_STAFF_PERMISSIONS}

DEFAULT_USER_PREFERENCES = {
    "font_scale": "100",           # 92 | 100 | 112 | 125
    "density": "comfortable",      # compact | comfortable
    "theme": "clean",              # clean | warm | contrast
    "slots": {}                    # Personal slots {"1": {...}, "2": {...}, "3": {...}}
}

SQL_SCHEMA = """
-- 1. Companies / Legal Entities
CREATE TABLE IF NOT EXISTS companies (
    code TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    reg_no TEXT,
    address TEXT,
    phone TEXT,
    email TEXT,
    is_active INTEGER DEFAULT 1
);

-- 2. Departments / Billing Services
CREATE TABLE IF NOT EXISTS departments (
    code TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    firm_code TEXT NOT NULL REFERENCES companies(code),
    ref_prefix_inv TEXT,
    ref_prefix_cn TEXT,
    ref_prefix_col TEXT,
    ref_mode TEXT DEFAULT 'YYYYMM_2',
    default_particular TEXT,
    is_active INTEGER DEFAULT 1
);

-- 3. Bank Accounts
CREATE TABLE IF NOT EXISTS bank_accounts (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    firm_code TEXT NOT NULL,
    bank_name TEXT NOT NULL,
    account_no TEXT NOT NULL,
    account_name TEXT DEFAULT '',
    label TEXT NOT NULL UNIQUE,
    is_active INTEGER DEFAULT 1
);

-- 4. Master Client Directory (+ Dynamic Custom Fields JSON)
CREATE TABLE IF NOT EXISTS clients (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    client_code TEXT UNIQUE NOT NULL,
    company_name TEXT NOT NULL,
    co_new TEXT,
    attn TEXT,
    address TEXT,
    phone TEXT,
    email TEXT,
    custom_fields_json TEXT DEFAULT '{}',
    is_active INTEGER DEFAULT 1,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_client_code ON clients(client_code);
CREATE INDEX IF NOT EXISTS idx_client_name ON clients(company_name);

-- 4B. Dynamic Custom Columns Definition for Client Master
CREATE TABLE IF NOT EXISTS client_custom_columns (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    col_key TEXT UNIQUE NOT NULL,
    col_label TEXT NOT NULL,
    placeholder TEXT DEFAULT '',
    show_in_table INTEGER DEFAULT 1,
    sort_order INTEGER DEFAULT 10,
    is_active INTEGER DEFAULT 1,
    created_at TEXT NOT NULL
);

-- 5. Consolidated Multi-Department Transactions (Ledger)
CREATE TABLE IF NOT EXISTS transactions (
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
);

CREATE INDEX IF NOT EXISTS idx_tx_client_date ON transactions(client_code, tx_date);
CREATE INDEX IF NOT EXISTS idx_tx_ref ON transactions(ref_no);
CREATE UNIQUE INDEX IF NOT EXISTS idx_tx_ref_unique ON transactions(UPPER(ref_no));
CREATE INDEX IF NOT EXISTS idx_tx_firm ON transactions(firm_code);
CREATE INDEX IF NOT EXISTS idx_tx_service ON transactions(service_code);
CREATE INDEX IF NOT EXISTS idx_tx_date ON transactions(tx_date);

-- 5B. Smart Excel Import Batch History (Enables 1-Click Rollback / Undo)
CREATE TABLE IF NOT EXISTS import_batches (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    batch_type TEXT NOT NULL,
    filename TEXT NOT NULL,
    username TEXT NOT NULL,
    created_at TEXT NOT NULL,
    added_count INTEGER DEFAULT 0,
    edited_count INTEGER DEFAULT 0,
    deleted_count INTEGER DEFAULT 0,
    undo_payload_json TEXT NOT NULL,
    is_undone INTEGER DEFAULT 0,
    undone_by TEXT DEFAULT '',
    undone_at TEXT DEFAULT ''
);

-- 6. Users, Granular Permissions & Personal UI Preferences
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE NOT NULL,
    staff_id TEXT DEFAULT '',
    display_name TEXT NOT NULL,
    password_hash TEXT NOT NULL,
    salt TEXT NOT NULL,
    role TEXT NOT NULL CHECK(role IN ('admin', 'staff', 'viewer')),
    is_admin INTEGER DEFAULT 0,
    is_active INTEGER DEFAULT 1,
    allowed_services TEXT DEFAULT 'ALL',
    permissions_json TEXT DEFAULT '{}',
    preferences_json TEXT DEFAULT '{}',
    created_at TEXT NOT NULL
);

-- 7. Persistent Sessions
CREATE TABLE IF NOT EXISTS sessions (
    token TEXT PRIMARY KEY,
    username TEXT NOT NULL,
    created_at TEXT NOT NULL,
    last_active TEXT NOT NULL
);

-- 8. System Settings & Config Preset Slots
CREATE TABLE IF NOT EXISTS system_settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

-- 9. Tamper-evident Audit Trail
CREATE TABLE IF NOT EXISTS audit_trail (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    timestamp TEXT NOT NULL,
    username TEXT NOT NULL,
    action TEXT NOT NULL,
    target TEXT,
    details TEXT,
    prev_hash TEXT,
    curr_hash TEXT NOT NULL
);
"""
