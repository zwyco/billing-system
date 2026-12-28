# ENTERPRISE BILLING & STATEMENT SUITE (OFFLINE LAN SERVER)
**企业账务与客户对账管理系统 (100% 离线局域网多部门协同版)**

---

## 1. System Overview
A modular, 100% offline client-server billing & statement system designed for **multi-department SMEs, accounting, secretarial, and audit firms**:

* **Unified Multi-Department Client Master:** Shared across `CO1` (Sample Company 1 — Secretarial / AR / AFS / BE / ML), `CO2` (Sample Company 2 — Audit / Accounting / Tax), `CO3` (Sample Company 3), and any custom entity/department added in Settings.
* **100% Offline LAN & Cross-OS Ready:** Runs on **1 Windows 10/11 (or macOS) Server PC** with zero internet needed. Staff PCs (**Windows 10, Windows 11, Windows 7, and macOS**) need zero Python/exe installation — they connect over Ethernet via browser or the Standalone App-Window Desktop Shortcut (`create_staff_shortcut.bat`).
* **Single Clean Server Data Folder:** All SQLite WAL data, hot ZIP backups, uploads, templates, and exports reside in **one central folder on the Server PC** (default `billing_server/data` or any custom folder like `D:\BillingData` configured in **Settings → Server Folder**).
* **1-Person-1-Account & Departmental "Folder" Permissions:** Pre-seeded with `admin` + `user1..user4` (and unlimited custom staff accounts). New accounts default to **Read-Only Client Master** until Admin assigns specific Department Folders (`AR`, `AUD`, `TAX`, or `ALL`) and action checkboxes.
* **Complete Excel & Resources Center (`/resources`):** Every blank template, dedicated department billing workbook, sample training sheet, live master export, financial report, and offline manual is dynamically generated from SQLite and downloadable in 1 click.
* **Editable Settings + Preset Slots `1 / 2 / 3` + `Restore Default`:** Edit Companies, Reg Nos, Addresses, Bank Accounts, Departments, Invoice Prefixes, Year Override, and Soft-Void rules anytime in UI — with 3 save/load configuration slots and 1-click Factory Restore.

---

## 2. Quick Start (Fast Local Run — No `.exe` Build Needed)

1. Install the single Python dependency (once on the Server PC):
   ```bash
   pip install -r requirements.txt
   ```
2. Start the LAN Server:
   ```bash
   python start_server.py
   ```
   *(On Windows, simply double-click `start_server.bat`)*
3. Open in Browser:
   * **On Server PC:** `http://localhost:8888`
   * **On Office LAN PCs (Win 7 / 10 / 11 / Mac):** `http://<SERVER_LAN_IP>:8888`
   * *(Optional on Windows Staff PCs)* Run `create_staff_shortcut.bat` once to place a clean **Standalone App Window** icon on the desktop.

---

## 3. Initial Accounts (Change PINs in `⚙️ Settings` after first login)

| Account | Staff ID | Initial PIN | Default Scope |
| :--- | :--- | :--- | :--- |
| `admin` | `ADM-01` | `8888` | Full Administrator (All Departments, Reports & Settings) |
| `user1` .. `user4` | `ID-001` .. `ID-004` | `1231` .. `1234` | Read-Only Client Master *(Admin assigns departments & permissions in Settings)* |

---

## 4. Automated Verification Suite
Run the full offline end-to-end test suite anytime (uses an isolated temporary database; never touches live office data):
```bash
python tests/test_full_system.py
```
