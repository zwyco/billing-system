#!/usr/bin/env python3
"""
test_full_system.py — Comprehensive End-to-End Verification Suite for Billing Desk
Tests:
  1. Admin & 1-Person-1-Account Staff ID Login + Brand Name
  2. Granular Per-Module × Per-Action Permissions (Read/Add allowed while Delete blocked!)
  3. Employee Personal Display Settings (Text Size 125%, Warm Eye-Care Theme, Personal Slots 1/2/3 & Restore)
  4. Departmental 'Folder-Style' Isolation (AR allowed, AUD/TAX hidden & blocked)
  5. Dynamic Custom Client Columns (Web + Excel Template + Live Round-Trip Export)
  6. 2-Step Smart Excel Diff Preview (Added / Edited Old->New / Deleted) + Confirm Apply + 1-Click Batch Undo!
  7. Editable Companies/Banks/Depts + System Presets (Slot 1/2/3) + Factory Restore
  8. SHA-256 Tamper Integrity Check + Encrypted Off-Site Vault (.ebak) Create/Reject-Bad-Key/Unlock + Full Readable Master Databook (.xlsx)
"""
import io
import os
import sys
import json
import shutil
import socket
import sqlite3
import hashlib
import zipfile
import datetime
import tempfile
import threading
import urllib.request
import urllib.error
import http.cookiejar

import openpyxl

TEMP_ROOT = tempfile.mkdtemp(prefix="bdesk_e2e_test_")
SERVER_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if SERVER_DIR not in sys.path:
    sys.path.insert(0, SERVER_DIR)

import config.app_config as app_cfg
app_cfg.DATA_DIR = TEMP_ROOT
app_cfg.BACKUP_DIR = os.path.join(TEMP_ROOT, "_backups")
app_cfg.DB_PATH = os.path.join(TEMP_ROOT, "billing_master.db")
app_cfg.EXCEL_EXPORTS_DIR = os.path.join(TEMP_ROOT, "exports")
app_cfg.UPLOADS_DIR = os.path.join(TEMP_ROOT, "uploads")
app_cfg.TEMPLATES_STORAGE_DIR = os.path.join(TEMP_ROOT, "templates")
for _d in (app_cfg.DATA_DIR, app_cfg.BACKUP_DIR, app_cfg.EXCEL_EXPORTS_DIR, app_cfg.UPLOADS_DIR, app_cfg.TEMPLATES_STORAGE_DIR):
    os.makedirs(_d, exist_ok=True)

import database.db_engine as db_eng
db_eng.DB_PATH = app_cfg.DB_PATH
import security.backup_engine as bk_eng
bk_eng.DB_PATH = app_cfg.DB_PATH
bk_eng.BACKUP_DIR = app_cfg.BACKUP_DIR
bk_eng.DATA_DIR = app_cfg.DATA_DIR
import excel_bridge.template_maker as tpl_mk
tpl_mk.TEMPLATES_STORAGE_DIR = app_cfg.TEMPLATES_STORAGE_DIR
import excel_bridge.exporter as exp_mod
exp_mod.EXCEL_EXPORTS_DIR = app_cfg.EXCEL_EXPORTS_DIR
import server.web_server as ws_mod
ws_mod.DB_PATH = app_cfg.DB_PATH
ws_mod.UPLOADS_DIR = app_cfg.UPLOADS_DIR
ws_mod.BACKUP_DIR = app_cfg.BACKUP_DIR


def _free_port() -> int:
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    p = s.getsockname()[1]
    s.close()
    return p


class TestClient:
    def __init__(self, base_url: str):
        self.base_url = base_url
        self.cj = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.cj))

    def request_json(self, path: str, method: str = "GET", payload=None):
        data = None
        headers = {}
        if payload is not None:
            data = json.dumps(payload).encode("utf-8")
            headers["Content-Type"] = "application/json"
        req = urllib.request.Request(self.base_url + path, data=data, headers=headers, method=method)
        try:
            with self.opener.open(req, timeout=10) as resp:
                return resp.status, json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", errors="replace")
            try:
                return e.code, json.loads(body)
            except Exception:
                return e.code, {"raw": body}

    def request_bytes(self, path: str, method: str = "GET", payload=None):
        data = None
        headers = {}
        if payload is not None:
            data = json.dumps(payload).encode("utf-8")
            headers["Content-Type"] = "application/json"
        req = urllib.request.Request(self.base_url + path, data=data, headers=headers, method=method)
        with self.opener.open(req, timeout=15) as resp:
            return resp.status, resp.read(), resp.headers.get("Content-Type", ""), resp.headers.get("Content-Disposition", "")

    def upload_multipart(self, path: str, filename: str, file_bytes: bytes, fields: dict = None):
        boundary = "----BDeskBoundary987654"
        parts = []
        for k, v in (fields or {}).items():
            parts.append(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode("utf-8"))
        parts.append(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"{filename}\"\r\nContent-Type: application/octet-stream\r\n\r\n".encode("utf-8")
            + file_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")
        )
        req = urllib.request.Request(
            self.base_url + path, data=b"".join(parts),
            headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
            method="POST"
        )
        try:
            with self.opener.open(req, timeout=15) as resp:
                return resp.status, json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read().decode("utf-8"))


def run_all_tests():
    db_eng.init_database()
    port = _free_port()
    httpd = ws_mod.ThreadedBillingServer(("127.0.0.1", port), ws_mod.BillingRequestHandler)
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    base_url = f"http://127.0.0.1:{port}"
    print(f"[*] Billing Desk E2E Test Server started on {base_url}")

    try:
        admin = TestClient(base_url)
        staff1 = TestClient(base_url)

        # 1. Login & Human Brand Name Check
        code, res = admin.request_json("/api/login", "POST", {"username": "admin", "password": "8888"})
        assert code == 200 and res["success"]
        code, res = staff1.request_json("/api/login", "POST", {"username": "ID-001", "password": "1231"})
        assert code == 200 and res["success"] and res["user"]["username"] == "user1"
        _, cur_u = staff1.request_json("/api/current-user")
        assert cur_u["brand"]["brand_title"] == "Billing Desk"
        print("  [PASS] 1. Billing Desk branding & Staff ID login verified.")

        # 2. Employee Personal Display Settings (Normal Staff accesses /settings + saves Font 125% & Slot 1!)
        st, settings_html, _, _ = staff1.request_bytes("/settings")
        assert st == 200 and b"My Screen Text Size" in settings_html
        code, p_res = staff1.request_json("/api/user/preferences", "POST", {
            "action": "save_slot", "slot": 1, "font_scale": "125", "density": "compact", "theme": "warm"
        })
        assert code == 200 and p_res["preferences"]["font_scale"] == "125"
        code, p_def = staff1.request_json("/api/user/preferences", "POST", {"action": "restore_default"})
        assert code == 200 and p_def["preferences"]["font_scale"] == "100"
        code, p_ld = staff1.request_json("/api/user/preferences", "POST", {"action": "load_slot", "slot": 1})
        assert code == 200 and p_ld["preferences"]["font_scale"] == "125" and p_ld["preferences"]["theme"] == "warm"
        print("  [PASS] 2. Normal employee Personal Settings (Text Size 125%, Warm Theme, Slots 1-3 & Restore) verified.")

        # 3. Granular Per-Module Read/Add/Edit/Delete Separation
        # Seed demo data first
        admin.request_json("/api/settings/sample-data", "POST", {"action": "seed_demo_data"})

        # Give user1: Clients(Read+Add, NO Edit, NO Delete) and Billing AR(Read+Add, NO Delete)
        _, u_list = admin.request_json("/api/users")
        u1 = next(u for u in u_list["users"] if u["username"] == "user1")
        code, _ = admin.request_json("/api/users", "POST", {
            "id": u1["id"], "username": "user1", "staff_id": "ID-001", "display_name": "AR Clerk",
            "is_active": True, "is_admin": False, "allowed_services": "AR",
            "permissions": {
                "clients_view": True, "clients_add": True, "clients_edit": False, "clients_delete": False,
                "clients_export": True, "clients_import": False, "clients_columns": False,
                "tx_view": True, "tx_add": True, "tx_edit_own": False, "tx_edit_any": False,
                "tx_delete": False, "tx_export": True, "tx_import": True,
                "stmt_view": True, "stmt_export": True, "tpl_download": True,
                "rep_view": False, "rep_export": False
            }
        })
        assert code == 200

        # user1 CAN add a brand-new client, CANNOT edit existing C-101, CANNOT deactivate C-101!
        code, add_c = staff1.request_json("/api/clients", "POST", {"name": "STAFF ADDED CO SDN BHD"})
        assert code == 200 and add_c["action"] == "created"
        code, _ = staff1.request_json("/api/clients", "POST", {"code": "C-101", "name": "HACKED NAME"})
        assert code == 403, "user1 without clients_edit must be blocked from editing C-101!"
        code, _ = staff1.request_json("/api/clients/deactivate", "POST", {"code": "C-101"})
        assert code == 403, "user1 without clients_delete must be blocked from deleting C-101!"

        # user1 CAN add AR bill, CANNOT void/delete AR bill, CANNOT add AUD bill!
        code, add_tx = staff1.request_json("/api/billing", "POST", {
            "client_code": "C-101", "tx_date": "2026-06-01", "firm_code": "CO1",
            "service_code": "AR", "tx_type": "Invoice", "ref_no": "AR-20260688",
            "particular": "AR RETAINER", "dr": 300.0, "cr": 0.0
        })
        assert code == 200
        code, _ = staff1.request_json("/api/transactions/void", "POST", {"id": add_tx["id"]})
        assert code == 403, "user1 without tx_delete must be blocked from voiding!"
        code, _ = staff1.request_json("/api/billing", "POST", {
            "client_code": "C-101", "tx_date": "2026-06-01", "firm_code": "CO2",
            "service_code": "AUD", "tx_type": "Invoice", "ref_no": "AUD-20269988",
            "particular": "AUDIT", "dr": 900.0, "cr": 0.0
        })
        assert code == 403, "user1 without AUD folder must be blocked!"
        print("  [PASS] 3. Per-Module Read/Add/Edit/Delete matrix & Departmental folder isolation verified.")

        # 4. Dynamic Custom Client Columns + Smart 2-Step Excel Diff Preview + 1-Click Batch Undo!
        code, col_res = admin.request_json("/api/client-columns", "POST", {
            "col_label": "Tax File No", "placeholder": "C 998877", "show_in_table": True
        })
        assert code == 200 and col_res["col_key"] == "tax_file_no"

        # Download Live Client Master Excel -> Edit C-101 Attn & Tax File No + Add C-120 in Excel -> Preview Diff!
        st, live_cm_bytes, _, _ = admin.request_bytes("/api/excel/export-client-master")
        assert st == 200
        wb = openpyxl.load_workbook(io.BytesIO(live_cm_bytes))
        ws = wb["Client Master"]
        headers = {str(cell.value).strip(): cell.column for cell in ws[1] if cell.value}
        assert "Tax File No" in headers, f"Custom column missing from exported Excel: {headers}"

        # Find C-101 row & modify Attn + Tax File No
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, headers["Client Code"]).value == "C-101":
                ws.cell(r, headers["Attn"]).value = "Dato' Adam Updated"
                ws.cell(r, headers["Tax File No"]).value = "C-88990011"
                break
        # Append a new client row
        new_r = ws.max_row + 1
        ws.cell(new_r, headers["Client Code"]).value = "C-120"
        ws.cell(new_r, headers["Company Name"]).value = "ZENITH PRECISION SDN BHD"
        ws.cell(new_r, headers["Attn"]).value = "Ms. Zoe"
        ws.cell(new_r, headers["Tax File No"]).value = "C-120120"

        out_buf = io.BytesIO()
        wb.save(out_buf)
        wb.close()

        st, diff_res = admin.upload_multipart("/api/excel/preview-client-master", "edited_clients.xlsx", out_buf.getvalue())
        assert st == 200 and diff_res["success"], f"Client diff preview failed: {diff_res}"
        assert diff_res["summary"]["added"] == 1 and diff_res["summary"]["edited"] == 1, f"Unexpected diff summary: {diff_res['summary']}"
        edit_item = next(c for c in diff_res["changes"] if c["action"] == "EDIT")
        diff_fields = {d["field"]: (d["old"], d["new"]) for d in edit_item["diffs"]}
        assert diff_fields["Attn"] == ("Mr. Adam", "Dato' Adam Updated")
        assert diff_fields["Tax File No"] == ("(empty)", "C-88990011")

        # Confirm & Apply Smart Diff
        code, app_res = admin.request_json("/api/excel/apply-client-master", "POST", {
            "preview_id": diff_res["preview_id"],
            "selected_ids": [c["change_id"] for c in diff_res["changes"]]
        })
        assert code == 200 and app_res["created_count"] == 1 and app_res["updated_count"] == 1
        batch_id = app_res["batch_id"]

        # Verify updated values live, then 1-Click UNDO Batch & verify reverted!
        _, cl_after = admin.request_json("/api/clients?q=C-101")
        assert cl_after["clients"][0]["attn"] == "Dato' Adam Updated"
        assert cl_after["clients"][0]["custom_fields"]["tax_file_no"] == "C-88990011"

        code, undo_res = admin.request_json("/api/import-batches/undo", "POST", {"batch_id": batch_id})
        assert code == 200 and undo_res["success"]

        _, cl_reverted = admin.request_json("/api/clients?q=C-101")
        assert cl_reverted["clients"][0]["attn"] == "Mr. Adam", "Batch Undo failed to revert C-101 Attn!"
        _, cl_deleted_new = admin.request_json("/api/clients?q=C-120")
        assert len(cl_deleted_new["clients"]) == 0, "Batch Undo failed to remove newly added C-120!"
        print("  [PASS] 4. Custom Columns + Round-Trip Excel Diff Preview (Old->New) + Apply + 1-Click Batch Undo verified.")

        # 5. Round-Trip Live Billing Ledger Excel Diff Preview
        st, live_led_bytes, _, _ = admin.request_bytes("/api/reports/download-ledger?service=AR")
        wb_l = openpyxl.load_workbook(io.BytesIO(live_led_bytes))
        ws_l = wb_l["BILLING LEDGER"]
        # Edit first row's Debit amount
        orig_ref = ws_l.cell(2, 6).value
        ws_l.cell(2, 10).value = 999.50
        buf_l = io.BytesIO()
        wb_l.save(buf_l)
        wb_l.close()

        st, b_diff = admin.upload_multipart("/api/excel/preview-billing-sheet", "edited_ledger.xlsx", buf_l.getvalue(), {"service_code": "AR"})
        assert st == 200 and b_diff["summary"]["edited"] == 1
        assert b_diff["changes"][0]["key"] == orig_ref
        print("  [PASS] 5. Round-Trip Live Billing Ledger Excel Diff detection verified.")

        # 6. Tamper Integrity Verifier, Encrypted Off-Site Vault (.ebak), & Full Readable Master Databook (.xlsx)
        code, ig_res = admin.request_json("/api/settings/verify-integrity")
        assert code == 200 and ig_res["integrity"]["healthy"] and ig_res["integrity"]["audit_chain_intact"]

        code, v_res = admin.request_json("/api/settings/encrypted-backup", "POST", {"passphrase": "MyOfficeSecret2026"})
        assert code == 200 and v_res["filename"].endswith(".ebak")
        st, ebak_bytes, _, _ = admin.request_bytes(f"/api/settings/backups/download?file={v_res['filename']}")
        assert st == 200 and ebak_bytes.startswith(b"BDESK_ENC_V2"), "Expected BDESK_ENC_V2 AES-256-GCM vault header!"

        # Wrong passphrase MUST be rejected!
        st_bad, _ = admin.upload_multipart("/api/settings/decrypt-vault", v_res["filename"], ebak_bytes, {"passphrase": "WrongPassword"})
        assert st_bad == 400, "Encrypted vault must reject wrong passphrase!"

        # Correct passphrase unlocks valid SQLite ZIP in memory (NO plaintext Decrypted_*.zip left in BACKUP_DIR!)
        st_ok, dec_res = admin.upload_multipart("/api/settings/decrypt-vault", v_res["filename"], ebak_bytes, {"passphrase": "MyOfficeSecret2026"})
        assert st_ok == 200 and dec_res["success"]
        dec_fname = dec_res["decrypted_filename"]
        assert not os.path.exists(os.path.join(app_cfg.BACKUP_DIR, dec_fname)), "Plaintext Decrypted_*.zip must NOT be left on disk in BACKUP_DIR!"
        st_dl, dec_zip_bytes, _, _ = admin.request_bytes(f"/api/settings/backups/download?file={dec_fname}")
        assert st_dl == 200 and dec_zip_bytes.startswith(b"PK"), "Unlocked ZIP download failed!"

        # Full Readable Master Databook (.xlsx) has all 5 tabs readable in Excel!
        st, full_book_bytes, _, _ = admin.request_bytes("/api/settings/export-full-databook")
        assert st == 200
        wb_full = openpyxl.load_workbook(io.BytesIO(full_book_bytes))
        assert {"1_Clients", "2_Active_Ledger", "3_Voided_Log", "4_Companies_Banks_Depts", "5_Audit_Trail"}.issubset(set(wb_full.sheetnames))
        wb_full.close()
        print("  [PASS] 6. SHA-256 Tamper Check, AES-256-GCM .ebak Vault (V2 Encrypt + Reject Wrong Key + Zero-Disk Unlock), & 5-Tab Full Databook verified.")

        # 7. Template Invoice Layout, Row 1 Split Merges, =Invoice!A1 Sync, & Strict Row 6 Import
        st, tpl_bytes, _, disp_hdr = admin.request_bytes("/api/excel/templates/department-billing")
        assert st == 200 and 'filename="Template Invoice.xlsx"' in disp_hdr, f"Unexpected filename header: {disp_hdr}"
        wb_t = openpyxl.load_workbook(io.BytesIO(tpl_bytes), data_only=False)
        ws_inv = wb_t["Invoice"]
        ws_cn = wb_t["Credit Note"]
        ws_col = wb_t["Collection"]

        # Verify A1:D1 and J1:K1 merges (unmerged from A1:K1)
        inv_merges = {str(rng) for rng in ws_inv.merged_cells.ranges}
        assert "A1:D1" in inv_merges and "J1:K1" in inv_merges and "A1:K1" not in inv_merges, f"Bad merges: {inv_merges}"
        assert ws_inv["A1"].value == "Billing Template"
        assert ws_inv["J1"].value == "INVOICE ENTRY"
        assert ws_cn["A1"].value == "=Invoice!A1" and ws_cn["J1"].value == "CREDIT NOTE ENTRY"
        assert ws_col["A1"].value == "=Invoice!A1" and ws_col["J1"].value == "COLLECTION ENTRY"
        assert "Row 6" in str(ws_inv["A2"].value)

        # Put fake non-# text in Row 5 (to prove importer strictly starts at Row 6!) and real data in Row 6
        ws_inv.cell(5, 1, "999")
        ws_inv.cell(5, 2, "CO1")
        ws_inv.cell(5, 3, "AR-ROW5-MUST-SKIP")
        ws_inv.cell(5, 4, "A&M GLOBAL HOLDINGS SDN BHD")
        ws_inv.cell(5, 7, "2026-07-01")
        ws_inv.cell(5, 8, 777.00)

        ws_inv.cell(6, 1, "1")
        ws_inv.cell(6, 2, "CO1")
        ws_inv.cell(6, 3, "AR-20260706")
        ws_inv.cell(6, 4, "A&M GLOBAL HOLDINGS SDN BHD")
        ws_inv.cell(6, 7, "2026-07-06")
        ws_inv.cell(6, 8, 888.00)
        ws_inv.cell(6, 9, "ROW 6 REAL INVOICE")

        buf_t = io.BytesIO()
        wb_t.save(buf_t)
        wb_t.close()

        st, row6_diff = admin.upload_multipart("/api/excel/preview-billing-sheet", "Template Invoice.xlsx", buf_t.getvalue(), {"service_code": "AR"})
        assert st == 200 and row6_diff["summary"]["added"] == 1, f"Row 6 strict read failed: {row6_diff}"
        assert row6_diff["changes"][0]["key"] == "AR-20260706", "Importer read Row 5 instead of starting from Row 6!"
        print("  [PASS] 7. 'Template Invoice.xlsx' filename, A1:D1 + J1:K1 split merges, =Invoice!A1 formula link, & strict Row 6 reader verified.")

        # =====================================================================
        # PHASE 1 REGRESSION TESTS: Backend Accounting, Schema & Concurrency
        # =====================================================================
        from database.repository import (
            TransactionRepository, AuditRepository, ClientRepository,
            ImportBatchRepository, ReportRepository, PresetRepository,
            ClientCustomColumnRepository, UserRepository
        )
        from engine.fifo_aging import calculate_fifo_aging, parse_date
        from security.auth import verify_credentials, create_session, get_session_user
        from config.master_settings import ClockGuardian

        # 8. Duplicate ref_no rejection (case-insensitive), Dr/Cr CHECK, unknown firm/dept rejection, invalid date rejection
        code_dup, res_dup = admin.request_json("/api/billing", "POST", {
            "client_code": "C-101", "tx_date": "2026-06-02", "firm_code": "CO1",
            "service_code": "AR", "tx_type": "Invoice", "ref_no": "ar-20260688",
            "particular": "DUPLICATE ATTEMPT", "dr": 100.0, "cr": 0.0
        })
        assert code_dup == 400 and "Duplicate Reference No" in res_dup.get("error", ""), f"Duplicate ref_no must be rejected: {code_dup} {res_dup}"

        # Reject unknown firm/dept (no silent auto-insert)
        for bad_kw in (
            {"firm_code": "GHOST", "service_code": "AR", "ref_no": "AR-BADFIRM-1", "tx_date": "2026-06-05", "dr": 10.0, "cr": 0.0},
            {"firm_code": "CO1", "service_code": "NOPE", "ref_no": "NOPE-BADDEPT-1", "tx_date": "2026-06-05", "dr": 10.0, "cr": 0.0},
            {"firm_code": "CO1", "service_code": "AR", "ref_no": "AR-BADDATE-1", "tx_date": "not-a-date", "dr": 10.0, "cr": 0.0},
            {"firm_code": "CO1", "service_code": "AR", "ref_no": "AR-NEG-1", "tx_date": "2026-06-05", "dr": -50.0, "cr": 0.0},
            {"firm_code": "CO1", "service_code": "AR", "ref_no": "AR-BOTH-1", "tx_date": "2026-06-05", "dr": 50.0, "cr": 20.0},
        ):
            raised = False
            try:
                TransactionRepository.add_transaction(
                    client_code="C-101", tx_type="Invoice", **bad_kw
                )
            except ValueError:
                raised = True
            assert raised, f"add_transaction should have rejected invalid input: {bad_kw}"

        # Verify SQLite DB-level UNIQUE(UPPER(ref_no)), CHECK(dr/cr), and ON DELETE RESTRICT
        with db_eng.get_db() as conn:
            # Cannot delete C-101 because transactions reference it with ON DELETE RESTRICT
            fk_blocked = False
            try:
                conn.execute("DELETE FROM clients WHERE client_code = 'C-101'")
            except sqlite3.IntegrityError:
                fk_blocked = True
            assert fk_blocked, "ON DELETE RESTRICT failed to block deleting client with transactions!"

            # Cannot directly insert negative dr or dr>0 AND cr>0
            chk_blocked = False
            try:
                c_id = conn.execute("SELECT id FROM clients WHERE client_code = 'C-101'").fetchone()[0]
                conn.execute("""
                    INSERT INTO transactions (client_id, client_code, company_name, tx_date, firm_code, service_code, tx_type, ref_no, dr, cr, created_at)
                    VALUES (?, 'C-101', 'A&M', '2026-06-05', 'CO1', 'AR', 'Invoice', 'AR-CHK-FAIL', 10.0, 5.0, '2026-06-05T00:00:00')
                """, (c_id,))
            except sqlite3.IntegrityError:
                chk_blocked = True
            assert chk_blocked, "CHECK(dr/cr) constraint failed to reject simultaneous Dr and Cr!"

            # WAL mode enabled once in init_database
            jm = conn.execute("PRAGMA journal_mode;").fetchone()[0]
            assert str(jm).lower() == "wal", f"Expected WAL mode, got {jm}"
        print("  [PASS] 8. Duplicate ref_no rejection, strict Dr/Cr CHECK, unknown firm/dept blocking, & ON DELETE RESTRICT verified.")

        # 9. PURE_8 Year Rollover (2026 -> 2027) & entry_date.year respect
        ClockGuardian.set_accounting_year_override(None)
        TransactionRepository.add_transaction(
            client_code="C-101", tx_date="2026-08-15", firm_code="CO2",
            service_code="AUD", tx_type="Invoice", ref_no="AUD-20260005",
            particular="AUDIT 2026", dr=1000.0, cr=0.0, created_by="admin"
        )
        next_2026 = TransactionRepository.get_next_ref_no("AUD", "Invoice", datetime.date(2026, 12, 1))
        assert next_2026 == "AUD-20260006", f"Expected AUD-20260006, got {next_2026}"
        next_2027 = TransactionRepository.get_next_ref_no("AUD", "Invoice", datetime.date(2027, 1, 5))
        assert next_2027 == "AUD-20270001", f"PURE_8 year rollover bug! Expected AUD-20270001, got {next_2027}"
        print("  [PASS] 9. PURE_8 year rollover (2026 -> 2027 => AUD-20270001) verified.")

        # 10. Per-firm FIFO isolation (CO1 credit NEVER settles CO2 debt) + Pass 1 word-boundary regex + Decimal + parse_date
        # 10a. parse_date handles datetime.datetime safely and raises ValueError on invalid dates
        assert parse_date(datetime.datetime(2026, 5, 10, 14, 30, 0)) == datetime.date(2026, 5, 10)
        try:
            parse_date("99/99/2026")
            assert False, "parse_date must raise ValueError on invalid date string!"
        except ValueError:
            pass

        # 10b. CO1 overpayment/credit must NEVER settle CO2 invoice
        cross_firm_txs = [
            {"id": 1, "tx_date": "2026-01-10", "firm_code": "CO2", "service_code": "AUD", "ref_no": "AUD-20260010", "particular": "AUDIT FEE", "dr": 1000.00, "cr": 0.00},
            {"id": 2, "tx_date": "2026-01-15", "firm_code": "CO1", "service_code": "AR",  "ref_no": "ARC-20260110", "particular": "ADVANCE DEPOSIT FOR AUD-20260010", "dr": 0.00, "cr": 1000.00},
        ]
        cf_res = calculate_fifo_aging(cross_firm_txs, datetime.date(2026, 1, 20))
        assert cf_res["by_firm"]["CO2"]["buckets"]["total"] == 1000.00, f"CO1 credit wrongly settled CO2 debt: {cf_res}"
        assert cf_res["by_firm"]["CO1"]["on_account_credit"] == 1000.00, f"CO1 credit should remain on-account: {cf_res}"
        assert len(cf_res["open_invoices"]) == 1 and cf_res["open_invoices"][0]["ref_no"] == "AUD-20260010"

        # 10c. Substring ref false-match test: AR-202601 vs AR-20260105, and exclude cr['ref_no']
        substr_txs = [
            {"id": 10, "tx_date": "2026-01-01", "firm_code": "CO1", "service_code": "AR", "ref_no": "AR-202601",   "particular": "INV SHORT", "dr": 500.00, "cr": 0.00},
            {"id": 11, "tx_date": "2026-01-05", "firm_code": "CO1", "service_code": "AR", "ref_no": "AR-20260105", "particular": "INV LONG",  "dr": 300.00, "cr": 0.00},
            {"id": 12, "tx_date": "2026-01-10", "firm_code": "CO1", "service_code": "AR", "ref_no": "AR-202601-PAY", "particular": "PAYMENT FOR AR-20260105", "remark": "", "dr": 0.00, "cr": 300.00},
        ]
        sub_res = calculate_fifo_aging(substr_txs, datetime.date(2026, 1, 15))
        open_refs = {inv["ref_no"]: inv["open_balance"] for inv in sub_res["open_invoices"]}
        assert open_refs == {"AR-202601": 500.00}, f"Substring ref false-matched! Open invoices: {open_refs}"

        # 10d. Decimal precision: exact full settlement leaves zero ghost RM 0.00 invoices
        dec_txs = [
            {"id": 20, "tx_date": "2026-01-01", "firm_code": "CO1", "service_code": "AR", "ref_no": "AR-DEC-1", "particular": "FEE", "dr": 0.30, "cr": 0.00},
            {"id": 21, "tx_date": "2026-01-02", "firm_code": "CO1", "service_code": "AR", "ref_no": "ARC-DEC-1", "particular": "PAY 1", "dr": 0.00, "cr": 0.10},
            {"id": 22, "tx_date": "2026-01-03", "firm_code": "CO1", "service_code": "AR", "ref_no": "ARC-DEC-2", "particular": "PAY 2", "dr": 0.00, "cr": 0.20},
        ]
        dec_res = calculate_fifo_aging(dec_txs, datetime.date(2026, 1, 10))
        assert dec_res["open_invoices"] == [] and dec_res["buckets"]["total"] == 0.00 and dec_res["net_balance"] == 0.00
        print("  [PASS] 10. Per-firm FIFO isolation, Pass 1 word-boundary regex (AR-202601 vs AR-20260105), Decimal precision, & parse_date verified.")

        # 11. 10 Concurrent Audit Threads -> SHA-256 hash chain remains 100% intact
        thread_errors = []
        def _audit_worker(idx):
            try:
                for step in range(5):
                    AuditRepository.append_log(f"worker{idx}", "CONCURRENT_TEST", f"T{idx}-{step}", "stress")
            except Exception as exc:
                thread_errors.append(exc)

        threads = [threading.Thread(target=_audit_worker, args=(i,)) for i in range(10)]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        assert not thread_errors, f"Concurrent audit threads failed: {thread_errors}"
        ig_after = bk_eng.verify_database_and_audit_integrity()
        assert ig_after["healthy"] and ig_after["audit_chain_intact"], f"Audit chain broken under concurrency: {ig_after}"
        print(f"  [PASS] 11. 10 concurrent audit threads (50 parallel writes) kept SHA-256 chain 100% intact ({ig_after['audit_records_verified']} blocks verified).")

        # 12. Legacy 120k PBKDF2 compatibility + 600k upgrade, session invalidation on PIN change,
        #     Preset custom_columns restore, inactive client in Aged Debtors, safe ImportBatch undo, & CASCADE migration
        # 12a. 600k hash format & legacy 120k backward compatibility
        h600, s600 = db_eng.hash_password("TestPin99")
        assert h600.startswith("pbkdf2_sha256$600000$") and db_eng.verify_password("TestPin99", h600, s600)
        legacy_salt = os.urandom(16).hex()
        legacy_raw = hashlib.pbkdf2_hmac("sha256", b"LegacyPin1", bytes.fromhex(legacy_salt), 120000).hex()
        assert db_eng.verify_password("LegacyPin1", legacy_raw, legacy_salt)
        assert not db_eng.verify_password("WrongPin", legacy_raw, legacy_salt)

        # 12b. Session invalidation when UserRepository.save_user() changes new_pin
        tok_u1 = create_session("user1")
        assert get_session_user(tok_u1) is not None
        UserRepository.save_user(
            user_id=u1["id"], username="user1", display_name="AR Clerk", staff_id="ID-001",
            is_admin=False, is_active=True, allowed_services="AR", new_pin="9991"
        )
        assert get_session_user(tok_u1) is None, "Active session must be invalidated when new_pin is changed!"

        # 12c. PresetRepository.load_slot() restores custom_columns
        PresetRepository.save_slot(2, "With Tax File Col", "admin")
        cols_before = ClientCustomColumnRepository.get_all(include_inactive=True)
        tax_col = next(c for c in cols_before if c["col_key"] == "tax_file_no")
        ClientCustomColumnRepository.delete_column(tax_col["id"])
        assert all(c["col_key"] != "tax_file_no" for c in ClientCustomColumnRepository.get_all(include_inactive=True))
        PresetRepository.load_slot(2)
        assert any(c["col_key"] == "tax_file_no" for c in ClientCustomColumnRepository.get_all(include_inactive=True)), "Preset load_slot failed to restore custom_columns!"

        # 12d. Inactive client with non-zero balance still appears in Aged Debtors report & dashboard summary works
        ClientRepository.deactivate_client("C-103")
        aged = ReportRepository.get_full_aged_debtors_report("2026-12-31")
        assert any(r["client_code"] == "C-103" and r["net_balance"] > 0 for r in aged), "Inactive client with balance missing from Aged Debtors!"
        dash = TransactionRepository.get_dashboard_summary()
        assert dash["tx_count"] > 0 and dash["aging_buckets"]["total"] >= 0

        # 12e. ImportBatch undo safety: CLIENTS undo preserves client with transactions; BILLING undo restores hard-deleted row
        cres_u = ClientRepository.save_or_update(code="C-UNDO1", name="UNDO PROTECTED CLIENT SDN BHD")
        tx_undo_id = TransactionRepository.add_transaction(
            client_code="C-UNDO1", tx_date="2026-06-10", firm_code="CO1",
            service_code="AR", tx_type="Invoice", ref_no="AR-20260699",
            particular="PROTECTED TX", dr=400.0, cr=0.0, created_by="admin"
        )
        cb_id = ImportBatchRepository.create_batch(
            batch_type="CLIENTS", filename="c_test.xlsx", username="admin",
            added_count=1, edited_count=0, deleted_count=0,
            undo_payload={"added_ids": [cres_u["id"]], "previous_rows": []}
        )
        c_undo_res = ImportBatchRepository.undo_batch(cb_id, "admin")
        assert cres_u["id"] in c_undo_res["preserved_clients"], "CLIENTS undo must preserve client with transactions!"
        assert ClientRepository.get_by_code("C-UNDO1", include_inactive=True) is not None
        assert TransactionRepository.get_by_id(tx_undo_id) is not None

        snap_tx = TransactionRepository.get_by_id(tx_undo_id)
        TransactionRepository.void_or_delete_transaction(tx_undo_id, "admin", force_hard_delete=True)
        assert TransactionRepository.get_by_id(tx_undo_id) is None
        bb_id = ImportBatchRepository.create_batch(
            batch_type="BILLING", filename="b_test.xlsx", username="admin",
            added_count=0, edited_count=0, deleted_count=1,
            undo_payload={"added_ids": [], "previous_rows": [snap_tx]}
        )
        b_undo_res = ImportBatchRepository.undo_batch(bb_id, "admin")
        assert b_undo_res["restored_missing_rows"] == 1
        assert TransactionRepository.get_by_id(tx_undo_id) is not None, "BILLING undo failed to restore hard-deleted row!"

        # 12f. Safe ON DELETE CASCADE -> ON DELETE RESTRICT table-rebuild migration test on an isolated legacy DB
        legacy_dir = tempfile.mkdtemp(prefix="bdesk_legacy_mig_")
        orig_db_path = db_eng.DB_PATH
        try:
            leg_db = os.path.join(legacy_dir, "legacy.db")
            lc = sqlite3.connect(leg_db)
            lc.executescript("""
                CREATE TABLE companies (code TEXT PRIMARY KEY, name TEXT NOT NULL, reg_no TEXT, address TEXT, phone TEXT, email TEXT, is_active INTEGER DEFAULT 1);
                CREATE TABLE departments (code TEXT PRIMARY KEY, name TEXT NOT NULL, firm_code TEXT NOT NULL REFERENCES companies(code), ref_prefix_inv TEXT, ref_prefix_cn TEXT, ref_prefix_col TEXT, ref_mode TEXT DEFAULT 'YYYYMM_2', default_particular TEXT, is_active INTEGER DEFAULT 1);
                CREATE TABLE clients (id INTEGER PRIMARY KEY AUTOINCREMENT, client_code TEXT UNIQUE NOT NULL, company_name TEXT NOT NULL, co_new TEXT, attn TEXT, address TEXT, phone TEXT, email TEXT, is_active INTEGER DEFAULT 1, created_at TEXT NOT NULL, updated_at TEXT NOT NULL);
                CREATE TABLE transactions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
                    client_code TEXT NOT NULL, company_name TEXT NOT NULL, tx_date TEXT NOT NULL,
                    firm_code TEXT NOT NULL REFERENCES companies(code), service_code TEXT NOT NULL REFERENCES departments(code),
                    tx_type TEXT NOT NULL CHECK(tx_type IN ('Invoice', 'CreditNote', 'Collection')),
                    ref_no TEXT NOT NULL, particular TEXT, dr REAL DEFAULT 0.0, cr REAL DEFAULT 0.0,
                    bank_account TEXT, remark TEXT, source_file TEXT, source_sheet TEXT, source_row INTEGER,
                    created_by TEXT, created_at TEXT NOT NULL
                );
                INSERT INTO companies (code, name) VALUES ('CO1', 'SAMPLE COMPANY 1 SDN BHD');
                INSERT INTO departments (code, name, firm_code) VALUES ('AR', 'AR', 'CO1');
                INSERT INTO clients (id, client_code, company_name, created_at, updated_at) VALUES (1, 'C-001', 'LEGACY CLIENT', '2026-01-01', '2026-01-01');
                INSERT INTO transactions (id, client_id, client_code, company_name, tx_date, firm_code, service_code, tx_type, ref_no, dr, cr, created_at)
                    VALUES (1, 1, 'C-001', 'LEGACY CLIENT', '2026-01-05', 'CO1', 'AR', 'Invoice', 'AR-20260101', 250.0, 0.0, '2026-01-05');
            """)
            lc.commit()
            lc.close()

            db_eng.DB_PATH = leg_db
            db_eng.init_database()
            lc2 = sqlite3.connect(leg_db)
            new_sql = lc2.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='transactions'").fetchone()[0]
            assert "ON DELETE RESTRICT" in new_sql.upper() and "ON DELETE CASCADE" not in new_sql.upper(), f"Migration failed: {new_sql}"
            assert "NOT (DR > 0 AND CR > 0)" in new_sql.upper(), f"CHECK missing after migration: {new_sql}"
            row_cnt = lc2.execute("SELECT COUNT(*) FROM transactions WHERE ref_no = 'AR-20260101'").fetchone()[0]
            assert row_cnt == 1, "Migration lost existing transaction data!"
            lc2.close()
        finally:
            db_eng.DB_PATH = orig_db_path
            shutil.rmtree(legacy_dir, ignore_errors=True)
        print("  [PASS] 12. 600k/120k PBKDF2, PIN-change session kill, Preset custom_columns, Inactive Aged Debtors, Safe Undo, & CASCADE->RESTRICT migration verified.")

        # =====================================================================
        # PHASE 2 REGRESSION TESTS: Security, Backups, Excel Bridge & Web Server
        # =====================================================================
        import hmac as _hmac
        import secrets as _secrets
        from security.auth import change_user_password
        from excel_bridge.importer import apply_billing_sheet_diff, preview_billing_sheet_diff

        # 13. Security Headers, No User Enumeration on /api/public/login-roster, & HTTP 413 on >25MB
        req_pub = urllib.request.Request(base_url + "/api/public/login-roster")
        with urllib.request.urlopen(req_pub, timeout=10) as resp_pub:
            assert resp_pub.headers.get("X-Content-Type-Options") == "nosniff"
            assert resp_pub.headers.get("X-Frame-Options") == "DENY"
            assert resp_pub.headers.get("Referrer-Policy") == "same-origin"
            pub_data = json.loads(resp_pub.read().decode("utf-8"))
            assert "users" not in pub_data and "brand" in pub_data, f"Login roster must not enumerate users: {pub_data}"

        req_big = urllib.request.Request(
            base_url + "/api/login", data=b"{}",
            headers={"Content-Type": "application/json", "Content-Length": str(30 * 1024 * 1024)},
            method="POST"
        )
        # Verify MAX_POST_BYTES constant & handler check cleanly via socket
        s_raw = socket.create_connection(("127.0.0.1", port), timeout=5)
        s_raw.sendall(b"POST /api/login HTTP/1.1\r\nHost: 127.0.0.1\r\nContent-Type: application/json\r\nContent-Length: 30000000\r\nConnection: close\r\n\r\n")
        resp_413 = s_raw.recv(4096)
        s_raw.close()
        assert b"413" in resp_413.splitlines()[0], f"Expected HTTP 413 for >25MB POST, got {resp_413[:80]}"

        # 14. Permission bypasses closed:
        #     - tx_edit_own=True, tx_delete=False MUST get 403 on /api/transactions/void
        #     - AR-only user cannot pull AUD /api/ref-next, AUD template, or AUD transactions in /api/statements/preview
        code, _ = admin.request_json("/api/users", "POST", {
            "id": u1["id"], "username": "user1", "staff_id": "ID-001", "display_name": "AR Clerk",
            "is_active": True, "is_admin": False, "allowed_services": "AR", "new_pin": "1231",
            "permissions": {
                "clients_view": True, "clients_add": False, "clients_edit": False, "clients_delete": False,
                "clients_export": True, "clients_import": False, "clients_columns": False,
                "tx_view": True, "tx_add": True, "tx_edit_own": True, "tx_edit_any": False,
                "tx_delete": False, "tx_export": True, "tx_import": True,
                "stmt_view": True, "stmt_export": True, "tpl_download": True,
                "rep_view": False, "rep_export": False
            }
        })
        assert code == 200
        staff1_fresh = TestClient(base_url)
        c_l, r_l = staff1_fresh.request_json("/api/login", "POST", {"username": "user1", "password": "1231"})
        assert c_l == 200 and r_l["success"]

        # Create own AR transaction, then try to void it with tx_edit_own=True & tx_delete=False -> MUST be 403!
        c_own, own_tx = staff1_fresh.request_json("/api/billing", "POST", {
            "client_code": "C-101", "tx_date": "2026-06-15", "firm_code": "CO1",
            "service_code": "AR", "tx_type": "Invoice", "ref_no": "AR-20260677",
            "particular": "OWN TX", "dr": 120.0, "cr": 0.0
        })
        assert c_own == 200
        c_void, _ = staff1_fresh.request_json("/api/transactions/void", "POST", {"id": own_tx["id"]})
        assert c_void == 403, f"tx_edit_own must NOT allow voiding when tx_delete=False! Got {c_void}"

        # AR-only user blocked from AUD ref-next and AUD billing template
        c_rn, _ = staff1_fresh.request_json("/api/ref-next?service=AUD&type=Invoice")
        assert c_rn == 403, f"AR-only user should get 403 on AUD ref-next, got {c_rn}"
        c_tpl, _ = staff1_fresh.request_json("/api/excel/templates/department-billing?service=AUD")
        assert c_tpl == 403, f"AR-only user should get 403 on AUD template, got {c_tpl}"

        # AR-only user's statement preview for C-101 MUST only include AR transactions (zero AUD/TAX leakage!)
        c_sp, sp_data = staff1_fresh.request_json("/api/statements/preview?code=C-101&date=2026-12-31")
        assert c_sp == 200 and sp_data["success"]
        leaked_svcs = {t["service_code"] for t in sp_data["transactions"] if t["service_code"] != "AR"}
        assert not leaked_svcs, f"AR-only user saw cross-department statement data: {leaked_svcs}"
        print("  [PASS] 13-14. Security headers, no login enumeration, 413 cap, strict tx_delete voiding, & AR-only ref/template/statement isolation verified.")

        # 15. Multipart binary preservation (files ending in \r\n\r\n are NOT truncated!)
        raw_payload = b"BINARY_EXCEL_DATA_0123456789\r\n\r\n"
        bnd = b"----BinaryBoundaryTest"
        mp_body = (
            b"--" + bnd + b"\r\n"
            b'Content-Disposition: form-data; name="file"; filename="test.bin"\r\n'
            b"Content-Type: application/octet-stream\r\n\r\n"
            + raw_payload + b"\r\n--" + bnd + b"--\r\n"
        )
        _, mp_files = ws_mod._parse_multipart(mp_body, bnd)
        assert mp_files["file"][1] == raw_payload, f"Multipart parser corrupted trailing CRLF bytes: {mp_files['file'][1]!r}"

        # 16. Legacy BDESK_ENC_V1 vault read-only decryption fallback
        v1_salt = _secrets.token_bytes(16)
        v1_nonce = _secrets.token_bytes(16)
        v1_km = hashlib.pbkdf2_hmac("sha256", b"LegacyPass1", v1_salt, 200000, dklen=64)
        v1_plain = b"LEGACY_ZIP_CONTENT_OK"
        v1_ct = bk_eng._stream_crypt_v1(v1_plain, v1_km[:32], v1_nonce)
        v1_hdr = bk_eng.EBAK_MAGIC_V1 + v1_salt + v1_nonce
        v1_tag = _hmac.new(v1_km[32:], v1_hdr + v1_ct, hashlib.sha256).digest()
        assert bk_eng.decrypt_vault_bytes(v1_hdr + v1_tag + v1_ct, "LegacyPass1") == v1_plain
        print("  [PASS] 15-16. Multipart trailing \\r\\n\\r\\n preservation & legacy BDESK_ENC_V1 decryption fallback verified.")

        # 17. Invalid/negative Excel rows rejected without partial commits + can_add_client=False refusal
        wb_bad = openpyxl.Workbook()
        ws_b = wb_bad.active
        ws_b.title = "Invoice"
        ws_b.append(["Billing Template"])
        ws_b.append(["Note"])
        ws_b.append([])
        ws_b.append(["No.", "Billing Firm", "Ref. No.", "Company Name", "Month", "Year", "Invoice Date", "Amount", "Statement Description", "Account / Bank", "Internal Remark"])
        ws_b.append(["#", "CO1", "#SAMPLE", "#SAMPLE", "JAN", 2026, "2026-01-01", 100.0, "#SAMPLE", "CASH", ""])
        ws_b.append([1, "CO1", "AR-20260901", "A&M GLOBAL HOLDINGS SDN BHD", "SEP", 2026, "2026-09-01", 250.00, "VALID ROW", "CASH", ""])
        ws_b.append([2, "CO1", "AR-20260902", "A&M GLOBAL HOLDINGS SDN BHD", "SEP", 2026, "2026-09-02", -50.00, "NEGATIVE ROW", "CASH", ""])
        ws_b.append([3, "CO1", "AR-20260903", "A&M GLOBAL HOLDINGS SDN BHD", "SEP", 2026, "BAD-DATE-XYZ", 100.00, "BAD DATE ROW", "CASH", ""])
        buf_bad = io.BytesIO()
        wb_bad.save(buf_bad)
        wb_bad.close()

        st_up, up_res = admin.upload_multipart("/api/excel/upload-billing-sheet", "bad_rows.xlsx", buf_bad.getvalue(), {"firm_code": "CO1", "service_code": "AR"})
        assert st_up == 400 and not up_res["success"] and len(up_res.get("errors", [])) == 2, f"Expected atomic rejection of bad Excel rows: {st_up} {up_res}"
        assert TransactionRepository.get_by_ref("AR-20260901") is None, "Partial commit leaked row 1 from invalid Excel file!"

        # Direct ACID rollback test on apply_billing_sheet_diff (row 1 valid, row 2 bad firm -> row 1 must roll back!)
        acid_rolled_back = False
        try:
            apply_billing_sheet_diff(
                changes=[
                    {"change_id": "a1", "action": "ADD", "record": {"client_code": "C-101", "company_name": "A&M GLOBAL HOLDINGS SDN BHD", "tx_date": "2026-09-05", "firm_code": "CO1", "service_code": "AR", "tx_type": "Invoice", "ref_no": "AR-ACID-OK1", "particular": "P1", "dr": 100.0, "cr": 0.0}},
                    {"change_id": "a2", "action": "ADD", "record": {"client_code": "C-101", "company_name": "A&M GLOBAL HOLDINGS SDN BHD", "tx_date": "2026-09-06", "firm_code": "UNKNOWN_FIRM", "service_code": "AR", "tx_type": "Invoice", "ref_no": "AR-ACID-FAIL", "particular": "P2", "dr": 100.0, "cr": 0.0}},
                ],
                selected_ids=["a1", "a2"], filename="acid.xlsx", username="admin",
                can_add=True, can_add_client=False
            )
        except ValueError:
            acid_rolled_back = True
        assert acid_rolled_back and TransactionRepository.get_by_ref("AR-ACID-OK1") is None, "ACID transaction failed to roll back row 1!"

        # can_add_client=False refuses to auto-create missing client
        res_no_cli = apply_billing_sheet_diff(
            changes=[
                {"change_id": "nc1", "action": "ADD", "record": {"client_code": "", "company_name": "UNREGISTERED GHOST CO", "tx_date": "2026-09-07", "firm_code": "CO1", "service_code": "AR", "tx_type": "Invoice", "ref_no": "AR-NOCLI-1", "particular": "TEST", "dr": 100.0, "cr": 0.0}}
            ],
            selected_ids=["nc1"], filename="nocli.xlsx", username="user1",
            can_add=True, can_add_client=False
        )
        assert res_no_cli["added_count"] == 0 and ClientRepository.get_by_name("UNREGISTERED GHOST CO") is None, "Auto-created client despite can_add_client=False!"
        print("  [PASS] 17. Invalid/negative Excel row rejection, single-transaction ACID rollback, & can_add_client=False guard verified.")

        # 18. Formula injection neutralization (=CMD|...) in Excel exports + Combined Statement header & Net Balance reconciliation
        ClientRepository.save_or_update(code="C-INJ", name="=CMD|' /C calc'!A0", attn="+SUM(A1:A2)", address="@HYPERLINK")
        TransactionRepository.add_transaction(
            client_code="C-INJ", tx_date="2026-06-01", firm_code="CO1",
            service_code="AR", tx_type="Invoice", ref_no="AR-20260650",
            particular="=1+1", dr=500.0, cr=0.0, remark="-EVIL()", created_by="admin"
        )
        TransactionRepository.add_transaction(
            client_code="C-INJ", tx_date="2026-06-02", firm_code="CO2",
            service_code="AUD", tx_type="Invoice", ref_no="AUD-20260050",
            particular="AUDIT FEE", dr=300.0, cr=0.0, created_by="admin"
        )
        TransactionRepository.add_transaction(
            client_code="C-INJ", tx_date="2026-06-03", firm_code="CO1",
            service_code="AR", tx_type="Collection", ref_no="ARC-20260650",
            particular="ADVANCE", dr=0.0, cr=700.0, created_by="admin"
        )
        st_cm_exp, cm_exp_bytes, _, _ = admin.request_bytes("/api/excel/export-client-master")
        assert st_cm_exp == 200
        wb_inj = openpyxl.load_workbook(io.BytesIO(cm_exp_bytes))
        ws_inj = wb_inj["Client Master"]
        inj_vals = [ws_inj.cell(r, 2).value for r in range(2, ws_inj.max_row + 1)]
        assert "'=CMD|' /C calc'!A0" in inj_vals, f"Formula injection NOT neutralized in Client Master export: {inj_vals}"
        wb_inj.close()

        st_stmt_exp, stmt_exp_bytes, _, _ = admin.request_bytes("/api/statements/download?code=C-INJ&date=2026-06-30")
        assert st_stmt_exp == 200
        wb_st = openpyxl.load_workbook(io.BytesIO(stmt_exp_bytes))
        ws_st = wb_st["STATEMENT"]
        all_cells = [ws_st.cell(r, c).value for r in range(1, ws_st.max_row + 1) for c in range(1, 9)]
        assert any(isinstance(v, str) and v.startswith("COMBINED STATEMENT") for v in all_cells), "Multi-firm statement missing combined header!"
        assert "'=1+1" in all_cells, "Formula injection NOT neutralized in Statement export!"
        assert "NET BALANCE" in all_cells and "Advance / On-Account Credit" in all_cells, "Aging box missing Advance Credit / NET BALANCE!"
        # Net balance = 500 + 300 - 700 = 100.00 (CO2 open 300.00 minus CO1 advance credit 200.00)
        # Aging box spans Columns C..H so NET BALANCE aligns cleanly under Column H (col 8) TOTAL OUTSTANDING
        nb_idx_row = next(r for r in range(1, ws_st.max_row + 1) if ws_st.cell(r, 8).value == "NET BALANCE")
        assert float(ws_st.cell(nb_idx_row + 1, 8).value) == 100.00, f"Aging NET BALANCE did not reconcile: {ws_st.cell(nb_idx_row + 1, 8).value}"
        assert ws_st.column_dimensions["F"].width >= 12.0, "Aging >90 days column too narrow (risk of #### overflow)!"
        assert (ws_st.row_dimensions[nb_idx_row].height or 0) >= 28, "Aging header row height too short for wrapped labels!"
        wb_st.close()
        print("  [PASS] 18. Excel formula injection neutralization (=CMD|...) & combined Statement Net Balance reconciliation verified.")

        # 19. PIN change session revocation (preserves own session, kills other session) + Admin 8-char PIN enforcement
        ok_short, msg_short = change_user_password("admin", "1234", current_password="8888", requesting_user={"username": "admin", "is_admin": True})
        assert not ok_short and "8 characters" in msg_short, f"Admin PIN < 8 chars must be rejected: {ok_short} {msg_short}"

        tok_u1_a = create_session("user1")
        tok_u1_b = create_session("user1")
        ok_ch, _ = change_user_password("user1", "5678", current_password="1231", requesting_user={"username": "user1", "is_admin": False, "token": tok_u1_a})
        assert ok_ch
        assert get_session_user(tok_u1_a) is not None, "Caller's own active session should remain valid after self PIN change"
        assert get_session_user(tok_u1_b) is None, "Other active sessions MUST be revoked when PIN changes!"

        # 20. Login rate limiting: 5 failed attempts trigger HTTP 429
        rl_client = TestClient(base_url)
        statuses = []
        for _ in range(5):
            st_rl, _ = rl_client.request_json("/api/login", "POST", {"username": "user2", "password": "wrong"})
            statuses.append(st_rl)
        assert statuses[:4] == [401, 401, 401, 401] and statuses[4] == 429, f"Expected 4x401 then 429 on 5th failed login, got {statuses}"
        st_6th, _ = rl_client.request_json("/api/login", "POST", {"username": "user2", "password": "1232"})
        assert st_6th == 429, f"Locked account must stay 429 during 5-minute lockout, got {st_6th}"
        print("  [PASS] 19-20. Admin 8-char PIN rule, PIN-change session revocation, & 5-failure HTTP 429 login rate limit verified.")

        # 21. Final Audit Regressions:
        #     - Cross-dept #DELETE & custom-ref EDIT/hijack blocked in billing Excel diff/apply
        #     - Empty allowed_services gets [] on /api/resources/catalog
        #     - AR-only user sees only AR balances/reports on /api/clients, /api/reports/aged-debtors, /api/reports/bank-recon, /api/dashboard
        #     - Editing a voided tx via Excel restores is_voided = 0
        TransactionRepository.add_transaction(
            client_code="C-101", tx_date="2026-06-20", firm_code="CO2",
            service_code="AUD", tx_type="Invoice", ref_no="CUSTOMAUD99",
            particular="SECRET AUDIT FEE", dr=4321.00, cr=0.0, created_by="admin"
        )
        wb_probe = openpyxl.Workbook()
        ws_p = wb_probe.active
        ws_p.title = "Invoice"
        ws_p.append(["Billing Template"])
        ws_p.append(["Note"])
        ws_p.append([])
        ws_p.append(["No.", "Billing Firm", "Ref. No.", "Company Name", "Month", "Year", "Invoice Date", "Amount", "Statement Description", "Account / Bank", "Internal Remark"])
        ws_p.append(["#", "CO1", "#SAMPLE", "#SAMPLE", "JAN", 2026, "2026-01-01", 100.0, "#SAMPLE", "CASH", ""])
        ws_p.append(["#DELETE", "CO1", "AUD-20260001", "A&M GLOBAL HOLDINGS SDN BHD", "JUN", 2026, "2026-06-20", 10.0, "", "", ""])
        ws_p.append([1, "CO1", "CUSTOMAUD99", "A&M GLOBAL HOLDINGS SDN BHD", "JUN", 2026, "2026-06-20", 1.0, "HIJACK ATTEMPT", "CASH", ""])
        buf_probe = io.BytesIO()
        wb_probe.save(buf_probe)
        wb_probe.close()

        # Re-login user1 (PIN was changed to 5678 in test 19) with AR-only + rep_view=True + tx_edit_any=True
        code, _ = admin.request_json("/api/users", "POST", {
            "id": u1["id"], "username": "user1", "staff_id": "ID-001", "display_name": "AR Senior",
            "is_active": True, "is_admin": False, "allowed_services": "AR",
            "permissions": {
                "clients_view": True, "tx_view": True, "tx_add": True, "tx_edit_any": True,
                "tx_import": True, "rep_view": True, "tpl_download": True
            }
        })
        assert code == 200
        ar_senior = TestClient(base_url)
        c_ar, r_ar = ar_senior.request_json("/api/login", "POST", {"username": "user1", "password": "5678"})
        assert c_ar == 200 and r_ar["success"]

        st_pr, pr_res = ar_senior.upload_multipart("/api/excel/preview-billing-sheet", "probe.xlsx", buf_probe.getvalue(), {"service_code": "AR"})
        assert st_pr == 200 and len(pr_res["changes"]) == 0, f"AR-only user leaked/matched AUD transactions in Excel preview: {pr_res}"
        # Even direct call to apply_billing_sheet_diff cannot hijack CUSTOMAUD99
        hijack_res = apply_billing_sheet_diff(
            changes=[{"change_id": "hj1", "action": "EDIT", "record": {"client_code": "C-101", "company_name": "A&M GLOBAL HOLDINGS SDN BHD", "tx_date": "2026-06-20", "firm_code": "CO1", "service_code": "AR", "tx_type": "Invoice", "ref_no": "CUSTOMAUD99", "particular": "HIJACKED", "dr": 1.0, "cr": 0.0}}],
            selected_ids=["hj1"], filename="hijack.xlsx", username="user1",
            can_edit_any=True, allowed_services=["AR"]
        )
        assert hijack_res["edited_count"] == 0 and TransactionRepository.get_by_ref("CUSTOMAUD99")["service_code"] == "AUD"

        # AR-only user's /api/clients, /api/reports/aged-debtors, & /api/dashboard must NOT include CO2/AUD transactions
        _, c_ar_clients = ar_senior.request_json("/api/clients?q=C-103")
        assert c_ar_clients["clients"] == []  # C-103 was deactivated in test 12d
        _, c_ar_c101 = ar_senior.request_json("/api/clients?q=C-101")
        _, c_adm_c101 = admin.request_json("/api/clients?q=C-101")
        assert c_ar_c101["clients"][0]["current_balance"] < c_adm_c101["clients"][0]["current_balance"], "AR-only /api/clients leaked CO2/AUD balance!"
        _, ar_aged = ar_senior.request_json("/api/reports/aged-debtors?date=2026-12-31")
        assert all(r["client_code"] != "C-103" for r in ar_aged["rows"]), "AR-only aged debtors leaked AUD-only client C-103!"
        _, ar_dash = ar_senior.request_json("/api/dashboard")
        assert "CO2" not in ar_dash["summary"]["firm_stats"], f"AR-only dashboard leaked CO2 firm stats: {ar_dash['summary']['firm_stats']}"

        # User with empty allowed_services gets [] departments on /api/resources/catalog
        u3_client = TestClient(base_url)
        c_u3, r_u3 = u3_client.request_json("/api/login", "POST", {"username": "user3", "password": "1233"})
        assert c_u3 == 200 and r_u3["success"]
        _, cat_u3 = u3_client.request_json("/api/resources/catalog")
        assert cat_u3["departments"] == [], f"User with empty allowed_services leaked departments in catalog: {cat_u3['departments']}"

        # Editing a voided transaction via apply_billing_sheet_diff restores is_voided = 0
        void_tid = TransactionRepository.add_transaction(
            client_code="C-101", tx_date="2026-06-21", firm_code="CO1",
            service_code="AR", tx_type="Invoice", ref_no="AR-VOID-RESTORE",
            particular="TO BE VOIDED", dr=200.0, cr=0.0, created_by="admin"
        )
        TransactionRepository.void_or_delete_transaction(void_tid, "admin", reason="mistake")
        assert TransactionRepository.get_by_id(void_tid)["is_voided"] == 1
        rest_res = apply_billing_sheet_diff(
            changes=[{"change_id": "rv1", "action": "EDIT", "record": {"client_code": "C-101", "company_name": "A&M GLOBAL HOLDINGS SDN BHD", "tx_date": "2026-06-21", "firm_code": "CO1", "service_code": "AR", "tx_type": "Invoice", "ref_no": "AR-VOID-RESTORE", "particular": "RESTORED", "dr": 200.0, "cr": 0.0}}],
            selected_ids=["rv1"], filename="restore.xlsx", username="admin",
            can_edit_any=True
        )
        assert rest_res["edited_count"] == 1 and TransactionRepository.get_by_id(void_tid)["is_voided"] == 0, "Excel EDIT failed to restore voided transaction!"
        print("  [PASS] 21. Audit regression tests (cross-dept Excel leak/hijack, empty-scope catalog, scoped reports/clients, void restore) verified.")

        # 22. Second-Pass Hardening Regression Tests:
        #     - Inverted Invoice (cr>0) / Collection (dr>0) / CreditNote (dr>0) & Firm/Dept mismatch rejected
        #     - Blank Ref. No. rejected in billing preview (no GEN-AR-6 overwrite) & 2-step apply blocked on row errors
        #     - Inactive client not misclassified as New Client in billing preview
        #     - Invalid ?date=bad & non-int ?limit=abc & missing multipart boundary return HTTP 400 (not 500)
        #     - Cross-origin Origin header blocked with HTTP 403 on authenticated POST
        #     - Malaysian +6012-3456789 phone number round-trip preserves exact value without apostrophe corruption
        #     - Per-IP login rate limit across multiple usernames triggers HTTP 429
        for bad_dir in (
            {"tx_type": "Invoice", "dr": 0.0, "cr": 500.0, "firm_code": "CO1", "service_code": "AR", "ref_no": "AR-INV-CR"},
            {"tx_type": "Collection", "dr": 500.0, "cr": 0.0, "firm_code": "CO1", "service_code": "AR", "ref_no": "ARC-COL-DR"},
            {"tx_type": "CreditNote", "dr": 100.0, "cr": 0.0, "firm_code": "CO1", "service_code": "AR", "ref_no": "ARCN-CN-DR"},
            {"tx_type": "Invoice", "dr": 100.0, "cr": 0.0, "firm_code": "CO2", "service_code": "AR", "ref_no": "AR-WRONGFIRM"},
        ):
            st_d, res_d = admin.request_json("/api/billing", "POST", {
                "client_code": "C-101", "tx_date": "2026-06-22", "particular": "TEST", **bad_dir
            })
            assert st_d == 400 and not res_d["success"], f"Should reject {bad_dir}, got {st_d} {res_d}"

        # Blank Ref. No. rejected as row error + inactive client C-103 NOT marked as New Client + 2-step apply blocked!
        wb_blank = openpyxl.Workbook()
        ws_bl = wb_blank.active
        ws_bl.title = "Invoice"
        ws_bl.append(["Billing Template"])
        ws_bl.append(["Note"])
        ws_bl.append([])
        ws_bl.append(["No.", "Billing Firm", "Ref. No.", "Company Name", "Month", "Year", "Invoice Date", "Amount", "Statement Description", "Account / Bank", "Internal Remark"])
        ws_bl.append(["#", "CO1", "#SAMPLE", "#SAMPLE", "JAN", 2026, "2026-01-01", 100.0, "#SAMPLE", "CASH", ""])
        ws_bl.append([1, "CO1", "", "A&M GLOBAL HOLDINGS SDN BHD", "JUN", 2026, "2026-06-22", 150.0, "BLANK REF", "CASH", ""])
        ws_bl.append([2, "CO2", "AUD-20260699", "CYBERTECH SOLUTIONS (M) SDN BHD", "JUN", 2026, "2026-06-22", 250.0, "INACTIVE CLIENT BILL", "CASH", ""])
        buf_bl = io.BytesIO()
        wb_blank.save(buf_bl)
        wb_blank.close()

        st_bl, bl_prev = admin.upload_multipart("/api/excel/preview-billing-sheet", "blank_ref.xlsx", buf_bl.getvalue(), {"service_code": "AR"})
        assert st_bl == 200 and len(bl_prev.get("errors", [])) == 1 and "Missing Reference No" in bl_prev["errors"][0], f"Blank ref not rejected: {bl_prev}"
        inact_chg = next((c for c in bl_prev["changes"] if c["key"] == "AUD-20260699"), None)
        assert inact_chg is not None and not inact_chg["record"]["auto_create_client"], f"Inactive client C-103 misclassified as New Client: {inact_chg}"
        assert "INACTIVE" in (inact_chg.get("warning") or ""), f"Missing inactive client warning: {inact_chg}"
        # 2-step apply MUST refuse to commit preview containing row errors!
        st_ap_err, ap_err = admin.request_json("/api/excel/apply-billing-sheet", "POST", {
            "preview_id": bl_prev["preview_id"], "selected_ids": [inact_chg["change_id"]]
        })
        assert st_ap_err == 400 and not ap_err["success"], f"2-step apply should block preview with row errors: {st_ap_err} {ap_err}"

        # HTTP 400 on invalid ?date=bad, non-int ?limit=abc, and missing multipart boundary=
        st_bd, _ = admin.request_json("/api/reports/aged-debtors?date=bad-date")
        assert st_bd == 400, f"Expected 400 on invalid aged-debtors date, got {st_bd}"
        st_br, _ = admin.request_json("/api/reports/bank-recon?start=not-a-date")
        assert st_br == 400, f"Expected 400 on invalid bank-recon start date, got {st_br}"
        st_lm, _ = admin.request_json("/api/clients?limit=abc")
        assert st_lm == 400, f"Expected 400 on non-int limit, got {st_lm}"
        st_lo, _ = admin.request_json("/api/ledger?offset=xyz")
        assert st_lo == 400, f"Expected 400 on non-int offset, got {st_lo}"

        req_nobnd = urllib.request.Request(
            base_url + "/api/excel/preview-client-master", data=b"junk",
            headers={"Content-Type": "multipart/form-data"}, method="POST"
        )
        try:
            admin.opener.open(req_nobnd, timeout=5)
            assert False, "Missing multipart boundary should return 400!"
        except urllib.error.HTTPError as e:
            assert e.code == 400, f"Expected 400 on missing multipart boundary, got {e.code}"

        # Cross-origin Origin header blocked with HTTP 403 on authenticated POST
        req_csrf = urllib.request.Request(
            base_url + "/api/clients", data=json.dumps({"name": "CSRF EVIL"}).encode("utf-8"),
            headers={"Content-Type": "application/json", "Origin": "https://evil.example"}, method="POST"
        )
        try:
            admin.opener.open(req_csrf, timeout=5)
            assert False, "Cross-origin POST should return 403!"
        except urllib.error.HTTPError as e:
            assert e.code == 403, f"Expected 403 on cross-origin POST, got {e.code}"

        # Malaysian +6012-3456789 phone number round-trip preserves exact value without apostrophe corruption
        ClientRepository.save_or_update(code="C-MYPHONE", name="MALAYSIA PHONE TEST SDN BHD", phone="+6012-3456789")
        st_ph, ph_xlsx, _, _ = admin.request_bytes("/api/excel/export-client-master")
        assert st_ph == 200
        wb_ph = openpyxl.load_workbook(io.BytesIO(ph_xlsx))
        ws_ph = wb_ph["Client Master"]
        ph_row = next(r for r in range(2, ws_ph.max_row + 1) if ws_ph.cell(r, 1).value == "C-MYPHONE")
        assert ws_ph.cell(ph_row, 6).value == "+6012-3456789", f"Phone corrupted on export: {ws_ph.cell(ph_row, 6).value!r}"
        assert ws_ph.cell(ph_row, 6).quotePrefix is True, "Phone cell should set quotePrefix=True"
        wb_ph.close()
        st_ph_diff, ph_diff = admin.upload_multipart("/api/excel/preview-client-master", "roundtrip_phone.xlsx", ph_xlsx)
        assert st_ph_diff == 200 and all(c["key"] != "C-MYPHONE" for c in ph_diff["changes"]), f"Phone caused fake EDIT on round-trip: {ph_diff['changes']}"

        # 23. v4 Polish Regression Tests:
        #     - Step 1 Billing preview catches Firm/Dept mismatch immediately (CO2 on AR row)
        #     - Full Readable Databook preserves +6012-3456789 with quotePrefix=True
        #     - BillingRequestHandler.timeout == 30 & ledger.html #txm-bank is a <select>
        wb_mm = openpyxl.Workbook()
        ws_mm = wb_mm.active
        ws_mm.title = "Invoice"
        ws_mm.append(["Billing Template"])
        ws_mm.append(["Note"])
        ws_mm.append([])
        ws_mm.append(["No.", "Billing Firm", "Ref. No.", "Company Name", "Month", "Year", "Invoice Date", "Amount", "Statement Description", "Account / Bank", "Internal Remark"])
        ws_mm.append(["#", "CO1", "#SAMPLE", "#SAMPLE", "JAN", 2026, "2026-01-01", 100.0, "#SAMPLE", "CASH", ""])
        ws_mm.append([1, "CO2", "AR-20260655", "A&M GLOBAL HOLDINGS SDN BHD", "JUN", 2026, "2026-06-22", 150.0, "WRONG FIRM FOR AR", "CASH", ""])
        buf_mm = io.BytesIO()
        wb_mm.save(buf_mm)
        wb_mm.close()
        st_mm, mm_prev = admin.upload_multipart("/api/excel/preview-billing-sheet", "firm_mismatch.xlsx", buf_mm.getvalue(), {"service_code": "AR"})
        assert st_mm == 200 and len(mm_prev.get("errors", [])) == 1 and "does not match department 'AR'" in mm_prev["errors"][0], f"Firm/Dept mismatch not flagged at Step 1: {mm_prev}"

        st_fb2, fb2_bytes, _, _ = admin.request_bytes("/api/settings/export-full-databook")
        assert st_fb2 == 200
        wb_fb2 = openpyxl.load_workbook(io.BytesIO(fb2_bytes))
        ws_fb_cli = wb_fb2["1_Clients"]
        fb_ph_row = next(r for r in range(2, ws_fb_cli.max_row + 1) if ws_fb_cli.cell(r, 1).value == "C-MYPHONE")
        assert ws_fb_cli.cell(fb_ph_row, 6).value == "+6012-3456789" and ws_fb_cli.cell(fb_ph_row, 6).quotePrefix is True
        wb_fb2.close()

        assert ws_mod.BillingRequestHandler.timeout == 30
        st_led_html, led_html, _, _ = admin.request_bytes("/ledger")
        assert st_led_html == 200 and b'<select id="txm-bank">' in led_html
        print("  [PASS] 23. v4 polish (Step 1 Firm/Dept mismatch error, Databook +60 quotePrefix, HTTP 30s timeout, ledger bank dropdown) verified.")

        # Per-IP login rate limit across multiple usernames triggers HTTP 429
        ip_spray = TestClient(base_url)
        hit_429 = False
        for i in range(25):
            st_sp, _ = ip_spray.request_json("/api/login", "POST", {"username": f"spray_user_{i}", "password": "wrong"})
            if st_sp == 429:
                hit_429 = True
                break
        assert hit_429, "Per-IP login rate limit failed to trigger HTTP 429 across distinct usernames!"
        print("  [PASS] 22. Second-pass hardening (tx_type/DrCr & firm/dept checks, blank Ref rejection, 400 guards, CSRF Origin, +60 phone round-trip, per-IP rate limit) verified.")

        print("\n=================================================================")
        print("  ALL BILLING DESK E2E, PHASE 1 & PHASE 2 SUITES PASSED (100%)!")
        print("=================================================================")
    finally:
        httpd.shutdown()
        httpd.server_close()
        shutil.rmtree(TEMP_ROOT, ignore_errors=True)


if __name__ == "__main__":
    run_all_tests()
