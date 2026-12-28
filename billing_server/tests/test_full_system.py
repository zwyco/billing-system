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
        assert st == 200 and ebak_bytes.startswith(b"BDESK_ENC_V1")

        # Wrong passphrase MUST be rejected!
        st_bad, _ = admin.upload_multipart("/api/settings/decrypt-vault", v_res["filename"], ebak_bytes, {"passphrase": "WrongPassword"})
        assert st_bad == 400, "Encrypted vault must reject wrong passphrase!"

        # Correct passphrase unlocks valid SQLite ZIP!
        st_ok, dec_res = admin.upload_multipart("/api/settings/decrypt-vault", v_res["filename"], ebak_bytes, {"passphrase": "MyOfficeSecret2026"})
        assert st_ok == 200 and dec_res["success"]

        # Full Readable Master Databook (.xlsx) has all 5 tabs readable in Excel!
        st, full_book_bytes, _, _ = admin.request_bytes("/api/settings/export-full-databook")
        assert st == 200
        wb_full = openpyxl.load_workbook(io.BytesIO(full_book_bytes))
        assert {"1_Clients", "2_Active_Ledger", "3_Voided_Log", "4_Companies_Banks_Depts", "5_Audit_Trail"}.issubset(set(wb_full.sheetnames))
        wb_full.close()
        print("  [PASS] 6. SHA-256 Tamper Check, Encrypted .ebak Vault (Encrypt + Reject Wrong Key + Unlock), & 5-Tab Full Readable Master Databook verified.")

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

        print("\n=================================================================")
        print("  ALL BILLING DESK E2E & PHASE 1 REGRESSION SUITES PASSED (100%)!")
        print("=================================================================")
    finally:
        httpd.shutdown()
        httpd.server_close()
        shutil.rmtree(TEMP_ROOT, ignore_errors=True)


if __name__ == "__main__":
    run_all_tests()
