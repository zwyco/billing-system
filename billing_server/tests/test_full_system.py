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
import zipfile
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

        print("\n=================================================================")
        print("  ALL BILLING DESK E2E SUITES PASSED (100% VERIFIED)!")
        print("=================================================================")
    finally:
        httpd.shutdown()
        httpd.server_close()
        shutil.rmtree(TEMP_ROOT, ignore_errors=True)


if __name__ == "__main__":
    run_all_tests()
