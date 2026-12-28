"""
importer.py — Smart 2-Step Excel Diff Preview & Bi-Directional Sync Engine
Supports:
  1. Downloading either a Blank Template OR a Live Original Excel Export, editing offline in Excel,
     and uploading back with an interactive BEFORE-SAVE Change Preview (Added / Edited Old→New / Deleted / Warnings)!
  2. Automatic parsing of Dynamic Custom Client Columns.
  3. Parsing both Multi-Tab Billing Templates (Invoice/Credit Note/Collection) AND Single-Tab Live Ledger Exports!
  4. Recording every confirmed upload into ImportBatchRepository so Admin can Undo any upload batch in 1 click!
"""
import os
import re
import json
import datetime
from typing import Dict, Any, Optional, List, Tuple
import openpyxl

from database.db_engine import get_db
from database.repository import (
    ClientRepository, ClientCustomColumnRepository, TransactionRepository,
    AuditRepository, DepartmentRepository, BankRepository, ImportBatchRepository
)
from engine.fifo_aging import parse_date

_SAFE_PHONE_RE = re.compile(r"^\+\d[\d\s\-()]{4,}$")


def _clean_str(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    # Preserve Malaysian/international phone numbers (+60...) if previously exported with leading apostrophe
    if len(s) >= 6 and s[0] == "'" and _SAFE_PHONE_RE.match(s[1:]):
        return s[1:]
    return s


def _is_delete_marker(text: str) -> bool:
    u = text.strip().upper()
    return u in ("#DELETE", "[DELETE]", "DELETE", "#VOID", "[VOID]", "VOID") or u.startswith("#DELETE ") or u.startswith("[DELETE]")


def _is_sample_row(*vals: str) -> bool:
    for v in vals:
        if not v:
            continue
        u = v.strip().upper()
        if _is_delete_marker(u):
            return False
        if (
            v.strip().startswith("#") or
            "[SAMPLE]" in u or "(SAMPLE" in u or
            "SAMPLE ROW" in u or "SAMPLE CLIENT" in u or
            "EDIT TO YOUR" in u or "OVERWRITE THIS ROW" in u or
            "← REPLACE" in u or "← EDIT" in u
        ):
            return True
    return False


def _parse_excel_date(val) -> Optional[str]:
    """Strictly parses an Excel date cell into YYYY-MM-DD; returns None if blank or unparseable."""
    if val is None:
        return None
    if isinstance(val, datetime.datetime):
        return val.date().strftime("%Y-%m-%d")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)):
        if 1000 < val < 100000:
            base = datetime.date(1899, 12, 30)
            return (base + datetime.timedelta(days=int(val))).strftime("%Y-%m-%d")
        return None
    s = _clean_str(val)
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y", "%m/%d/%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


def _parse_float(val) -> float:
    """Parses a non-negative monetary amount; raises ValueError on negative or invalid numeric values."""
    if val is None:
        return 0.0
    if isinstance(val, bool):
        raise ValueError(f"Invalid numeric amount: {val!r}")
    if isinstance(val, (int, float)):
        num = round(float(val), 2)
        if num < 0:
            raise ValueError(f"Negative amount ({num}) is not allowed.")
        return num
    s = _clean_str(val).replace(",", "").replace("RM", "").replace("rm", "").replace("$", "").replace(" ", "")
    if s == "-" or not s:
        return 0.0
    if s.startswith("(") and s.endswith(")"):
        raise ValueError(f"Negative amount ({val}) is not allowed.")
    try:
        num = round(float(s), 2)
    except ValueError as exc:
        raise ValueError(f"Invalid monetary amount: {val!r}") from exc
    if num < 0:
        raise ValueError(f"Negative amount ({num}) is not allowed.")
    return num


# ===========================================================================
# 1. CLIENT MASTER SMART DIFF PREVIEW & COMMIT
# ===========================================================================

def preview_client_master_diff(file_path: str, detect_missing_deletes: bool = False) -> Dict[str, Any]:
    """
    Compares an uploaded Client Master Excel file against live SQLite clients
    and returns Added, Edited (with exact field-level Old -> New diffs), and Deleted items.
    """
    if not os.path.exists(file_path):
        return {"success": False, "error": f"File not found: {file_path}"}

    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb["Client Master"] if "Client Master" in wb.sheetnames else wb.active

    hdr_row = 1
    cmap: Dict[str, int] = {}
    raw_headers: Dict[int, str] = {}
    for r in range(1, min(15, ws.max_row + 1)):
        row_vals = {}
        r_orig = {}
        for cell in ws[r]:
            if cell.value:
                s_val = str(cell.value).strip()
                row_vals[s_val.upper()] = cell.column
                r_orig[cell.column] = s_val
        if "COMPANY NAME" in row_vals or "CLIENT CODE" in row_vals:
            hdr_row = r
            cmap = row_vals
            raw_headers = r_orig
            break

    if not cmap:
        wb.close()
        return {"success": False, "error": "Could not locate 'Client Code' or 'Company Name' header row."}

    col_code  = cmap.get("CLIENT CODE")
    col_name  = cmap.get("COMPANY NAME")
    col_reg   = cmap.get("CO. NO. (NEW)") or cmap.get("REG NO") or cmap.get("CO NO")
    col_attn  = cmap.get("ATTN") or cmap.get("ATTENTION")
    col_addr  = cmap.get("ADDRESS")
    col_phone = cmap.get("PHONE") or cmap.get("TEL")
    col_email = cmap.get("EMAIL")

    # Match dynamic custom columns (+ auto-detect brand-new extra columns in uploaded Excel!)
    custom_cols = ClientCustomColumnRepository.get_all(include_inactive=False)
    label_to_custom = {c["col_label"].strip().upper(): c for c in custom_cols}
    key_to_custom = {c["col_key"].upper(): c for c in custom_cols}

    KNOWN_STD = {
        "CLIENT CODE", "COMPANY NAME", "CO. NO. (NEW)", "REG NO", "CO NO",
        "ATTN", "ATTENTION", "ADDRESS", "PHONE", "TEL", "EMAIL", "NET BALANCE (RM)", "BALANCE", "BALANCE (RM)"
    }
    col_idx_to_custom: Dict[int, Tuple[str, str]] = {}  # col_idx -> (col_key, col_label)
    new_custom_labels: List[str] = []

    for c_idx, orig_lbl in raw_headers.items():
        up = orig_lbl.upper()
        if up in KNOWN_STD:
            continue
        if up in label_to_custom:
            cc = label_to_custom[up]
            col_idx_to_custom[c_idx] = (cc["col_key"], cc["col_label"])
        elif up in key_to_custom:
            cc = key_to_custom[up]
            col_idx_to_custom[c_idx] = (cc["col_key"], cc["col_label"])
        else:
            # New extra column added by user in Excel!
            import re
            gen_key = re.sub(r"[^a-z0-9_]", "_", orig_lbl.lower()).strip("_") or f"col_{c_idx}"
            col_idx_to_custom[c_idx] = (gen_key, orig_lbl)
            new_custom_labels.append(orig_lbl)

    all_existing = ClientRepository.get_all(limit=10000, include_inactive=True)
    by_code = {c["client_code"].upper(): c for c in all_existing}
    by_name = {c["company_name"].upper(): c for c in all_existing if c.get("is_active")}

    changes = []
    unchanged_count = 0
    seen_codes_in_sheet = set()
    warnings = []
    cid_seq = 1

    for r in range(hdr_row + 1, ws.max_row + 1):
        name = _clean_str(ws.cell(row=r, column=col_name).value) if col_name else ""
        code = _clean_str(ws.cell(row=r, column=col_code).value) if col_code else ""
        if not name and not code:
            continue

        # Check explicit #DELETE marker
        explicit_del = _is_delete_marker(code) or _is_delete_marker(name)
        if explicit_del:
            clean_c = code.replace("#DELETE", "").replace("[DELETE]", "").strip().upper()
            clean_n = name.replace("#DELETE", "").replace("[DELETE]", "").strip().upper()
            target = by_code.get(clean_c) or by_name.get(clean_n)
            if target and target.get("is_active"):
                seen_codes_in_sheet.add(target["client_code"].upper())
                changes.append({
                    "change_id": f"chg_{cid_seq}",
                    "action": "DELETE",
                    "row": r,
                    "key": target["client_code"],
                    "title": target["company_name"],
                    "diffs": [{"field": "Status", "old": "Active", "new": "Deactivated"}],
                    "record": {"code": target["client_code"], "name": target["company_name"]},
                })
                cid_seq += 1
            continue

        if _is_sample_row(code, name):
            continue

        reg   = _clean_str(ws.cell(row=r, column=col_reg).value) if col_reg else ""
        attn  = _clean_str(ws.cell(row=r, column=col_attn).value) if col_attn else ""
        addr  = _clean_str(ws.cell(row=r, column=col_addr).value) if col_addr else ""
        phone = _clean_str(ws.cell(row=r, column=col_phone).value) if col_phone else ""
        email = _clean_str(ws.cell(row=r, column=col_email).value) if col_email else ""

        row_cf = {}
        for c_idx, (cf_key, _) in col_idx_to_custom.items():
            row_cf[cf_key] = _clean_str(ws.cell(row=r, column=c_idx).value)

        existing = by_code.get(code.upper()) if code else None
        if not existing and name:
            existing = by_name.get(name.upper())

        rec_payload = {
            "code": existing["client_code"] if existing else code.upper(),
            "name": name or (existing["company_name"] if existing else ""),
            "co_new": reg,
            "attn": attn,
            "address": addr,
            "phone": phone,
            "email": email,
            "custom_fields": row_cf,
        }

        if existing:
            seen_codes_in_sheet.add(existing["client_code"].upper())
            diffs = []
            field_pairs = [
                ("Company Name", existing.get("company_name") or "", rec_payload["name"]),
                ("SSM Reg No", existing.get("co_new") or "", reg),
                ("Attn", existing.get("attn") or "", attn),
                ("Address", existing.get("address") or "", addr),
            ]
            if col_phone:
                field_pairs.append(("Phone", existing.get("phone") or "", phone))
            if col_email:
                field_pairs.append(("Email", existing.get("email") or "", email))
            if not existing.get("is_active"):
                diffs.append({"field": "Status", "old": "Inactive", "new": "Active"})

            ex_cf = existing.get("custom_fields") or {}
            for _, (cf_key, cf_lbl) in col_idx_to_custom.items():
                old_v = str(ex_cf.get(cf_key) or "").strip()
                new_v = str(row_cf.get(cf_key) or "").strip()
                if old_v != new_v:
                    diffs.append({"field": cf_lbl, "old": old_v or "(empty)", "new": new_v or "(empty)"})

            for lbl, old_v, new_v in field_pairs:
                if str(old_v).strip() != str(new_v).strip():
                    diffs.append({"field": lbl, "old": str(old_v).strip() or "(empty)", "new": str(new_v).strip() or "(empty)"})

            # Preserve phone/email if template didn't have those columns
            if not col_phone:
                rec_payload["phone"] = existing.get("phone") or ""
            if not col_email:
                rec_payload["email"] = existing.get("email") or ""

            if diffs:
                changes.append({
                    "change_id": f"chg_{cid_seq}",
                    "action": "EDIT",
                    "row": r,
                    "key": existing["client_code"],
                    "title": rec_payload["name"],
                    "diffs": diffs,
                    "record": rec_payload,
                })
                cid_seq += 1
            else:
                unchanged_count += 1
        else:
            sim = ClientRepository.check_duplicate_or_similar(name, reg)
            warn_txt = sim[0] if sim else ""
            if warn_txt:
                warnings.append(f"Row {r} ({name}): {warn_txt}")
            changes.append({
                "change_id": f"chg_{cid_seq}",
                "action": "ADD",
                "row": r,
                "key": code.upper() or "(Auto Code)",
                "title": name,
                "diffs": [
                    {"field": "Company Name", "old": "-", "new": name},
                    *([{"field": "SSM Reg No", "old": "-", "new": reg}] if reg else []),
                    *([{"field": "Attn", "old": "-", "new": attn}] if attn else []),
                ],
                "warning": warn_txt,
                "record": rec_payload,
            })
            cid_seq += 1

    if detect_missing_deletes:
        for ex in all_existing:
            if ex.get("is_active") and ex["client_code"].upper() not in seen_codes_in_sheet:
                changes.append({
                    "change_id": f"chg_{cid_seq}",
                    "action": "DELETE",
                    "row": 0,
                    "key": ex["client_code"],
                    "title": ex["company_name"],
                    "diffs": [{"field": "Removed from Sheet", "old": "Active in DB", "new": "Deactivate"}],
                    "record": {"code": ex["client_code"], "name": ex["company_name"]},
                })
                cid_seq += 1

    wb.close()
    summary = {
        "added": sum(1 for c in changes if c["action"] == "ADD"),
        "edited": sum(1 for c in changes if c["action"] == "EDIT"),
        "deleted": sum(1 for c in changes if c["action"] == "DELETE"),
        "unchanged": unchanged_count,
        "new_custom_columns": new_custom_labels,
        "warnings": warnings[:10],
    }
    return {"success": True, "type": "CLIENTS", "summary": summary, "changes": changes}


def apply_client_master_diff(changes: List[Dict[str, Any]], selected_ids: Optional[List[str]],
                             new_custom_columns: List[str], filename: str, username: str,
                             can_add: bool = False, can_edit: bool = False, can_delete: bool = False,
                             can_manage_cols: bool = False) -> Dict[str, Any]:
    sel_set = set(selected_ids) if selected_ids is not None else {c["change_id"] for c in changes}

    added_ids = []
    previous_rows = []
    added_cnt = edited_cnt = deleted_cnt = skipped_perm = 0
    batch_id = 0

    # Single ACID SQLite transaction: any mid-import failure rolls back the entire batch cleanly
    with get_db() as conn:
        if can_manage_cols and new_custom_columns:
            for lbl in new_custom_columns:
                try:
                    ClientCustomColumnRepository.save_column(None, lbl, conn=conn)
                except ValueError:
                    pass

        for chg in changes:
            if chg["change_id"] not in sel_set:
                continue
            act = chg["action"]
            rec = chg["record"]

            if act == "ADD":
                if not can_add:
                    skipped_perm += 1
                    continue
                res = ClientRepository.save_or_update(
                    code=rec.get("code"), name=rec["name"], co_new=rec.get("co_new", ""),
                    attn=rec.get("attn", ""), address=rec.get("address", ""),
                    phone=rec.get("phone", ""), email=rec.get("email", ""),
                    custom_fields=rec.get("custom_fields", {}), conn=conn
                )
                if res["action"] == "created":
                    added_ids.append(res["id"])
                added_cnt += 1

            elif act == "EDIT":
                if not can_edit:
                    skipped_perm += 1
                    continue
                prev = ClientRepository.get_by_code(rec["code"], include_inactive=True, conn=conn)
                if prev:
                    previous_rows.append(prev)
                ClientRepository.save_or_update(
                    code=rec["code"], name=rec["name"], co_new=rec.get("co_new", ""),
                    attn=rec.get("attn", ""), address=rec.get("address", ""),
                    phone=rec.get("phone", ""), email=rec.get("email", ""),
                    custom_fields=rec.get("custom_fields", {}), conn=conn
                )
                edited_cnt += 1

            elif act == "DELETE":
                if not can_delete:
                    skipped_perm += 1
                    continue
                prev = ClientRepository.get_by_code(rec["code"], include_inactive=True, conn=conn)
                if prev:
                    previous_rows.append(prev)
                ClientRepository.deactivate_client(rec["code"], conn=conn)
                deleted_cnt += 1

        if added_cnt + edited_cnt + deleted_cnt > 0:
            batch_id = ImportBatchRepository.create_batch(
                batch_type="CLIENTS", filename=filename, username=username,
                added_count=added_cnt, edited_count=edited_cnt, deleted_count=deleted_cnt,
                undo_payload={"added_ids": added_ids, "previous_rows": previous_rows},
                conn=conn
            )

    if batch_id:
        AuditRepository.append_log(
            username=username, action="CLIENT_SMART_SYNC", target=filename,
            details=f"Batch #{batch_id}: +{added_cnt} added, ~{edited_cnt} edited, -{deleted_cnt} deactivated"
        )

    return {
        "success": True,
        "batch_id": batch_id,
        "created_count": added_cnt,
        "updated_count": edited_cnt,
        "deleted_count": deleted_cnt,
        "skipped_permission": skipped_perm,
        "total_rows": added_cnt + edited_cnt + deleted_cnt,
    }


def import_client_master_file(file_path: str, username: str = "staff", sync_banks: bool = False,
                              can_add: bool = False, can_edit: bool = False,
                              can_delete: bool = False, can_manage_cols: bool = False) -> Dict[str, Any]:
    """1-step convenience wrapper respecting explicit caller permission flags."""
    prev = preview_client_master_diff(file_path, detect_missing_deletes=False)
    if not prev.get("success"):
        return prev
    res = apply_client_master_diff(
        prev["changes"], None, prev["summary"].get("new_custom_columns", []),
        os.path.basename(file_path), username,
        can_add=can_add, can_edit=can_edit, can_delete=can_delete, can_manage_cols=can_manage_cols
    )
    banks_synced = 0
    if sync_banks and os.path.exists(file_path):
        wb = openpyxl.load_workbook(file_path, data_only=True)
        if "Banks" in wb.sheetnames:
            ws_b = wb["Banks"]
            for r in range(2, ws_b.max_row + 1):
                f_c = _clean_str(ws_b.cell(row=r, column=1).value)
                b_n = _clean_str(ws_b.cell(row=r, column=2).value)
                a_n = _clean_str(ws_b.cell(row=r, column=3).value)
                a_h = _clean_str(ws_b.cell(row=r, column=4).value)
                lbl = _clean_str(ws_b.cell(row=r, column=5).value)
                if f_c and b_n and not f_c.startswith("#"):
                    BankRepository.save_bank(None, f_c, b_n, a_n, a_h, lbl, 1)
                    banks_synced += 1
        wb.close()
    res["banks_synced"] = banks_synced
    return res


# ===========================================================================
# 2. BILLING & LEDGER SMART DIFF PREVIEW & COMMIT
# ===========================================================================

def preview_billing_sheet_diff(file_path: str, firm_code: str = "CO1", service_code: str = "AR",
                               allowed_services: Optional[List[str]] = None,
                               detect_missing_deletes: bool = False) -> Dict[str, Any]:
    """
    Parses EITHER a 3-sheet Billing Template (Invoice / Credit Note / Collection)
    OR a downloaded Live Billing Ledger Excel file, and generates a complete Before-Save Diff Preview!
    """
    if not os.path.exists(file_path):
        return {"success": False, "error": f"File not found: {file_path}"}

    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheet_targets = {
        "invoice":     ("Invoice",    "Dr"),
        "credit note": ("CreditNote", "Cr"),
        "creditnote":  ("CreditNote", "Cr"),
        "credit_note": ("CreditNote", "Cr"),
        "collection":  ("Collection", "Cr"),
        "billing ledger": ("AUTO",    "AUTO"),
        "master ledger":  ("AUTO",    "AUTO"),
    }

    prefix_to_dept = {}
    dept_to_firm = {}
    for d in DepartmentRepository.get_all(include_inactive=True):
        code = d["code"].upper()
        dept_to_firm[code] = d["firm_code"].upper()
        for pfx in [d.get("ref_prefix_inv"), d.get("ref_prefix_cn"), d.get("ref_prefix_col")]:
            if pfx:
                prefix_to_dept[pfx.rstrip("-").upper()] = code

    changes = []
    unchanged_count = 0
    warnings = []
    row_errors = []
    seen_refs_in_upload = set()
    cid_seq = 1

    for s_name in wb.sheetnames:
        if s_name.startswith("_"):
            continue
        matched_target = None
        s_lower = s_name.lower().replace("_", " ").replace("-", " ").strip()
        for key, target_info in sheet_targets.items():
            if key in s_lower:
                matched_target = target_info
                break
        if not matched_target and len(wb.sheetnames) == 1:
            matched_target = ("AUTO", "AUTO")
        if not matched_target:
            continue

        sheet_tx_type, default_flow = matched_target
        ws = wb[s_name]

        sheet_svc = service_code
        for sep in ("—", "-", "_"):
            if sep in s_name:
                cand = s_name.split(sep)[0].strip().upper()
                if cand in dept_to_firm:
                    sheet_svc = cand
                    break

        # Resolve A1 title on current sheet (or Invoice!A1 if formula wasn't cached by Excel)
        r1_val = _clean_str(ws.cell(row=1, column=1).value)
        if r1_val.startswith("=") and "Invoice" in wb.sheetnames:
            r1_val = _clean_str(wb["Invoice"].cell(row=1, column=1).value)
        if r1_val:
            cand_r1 = r1_val.split("(")[0].split("—")[0].split("-")[0].strip().upper()
            if cand_r1 in dept_to_firm:
                sheet_svc = cand_r1

        hdr_row = 1
        cmap: Dict[str, int] = {}
        HEADER_KEYWORDS = (
            "REF NO", "REF. NO.", "COMPANY NAME", "AMOUNT", "DATE",
            "INVOICE DATE", "CREDIT DATE", "COLLECTION DATE", "STATEMENT DESCRIPTION", "PARTICULAR"
        )
        for r in range(1, min(12, ws.max_row + 1)):
            row_map = {str(c.value).strip().upper(): c.column for c in ws[r] if c.value}
            if any(k in row_map for k in HEADER_KEYWORDS):
                hdr_row = r
                cmap = row_map
                break
        if not cmap:
            continue

        def _col(*names):
            for n in names:
                if n.upper() in cmap:
                    return cmap[n.upper()]
            return None

        col_no   = _col("NO.", "NO", "#")
        col_firm = _col("BILLING FIRM", "FIRM")
        col_svc  = _col("SERVICE", "DEPT", "DEPARTMENT")
        col_type = _col("TYPE", "TX TYPE")
        col_ref  = _col("REF. NO.", "REF NO", "REF", "INVOICE NO")
        col_code = _col("CLIENT CODE", "CODE")
        col_name = _col("COMPANY NAME", "CLIENT NAME", "COMPANY")
        col_date = _col("INVOICE DATE", "CREDIT DATE", "COLLECTION DATE", "DATE")
        col_mo   = _col("MONTH")
        col_yr   = _col("YEAR")
        col_desc = _col("STATEMENT DESCRIPTION", "PARTICULAR", "DESCRIPTION")
        col_amt  = _col("AMOUNT", "TOTAL")
        col_dr   = _col("DEBIT (RM)", "DR")
        col_cr   = _col("CREDIT (RM)", "CR")
        col_bank = _col("ACCOUNT / BANK", "BANK / ACCOUNT", "ACCOUNT/BANK", "BANK")
        col_rem  = _col("INTERNAL REMARK", "REMARK", "REMARKS")

        # For standard Billing Templates (header at Row 4, Row 5 = fixed sample guide row),
        # start reading strictly from Row 6 downwards! (For exported Ledger tables where header is Row 1, start at Row 2.)
        start_data_row = 6 if hdr_row == 4 else (hdr_row + 1)

        for r in range(start_data_row, ws.max_row + 1):
            no_val    = _clean_str(ws.cell(row=r, column=col_no).value) if col_no else ""
            comp_name = _clean_str(ws.cell(row=r, column=col_name).value) if col_name else ""
            ref_val   = _clean_str(ws.cell(row=r, column=col_ref).value) if col_ref else ""
            desc_val  = _clean_str(ws.cell(row=r, column=col_desc).value) if col_desc else ""
            rem_val   = _clean_str(ws.cell(row=r, column=col_rem).value) if col_rem else ""

            if not comp_name and not ref_val and not desc_val:
                continue

            # Explicit #DELETE / #VOID marker on row
            if _is_delete_marker(no_val) or _is_delete_marker(ref_val) or _is_delete_marker(rem_val):
                clean_ref = ref_val.replace("#DELETE", "").replace("[DELETE]", "").replace("#VOID", "").strip()
                ex_tx = TransactionRepository.get_by_ref(clean_ref) if clean_ref else None
                if ex_tx and not ex_tx.get("is_voided"):
                    ex_svc = str(ex_tx.get("service_code") or "").upper()
                    if allowed_services is not None and "ALL" not in allowed_services and ex_svc not in allowed_services:
                        warnings.append(f"Row {r} ({clean_ref}): Skipped — no folder access to this transaction's department.")
                        continue
                    seen_refs_in_upload.add(ex_tx["ref_no"].upper())
                    changes.append({
                        "change_id": f"txchg_{cid_seq}",
                        "action": "DELETE",
                        "row": r,
                        "key": ex_tx["ref_no"],
                        "title": f"{ex_tx['company_name']} — {ex_tx.get('particular') or ''}",
                        "diffs": [{"field": "Status", "old": f"Active (RM {max(ex_tx['dr'], ex_tx['cr']):.2f})", "new": "Void / Remove"}],
                        "record": {"id": ex_tx["id"], "ref_no": ex_tx["ref_no"], "service_code": ex_tx["service_code"]},
                    })
                    cid_seq += 1
                continue

            if _is_sample_row(no_val, ref_val, comp_name, desc_val, rem_val):
                continue

            row_svc = (_clean_str(ws.cell(row=r, column=col_svc).value) if col_svc else "").upper() or (sheet_svc or service_code or "AR").upper()
            if ref_val and "-" in ref_val:
                p_cand = ref_val.split("-")[0].strip().upper()
                if p_cand in prefix_to_dept:
                    row_svc = prefix_to_dept[p_cand]

            if allowed_services is not None and "ALL" not in allowed_services and row_svc not in allowed_services:
                warnings.append(f"Row {r} ({ref_val}): Skipped — no folder access to department '{row_svc}'.")
                continue

            row_firm = dept_to_firm.get(row_svc, firm_code or "CO1")
            if col_firm:
                fv = _clean_str(ws.cell(row=r, column=col_firm).value)
                if fv and len(fv) <= 8:
                    row_firm = fv.upper()

            if row_svc not in dept_to_firm:
                err_msg = f"Row {r} ({ref_val or comp_name}): Unknown department/service code '{row_svc}'."
                row_errors.append(err_msg)
                continue
            expected_firm = dept_to_firm[row_svc]
            if expected_firm and row_firm != expected_firm:
                err_msg = f"Row {r} ({ref_val or comp_name}): Firm '{row_firm}' does not match department '{row_svc}' (configured under firm '{expected_firm}')."
                row_errors.append(err_msg)
                continue

            raw_date = ws.cell(row=r, column=col_date).value if col_date else None
            tx_date = _parse_excel_date(raw_date)
            if tx_date is None and raw_date is None and col_mo and col_yr:
                mo_raw = _clean_str(ws.cell(row=r, column=col_mo).value)
                yr_raw = _clean_str(ws.cell(row=r, column=col_yr).value)
                MONTH_MAP = {"JAN":1,"FEB":2,"MAR":3,"APR":4,"MAY":5,"JUN":6,"JUL":7,"AUG":8,"SEP":9,"OCT":10,"NOV":11,"DEC":12}
                if mo_raw and yr_raw and mo_raw[:3].upper() in MONTH_MAP and yr_raw.isdigit():
                    tx_date = datetime.date(int(yr_raw), MONTH_MAP[mo_raw[:3].upper()], 1).strftime("%Y-%m-%d")

            if not tx_date:
                err_msg = f"Row {r} ({ref_val or comp_name}): Missing or invalid date '{raw_date}'."
                row_errors.append(err_msg)
                continue

            try:
                dr_val = _parse_float(ws.cell(row=r, column=col_dr).value) if col_dr else 0.0
                cr_val = _parse_float(ws.cell(row=r, column=col_cr).value) if col_cr else 0.0
            except ValueError as amt_err:
                err_msg = f"Row {r} ({ref_val or comp_name}): {amt_err}"
                row_errors.append(err_msg)
                continue

            tx_type = sheet_tx_type
            if tx_type == "AUTO":
                t_raw = (_clean_str(ws.cell(row=r, column=col_type).value) if col_type else "").upper()
                if "CN" in t_raw or "CREDIT" in t_raw:
                    tx_type = "CreditNote"
                elif "COL" in t_raw or "REC" in t_raw or "PAY" in t_raw:
                    tx_type = "Collection"
                elif cr_val > 0 and dr_val == 0:
                    tx_type = "Collection"
                else:
                    tx_type = "Invoice"

            if dr_val == 0.0 and cr_val == 0.0 and col_amt:
                try:
                    amt = _parse_float(ws.cell(row=r, column=col_amt).value)
                except ValueError as amt_err:
                    err_msg = f"Row {r} ({ref_val or comp_name}): {amt_err}"
                    row_errors.append(err_msg)
                    continue
                if tx_type == "Invoice":
                    dr_val = amt
                else:
                    cr_val = amt

            if dr_val > 0.0 and cr_val > 0.0:
                err_msg = f"Row {r} ({ref_val or comp_name}): Cannot have both Debit and Credit > 0."
                row_errors.append(err_msg)
                continue

            if dr_val == 0.0 and cr_val == 0.0:
                continue

            if tx_type == "Invoice" and cr_val > 0.0:
                err_msg = f"Row {r} ({ref_val or comp_name}): Invoice must have Debit > 0 (not Credit)."
                row_errors.append(err_msg)
                continue
            if tx_type in ("CreditNote", "Collection") and dr_val > 0.0:
                err_msg = f"Row {r} ({ref_val or comp_name}): {tx_type} must have Credit > 0 (not Debit)."
                row_errors.append(err_msg)
                continue

            if not ref_val:
                err_msg = f"Row {r} ({comp_name or desc_val}): Missing Reference No. (Ref. No. cannot be blank)."
                row_errors.append(err_msg)
                continue

            final_ref = ref_val
            dup_warn = ""
            if final_ref.upper() in seen_refs_in_upload:
                dup_warn = f"Duplicate Ref. No. '{final_ref}' inside uploaded file!"
                warnings.append(f"Row {r}: {dup_warn}")
            seen_refs_in_upload.add(final_ref.upper())

            c_code = _clean_str(ws.cell(row=r, column=col_code).value) if col_code else ""
            client = ClientRepository.get_by_code(c_code, include_inactive=True) if c_code else None
            if not client and comp_name:
                client = ClientRepository.get_by_name(comp_name, include_inactive=True)
            resolved_code = client["client_code"] if client else c_code
            resolved_name = client["company_name"] if client else (comp_name or f"UNKNOWN CLIENT {final_ref}")
            inactive_warn = ""
            if client and not client.get("is_active"):
                inactive_warn = f"Client '{client['client_code']} — {client['company_name']}' is currently INACTIVE."
                warnings.append(f"Row {r} ({final_ref}): {inactive_warn}")
            combined_warn = " | ".join(w for w in (dup_warn, inactive_warn) if w)

            bank_val = _clean_str(ws.cell(row=r, column=col_bank).value) if col_bank else ""

            rec_payload = {
                "client_code": resolved_code,
                "company_name": resolved_name,
                "auto_create_client": not bool(client),
                "tx_date": tx_date,
                "firm_code": row_firm,
                "service_code": row_svc,
                "tx_type": tx_type,
                "ref_no": final_ref,
                "particular": desc_val,
                "dr": dr_val,
                "cr": cr_val,
                "bank_account": bank_val,
                "remark": rem_val,
                "source_sheet": s_name,
                "source_row": r,
            }

            ex_tx = TransactionRepository.get_by_ref(final_ref)
            if ex_tx:
                ex_svc = str(ex_tx.get("service_code") or "").upper()
                if allowed_services is not None and "ALL" not in allowed_services and ex_svc not in allowed_services:
                    warnings.append(f"Row {r} ({final_ref}): Skipped — reference belongs to a restricted department.")
                    continue
                rec_payload["existing_id"] = ex_tx["id"]
                diffs = []
                pairs = [
                    ("Client", ex_tx.get("company_name") or "", resolved_name),
                    ("Date", ex_tx.get("tx_date") or "", tx_date),
                    ("Firm", ex_tx.get("firm_code") or "", row_firm),
                    ("Dept", ex_tx.get("service_code") or "", row_svc),
                    ("Type", ex_tx.get("tx_type") or "", tx_type),
                    ("Particular", ex_tx.get("particular") or "", desc_val),
                    ("Debit (RM)", f"{float(ex_tx.get('dr') or 0):.2f}", f"{dr_val:.2f}"),
                    ("Credit (RM)", f"{float(ex_tx.get('cr') or 0):.2f}", f"{cr_val:.2f}"),
                    ("Bank", ex_tx.get("bank_account") or "", bank_val),
                    ("Remark", ex_tx.get("remark") or "", rem_val),
                ]
                if ex_tx.get("is_voided"):
                    diffs.append({"field": "Status", "old": "VOIDED", "new": "Restored Active"})
                for lbl, ov, nv in pairs:
                    if str(ov).strip() != str(nv).strip():
                        diffs.append({"field": lbl, "old": str(ov).strip() or "-", "new": str(nv).strip() or "-"})

                if diffs:
                    changes.append({
                        "change_id": f"txchg_{cid_seq}",
                        "action": "EDIT",
                        "row": r,
                        "key": final_ref,
                        "title": f"{resolved_name} ({row_svc})",
                        "diffs": diffs,
                        "warning": combined_warn,
                        "record": rec_payload,
                    })
                    cid_seq += 1
                else:
                    unchanged_count += 1
            else:
                amt_disp = f"RM {dr_val:,.2f} (Dr)" if dr_val > 0 else f"RM {cr_val:,.2f} (Cr)"
                changes.append({
                    "change_id": f"txchg_{cid_seq}",
                    "action": "ADD",
                    "row": r,
                    "key": final_ref,
                    "title": f"{resolved_name} — {desc_val or tx_type}",
                    "diffs": [
                        {"field": "Date / Dept", "old": "-", "new": f"{tx_date} ({row_firm}/{row_svc})"},
                        {"field": "Amount", "old": "-", "new": amt_disp},
                        *([{"field": "New Client", "old": "-", "new": f"Auto-registers '{resolved_name}'"}] if not client else []),
                        *([{"field": "Client Status", "old": "Inactive", "new": "Posted to existing inactive client"}] if (client and not client.get("is_active")) else []),
                    ],
                    "warning": combined_warn,
                    "record": rec_payload,
                })
                cid_seq += 1

    if detect_missing_deletes:
        existing_rows, _ = TransactionRepository.get_ledger(
            service_code=service_code if service_code and service_code != "ALL" else "",
            allowed_services=allowed_services, limit=25000
        )
        for ex in existing_rows:
            if ex["ref_no"].upper() not in seen_refs_in_upload:
                changes.append({
                    "change_id": f"txchg_{cid_seq}",
                    "action": "DELETE",
                    "row": 0,
                    "key": ex["ref_no"],
                    "title": f"{ex['company_name']} — {ex.get('particular') or ''}",
                    "diffs": [{"field": "Removed from Sheet", "old": f"RM {max(ex['dr'], ex['cr']):.2f}", "new": "Void / Remove"}],
                    "record": {"id": ex["id"], "ref_no": ex["ref_no"], "service_code": ex["service_code"]},
                })
                cid_seq += 1

    wb.close()
    summary = {
        "added": sum(1 for c in changes if c["action"] == "ADD"),
        "edited": sum(1 for c in changes if c["action"] == "EDIT"),
        "deleted": sum(1 for c in changes if c["action"] == "DELETE"),
        "unchanged": unchanged_count,
        "errors": row_errors,
        "warnings": warnings[:20],
    }
    return {"success": True, "type": "BILLING", "summary": summary, "changes": changes, "errors": row_errors}


def apply_billing_sheet_diff(changes: List[Dict[str, Any]], selected_ids: Optional[List[str]],
                             filename: str, username: str,
                             can_add: bool = False, can_edit_own: bool = False,
                             can_edit_any: bool = False, can_delete: bool = False,
                             allowed_services: Optional[List[str]] = None,
                             can_add_client: bool = False) -> Dict[str, Any]:
    sel_set = set(selected_ids) if selected_ids is not None else {c["change_id"] for c in changes}

    added_ids = []
    previous_rows = []
    added_cnt = edited_cnt = deleted_cnt = skipped_perm = 0
    errors: List[str] = []
    batch_id = 0

    # Single ACID SQLite transaction: any failure rolls back the entire batch with zero partial commits
    with get_db() as conn:
        for chg in changes:
            if chg["change_id"] not in sel_set:
                continue
            act = chg["action"]
            rec = chg["record"]
            svc = (rec.get("service_code") or "AR").upper()

            if allowed_services is not None and "ALL" not in allowed_services and svc not in allowed_services:
                skipped_perm += 1
                continue

            if act == "ADD":
                if not can_add:
                    skipped_perm += 1
                    continue
                # Strict date & non-negative amount guard even if called directly
                parse_date(rec.get("tx_date"))
                if float(rec.get("dr") or 0) < 0 or float(rec.get("cr") or 0) < 0:
                    raise ValueError(f"Negative amount rejected for ref '{rec.get('ref_no')}'.")

                c_code = rec.get("client_code") or ""
                client = ClientRepository.get_by_code(c_code, include_inactive=True, conn=conn) if c_code else None
                if not client and rec.get("company_name"):
                    client = ClientRepository.get_by_name(rec["company_name"], include_inactive=True, conn=conn)
                if not client:
                    if not can_add_client:
                        skipped_perm += 1
                        errors.append(f"Ref '{rec.get('ref_no')}': Cannot auto-create missing client '{rec.get('company_name')}' (clients_add permission required).")
                        continue
                    cres = ClientRepository.save_or_update(code=c_code, name=rec["company_name"], conn=conn)
                    c_code = cres["code"]
                else:
                    c_code = client["client_code"]

                tid = TransactionRepository.add_transaction(
                    client_code=c_code, tx_date=rec["tx_date"], firm_code=rec["firm_code"],
                    service_code=svc, tx_type=rec["tx_type"], ref_no=rec["ref_no"],
                    particular=rec.get("particular", ""), dr=rec["dr"], cr=rec["cr"],
                    bank_account=rec.get("bank_account", ""), remark=rec.get("remark", ""),
                    source_file=filename, source_sheet=rec.get("source_sheet", ""),
                    source_row=rec.get("source_row", 0), created_by=username,
                    conn=conn
                )
                added_ids.append(tid)
                added_cnt += 1

            elif act == "EDIT":
                prev = TransactionRepository.get_by_ref(rec["ref_no"], conn=conn)
                if not prev:
                    continue
                prev_svc = str(prev.get("service_code") or "").upper()
                if allowed_services is not None and "ALL" not in allowed_services and prev_svc not in allowed_services:
                    skipped_perm += 1
                    continue
                is_own = (prev.get("created_by") or "").lower() == username.lower()
                if not (can_edit_any or (can_edit_own and is_own)):
                    skipped_perm += 1
                    continue

                parse_date(rec.get("tx_date"))
                if float(rec.get("dr") or 0) < 0 or float(rec.get("cr") or 0) < 0:
                    raise ValueError(f"Negative amount rejected for ref '{rec.get('ref_no')}'.")

                c_code = rec.get("client_code") or prev["client_code"]
                client = (
                    ClientRepository.get_by_code(c_code, include_inactive=True, conn=conn)
                    or ClientRepository.get_by_name(rec.get("company_name", ""), include_inactive=True, conn=conn)
                )
                if not client:
                    if not can_add_client:
                        skipped_perm += 1
                        errors.append(f"Ref '{rec.get('ref_no')}': Cannot auto-create missing client '{rec.get('company_name')}' (clients_add permission required).")
                        continue
                    cres = ClientRepository.save_or_update(code=c_code, name=rec["company_name"], conn=conn)
                    c_code = cres["code"]
                else:
                    c_code = client["client_code"]

                previous_rows.append(prev)
                TransactionRepository.update_transaction(
                    tx_id=prev["id"], client_code=c_code, tx_date=rec["tx_date"],
                    firm_code=rec["firm_code"], service_code=svc, tx_type=rec["tx_type"],
                    ref_no=rec["ref_no"], particular=rec.get("particular", ""),
                    dr=rec["dr"], cr=rec["cr"], bank_account=rec.get("bank_account", ""),
                    remark=rec.get("remark", ""), updated_by=username,
                    restore_voided=bool(prev.get("is_voided")), conn=conn
                )
                edited_cnt += 1

            elif act == "DELETE":
                if not can_delete:
                    skipped_perm += 1
                    continue
                prev = TransactionRepository.get_by_id(rec["id"], conn=conn)
                if prev:
                    prev_svc = str(prev.get("service_code") or "").upper()
                    if allowed_services is not None and "ALL" not in allowed_services and prev_svc not in allowed_services:
                        skipped_perm += 1
                        continue
                    previous_rows.append(prev)
                    TransactionRepository.void_or_delete_transaction(
                        prev["id"], username, reason=f"Excel Sync ({filename})", conn=conn
                    )
                    deleted_cnt += 1

        if added_cnt + edited_cnt + deleted_cnt > 0:
            batch_id = ImportBatchRepository.create_batch(
                batch_type="BILLING", filename=filename, username=username,
                added_count=added_cnt, edited_count=edited_cnt, deleted_count=deleted_cnt,
                undo_payload={"added_ids": added_ids, "previous_rows": previous_rows},
                conn=conn
            )

    if batch_id:
        AuditRepository.append_log(
            username=username, action="BILLING_SMART_SYNC", target=filename,
            details=f"Batch #{batch_id}: +{added_cnt} added, ~{edited_cnt} edited, -{deleted_cnt} voided"
        )

    return {
        "success": True,
        "batch_id": batch_id,
        "imported_count": added_cnt + edited_cnt,
        "added_count": added_cnt,
        "edited_count": edited_cnt,
        "deleted_count": deleted_cnt,
        "skipped_count": skipped_perm,
        "errors": errors,
    }


def import_department_billing_file(file_path: str, firm_code: str, service_code: str,
                                   username: str = "staff",
                                   allowed_services: Optional[List[str]] = None,
                                   can_add: bool = False, can_edit_own: bool = False,
                                   can_edit_any: bool = False, can_delete: bool = False,
                                   can_add_client: bool = False) -> Dict[str, Any]:
    """1-step convenience wrapper respecting explicit caller permissions and rejecting invalid rows atomically."""
    prev = preview_billing_sheet_diff(file_path, firm_code, service_code, allowed_services, detect_missing_deletes=False)
    if not prev.get("success"):
        return prev
    if prev.get("errors"):
        return {
            "success": False,
            "error": f"Import aborted due to {len(prev['errors'])} invalid row(s): {prev['errors'][0]}",
            "errors": prev["errors"],
            "imported_count": 0,
        }
    return apply_billing_sheet_diff(
        prev["changes"], None, os.path.basename(file_path), username,
        can_add=can_add, can_edit_own=can_edit_own, can_edit_any=can_edit_any,
        can_delete=can_delete, allowed_services=allowed_services,
        can_add_client=can_add_client
    )
