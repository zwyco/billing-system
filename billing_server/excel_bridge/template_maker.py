"""
template_maker.py — Dynamic Official Excel Template Generator
Features:
  - Split Row 1 Title Layout:
      * A1:D1 merged -> Editable Job/Department Title ("Billing Template" on Invoice tab; `=Invoice!A1` on Credit Note & Collection tabs so staff edit A1 once and all 3 tabs sync!)
      * J1:K1 merged -> Fixed Entry Type badge ("INVOICE ENTRY" / "CREDIT NOTE ENTRY" / "COLLECTION ENTRY")
  - Row 2 Note: Explicitly directs staff to fill from Row 6 downwards (Row 5 is the fixed sample guide row).
  - Clean human filename: `Template Invoice.xlsx` (and `Template Invoice - <DEPT>.xlsx` for department-specific workbooks).
"""
from __future__ import annotations

import os
import secrets
import zipfile
import datetime
from typing import Optional, List, Dict, Any
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule

from config.app_config import TEMPLATES_STORAGE_DIR
from config.master_settings import DEFAULT_SERVICES, DEFAULT_BANKS, DEFAULT_COMPANIES, ClockGuardian
from database.repository import (
    ClientRepository, ClientCustomColumnRepository, CompanyRepository, BankRepository, DepartmentRepository
)

_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _safe_excel_val(val: Any) -> Any:
    if isinstance(val, str) and val and val[0] in _FORMULA_PREFIXES:
        return "'" + val
    return val


def _template_out_path(filename: str, unique_temp: bool = False) -> str:
    os.makedirs(TEMPLATES_STORAGE_DIR, exist_ok=True)
    if not unique_temp:
        return os.path.join(TEMPLATES_STORAGE_DIR, filename)
    stem, ext = os.path.splitext(filename)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    return os.path.join(TEMPLATES_STORAGE_DIR, f"_tmp_{stem}_{ts}_{secrets.token_hex(4)}{ext}")

F_NAME = "Segoe UI"

HDR_FILL    = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
CUSTOM_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
ENTRY_FILL  = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")
HDR_FONT    = Font(name=F_NAME, size=10, bold=True, color="000000")
TITLE_FONT  = Font(name=F_NAME, size=11, bold=True, color="1F4E78")
ENTRY_FONT  = Font(name=F_NAME, size=10.5, bold=True, color="1F4E78")
NOTE_FONT   = Font(name=F_NAME, size=9, italic=True, color="595959")
SAMPLE_FONT = Font(name=F_NAME, size=10, bold=False, color="000000")
GUIDE_FONT  = Font(name=F_NAME, size=9.5, italic=True, color="595959")
REF_FILL    = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

NUM_FMT     = "#,##0.00"
THIN_GRAY   = Side(border_style="thin", color="595959")
CELL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
HDR_BORDER  = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

os.makedirs(TEMPLATES_STORAGE_DIR, exist_ok=True)


def _get_live_banks_rows() -> List[List[str]]:
    companies = CompanyRepository.get_map()
    db_banks = BankRepository.get_all(include_inactive=False)
    rows = []
    for b in (db_banks if db_banks else DEFAULT_BANKS):
        f_code = b["firm_code"]
        acc_name = b.get("account_name") or companies.get(f_code, {}).get("name", b["bank_name"])
        rows.append([f_code, b["bank_name"], b["account_no"], acc_name, b["label"]])
    return rows


def _get_lists_data() -> Dict[str, List[str]]:
    try:
        clients = ClientRepository.get_all(limit=5000)
        client_names = [c["company_name"] for c in clients if c.get("company_name")]
    except Exception:
        client_names = []
    if not client_names:
        client_names = ["SAMPLE HOLDINGS SDN BHD"]

    db_comps = CompanyRepository.get_all(include_inactive=False)
    firms = [c["code"] for c in db_comps] if db_comps else list(DEFAULT_COMPANIES.keys())

    db_banks = BankRepository.get_all(include_inactive=False)
    banks = [b["label"] for b in db_banks] if db_banks else [b["label"] for b in DEFAULT_BANKS]
    return {"clients": client_names, "firms": firms, "banks": banks}


def _get_all_services_dict() -> Dict[str, Dict[str, Any]]:
    services: Dict[str, Dict[str, Any]] = {}
    try:
        for d in DepartmentRepository.get_all(include_inactive=False):
            code = d["code"].upper()
            services[code] = {
                "code": code,
                "name": d["name"],
                "firm_code": d["firm_code"],
                "prefixes": [
                    d.get("ref_prefix_inv") or f"{code}-",
                    d.get("ref_prefix_cn") or f"{code}CN-",
                    d.get("ref_prefix_col") or f"{code}C-",
                ],
                "ref_mode": d.get("ref_mode", "YYYYMM_2"),
                "default_particular": d.get("default_particular") or d["name"],
            }
    except Exception:
        pass
    return services if services else dict(DEFAULT_SERVICES)


def _default_bank_for_firm(firm_code: str) -> str:
    banks = BankRepository.get_all(include_inactive=False)
    for b in banks:
        if b["firm_code"].upper() == firm_code.upper() and b["account_no"] != "-":
            return b["label"]
    return banks[0]["label"] if banks else "CASH"


def generate_client_master_template(unique_temp: bool = False) -> str:
    """Generates Template Client Master.xlsx (Row 1 Header, Row 2 Sample Guide, Fill from Row 3)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Client Master"

    custom_cols = ClientCustomColumnRepository.get_all(include_inactive=False)
    base_headers = ["Client Code", "Company Name", "CO. NO. (NEW)", "Attn", "Address", "Phone", "Email"]
    base_widths  = [14, 38, 24, 18, 46, 16, 26]

    headers = base_headers + [_safe_excel_val(c["col_label"]) for c in custom_cols]
    widths  = base_widths + [20 for _ in custom_cols]
    ws.row_dimensions[1].height = 22.0

    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=col_idx, value=h)
        c.font      = HDR_FONT
        c.fill      = HDR_FILL if col_idx <= len(base_headers) else CUSTOM_FILL
        c.border    = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    sample_guide_row = [
        "# C-101",
        "# [SAMPLE ROW — Fill real clients from Row 3 downwards; put #DELETE in Code to deactivate]",
        "202301000111 (1234567-A)",
        "Mr. Tan Wei Ming",
        "Lot 1, Jalan Ampang, 50450 Kuala Lumpur",
        "012-3456789",
        "tan@sample.com"
    ] + [_safe_excel_val(c.get("placeholder") or "") for c in custom_cols]

    ws.row_dimensions[2].height = 18.0
    for col_idx, val in enumerate(sample_guide_row, start=1):
        c = ws.cell(row=2, column=col_idx, value=val)
        c.font = GUIDE_FONT
        if col_idx == 1:
            c.alignment = Alignment(horizontal="center")

    last_col_letter = get_column_letter(len(headers))
    rule = FormulaRule(formula=['$B3<>""'], border=CELL_BORDER)
    ws.conditional_formatting.add(f"A3:{last_col_letter}1000", rule)

    ws_b = wb.create_sheet(title="Banks")
    b_headers = ["Firm Code", "Bank Name", "Account No", "Account Name", "Dropdown Label (Optional Override)"]
    b_widths  = [12, 24, 18, 30, 32]
    ws_b.row_dimensions[1].height = 22.0

    for col_idx, (h, w) in enumerate(zip(b_headers, b_widths), start=1):
        c = ws_b.cell(row=1, column=col_idx, value=h)
        c.font      = HDR_FONT
        c.fill      = HDR_FILL
        c.border    = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws_b.column_dimensions[get_column_letter(col_idx)].width = w

    for row_idx, r_data in enumerate(_get_live_banks_rows(), start=2):
        ws_b.row_dimensions[row_idx].height = 18.0
        for col_idx, val in enumerate(r_data, start=1):
            c = ws_b.cell(row=row_idx, column=col_idx, value=_safe_excel_val(val))
            c.font   = SAMPLE_FONT
            c.border = CELL_BORDER
            if col_idx in (1, 3):
                c.alignment = Alignment(horizontal="center")

    out_path = _template_out_path("Template Client Master.xlsx", unique_temp=unique_temp)
    wb.save(out_path)
    wb.close()
    return out_path


def _build_billing_sheet(ws, sheet_name: str, service_code: str, service_name: str,
                         firm_code: str, prefix: str, date_col_label: str,
                         flow: str, default_bank: str, default_particular: str = "",
                         link_title_sheet: Optional[str] = None):
    """
    Row 1 Split Header:
      - A1:D1 merged: Editable Job/Department Name ("Billing Template" on Invoice sheet; `=Invoice!A1` on Credit Note & Collection sheets)
      - J1:K1 merged: Fixed Right-Aligned Label ("INVOICE ENTRY" / "CREDIT NOTE ENTRY" / "COLLECTION ENTRY")
    Row 2 Note:
      - "Note: Row 5 is a sample guide. Please fill your data starting from Row 6 downwards."
    Row 5: Sample Guide Row (Fixed reference example)
    Row 6+: Staff Data Entry Area (Validations & Conditional Formatting start strictly at Row 6!)
    """
    if flow == "Dr":
        sheet_type = "CREDIT NOTE" if "CREDIT" in sheet_name.upper() else "INVOICE"
    else:
        sheet_type = "COLLECTION"

    # Row 1 Left (A1:D1): Editable Job Title OR formula linked to Invoice!A1
    ws.merge_cells("A1:D1")
    if link_title_sheet:
        safe_ref = f"'{link_title_sheet}'!A1" if (" " in link_title_sheet or "—" in link_title_sheet or "-" in link_title_sheet) else f"{link_title_sheet}!A1"
        left_title_val = f"={safe_ref}"
    else:
        left_title_val = "Billing Template" if service_code == "BILLING" else f"{service_code} ({service_name})"

    t_left = ws.cell(row=1, column=1, value=left_title_val)
    t_left.font      = TITLE_FONT
    t_left.alignment = Alignment(horizontal="left", vertical="center")

    # Row 1 Right (J1:K1): Fixed Entry Mode Label
    ws.merge_cells("J1:K1")
    t_right = ws.cell(row=1, column=10, value=f"{sheet_type} ENTRY")
    t_right.font      = ENTRY_FONT
    t_right.fill      = ENTRY_FILL
    t_right.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 20.0

    # Row 2 Note: Leads clearly with "Start filling from Row 6 downwards"
    ws.merge_cells("A2:K2")
    n = ws.cell(
        row=2, column=1,
        value="Note: Start filling from Row 6 downwards (Row 5 is a sample example and ignored by system). Month & Year auto-fill from Date if left blank."
    )
    n.font      = NOTE_FONT
    n.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[3].height = 6.0

    # Row 4 Headers
    headers = [
        "No.", "Billing Firm", "Ref. No.", "Company Name",
        "Month", "Year", date_col_label, "Amount",
        "Statement Description", "Account / Bank", "Internal Remark",
    ]
    widths = [6.0, 13.0, 16.0, 34.0, 9.0, 8.0, 15.0, 13.0, 34.0, 24.0, 24.0]
    ws.row_dimensions[4].height = 22.0

    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=4, column=col_idx, value=h)
        c.font      = HDR_FONT
        c.fill      = HDR_FILL
        c.border    = HDR_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    # Row 5: Sample Guide Row
    yr = ClockGuardian.get_effective_year()
    base_desc = default_particular.upper() if default_particular else f"PROFESSIONAL SERVICES FEE {yr}"

    if "CREDIT" in sheet_type:
        sample_guide_row = ("#", firm_code, f"#{prefix}{yr}0201", "# [SAMPLE] ABC HOLDINGS SDN BHD", "FEB", yr, datetime.date(yr, 2, 20), 150.00, "# [SAMPLE] DISCOUNT / FEE ADJUSTMENT", default_bank, "# Sample row (Start filling at Row 6)")
    elif "COLLECTION" in sheet_type:
        sample_guide_row = ("#", firm_code, f"#{prefix}{yr}0201", "# [SAMPLE] ABC HOLDINGS SDN BHD", "FEB", yr, datetime.date(yr, 2, 15), 1000.00, "# [SAMPLE] PAYMENT RECEIVED", default_bank, "# Sample row (Start filling at Row 6)")
    else:
        sample_guide_row = ("#", firm_code, f"#{prefix}{yr}0101", "# [SAMPLE] ABC HOLDINGS SDN BHD", "JAN", yr, datetime.date(yr, 1, 2), 800.00, f"# [SAMPLE] {base_desc}", default_bank, "# Sample row (Start filling at Row 6)")

    ws.row_dimensions[5].height = 18.0
    for col_idx, val in enumerate(sample_guide_row, start=1):
        c = ws.cell(row=5, column=col_idx, value=val)
        c.font = GUIDE_FONT
        if col_idx in (1, 2, 5, 6):
            c.alignment = Alignment(horizontal="center")
        elif col_idx == 7:
            c.number_format = "dd/mm/yyyy"
            c.alignment = Alignment(horizontal="center")
        elif col_idx == 8:
            c.number_format = NUM_FMT
            c.alignment = Alignment(horizontal="right")

    # Row 6+ Conditional Formatting (Yellow Ref No + Auto-Borders start cleanly at Row 6!)
    ref_rule = FormulaRule(formula=['AND($B6<>"",LEFT($A6,1)<>"#")'], fill=REF_FILL, border=CELL_BORDER)
    ws.conditional_formatting.add("C6:C1500", ref_rule)
    border_rule = FormulaRule(formula=['$B6<>""'], border=CELL_BORDER)
    ws.conditional_formatting.add("A6:K1500", border_rule)


def _add_lists_sheet_and_validation(wb, sheets_to_validate: List[openpyxl.worksheet.worksheet.Worksheet]):
    data = _get_lists_data()
    clients, firms, banks = data["clients"], data["firms"], data["banks"]

    ws_l = wb.create_sheet(title="_Lists")
    ws_l.sheet_state = "hidden"
    for r_i, c_name in enumerate(clients, start=1):
        ws_l.cell(row=r_i, column=1, value=_safe_excel_val(c_name))
    for r_i, f in enumerate(firms, start=1):
        ws_l.cell(row=r_i, column=2, value=_safe_excel_val(f))
    for r_i, b in enumerate(banks, start=1):
        ws_l.cell(row=r_i, column=3, value=_safe_excel_val(b))

    wb.defined_names["ClientList"] = DefinedName("ClientList", attr_text=f"_Lists!$A$1:$A${max(1, len(clients))}")
    wb.defined_names["FirmList"]   = DefinedName("FirmList",   attr_text=f"_Lists!$B$1:$B${max(1, len(firms))}")
    wb.defined_names["BankList"]   = DefinedName("BankList",   attr_text=f"_Lists!$C$1:$C${max(1, len(banks))}")

    # Dropdown validations start strictly from Row 6 downwards!
    for ws in sheets_to_validate:
        dv_firm = DataValidation(type="list", formula1="=FirmList", allow_blank=True)
        ws.add_data_validation(dv_firm)
        dv_firm.add("B6:B5000")

        dv_client = DataValidation(type="list", formula1="=ClientList", allow_blank=True)
        ws.add_data_validation(dv_client)
        dv_client.add("D6:D5000")

        dv_bank = DataValidation(type="list", formula1="=BankList", allow_blank=True)
        ws.add_data_validation(dv_bank)
        dv_bank.add("J6:J5000")


def generate_service_billing_template(service_code: str = "AR", unique_temp: bool = False) -> str:
    all_services = _get_all_services_dict()
    svc_code = service_code.strip().upper()
    svc = all_services.get(svc_code) or all_services[next(iter(all_services.keys()), "AR")]
    svc_code = svc.get("code", svc_code)

    firm_code = svc["firm_code"]
    svc_name  = svc["name"]
    prefixes  = svc.get("prefixes", [f"{svc_code}-", f"{svc_code}CN-", f"{svc_code}C-"])
    def_part  = svc.get("default_particular", svc_name)
    default_bank = _default_bank_for_firm(firm_code)

    wb = openpyxl.Workbook()
    sheets_created = []
    tabs = [
        ("Invoice",     "Invoice Date",    prefixes[0], "Dr", None),
        ("Credit Note", "Credit Date",     prefixes[1], "Dr", "Invoice"),
        ("Collection",  "Collection Date", prefixes[2], "Cr", "Invoice"),
    ]
    for idx, (sheet_title, date_label, pfx, flow, link_sh) in enumerate(tabs):
        ws = wb.active if idx == 0 else wb.create_sheet(title=sheet_title)
        ws.title = sheet_title
        _build_billing_sheet(
            ws, sheet_title, svc_code, svc_name, firm_code, pfx,
            date_label, flow, default_bank, def_part, link_title_sheet=link_sh
        )
        sheets_created.append(ws)

    _add_lists_sheet_and_validation(wb, sheets_created)
    out_path = _template_out_path(f"Template Invoice - {svc_code}.xlsx", unique_temp=unique_temp)
    wb.save(out_path)
    wb.close()
    return out_path


def generate_standard_billing_template(unique_temp: bool = False) -> str:
    """Generates 'Template Invoice.xlsx' with A1='Billing Template' on Invoice and '=Invoice!A1' on Credit Note & Collection."""
    wb = openpyxl.Workbook()
    sheets_created = []
    comps = CompanyRepository.get_all()
    default_firm = comps[0]["code"] if comps else "CO1"
    default_bank = _default_bank_for_firm(default_firm)

    tabs = [
        ("Invoice",     "Invoice Date",    "INV-", "Dr", None),
        ("Credit Note", "Credit Date",     "CN-",  "Dr", "Invoice"),
        ("Collection",  "Collection Date", "COL-", "Cr", "Invoice"),
    ]
    for idx, (sheet_title, date_label, pfx, flow, link_sh) in enumerate(tabs):
        ws = wb.active if idx == 0 else wb.create_sheet(title=sheet_title)
        ws.title = sheet_title
        _build_billing_sheet(
            ws, sheet_title, "BILLING", "DEPARTMENT ENTRY", default_firm, pfx,
            date_label, flow, default_bank, link_title_sheet=link_sh
        )
        sheets_created.append(ws)

    _add_lists_sheet_and_validation(wb, sheets_created)
    out_path = _template_out_path("Template Invoice.xlsx", unique_temp=unique_temp)
    wb.save(out_path)
    wb.close()
    return out_path


def generate_department_billing_template(service_code: Optional[str] = None, unique_temp: bool = False) -> str:
    if not service_code or service_code.strip() == "" or service_code.strip().upper() == "STANDARD":
        return generate_standard_billing_template(unique_temp=unique_temp)
    if service_code.strip().upper() != "ALL":
        return generate_service_billing_template(service_code, unique_temp=unique_temp)

    all_services = _get_all_services_dict()
    wb = openpyxl.Workbook()
    sheets_created = []
    first = True
    for svc_code, svc in all_services.items():
        firm_code = svc["firm_code"]
        svc_name  = svc["name"]
        prefixes  = svc.get("prefixes", [f"{svc_code}-", f"{svc_code}CN-", f"{svc_code}C-"])
        def_part  = svc.get("default_particular", svc_name)
        default_bank = _default_bank_for_firm(firm_code)
        inv_tab_name = f"{svc_code} — Invoice"[:31]
        tabs = [
            (inv_tab_name,                    "Invoice Date",    prefixes[0], "Dr", None),
            (f"{svc_code} — Credit Note"[:31],"Credit Date",     prefixes[1], "Dr", inv_tab_name),
            (f"{svc_code} — Collection"[:31], "Collection Date", prefixes[2], "Cr", inv_tab_name),
        ]
        for sheet_title, date_label, pfx, flow, link_sh in tabs:
            ws = wb.active if first else wb.create_sheet(title=sheet_title)
            ws.title = sheet_title
            first = False
            _build_billing_sheet(
                ws, sheet_title, svc_code, svc_name, firm_code, pfx,
                date_label, flow, default_bank, def_part, link_title_sheet=link_sh
            )
            sheets_created.append(ws)

    _add_lists_sheet_and_validation(wb, sheets_created)
    out_path = _template_out_path("Template Invoice - All Departments.xlsx", unique_temp=unique_temp)
    wb.save(out_path)
    wb.close()
    return out_path


def generate_all_templates_zip(allowed_services: Optional[List[str]] = None, unique_temp: bool = False) -> str:
    temp_items: List[tuple[str, str]] = [
        ("Template Client Master.xlsx", generate_client_master_template(unique_temp=True)),
        ("Template Invoice.xlsx", generate_standard_billing_template(unique_temp=True)),
    ]
    for code in _get_all_services_dict():
        if allowed_services is None or "ALL" in allowed_services or code in allowed_services:
            temp_items.append((f"Template Invoice - {code}.xlsx", generate_service_billing_template(code, unique_temp=True)))
    if allowed_services is None or "ALL" in allowed_services:
        temp_items.append(("Template Invoice - All Departments.xlsx", generate_department_billing_template("ALL", unique_temp=True)))

    zip_path = _template_out_path("Template Invoice Pack.zip", unique_temp=unique_temp)
    try:
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for arc_name, p in temp_items:
                if os.path.exists(p):
                    zf.write(p, arcname=arc_name)
    finally:
        for _, p in temp_items:
            try: os.remove(p)
            except Exception: pass
    return zip_path


def generate_sample_training_client_master(unique_temp: bool = False) -> str:
    path = generate_client_master_template(unique_temp=True)
    try:
        wb = openpyxl.load_workbook(path)
        ws = wb["Client Master"]
        custom_cols = ClientCustomColumnRepository.get_all(include_inactive=False)

        sample_rows = [
            ("C-101", "A&M GLOBAL HOLDINGS SDN BHD", "202301000111", "Mr. Adam", "Lot 1, Jalan Ampang, 50450 Kuala Lumpur", "012-1000111", "adam@amglobal-demo.com"),
            ("C-102", "BRIGHT VISION TRADING SDN BHD", "202201000222", "Ms. Brenda", "Suite 2-3, Menara Centara, 50100 Kuala Lumpur", "012-2000222", "brenda@brightvision-demo.com"),
            ("C-103", "CYBERTECH SOLUTIONS (M) SDN BHD", "202101000333", "Mr. Charlie", "Wisma Selangor Dredging, 55000 Kuala Lumpur", "012-3000333", "charlie@cybertech-demo.com"),
            ("C-104", "DYNAMIC ENTERPRISE", "202401000444", "Ms. Diana", "Plaza Damas, Seri Hartamas, 50480 Kuala Lumpur", "012-4000444", "diana@dynamic-demo.com"),
            ("C-105", "EAGLE WING LOGISTICS SDN BHD", "202001000555", "Mr. Edmund", "Subang Business Centre, 47610 Subang Jaya", "012-5000555", "edmund@eaglewing-demo.com"),
        ]
        for idx, rdata in enumerate(sample_rows, start=3):
            ws.row_dimensions[idx].height = 18.0
            ext_vals = list(rdata) + [("31 Dec" if "fye" in cc["col_key"] else "Staff PIC") for cc in custom_cols]
            for c_i, val in enumerate(ext_vals, start=1):
                c = ws.cell(row=idx, column=c_i, value=val)
                c.font = SAMPLE_FONT
                c.border = CELL_BORDER
                if c_i == 1:
                    c.alignment = Alignment(horizontal="center")

        out_path = _template_out_path("Sample Client Master.xlsx", unique_temp=unique_temp)
        wb.save(out_path)
        wb.close()
        return out_path
    finally:
        try: os.remove(path)
        except Exception: pass


def generate_sample_training_billing_sheet(unique_temp: bool = False) -> str:
    base_path = generate_service_billing_template("AR", unique_temp=True)
    try:
        wb = openpyxl.load_workbook(base_path)
        yr = ClockGuardian.get_effective_year()
        bank_lbl = _default_bank_for_firm("CO1")

        # Data rows start cleanly at Row 6!
        ws_inv = wb["Invoice"]
        inv_samples = [
            (1, "CO1", f"AR-{yr}0101", "A&M GLOBAL HOLDINGS SDN BHD", "JAN", yr, datetime.date(yr, 1, 10), 500.00, f"SEC RET FEE JAN-DEC {yr}", bank_lbl, "Sample Invoice 1"),
            (2, "CO1", f"AR-{yr}0102", "A&M GLOBAL HOLDINGS SDN BHD", "JAN", yr, datetime.date(yr, 1, 20), 345.00, f"ANNUAL RETURN {yr}", bank_lbl, "Sample Invoice 2"),
            (3, "CO1", f"AR-{yr}0201", "BRIGHT VISION TRADING SDN BHD", "FEB", yr, datetime.date(yr, 2, 12), 950.00, f"SEC RET FEE JAN-DEC {yr}", bank_lbl, "Sample Invoice 3"),
        ]
        for offset, row_vals in enumerate(inv_samples):
            r = 6 + offset
            ws_inv.row_dimensions[r].height = 18.0
            for c_i, val in enumerate(row_vals, start=1):
                c = ws_inv.cell(row=r, column=c_i, value=val)
                c.font = SAMPLE_FONT
                c.border = CELL_BORDER
                if c_i == 3:
                    c.fill = REF_FILL
                elif c_i == 7:
                    c.number_format = "dd/mm/yyyy"
                    c.alignment = Alignment(horizontal="center")
                elif c_i == 8:
                    c.number_format = NUM_FMT
                    c.alignment = Alignment(horizontal="right")

        ws_cn = wb["Credit Note"]
        for c_i, val in enumerate((1, "CO1", f"ARCN-{yr}0201", "A&M GLOBAL HOLDINGS SDN BHD", "FEB", yr, datetime.date(yr, 2, 20), 150.00, f"DISCOUNT FOR AR-{yr}0102", bank_lbl, "Approved rebate"), start=1):
            c = ws_cn.cell(row=6, column=c_i, value=val)
            c.font = SAMPLE_FONT; c.border = CELL_BORDER
            if c_i == 3: c.fill = REF_FILL
            elif c_i == 7: c.number_format = "dd/mm/yyyy"
            elif c_i == 8: c.number_format = NUM_FMT

        ws_col = wb["Collection"]
        for c_i, val in enumerate((1, "CO1", f"ARC-{yr}0201", "A&M GLOBAL HOLDINGS SDN BHD", "FEB", yr, datetime.date(yr, 2, 25), 500.00, f"PAYMENT FOR AR-{yr}0101", bank_lbl, "IBG Transfer"), start=1):
            c = ws_col.cell(row=6, column=c_i, value=val)
            c.font = SAMPLE_FONT; c.border = CELL_BORDER
            if c_i == 3: c.fill = REF_FILL
            elif c_i == 7: c.number_format = "dd/mm/yyyy"
            elif c_i == 8: c.number_format = NUM_FMT

        out_path = _template_out_path("Sample Template Invoice.xlsx", unique_temp=unique_temp)
        wb.save(out_path)
        wb.close()
        return out_path
    finally:
        try: os.remove(base_path)
        except Exception: pass
