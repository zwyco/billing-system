"""
exporter.py — Publication Statements, Live Round-Trip Exports & Full Readable Master Databook
Includes:
  - Client Statement (.xlsx) & Batch Statements (.zip)
  - Executive Aged Debtors & Bank Reconciliation Reports (.xlsx)
  - Round-Trip Editable Live Client Master (with Custom Columns!) & Live Billing Ledger (.xlsx)
  - Complete Human-Readable Master Databook (.xlsx) so the Boss can view 100% of all database tables in Excel anytime!
"""
import os
import zipfile
import datetime
from typing import List, Dict, Any, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config.app_config import EXCEL_EXPORTS_DIR
from config.master_settings import DEFAULT_COMPANIES, DEFAULT_BANKS, STATEMENT_FONT
from database.repository import (
    ClientRepository, ClientCustomColumnRepository, TransactionRepository,
    ReportRepository, CompanyRepository, BankRepository, DepartmentRepository, AuditRepository
)
from engine.fifo_aging import calculate_fifo_aging, parse_date

F_NAME = STATEMENT_FONT
THIN_SIDE = Side(border_style="thin", color="000000")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")
BOX_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
TOTAL_BORDER = Border(top=THIN_SIDE, bottom=DOUBLE_BOTTOM)
HEADER_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
AGING_FILL = PatternFill(start_color="E9EEF4", end_color="E9EEF4", fill_type="solid")
TITLE_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")


def generate_statement_excel(client_code: str, as_at_date_str: str,
                             selected_firms: Optional[List[str]] = None,
                             custom_out_dir: Optional[str] = None) -> str:
    client = ClientRepository.get_by_code(client_code)
    if not client:
        raise ValueError(f"Client '{client_code}' not found.")

    as_at_date = parse_date(as_at_date_str)
    companies_map = CompanyRepository.get_map(include_inactive=True)
    all_firms = selected_firms or list(companies_map.keys())
    primary_firm_code = (all_firms[0] if all_firms else "CO1").upper()
    fallback_firm = next(iter(companies_map.values()), DEFAULT_COMPANIES["CO1"])
    primary_firm = companies_map.get(primary_firm_code, fallback_firm)

    txs = TransactionRepository.get_transactions_for_client(client_code, as_at_date_str, all_firms)
    fifo_results = calculate_fifo_aging(txs, as_at_date)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "STATEMENT"
    ws.views.sheetView[0].showGridLines = True

    for idx, w in enumerate([11.5, 13.5, 28.0, 10.0, 8.0, 12.0, 12.0, 13.5], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    cur_row = 1
    ws.cell(row=cur_row, column=1, value=primary_firm["name"]).font = Font(name=F_NAME, size=14, bold=True, color="1F4E78")
    cur_row += 1
    if primary_firm.get("reg_no"):
        ws.cell(row=cur_row, column=1, value=primary_firm["reg_no"]).font = Font(name=F_NAME, size=9, italic=True)
        cur_row += 1
    if primary_firm.get("address"):
        ws.cell(row=cur_row, column=1, value=primary_firm["address"]).font = Font(name=F_NAME, size=8.5)
        cur_row += 1
    ws.cell(row=cur_row, column=1, value=f"Tel: {primary_firm.get('phone', '')}  |  Email: {primary_firm.get('email', '')}").font = Font(name=F_NAME, size=8.5)
    cur_row += 2

    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
    title_cell = ws.cell(row=cur_row, column=1, value="STATEMENT OF ACCOUNT / 对账单")
    title_cell.font = Font(name=F_NAME, size=12, bold=True)
    title_cell.alignment = Alignment(horizontal="center")
    title_cell.fill = HEADER_FILL
    ws.row_dimensions[cur_row].height = 22
    cur_row += 2

    ws.cell(row=cur_row, column=1, value="To / 致:").font = Font(name=F_NAME, size=9, bold=True)
    ws.cell(row=cur_row, column=2, value=client["company_name"]).font = Font(name=F_NAME, size=10, bold=True)
    ws.cell(row=cur_row, column=6, value="Date / 日期:").font = Font(name=F_NAME, size=9, bold=True)
    ws.cell(row=cur_row, column=7, value=as_at_date.strftime("%d/%m/%Y")).font = Font(name=F_NAME, size=9)
    cur_row += 1

    if client.get("co_new"):
        ws.cell(row=cur_row, column=2, value=f"Reg No: {client['co_new']}").font = Font(name=F_NAME, size=8.5)
    ws.cell(row=cur_row, column=6, value="Client Code:").font = Font(name=F_NAME, size=9, bold=True)
    ws.cell(row=cur_row, column=7, value=client["client_code"]).font = Font(name=F_NAME, size=9, bold=True)
    cur_row += 1

    if client.get("attn"):
        ws.cell(row=cur_row, column=2, value=f"Attn: {client['attn']}").font = Font(name=F_NAME, size=8.5)
        cur_row += 1
    if client.get("address"):
        ws.cell(row=cur_row, column=2, value=client["address"]).font = Font(name=F_NAME, size=8.5)
        cur_row += 1
    cur_row += 1

    headers = ["Date", "Ref No", "Particulars / Description", "Dept", "Type", "Debit (RM)", "Credit (RM)", "Balance (RM)"]
    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=cur_row, column=col_idx, value=h_text)
        cell.font = Font(name=F_NAME, size=9, bold=True)
        cell.fill = HEADER_FILL
        cell.border = BOX_BORDER
        align = "center" if col_idx in (1, 2, 4, 5) else ("right" if col_idx >= 6 else "left")
        cell.alignment = Alignment(horizontal=align, vertical="center")
    ws.row_dimensions[cur_row].height = 20
    cur_row += 1

    running_balance = 0.0
    for tx in txs:
        t_date = parse_date(tx["tx_date"])
        dr = float(tx.get("dr") or 0.0)
        cr = float(tx.get("cr") or 0.0)
        running_balance += (dr - cr)

        ws.cell(row=cur_row, column=1, value=t_date.strftime("%d/%m/%Y")).font = Font(name=F_NAME, size=9)
        ws.cell(row=cur_row, column=1).alignment = Alignment(horizontal="center")
        ws.cell(row=cur_row, column=2, value=tx["ref_no"]).font = Font(name=F_NAME, size=9)
        ws.cell(row=cur_row, column=3, value=tx.get("particular") or "").font = Font(name=F_NAME, size=9)
        ws.cell(row=cur_row, column=4, value=tx.get("service_code") or "").font = Font(name=F_NAME, size=8.5)
        ws.cell(row=cur_row, column=4).alignment = Alignment(horizontal="center")

        tx_type_short = "INV" if tx["tx_type"] == "Invoice" else ("CN" if tx["tx_type"] == "CreditNote" else "REC")
        ws.cell(row=cur_row, column=5, value=tx_type_short).font = Font(name=F_NAME, size=8.5)
        ws.cell(row=cur_row, column=5).alignment = Alignment(horizontal="center")

        c_dr = ws.cell(row=cur_row, column=6, value=dr if dr > 0 else "")
        c_dr.font = Font(name=F_NAME, size=9); c_dr.number_format = "#,##0.00"; c_dr.alignment = Alignment(horizontal="right")

        c_cr = ws.cell(row=cur_row, column=7, value=cr if cr > 0 else "")
        c_cr.font = Font(name=F_NAME, size=9); c_cr.number_format = "#,##0.00"; c_cr.alignment = Alignment(horizontal="right")

        c_bal = ws.cell(row=cur_row, column=8, value=running_balance)
        c_bal.font = Font(name=F_NAME, size=9, bold=True); c_bal.number_format = "#,##0.00"; c_bal.alignment = Alignment(horizontal="right")

        ws.row_dimensions[cur_row].height = 18
        cur_row += 1

    ws.cell(row=cur_row, column=3, value="TOTAL OUTSTANDING / 应付总额:").font = Font(name=F_NAME, size=9.5, bold=True)
    c_tot_bal = ws.cell(row=cur_row, column=8, value=running_balance)
    c_tot_bal.font = Font(name=F_NAME, size=10, bold=True)
    c_tot_bal.number_format = "#,##0.00"
    c_tot_bal.alignment = Alignment(horizontal="right")
    c_tot_bal.border = TOTAL_BORDER
    cur_row += 2

    b = fifo_results["buckets"]
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
    aging_hdr = ws.cell(row=cur_row, column=1, value="AGING ANALYSIS / 账龄分析 (FIFO)")
    aging_hdr.font = Font(name=F_NAME, size=9, bold=True)
    aging_hdr.fill = AGING_FILL
    aging_hdr.alignment = Alignment(horizontal="center")
    cur_row += 1

    for idx, (lbl, amt) in enumerate([
        ("Current (0-30 days)", b["current"]), ("31 - 60 days", b["days_30"]),
        ("61 - 90 days", b["days_60"]), ("> 90 days", b["days_90"]), ("TOTAL DUE", b["total"]),
    ]):
        c_lbl = ws.cell(row=cur_row, column=idx + 2, value=lbl)
        c_lbl.font = Font(name=F_NAME, size=8.5, bold=True); c_lbl.alignment = Alignment(horizontal="center"); c_lbl.border = BOX_BORDER; c_lbl.fill = HEADER_FILL
        c_val = ws.cell(row=cur_row + 1, column=idx + 2, value=amt)
        c_val.font = Font(name=F_NAME, size=9, bold=(idx == 4)); c_val.number_format = "#,##0.00"; c_val.alignment = Alignment(horizontal="right"); c_val.border = BOX_BORDER

    cur_row += 3
    live_banks = BankRepository.get_all(include_inactive=False) or DEFAULT_BANKS
    ws.cell(row=cur_row, column=1, value="PAYMENT INSTRUCTIONS / 付款方式:").font = Font(name=F_NAME, size=9, bold=True)
    cur_row += 1
    target_firm_set = set(f.upper() for f in all_firms) if all_firms else {primary_firm_code}
    for bank in live_banks:
        bf = bank["firm_code"].upper()
        if bf in target_firm_set and bank["account_no"] != "-":
            holder = bank.get("account_name") or companies_map.get(bf, {}).get("name", primary_firm["name"])
            ws.cell(row=cur_row, column=1, value=f"• {bank['bank_name']}  Account No: {bank['account_no']} ({holder})").font = Font(name=F_NAME, size=8.5)
            cur_row += 1

    target_dir = custom_out_dir or EXCEL_EXPORTS_DIR
    os.makedirs(target_dir, exist_ok=True)
    date_tag = as_at_date.strftime("%Y%m%d")
    clean_code = client["client_code"].replace("/", "-").replace(" ", "")
    safe_name = "".join(c for c in client["company_name"] if c.isalnum() or c in (" ", "_", "-"))[:25].strip()
    out_path = os.path.join(target_dir, f"{clean_code}_{safe_name}_Statement_{date_tag}.xlsx")
    wb.save(out_path)
    wb.close()
    return out_path


def generate_batch_statements_zip(client_codes: List[str], as_at_date_str: str,
                                  selected_firms: Optional[List[str]] = None) -> str:
    as_at = parse_date(as_at_date_str)
    date_tag = as_at.strftime("%Y%m%d_%H%M%S")
    temp_dir = os.path.join(EXCEL_EXPORTS_DIR, f"batch_temp_{date_tag}")
    os.makedirs(temp_dir, exist_ok=True)

    generated_paths = []
    for code in client_codes:
        try:
            generated_paths.append(generate_statement_excel(code, as_at_date_str, selected_firms, custom_out_dir=temp_dir))
        except Exception:
            pass

    zip_path = os.path.join(EXCEL_EXPORTS_DIR, f"Statements_Batch_{date_tag}.zip")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in generated_paths:
            zf.write(p, arcname=os.path.basename(p))

    for p in generated_paths:
        try: os.remove(p)
        except Exception: pass
    try: os.rmdir(temp_dir)
    except Exception: pass
    return zip_path


def export_boss_aged_debtors_excel(as_at_date_str: Optional[str] = None) -> str:
    as_at = parse_date(as_at_date_str) if as_at_date_str else datetime.date.today()
    rows = ReportRepository.get_full_aged_debtors_report(as_at.strftime("%Y-%m-%d"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AGED DEBTORS REPORT"

    ws.merge_cells("A1:I1")
    title_cell = ws.cell(row=1, column=1, value=f"EXECUTIVE AGED DEBTORS REPORT (AS AT {as_at.strftime('%d/%m/%Y')})")
    title_cell.font = Font(name=F_NAME, size=13, bold=True, color="FFFFFF")
    title_cell.fill = TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 25

    headers = ["Client Code", "Company Name", "SSM Reg No", "Current (0-30)", "31 - 60 Days", "61 - 90 Days", "> 90 Days", "Advance / On-Account", "Total Outstanding (RM)"]
    for col_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col_idx, value=h)
        c.font = Font(name=F_NAME, size=9.5, bold=True); c.fill = HEADER_FILL; c.border = BOX_BORDER
        c.alignment = Alignment(horizontal="right" if col_idx >= 4 else "left", vertical="center")
    ws.row_dimensions[3].height = 22

    cur_row = 4
    tot_cur = tot_30 = tot_60 = tot_90 = tot_adv = tot_bal = 0.0
    for r in rows:
        ws.cell(row=cur_row, column=1, value=r["client_code"]).font = Font(name=F_NAME, size=9, bold=True)
        ws.cell(row=cur_row, column=2, value=r["company_name"]).font = Font(name=F_NAME, size=9)
        ws.cell(row=cur_row, column=3, value=r["co_new"]).font = Font(name=F_NAME, size=8.5)
        for c_idx, key in enumerate(["current", "days_30", "days_60", "days_90", "on_account_credit", "net_balance"], start=4):
            val = float(r[key] or 0.0)
            cell = ws.cell(row=cur_row, column=c_idx, value=val if abs(val) > 0.001 else "-")
            cell.font = Font(name=F_NAME, size=9, bold=(c_idx == 9))
            if abs(val) > 0.001: cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right")
        tot_cur += r["current"]; tot_30 += r["days_30"]; tot_60 += r["days_60"]; tot_90 += r["days_90"]; tot_adv += r["on_account_credit"]; tot_bal += r["net_balance"]
        ws.row_dimensions[cur_row].height = 18
        cur_row += 1

    ws.cell(row=cur_row, column=2, value="GRAND TOTALS:").font = Font(name=F_NAME, size=10, bold=True)
    ws.cell(row=cur_row, column=2).alignment = Alignment(horizontal="right")
    for c_idx, t_val in enumerate([tot_cur, tot_30, tot_60, tot_90, tot_adv, tot_bal], start=4):
        c = ws.cell(row=cur_row, column=c_idx, value=t_val)
        c.font = Font(name=F_NAME, size=10, bold=True); c.number_format = "#,##0.00"; c.alignment = Alignment(horizontal="right"); c.border = TOTAL_BORDER

    for idx, w in enumerate([12, 32, 18, 14, 14, 14, 14, 16, 18], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    out_path = os.path.join(EXCEL_EXPORTS_DIR, f"Boss_Aged_Debtors_Report_{as_at.strftime('%Y%m%d')}.xlsx")
    wb.save(out_path)
    wb.close()
    return out_path


def export_bank_reconciliation_excel(start_date: str = "", end_date: str = "") -> str:
    rows = ReportRepository.get_bank_reconciliation_report(start_date=start_date, end_date=end_date)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BANK RECONCILIATION"

    ws.merge_cells("A1:D1")
    title_cell = ws.cell(row=1, column=1, value=f"BANK COLLECTION RECONCILIATION ({start_date or 'ALL'} TO {end_date or 'TODAY'})")
    title_cell.font = Font(name=F_NAME, size=12, bold=True, color="FFFFFF"); title_cell.fill = TITLE_FILL
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    for col_idx, h in enumerate(["Bank Account / Payment Channel", "Firm Entity", "Receipt Count", "Total Collected (RM)"], start=1):
        c = ws.cell(row=3, column=col_idx, value=h)
        c.font = Font(name=F_NAME, size=9.5, bold=True); c.fill = HEADER_FILL; c.border = BOX_BORDER
        c.alignment = Alignment(horizontal="right" if col_idx >= 3 else "left", vertical="center")

    cur_row = 4
    tot_cnt = 0; tot_col = 0.0
    for r in rows:
        cnt = int(r.get("count") or 0); amt = float(r.get("total_collected") or 0.0)
        tot_cnt += cnt; tot_col += amt
        ws.cell(row=cur_row, column=1, value=r["bank_account"]).font = Font(name=F_NAME, size=9.5, bold=True)
        ws.cell(row=cur_row, column=2, value=r["firm_code"]).font = Font(name=F_NAME, size=9.5)
        ws.cell(row=cur_row, column=3, value=cnt).alignment = Alignment(horizontal="right")
        c_amt = ws.cell(row=cur_row, column=4, value=amt)
        c_amt.number_format = "#,##0.00"; c_amt.alignment = Alignment(horizontal="right"); c_amt.font = Font(name=F_NAME, size=9.5, bold=True)
        cur_row += 1

    ws.cell(row=cur_row, column=2, value="TOTAL COLLECTIONS:").font = Font(name=F_NAME, size=10, bold=True)
    c_tc = ws.cell(row=cur_row, column=3, value=tot_cnt); c_tc.font = Font(name=F_NAME, size=10, bold=True); c_tc.alignment = Alignment(horizontal="right"); c_tc.border = TOTAL_BORDER
    c_ta = ws.cell(row=cur_row, column=4, value=tot_col); c_ta.font = Font(name=F_NAME, size=10, bold=True); c_ta.number_format = "#,##0.00"; c_ta.alignment = Alignment(horizontal="right"); c_ta.border = TOTAL_BORDER

    for idx, w in enumerate([34, 14, 16, 22], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    out_path = os.path.join(EXCEL_EXPORTS_DIR, f"Bank_Reconciliation_Report_{datetime.date.today().strftime('%Y%m%d')}.xlsx")
    wb.save(out_path)
    wb.close()
    return out_path


def export_master_ledger_excel(search: str = "", service_code: str = "", firm_code: str = "",
                               tx_type: str = "", start_date: str = "", end_date: str = "",
                               allowed_services: Optional[List[str]] = None) -> str:
    """Round-trip editable Live Billing Ledger export (can be edited in Excel and re-uploaded via Smart Diff!)."""
    rows, _ = TransactionRepository.get_ledger(
        search=search, service_code=service_code, firm_code=firm_code,
        tx_type=tx_type, start_date=start_date, end_date=end_date,
        allowed_services=allowed_services, limit=25000
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BILLING LEDGER"

    hdr_fill = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
    hdr_font = Font(name="Segoe UI", size=10, bold=True, color="000000")
    thin_border = Border(left=Side(style="thin", color="595959"), right=Side(style="thin", color="595959"), top=Side(style="thin", color="595959"), bottom=Side(style="thin", color="595959"))
    cell_border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"), top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

    headers = [
        "No.", "Date", "Firm", "Service", "Type", "Ref No",
        "Client Code", "Company Name", "Particular", "Debit (RM)", "Credit (RM)",
        "Bank / Account", "Internal Remark", "Created By"
    ]
    ws.row_dimensions[1].height = 22.0
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, r in enumerate(rows, start=2):
        ws.row_dimensions[r_idx].height = 18.0
        ws.cell(row=r_idx, column=1, value=r_idx - 1).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=2, value=r["tx_date"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=3, value=r["firm_code"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=4, value=r["service_code"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=5, value=r["tx_type"]).alignment = Alignment(horizontal="center")
        c_ref = ws.cell(row=r_idx, column=6, value=r["ref_no"])
        c_ref.fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        ws.cell(row=r_idx, column=7, value=r["client_code"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=8, value=r["company_name"])
        ws.cell(row=r_idx, column=9, value=r.get("particular") or "")

        dr = float(r.get("dr") or 0.0)
        c_dr = ws.cell(row=r_idx, column=10, value=dr if dr > 0 else "")
        c_dr.number_format = "#,##0.00"; c_dr.alignment = Alignment(horizontal="right")

        cr = float(r.get("cr") or 0.0)
        c_cr = ws.cell(row=r_idx, column=11, value=cr if cr > 0 else "")
        c_cr.number_format = "#,##0.00"; c_cr.alignment = Alignment(horizontal="right")

        ws.cell(row=r_idx, column=12, value=r.get("bank_account") or "")
        ws.cell(row=r_idx, column=13, value=r.get("remark") or "")
        ws.cell(row=r_idx, column=14, value=r.get("created_by") or "")
        for col_i in range(1, 15):
            ws.cell(row=r_idx, column=col_i).border = cell_border

    for col_i, w in enumerate([6, 12, 8, 9, 11, 16, 13, 34, 34, 13, 13, 24, 22, 12], start=1):
        ws.column_dimensions[get_column_letter(col_i)].width = w

    tag = f"_{service_code.upper()}" if service_code else ""
    out_path = os.path.join(EXCEL_EXPORTS_DIR, f"Billing_Ledger{tag}_Export_{datetime.date.today().strftime('%Y%m%d')}.xlsx")
    wb.save(out_path)
    wb.close()
    return out_path


def export_client_master_excel() -> str:
    """Round-trip editable Live Client Master export (includes all Custom Client Columns + Banks!)."""
    clients = ClientRepository.get_all(limit=10000)
    custom_cols = ClientCustomColumnRepository.get_all(include_inactive=False)
    companies = CompanyRepository.get_map()
    live_banks = BankRepository.get_all(include_inactive=False) or DEFAULT_BANKS

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Client Master"

    hdr_fill = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
    cust_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    hdr_font = Font(name="Segoe UI", size=10, bold=True, color="000000")
    thin_border = Border(left=Side(style="thin", color="595959"), right=Side(style="thin", color="595959"), top=Side(style="thin", color="595959"), bottom=Side(style="thin", color="595959"))
    cell_border = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"), top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))

    base_headers = ["Client Code", "Company Name", "CO. NO. (NEW)", "Attn", "Address", "Phone", "Email"]
    base_widths  = [14, 38, 24, 18, 46, 16, 26]
    headers = base_headers + [cc["col_label"] for cc in custom_cols] + ["Net Balance (RM)"]
    widths  = base_widths + [20 for _ in custom_cols] + [18]
    ws.row_dimensions[1].height = 22.0

    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.font = hdr_font
        cell.fill = cust_fill if (len(base_headers) < col_idx < len(headers)) else hdr_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    for r_idx, c in enumerate(clients, start=2):
        ws.row_dimensions[r_idx].height = 18.0
        ws.cell(row=r_idx, column=1, value=c["client_code"]).alignment = Alignment(horizontal="center")
        ws.cell(row=r_idx, column=2, value=c["company_name"])
        ws.cell(row=r_idx, column=3, value=c.get("co_new") or "")
        ws.cell(row=r_idx, column=4, value=c.get("attn") or "")
        ws.cell(row=r_idx, column=5, value=c.get("address") or "")
        ws.cell(row=r_idx, column=6, value=c.get("phone") or "")
        ws.cell(row=r_idx, column=7, value=c.get("email") or "")

        cf_dict = c.get("custom_fields") or {}
        for offset, cc in enumerate(custom_cols):
            ws.cell(row=r_idx, column=8 + offset, value=cf_dict.get(cc["col_key"]) or "")

        bal_col = 8 + len(custom_cols)
        c_bal = ws.cell(row=r_idx, column=bal_col, value=float(c.get("current_balance") or 0.0))
        c_bal.number_format = "#,##0.00"
        c_bal.alignment = Alignment(horizontal="right")

        for col_i in range(1, bal_col + 1):
            ws.cell(row=r_idx, column=col_i).border = cell_border

    ws_b = wb.create_sheet(title="Banks")
    b_headers = ["Firm Code", "Bank Name", "Account No", "Account Name", "Dropdown Label (Optional Override)"]
    b_widths  = [12, 24, 18, 30, 32]
    ws_b.row_dimensions[1].height = 22.0
    for col_idx, (h, w) in enumerate(zip(b_headers, b_widths), start=1):
        cell = ws_b.cell(row=1, column=col_idx, value=h)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.border = thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws_b.column_dimensions[get_column_letter(col_idx)].width = w

    for r_idx, b in enumerate(live_banks, start=2):
        ws_b.row_dimensions[r_idx].height = 18.0
        f_code = b["firm_code"]
        holder = b.get("account_name") or companies.get(f_code, {}).get("name", b["bank_name"])
        for col_idx, val in enumerate([f_code, b["bank_name"], b["account_no"], holder, b["label"]], start=1):
            c = ws_b.cell(row=r_idx, column=col_idx, value=val)
            c.font = Font(name="Segoe UI", size=10); c.border = cell_border
            if col_idx in (1, 3): c.alignment = Alignment(horizontal="center")

    out_path = os.path.join(EXCEL_EXPORTS_DIR, f"CLIENT_MASTER_EXPORT_{datetime.date.today().strftime('%Y%m%d')}.xlsx")
    wb.save(out_path)
    wb.close()
    return out_path


def export_full_readable_databook_excel() -> str:
    """
    Zero-Lock-In Boss Inspection Workbook:
    Exports 100% of all database tables (Clients, Active Ledger, Voided Records,
    Companies, Banks, Departments, and Audit Trail) into a single plain-readable Excel book!
    """
    wb = openpyxl.Workbook()
    hdr_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    hdr_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")

    def _write_table_sheet(ws, headers: List[str], rows_data: List[List[Any]], widths: List[int]):
        ws.row_dimensions[1].height = 22
        for c_i, (h, w) in enumerate(zip(headers, widths), start=1):
            c = ws.cell(row=1, column=c_i, value=h)
            c.font = hdr_font; c.fill = hdr_fill
            ws.column_dimensions[get_column_letter(c_i)].width = w
        for r_i, r_vals in enumerate(rows_data, start=2):
            for c_i, v in enumerate(r_vals, start=1):
                ws.cell(row=r_i, column=c_i, value=v)

    # 1. Clients
    ws1 = wb.active; ws1.title = "1_Clients"
    custom_cols = ClientCustomColumnRepository.get_all(include_inactive=True)
    clients = ClientRepository.get_all(limit=50000, include_inactive=True)
    c_hdrs = ["Code", "Company Name", "SSM Reg No", "Attn", "Address", "Phone", "Email", "Status", "Balance (RM)"] + [cc["col_label"] for cc in custom_cols]
    c_rows = [
        [c["client_code"], c["company_name"], c.get("co_new", ""), c.get("attn", ""), c.get("address", ""), c.get("phone", ""), c.get("email", ""), "Active" if c.get("is_active") else "Inactive", float(c.get("current_balance") or 0)]
        + [(c.get("custom_fields") or {}).get(cc["col_key"], "") for cc in custom_cols]
        for c in clients
    ]
    _write_table_sheet(ws1, c_hdrs, c_rows, [12, 36, 22, 18, 40, 16, 24, 10, 16] + [18]*len(custom_cols))

    # 2. Active Transactions & 3. Voided Transactions
    all_txs, _ = TransactionRepository.get_ledger(include_voided=True, limit=100000)
    tx_hdrs = ["ID", "Date", "Firm", "Dept", "Type", "Ref No", "Client Code", "Company Name", "Particular", "Debit (RM)", "Credit (RM)", "Bank", "Remark", "Created By", "Void Reason"]
    tx_w = [8, 12, 8, 8, 12, 16, 12, 32, 32, 14, 14, 22, 22, 14, 22]

    ws2 = wb.create_sheet("2_Active_Ledger")
    _write_table_sheet(ws2, tx_hdrs, [
        [t["id"], t["tx_date"], t["firm_code"], t["service_code"], t["tx_type"], t["ref_no"], t["client_code"], t["company_name"], t.get("particular", ""), t["dr"], t["cr"], t.get("bank_account", ""), t.get("remark", ""), t.get("created_by", ""), ""]
        for t in all_txs if not t.get("is_voided")
    ], tx_w)

    ws3 = wb.create_sheet("3_Voided_Log")
    _write_table_sheet(ws3, tx_hdrs, [
        [t["id"], t["tx_date"], t["firm_code"], t["service_code"], t["tx_type"], t["ref_no"], t["client_code"], t["company_name"], t.get("particular", ""), t["dr"], t["cr"], t.get("bank_account", ""), t.get("remark", ""), t.get("created_by", ""), t.get("void_reason", "")]
        for t in all_txs if t.get("is_voided")
    ], tx_w)

    # 4. Companies & Banks & Depts
    ws4 = wb.create_sheet("4_Companies_Banks_Depts")
    comp_rows = [["COMPANY", c["code"], c["name"], c.get("reg_no", ""), c.get("address", ""), c.get("phone", ""), c.get("email", "")] for c in CompanyRepository.get_all(True)]
    bank_rows = [["BANK", b["firm_code"], b["bank_name"], b["account_no"], b.get("account_name", ""), b["label"], ""] for b in BankRepository.get_all(True)]
    dept_rows = [["DEPT", d["code"], d["name"], d["firm_code"], d.get("ref_prefix_inv", ""), d.get("ref_mode", ""), d.get("default_particular", "")] for d in DepartmentRepository.get_all(True)]
    _write_table_sheet(ws4, ["Record Type", "Code / Firm", "Name / Bank", "Reg / Acc No", "Address / Holder / Inv Pfx", "Phone / Label / Mode", "Email / Particular"], comp_rows + bank_rows + dept_rows, [14, 14, 30, 22, 36, 24, 28])

    # 5. Audit Trail
    ws5 = wb.create_sheet("5_Audit_Trail")
    audits = AuditRepository.get_recent(limit=5000)
    _write_table_sheet(ws5, ["ID", "Timestamp", "User", "Action", "Target", "Details", "SHA-256 Hash"], [
        [a["id"], a["timestamp"], a["username"], a["action"], a.get("target", ""), a.get("details", ""), a["curr_hash"]]
        for a in audits
    ], [8, 22, 14, 24, 24, 42, 66])

    out_path = os.path.join(EXCEL_EXPORTS_DIR, f"FULL_READABLE_MASTER_DATABOOK_{datetime.date.today().strftime('%Y%m%d')}.xlsx")
    wb.save(out_path)
    wb.close()
    return out_path
