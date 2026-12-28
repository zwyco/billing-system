"""
fifo_aging.py — Enterprise FIFO Aging & Debt Allocation Engine
Implements strict two-pass allocation:
  Pass 1: Explicit invoice reference matching (Ref No in description/payment).
  Pass 2: FIFO (First-In, First-Out) matching of remaining credits to oldest open debits.
Categorizes open balances into 0-30, 31-60, 61-90, and >90 days aging brackets.
"""
import datetime
from typing import List, Dict, Any, Tuple

def parse_date(d_val) -> datetime.date:
    if isinstance(d_val, datetime.date):
        return d_val
    if isinstance(d_val, str):
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d"):
            try:
                return datetime.datetime.strptime(d_val.strip(), fmt).date()
            except Exception:
                pass
    return datetime.date.today()

def calculate_fifo_aging(transactions: List[Dict[str, Any]], as_at_date: datetime.date) -> Dict[str, Any]:
    """
    Computes FIFO aging for a set of client ledger transactions.
    Returns:
      {
         "open_invoices": [...],
         "buckets": {
             "current": float,  # 0-30 days
             "days_30": float,  # 31-60 days
             "days_60": float,  # 61-90 days
             "days_90": float,  # >90 days
             "total": float
         },
         "on_account_credit": float,
         "total_dr": float,
         "total_cr": float,
         "net_balance": float
      }
    """
    as_at = parse_date(as_at_date)
    
    # Filter transactions up to as_at_date
    valid_txs = []
    total_dr = 0.0
    total_cr = 0.0

    for tx in transactions:
        t_date = parse_date(tx["tx_date"])
        if t_date <= as_at:
            dr = float(tx.get("dr") or 0.0)
            cr = float(tx.get("cr") or 0.0)
            total_dr += dr
            total_cr += cr
            valid_txs.append({
                **tx,
                "_parsed_date": t_date,
                "_dr": dr,
                "_cr": cr,
                "_open_amount": dr,  # for debits
                "_unallocated_credit": cr  # for credits
            })

    # Separate Debits (Invoices) and Credits (Payments / Credit Notes)
    debits = [t for t in valid_txs if t["_dr"] > 0]
    credits = [t for t in valid_txs if t["_cr"] > 0]

    # Sort debits by date ascending
    debits.sort(key=lambda x: (x["_parsed_date"], x["ref_no"], x["id"]))

    # Pass 1: Explicit invoice matching
    for cr in credits:
        if cr["_unallocated_credit"] <= 0.001:
            continue
        cr_text = f"{cr.get('ref_no', '')} {cr.get('particular', '')} {cr.get('remark', '')}".upper()
        for dr in debits:
            if dr["_open_amount"] <= 0.001:
                continue
            dr_ref = str(dr.get("ref_no") or "").strip().upper()
            if dr_ref and dr_ref in cr_text:
                settle = min(dr["_open_amount"], cr["_unallocated_credit"])
                dr["_open_amount"] -= settle
                cr["_unallocated_credit"] -= settle
                if cr["_unallocated_credit"] <= 0.001:
                    break

    # Pass 2: FIFO matching of remaining credits to oldest open debits
    for cr in credits:
        if cr["_unallocated_credit"] <= 0.001:
            continue
        for dr in debits:
            if dr["_open_amount"] <= 0.001:
                continue
            settle = min(dr["_open_amount"], cr["_unallocated_credit"])
            dr["_open_amount"] -= settle
            cr["_unallocated_credit"] -= settle
            if cr["_unallocated_credit"] <= 0.001:
                break

    # Calculate unallocated advance credit
    total_unallocated_credit = sum(c["_unallocated_credit"] for c in credits)

    # Compute Aging Buckets for open invoices
    buckets = {
        "current": 0.0,  # 0 - 30 days
        "days_30": 0.0,  # 31 - 60 days
        "days_60": 0.0,  # 61 - 90 days
        "days_90": 0.0,  # > 90 days
        "total": 0.0,
    }

    open_invoices = []
    for dr in debits:
        if dr["_open_amount"] > 0.001:
            age_days = (as_at - dr["_parsed_date"]).days
            open_bal = round(dr["_open_amount"], 2)
            open_invoices.append({
                "id": dr["id"],
                "date": dr["tx_date"],
                "ref_no": dr["ref_no"],
                "firm_code": dr["firm_code"],
                "service_code": dr["service_code"],
                "particular": dr["particular"],
                "original_amount": dr["_dr"],
                "open_balance": open_bal,
                "age_days": age_days,
            })
            if age_days <= 30:
                buckets["current"] += open_bal
            elif age_days <= 60:
                buckets["days_30"] += open_bal
            elif age_days <= 90:
                buckets["days_60"] += open_bal
            else:
                buckets["days_90"] += open_bal

    buckets["total"] = round(sum([buckets["current"], buckets["days_30"], buckets["days_60"], buckets["days_90"]]), 2)
    net_bal = round(total_dr - total_cr, 2)

    return {
        "open_invoices": open_invoices,
        "buckets": {k: round(v, 2) for k, v in buckets.items()},
        "on_account_credit": round(total_unallocated_credit, 2),
        "total_dr": round(total_dr, 2),
        "total_cr": round(total_cr, 2),
        "net_balance": net_bal,
    }
