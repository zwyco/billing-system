"""
fifo_aging.py — Enterprise FIFO Aging & Debt Allocation Engine
Implements strict per-firm two-pass accounting allocation using exact Decimal arithmetic:
  - Transactions are strictly partitioned by firm_code so payments for Company 1
    never settle invoices belonging to Company 2.
  - Pass 1: Explicit invoice reference matching using word-boundary regex on
    particular + remark only (excluding credit ref_no).
  - Pass 2: FIFO (First-In, First-Out) matching of remaining credits to oldest open
    debits within the same firm_code.
  - Categorizes open balances (>= RM 0.01) into 0-30, 31-60, 61-90, and >90 days buckets.
"""
import re
import datetime
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from typing import List, Dict, Any

PENNY = Decimal("0.01")
ZERO = Decimal("0.00")


def _to_dec(val: Any) -> Decimal:
    if val is None or val == "":
        return ZERO
    if isinstance(val, Decimal):
        return val.quantize(PENNY, rounding=ROUND_HALF_UP)
    try:
        return Decimal(str(val)).quantize(PENNY, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError, TypeError) as exc:
        raise ValueError(f"Invalid monetary amount: {val!r}") from exc


def _dec_to_float(val: Decimal) -> float:
    return float(val.quantize(PENNY, rounding=ROUND_HALF_UP))


def parse_date(d_val: Any) -> datetime.date:
    """Strictly parses a date or datetime into datetime.date; raises ValueError on invalid input."""
    if isinstance(d_val, datetime.datetime):
        return d_val.date()
    if isinstance(d_val, datetime.date):
        return d_val
    if isinstance(d_val, str):
        s = d_val.strip()
        if not s:
            raise ValueError("Date string cannot be empty.")
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                pass
        raise ValueError(f"Invalid date format: {d_val!r}")
    raise ValueError(f"Invalid date value: {d_val!r}")


def _allocate_single_firm(firm_txs: List[Dict[str, Any]], as_at: datetime.date) -> Dict[str, Any]:
    total_dr = ZERO
    total_cr = ZERO
    debits: List[Dict[str, Any]] = []
    credits: List[Dict[str, Any]] = []

    for tx in firm_txs:
        dr = _to_dec(tx.get("dr"))
        cr = _to_dec(tx.get("cr"))
        total_dr += dr
        total_cr += cr
        item = {
            **tx,
            "_dr": dr,
            "_cr": cr,
            "_open_amount": dr,
            "_unallocated_credit": cr,
        }
        if dr >= PENNY:
            debits.append(item)
        if cr >= PENNY:
            credits.append(item)

    debits.sort(key=lambda x: (x["_parsed_date"], str(x.get("ref_no") or ""), int(x.get("id") or 0)))
    credits.sort(key=lambda x: (x["_parsed_date"], str(x.get("ref_no") or ""), int(x.get("id") or 0)))

    # Pass 1: Explicit invoice reference matching on particular + remark ONLY (word-boundary regex)
    for cr in credits:
        if cr["_unallocated_credit"] < PENNY:
            continue
        cr_text = f"{cr.get('particular') or ''} {cr.get('remark') or ''}".upper()
        if not cr_text.strip():
            continue
        for dr in debits:
            if dr["_open_amount"] < PENNY:
                continue
            dr_ref = str(dr.get("ref_no") or "").strip().upper()
            if not dr_ref:
                continue
            pattern = rf"(?<![A-Z0-9-]){re.escape(dr_ref)}(?![A-Z0-9-])"
            if re.search(pattern, cr_text):
                settle = min(dr["_open_amount"], cr["_unallocated_credit"])
                dr["_open_amount"] = (dr["_open_amount"] - settle).quantize(PENNY, rounding=ROUND_HALF_UP)
                cr["_unallocated_credit"] = (cr["_unallocated_credit"] - settle).quantize(PENNY, rounding=ROUND_HALF_UP)
                if cr["_unallocated_credit"] < PENNY:
                    break

    # Pass 2: FIFO matching of remaining credits to oldest open debits (same firm only)
    for cr in credits:
        if cr["_unallocated_credit"] < PENNY:
            continue
        for dr in debits:
            if dr["_open_amount"] < PENNY:
                continue
            settle = min(dr["_open_amount"], cr["_unallocated_credit"])
            dr["_open_amount"] = (dr["_open_amount"] - settle).quantize(PENNY, rounding=ROUND_HALF_UP)
            cr["_unallocated_credit"] = (cr["_unallocated_credit"] - settle).quantize(PENNY, rounding=ROUND_HALF_UP)
            if cr["_unallocated_credit"] < PENNY:
                break

    on_account_credit = sum(
        (c["_unallocated_credit"] for c in credits if c["_unallocated_credit"] >= PENNY),
        ZERO,
    ).quantize(PENNY, rounding=ROUND_HALF_UP)

    buckets_dec = {
        "current": ZERO,
        "days_30": ZERO,
        "days_60": ZERO,
        "days_90": ZERO,
        "total": ZERO,
    }

    open_invoices: List[Dict[str, Any]] = []
    for dr in debits:
        if dr["_open_amount"] >= PENNY:
            age_days = (as_at - dr["_parsed_date"]).days
            open_bal = dr["_open_amount"].quantize(PENNY, rounding=ROUND_HALF_UP)
            open_invoices.append({
                "id": dr.get("id", 0),
                "date": dr["_parsed_date"].strftime("%Y-%m-%d"),
                "ref_no": dr.get("ref_no", ""),
                "firm_code": str(dr.get("firm_code") or "").strip().upper(),
                "service_code": dr.get("service_code", ""),
                "particular": dr.get("particular", ""),
                "original_amount": _dec_to_float(dr["_dr"]),
                "open_balance": _dec_to_float(open_bal),
                "age_days": age_days,
            })
            if age_days <= 30:
                buckets_dec["current"] += open_bal
            elif age_days <= 60:
                buckets_dec["days_30"] += open_bal
            elif age_days <= 90:
                buckets_dec["days_60"] += open_bal
            else:
                buckets_dec["days_90"] += open_bal

    buckets_dec["total"] = (
        buckets_dec["current"]
        + buckets_dec["days_30"]
        + buckets_dec["days_60"]
        + buckets_dec["days_90"]
    ).quantize(PENNY, rounding=ROUND_HALF_UP)
    net_balance = (total_dr - total_cr).quantize(PENNY, rounding=ROUND_HALF_UP)

    return {
        "open_invoices": open_invoices,
        "buckets_dec": buckets_dec,
        "on_account_credit_dec": on_account_credit,
        "total_dr_dec": total_dr.quantize(PENNY, rounding=ROUND_HALF_UP),
        "total_cr_dec": total_cr.quantize(PENNY, rounding=ROUND_HALF_UP),
        "net_balance_dec": net_balance,
    }


def calculate_fifo_aging(transactions: List[Dict[str, Any]], as_at_date: Any) -> Dict[str, Any]:
    """
    Computes per-firm FIFO aging for a set of client ledger transactions and aggregates totals.
    Returns:
      {
         "open_invoices": [...],
         "buckets": {"current", "days_30", "days_60", "days_90", "total"},
         "on_account_credit": float,
         "total_dr": float,
         "total_cr": float,
         "net_balance": float,
         "by_firm": {
             "<FIRM_CODE>": {
                 "open_invoices": [...],
                 "buckets": {...},
                 "on_account_credit": float,
                 "total_dr": float,
                 "total_cr": float,
                 "net_balance": float
             }
         }
      }
    """
    as_at = parse_date(as_at_date)

    by_firm_txs: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for tx in transactions:
        t_date = parse_date(tx["tx_date"])
        if t_date <= as_at:
            firm_key = str(tx.get("firm_code") or "").strip().upper()
            by_firm_txs[firm_key].append({**tx, "_parsed_date": t_date})

    grand_buckets = {
        "current": ZERO,
        "days_30": ZERO,
        "days_60": ZERO,
        "days_90": ZERO,
        "total": ZERO,
    }
    grand_on_account = ZERO
    grand_dr = ZERO
    grand_cr = ZERO
    all_open_invoices: List[Dict[str, Any]] = []
    by_firm: Dict[str, Dict[str, Any]] = {}

    for firm_key in sorted(by_firm_txs.keys()):
        res = _allocate_single_firm(by_firm_txs[firm_key], as_at)
        all_open_invoices.extend(res["open_invoices"])
        for bk in grand_buckets:
            grand_buckets[bk] += res["buckets_dec"][bk]
        grand_on_account += res["on_account_credit_dec"]
        grand_dr += res["total_dr_dec"]
        grand_cr += res["total_cr_dec"]

        by_firm[firm_key] = {
            "open_invoices": res["open_invoices"],
            "buckets": {k: _dec_to_float(v) for k, v in res["buckets_dec"].items()},
            "on_account_credit": _dec_to_float(res["on_account_credit_dec"]),
            "total_dr": _dec_to_float(res["total_dr_dec"]),
            "total_cr": _dec_to_float(res["total_cr_dec"]),
            "net_balance": _dec_to_float(res["net_balance_dec"]),
        }

    all_open_invoices.sort(key=lambda inv: (inv["date"], inv["ref_no"], int(inv.get("id") or 0)))
    grand_net = (grand_dr - grand_cr).quantize(PENNY, rounding=ROUND_HALF_UP)

    return {
        "open_invoices": all_open_invoices,
        "buckets": {k: _dec_to_float(v) for k, v in grand_buckets.items()},
        "on_account_credit": _dec_to_float(grand_on_account),
        "total_dr": _dec_to_float(grand_dr),
        "total_cr": _dec_to_float(grand_cr),
        "net_balance": _dec_to_float(grand_net),
        "by_firm": by_firm,
    }
