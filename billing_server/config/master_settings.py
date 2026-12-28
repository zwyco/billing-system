"""
master_settings.py — Master Business Configuration, Entities & Clock Guardian
Defines firm entities (CO1, CO2, CO3), department categories, bank accounts,
and the resilient server clock guardian.
"""
import datetime
from typing import Dict, Any, Optional

DEFAULT_COMPANIES = {
    "CO1": {
        "code": "CO1",
        "name": "SAMPLE COMPANY 1 SDN BHD",
        "reg_no": "(202001000001)",
        "address": "No. 1, Jalan Sample 1, Taman Pusat, 50000 Kuala Lumpur",
        "phone": "03-1000 0001",
        "email": "billing@samplecompany1.example",
    },
    "CO2": {
        "code": "CO2",
        "name": "SAMPLE COMPANY 2 & CO",
        "reg_no": "(AF 0002)",
        "address": "No. 2, Jalan Sample 2, Taman Pusat, 50000 Kuala Lumpur",
        "phone": "03-1000 0002",
        "email": "audit@samplecompany2.example",
    },
    "CO3": {
        "code": "CO3",
        "name": "SAMPLE COMPANY 3 SDN BHD",
        "reg_no": "(202001000003)",
        "address": "No. 3, Jalan Sample 3, Taman Pusat, 50000 Kuala Lumpur",
        "phone": "03-1000 0003",
        "email": "corp@samplecompany3.example",
    },
}

DEFAULT_SERVICES = {
    "AR": {
        "code": "AR",
        "name": "Annual Return & Secretarial",
        "firm_code": "CO1",
        "file_hint": "AR.xlsx",
        "prefixes": ["AR-", "ARCN-", "ARC-"],
        "ref_mode": "YYYYMM_2",
        "default_particular": "ANNUAL RETURN",
        "auto_year": True,
    },
    "AFS": {
        "code": "AFS",
        "name": "Financial Statement",
        "firm_code": "CO1",
        "file_hint": "AFS.xlsx",
        "prefixes": ["AFS-", "AFSCN-", "AFSC-"],
        "ref_mode": "PURE_8",
        "default_particular": "FINANCIAL STATEMENT",
        "auto_year": False,
    },
    "BE": {
        "code": "BE",
        "name": "Borang E",
        "firm_code": "CO1",
        "file_hint": "BORANG_E.xlsx",
        "prefixes": ["BE-", "BECN-", "BEC-"],
        "ref_mode": "YYYYMM_2",
        "default_particular": "BORANG E",
        "auto_year": True,
    },
    "ML1": {
        "code": "ML1",
        "name": "Money Lending (Cat 1)",
        "firm_code": "CO1",
        "file_hint": "ML1.xlsx",
        "prefixes": ["ML1-", "ML1CN-", "ML1C-"],
        "ref_mode": "YYYYMM_2",
        "default_particular": "MONEY LENDING FEE (1)",
        "auto_year": False,
    },
    "ML2": {
        "code": "ML2",
        "name": "Money Lending (Cat 2)",
        "firm_code": "CO1",
        "file_hint": "ML2.xlsx",
        "prefixes": ["ML2-", "ML2CN-", "ML2C-"],
        "ref_mode": "YYYYMM_2",
        "default_particular": "MONEY LENDING FEE (2)",
        "auto_year": False,
    },
    "ML3": {
        "code": "ML3",
        "name": "Money Lending (Cat 3)",
        "firm_code": "CO1",
        "file_hint": "ML3.xlsx",
        "prefixes": ["ML3-", "ML3CN-", "ML3C-"],
        "ref_mode": "YYYYMM_2",
        "default_particular": "MONEY LENDING FEE (3)",
        "auto_year": False,
    },
    "AUD": {
        "code": "AUD",
        "name": "Audit Services",
        "firm_code": "CO2",
        "file_hint": "AUDIT.xlsx",
        "prefixes": ["AUD-", "AUDCN-", "AUDC-"],
        "ref_mode": "PURE_8",
        "default_particular": "AUDIT FEE",
        "auto_year": False,
    },
    "ACC": {
        "code": "ACC",
        "name": "Accounting Services",
        "firm_code": "CO2",
        "file_hint": "ACCT.xlsx",
        "prefixes": ["ACC-", "ACCCN-", "ACCC-"],
        "ref_mode": "YYYYMM_2",
        "default_particular": "ACCOUNTING FEE",
        "auto_year": False,
    },
    "TAX": {
        "code": "TAX",
        "name": "Taxation Services",
        "firm_code": "CO2",
        "file_hint": "TAX.xlsx",
        "prefixes": ["TAX-", "TAXCN-", "TAXC-"],
        "ref_mode": "PURE_8",
        "default_particular": "TAX SERVICE FEE",
        "auto_year": False,
    },
}

DEFAULT_BANKS = [
    {"firm_code": "CO1", "bank_name": "SAMPLE BANK A BERHAD", "account_no": "8810492731", "label": "CO1 - BANK A 8810492731"},
    {"firm_code": "CO1", "bank_name": "SAMPLE BANK B BERHAD", "account_no": "5592837410", "label": "CO1 - BANK B 5592837410"},
    {"firm_code": "CO2", "bank_name": "SAMPLE BANK B BERHAD", "account_no": "5548291036", "label": "CO2 - BANK B 5548291036"},
    {"firm_code": "CO2", "bank_name": "SAMPLE BANK C BERHAD", "account_no": "2273918465", "label": "CO2 - BANK C 2273918465"},
    {"firm_code": "CO3", "bank_name": "SAMPLE BANK A BERHAD", "account_no": "8839104726", "label": "CO3 - BANK A 8839104726"},
    {"firm_code": "ALL", "bank_name": "CASH IN HAND", "account_no": "-", "label": "CASH"},
    {"firm_code": "ALL", "bank_name": "CHEQUE DEPOSIT", "account_no": "-", "label": "CHEQUE"},
]

# Statement default parameters
STATEMENT_FONT = "Times New Roman"
STATEMENT_BODY_SIZE = 10
STATEMENT_CURRENCY = "RM"
AGING_DAYS = (30, 60, 90)

class ClockGuardian:
    """
    Clock Guardian guarantees the authoritative date and fiscal year.
    Prevents old office PC hardware CMOS battery failures from producing incorrect
    invoice dates or numbering. If accounting_year_override is set, it overrides
    the year for all billing numbering calculations.
    """
    _override_year: Optional[int] = None

    @classmethod
    def set_accounting_year_override(cls, year: Optional[int]):
        cls._override_year = int(year) if year else None

    @classmethod
    def get_accounting_year_override(cls) -> Optional[int]:
        return cls._override_year

    @classmethod
    def get_server_date(cls) -> datetime.date:
        """Returns the server's current date."""
        return datetime.date.today()

    @classmethod
    def get_effective_year(cls) -> int:
        """Returns the effective billing year (override year if set, otherwise server date year)."""
        if cls._override_year:
            return cls._override_year
        return datetime.date.today().year

    @classmethod
    def get_effective_ym(cls, entry_date: Optional[datetime.date] = None) -> str:
        """Returns YYYYMM string respecting any active year override."""
        d = entry_date or cls.get_server_date()
        year = cls._override_year if cls._override_year else d.year
        return f"{year:04d}{d.month:02d}"
