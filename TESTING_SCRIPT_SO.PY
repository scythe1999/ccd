import os
import re
import sys
import logging
import warnings
from datetime import datetime
from collections import defaultdict

import pandas as pd
from sqlalchemy import create_engine
from sqlalchemy.engine import Engine
import urllib

# =========================
# LOGGING
# =========================
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
logger = logging.getLogger(__name__)

OK = "✅"
WARN = "⚠️"
ERR = "❌"
INFO = "ℹ️"

warnings.filterwarnings(
    "ignore",
    message="Data Validation extension is not supported and will be removed",
    category=UserWarning,
)

# =========================
# DB CONFIG
# =========================
SQL_SCHEMA = "dbo"
SQL_TABLE = "CCD_SO_collections"
BATCH_SIZE = 1000

# =========================
# SAFETY / LOAD CONFIG
# =========================
DRY_RUN = False
FAIL_ON_FILE_ERROR = True
TRUNCATE_ALL_TO_255 = True

# Dedupe strategy:
# Keep the last row encountered for the same business key.
DEDUP_KEYS = [
    "area",
    "pharmacy",
    "affiliate",
    "sales_charge_invoice",
    "cr_no",
    "date_of_delivery",
]

# =========================
# EXCEL CONFIG
# =========================
HEADER_ROW_INDEX = 2
CLEAN_HEADERS = True

# excel row debug / ordering (not inserted to DB)
EXCEL_ROW_COL = "__excel_row__"
CANONICAL_PATH_COL = "__canonical_source_path__"

# =========================
# FILES CONFIG
# =========================
AREA_CONFIG = {
    "ANTIPOLO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "ANTIPOLO(RIZAL) BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\ANTIPOLO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-ANTIPOLO.xlsx",
        ],
    },
    "BACOLOD": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "BACOLOD",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BACOLOD\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BACOLOD.xlsx",
        ],
    },
    "BAGUIO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "BAGUIO BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BAGUIO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BAGUIO.xlsx",
        ],
    },
    "BATANGAS": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "BATANGAS",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BATANGAS\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BATANGAS.xlsx",
        ],
    },
    "BOGO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "BOGO",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BOGO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BOGO.xlsx",
        ],
    },
    "BOHOL": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "BOHOL(TAGBILARAN)",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BOHOL\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BOHOL.xlsx",
        ],
    },
    "BUKIDNON": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "VALENCIA BUKIDNON BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BUKIDNON\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BUKIDNON.xlsx",
        ],
    },
    "BUTUAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "BUTUAN BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\BUTUAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-BUTUAN.xlsx",
        ],
    },
    "CAGAYAN DE ORO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": ["CAGAYAN DE ORO BRANCH", "CAGAYAN BRANCH"],
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\CAGAYAN DE ORO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-CAGAYAN DE ORO.xlsx",
        ],
    },
    "CAPIZ": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "CAPIZ (ROXAS)",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\CAPIZ\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-CAPIZ.xlsx",
        ],
    },
    "CAVITE": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "CAVITE(IMUZ) BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\CAVITE\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-CAVITE.xlsx",
        ],
    },
    "CEBU": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "CEBU",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\CEBU\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-CEBU.xlsx",
        ],
    },
    "COTABATO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "COTABATO BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\COTABATO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-COTABATO.xlsx",
        ],
    },
    "DAET": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "DAET BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DAET\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-DAET.xlsx",
        ],
    },
    "DAVAO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": ["DAVAO BRANCH", "DIGOS BRANCH"],
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DAVAO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-DAVAO.xlsx",
        ],
    },
    "DAVAO ORIENTAL": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": ["TAGUM CITY", "DAVAO ORIENTAL BRANCH"],
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DAVAO ORIENTAL\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-DAVAO ORIENTAL.xlsx",
        ],
    },
    "DIGOS": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "DIGOS BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DIGOS\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-DIGOS.xlsx",
        ],
    },
    "DUMAGUETE": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "DUMAGUETE",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DUMAGUETE\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-DUMAGUETE.xlsx",
        ],
    },
    "GENSAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "GENSAN BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\GENSAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-GENSAN.xlsx",
        ],
    },
    "ILIGAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "ILIGAN SO",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\ILIGAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-ILIGAN.xlsx",
        ],
    },
    "KABANGKALAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "KABANKALAN BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\KABANKALAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-KABANKALAN.xlsx",
        ],
    },
    "KALIBO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "PANAY ISLAND (KALIBO)",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\KALIBO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-KALIBO.xlsx",
        ],
    },
    "KIDAPAWAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": ["KIDAPAWAN BRANCH", "KIDAPAWAN"],
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\KIDAPAWAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-KIDAPAWAN.xlsx",
        ],
    },
    "KORONADAL": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "KORONADAL BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\KORONADAL\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-KORONADAL.xlsx",
        ],
    },
    "LAGUNA": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "LAGUNA(STA CRUZ) BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\LAGUNA\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-LAGUNA.xlsx",
        ],
    },
    "LEGAZPI": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "LEGAZPI",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\LEGAZPI\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-LEGAZPI.xlsx",
        ],
    },
    "LUCENA": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "LUCENA BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\LUCENA\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-LUCENA.xlsx",
        ],
    },
    "MAKATI": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "MAKATI",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\MAKATI\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-MAKATI.xlsx",
        ],
    },
    "MANILA": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "MANILA BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\MANILA\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-MANILA.xlsx",
        ],
    },
    "NAGA": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "NAGA",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\NAGA\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-NAGA.xlsx",
        ],
    },
    "OLONGAPO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "OLONGAPO",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\OLONGAPO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-OLONGAPO.xlsx",
        ],
    },
    "ORMOC": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "ORMOC CITY, LEYTE",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\ORMOC\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-ORMOC.xlsx",
        ],
    },
    "PALAWAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "PALAWAN (PUERTO PRINCESA)",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PALAWAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-PALAWAN.xlsx",
        ],
    },
    "PAMPANGA": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "PAMPANGA",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PAMPANGA\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-PAMPANGA.xlsx",
        ],
    },
    "QUEZON": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "QUEZON CITY BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\QUEZON\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-QUEZON.xlsx",
        ],
    },
    "SAN CARLOS": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "SAN CARLOS",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\SAN CARLOS\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-SAN CARLOS.xlsx",
        ],
    },
    "SAN JOSE, ANTIQUE": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "SAN JOSE, ANTIQUE",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\SAN JOSE, ANTIQUE\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-ANTIQUE.xlsx",
        ],
    },
    "SORSOGON": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "SORSOGON",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\SORSOGON\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-SORSOGON.xlsx",
        ],
    },
    "SURIGAO DEL SUR": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "SURIGAO DEL SUR",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\SURIGAO DEL SUR\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-SURIGAO.xlsx",
        ],
    },
    "TACLOBAN": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "TACLOBAN CITY",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\TACLOBAN\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-TACLOBAN.xlsx",
        ],
    },
    "TAGUIG": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "TAGUIG BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\TAGUIG\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-TAGUIG.xlsx",
        ],
    },
    "TAGUM": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "TAGUM CITY",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\TAGUM\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-TAGUM.xlsx",
        ],
    },
    "TOLEDO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "TOLEDO",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\TOLEDO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-TOLEDO.xlsx",
        ],
    },
    "TRENTO": {
        "sheet": "CONSOLIDATED REPORT",
        "affiliate_to_remove": "TRENTO, AGUSAN DEL SUR BRANCH",
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\TRENTO\COLLECTION TARGET\COLLECTION TARGET-CONSOLIDATED-TRENTO.xlsx",
        ],
    },
}

# =========================
# DB COLUMNS (TARGET TABLE)
# =========================
DB_COLUMNS = [
    "date_of_delivery",
    "pharmacy",
    "approved_terms",
    "due_date",
    "affiliate",
    "sales_charge_invoice",
    "delivery_amount",
    "cr_no",
    "date_of_collection",
    "cash_amount",
    "collection_date_vs_delivery_date",
    "bank_name",
    "check_number",
    "check_date",
    "on_date_amount",
    "pdc_amount",
    "check_date_vs_delivery_date",
    "variance",
    "for_collection",
    "w_tax",
    "with_bir_form_2307",
    "credit_memo_amount",
    "total_amount",
    "credit_memo_number",
    "scmd_confirmation",
    "encoded",
    "tin_no",
    "registered_name",
    "period_covered",
    "amount_tax_base",
    "tax_withheld",
    "remarks_1",
    "remittance_date_bir_2307",
    "delivery_category",
    "return_to_vendor",
    "debit_memo",
    "listing_fee",
    "netting_report",
    "data_management_fee",
    "marketing_support",
    "employee_charges",
    "bad_debts",
    "pwd_senior_citizen_discount",
    "other_deductions",
    "deductions_for_plotting",
    "withholding_tax_evaluation",
    "bir_form_2307_evaluation",
    "collection_target_breakdown_evaluation",
    "mode_of_payment",
    "deposit_status",
    "deposit_date",
    "remittance_date",
    "remarks_2",
    "area",
    "source_file",
]

# =========================
# HEADER NORMALIZATION + MAPPING
# =========================
def norm_header(h: str) -> str:
    if h is None:
        return ""
    h = str(h).replace("\u00a0", " ")
    h = h.replace('"', "").replace("'", "")
    h = h.strip().upper()
    h = re.sub(r"\s+", " ", h)
    h = h.replace("VS.", "VS")
    return h


HEADER_ALIASES = {
    norm_header("BDNK NAME"): norm_header("BANK NAME"),
    norm_header("BGNK NAME"): norm_header("BANK NAME"),
    norm_header("BANK NAAME"): norm_header("BANK NAME"),
    norm_header("REGISTERRED NAME"): norm_header("REGISTERED NAME"),
    norm_header("REGISTERED NNAME"): norm_header("REGISTERED NAME"),
    norm_header("DATE"): norm_header("DATE OF DELIVERY"),
    norm_header("AMOUNT TAX BDSE"): norm_header("AMOUNT TAX BASE"),
    norm_header("AMOUNT TAX BGSE"): norm_header("AMOUNT TAX BASE"),
    norm_header("EMPLOYEES CHARGES"): norm_header("EMPLOYEE CHARGES"),
    norm_header("BAD DEBT"): norm_header("BAD DEBTS"),
    norm_header("BDD DEBTS"): norm_header("BAD DEBTS"),
    norm_header("BGD DEBT"): norm_header("BAD DEBTS"),
    norm_header("BGD DEBTS"): norm_header("BAD DEBTS"),
    norm_header("DISPLAY ALLOWANCE"): norm_header("EMPLOYEE CHARGES"),
    norm_header("INVOICE MATCHING ADJUSTMENT"): norm_header("BAD DEBTS"),
}

EXCEL_TO_DB = {
    norm_header("DATE OF DELIVERY"): "date_of_delivery",
    norm_header("PHARMACY"): "pharmacy",
    norm_header("APPROVED TERMS"): "approved_terms",
    norm_header("DUE DATE"): "due_date",
    norm_header("AFFILIATE"): "affiliate",
    norm_header("SALES CHARGE INVOICE"): "sales_charge_invoice",
    norm_header("DELIVERY AMOUNT"): "delivery_amount",
    norm_header("CR #"): "cr_no",
    norm_header("DATE OF COLLECTION"): "date_of_collection",
    norm_header("CASH AMOUNT"): "cash_amount",
    norm_header("COLLECTION DATE VS. DELIVERY DATE"): "collection_date_vs_delivery_date",
    norm_header("COLLECTION DATE VS DELIVERY DATE"): "collection_date_vs_delivery_date",
    norm_header("BANK NAME"): "bank_name",
    norm_header("CHECK NUMBER"): "check_number",
    norm_header("CHECK DATE"): "check_date",
    norm_header("ON-DATE AMOUNT"): "on_date_amount",
    norm_header("PDC AMOUNT"): "pdc_amount",
    norm_header("CHECK DATE VS DELIVERY DATE"): "check_date_vs_delivery_date",
    norm_header("VARIANCE"): "variance",
    norm_header("FOR COLLECTION"): "for_collection",
    norm_header("W/TAX"): "w_tax",
    norm_header("WITH BIR FORM 2307"): "with_bir_form_2307",
    norm_header("CREDIT MEMO AMOUNT"): "credit_memo_amount",
    norm_header("TOTAL"): "total_amount",
    norm_header("CREDIT MEMO NUMBER"): "credit_memo_number",
    norm_header("SCMD CONFIRMATION (YES OR NO)"): "scmd_confirmation",
    norm_header("ENCODED (YES OR NO)"): "encoded",
    norm_header("TIN #"): "tin_no",
    norm_header("REGISTERED NAME"): "registered_name",
    norm_header("PERIOD COVERED"): "period_covered",
    norm_header("AMOUNT TAX BASE"): "amount_tax_base",
    norm_header("TAX WITHHELD"): "tax_withheld",
    norm_header("REMARKS"): "remarks_1",
    norm_header("REMITTANCE DATE OF BIR FORM 2307"): "remittance_date_bir_2307",
    norm_header("DELIVERY CATEGORY"): "delivery_category",
    norm_header("RETURN TO VENDOR"): "return_to_vendor",
    norm_header("DEBIT MEMO"): "debit_memo",
    norm_header("LISTING FEE"): "listing_fee",
    norm_header("NETTING REPORT"): "netting_report",
    norm_header("DATA MANAGEMENT FEE"): "data_management_fee",
    norm_header("MARKETING SUPPORT"): "marketing_support",
    norm_header("EMPLOYEE CHARGES"): "employee_charges",
    norm_header("BAD DEBTS"): "bad_debts",
    norm_header("PWD/SENIOR CITIZEN DISCOUNT"): "pwd_senior_citizen_discount",
    norm_header("OTHER DEDUCTIONS"): "other_deductions",
    norm_header("DEDUCTIONS FOR PLOTTING"): "deductions_for_plotting",
    norm_header("WITHHOLDING TAX EVALUATION"): "withholding_tax_evaluation",
    norm_header("BIR FORM 2307  EVALUATION"): "bir_form_2307_evaluation",
    norm_header("BIR FORM 2307 EVALUATION"): "bir_form_2307_evaluation",
    norm_header("COLLECTION TARGET BREAKDOWN EVALUATION"): "collection_target_breakdown_evaluation",
    norm_header("MODE OF PAYMENT"): "mode_of_payment",
    norm_header("DEPOSIT STATUS"): "deposit_status",
    norm_header("DEPOSIT DATE"): "deposit_date",
    norm_header("REMITTANCE DATE"): "remittance_date",
}

# =========================
# DB CONNECTION
# =========================
def _redact_conn_str(conn_str: str) -> str:
    s = re.sub(r"(PWD|PASSWORD)=([^;]+)", r"\1=***", conn_str, flags=re.IGNORECASE)
    s = re.sub(r"(UID)=([^;]+)", r"\1=***", s, flags=re.IGNORECASE)
    return s


def get_db_connection() -> Engine:
    conn_str = os.getenv("DB_CONN_STRING")
    if conn_str:
        logger.info("Connecting to DB using: %s", _redact_conn_str(conn_str))
        return create_engine(f"mssql+pyodbc:///?odbc_connect={urllib.parse.quote_plus(conn_str)}")

    driver = os.getenv("DB_DRIVER")
    server = os.getenv("DB_SERVER")
    database = os.getenv("DB_NAME")
    trusted_str = os.getenv("DB_TRUSTED_CONNECTION")
    uid = os.getenv("DB_UID")
    pwd = os.getenv("DB_PWD")

    missing = [
        name
        for v, name in zip(
            [driver, server, database, trusted_str],
            ["DB_DRIVER", "DB_SERVER", "DB_NAME", "DB_TRUSTED_CONNECTION"],
        )
        if not v
    ]
    if missing:
        raise RuntimeError(f"Missing required environment variables: {', '.join(missing)}")

    trusted = trusted_str.lower() in ("yes", "true", "1")

    parts = [
        f"DRIVER={{{driver}}}",
        f"SERVER={server}",
        f"DATABASE={database}",
    ]

    if trusted:
        parts.append("Trusted_Connection=yes")
    else:
        if not uid or not pwd:
            raise RuntimeError("DB_UID and DB_PWD must be set if DB_TRUSTED_CONNECTION=no")
        parts.append(f"UID={uid}")
        parts.append(f"PWD={pwd}")

    conn_str = ";".join(parts) + ";"
    logger.info("Connecting to DB using: %s", _redact_conn_str(conn_str))
    return create_engine(f"mssql+pyodbc:///?odbc_connect={urllib.parse.quote_plus(conn_str)}")


# =========================
# HELPERS
# =========================
def canonical_path(p: str) -> str:
    return os.path.normcase(os.path.realpath(os.path.abspath(p)))


def _ensure_list(x):
    if x is None:
        return []
    if isinstance(x, (list, tuple, set)):
        return [str(v) for v in x if v]
    return [str(x)]


def normalize_text_value(v):
    if v is None:
        return None
    s = str(v).strip()
    return s.upper() if s else None


def truncate_all_text_columns(df: pd.DataFrame, max_len: int = 255) -> tuple[pd.DataFrame, int]:
    affected = 0
    for col in df.columns:
        if col in (EXCEL_ROW_COL, CANONICAL_PATH_COL):
            continue

        def _trunc(v):
            nonlocal affected
            if v is None:
                return None
            sv = str(v)
            if len(sv) > max_len:
                affected += 1
                return sv[:max_len]
            return sv

        df[col] = df[col].apply(_trunc)

    return df, affected


def df_to_pyodbc_rows(df: pd.DataFrame, cols: list[str]) -> list[list]:
    out = df[cols].copy()
    out = out.where(pd.notna(out), None).astype(object)
    return out.values.tolist()


def normalize_key_like_columns(df: pd.DataFrame) -> pd.DataFrame:
    for k in ["pharmacy", "affiliate", "sales_charge_invoice", "cr_no", "area"]:
        if k in df.columns:
            df[k] = df[k].apply(normalize_text_value)
    return df


def remove_affiliates(df: pd.DataFrame, affiliates_to_remove: list[str]) -> tuple[pd.DataFrame, int]:
    if not affiliates_to_remove or "affiliate" not in df.columns:
        return df, 0

    normalized_remove = {normalize_text_value(x) for x in affiliates_to_remove if x is not None}
    before = len(df)

    aff_series = df["affiliate"].apply(normalize_text_value)
    mask = aff_series.isin(normalized_remove)

    filtered = df.loc[~mask].copy()
    removed = before - len(filtered)
    return filtered, removed


def dedupe_dataframe(df: pd.DataFrame, dedup_keys: list[str]) -> tuple[pd.DataFrame, int]:
    usable_keys = [c for c in dedup_keys if c in df.columns]
    if not usable_keys:
        return df, 0

    before = len(df)
    deduped = df.drop_duplicates(subset=usable_keys, keep="last").copy()
    removed = before - len(deduped)
    return deduped, removed


# =========================
# EXCEL NORMALIZATION
# =========================
def normalize_one_file(path: str, sheet, area: str, file_name: str) -> tuple[pd.DataFrame, dict]:
    df = pd.read_excel(path, sheet_name=sheet, header=HEADER_ROW_INDEX, dtype="string")

    # Excel row number (1-based)
    df[EXCEL_ROW_COL] = df.index + HEADER_ROW_INDEX + 2

    raw_cols = list(df.columns)
    normalized = [norm_header(c) for c in raw_cols] if CLEAN_HEADERS else [str(c) for c in raw_cols]
    aliased = [HEADER_ALIASES.get(c, c) for c in normalized]

    remarks_seen = 0
    rename_map = {}
    unknown_headers = []
    ignored_headers = []
    already_mapped = set()

    for raw_col, canon_excel in zip(raw_cols, aliased):
        if canon_excel == norm_header("REMARKS"):
            remarks_seen += 1
            if remarks_seen == 1:
                rename_map[raw_col] = "remarks_1"
                already_mapped.add("remarks_1")
            elif remarks_seen == 2:
                rename_map[raw_col] = "remarks_2"
                already_mapped.add("remarks_2")
            else:
                ignored_headers.append(raw_col)
            continue

        db_col = EXCEL_TO_DB.get(canon_excel)
        if db_col:
            if db_col in already_mapped:
                ignored_headers.append(raw_col)
            else:
                rename_map[raw_col] = db_col
                already_mapped.add(db_col)
        else:
            unknown_headers.append(raw_col)

    df = df.rename(columns=rename_map)

    for c in DB_COLUMNS:
        if c not in df.columns:
            df[c] = None

    df["area"] = area
    df["source_file"] = file_name
    df[CANONICAL_PATH_COL] = canonical_path(path)

    df = df[DB_COLUMNS + [EXCEL_ROW_COL, CANONICAL_PATH_COL]]
    df = df.where(pd.notna(df), None).astype(object)

    df_db_only = df[DB_COLUMNS]
    df = df.loc[~df_db_only.isna().all(axis=1)].copy()

    meta = {
        "file": path,
        "sheet": sheet,
        "rows_after_blank_removal": len(df),
        "unknown_headers": unknown_headers,
        "ignored_headers": ignored_headers,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
    }
    return df, meta


# =========================
# FILE GATHER
# =========================
def gather_files(area_config):
    """
    Returns list of tuples:
    (area, filepath, sheet, affiliates_to_remove_list)

    Safe behavior:
    - skip missing files
    - skip duplicate references to the exact same canonical file path
    """
    pairs = []
    seen_files = set()

    for area, cfg in area_config.items():
        sheet = cfg.get("sheet", 0)
        affiliates = _ensure_list(cfg.get("affiliate_to_remove", None))

        for f in cfg.get("files", []):
            if not os.path.isfile(f):
                logger.warning("%s File not found: %s", WARN, f)
                continue

            canon = canonical_path(f)
            if canon in seen_files:
                logger.warning("%s Duplicate file reference skipped: %s", WARN, f)
                continue

            seen_files.add(canon)
            pairs.append((area, f, sheet, affiliates))

    return pairs


# =========================
# DB REPLACE (TRANSACTIONAL)
# =========================
def replace_area_data(engine: Engine, area_dfs: dict[str, pd.DataFrame]) -> tuple[int, int]:
    """
    Transaction-safe replace:
    - delete once per area
    - insert final deduped rows
    - rollback all if any error occurs
    """
    total_deleted = 0
    total_inserted = 0

    insert_cols = DB_COLUMNS
    placeholders = ", ".join(["?"] * len(insert_cols))
    cols_sql = ", ".join([f"[{c}]" for c in insert_cols])
    insert_sql = f"INSERT INTO {SQL_SCHEMA}.[{SQL_TABLE}] ({cols_sql}) VALUES ({placeholders})"

    dbapi_conn = engine.raw_connection()
    try:
        cur = dbapi_conn.cursor()
        cur.fast_executemany = True

        for area, df in area_dfs.items():
            delete_sql = f"DELETE FROM {SQL_SCHEMA}.[{SQL_TABLE}] WHERE [area] = ?"
            cur.execute(delete_sql, (area,))
            deleted = cur.rowcount if cur.rowcount is not None else 0
            total_deleted += int(deleted)

            rows = df_to_pyodbc_rows(df, insert_cols)

            for i in range(0, len(rows), BATCH_SIZE):
                batch = rows[i : i + BATCH_SIZE]
                cur.executemany(insert_sql, batch)
                total_inserted += len(batch)

        dbapi_conn.commit()
        return total_deleted, total_inserted

    except Exception:
        dbapi_conn.rollback()
        raise
    finally:
        dbapi_conn.close()


# =========================
# LOG EXPORT
# =========================
def export_csv_log(rows: list[dict], prefix: str):
    if not rows:
        return None
    out_dir = "./logs"
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, f"{prefix}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv")
    pd.DataFrame(rows).to_csv(out, index=False, encoding="utf-8-sig")
    return out


# =========================
# MAIN
# =========================
def main():
    pairs = gather_files(AREA_CONFIG)
    if not pairs:
        logger.error("%s No Excel files found. Check AREA_CONFIG.", ERR)
        sys.exit(1)

    logger.info("%s Found %d Excel files.", INFO, len(pairs))
    logger.info("%s Header row index: %d (3rd row)", INFO, HEADER_ROW_INDEX)
    logger.info("%s Batch size: %d", INFO, BATCH_SIZE)
    logger.info("%s DRY_RUN: %s", INFO, DRY_RUN)
    logger.info("%s FAIL_ON_FILE_ERROR: %s", INFO, FAIL_ON_FILE_ERROR)
    logger.info("%s FLOW: READ/VALIDATE ALL -> MERGE/DEDUPE -> DELETE ONCE PER AREA -> INSERT IN ONE TRANSACTION", INFO)

    unknown_headers_log = []
    file_errors_log = []
    per_file_summary = []
    duplicate_summary = []

    total_cells_truncated_255 = 0
    total_rows_after_file_cleaning = 0
    total_affiliates_removed = 0
    total_duplicates_removed = 0

    grouped = defaultdict(list)

    # -------------------------
    # 1) READ / VALIDATE ALL FILES FIRST
    # -------------------------
    for idx, (area, path, sheet, affiliates_to_remove) in enumerate(pairs, 1):
        file_name = os.path.basename(path)

        try:
            df, meta = normalize_one_file(path, sheet, area, file_name)

            if meta["unknown_headers"]:
                unknown_headers_log.append(
                    {
                        "timestamp": meta["timestamp"],
                        "area": area,
                        "sheet": meta["sheet"],
                        "file": meta["file"],
                        "unknown_headers": "; ".join(map(str, meta["unknown_headers"])),
                    }
                )

            if meta["ignored_headers"]:
                logger.warning(
                    "%s [%d/%d] Ignored duplicate-mapped headers: %s | %s | %s",
                    WARN,
                    idx,
                    len(pairs),
                    area,
                    file_name,
                    "; ".join(map(str, meta["ignored_headers"])),
                )

            if len(df) == 0:
                logger.warning("%s [%d/%d] SKIP (no rows): %s | %s", WARN, idx, len(pairs), area, file_name)
                continue

            df = normalize_key_like_columns(df)

            df, removed_aff = remove_affiliates(df, affiliates_to_remove)
            total_affiliates_removed += removed_aff

            df, removed_dupes_in_file = dedupe_dataframe(df, DEDUP_KEYS)
            total_duplicates_removed += removed_dupes_in_file

            if TRUNCATE_ALL_TO_255:
                df, affected = truncate_all_text_columns(df, max_len=255)
                total_cells_truncated_255 += affected

            if len(df) == 0:
                logger.warning(
                    "%s [%d/%d] SKIP after filtering/deduping: %s | %s",
                    WARN, idx, len(pairs), area, file_name
                )
                continue

            grouped[area].append(df)
            total_rows_after_file_cleaning += len(df)

            per_file_summary.append(
                {
                    "area": area,
                    "file": file_name,
                    "path": path,
                    "rows_after_blank_removal": meta["rows_after_blank_removal"],
                    "affiliates_removed": removed_aff,
                    "duplicates_removed_in_file": removed_dupes_in_file,
                    "rows_ready": len(df),
                }
            )

            logger.info(
                "%s [%d/%d] Prepared: %s | %s | rows=%d | aff_removed=%d | dupes_removed=%d",
                OK, idx, len(pairs), area, file_name, len(df), removed_aff, removed_dupes_in_file
            )

        except Exception as e:
            file_errors_log.append(
                {
                    "timestamp": datetime.now().isoformat(timespec="seconds"),
                    "area": area,
                    "file": path,
                    "error": str(e),
                }
            )
            logger.error("%s [%d/%d] ERROR: %s | %s : %s", ERR, idx, len(pairs), area, path, e)

            if FAIL_ON_FILE_ERROR:
                export_csv_log(file_errors_log, "file_errors")
                logger.error("%s Stopping because FAIL_ON_FILE_ERROR=True. No DB changes were made.", ERR)
                sys.exit(1)

    if file_errors_log and not FAIL_ON_FILE_ERROR:
        out = export_csv_log(file_errors_log, "file_errors")
        if out:
            logger.warning("%s File errors logged to: %s", WARN, out)

    if not grouped:
        logger.warning("%s No valid rows to process. No DB changes made.", WARN)
        sys.exit(0)

    # -------------------------
    # 2) MERGE + DEDUPE PER AREA
    # -------------------------
    final_area_data = {}
    areas_to_replace = []

    for area, frames in grouped.items():
        combined = pd.concat(frames, ignore_index=True)

        before = len(combined)
        combined, removed_dupes_across_files = dedupe_dataframe(combined, DEDUP_KEYS)
        after = len(combined)

        total_duplicates_removed += removed_dupes_across_files

        # Remove helper columns not meant for DB insert
        combined = combined.drop(columns=[c for c in [EXCEL_ROW_COL, CANONICAL_PATH_COL] if c in combined.columns])

        # Final safety: ensure exact DB column order only
        for c in DB_COLUMNS:
            if c not in combined.columns:
                combined[c] = None
        combined = combined[DB_COLUMNS]

        if len(combined) == 0:
            logger.warning("%s Area became empty after merge/dedupe: %s", WARN, area)
            continue

        final_area_data[area] = combined
        areas_to_replace.append(area)

        duplicate_summary.append(
            {
                "area": area,
                "rows_before_area_dedupe": before,
                "duplicates_removed_across_files": removed_dupes_across_files,
                "rows_final": after,
            }
        )

        logger.info(
            "%s Area prepared: %s | before=%d | dupes_removed_across_files=%d | final=%d",
            OK, area, before, removed_dupes_across_files, after
        )

    if not final_area_data:
        logger.warning("%s No final area data to insert. No DB changes made.", WARN)
        sys.exit(0)

    # -------------------------
    # 3) SUMMARY BEFORE DB WRITE
    # -------------------------
    logger.info("%s Areas to replace: %s", INFO, ", ".join(sorted(areas_to_replace)))
    logger.info("%s Total rows after file cleaning: %d", INFO, total_rows_after_file_cleaning)
    logger.info("%s Total affiliates removed: %d", INFO, total_affiliates_removed)
    logger.info("%s Total duplicates removed: %d", INFO, total_duplicates_removed)
    logger.info("%s Total cells truncated to 255: %d", INFO, total_cells_truncated_255)

    if unknown_headers_log:
        out = export_csv_log(unknown_headers_log, "unknown_headers")
        logger.warning("%s Unknown headers logged to: %s", WARN, out)
    else:
        logger.info("%s No unknown headers found.", OK)

    if per_file_summary:
        out = export_csv_log(per_file_summary, "per_file_summary")
        logger.info("%s Per-file summary logged to: %s", INFO, out)

    if duplicate_summary:
        out = export_csv_log(duplicate_summary, "duplicate_summary")
        logger.info("%s Duplicate summary logged to: %s", INFO, out)

    if DRY_RUN:
        logger.warning("%s DRY_RUN=True, so no DELETE/INSERT was executed.", WARN)
        sys.exit(0)

    # -------------------------
    # 4) DB REPLACE IN ONE TRANSACTION
    # -------------------------
    engine = get_db_connection()
    try:
        total_deleted, total_inserted = replace_area_data(engine, final_area_data)

        logger.info("%s DONE. Total deleted rows: %d", OK, total_deleted)
        logger.info("%s DONE. Total inserted rows: %d", OK, total_inserted)
        logger.info("%s DONE. Total cells truncated to 255: %d", OK, total_cells_truncated_255)

    except Exception as e:
        logger.error("%s DB transaction failed. All changes rolled back. Error: %s", ERR, e)
        sys.exit(1)
    finally:
        engine.dispose()


if __name__ == "__main__":
    main()