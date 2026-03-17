import os
import re
import sys
import logging
import warnings
from datetime import datetime

import pandas as pd
import pyodbc
from sqlalchemy import create_engine
from sqlalchemy.engine import Engine
import urllib.parse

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
SQL_TABLE = "CCD_premium_collections_2020-2024"
BATCH_SIZE = 1000

# =========================
# EXCEL CONFIG (SINGLE FILE)
# =========================
FILE_PATH = r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\PREMIUM ACCOUNTS-DASHBOARD.v2-2020-2024.xlsx"
SHEET_NAME = "data source"  # exact name as you said (case-insensitive handled below)

MAX_HEADER_SCAN_ROWS = 40
EXCEL_ROW_COL = "__excel_row__"
TRUNCATE_ALL_TO_255 = False

# =========================
# TARGET TABLE COLUMNS (BASED SA HEADERS)
# =========================
DB_COLUMNS = [
    "area",
    "customer_type",
    "trade_representative",
    "ass_asm",
    "year",
    "quarter",
    "month",
    "date_of_delivery",
    "sales_charge_invoice",
    "pharmacy",
    "delivery_amount",
    "cr_no",
    "date_of_collection",
    "amount_paid",
    "bank_name",
    "check_number",
    "check_date",
    "date_deposited",
    "date_remitted",
    "payment_type",
    "variance",
    "wtax",
    "after_tax",
    "remarks",
    "tin_no",
    "registered_name",
    "period_covered",
    "amount_tax_base",
    "tax_withheld",
    "remarks_for_ewt",
    "for_collection",
    "no_bir_form_2307",
    "with_bir_form",
    "rtv",
    "debit_memo",
    "less_others",
    "credit_term",
    "due_date",
    "days_overdue",
    "date_today",
    "receipt_status_due_or_undue",
    "overdue_balance",
    "aging_status",
    "date_deposited2",
    "date_remitted2",
    "source_file",
]

# =========================
# HEADER NORMALIZATION + MAPPING
# =========================
def norm_header(h: str) -> str:
    if h is None:
        return ""
    s = str(h).replace("\u00a0", " ")
    s = s.replace('"', "").replace("'", "").strip()
    s = re.sub(r"\.\d+$", "", s)  # pandas dup cols like REMARKS.1
    s = s.upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s

HEADER_ALIASES = {
    norm_header("CR #"): norm_header("CR #"),
    norm_header("CR#"): norm_header("CR #"),
    norm_header("TIN NO."): norm_header("TIN NO."),
    norm_header("TIN NO"): norm_header("TIN NO."),
    norm_header("RECEIPT STATUS-DUE OR UNDUE"): norm_header("RECEIPT STATUS-DUE OR UNDUE"),
    norm_header("RECEIPT STATUS - DUE OR UNDUE"): norm_header("RECEIPT STATUS-DUE OR UNDUE"),
    norm_header("LESS: OTHERS"): norm_header("LESS: OTHERS"),
    norm_header("LESS OTHERS"): norm_header("LESS: OTHERS"),
    norm_header("AMOUNT  PAID"): norm_header("AMOUNT PAID"),
    norm_header("DELIVERY AMOUNT"): norm_header("DELIVERY AMOUNT"),
    norm_header(" DATE OF DELIVERY "): norm_header("DATE OF DELIVERY"),
    norm_header(" DATE OF COLLECTION "): norm_header("DATE OF COLLECTION"),
}

EXCEL_TO_DB = {
    norm_header("AREA"): "area",
    norm_header("CUSTOMER TYPE"): "customer_type",
    norm_header("TRADE REPRESENTATIVE"): "trade_representative",
    norm_header("ASS/ASM"): "ass_asm",
    norm_header("YEAR"): "year",
    norm_header("QUARTER"): "quarter",
    norm_header("MONTH"): "month",
    norm_header("DATE OF DELIVERY"): "date_of_delivery",
    norm_header("SALES CHARGE INVOICE"): "sales_charge_invoice",
    norm_header("PHARMACY"): "pharmacy",
    norm_header("DELIVERY AMOUNT"): "delivery_amount",
    norm_header("CR #"): "cr_no",
    norm_header("DATE OF COLLECTION"): "date_of_collection",
    norm_header("AMOUNT PAID"): "amount_paid",
    norm_header("BANK NAME"): "bank_name",
    norm_header("CHECK NUMBER"): "check_number",
    norm_header("CHECK DATE"): "check_date",
    norm_header("DATE DEPOSITED"): "date_deposited",
    norm_header("DATE REMITTED"): "date_remitted",
    norm_header("PAYMENT TYPE"): "payment_type",
    norm_header("VARIANCE"): "variance",
    norm_header("WTAX"): "wtax",
    norm_header("AFTER TAX"): "after_tax",
    norm_header("REMARKS"): "remarks",
    norm_header("TIN NO."): "tin_no",
    norm_header("REGISTERED NAME"): "registered_name",
    norm_header("PERIOD COVERED"): "period_covered",
    norm_header("AMOUNT TAX BASE"): "amount_tax_base",
    norm_header("TAX WITHHELD"): "tax_withheld",
    norm_header("REMARKS FOR EWT"): "remarks_for_ewt",
    norm_header("FOR COLLECTION"): "for_collection",
    norm_header("NO BIR FORM 2307"): "no_bir_form_2307",
    norm_header("WITH BIR FORM"): "with_bir_form",
    norm_header("RTV"): "rtv",
    norm_header("DEBIT MEMO"): "debit_memo",
    norm_header("LESS: OTHERS"): "less_others",
    norm_header("CREDIT TERM"): "credit_term",
    norm_header("DUE DATE"): "due_date",
    norm_header("DAYS OVERDUE"): "days_overdue",
    norm_header("DATE TODAY"): "date_today",
    norm_header("RECEIPT STATUS-DUE OR UNDUE"): "receipt_status_due_or_undue",
    norm_header("OVERDUE BALANCE"): "overdue_balance",
    norm_header("AGING STATUS"): "aging_status",
    norm_header("DATE DEPOSITED2"): "date_deposited2",
    norm_header("DATE REMITTED2"): "date_remitted2",
}

# =========================
# DB CONNECTION (YOUR VERSION)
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
def is_blank(v) -> bool:
    if v is None or pd.isna(v):
        return True
    sv = str(v).strip()
    return sv == "" or sv.lower() == "nan" or sv.upper() == "<NA>"

def trim_trailing_blank_rows(df: pd.DataFrame, key_col: str) -> pd.DataFrame:
    if key_col not in df.columns or df.empty:
        return df
    nonblank_mask = ~df[key_col].apply(is_blank)
    if not nonblank_mask.any():
        return df
    last_idx = nonblank_mask[nonblank_mask].index[-1]
    return df.loc[:last_idx].copy()

def normalize_date_yyyy_mm_dd(x):
    if x is None or pd.isna(x):
        return None
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        return None
    return dt.strftime("%Y-%m-%d")

def normalize_amount(x):
    if x is None or pd.isna(x):
        return None
    s = str(x).strip()
    if s == "":
        return None
    s = s.replace(",", "")
    s = re.sub(r"[₱$]", "", s).strip()
    try:
        return float(s)
    except Exception:
        return None

def normalize_int(x):
    if x is None or pd.isna(x):
        return None
    s = str(x).strip()
    if s == "":
        return None
    try:
        return int(float(s))
    except Exception:
        return None

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    # uppercase these text fields
    for c in [
        "area", "customer_type", "trade_representative", "ass_asm", "pharmacy",
        "bank_name", "payment_type", "receipt_status_due_or_undue", "aging_status"
    ]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if x is None else str(x).strip().upper())

    # trim text fields (preserve case where helpful)
    for c in [
        "sales_charge_invoice", "check_number", "cr_no", "tin_no", "registered_name",
        "period_covered", "remarks", "remarks_for_ewt", "credit_term"
    ]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if x is None else str(x).strip())

    # dates
    for c in [
        "date_of_delivery", "date_of_collection", "check_date", "date_deposited", "date_remitted",
        "due_date", "date_today", "date_deposited2", "date_remitted2"
    ]:
        if c in df.columns:
            df[c] = df[c].apply(normalize_date_yyyy_mm_dd)

    # ints
    for c in ["year", "quarter", "month", "days_overdue"]:
        if c in df.columns:
            df[c] = df[c].apply(normalize_int)

    # decimals
    for c in [
        "delivery_amount", "amount_paid", "variance", "wtax", "after_tax",
        "amount_tax_base", "tax_withheld", "overdue_balance", "for_collection",
        "no_bir_form_2307", "with_bir_form", "rtv", "debit_memo", "less_others"
    ]:
        if c in df.columns:
            df[c] = df[c].apply(normalize_amount)

    return df

def coerce_none(v):
    if v is None or pd.isna(v):
        return None
    return v

def truncate_all_text_columns(df: pd.DataFrame, max_len: int = 255) -> tuple[pd.DataFrame, int]:
    affected = 0
    for col in df.columns:
        if col in (EXCEL_ROW_COL,):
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

# =========================
# SHEET PICK (case-insensitive)
# =========================
def pick_sheet_name(path: str, preferred: str) -> str:
    xl = pd.ExcelFile(path)
    sheets = xl.sheet_names
    target = preferred.strip().lower()
    for s in sheets:
        if s.strip().lower() == target:
            return s
    raise ValueError(f"Worksheet named '{preferred}' not found. Available: {sheets}")

# =========================
# AUTO HEADER ROW DETECTION
# =========================
def header_match_score(row_values) -> int:
    headers = [HEADER_ALIASES.get(norm_header(v), norm_header(v)) for v in row_values]
    mapped = sum(1 for h in headers if h in EXCEL_TO_DB)
    return mapped

def detect_best_header_row(path: str, sheet: str, max_scan: int = 40) -> int:
    preview = pd.read_excel(path, sheet_name=sheet, header=None, nrows=max_scan, dtype="string")
    best_i = 0
    best_score = -1

    for i in range(min(max_scan, len(preview))):
        row = preview.iloc[i].tolist()
        score = header_match_score(row)
        if score > best_score:
            best_score = score
            best_i = i

    logger.info(f"{INFO} Header auto-detect: best_row_index=%d (Excel row %d) score=%d",
                best_i, best_i + 1, best_score)
    return best_i

# =========================
# EXCEL READ + NORMALIZE
# =========================
def normalize_one_file(path: str, sheet: str, header_row: int) -> tuple[pd.DataFrame, dict]:
    df = pd.read_excel(path, sheet_name=sheet, header=header_row, dtype="string")

    logger.info(f"{INFO} RAW READ shape=%s", df.shape)
    logger.info(f"{INFO} RAW columns=%s", list(df.columns))

    df[EXCEL_ROW_COL] = df.index + header_row + 2

    raw_cols = list(df.columns)

    filtered_raw_cols = []
    for c in raw_cols:
        if str(c).strip() == EXCEL_ROW_COL:
            continue
        if str(c).strip().upper().startswith("UNNAMED"):
            continue
        filtered_raw_cols.append(c)

    normalized = [norm_header(c) for c in filtered_raw_cols]
    aliased = [HEADER_ALIASES.get(c, c) for c in normalized]

    rename_map = {}
    unknown_headers = []
    ignored_headers = []
    already_mapped = set()

    # REMARKS duplicates handling (if ever)
    remarks_seen = 0

    for raw_col, canon_excel in zip(filtered_raw_cols, aliased):
        # if duplicated REMARKS columns appear like REMARKS, REMARKS.1
        if canon_excel == norm_header("REMARKS"):
            remarks_seen += 1
            # first remarks -> remarks
            if remarks_seen == 1:
                rename_map[raw_col] = "remarks"
                already_mapped.add("remarks")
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

    df["source_file"] = os.path.basename(path)

    for c in DB_COLUMNS:
        if c not in df.columns:
            df[c] = None

    df = df[DB_COLUMNS + [EXCEL_ROW_COL]]

    df = df.replace(r"^\s*$", None, regex=True)
    df = df.where(pd.notna(df), None).astype(object)

    # trim trailing blanks using SALES CHARGE INVOICE (best key)
    df = trim_trailing_blank_rows(df, "sales_charge_invoice")

    df = df.dropna(how="all")

    meta = {
        "file": path,
        "sheet": sheet,
        "header_row_index": header_row,
        "rows": len(df),
        "unknown_headers": unknown_headers,
        "ignored_headers": ignored_headers,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
    }
    return df, meta

# =========================
# DB OPS
# =========================
def clear_table(engine: Engine):
    dbapi_conn = engine.raw_connection()
    try:
        cursor = dbapi_conn.cursor()
        try:
            cursor.execute(f"TRUNCATE TABLE {SQL_SCHEMA}.[{SQL_TABLE}];")
            dbapi_conn.commit()
            logger.info(f"{OK} TRUNCATED {SQL_SCHEMA}.[{SQL_TABLE}]")
        except pyodbc.Error:
            dbapi_conn.rollback()
            cursor.execute(f"DELETE FROM {SQL_SCHEMA}.[{SQL_TABLE}];")
            dbapi_conn.commit()
            logger.info(f"{OK} DELETED ALL ROWS in {SQL_SCHEMA}.[{SQL_TABLE}]")
    finally:
        dbapi_conn.close()

def insert_dataframe(engine: Engine, df: pd.DataFrame):
    dbapi_conn = engine.raw_connection()
    try:
        cursor = dbapi_conn.cursor()
        cursor.fast_executemany = True

        cols_sql = ", ".join(f"[{c}]" for c in DB_COLUMNS)
        placeholders = ", ".join(["?"] * len(DB_COLUMNS))
        insert_sql = f"INSERT INTO {SQL_SCHEMA}.[{SQL_TABLE}] ({cols_sql}) VALUES ({placeholders})"

        df2 = df.where(pd.notna(df), None).astype(object)

        rows = []
        for _, r in df2.iterrows():
            rows.append([coerce_none(r[c]) for c in DB_COLUMNS])

        for i in range(0, len(rows), BATCH_SIZE):
            cursor.executemany(insert_sql, rows[i : i + BATCH_SIZE])

        dbapi_conn.commit()
        logger.info(f"{OK} INSERT OK: rows={len(df2)}")
    finally:
        dbapi_conn.close()

def verify_target(engine: Engine):
    dbapi_conn = engine.raw_connection()
    try:
        cur = dbapi_conn.cursor()
        cur.execute("SELECT @@SERVERNAME, DB_NAME()")
        servername, dbname = cur.fetchone()

        cur.execute(f"SELECT COUNT(*) FROM {SQL_SCHEMA}.[{SQL_TABLE}]")
        cnt = cur.fetchone()[0]

        logger.info(
            f"{INFO} VERIFY: server=%s | db=%s | table=%s.%s | rowcount=%s",
            servername, dbname, SQL_SCHEMA, SQL_TABLE, cnt
        )
    finally:
        dbapi_conn.close()

# =========================
# MAIN
# =========================
def main():
    if not os.path.isfile(FILE_PATH):
        logger.error(f"{ERR} Missing Excel file:\n{FILE_PATH}")
        sys.exit(1)

    picked_sheet = pick_sheet_name(FILE_PATH, SHEET_NAME)

    logger.info(f"{INFO} Excel file: %s", FILE_PATH)
    logger.info(f"{INFO} Sheet (picked): %s", picked_sheet)
    logger.info(f"{INFO} Batch size: %d", BATCH_SIZE)

    best_header_row = detect_best_header_row(FILE_PATH, picked_sheet, max_scan=MAX_HEADER_SCAN_ROWS)

    engine = get_db_connection()
    try:
        df, meta = normalize_one_file(FILE_PATH, picked_sheet, best_header_row)

        if len(df) == 0:
            logger.error(f"{ERR} No rows loaded even after header auto-detect.")
            sys.exit(1)

        df = normalize_columns(df)

        if TRUNCATE_ALL_TO_255:
            df, affected = truncate_all_text_columns(df, max_len=255)
            logger.info(f"{INFO} Truncated cells to 255: %d", affected)

        if EXCEL_ROW_COL in df.columns:
            df = df.drop(columns=[EXCEL_ROW_COL])

        logger.info(f"{OK} LOADED rows=%d (header_row=%d Excel row %d)", len(df), best_header_row, best_header_row + 1)

        clear_table(engine)
        insert_dataframe(engine, df)
        verify_target(engine)

    finally:
        engine.dispose()

    logger.info(f"{INFO} DONE.")

if __name__ == "__main__":
    main()
