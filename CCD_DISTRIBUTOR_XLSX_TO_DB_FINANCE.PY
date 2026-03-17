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
SQL_TABLE = "CCD_distri_collections_finance"
BATCH_SIZE = 1000

# =========================
# EXCEL CONFIG
# =========================
FILE_PATH = r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DISTRIBUTOR\FINANCE REPORT.xlsx"
SHEET_NAME = "DEPOSIT AND REMITTANCE DATE"
MAX_HEADER_SCAN_ROWS = 30

EXCEL_ROW_COL = "__excel_row__"
TRUNCATE_ALL_TO_255 = False

# =========================
# TARGET TABLE COLUMNS
# =========================
DB_COLUMNS = [
    "area",
    "deposit_status",
    "cash_or_check",
    "transaction_date",
    "customer",
    "sci_ref",
    "ref_date",
    "cr_pr",
    "amount",
    "check_number",
    "check_date",
    "remittance_date",
    "depository_bank",
    "account_number",
    "deposit_date",
    "big_account",
    "unique_identifier",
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
    s = re.sub(r"\.\d+$", "", s)
    s = s.upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s

HEADER_ALIASES = {
    norm_header("ACCOUNTNUMBER"): norm_header("ACCOUNT NUMBER"),
    norm_header("ACCOUNT NO"): norm_header("ACCOUNT NUMBER"),
    norm_header("ACCOUNT #"): norm_header("ACCOUNT NUMBER"),
    norm_header("SCI REF"): norm_header("SCI REF."),
    norm_header("REF DATE"): norm_header("REF. DATE"),
    norm_header("REMMITTANCE DATE"): norm_header("REMITTANCE DATE"),
    norm_header("CASH/CHECK"): norm_header("CASH OR CHECK"),
    norm_header("BIGACCOUNT"): norm_header("BIG ACCOUNT"),
    norm_header("UNIQUE ID"): norm_header("UNIQUE IDENTIFIER"),
}

EXCEL_TO_DB = {
    norm_header("AREA"): "area",
    norm_header("DEPOSIT STATUS"): "deposit_status",
    norm_header("CASH OR CHECK"): "cash_or_check",
    norm_header("TRANSACTION DATE"): "transaction_date",
    norm_header("CUSTOMER"): "customer",
    norm_header("SCI REF."): "sci_ref",
    norm_header("REF. DATE"): "ref_date",
    norm_header("CR/PR"): "cr_pr",
    norm_header("AMOUNT"): "amount",
    norm_header("CHECK NUMBER"): "check_number",
    norm_header("CHECK DATE"): "check_date",
    norm_header("REMITTANCE DATE"): "remittance_date",
    norm_header("DEPOSITORY BANK"): "depository_bank",
    norm_header("ACCOUNT NUMBER"): "account_number",
    norm_header("DEPOSIT DATE"): "deposit_date",
    norm_header("BIG ACCOUNT"): "big_account",
    norm_header("UNIQUE IDENTIFIER"): "unique_identifier",
}

# =========================
# DB CONNECTION (GAMIT YUNG BINIGAY MO)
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
    """
    ✅ Remove trailing blank rows ONLY (hindi first blank).
    Example: may blanks sa gitna ok lang; pero yung sa dulo na puro blank, tatanggalin.
    """
    if key_col not in df.columns or df.empty:
        return df

    nonblank_mask = ~df[key_col].apply(is_blank)

    if not nonblank_mask.any():
        return df  # nothing to trim safely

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

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    for c in ["area", "deposit_status", "cash_or_check", "cr_pr", "depository_bank", "big_account"]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if x is None else str(x).strip().upper())

    for c in ["customer", "sci_ref", "check_number", "account_number", "unique_identifier"]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if x is None else str(x).strip())

    for c in ["transaction_date", "ref_date", "check_date", "remittance_date", "deposit_date"]:
        if c in df.columns:
            df[c] = df[c].apply(normalize_date_yyyy_mm_dd)

    if "amount" in df.columns:
        df["amount"] = df["amount"].apply(normalize_amount)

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
# AUTO HEADER ROW DETECTION
# =========================
def header_match_score(row_values) -> int:
    headers = [HEADER_ALIASES.get(norm_header(v), norm_header(v)) for v in row_values]
    mapped = sum(1 for h in headers if h in EXCEL_TO_DB)
    return mapped

def detect_best_header_row(path: str, sheet: str, max_scan: int = 30) -> int:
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

    for raw_col, canon_excel in zip(filtered_raw_cols, aliased):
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

    # source file
    df["source_file"] = os.path.basename(path)

    # ensure all target cols exist
    for c in DB_COLUMNS:
        if c not in df.columns:
            df[c] = None

    # keep only target columns (+ helper for debugging)
    df = df[DB_COLUMNS + [EXCEL_ROW_COL]]

    # convert blanks/spaces to None
    df = df.replace(r"^\s*$", None, regex=True)
    df = df.where(pd.notna(df), None).astype(object)

    # ✅ TRIM trailing blanks based on a reliable column (customer)
    df = trim_trailing_blank_rows(df, "customer")

    # remove totally empty rows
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
# DB OPS (FAST INSERT)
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

    logger.info(f"{INFO} Excel file: %s", FILE_PATH)
    logger.info(f"{INFO} Sheet: %s", SHEET_NAME)
    logger.info(f"{INFO} Batch size: %d", BATCH_SIZE)

    best_header_row = detect_best_header_row(FILE_PATH, SHEET_NAME, max_scan=MAX_HEADER_SCAN_ROWS)

    engine = get_db_connection()
    try:
        df, meta = normalize_one_file(FILE_PATH, SHEET_NAME, best_header_row)

        if len(df) == 0:
            logger.error(f"{ERR} No rows loaded even after header auto-detect.")
            sys.exit(1)

        df = normalize_columns(df)

        if TRUNCATE_ALL_TO_255:
            df, affected = truncate_all_text_columns(df, max_len=255)
            logger.info(f"{INFO} Truncated cells to 255: %d", affected)

        # drop helper before insert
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
