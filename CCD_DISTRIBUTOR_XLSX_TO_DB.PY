import os
import re
import logging
import warnings
from datetime import datetime

import pandas as pd
import pyodbc
import sqlalchemy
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

warnings.filterwarnings("ignore", category=UserWarning)

# =========================
# DB CONFIG
# =========================
SQL_SCHEMA = "dbo"
SQL_TABLE = "CCD_distri_collections"
BATCH_SIZE = 1000

# =========================
# EXCEL CONFIG
# =========================
SHEET_NAME = "CONSOLIDATED"
HEADER_ROW_INDEX = 3  # Excel row 4 (0-based)
EXCEL_ROW_COL = "__excel_row__"

# =========================
# FILES CONFIG (EDIT PATHS)
# =========================
AREA_CONFIG = {
    "DISTRI": {
        "sheet": SHEET_NAME,
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DISTRIBUTOR\DISTRIBUTOR COLLECTION TARGET-2024.xlsx",
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DISTRIBUTOR\DISTRIBUTOR COLLECTION TARGET-2025.xlsx",
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\DISTRIBUTOR\DISTRIBUTOR COLLECTION TARGET-2026.xlsx",
        ],
    }
}

# =========================
# DB COLUMNS (TARGET)
# =========================
DB_COLUMNS = [
    "date_of_delivery",
    "customer_name",
    "credit_term",
    "due_date",
    "affiliate",
    "ddr_si_no",
    "delivery_amount",
    "dor_cr_no",
    "date_of_collection",
    "collection_amount",
    "bank_name",
    "check_number",
    "check_date",
    "variance",
    "remarks_1",
    "returns",
    "discount",
    "other_deductions",
    "total_deduction",
    "remaining_balance",
    "check_date_vs_delivery_date",
    "remittance_date_vs_collection_date",
    "collection_date_vs_delivery_date",
    "credit_term_compliance_cash",
    "credit_term_compliance_check",
    "mode_of_payment",
    "deposit_status",
    "date_deposited",
    "date_remitted",
    "remarks_2",
    "source_client",
    "source_file",
]

# =========================
# HEADER NORMALIZATION
# =========================
def norm_header(h):
    if h is None:
        return ""
    s = str(h).replace("\u00a0", " ").strip()
    # pandas duplicate headers like REMARKS.1
    s = re.sub(r"\.\d+$", "", s)
    s = s.upper()
    s = re.sub(r"\s+", " ", s).strip()
    # remove dots (NO. vs NO)
    s = s.replace(".", "")
    return s


EXCEL_TO_DB = {
    norm_header("DATE OF DELIVERY"): "date_of_delivery",
    norm_header("CUSTOMER NAME"): "customer_name",
    norm_header("CREDIT TERM"): "credit_term",
    norm_header("DUE DATE"): "due_date",
    norm_header("AFFILIATE"): "affiliate",
    norm_header("DDR/SI NO."): "ddr_si_no",
    norm_header("DELIVERY AMOUNT"): "delivery_amount",
    norm_header("DOR/CR NO."): "dor_cr_no",
    norm_header("DATE OF COLLECTION"): "date_of_collection",
    norm_header("COLLECTION AMOUNT"): "collection_amount",
    norm_header("BANK NAME"): "bank_name",
    norm_header("CHECK NUMBER"): "check_number",
    norm_header("CHECK DATE"): "check_date",
    norm_header("VARIANCE"): "variance",
    norm_header("RETURNS"): "returns",
    norm_header("DISCOUNT"): "discount",
    norm_header("OTHER DEDUCTIONS"): "other_deductions",
    norm_header("TOTAL DEDUCTION"): "total_deduction",
    norm_header("REMAINING BALANCE"): "remaining_balance",
    norm_header("CHECK DATE VS DELIVERY DATE"): "check_date_vs_delivery_date",
    norm_header("REMITTANCE DATE VS COLLECTION DATE"): "remittance_date_vs_collection_date",
    norm_header("COLLECTION DATE VS DELIVERY DATE"): "collection_date_vs_delivery_date",
    norm_header("CREDIT TERM COMPLIANCE (CASH)"): "credit_term_compliance_cash",
    norm_header("CREDIT TERM COMPLIANCE (CHECK)"): "credit_term_compliance_check",
    norm_header("MODE OF PAYMENT"): "mode_of_payment",
    norm_header("DEPOSIT STATUS"): "deposit_status",
    norm_header("DATE DEPOSITED"): "date_deposited",
    norm_header("DATE REMITTED"): "date_remitted",
}

# =========================
# DB CONNECTION
# =========================
def _redact_conn_str(conn_str: str) -> str:
    """Redact sensitive parts for safe logging."""
    s = re.sub(r"(PWD|PASSWORD)=([^;]+)", r"\1=***", conn_str, flags=re.IGNORECASE)
    s = re.sub(r"(UID)=([^;]+)", r"\1=***", s, flags=re.IGNORECASE)
    return s


def get_db_connection() -> Engine:
    """
    Build a secure DB connection string using SQLAlchemy Engine.
    """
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
    if v is None:
        return True
    if pd.isna(v):
        return True
    sv = str(v).strip()
    return sv == "" or sv.lower() == "nan"


def stop_at_first_blank(df: pd.DataFrame, col: str) -> pd.DataFrame:
    if col not in df.columns:
        return df
    mask = df[col].apply(is_blank)
    if not mask.any():
        return df
    first_blank_idx = mask.idxmax()
    return df.loc[: first_blank_idx - 1].copy()


def normalize_date_yyyy_mm_dd(x):
    # keep as YYYY-MM-DD when parseable (helps consistency)
    if is_blank(x):
        return None
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        return str(x).strip()
    return dt.strftime("%Y-%m-%d")


def normalize_keys(df: pd.DataFrame) -> pd.DataFrame:
    for c in ["affiliate", "ddr_si_no", "dor_cr_no"]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if is_blank(x) else str(x).strip().upper())

    if "date_of_delivery" in df.columns:
        df["date_of_delivery"] = df["date_of_delivery"].apply(normalize_date_yyyy_mm_dd)

    return df


def coerce_none(v):
    if v is None or pd.isna(v):
        return None
    return v


# =========================
# EXCEL NORMALIZATION
# =========================
def normalize_one_file(area: str, path: str, sheet: str) -> tuple[pd.DataFrame, dict]:
    df = pd.read_excel(path, sheet_name=sheet, header=HEADER_ROW_INDEX, dtype="string")
    df[EXCEL_ROW_COL] = df.index + HEADER_ROW_INDEX + 2

    raw_cols = list(df.columns)
    rename_map = {}
    remarks_seen = 0
    unknown_headers = []

    for col in raw_cols:
        if str(col).strip() == EXCEL_ROW_COL:
            continue
        if str(col).strip().upper().startswith("UNNAMED"):
            continue

        nh = norm_header(col)

        if nh == norm_header("REMARKS"):
            remarks_seen += 1
            if remarks_seen == 1:
                rename_map[col] = "remarks_1"
            elif remarks_seen == 2:
                rename_map[col] = "remarks_2"
            else:
                continue
            continue

        if nh in EXCEL_TO_DB:
            rename_map[col] = EXCEL_TO_DB[nh]
        else:
            unknown_headers.append(col)

    df = df.rename(columns=rename_map)

    df["source_client"] = area
    df["source_file"] = os.path.basename(path)

    for c in DB_COLUMNS:
        if c not in df.columns:
            df[c] = None

    df = stop_at_first_blank(df, "ddr_si_no")

    df = df[DB_COLUMNS + [EXCEL_ROW_COL]]
    df = df.where(pd.notna(df), None).astype(object)
    df = df.dropna(how="all")

    meta = {
        "file": path,
        "sheet": sheet,
        "rows": len(df),
        "unknown_headers": unknown_headers,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
    }
    return df, meta


# =========================
# DB: FULL REFRESH (TRUNCATE/DELETE + INSERT)
# =========================
def clear_table(engine: Engine):
    """
    Prefer TRUNCATE for speed.
    If TRUNCATE fails (FK refs), fallback to DELETE.
    Uses engine.raw_connection() to get a DBAPI (pyodbc) connection.
    """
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
    """
    Bulk insert using pyodbc fast_executemany via engine.raw_connection().
    """
    dbapi_conn = engine.raw_connection()
    try:
        cursor = dbapi_conn.cursor()
        cursor.fast_executemany = True

        cols_sql = ", ".join(f"[{c}]" for c in DB_COLUMNS)
        placeholders = ", ".join(["?"] * len(DB_COLUMNS))
        insert_sql = f"INSERT INTO {SQL_SCHEMA}.[{SQL_TABLE}] ({cols_sql}) VALUES ({placeholders})"

        df2 = df.where(pd.notna(df), None).astype(object)

        rows = [[coerce_none(r[c]) for c in DB_COLUMNS] for _, r in df2.iterrows()]

        for i in range(0, len(rows), BATCH_SIZE):
            cursor.executemany(insert_sql, rows[i : i + BATCH_SIZE])

        dbapi_conn.commit()
        logger.info(f"{OK} INSERT OK: rows={len(df2)}")
    finally:
        dbapi_conn.close()


# =========================
# MAIN
# =========================
def main():
    engine = get_db_connection()

    all_frames = []
    all_unknown = []

    # 1) Load all files
    for area, cfg in AREA_CONFIG.items():
        sheet = cfg.get("sheet", SHEET_NAME)

        for path in cfg.get("files", []):
            if not os.path.isfile(path):
                logger.warning(f"{WARN} File not found: {path}")
                continue

            logger.info(f"{INFO} Reading {path}")
            df, meta = normalize_one_file(area, path, sheet)
            df = normalize_keys(df)

            # Optional cleanup: drop rows with blank DDR key
            before = len(df)
            df = df.dropna(subset=["ddr_si_no"], how="all")
            dropped = before - len(df)
            if dropped:
                logger.warning(f"{WARN} Dropped completely blank DDR rows: {dropped}")

            all_frames.append(df)

            if meta["unknown_headers"]:
                all_unknown.extend([(os.path.basename(path), h) for h in meta["unknown_headers"]])

    if not all_frames:
        logger.warning(f"{WARN} No data loaded. Exiting.")
        engine.dispose()
        return

    # 2) Combine all data
    big = pd.concat(all_frames, ignore_index=True)

    # remove helper col
    if EXCEL_ROW_COL in big.columns:
        big = big.drop(columns=[EXCEL_ROW_COL])

    # 3) FULL REFRESH: clear table then insert all
    clear_table(engine)
    insert_dataframe(engine, big)

    if all_unknown:
        uniq = sorted(set(all_unknown))
        logger.warning(f"{WARN} Unknown headers encountered (file, header): {uniq}")

    engine.dispose()
    logger.info(f"{OK} DONE")


if __name__ == "__main__":
    main()
