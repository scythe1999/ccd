import os
import re
import sys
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
# EXCEL CONFIG
# =========================
HEADER_ROW_INDEX = 2
CLEAN_HEADERS = True
TRUNCATE_ALL_TO_255 = True

# excel row debug / ordering (not inserted to DB)
EXCEL_ROW_COL = "__excel_row__"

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
# DB CONNECTION (SQLAlchemy Engine)
# =========================
def _redact_conn_str(conn_str: str) -> str:
    s = re.sub(r"(PWD|PASSWORD)=([^;]+)", r"\1=***", conn_str, flags=re.IGNORECASE)
    s = re.sub(r"(UID)=([^;]+)", r"\1=***", s, flags=re.IGNORECASE)
    return s

def get_db_connection() -> Engine:
    """
    Returns SQLAlchemy Engine.
    Supports:
      - DB_CONN_STRING (full ODBC string)
      - Or separate env vars: DB_DRIVER, DB_SERVER, DB_NAME, DB_TRUSTED_CONNECTION, DB_UID, DB_PWD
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


def df_to_pyodbc_rows(df: pd.DataFrame, cols: list[str]) -> list[list]:
    out = df[cols].copy()
    out = out.where(pd.notna(out), None).astype(object)
    return out.values.tolist()


def normalize_key_like_columns(df: pd.DataFrame) -> pd.DataFrame:
    for k in ["pharmacy", "affiliate", "sales_charge_invoice", "cr_no", "area"]:
        if k in df.columns:
            df[k] = df[k].apply(lambda x: None if x is None else str(x).strip().upper())
    return df



def normalize_one_file(path: str, sheet, area: str, file_name: str) -> tuple[pd.DataFrame, dict]:
    df = pd.read_excel(path, sheet_name=sheet, header=HEADER_ROW_INDEX, dtype="string")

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

    df = df[DB_COLUMNS + [EXCEL_ROW_COL]]
    df = df.where(pd.notna(df), None).astype(object)

    df_db_only = df[DB_COLUMNS]
    df = df.loc[~df_db_only.isna().all(axis=1)].copy()

    meta = {
        "file": path,
        "sheet": sheet,
        "rows_raw": len(df),
        "unknown_headers": unknown_headers,
        "ignored_headers": ignored_headers,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
    }
    return df, meta



def delete_by_area(engine: Engine, area: str) -> int:
    """
    Delete rows WHERE area = ?
    """
    if not area:
        return 0

    sql = f"DELETE FROM {SQL_SCHEMA}.[{SQL_TABLE}] WHERE [area] = ?"

    dbapi_conn = engine.raw_connection()
    try:
        cur = dbapi_conn.cursor()
        cur.execute(sql, (area,))
        deleted = cur.rowcount if cur.rowcount is not None else 0
        dbapi_conn.commit()
        return int(deleted)
    finally:
        dbapi_conn.close()


def insert_dataframe(engine: Engine, df: pd.DataFrame) -> int:
    """
    Bulk insert DF rows into target table using fast_executemany.
    """
    insert_cols = DB_COLUMNS
    placeholders = ", ".join(["?"] * len(insert_cols))
    cols_sql = ", ".join([f"[{c}]" for c in insert_cols])
    sql = f"INSERT INTO {SQL_SCHEMA}.[{SQL_TABLE}] ({cols_sql}) VALUES ({placeholders})"

    rows = df_to_pyodbc_rows(df, insert_cols)

    dbapi_conn = engine.raw_connection()
    try:
        cur = dbapi_conn.cursor()
        cur.fast_executemany = True

        inserted_total = 0
        for i in range(0, len(rows), BATCH_SIZE):
            batch = rows[i : i + BATCH_SIZE]
            cur.executemany(sql, batch)
            inserted_total += len(batch)

        dbapi_conn.commit()
        return inserted_total
    finally:
        dbapi_conn.close()


# =========================
# FILE GATHER
# =========================
def _ensure_list(x):
    if x is None:
        return []
    if isinstance(x, (list, tuple, set)):
        return [str(v) for v in x if v]
    return [str(x)]


def gather_files(area_config):
    """
    Returns list of tuples:
    (area, filepath, sheet, affiliates_to_remove_list)
    """
    pairs = []
    for area, cfg in area_config.items():
        sheet = cfg.get("sheet", 0)
        affiliates = _ensure_list(cfg.get("affiliate_to_remove", None))

        for f in cfg.get("files", []):
            if not os.path.isfile(f):
                logger.warning(f"{WARN} File not found: {f}")
                continue
            pairs.append((area, f, sheet, affiliates))
    return pairs


# =========================
# MAIN
# =========================
def main():
    pairs = gather_files(AREA_CONFIG)
    if not pairs:
        logger.error(f"{ERR} No Excel files found. Check AREA_CONFIG.")
        sys.exit(1)

    logger.info(f"{INFO} Found %d Excel files.", len(pairs))
    logger.info(f"{INFO} Header row index: %d (3rd row)", HEADER_ROW_INDEX)
    logger.info(f"{INFO} Batch size: %d", BATCH_SIZE)
    logger.info(f"{INFO} FLOW: DELETE by area THEN INSERT from Excel")

    engine = get_db_connection()

    per_file_summary = []
    total_deleted = 0
    total_inserted = 0
    total_cells_truncated_255 = 0
    unknown_headers_log = []

    for idx, (area, path, sheet, affiliates_to_remove) in enumerate(pairs, 1):
        file_name = os.path.basename(path)

        try:
            # --- normalize excel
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

            if len(df) == 0:
                logger.warning(f"{WARN} [{idx}/{len(pairs)}] SKIP (no rows): {area} | {file_name}")
                continue

            df = normalize_key_like_columns(df)

            if TRUNCATE_ALL_TO_255:
                df, affected = truncate_all_text_columns(df, max_len=255)
                total_cells_truncated_255 += affected

            # --- delete then insert (per area)
            deleted = delete_by_area(engine, area)
            inserted = insert_dataframe(engine, df)

            total_deleted += deleted
            total_inserted += inserted

            per_file_summary.append(
                {
                    "area": area,
                    "file": file_name,
                    "path": path,
                    "deleted_affiliates": "; ".join(affiliates_to_remove) if affiliates_to_remove else "",
                    "deleted_rows": deleted,
                    "inserted_rows": inserted,
                }
            )

            logger.info(
                f"{OK} [{idx}/{len(pairs)}] OK: {area} | {file_name} "
                f"deleted(area='{area}')={deleted} | inserted={inserted}"
            )

        except Exception as e:
            logger.error(f"{ERR} [{idx}/{len(pairs)}] ERROR: {area} | {path} : {e}")

    engine.dispose()

    # log unknown headers if any
    if unknown_headers_log:
        out_dir = "./logs"
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, f"unknown_headers_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv")
        pd.DataFrame(unknown_headers_log).to_csv(out, index=False, encoding="utf-8-sig")
        logger.warning(f"{WARN} Unknown headers logged to: {out}")
    else:
        logger.info(f"{OK} No unknown headers found.")

    logger.info(f"{INFO} DONE. Total deleted rows: %d", total_deleted)
    logger.info(f"{INFO} DONE. Total inserted rows: %d", total_inserted)
    logger.info(f"{INFO} DONE. Total cells truncated to 255: %d", total_cells_truncated_255)


if __name__ == "__main__":
    main()

    
