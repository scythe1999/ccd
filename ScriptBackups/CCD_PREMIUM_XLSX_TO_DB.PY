import os
import re
import sys
import logging
import warnings
from datetime import datetime

import pandas as pd
import pyodbc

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
SQL_TABLE = "collections_main"
BATCH_SIZE = 1000

# =========================
# EXCEL CONFIG
# =========================
SHEET_NAME = "DATA SOURCE"
HEADER_ROW_INDEX = 11  # row 12 in Excel (0-based)
CLEAN_HEADERS = True
TRUNCATE_ALL_TO_255 = False  # set True if you want to trim all to 255

# excel row debug / ordering
EXCEL_ROW_COL = "__excel_row__"

# =========================
# FILES CONFIG
# =========================
AREA_CONFIG = {
    "GENERIKA DRUGSTORE": {
        "sheet": SHEET_NAME,
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\2025\GENERIKA DRUGSTORE DASHBOARD 2025.xlsx"
        ],
    },
    "SOUTHSTAR DRUG": {
        "sheet": SHEET_NAME,
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\2025\SOUTHSTAR DRUG DASHBOARD 2025.xlsx"
        ],
    },
    "TGP PHARMA": {
        "sheet": SHEET_NAME,
        "files": [
            r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\2025\TGP PHARMA DASHBOARD 2025.xlsx"
        ],
    },
}

# =========================
# DB COLUMNS (TARGET TABLE)
# =========================
DB_COLUMNS = [
    "delivery_date",
    "customer_name",
    "approved_terms",
    "due_date",
    "affiliate",
    "sales_charge_invoice",
    "delivery_amount",
    "invoice_amount",
    "rc_amount",
    "collection_reference",
    "collection_date",
    "collection_amount",
    "bank_name",
    "check_number",
    "check_date",
    "date_deposited",
    "deposit_date",
    "date_remitted",
    "remittance_date",
    "balance",
    "withholding_tax_computation",
    "receipt_status",
    "remarks_1",
    "remarks_2",
    "tin_num",
    "registered_name",
    "period_covered",
    "amount_tax_base",
    "tax_withheld",
    "withholding_tax_breakdown",
    "transmittal_date_to_lrc",
    "cm_date",
    "cm_reference",
    "cm_amount",
    "return_to_vendor",
    "debit_memo",
    "rc_amount_variance",
    "listing_fee",
    "netting_report",
    "data_management_fee",
    "marketing_support",
    "display_allowance",
    "invoice_matching_adjustment",
    "other_deductions",
    "total_deductions",
    "deductions_for_plotting",
    "for_collection",
    "payment_advise_reference",
    "payment_advise_date",
    "memorandum_reference",
    "memorandum_date",
    "trade_letter_date_issued",
    "approved_amount_by_bod",
    "variance_balance_vs_amount_approved_by_bod",
    "rtv_versus_cm",
    "remarks_for_deduction",
    "remarks_for_deductions",
    "remarks2",
    "source_client",
    "source_file",
]

# =========================
# HEADER NORMALIZATION + MAPPING
# =========================

def norm_header(h: str) -> str:
    """
    Normalize header names AND handle pandas duplicates like 'REMARKS.1'.
    """
    if h is None:
        return ""
    s = str(h).replace("\u00a0", " ")
    s = s.replace('"', "").replace("'", "").strip()

    # pandas duplicate columns become like REMARKS.1, REMARKS.2
    s = re.sub(r"\.\d+$", "", s)

    s = s.upper()
    s = re.sub(r"\s+", " ", s).strip()
    return s


HEADER_ALIASES = {
    norm_header("AFFILLIATE"): norm_header("AFFILLIATE"),
    norm_header("AFFILIATE"): norm_header("AFFILLIATE"),
    norm_header("DATE DEPOSITED"): norm_header("DATE DEPOSITED"),
    norm_header("DEPOSIT DATE"): norm_header("DEPOSIT DATE"),
    norm_header("DATE REMITTED"): norm_header("DATE REMITTED"),
    norm_header("REMITTANCE DATE"): norm_header("REMITTANCE DATE"),
}

EXCEL_TO_DB = {
    norm_header("DELIVERY DATE"): "delivery_date",
    norm_header("CUSTOMER NAME"): "customer_name",
    norm_header("APPROVED TERMS"): "approved_terms",
    norm_header("DUE DATE"): "due_date",
    norm_header("AFFILLIATE"): "affiliate",
    norm_header("SALES CHARGE INVOICE"): "sales_charge_invoice",
    norm_header("DELIVERY AMOUNT"): "delivery_amount",
    norm_header("INVOICE AMOUNT"): "invoice_amount",
    norm_header("RC AMOUNT"): "rc_amount",
    norm_header("COLLECTION REFERENCE"): "collection_reference",
    norm_header("COLLECTION DATE"): "collection_date",
    norm_header("COLLECTION AMOUNT"): "collection_amount",
    norm_header("BANK NAME"): "bank_name",
    norm_header("CHECK NUMBER"): "check_number",
    norm_header("CHECK DATE"): "check_date",
    norm_header("DATE DEPOSITED"): "date_deposited",
    norm_header("DEPOSIT DATE"): "deposit_date",
    norm_header("DATE REMITTED"): "date_remitted",
    norm_header("REMITTANCE DATE"): "remittance_date",
    norm_header("BALANCE"): "balance",
    norm_header("WITHHOLDING TAX COMPUTATION"): "withholding_tax_computation",
    norm_header("RECEIPT STATUS"): "receipt_status",
    norm_header("TIN #"): "tin_num",
    norm_header("REGISTERED NAME"): "registered_name",
    norm_header("PERIOD COVERED"): "period_covered",
    norm_header("AMOUNT TAX BASE"): "amount_tax_base",
    norm_header("TAX WITHHELD"): "tax_withheld",
    norm_header("WITHHOLDING TAX BREAKDOWN"): "withholding_tax_breakdown",
    norm_header("TRANSMITTAL DATE TO LRC"): "transmittal_date_to_lrc",
    norm_header("CM DATE"): "cm_date",
    norm_header("CM REFERENCE"): "cm_reference",
    norm_header("CM AMOUNT"): "cm_amount",
    norm_header("RETURN TO VENDOR"): "return_to_vendor",
    norm_header("DEBIT MEMO"): "debit_memo",
    norm_header("RC AMOUNT VARIANCE"): "rc_amount_variance",
    norm_header("LISTING FEE"): "listing_fee",
    norm_header("NETTING REPORT"): "netting_report",
    norm_header("DATA MANAGEMENT FEE"): "data_management_fee",
    norm_header("MARKETING SUPPORT"): "marketing_support",
    norm_header("DISPLAY ALLOWANCE"): "display_allowance",
    norm_header("INVOICE MATCHING ADJUSTMENT"): "invoice_matching_adjustment",
    norm_header("OTHER DEDUCTIONS"): "other_deductions",
    norm_header("TOTAL DEDUCTIONS"): "total_deductions",
    norm_header("DEDUCTIONS FOR PLOTTING"): "deductions_for_plotting",
    norm_header("FOR COLLECTION"): "for_collection",
    norm_header("PAYMENT ADVISE REFERENCE"): "payment_advise_reference",
    norm_header("PAYMENT ADVISE DATE"): "payment_advise_date",
    norm_header("MEMORANDUM REFERENCE"): "memorandum_reference",
    norm_header("MEMORANDUM DATE"): "memorandum_date",
    norm_header("TRADE LETTER DATE ISSUED"): "trade_letter_date_issued",
    norm_header("APPROVED AMOUNT BY BOD"): "approved_amount_by_bod",
    norm_header("VARIANCE: BALANCE VS AMOUNT APPROVED BY BOD"): "variance_balance_vs_amount_approved_by_bod",
    norm_header("RTV VERSUS CM"): "rtv_versus_cm",
    norm_header("REMARKS FOR DEDUCTION"): "remarks_for_deduction",
    norm_header("REMARKS FOR DEDUCTIONS"): "remarks_for_deductions",
    norm_header("REMARKS2"): "remarks2",
}

# =========================
# DB CONNECTION
# =========================
def _redact_conn_str(s: str) -> str:
    return s.replace("Trusted_Connection=yes;", "Trusted_Connection=***;")


def get_db_connection() -> pyodbc.Connection:
    connection_string = (
        "Driver={ODBC Driver 17 for SQL Server};"
        "Server=LBDIGHO-JCANTIL\\SQLEXPRESS;"
        "Database=E_Commerce_db;"
        "Trusted_Connection=yes;"
    )
    conn = pyodbc.connect(connection_string, autocommit=False)
    logger.info(f"{OK} Connected to SQL Server [%s]", _redact_conn_str(connection_string))
    return conn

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
    for c in cols:
        out[c] = out[c].apply(lambda x: None if x is None else str(x))
    return out.values.tolist()


def stop_at_first_blank(df: pd.DataFrame, col: str) -> pd.DataFrame:
    """
    Keep rows until the first blank/NULL in `col`. Drops the rest.
    Treats None, '', whitespace, 'nan', '<NA>' as blank.
    """
    if col not in df.columns:
        return df

    def is_blank(v):
        if v is None:
            return True
        if pd.isna(v):
            return True
        sv = str(v).strip()
        return sv == "" or sv.lower() == "nan" or sv.upper() == "<NA>"

    blank_mask = df[col].apply(is_blank)
    if not blank_mask.any():
        return df

    first_blank_pos = blank_mask.values.argmax()  # first True position
    # keep rows before first blank
    return df.iloc[:first_blank_pos].copy()


def normalize_date_yyyy_mm_dd(x):
    if x is None:
        return None
    if pd.isna(x):
        return None
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        s = str(x).strip()
        return None if s == "" else s
    return dt.strftime("%Y-%m-%d")


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normalize a few important fields for consistency (not for uniqueness).
    """
    if "affiliate" in df.columns:
        df["affiliate"] = df["affiliate"].apply(lambda x: None if x is None else str(x).strip().upper())

    for c in ["sales_charge_invoice", "collection_reference"]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if x is None else str(x).strip().upper())

    if "delivery_date" in df.columns:
        df["delivery_date"] = df["delivery_date"].apply(normalize_date_yyyy_mm_dd)

    return df

# =========================
# EXCEL NORMALIZATION
# =========================
def normalize_one_file(area: str, path: str, sheet) -> tuple[pd.DataFrame, dict]:
    df = pd.read_excel(path, sheet_name=sheet, header=HEADER_ROW_INDEX, dtype="string")

    df[EXCEL_ROW_COL] = df.index + HEADER_ROW_INDEX + 2

    raw_cols = list(df.columns)

    # ignore helper/junk cols during mapping
    filtered_raw_cols = []
    for c in raw_cols:
        if str(c).strip() == EXCEL_ROW_COL:
            continue
        if str(c).strip().upper().startswith("UNNAMED"):
            continue
        filtered_raw_cols.append(c)

    normalized = [norm_header(c) for c in filtered_raw_cols] if CLEAN_HEADERS else [str(c) for c in filtered_raw_cols]
    aliased = [HEADER_ALIASES.get(c, c) for c in normalized]

    remarks_seen = 0
    rename_map = {}
    unknown_headers = []
    ignored_headers = []
    already_mapped = set()

    for raw_col, canon_excel in zip(filtered_raw_cols, aliased):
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

    df["source_client"] = area
    df["source_file"] = os.path.basename(path)

    for c in DB_COLUMNS:
        if c not in df.columns:
            df[c] = None

    # STOP at first blank sales_charge_invoice (prevents trailing blanks)
    df = stop_at_first_blank(df, "sales_charge_invoice")

    df = df[DB_COLUMNS + [EXCEL_ROW_COL]]
    df = df.where(pd.notna(df), None).astype(object)
    df = df.dropna(how="all")

    meta = {
        "file": path,
        "sheet": sheet,
        "rows_raw": len(df),
        "unknown_headers": unknown_headers,
        "ignored_headers": ignored_headers,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
    }
    return df, meta

# =========================
# DB: DELETE/TRUNCATE THEN INSERT
# =========================
def clear_table(conn: pyodbc.Connection):
    """
    Prefer TRUNCATE (fast). If fails (FK refs), fallback to DELETE.
    """
    cursor = conn.cursor()
    try:
        cursor.execute(f"TRUNCATE TABLE {SQL_SCHEMA}.[{SQL_TABLE}];")
        conn.commit()
        logger.info(f"{OK} TRUNCATED {SQL_SCHEMA}.[{SQL_TABLE}]")
    except pyodbc.Error:
        conn.rollback()
        cursor.execute(f"DELETE FROM {SQL_SCHEMA}.[{SQL_TABLE}];")
        conn.commit()
        logger.info(f"{OK} DELETED ALL ROWS in {SQL_SCHEMA}.[{SQL_TABLE}]")


def insert_dataframe(conn: pyodbc.Connection, df: pd.DataFrame):
    cursor = conn.cursor()
    cursor.fast_executemany = True

    cols_sql = ", ".join(f"[{c}]" for c in DB_COLUMNS)
    placeholders = ", ".join(["?"] * len(DB_COLUMNS))
    insert_sql = f"INSERT INTO {SQL_SCHEMA}.[{SQL_TABLE}] ({cols_sql}) VALUES ({placeholders})"

    df2 = df.copy()
    df2 = df2.where(pd.notna(df2), None).astype(object)

    rows = df_to_pyodbc_rows(df2, DB_COLUMNS)

    for i in range(0, len(rows), BATCH_SIZE):
        cursor.executemany(insert_sql, rows[i : i + BATCH_SIZE])

    conn.commit()
    logger.info(f"{OK} INSERT OK: rows=%d", len(df2))

# =========================
# FILE GATHER
# =========================
def gather_files(area_config):
    pairs = []
    for area, cfg in area_config.items():
        sheet = cfg.get("sheet", 0)
        for f in cfg.get("files", []):
            if not os.path.isfile(f):
                logger.warning(f"{WARN} File not found: {f}")
                continue
            pairs.append((area, f, sheet))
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
    logger.info(f"{INFO} Sheet: %s", SHEET_NAME)
    logger.info(f"{INFO} Header row index: %d (Excel row 12)", HEADER_ROW_INDEX)
    logger.info(f"{INFO} Batch size: %d", BATCH_SIZE)

    conn = get_db_connection()

    all_frames = []
    total_cells_truncated_255 = 0
    unknown_headers_log = []

    for idx, (area, path, sheet) in enumerate(pairs, 1):
        file_name = os.path.basename(path)

        try:
            df, meta = normalize_one_file(area, path, sheet)

            if meta["unknown_headers"]:
                unknown_headers_log.append({
                    "timestamp": meta["timestamp"],
                    "area": area,
                    "sheet": meta["sheet"],
                    "file": meta["file"],
                    "unknown_headers": "; ".join(map(str, meta["unknown_headers"])),
                })

            if len(df) == 0:
                logger.warning(f"{WARN} [{idx}/{len(pairs)}] SKIP (no rows): {area} | {file_name}")
                continue

            df = normalize_columns(df)

            if TRUNCATE_ALL_TO_255:
                df, affected = truncate_all_text_columns(df, max_len=255)
                total_cells_truncated_255 += affected

            # optional: extra safety - blank sales_charge_invoice -> None
            # FINAL SAFETY FILTER: insert only rows with SALES CHARGE INVOICE
            if "sales_charge_invoice" in df.columns:
                df["sales_charge_invoice"] = df["sales_charge_invoice"].apply(
                    lambda x: None if x is None else str(x).strip().upper()
                )
                df.loc[df["sales_charge_invoice"] == "", "sales_charge_invoice"] = None

                # stop at first blank (trailing blanks)
                df = stop_at_first_blank(df, "sales_charge_invoice")

                # ensure ALL rows kept have value
                df = df[df["sales_charge_invoice"].notna()].copy()



            all_frames.append(df)

            logger.info(
                f"{OK} [{idx}/{len(pairs)}] LOADED: {area} | {file_name} rows={len(df)}"
            )

        except Exception as e:
            logger.error(f"{ERR} [{idx}/{len(pairs)}] ERROR: {area} | {path} : {e}")

    if not all_frames:
        logger.error(f"{ERR} No rows loaded from any file. Exiting.")
        conn.close()
        sys.exit(1)

    # Combine all data (ALL rows, no dedupe)
    big = pd.concat(all_frames, ignore_index=True)

    # remove helper
    if EXCEL_ROW_COL in big.columns:
        big = big.drop(columns=[EXCEL_ROW_COL])

    # Clear table then insert
    clear_table(conn)
    insert_dataframe(conn, big)

    conn.close()

    if unknown_headers_log:
        out_dir = "./logs"
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.join(out_dir, f"unknown_headers_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv")
        pd.DataFrame(unknown_headers_log).to_csv(out, index=False, encoding="utf-8-sig")
        logger.warning(f"{WARN} Unknown headers logged to: {out}")
    else:
        logger.info(f"{OK} No unknown headers found.")

    logger.info(f"{INFO} DONE. Total rows inserted: %d", len(big))
    logger.info(f"{INFO} DONE. Total cells truncated to 255: %d", total_cells_truncated_255)


if __name__ == "__main__":
    main()
