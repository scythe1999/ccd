# import os
# import re
# import sys
# import logging
# import warnings
# from datetime import datetime

# import pandas as pd
# import pyodbc
# from sqlalchemy import create_engine
# from sqlalchemy.engine import Engine
# import urllib.parse

# # =========================
# # LOGGING
# # =========================
# logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
# logger = logging.getLogger(__name__)

# OK = "✅"
# WARN = "⚠️"
# ERR = "❌"
# INFO = "ℹ️"

# warnings.filterwarnings(
#     "ignore",
#     message="Data Validation extension is not supported and will be removed",
#     category=UserWarning,
# )

# # =========================
# # DB CONFIG
# # =========================
# SQL_SCHEMA = "dbo"
# SQL_TABLE = "CCD_premium_collections"
# BATCH_SIZE = 1000

# # =========================
# # EXCEL CONFIG
# # =========================
# SHEET_NAME = "DATA SOURCE"
# HEADER_ROW_INDEX = 11  # row 12 in Excel (0-based)
# CLEAN_HEADERS = True
# TRUNCATE_ALL_TO_255 = False  # set True if you want to trim all to 255

# # excel row debug / ordering
# EXCEL_ROW_COL = "__excel_row__"

# # =========================
# # FILES CONFIG
# # =========================
# AREA_CONFIG = {
#     "GENERIKA DRUGSTORE": {
#         "sheet": SHEET_NAME,
#         "files": [
#             r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\2025\GENERIKA DRUGSTORE DASHBOARD 2025.xlsx"
#         ],
#     },
#     "SOUTHSTAR DRUG": {
#         "sheet": SHEET_NAME,
#         "files": [
#             r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\2025\SOUTHSTAR DRUG DASHBOARD 2025.xlsx"
#         ],
#     },
#     "TGP PHARMA": {
#         "sheet": SHEET_NAME,
#         "files": [
#             r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\PREMIUM ACCOUNTS\2025\TGP PHARMA DASHBOARD 2025.xlsx"
#         ],
#     },
# }

# # =========================
# # DB COLUMNS (TARGET TABLE)
# # =========================
# DB_COLUMNS = [
#     "delivery_date",
#     "customer_name",
#     "approved_terms",
#     "due_date",
#     "affiliate",
#     "sales_charge_invoice",
#     "delivery_amount",
#     "invoice_amount",
#     "rc_amount",
#     "collection_reference",
#     "collection_date",
#     "collection_amount",
#     "bank_name",
#     "check_number",
#     "check_date",
#     "date_deposited",
#     "deposit_date",
#     "date_remitted",
#     "remittance_date",
#     "balance",
#     "withholding_tax_computation",
#     "receipt_status",
#     "remarks_1",
#     "remarks_2",
#     "tin_num",
#     "registered_name",
#     "period_covered",
#     "amount_tax_base",
#     "tax_withheld",
#     "withholding_tax_breakdown",
#     "transmittal_date_to_lrc",
#     "cm_date",
#     "cm_reference",
#     "cm_amount",
#     "return_to_vendor",
#     "debit_memo",
#     "rc_amount_variance",
#     "listing_fee",
#     "netting_report",
#     "data_management_fee",
#     "marketing_support",
#     "display_allowance",
#     "invoice_matching_adjustment",
#     "other_deductions",
#     "total_deductions",
#     "deductions_for_plotting",
#     "for_collection",
#     "payment_advise_reference",
#     "payment_advise_date",
#     "memorandum_reference",
#     "memorandum_date",
#     "trade_letter_date_issued",
#     "approved_amount_by_bod",
#     "variance_balance_vs_amount_approved_by_bod",
#     "rtv_versus_cm",
#     "remarks_for_deduction",
#     "remarks_for_deductions",
#     "remarks2",
#     "source_client",
#     "source_file",
# ]

# # =========================
# # HEADER NORMALIZATION + MAPPING
# # =========================
# def norm_header(h: str) -> str:
#     """
#     Normalize header names AND handle pandas duplicates like 'REMARKS.1'.
#     """
#     if h is None:
#         return ""
#     s = str(h).replace("\u00a0", " ")
#     s = s.replace('"', "").replace("'", "").strip()
#     s = re.sub(r"\.\d+$", "", s)  # pandas dup columns like REMARKS.1
#     s = s.upper()
#     s = re.sub(r"\s+", " ", s).strip()
#     return s


# HEADER_ALIASES = {
#     norm_header("AFFILLIATE"): norm_header("AFFILLIATE"),
#     norm_header("AFFILIATE"): norm_header("AFFILLIATE"),
#     norm_header("DATE DEPOSITED"): norm_header("DATE DEPOSITED"),
#     norm_header("DEPOSIT DATE"): norm_header("DEPOSIT DATE"),
#     norm_header("DATE REMITTED"): norm_header("DATE REMITTED"),
#     norm_header("REMITTANCE DATE"): norm_header("REMITTANCE DATE"),
# }

# EXCEL_TO_DB = {
#     norm_header("DELIVERY DATE"): "delivery_date",
#     norm_header("CUSTOMER NAME"): "customer_name",
#     norm_header("APPROVED TERMS"): "approved_terms",
#     norm_header("DUE DATE"): "due_date",
#     norm_header("AFFILLIATE"): "affiliate",
#     norm_header("SALES CHARGE INVOICE"): "sales_charge_invoice",
#     norm_header("DELIVERY AMOUNT"): "delivery_amount",
#     norm_header("INVOICE AMOUNT"): "invoice_amount",
#     norm_header("RC AMOUNT"): "rc_amount",
#     norm_header("COLLECTION REFERENCE"): "collection_reference",
#     norm_header("COLLECTION DATE"): "collection_date",
#     norm_header("COLLECTION AMOUNT"): "collection_amount",
#     norm_header("BANK NAME"): "bank_name",
#     norm_header("CHECK NUMBER"): "check_number",
#     norm_header("CHECK DATE"): "check_date",
#     norm_header("DATE DEPOSITED"): "date_deposited",
#     norm_header("DEPOSIT DATE"): "deposit_date",
#     norm_header("DATE REMITTED"): "date_remitted",
#     norm_header("REMITTANCE DATE"): "remittance_date",
#     norm_header("BALANCE"): "balance",
#     norm_header("WITHHOLDING TAX COMPUTATION"): "withholding_tax_computation",
#     norm_header("RECEIPT STATUS"): "receipt_status",
#     norm_header("TIN #"): "tin_num",
#     norm_header("REGISTERED NAME"): "registered_name",
#     norm_header("PERIOD COVERED"): "period_covered",
#     norm_header("AMOUNT TAX BASE"): "amount_tax_base",
#     norm_header("TAX WITHHELD"): "tax_withheld",
#     norm_header("WITHHOLDING TAX BREAKDOWN"): "withholding_tax_breakdown",
#     norm_header("TRANSMITTAL DATE TO LRC"): "transmittal_date_to_lrc",
#     norm_header("CM DATE"): "cm_date",
#     norm_header("CM REFERENCE"): "cm_reference",
#     norm_header("CM AMOUNT"): "cm_amount",
#     norm_header("RETURN TO VENDOR"): "return_to_vendor",
#     norm_header("DEBIT MEMO"): "debit_memo",
#     norm_header("RC AMOUNT VARIANCE"): "rc_amount_variance",
#     norm_header("LISTING FEE"): "listing_fee",
#     norm_header("NETTING REPORT"): "netting_report",
#     norm_header("DATA MANAGEMENT FEE"): "data_management_fee",
#     norm_header("MARKETING SUPPORT"): "marketing_support",
#     norm_header("DISPLAY ALLOWANCE"): "display_allowance",
#     norm_header("INVOICE MATCHING ADJUSTMENT"): "invoice_matching_adjustment",
#     norm_header("OTHER DEDUCTIONS"): "other_deductions",
#     norm_header("TOTAL DEDUCTIONS"): "total_deductions",
#     norm_header("DEDUCTIONS FOR PLOTTING"): "deductions_for_plotting",
#     norm_header("FOR COLLECTION"): "for_collection",
#     norm_header("PAYMENT ADVISE REFERENCE"): "payment_advise_reference",
#     norm_header("PAYMENT ADVISE DATE"): "payment_advise_date",
#     norm_header("MEMORANDUM REFERENCE"): "memorandum_reference",
#     norm_header("MEMORANDUM DATE"): "memorandum_date",
#     norm_header("TRADE LETTER DATE ISSUED"): "trade_letter_date_issued",
#     norm_header("APPROVED AMOUNT BY BOD"): "approved_amount_by_bod",
#     norm_header("VARIANCE: BALANCE VS AMOUNT APPROVED BY BOD"): "variance_balance_vs_amount_approved_by_bod",
#     norm_header("RTV VERSUS CM"): "rtv_versus_cm",
#     norm_header("REMARKS FOR DEDUCTION"): "remarks_for_deduction",
#     norm_header("REMARKS FOR DEDUCTIONS"): "remarks_for_deductions",
#     norm_header("REMARKS2"): "remarks2",
# }

# # =========================
# # DB CONNECTION (same flow as CCD distro)
# # =========================
# def _redact_conn_str(conn_str: str) -> str:
#     s = re.sub(r"(PWD|PASSWORD)=([^;]+)", r"\1=***", conn_str, flags=re.IGNORECASE)
#     s = re.sub(r"(UID)=([^;]+)", r"\1=***", s, flags=re.IGNORECASE)
#     return s


# def get_db_connection() -> Engine:
#     """
#     Returns SQLAlchemy Engine.
#     Supports:
#       - DB_CONN_STRING (full ODBC string)
#       - Or separate env vars: DB_DRIVER, DB_SERVER, DB_NAME, DB_TRUSTED_CONNECTION, DB_UID, DB_PWD
#     """
#     conn_str = os.getenv("DB_CONN_STRING")
#     if conn_str:
#         logger.info("Connecting to DB using: %s", _redact_conn_str(conn_str))
#         return create_engine(f"mssql+pyodbc:///?odbc_connect={urllib.parse.quote_plus(conn_str)}")

#     driver = os.getenv("DB_DRIVER")
#     server = os.getenv("DB_SERVER")
#     database = os.getenv("DB_NAME")
#     trusted_str = os.getenv("DB_TRUSTED_CONNECTION")
#     uid = os.getenv("DB_UID")
#     pwd = os.getenv("DB_PWD")

#     missing = [
#         name
#         for v, name in zip(
#             [driver, server, database, trusted_str],
#             ["DB_DRIVER", "DB_SERVER", "DB_NAME", "DB_TRUSTED_CONNECTION"],
#         )
#         if not v
#     ]
#     if missing:
#         raise RuntimeError(f"Missing required environment variables: {', '.join(missing)}")

#     trusted = trusted_str.lower() in ("yes", "true", "1")

#     parts = [
#         f"DRIVER={{{driver}}}",
#         f"SERVER={server}",
#         f"DATABASE={database}",
#     ]

#     if trusted:
#         parts.append("Trusted_Connection=yes")
#     else:
#         if not uid or not pwd:
#             raise RuntimeError("DB_UID and DB_PWD must be set if DB_TRUSTED_CONNECTION=no")
#         parts.append(f"UID={uid}")
#         parts.append(f"PWD={pwd}")

#     conn_str = ";".join(parts) + ";"
#     logger.info("Connecting to DB using: %s", _redact_conn_str(conn_str))
#     return create_engine(f"mssql+pyodbc:///?odbc_connect={urllib.parse.quote_plus(conn_str)}")

# # =========================
# # HELPERS
# # =========================
# def truncate_all_text_columns(df: pd.DataFrame, max_len: int = 255) -> tuple[pd.DataFrame, int]:
#     affected = 0
#     for col in df.columns:
#         if col in (EXCEL_ROW_COL,):
#             continue

#         def _trunc(v):
#             nonlocal affected
#             if v is None:
#                 return None
#             sv = str(v)
#             if len(sv) > max_len:
#                 affected += 1
#                 return sv[:max_len]
#             return sv

#         df[col] = df[col].apply(_trunc)

#     return df, affected


# def stop_at_first_blank(df: pd.DataFrame, col: str) -> pd.DataFrame:
#     """
#     Keep rows until the first blank/NULL in `col`. Drops the rest.
#     Treats None, '', whitespace, 'nan', '<NA>' as blank.
#     """
#     if col not in df.columns:
#         return df

#     def is_blank(v):
#         if v is None:
#             return True
#         if pd.isna(v):
#             return True
#         sv = str(v).strip()
#         return sv == "" or sv.lower() == "nan" or sv.upper() == "<NA>"

#     blank_mask = df[col].apply(is_blank)
#     if not blank_mask.any():
#         return df

#     first_blank_pos = blank_mask.values.argmax()  # first True position
#     return df.iloc[:first_blank_pos].copy()


# def normalize_date_yyyy_mm_dd(x):
#     if x is None or pd.isna(x):
#         return None
#     dt = pd.to_datetime(x, errors="coerce")
#     if pd.isna(dt):
#         s = str(x).strip()
#         return None if s == "" else s
#     return dt.strftime("%Y-%m-%d")


# def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
#     if "affiliate" in df.columns:
#         df["affiliate"] = df["affiliate"].apply(lambda x: None if x is None else str(x).strip().upper())

#     for c in ["sales_charge_invoice", "collection_reference"]:
#         if c in df.columns:
#             df[c] = df[c].apply(lambda x: None if x is None else str(x).strip().upper())

#     if "delivery_date" in df.columns:
#         df["delivery_date"] = df["delivery_date"].apply(normalize_date_yyyy_mm_dd)

#     return df

# def coerce_none(v):
#     if v is None or pd.isna(v):
#         return None
#     return v

# # =========================
# # EXCEL NORMALIZATION
# # =========================
# def normalize_one_file(area: str, path: str, sheet) -> tuple[pd.DataFrame, dict]:
#     df = pd.read_excel(path, sheet_name=sheet, header=HEADER_ROW_INDEX, dtype="string")
#     df[EXCEL_ROW_COL] = df.index + HEADER_ROW_INDEX + 2

#     raw_cols = list(df.columns)

#     # ignore helper/junk cols during mapping
#     filtered_raw_cols = []
#     for c in raw_cols:
#         if str(c).strip() == EXCEL_ROW_COL:
#             continue
#         if str(c).strip().upper().startswith("UNNAMED"):
#             continue
#         filtered_raw_cols.append(c)

#     normalized = [norm_header(c) for c in filtered_raw_cols] if CLEAN_HEADERS else [str(c) for c in filtered_raw_cols]
#     aliased = [HEADER_ALIASES.get(c, c) for c in normalized]

#     remarks_seen = 0
#     rename_map = {}
#     unknown_headers = []
#     ignored_headers = []
#     already_mapped = set()

#     for raw_col, canon_excel in zip(filtered_raw_cols, aliased):
#         # remarks_1 / remarks_2 special handling
#         if canon_excel == norm_header("REMARKS"):
#             remarks_seen += 1
#             if remarks_seen == 1:
#                 rename_map[raw_col] = "remarks_1"
#                 already_mapped.add("remarks_1")
#             elif remarks_seen == 2:
#                 rename_map[raw_col] = "remarks_2"
#                 already_mapped.add("remarks_2")
#             else:
#                 ignored_headers.append(raw_col)
#             continue

#         db_col = EXCEL_TO_DB.get(canon_excel)
#         if db_col:
#             if db_col in already_mapped:
#                 ignored_headers.append(raw_col)
#             else:
#                 rename_map[raw_col] = db_col
#                 already_mapped.add(db_col)
#         else:
#             unknown_headers.append(raw_col)

#     df = df.rename(columns=rename_map)

#     df["source_client"] = area
#     df["source_file"] = os.path.basename(path)

#     for c in DB_COLUMNS:
#         if c not in df.columns:
#             df[c] = None

#     # STOP at first blank sales_charge_invoice (prevents trailing blanks)
#     df = stop_at_first_blank(df, "sales_charge_invoice")

#     df = df[DB_COLUMNS + [EXCEL_ROW_COL]]
#     df = df.where(pd.notna(df), None).astype(object)
#     df = df.dropna(how="all")

#     meta = {
#         "file": path,
#         "sheet": sheet,
#         "rows": len(df),
#         "unknown_headers": unknown_headers,
#         "ignored_headers": ignored_headers,
#         "timestamp": datetime.now().isoformat(timespec="seconds"),
#     }
#     return df, meta

# # =========================
# # DB OPS (same flow as CCD distro)
# # =========================
# def clear_table(engine: Engine):
#     """
#     Prefer TRUNCATE (fast). If fails (FK refs), fallback to DELETE.
#     Uses engine.raw_connection() to get a DBAPI (pyodbc) connection.
#     """
#     dbapi_conn = engine.raw_connection()
#     try:
#         cursor = dbapi_conn.cursor()
#         try:
#             cursor.execute(f"TRUNCATE TABLE {SQL_SCHEMA}.[{SQL_TABLE}];")
#             dbapi_conn.commit()
#             logger.info(f"{OK} TRUNCATED {SQL_SCHEMA}.[{SQL_TABLE}]")
#         except pyodbc.Error:
#             dbapi_conn.rollback()
#             cursor.execute(f"DELETE FROM {SQL_SCHEMA}.[{SQL_TABLE}];")
#             dbapi_conn.commit()
#             logger.info(f"{OK} DELETED ALL ROWS in {SQL_SCHEMA}.[{SQL_TABLE}]")
#     finally:
#         dbapi_conn.close()


# def insert_dataframe(engine: Engine, df: pd.DataFrame):
#     """
#     Bulk insert using pyodbc fast_executemany via engine.raw_connection().
#     """
#     dbapi_conn = engine.raw_connection()
#     try:
#         cursor = dbapi_conn.cursor()
#         cursor.fast_executemany = True

#         cols_sql = ", ".join(f"[{c}]" for c in DB_COLUMNS)
#         placeholders = ", ".join(["?"] * len(DB_COLUMNS))
#         insert_sql = f"INSERT INTO {SQL_SCHEMA}.[{SQL_TABLE}] ({cols_sql}) VALUES ({placeholders})"

#         df2 = df.where(pd.notna(df), None).astype(object)

#         # build rows
#         rows = []
#         for _, r in df2.iterrows():
#             rows.append([coerce_none(r[c]) for c in DB_COLUMNS])

#         for i in range(0, len(rows), BATCH_SIZE):
#             cursor.executemany(insert_sql, rows[i : i + BATCH_SIZE])

#         dbapi_conn.commit()
#         logger.info(f"{OK} INSERT OK: rows={len(df2)}")
#     finally:
#         dbapi_conn.close()

# def verify_target(engine: Engine):
#     """
#     Proof kung saan talaga nag-iinsert (server/db) + current rowcount.
#     """
#     dbapi_conn = engine.raw_connection()
#     try:
#         cur = dbapi_conn.cursor()
#         cur.execute("SELECT @@SERVERNAME, DB_NAME()")
#         servername, dbname = cur.fetchone()

#         cur.execute(f"SELECT COUNT(*) FROM {SQL_SCHEMA}.[{SQL_TABLE}]")
#         cnt = cur.fetchone()[0]

#         logger.info(
#             f"{INFO} VERIFY: server=%s | db=%s | table=%s.%s | rowcount=%s",
#             servername, dbname, SQL_SCHEMA, SQL_TABLE, cnt
#         )
#     finally:
#         dbapi_conn.close()

# # =========================
# # FILE GATHER
# # =========================
# def gather_files(area_config):
#     pairs = []
#     for area, cfg in area_config.items():
#         sheet = cfg.get("sheet", 0)
#         for f in cfg.get("files", []):
#             if not os.path.isfile(f):
#                 logger.warning(f"{WARN} File not found: {f}")
#                 continue
#             pairs.append((area, f, sheet))
#     return pairs

# # =========================
# # MAIN
# # =========================
# def main():
#     pairs = gather_files(AREA_CONFIG)
#     if not pairs:
#         logger.error(f"{ERR} No Excel files found. Check AREA_CONFIG.")
#         sys.exit(1)

#     logger.info(f"{INFO} Found %d Excel files.", len(pairs))
#     logger.info(f"{INFO} Sheet: %s", SHEET_NAME)
#     logger.info(f"{INFO} Header row index: %d (Excel row 12)", HEADER_ROW_INDEX)
#     logger.info(f"{INFO} Batch size: %d", BATCH_SIZE)

#     engine = get_db_connection()

#     all_frames = []
#     total_cells_truncated_255 = 0
#     unknown_headers_log = []

#     for idx, (area, path, sheet) in enumerate(pairs, 1):
#         file_name = os.path.basename(path)

#         try:
#             df, meta = normalize_one_file(area, path, sheet)

#             if meta["unknown_headers"]:
#                 unknown_headers_log.append(
#                     {
#                         "timestamp": meta["timestamp"],
#                         "area": area,
#                         "sheet": meta["sheet"],
#                         "file": meta["file"],
#                         "unknown_headers": "; ".join(map(str, meta["unknown_headers"])),
#                     }
#                 )

#             if len(df) == 0:
#                 logger.warning(f"{WARN} [{idx}/{len(pairs)}] SKIP (no rows): {area} | {file_name}")
#                 continue

#             df = normalize_columns(df)

#             if TRUNCATE_ALL_TO_255:
#                 df, affected = truncate_all_text_columns(df, max_len=255)
#                 total_cells_truncated_255 += affected

#             # FINAL SAFETY FILTER: insert only rows with SALES CHARGE INVOICE
#             if "sales_charge_invoice" in df.columns:
#                 df["sales_charge_invoice"] = df["sales_charge_invoice"].apply(
#                     lambda x: None if x is None else str(x).strip().upper()
#                 )
#                 df.loc[df["sales_charge_invoice"] == "", "sales_charge_invoice"] = None

#                 # stop at first blank (trailing blanks)
#                 df = stop_at_first_blank(df, "sales_charge_invoice")

#                 # ensure ALL rows kept have value
#                 df = df[df["sales_charge_invoice"].notna()].copy()

#             all_frames.append(df)

#             logger.info(f"{OK} [{idx}/{len(pairs)}] LOADED: {area} | {file_name} rows={len(df)}")

#         except Exception as e:
#             logger.error(f"{ERR} [{idx}/{len(pairs)}] ERROR: {area} | {path} : {e}")

#     if not all_frames:
#         logger.error(f"{ERR} No rows loaded from any file. Exiting.")
#         engine.dispose()
#         sys.exit(1)

#     # Combine all data (ALL rows, no dedupe)
#     big = pd.concat(all_frames, ignore_index=True)

#     # remove helper
#     if EXCEL_ROW_COL in big.columns:
#         big = big.drop(columns=[EXCEL_ROW_COL])

#     # Clear table then insert
#     clear_table(engine)
#     insert_dataframe(engine, big)

#     # proof log
#     verify_target(engine)

#     engine.dispose()

#     if unknown_headers_log:
#         out_dir = "./logs"
#         os.makedirs(out_dir, exist_ok=True)
#         out = os.path.join(out_dir, f"unknown_headers_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv")
#         pd.DataFrame(unknown_headers_log).to_csv(out, index=False, encoding="utf-8-sig")
#         logger.warning(f"{WARN} Unknown headers logged to: {out}")
#     else:
#         logger.info(f"{OK} No unknown headers found.")

#     logger.info(f"{INFO} DONE. Total rows inserted: %d", len(big))
#     logger.info(f"{INFO} DONE. Total cells truncated to 255: %d", total_cells_truncated_255)

# if __name__ == "__main__":
#     main()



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

SQL_SCHEMA = "dbo"
SQL_TABLE = "CCD_premium_collections_2025-2026"
BATCH_SIZE = 1000

SHEET_NAME = "DATA SOURCE"
HEADER_ROW_INDEX = 11  
CLEAN_HEADERS = True
TRUNCATE_ALL_TO_255 = False  

EXCEL_ROW_COL = "__excel_row__"

YEARS = [2025, 2026] 
BASE_DIR = (
    r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC"
    r"\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING"
    r"\PREMIUM ACCOUNTS"
)

def dashboard_path(client_name: str, year: int) -> str:
    filename = f"{client_name} DASHBOARD {year}.xlsx"
    return os.path.join(BASE_DIR, str(year), filename)

def build_files(client_name: str) -> list[str]:
    return [dashboard_path(client_name, y) for y in YEARS]

AREA_CONFIG = {
    "GENERIKA DRUGSTORE": {"sheet": SHEET_NAME, "files": build_files("GENERIKA DRUGSTORE")},
    "SOUTHSTAR DRUG": {"sheet": SHEET_NAME, "files": build_files("SOUTHSTAR DRUG")},
    "TGP PHARMA": {"sheet": SHEET_NAME, "files": build_files("TGP PHARMA")},
}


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

def norm_header(h: str) -> str:
    """
    Normalize header names AND handle pandas duplicates like 'REMARKS.1'.
    """
    if h is None:
        return ""
    s = str(h).replace("\u00a0", " ")
    s = s.replace('"', "").replace("'", "").strip()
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
    return df.iloc[:first_blank_pos].copy()

def normalize_date_yyyy_mm_dd(x):
    if x is None or pd.isna(x):
        return None
    dt = pd.to_datetime(x, errors="coerce")
    if pd.isna(dt):
        s = str(x).strip()
        return None if s == "" else s
    return dt.strftime("%Y-%m-%d")

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    if "affiliate" in df.columns:
        df["affiliate"] = df["affiliate"].apply(lambda x: None if x is None else str(x).strip().upper())

    for c in ["sales_charge_invoice", "collection_reference"]:
        if c in df.columns:
            df[c] = df[c].apply(lambda x: None if x is None else str(x).strip().upper())

    if "delivery_date" in df.columns:
        df["delivery_date"] = df["delivery_date"].apply(normalize_date_yyyy_mm_dd)

    return df

def coerce_none(v):
    if v is None or pd.isna(v):
        return None
    return v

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
        # remarks_1 / remarks_2 special handling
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
    """
    Prefer TRUNCATE (fast). If fails (FK refs), fallback to DELETE.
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
    """
    Proof kung saan talaga nag-iinsert (server/db) + current rowcount.
    """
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
# FILE GATHER
# =========================
def gather_files(area_config, strict: bool = True):
    pairs = []
    missing = []
    for area, cfg in area_config.items():
        sheet = cfg.get("sheet", 0)
        for f in cfg.get("files", []):
            if not os.path.isfile(f):
                missing.append(f)
                continue
            pairs.append((area, f, sheet))

    if strict and missing:
        raise FileNotFoundError("Missing Excel files:\n" + "\n".join(missing))

    return pairs

# =========================
# MAIN
# =========================
def main():
    try:
        pairs = gather_files(AREA_CONFIG, strict=True)  # strict: dapat present ang 2025 and 2026
    except FileNotFoundError as e:
        logger.error(f"{ERR} {e}")
        sys.exit(1)

    if not pairs:
        logger.error(f"{ERR} No Excel files found. Check AREA_CONFIG.")
        sys.exit(1)

    logger.info(f"{INFO} Found %d Excel files.", len(pairs))
    logger.info(f"{INFO} Sheet: %s", SHEET_NAME)
    logger.info(f"{INFO} Header row index: %d (Excel row 12)", HEADER_ROW_INDEX)
    logger.info(f"{INFO} Batch size: %d", BATCH_SIZE)
    logger.info(f"{INFO} Years consolidated: %s", ", ".join(map(str, YEARS)))

    engine = get_db_connection()

    all_frames = []
    total_cells_truncated_255 = 0
    unknown_headers_log = []

    for idx, (area, path, sheet) in enumerate(pairs, 1):
        file_name = os.path.basename(path)

        try:
            df, meta = normalize_one_file(area, path, sheet)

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

            df = normalize_columns(df)

            if TRUNCATE_ALL_TO_255:
                df, affected = truncate_all_text_columns(df, max_len=255)
                total_cells_truncated_255 += affected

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

            logger.info(f"{OK} [{idx}/{len(pairs)}] LOADED: {area} | {file_name} rows={len(df)}")

        except Exception as e:
            logger.error(f"{ERR} [{idx}/{len(pairs)}] ERROR: {area} | {path} : {e}")

    if not all_frames:
        logger.error(f"{ERR} No rows loaded from any file. Exiting.")
        engine.dispose()
        sys.exit(1)

    # Combine all data (ALL rows, no dedupe)
    big = pd.concat(all_frames, ignore_index=True)

    # remove helper
    if EXCEL_ROW_COL in big.columns:
        big = big.drop(columns=[EXCEL_ROW_COL])

    # Clear table then insert (table will contain consolidated 2025+2026 after run)
    clear_table(engine)
    insert_dataframe(engine, big)

    # proof log
    verify_target(engine)

    engine.dispose()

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
