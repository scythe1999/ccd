import pandas as pd
import logging
import sqlalchemy
from sqlalchemy import text, create_engine
import urllib
import re
import os
import logging
import pyodbc
EXCEL_PATH = r"C:\Users\JUNWILL CANTILA\OneDrive - BRIGADA DISTRIBUTIONS INC\BHC Shared Folder - COLLECTION TARGET AND REMITTANCE MONITORING\.CONSOLIDATED\COLLECTION TARGET-OVERALL - v.2 copy.xlsx"
SHEET_NAME = "CONSOLIDATED REPORT"
TABLE_NAME = "CCD_ConsolidatedReport"
BATCH_SIZE = 1000


logging.basicConfig(
    level=logging.INFO, 
    format="%(asctime)s [%(levelname)s] %(message)s"
    )
logger = logging.getLogger("fb_insights")

def _redact_conn_str(conn_str: str) -> str:
    """Redact sensitive parts for safe logging."""
    s = re.sub(r"(PWD|PASSWORD)=([^;]+)", r"\1=***", conn_str, flags=re.IGNORECASE)
    s = re.sub(r"(UID)=([^;]+)", r"\1=***", s, flags=re.IGNORECASE)
    return s


def get_db_connection() -> sqlalchemy.Engine:
    """
    Build a secure DB connection string using SQLAlchemy.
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

    missing = [name for v, name in zip(
        [driver, server, database, trusted_str],
        ["DB_DRIVER", "DB_SERVER", "DB_NAME", "DB_TRUSTED_CONNECTION"]
    ) if not v]

    if missing:
        raise RuntimeError(f"Missing required environment variables: {', '.join(missing)}")

    trusted = trusted_str.lower() in ("yes", "true", "1")

    parts = [
        f"DRIVER={{%s}}" % driver,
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


def clean_special_chars(df: pd.DataFrame) -> pd.DataFrame:
    """Remove all special characters but keep letters, numbers, spaces, .,-/, and parentheses."""
    return df.apply(lambda col: col.map(
        lambda x: re.sub(r"[^a-zA-Z0-9\s\.\-/,()]", "", x) if isinstance(x, str) else x
    ))



def deduplicate_columns(columns: list[str]) -> list[str]:
    """Deduplicate column names."""
    seen = {}
    new_cols = []
    for col in columns:
        col = col.strip()
        if col not in seen:
            seen[col] = 0
            new_cols.append(col)
        else:
            seen[col] += 1
            new_cols.append(f"{col}_{seen[col]}")
    return new_cols

def ensure_table_exists(engine: sqlalchemy.Engine, table_name: str):
    """Create table with IDENTITY PK if it does not exist."""
    with engine.connect() as conn:
        conn.execute(text(f"""
            IF NOT EXISTS (
                SELECT * FROM sysobjects WHERE name='{table_name}' AND xtype='U'
            )
            CREATE TABLE {table_name} (id INT IDENTITY(1,1) PRIMARY KEY);
        """))
        conn.commit()

def alter_columns_to_max(engine: sqlalchemy.Engine, table_name: str):
    """Alter all existing NVARCHAR columns to NVARCHAR(MAX)."""
    with engine.connect() as conn:
        result = conn.execute(text(f"""
            SELECT COLUMN_NAME, CHARACTER_MAXIMUM_LENGTH
            FROM INFORMATION_SCHEMA.COLUMNS
            WHERE TABLE_NAME = '{table_name}' AND DATA_TYPE='nvarchar'
        """))
        for col, length in result.fetchall():
            if length != -1:
                logging.info(f"Altering column '{col}' to NVARCHAR(MAX)")
                conn.execute(text(f'ALTER TABLE "{table_name}" ALTER COLUMN "{col}" NVARCHAR(MAX)'))
        conn.commit()

def add_missing_columns(engine: sqlalchemy.Engine, df: pd.DataFrame, table_name: str):
    """Add any columns from DataFrame that are missing in SQL table."""
    with engine.connect() as conn:
        result = conn.execute(text(f"""
            SELECT COLUMN_NAME
            FROM INFORMATION_SCHEMA.COLUMNS
            WHERE TABLE_NAME = '{table_name}'
        """))
        existing_columns = {row[0] for row in result.fetchall()}

        for col in df.columns:
            if col not in existing_columns:
                logging.info(f"Adding missing column: '{col}'")
                conn.execute(text(f'ALTER TABLE "{table_name}" ADD "{col}" NVARCHAR(MAX)'))
        conn.commit()

def load_excel_to_sql(
    excel_path: str,
    sheet_name: str,
    table_name: str,
    engine: sqlalchemy.Engine,
    truncate: bool = False,
    batch_size: int = 100,
):
    """Load Excel sheet into SQL Server with all columns as string and cleaned."""
    
    df = pd.read_excel(excel_path, sheet_name=sheet_name, skiprows=2)

    original_cols = df.columns.tolist()
    df.columns = deduplicate_columns(original_cols)
    for old, new in zip(original_cols, df.columns):
        if old != new:
            logging.warning(f"Renamed duplicate column: '{old}' -> '{new}'")

    df = df.astype(str).where(df.notnull(), None)

    df = clean_special_chars(df)

    ensure_table_exists(engine, table_name)

    alter_columns_to_max(engine, table_name)

    add_missing_columns(engine, df, table_name)

    with engine.begin() as conn:
        if truncate:
            logging.info(f"Truncating table '{table_name}'...")
            conn.execute(text(f"TRUNCATE TABLE {table_name}"))

    logging.info(f"Inserting {len(df)} rows into '{table_name}' in batches of {batch_size}...")
    df.to_sql(table_name, engine, if_exists="append", index=False, chunksize=batch_size)
    logging.info("Data load complete.")

if __name__ == "__main__":
    engine = get_db_connection()
    load_excel_to_sql(EXCEL_PATH, SHEET_NAME, TABLE_NAME, engine, truncate=True, batch_size=BATCH_SIZE)
