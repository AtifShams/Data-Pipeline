import os
import re
import sys
from typing import Any, Dict, List, Optional

import pyodbc
import gspread
from dotenv import load_dotenv
from google.auth.exceptions import GoogleAuthError


def load_config() -> Dict[str, str]:
    """Load configuration from environment variables (optionally via .env)."""
    load_dotenv()

    config_keys = [
        "GOOGLE_APPLICATION_CREDENTIALS",
        "GOOGLE_SHEET_ID",
        "GOOGLE_SHEET_RANGE",
        "SQLSERVER_HOST",
        "SQLSERVER_DB",
        "SQLSERVER_USER",
        "SQLSERVER_PASSWORD",
    ]

    config: Dict[str, str] = {}
    missing: List[str] = []

    for key in config_keys:
        value = os.getenv(key)
        if not value:
            missing.append(key)
        else:
            config[key] = value

    config["SQLSERVER_DRIVER"] = os.getenv("SQLSERVER_DRIVER", "ODBC Driver 17 for SQL Server")

    if missing:
        raise RuntimeError(f"Missing required environment variables: {', '.join(missing)}")

    cred_path = config["GOOGLE_APPLICATION_CREDENTIALS"]
    if not os.path.isfile(cred_path):
        raise RuntimeError(f"GOOGLE_APPLICATION_CREDENTIALS file not found at: {cred_path}")

    os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = cred_path

    return config


def fetch_sheet_data(config: Dict[str, str]) -> List[List[str]]:
    """Authenticate with Google Sheets via service account and fetch all rows."""
    try:
        gc = gspread.service_account(filename=config["GOOGLE_APPLICATION_CREDENTIALS"])
    except GoogleAuthError as exc:
        raise RuntimeError(f"Failed to authenticate with Google Sheets: {exc}") from exc

    sh = gc.open_by_key(config["GOOGLE_SHEET_ID"])
    worksheet_name = config["GOOGLE_SHEET_RANGE"]
    try:
        ws = sh.worksheet(worksheet_name)
    except gspread.WorksheetNotFound as exc:
        raise RuntimeError(f"Worksheet '{worksheet_name}' not found in Google Sheet.") from exc

    rows: List[List[str]] = ws.get_all_values()
    if not rows:
        raise RuntimeError("Google Sheet appears to be empty.")

    return rows


def normalize_column_name(header: str, existing: List[str]) -> str:
    """Turn a header string into a SQL-safe column name and ensure uniqueness."""
    col = header.strip()
    if not col:
        col = "column"

    col = re.sub(r"\s+", "_", col)
    col = re.sub(r"[^\w_]", "", col)

    if not col:
        col = "column"

    base = col
    i = 1
    while col.lower() in (e.lower() for e in existing):
        col = f"{base}_{i}"
        i += 1

    return col


def looks_like_int(value: str) -> bool:
    return re.fullmatch(r"[+-]?\d+", value) is not None


def looks_like_decimal(value: str) -> bool:
    return re.fullmatch(r"[+-]?\d+(\.\d+)?", value) is not None


def extract_percentage(value: str) -> Optional[str]:
    """Extract an integer percentage from a string like '75%' or '75% complete'. Returns '75%' format (clamped to 0-100)."""
    if not value:
        return None
    match = re.search(r"(\d+)", value)
    if not match:
        return None
    try:
        pct = int(match.group(1))
        pct = max(0, min(100, pct))  # clamp to 0-100
        return f"{pct}%"  # Return as string with % sign
    except ValueError:
        return None


def is_truthy_checkbox_value(value: str) -> bool:
    v = value.strip().lower()
    return v in {"true", "1", "y", "yes"} or v in {"✓", "✔"}


def is_falsy_checkbox_value(value: str) -> bool:
    v = value.strip().lower()
    return v in {"false", "0", "n", "no"}


def infer_sql_schema(
    headers: List[str],
    data_rows: List[List[str]],
    sample_limit: int = 100,
) -> List[Dict[str, Any]]:
    """Infer SQL Server column definitions from headers and data."""
    num_cols = len(headers)
    col_names: List[str] = []
    for h in headers:
        col_names.append(normalize_column_name(h, col_names))

    samples: List[List[str]] = [[] for _ in range(num_cols)]
    for row in data_rows[:sample_limit]:
        for idx in range(num_cols):
            if idx < len(row):
                val = row[idx]
            else:
                val = ""
            if val not in (None, ""):
                samples[idx].append(str(val))

    schema: List[Dict[str, Any]] = []

    for idx, header in enumerate(headers):
        col_name = col_names[idx]
        col_samples = samples[idx]

        is_qr_progress = header.strip().lower() == "qr progress"

        is_checkbox = False
        if col_samples:
            checkbox_like = True
            for s in col_samples:
                s_clean = s.strip().lower()
                if s_clean in {"true", "false", "1", "0", "y", "n", "yes", "no"}:
                    continue
                if s_clean in {"✓", "✔"}:
                    continue
                checkbox_like = False
                break
            is_checkbox = checkbox_like

        sql_type = "NVARCHAR(255)"

        if is_checkbox:
            sql_type = "VARCHAR(10)"
        elif is_qr_progress:
            sql_type = "VARCHAR(10)"  # Store as "75%" format instead of INT
        elif col_samples:
            if all(looks_like_int(s.strip()) for s in col_samples):
                sql_type = "BIGINT"
            elif all(looks_like_decimal(s.strip()) for s in col_samples):
                sql_type = "DECIMAL(18,2)"
            else:
                sql_type = "NVARCHAR(255)"
        else:
            sql_type = "NVARCHAR(255)"

        schema.append(
            {
                "header": header,
                "name": col_name,
                "sql_type": sql_type,
                "is_checkbox": is_checkbox,
                "is_qr_progress": is_qr_progress,
            }
        )

    return schema


def build_create_table_sql(table_name: str, schema: List[Dict[str, Any]]) -> str:
    """Build a CREATE TABLE statement for SQL Server."""
    columns_sql_parts = []
    for col in schema:
        col_name = col["name"]
        col_type = col["sql_type"]
        columns_sql_parts.append(f"[{col_name}] {col_type} NULL")

    columns_sql = ",\n    ".join(columns_sql_parts)
    return f"CREATE TABLE [{table_name}] (\n    {columns_sql}\n);"


def get_sql_connection(config: Dict[str, str]) -> pyodbc.Connection:
    """Open a connection to SQL Server using pyodbc."""
    driver = config["SQLSERVER_DRIVER"]
    server = config["SQLSERVER_HOST"]
    database = config["SQLSERVER_DB"]
    user = config["SQLSERVER_USER"]
    password = config["SQLSERVER_PASSWORD"]

    conn_str = (
        f"DRIVER={{{driver}}};"
        f"SERVER={server};"
        f"DATABASE={database};"
        f"UID={user};"
        f"PWD={password};"
        "TrustServerCertificate=yes;"
    )

    try:
        conn = pyodbc.connect(conn_str)
    except pyodbc.Error as exc:
        if "IM002" in str(exc) or "Data source name not found" in str(exc):
            hint = (
                " No SQL Server ODBC driver found. Install one from Microsoft, or set SQLSERVER_DRIVER in .env to an installed driver. "
                f"Drivers found on this machine: {pyodbc.drivers()!r}. "
                "Common names: 'ODBC Driver 17 for SQL Server', 'ODBC Driver 18 for SQL Server'."
            )
            raise RuntimeError(f"Failed to connect to SQL Server: {exc}.{hint}") from exc
        raise RuntimeError(f"Failed to connect to SQL Server: {exc}") from exc

    return conn


def ensure_table_exists(
    conn: pyodbc.Connection,
    table_name: str,
    schema: List[Dict[str, Any]],
    truncate_if_exists: bool = True,
) -> None:
    """Ensure the target table exists; create it if not; truncate if it exists (preserves table structure)."""
    with conn.cursor() as cur:
        cur.execute(
            """
            SELECT 1
            FROM INFORMATION_SCHEMA.TABLES
            WHERE TABLE_NAME = ? AND TABLE_SCHEMA = 'dbo'
            """,
            (table_name,),
        )
        exists = cur.fetchone() is not None

        if not exists:
            create_sql = build_create_table_sql(table_name, schema)
            cur.execute(create_sql)
            conn.commit()
        else:
            # Truncate table instead of drop+recreate to preserve structure
            cur.execute(f"TRUNCATE TABLE [dbo].[{table_name}];")
            conn.commit()


def transform_cell(value: str, col_schema: Dict[str, Any]) -> Any:
    """Transform a single cell according to its column schema."""
    if value is None:
        return None

    value_str = str(value).strip()
    if value_str == "":
        return None

    if col_schema["is_checkbox"]:
        if is_truthy_checkbox_value(value_str):
            return "Yes"
        if is_falsy_checkbox_value(value_str):
            return "No"
        return "Yes"

    if col_schema["is_qr_progress"]:
        return extract_percentage(value_str)

    sql_type = col_schema["sql_type"]
    if sql_type in ("INT", "BIGINT"):
        try:
            val = float(value_str)
            if val != int(val):
                val = int(round(val))
            else:
                val = int(val)
            if sql_type == "INT":
                if val < -2147483648 or val > 2147483647:
                    return None
            return val
        except (ValueError, OverflowError):
            return None
    if sql_type.startswith("DECIMAL"):
        try:
            val = float(value_str)
            return round(val, 2)
        except (ValueError, OverflowError):
            return None

    return value_str


def transform_rows(
    data_rows: List[List[str]],
    schema: List[Dict[str, Any]],
) -> List[List[Any]]:
    """Transform all data rows according to the schema."""
    transformed: List[List[Any]] = []
    num_cols = len(schema)

    # Find QR_status column index (if exists) to check for "Not Started" rows
    qr_status_idx = None
    for idx, col in enumerate(schema):
        header_lower = col["header"].strip().lower()
        name_lower = col["name"].strip().lower()
        # Match "QR status", "QR_status", "QR Status", etc.
        if ("status" in header_lower and "qr" in header_lower) or name_lower == "qr_status":
            qr_status_idx = idx
            break

    # Skip rows that are mostly empty, but keep "Not Started" rows
    min_populated = int(os.getenv("MIN_POPULATED_COLUMNS", "3"))
    for row in data_rows:
        new_row: List[Any] = []
        for idx in range(num_cols):
            if idx < len(row):
                cell = row[idx]
            else:
                cell = None
            new_row.append(transform_cell(cell, schema[idx]))
        
        non_null_count = sum(1 for v in new_row if v is not None)
        
        # Keep row if it meets minimum populated columns OR if QR_status contains "Not Started"
        should_keep = non_null_count >= min_populated
        if not should_keep and qr_status_idx is not None:
            qr_status_value = new_row[qr_status_idx] if qr_status_idx < len(new_row) else None
            if qr_status_value and "not started" in str(qr_status_value).strip().lower():
                should_keep = True
        
        if should_keep:
            transformed.append(new_row)

    return transformed


def insert_rows(
    conn: pyodbc.Connection,
    table_name: str,
    schema: List[Dict[str, Any]],
    rows: List[List[Any]],
) -> None:
    """Insert all transformed rows into the target table."""
    if not rows:
        return

    col_names = [col["name"] for col in schema]
    placeholders = ", ".join(["?"] * len(col_names))

    insert_sql = (
        f"INSERT INTO [dbo].[{table_name}] "
        f"([{'], ['.join(col_names)}]) "
        f"VALUES ({placeholders});"
    )

    with conn.cursor() as cur:
        cur.fast_executemany = True
        cur.executemany(insert_sql, rows)
    conn.commit()


def main() -> None:
    try:
        config = load_config()
    except Exception as exc:
        print(f"Configuration error: {exc}", file=sys.stderr)
        sys.exit(1)

    try:
        rows = fetch_sheet_data(config)
    except Exception as exc:
        print(f"Error fetching sheet data: {exc}", file=sys.stderr)
        sys.exit(1)

    if len(rows) < 2:
        print("Sheet has no data rows (only headers). Nothing to insert.", file=sys.stderr)
        sys.exit(0)

    headers = rows[0]
    data_rows = rows[1:]

    schema = infer_sql_schema(headers, data_rows)
    transformed_rows = transform_rows(data_rows, schema)

    table_name = "QRRetailers"
    try:
        conn = get_sql_connection(config)
    except Exception as exc:
        print(f"Database connection error: {exc}", file=sys.stderr)
        sys.exit(1)

    try:
        ensure_table_exists(conn, table_name, schema, truncate_if_exists=True)
        insert_rows(conn, table_name, schema, transformed_rows)
    except Exception as exc:
        print(f"Database operation error: {exc}", file=sys.stderr)
        conn.close()
        sys.exit(1)

    conn.close()
    print(f"Successfully loaded {len(transformed_rows)} rows into {table_name}.")


if __name__ == "__main__":
    main()
