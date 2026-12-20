
from __future__ import annotations

import json
import logging
import os
import re
import shutil
import tempfile
import time

from datetime import datetime
from io import StringIO
from pathlib import Path

import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import load_workbook


# ============================================================
# 1. CONFIGURATION
# ============================================================

BASE_DIR = Path(
    r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd"
    r"\Documents\WeeklyReportAutomation"
)

MASTER_FILE = BASE_DIR / "Quotes_and_Undebited.xlsx"

INCOMING_DIR = BASE_DIR / "incoming_emails"
PROCESSED_DIR = BASE_DIR / "processed_emails"
FAILED_DIR = BASE_DIR / "failed_emails"
LOG_DIR = BASE_DIR / "logs"

BRANCH_SHEET = "Branch Mapping"
QUOTE_SHEET = "Major Quote Headers"
UNDEBITED_SHEET = "Undebited Headers"
IMPORT_LOG_SHEET = "IMPORT_LOG"
EXCEPTIONS_SHEET = "EXCEPTIONS"

# Set True to create a backup before each workbook update.
CREATE_BACKUP = True

# Number of times to retry a workbook save if OneDrive or Excel
# temporarily locks the file.
SAVE_RETRIES = 3

# Configure logging.
LOG_DIR.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[
        logging.FileHandler(
            LOG_DIR / "email_import.log",
            encoding="utf-8"
        ),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)


# ============================================================
# 2. COLUMN NAME NORMALIZATION
# ============================================================

def normalize_column(value):
    """Convert different spellings of a column name to one form."""

    value = str(value).strip().upper()
    value = value.replace("\xa0", " ")
    value = value.replace("&", " AND ")

    # Normalize currency symbols and common separators.
    value = value.replace("₦", " N ")
    value = value.replace("$", " USD ")
    value = value.replace("€", " EURO ")

    value = re.sub(r"[^A-Z0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def clean_dataframe(df):
    """Clean a table and remove serial-number columns."""

    df = df.copy()
    # Promote first row to header when all
    # extracted column names are identical

    if len(set(map(str, df.columns))) <= 2:

        if not df.empty:

            df.columns = (
                df.iloc[0]
                .astype(str)
                .str.strip()
            )

            df = (
                df.iloc[1:]
                .reset_index(drop=True)
            )

    # Some HTML tables contain their column headings as the
    # first ordinary row rather than as actual HTML headers.
    if len(df.columns) == 0:
        raise ValueError("The extracted table has no columns.")

    if all(
        isinstance(col, int)
        or str(col).startswith("Unnamed:")
        for col in df.columns
    ):
        if df.empty:
            raise ValueError("The extracted table is empty.")

        df.columns = df.iloc[0].astype(str).str.strip()
        df = df.iloc[1:].reset_index(drop=True)
        # ---------------------------------------------------
    # Some branches place a title row across the table
    # and the real column headers appear in the first row.
    # Example:
    #
    # MAJOR QUOTES FOR THE WEEK - ₦548,161,815
    # -----------------------------------------
    # Insured | Class | Broker | Premium
    #
    # Detect that pattern and promote row 1
    # to the header.
    # ---------------------------------------------------

    title_patterns = [
        "MAJOR QUOTE",
        "MAJOR QUOTES",
        "NEW QUOTES",
        "QUOTATION",
        "UNDEBITED",
        "UNDEBITED TRANSACTIONS",
        "UNDEBITED TRANSACTION",
        "GROUP LIFE",
        "RENEWAL"
    ]

    column_text = " ".join(
        str(col).upper()
        for col in df.columns
    )

    if any(
        pattern in column_text
        for pattern in title_patterns
    ):

        if not df.empty:

            df.columns = (
                df.iloc[0]
                .astype(str)
                .str.strip()
            )

            df = (
                df.iloc[1:]
                .reset_index(drop=True)
            )
    df.columns = [str(col).strip() for col in df.columns]

    # Remove repeated header rows sometimes embedded in the data.
    normalized_headers = [
        normalize_column(col) for col in df.columns
    ]

    if not df.empty:
        first_row = [
            normalize_column(value) for value in df.iloc[0].tolist()
        ]

        if first_row == normalized_headers:
            df = df.iloc[1:].reset_index(drop=True)

    # Remove serial-number columns regardless of capitalization.
    serial_names = {
        "SN", "S N", "SNO", "S NO",
        "SERIAL NO", "SERIAL NUMBER"
    }

    drop_cols = [
        col for col in df.columns
        if normalize_column(col) in serial_names
    ]

    df = df.drop(columns=drop_cols, errors="ignore")

    # Remove completely empty rows and columns.
    df = df.dropna(axis=0, how="all")
    df = df.dropna(axis=1, how="all")

    return df.reset_index(drop=True)


# ============================================================
# 3. CANONICAL COLUMN NAMES
# ============================================================

QUOTE_RENAME = {

    "INSURED": "INSURED",

    "NSURED": "INSURED",

    "INSURED NAME": "INSURED",

    "PROPOSER": "INSURED",

    "PROSPECT": "INSURED",

    "CLIENT NAME": "INSURED",

    "CLASS": "POLICY_CLASS",

    "POLICY CLASS": "POLICY_CLASS",

    "INTERMEDIARIES": "BROKER",

    "INTERMEDIARY": "BROKER",

    "BROKER": "BROKER",

    "BROKERS": "BROKER",

    "BROKER AGENT": "BROKER",

    "AGENT": "BROKER",

    "STATUS": "STATUS",

    "REMARK COMMENT": "STATUS",

    "COMMENT": "STATUS",

    "POLICY NUMBER": "POLICY_NUMBER",
    
    "POLICY NO": "POLICY_NUMBER",
    
    "POLICY_NO": "POLICY_NUMBER",

    "PREMIUM N": "PREMIUM_NGN",

    "PREMIUM NGN": "PREMIUM_NGN",

    "PREMIUM": "PREMIUM_NGN",

    "PREMIUM USD": "PREMIUM_USD",

    "PREMIUM EURO": "PREMIUM_EURO"
}

UNDEBITED_RENAME = {

    "INSURED": "INSURED",

    "NSURED": "INSURED",

    "INSURED NAME": "INSURED",

    "INTERMEDIARY": "BROKER",

    "INTERMEDIARIES": "BROKER",

    "INTERMIDIARIES": "BROKER",

    "BROKER": "BROKER",

    "AGENT": "BROKER",

    "POLICY CLASS": "POLICY_CLASS",

    "CLASS": "POLICY_CLASS",

    "PREMIUM": "PREMIUM_NGN",

    "AMOUNT N": "PREMIUM_NGN",

    "AMOUNT NGN": "PREMIUM_NGN",

    "AMOUNT USD": "PREMIUM_USD",

    "AMOUNT $": "PREMIUM_USD",

    "TRANS TYPE": "TRANSACTION_TYPE",

    "TRNS TYPE": "TRANSACTION_TYPE",

    "TYPE": "TRANSACTION_TYPE",

    "TRANSACTION TYPE": "TRANSACTION_TYPE",

    "STATUS": "STATUS",

    "REQUEST DATE": "DATE_SHARED",

    "DATE": "DATE_SHARED",

    "DATE SHARED": "DATE_SHARED",

    "DATE OF INSTRUCTIONS": "DATE_SHARED",

    "TRANSACTION DATE": "DATE_SHARED"
}

AUDIT_COLUMNS = [
    "REPORTING_DATE",
    "BRANCH",
    "REGION",
    "SOURCE_EMAIL",
]

REQUIRED_QUOTE_COLUMNS = {
    "INSURED",
    "POLICY_CLASS",
    "BROKER"
}

REQUIRED_UNDEBITED_COLUMNS = {
    "INSURED",
    "BROKER",
    "POLICY_CLASS",
    "TRANSACTION_TYPE"
}

def apply_canonical_columns(df, rename_map):
    """Normalize source headers and apply standard names."""

    df = df.copy()

    normalized_map = {
        normalize_column(old): new
        for old, new in rename_map.items()
    }

    df.columns = [
        normalized_map.get(normalize_column(col), str(col).strip())
        for col in df.columns
    ]

    # The reporting fields are populated separately.
    df.columns = [
        str(col).strip().upper()
        if normalize_column(col) in {
            "REPORTING DATE", "BRANCH", "REGION", "SOURCE EMAIL"
        }
        else col
        for col in df.columns
    ]

    return df

def validate_required_columns(
    dataframe,
    required_columns,
    table_name
):

    missing = required_columns - set(dataframe.columns)

    if missing:

        logger.warning(
            "%s missing columns: %s",
            table_name,
            sorted(missing)
        )

        for column in missing:

            dataframe[column] = None

    return dataframe
# ============================================================
# 4. IDENTIFY THE TWO TARGET HTML TABLES
# ============================================================

def get_table_context(table):
    """
    Read the table caption and nearby headings/text.

    This helps identify tables when the report title is outside
    the HTML table itself.
    """

    parts = []

    caption = table.find("caption")
    if caption:
        parts.append(caption.get_text(" ", strip=True))

    for previous in table.find_all_previous(
        ["h1", "h2", "h3", "h4", "b", "strong", "p", "div"],
        limit=8
    ):
        text = previous.get_text(" ", strip=True)

        if text:
            parts.append(text)

    return " ".join(parts).upper()

def promote_report_headers(df):
    """Identify actual column headers beneath a report title."""

    df = df.copy()

    expected_headers = {
        "INSURED",
        "INSURED NAME",
        "NSURED NAME",
        "PROSPECT",
        "PROPOSER",
        "CLASS",
        "POLICY CLASS",
        "INTERMEDIARIES",
        "INTERMEDIARY",
        "BROKER",
        "BROKER AGENT",
        "TRANSACTION TYPE",
        "TRNS TYPE",
        "AMOUNT N",
        "PREMIUM N",
    }

    current_headers = {
        normalize_column(col)
        for col in df.columns
    }

    # Keep existing headers if already correctly identified.
    if len(current_headers & expected_headers) >= 2:
        return df

    # Search the first four rows for actual column headings.
    for row_index in range(min(4, len(df))):

        candidate = [
            str(value).strip()
            for value in df.iloc[row_index].tolist()
        ]

        matches = {
            normalize_column(value)
            for value in candidate
        } & expected_headers

        if len(matches) >= 2:
            df.columns = candidate
            df = df.iloc[row_index + 1:].reset_index(drop=True)
            return df

    return df

def read_html_table(table):
    """Convert one HTML table into a cleaned DataFrame."""

    frames = pd.read_html(StringIO(str(table)))

    if not frames:
        raise ValueError("Could not read an HTML table.")

    df = promote_report_headers(frames[0])

    return clean_dataframe(df)


def score_table(df, context, target):
    """Score how likely a table is to be a requested report table."""

    headers = {
        normalize_column(col) for col in df.columns
    }

    if target == "quote":
        title_terms = [

            "MAJOR QUOTE",

            "MAJOR QUOTES",

            "MAJOR QUOTES FOR THE WEEK",

            "MAJOR QUOTES (NEW BUSINESS)",

            "MAJOR NEW QUOTES",

            "NEW QUOTES",

            "QUOTES",

            "QUOTATION",

            "QUOTE FOR THE WEEK"
        ]
        expected = {
            "PROPOSER", "INSURED", "CLASS",
            "POLICY CLASS", "INTERMEDIARIES",
            "PREMIUM N", "PREMIUM USD"
        }

    else:
        title_terms = [
            
            "UNDEBITED TRANSACTIONS",

            "UNDEBITED TRANSACTION",

            "UNDEBITED",

            "PENDING DEBITS"
        ]
        expected = {
            "POLICY CLASS",
            "INTERMEDIARIES",
            "INTERMEDIARY",
            "AMOUNT N",
            "AMOUNT USD",
            "TRANSACTION TYPE",
            "TRANS TYPE",
            "DATE OF INSTRUCTIONS",
            "REQUEST DATE",
            "INSURED NAME",
            "PREMIUM",
            "STATUS"
        }

    score = 0

    # Explicit table titles receive the strongest weight.
    if any(term in context for term in title_terms):
        score += 10

    score += len(headers.intersection(expected)) * 2

    # A matching table must have recognizable columns.
    if target == "quote":
        if headers.intersection({"PROPOSER", "INSURED"}):
            score += 3
        if headers.intersection({"PREMIUM N", "PREMIUM USD"}):
            score += 3

    else:
        if headers.intersection({"AMOUNT N", "AMOUNT USD", "PREMIUM"}):
            score += 3
        if headers.intersection(
            {
                "TRANSACTION TYPE",
                "TRANS TYPE"
            }
        ):
            score += 3

        if headers.intersection(
            {
                "REQUEST DATE",
                "DATE OF INSTRUCTIONS"
            }
        ):
            score += 3

    return score


def extract_target_tables(html_path):
    """Find Major Quote and Undebited Transactions by content."""

    with open(html_path, "r", encoding="utf-8-sig",
              errors="replace") as file:
        html = file.read()

    soup = BeautifulSoup(html, "lxml")
    candidates = []

    for index, table in enumerate(soup.find_all("table")):
        try:
            df = read_html_table(table)
            if df.empty and len(df.columns) == 0:
                continue

            context = get_table_context(table)
            
            logger.info(
                "TABLE %s | QUOTE=%s | UNDEBITED=%s | HEADERS=%s | CONTEXT=%s",
                index,
                score_table(df, context, "quote"),
                score_table(df, context, "undebited"),
                list(df.columns),
                context[:200]
            )
            
            candidates.append({
                "index": index,
                "df": df,
                "context": context,
                "quote_score": score_table(df, context, "quote"),
                "undebited_score": score_table(
                    df, context, "undebited"
                ),
            })

        except Exception as exc:
            logger.warning(
                "Could not parse HTML table %s in %s: %s",
                index, html_path.name, exc
            )

    # Pick the strongest candidate for each target. Never silently
    # use tables[0] or tables[4].
    quote_candidates = sorted(
        candidates,
        key=lambda item: item["quote_score"],
        reverse=True
    )

    undebited_candidates = sorted(
        candidates,
        key=lambda item: item["undebited_score"],
        reverse=True
    )


    if not quote_candidates or quote_candidates[0]["quote_score"] < 5:
        raise ValueError(
            "Could not confidently identify the MAJOR QUOTE table."
        )

    if (
        not undebited_candidates
        or undebited_candidates[0]["undebited_score"] < 5
    ):
        raise ValueError(
            "Could not confidently identify the UNDEBITED "
            "TRANSACTIONS table."
        )

    quote = quote_candidates[0]
    undebited = undebited_candidates[0]

    if quote["index"] == undebited["index"]:
        raise ValueError(
            "Both target tables matched the same HTML table. "
            "Review the table identification rules."
        )

    logger.info(
        "Matched Major Quote to HTML table %s; "
        "Undebited Transactions to HTML table %s.",
        quote["index"], undebited["index"]
    )

    return quote["df"], undebited["df"]


# ============================================================
# 5. LOAD BRANCH AND REGION MAPPING
# ============================================================

def load_branch_mapping():
    """Read and validate the sender-to-branch mapping."""

    mapping = pd.read_excel(
        MASTER_FILE,
        sheet_name=BRANCH_SHEET,
        dtype=str
    )

    mapping.columns = [
        normalize_column(col) for col in mapping.columns
    ]

    required = {"SENDER EMAIL", "BRANCH", "REGION"}
    missing = required - set(mapping.columns)

    if missing:
        raise ValueError(
            f"Missing columns in {BRANCH_SHEET}: {sorted(missing)}. "
            "Add the missing columns to the worksheet."
        )

    mapping["SENDER EMAIL"] = (
        mapping["SENDER EMAIL"].fillna("").str.strip().str.lower()
    )

    mapping = mapping[mapping["SENDER EMAIL"] != ""]

    if mapping["SENDER EMAIL"].duplicated().any():
        duplicates = mapping.loc[
            mapping["SENDER EMAIL"].duplicated(keep=False),
            "SENDER EMAIL"
        ].unique().tolist()

        raise ValueError(
            f"Duplicate sender emails in Branch Mapping: {duplicates}"
        )

    return mapping.set_index("SENDER EMAIL").to_dict("index")


# ============================================================
# 6. METADATA AND EXCEL HELPERS
# ============================================================

def read_metadata(html_path):
    """Read the JSON file paired with an HTML email."""

    json_path = (
    BASE_DIR /
    "metadata" /
    f"{html_path.stem}.json"
    )

    if not json_path.exists():
        raise FileNotFoundError(
            f"Missing metadata JSON: {json_path.name}"
        )

    
    with open(json_path, "r", encoding="utf-8-sig") as file:
        metadata = json.load(file)

    sender = str(metadata.get("sender", "")).strip().lower()
    match = re.search(r'[\w\.-]+@[\w\.-]+',sender)

    if match:
        sender = match.group(0)
    received_date = metadata.get("received_date")

    if not sender:
        raise ValueError("The metadata JSON has no sender.")

    if not received_date:
        raise ValueError("The metadata JSON has no received_date.")

    return metadata, sender, received_date, json_path


def get_message_id(html_path, metadata):
    """
    Prefer the original Outlook message ID from metadata.
    Fall back to the HTML filename when it is unavailable.
    """

    return str(
        metadata.get("message_id")
        or metadata.get("internet_message_id")
        or html_path.stem
    ).strip()

def get_reporting_date(metadata):

    report_date = (
        metadata.get("reporting_date")
        or metadata["received_date"]
    )

    # Convert to a proper datetime
    date_value = pd.to_datetime(
        report_date,
        errors="raise",
        utc=True
    )

    # Convert UTC to Nigeria time
    date_value = date_value.tz_convert("Africa/Lagos")

    # Return a real Python date
    return date_value.date()

def get_sheet_headers(ws):
    """Read worksheet headers from row 1."""

    headers = [
        cell.value for cell in ws[1]
    ]

    while headers and headers[-1] is None:
        headers.pop()

    if not headers:
        raise ValueError(
            f"Worksheet '{ws.title}' has no header row."
        )

    if len({
        normalize_column(header) for header in headers
    }) != len(headers):
        raise ValueError(
            f"Worksheet '{ws.title}' contains duplicate headers."
        )

    return headers


def append_dataframe(ws, df):
    """Append records by matching column names, not positions."""

    headers = get_sheet_headers(ws)

    destination_lookup = {
        normalize_column(header): index + 1
        for index, header in enumerate(headers)
    }

    source_lookup = {
        normalize_column(column): column
        for column in df.columns
    }

    # Unexpected source columns are not silently discarded.
    unexpected = [
        column for column in df.columns
        if normalize_column(column) not in destination_lookup
    ]

    if unexpected:

        logger.warning(
            "Ignoring unexpected columns in %s: %s",
            ws.title,
            unexpected
        )

        df = df[
            [
                col
                for col in df.columns
                if normalize_column(col)
                in destination_lookup
            ]
        ]

    next_row = 2

    for row_number in range(
        ws.max_row,
        1,
        -1
    ):

        if any(
            cell.value is not None
            for cell in ws[row_number]
        ):
            next_row = row_number + 1
            break

    for record in df.to_dict(orient="records"):
        for source_column, value in record.items():
            destination_column = destination_lookup[
                normalize_column(source_column)
            ]

            # Convert pandas missing values to blank Excel cells.
            if pd.isna(value):
                value = None

            # Convert pandas timestamps to native Python datetimes.
            if isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()

            ws.cell(
                row=next_row,
                column=destination_column,
                value=value
            )

            if normalize_column(source_column) == "REPORTING DATE":
                            ws.cell(
                                row=next_row,
                                column=destination_column
                            ).number_format = "mm/dd/yy"

            if normalize_column(source_column) == "POLICY NUMBER":
                ws.cell(
                    row=next_row,
                    column=destination_column
                ).number_format = "@"


        next_row += 1

def write_exception_record(
    message_id,
    sender,
    error_text
):

    workbook = load_workbook(MASTER_FILE)

    ws = workbook[EXCEPTIONS_SHEET]

    headers = get_sheet_headers(ws)

    lookup = {
        normalize_column(header): index + 1
        for index, header in enumerate(headers)
    }

    next_row = 2

    for row_number in range(
        ws.max_row,
        1,
        -1
    ):

        if any(
            cell.value is not None
            for cell in ws[row_number]
        ):
            next_row = row_number + 1
            break

    values = {
        "MESSAGE ID": message_id,
        "SENDER": sender,
        "ERROR": error_text,
        "DATE": datetime.now(),
        "STATUS": "FAILED"
    }

    for key, value in values.items():

        if key in lookup:

            ws.cell(
                row=next_row,
                column=lookup[key],
                value=value
            )

    workbook.save(MASTER_FILE)
    workbook.close()

def get_processed_message_ids(workbook):
    """Read processed message IDs; fail safely if the log is invalid."""

    ws = workbook[IMPORT_LOG_SHEET]
    headers = get_sheet_headers(ws)

    header_lookup = {
        normalize_column(header): index + 1
        for index, header in enumerate(headers)
    }

    if "MESSAGE ID" not in header_lookup:
        raise ValueError(
            "IMPORT_LOG must contain a 'Message ID' column."
        )

    message_column = header_lookup["MESSAGE ID"]

    return {
        str(ws.cell(row=row, column=message_column).value).strip()
        for row in range(2, ws.max_row + 1)
        if ws.cell(row=row, column=message_column).value is not None
    }


# ============================================================
# 7. PREPARE REPORT DATA
# ============================================================

def prepare_report_data(
    quote_df,
    undebited_df,
    received_date,
    branch,
    region,
    sender
):
    """Standardize both reports and add audit information."""

    quote_df = apply_canonical_columns(
        quote_df,
        QUOTE_RENAME
    )

    undebited_df = apply_canonical_columns(
        undebited_df,
        UNDEBITED_RENAME
    )


    quote_df = validate_required_columns(
        quote_df,
        REQUIRED_QUOTE_COLUMNS,
        "MAJOR QUOTE"
    )

    undebited_df = validate_required_columns(
        undebited_df,
        REQUIRED_UNDEBITED_COLUMNS,
        "UNDEBITED TRANSACTIONS"
    )

    for df in (quote_df, undebited_df):

        df["REPORTING_DATE"] = received_date
        df["BRANCH"] = branch
        df["REGION"] = region
        df["SOURCE_EMAIL"] = sender

    return quote_df, undebited_df


# ============================================================
# 8. SAFE WORKBOOK UPDATE
# ============================================================

def update_workbook(
    message_id,
    sender,
    subject,
    quote_df,
    undebited_df
):
    """
    Append both report tables and the import log in one save.

    The workbook is updated only after all validation and append
    operations have completed successfully in memory.
    """

    for attempt in range(1, SAVE_RETRIES + 1):
        temporary_path = None

        try:
            if not MASTER_FILE.exists():
                raise FileNotFoundError(
                    f"Master workbook not found: {MASTER_FILE}"
                )

            # Open the workbook once for this email.
            workbook = load_workbook(MASTER_FILE)

            required_sheets = {
                QUOTE_SHEET,
                UNDEBITED_SHEET,
                IMPORT_LOG_SHEET,
                BRANCH_SHEET,
                EXCEPTIONS_SHEET
            }


            missing_sheets = required_sheets - set(workbook.sheetnames)

            if missing_sheets:
                raise ValueError(
                    f"Missing worksheets: {sorted(missing_sheets)}"
                )

            # Recheck duplicates immediately before writing.
            processed_ids = get_processed_message_ids(workbook)

            if message_id in processed_ids:
                workbook.close()
                return False

            # Validate the destination headers before any save.
            for sheet_name in (QUOTE_SHEET, UNDEBITED_SHEET):
                get_sheet_headers(workbook[sheet_name])

            log_ws = workbook[IMPORT_LOG_SHEET]
            log_headers = get_sheet_headers(log_ws)

            log_header_map = {
                normalize_column(header): header
                for header in log_headers
            }

            required_log_headers = {
                "MESSAGE ID", "SENDER", "SUBJECT",
                "PROCESSING DATE", "MAJOR QUOTE ROWS",
                "UNDEBITED ROWS", "STATUS"
            }

            missing_log_headers = (
                required_log_headers - set(log_header_map)
            )

            if missing_log_headers:
                raise ValueError(
                    "IMPORT_LOG is missing required headers: "
                    f"{sorted(missing_log_headers)}"
                )

            # All three writes are staged in the same workbook object.
            append_dataframe(workbook[QUOTE_SHEET], quote_df)
            append_dataframe(workbook[UNDEBITED_SHEET], undebited_df)

            log_record = {
                "MESSAGE ID": message_id,
                "SENDER": sender,
                "SUBJECT": subject,
                "PROCESSING DATE": datetime.now(),
                "MAJOR QUOTE ROWS": len(quote_df),
                "UNDEBITED ROWS": len(undebited_df),
                "STATUS": "SUCCESS"
            }

            log_row = log_ws.max_row + 1

            for column_number, header in enumerate(log_headers, start=1):
                normalized_header = normalize_column(header)

                if normalized_header in log_record:
                    log_ws.cell(
                        row=log_row,
                        column=column_number,
                        value=log_record[normalized_header]
                    )

            # Save to a temporary file in the same directory.
            # os.replace is used only after the temporary save succeeds.
            fd, temp_name = tempfile.mkstemp(
                prefix="weekly_import_",
                suffix=".xlsx",
                dir=str(MASTER_FILE.parent)
            )
            os.close(fd)
            temporary_path = Path(temp_name)

            workbook.save(temporary_path)
            workbook.close()

            # Preserve the previous master workbook if configured.
            if CREATE_BACKUP:
                backup_dir = BASE_DIR / "backups"
                backup_dir.mkdir(parents=True, exist_ok=True)

                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                backup_path = backup_dir / (
                    f"{MASTER_FILE.stem}_{timestamp}.xlsx"
                )

                shutil.copy2(MASTER_FILE, backup_path)

            # Replace the master workbook only after the new file saves.
            os.replace(temporary_path, MASTER_FILE)

            logger.info(
                "Workbook updated for %s: %s quote rows, "
                "%s undebited rows.",
                message_id, len(quote_df), len(undebited_df)
            )

            return True

        except Exception:
            if temporary_path and temporary_path.exists():
                temporary_path.unlink(missing_ok=True)

            if attempt == SAVE_RETRIES:
                raise

            logger.warning(
                "Workbook update attempt %s failed; retrying.",
                attempt,
                exc_info=True
            )
            time.sleep(attempt * 2)

    return False


# ============================================================
# 9. PROCESS ONE EMAIL
# ============================================================

def process_email(html_path, branch_mapping):
    """Process one HTML email and its matching JSON metadata."""

    json_path = html_path.with_suffix(".json")

    try:
        metadata, sender, received_date, json_path = read_metadata(
            html_path
        )
        reporting_date = get_reporting_date(metadata)

        message_id = get_message_id(html_path, metadata)

        # Check duplicates before parsing HTML.
        workbook = load_workbook(MASTER_FILE, read_only=True)

        try:
            processed_ids = get_processed_message_ids(workbook)
        finally:
            workbook.close()

        if message_id in processed_ids:
            logger.info(
                "Skipping duplicate email: %s", html_path.name
            )
            move_email_files(
                html_path, json_path, PROCESSED_DIR
            )
            return "DUPLICATE"

        if sender not in branch_mapping:
            raise ValueError(
                f"Sender {sender} not found in Branch Mapping."
            )

        branch = str(branch_mapping[sender]["BRANCH"]).strip()
        region = str(branch_mapping[sender]["REGION"]).strip()

        if not branch or not region:
            raise ValueError(
                f"Branch or region is blank for sender {sender}."
            )

        # Extract the two named tables.
        quote_df, undebited_df = extract_target_tables(html_path)

        quote_df, undebited_df = prepare_report_data(
            quote_df,
            undebited_df,
            reporting_date,
            branch,
            region,
            sender
        )

        missing_quote = (
            REQUIRED_QUOTE_COLUMNS -
            set(quote_df.columns)
        )

        missing_undebited = (
            REQUIRED_UNDEBITED_COLUMNS -
            set(undebited_df.columns)
        )

        if missing_quote or missing_undebited:

            write_exception_record(
                message_id,
                sender,
                f"Missing columns - "
                f"Quote:{sorted(missing_quote)} "
                f"Undebited:{sorted(missing_undebited)}"
            )


        subject = str(metadata.get("subject", "Weekly Report"))

        saved = update_workbook(
            message_id,
            sender,
            subject,
            quote_df,
            undebited_df
        )

        if not saved:
            logger.info(
                "Email already recorded during processing: %s",
                html_path.name
            )
            move_email_files(
                html_path, json_path, PROCESSED_DIR
            )
            return "DUPLICATE"

        # Move files only after a successful workbook update.
        move_email_files(
            html_path, json_path, PROCESSED_DIR
        )

        return "SUCCESS"

    except Exception as exc:
        logger.exception("Failed to process %s", html_path.name)

        try:

            write_exception_record(
                message_id if "message_id" in locals()
                else html_path.stem,

                sender if "sender" in locals()
                else "UNKNOWN",

                str(exc)
            )

        except Exception:

            logger.exception(
                "Could not write EXCEPTIONS record"
            )

        # A workbook may have been updated even if the subsequent
        # file move failed. Do not mark such an email as failed
        # automatically; inspect the import log before retrying.
        if html_path.exists():
            try:
                message_id = html_path.stem

                if "metadata" in locals():
                    message_id = get_message_id(html_path, metadata)

                if MASTER_FILE.exists():
                    check_wb = load_workbook(
                        MASTER_FILE, read_only=True
                    )
                    try:
                        if message_id in get_processed_message_ids(check_wb):
                            logger.error(
                                "The email is already in IMPORT_LOG. "
                                "Check file movement before retrying."
                            )
                            return "REVIEW"
                    finally:
                        check_wb.close()

                move_email_files(
                    html_path, json_path, FAILED_DIR
                )

            except Exception:
                logger.exception(
                    "Could not move failed email %s",
                    html_path.name
                )

        logger.error("Error: %s", exc)
        return "FAILED"


# ============================================================
# 10. MOVE EMAIL FILES SAFELY
# ============================================================

def move_email_files(html_path, json_path, destination):
    """Move an HTML file and its JSON sidecar together."""

    destination.mkdir(parents=True, exist_ok=True)

    for source in (html_path, json_path):
        if not source.exists():
            continue

        target = destination / source.name

        # Avoid overwriting an existing file.
        if target.exists():
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            target = destination / (
                f"{source.stem}_{timestamp}{source.suffix}"
            )

        shutil.move(str(source), str(target))


# ============================================================
# 11. MAIN BATCH PROCESS
# ============================================================

def main():
    """Process all incoming emails independently."""

    for folder in (
        INCOMING_DIR,
        PROCESSED_DIR,
        FAILED_DIR,
        LOG_DIR
    ):
        folder.mkdir(parents=True, exist_ok=True)

    if not MASTER_FILE.exists():
        raise FileNotFoundError(
            f"Master workbook not found: {MASTER_FILE}"
        )

    branch_mapping = load_branch_mapping()

    email_files = sorted(
        path for path in INCOMING_DIR.iterdir()
        if path.is_file() and path.suffix.lower() == ".html"
    )

    if not email_files:
        logger.info("No HTML email files found in incoming_emails.")
        return

    results = {
        "SUCCESS": 0,
        "DUPLICATE": 0,
        "FAILED": 0,
        "REVIEW": 0
    }

    for html_path in email_files:
        logger.info("Processing %s", html_path.name)

        result = process_email(html_path, branch_mapping)
        results[result] = results.get(result, 0) + 1

    logger.info("=" * 55)
    logger.info("BATCH PROCESSING SUMMARY")
    logger.info("Total emails: %s", len(email_files))
    logger.info("Successful imports: %s", results["SUCCESS"])
    logger.info("Duplicates skipped: %s", results["DUPLICATE"])
    logger.info("Failed emails: %s", results["FAILED"])
    logger.info("Emails requiring review: %s", results["REVIEW"])
    logger.info("=" * 55)


if __name__ == "__main__":
    main()
