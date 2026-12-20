"""
Weekly report email importer.

Reads saved Outlook emails (HTML body + JSON metadata), finds the
"Major Quote" and "Undebited Transactions" tables inside each email,
standardises their columns, and appends the rows to the master Excel
workbook together with an import-log entry.

Folder layout (all under BASE_DIR):

    incoming_emails/    <- HTML emails waiting to be processed
    metadata/           <- one <email-name>.json per HTML file
    processed_emails/   <- emails imported (or recognised as duplicates)
    failed_emails/      <- emails that could not be imported
    backups/            <- copies of the master workbook before each save
    logs/               <- email_import.log

BASE_DIR defaults to the OneDrive folder below. Set the environment
variable WEEKLY_REPORT_BASE_DIR to use a different location.
"""

from __future__ import annotations

import json
import logging
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from datetime import date, datetime
from io import StringIO
from pathlib import Path
from typing import Any, Callable, TypeVar

import pandas as pd
from bs4 import BeautifulSoup, FeatureNotFound
from openpyxl import load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


# ============================================================
# 1. CONFIGURATION
# ============================================================

DEFAULT_BASE_DIR = Path(
    r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd"
    r"\Documents\WeeklyReportAutomation"
)
BASE_DIR = Path(os.environ.get("WEEKLY_REPORT_BASE_DIR", DEFAULT_BASE_DIR))

MASTER_FILE = BASE_DIR / "Quotes_and_Undebited.xlsx"

INCOMING_DIR = BASE_DIR / "incoming_emails"
PROCESSED_DIR = BASE_DIR / "processed_emails"
FAILED_DIR = BASE_DIR / "failed_emails"
METADATA_DIR = BASE_DIR / "metadata"
BACKUP_DIR = BASE_DIR / "backups"
LOG_DIR = BASE_DIR / "logs"

BRANCH_SHEET = "Branch Mapping"
QUOTE_SHEET = "Major Quote Headers"
UNDEBITED_SHEET = "Undebited Headers"
IMPORT_LOG_SHEET = "IMPORT_LOG"
EXCEPTIONS_SHEET = "EXCEPTIONS"

REQUIRED_SHEETS = (
    QUOTE_SHEET,
    UNDEBITED_SHEET,
    IMPORT_LOG_SHEET,
    BRANCH_SHEET,
    EXCEPTIONS_SHEET,
)

# Create a backup of the master workbook before each save, and keep
# only the newest BACKUP_KEEP copies.
CREATE_BACKUP = True
BACKUP_KEEP = 30

# Attempts for a workbook save if OneDrive or Excel temporarily
# locks the file.
SAVE_RETRIES = 3

# Timezone used to turn the email's received/reporting timestamp
# into a calendar date.
TIMEZONE = "Africa/Lagos"

# Excel display format for the REPORTING_DATE column.
REPORTING_DATE_FORMAT = "mm/dd/yy"

# Minimum score for an HTML table to count as a match.
MIN_TABLE_SCORE = 5

logger = logging.getLogger(__name__)


def setup_logging() -> None:
    """Send log output to logs/email_import.log and the console."""

    LOG_DIR.mkdir(parents=True, exist_ok=True)

    # Prevent crashes/log noise when the Windows console cannot show
    # characters such as the naira sign.
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except Exception:
            pass

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[
            logging.FileHandler(
                LOG_DIR / "email_import.log", encoding="utf-8"
            ),
            logging.StreamHandler(),
        ],
    )


# ============================================================
# 2. COLUMN NAME NORMALIZATION AND TABLE CLEANING
# ============================================================

SERIAL_COLUMN_NAMES = {
    "SN", "S N", "SNO", "S NO", "SERIAL NO", "SERIAL NUMBER",
}

# Words that appear in report titles. A table whose header row is
# really a title row (repeated across the table) contains these.
TITLE_PATTERNS = (
    "MAJOR QUOTE",
    "NEW QUOTES",
    "QUOTATION",
    "UNDEBITED",
    "GROUP LIFE",
    "RENEWAL",
)

_MANGLED_SUFFIX_RE = re.compile(r"\.\d+$")


def normalize_column(value: Any) -> str:
    """Convert different spellings of a column name to one form."""

    text = str(value).replace("\xa0", " ").strip().upper()
    text = text.replace("&", " AND ")

    # Normalize currency symbols.
    text = text.replace("₦", " N ")
    text = text.replace("$", " USD ")
    text = text.replace("€", " EURO ")

    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _flatten_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Collapse a multi-row HTML header into one row of names.

    Levels that are identical across every column (a title spanning
    the table) are dropped; the remaining levels are joined.
    """

    if not isinstance(df.columns, pd.MultiIndex):
        return df

    levels = [
        [str(part).strip() for part in df.columns.get_level_values(i)]
        for i in range(df.columns.nlevels)
    ]
    kept = [level for level in levels if len(set(level)) > 1]
    kept = kept or levels[-1:]

    flat = []
    for parts in zip(*kept):
        unique_parts = []
        for part in parts:
            if (
                part
                and not part.startswith("Unnamed:")
                and part not in unique_parts
            ):
                unique_parts.append(part)
        flat.append(" ".join(unique_parts))

    df = df.copy()
    df.columns = flat
    return df


def _has_generic_columns(columns) -> bool:
    """True when pandas found no real header (0, 1, 2... / Unnamed)."""

    return all(
        isinstance(col, int) or str(col).startswith("Unnamed:")
        for col in columns
    )


def _looks_like_title_header(columns) -> bool:
    """
    True when the 'header' is really a report title row.

    Pandas repeats a spanning title across every column (and adds
    .1, .2 ... suffixes), so a title row shows up as few distinct
    names, or as repeated names containing a known title keyword.
    A normal header row has a different name for every column.
    """

    names = [_MANGLED_SUFFIX_RE.sub("", str(col).strip()) for col in columns]
    distinct = set(names)

    if len(names) >= 3 and len(distinct) <= 2:
        return True

    column_text = " ".join(name.upper() for name in names)
    has_repeats = len(distinct) < len(names)

    return has_repeats and any(
        pattern in column_text for pattern in TITLE_PATTERNS
    )


def _promote_first_row(df: pd.DataFrame) -> pd.DataFrame:
    """Use the first data row as the column header."""

    header = [str(value).strip() for value in df.iloc[0].tolist()]
    promoted = df.iloc[1:].reset_index(drop=True)
    promoted.columns = header
    return promoted


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Fix header rows, then drop serial-number columns and blanks."""

    df = _flatten_columns(df.copy())

    if len(df.columns) == 0:
        raise ValueError("The extracted table has no columns.")

    # Some HTML tables hold their real headings (or a report title
    # followed by the headings) in ordinary rows. Promote up to two
    # rows: title row first, then the real header row beneath it.
    for _ in range(2):
        generic = _has_generic_columns(df.columns)

        if generic and df.empty:
            raise ValueError("The extracted table is empty.")

        if df.empty or not (
            generic or _looks_like_title_header(df.columns)
        ):
            break

        df = _promote_first_row(df)

    df.columns = [str(col).strip() for col in df.columns]

    # Remove a repeated header row embedded in the data.
    if not df.empty:
        header_names = [normalize_column(col) for col in df.columns]
        first_row = [normalize_column(v) for v in df.iloc[0].tolist()]

        if first_row == header_names:
            df = df.iloc[1:]

    # Remove serial-number columns regardless of capitalization.
    serial_cols = [
        col for col in df.columns
        if normalize_column(col) in SERIAL_COLUMN_NAMES
    ]
    df = df.drop(columns=serial_cols, errors="ignore")

    # Remove completely empty rows and columns.
    df = df.dropna(axis=0, how="all")
    df = df.dropna(axis=1, how="all")

    return df.reset_index(drop=True)


# ============================================================
# 3. CANONICAL COLUMN NAMES
# ============================================================

def _build_rename_map(aliases: dict[str, tuple[str, ...]]) -> dict[str, str]:
    """Turn {canonical: (alias, ...)} into {normalized alias: canonical}."""

    return {
        normalize_column(alias): canonical
        for canonical, names in aliases.items()
        for alias in names
    }


# Columns that the script fills in itself.
_AUDIT_ALIASES = {
    "REPORTING_DATE": ("REPORTING DATE",),
    "BRANCH": ("BRANCH",),
    "REGION": ("REGION",),
    "SOURCE_EMAIL": ("SOURCE EMAIL",),
}

QUOTE_RENAME = _build_rename_map({
    "INSURED": (
        "INSURED", "NSURED", "INSURED NAME", "NSURED NAME",
        "PROPOSER", "PROSPECT", "CLIENT NAME",
    ),
    "POLICY_CLASS": ("CLASS", "POLICY CLASS"),
    "BROKER": (
        "INTERMEDIARIES", "INTERMEDIARY", "BROKER", "BROKERS",
        "BROKER AGENT", "AGENT",
    ),
    "STATUS": ("STATUS", "REMARK COMMENT", "COMMENT"),
    "POLICY_NUMBER": ("POLICY NUMBER", "POLICY NO"),
    "PREMIUM_NGN": ("PREMIUM N", "PREMIUM NGN", "PREMIUM"),
    "PREMIUM_USD": ("PREMIUM USD",),
    "PREMIUM_EURO": ("PREMIUM EURO",),
    **_AUDIT_ALIASES,
})

UNDEBITED_RENAME = _build_rename_map({
    "INSURED": ("INSURED", "NSURED", "INSURED NAME", "NSURED NAME"),
    "BROKER": (
        "INTERMEDIARY", "INTERMEDIARIES", "INTERMIDIARIES",
        "BROKER", "AGENT",
    ),
    "POLICY_CLASS": ("POLICY CLASS", "CLASS"),
    "PREMIUM_NGN": ("PREMIUM", "AMOUNT N", "AMOUNT NGN"),
    "PREMIUM_USD": ("AMOUNT USD", "AMOUNT $"),
    "TRANSACTION_TYPE": (
        "TRANS TYPE", "TRNS TYPE", "TYPE", "TRANSACTION TYPE",
    ),
    "STATUS": ("STATUS",),
    "DATE_SHARED": (
        "REQUEST DATE", "DATE", "DATE SHARED",
        "DATE OF INSTRUCTIONS", "TRANSACTION DATE",
    ),
    **_AUDIT_ALIASES,
})

REQUIRED_QUOTE_COLUMNS = frozenset({"INSURED", "POLICY_CLASS", "BROKER"})

REQUIRED_UNDEBITED_COLUMNS = frozenset(
    {"INSURED", "BROKER", "POLICY_CLASS", "TRANSACTION_TYPE"}
)

AMOUNT_COLUMNS = ("PREMIUM_NGN", "PREMIUM_USD", "PREMIUM_EURO")


def _coalesce_duplicate_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Merge columns that ended up with the same name.

    Two source headings can map to one canonical name (for example
    'Premium' and 'Premium N'). The first non-blank value in each row
    is kept, instead of one column silently overwriting the other.
    """

    if not df.columns.duplicated().any():
        return df

    merged = {}
    for name in dict.fromkeys(df.columns):
        block = df.loc[:, df.columns == name]

        if block.shape[1] == 1:
            merged[name] = block.iloc[:, 0]
            continue

        logger.warning(
            "Several columns map to '%s'; using the first non-blank "
            "value in each row.", name
        )
        merged[name] = block.apply(
            lambda row: next((v for v in row if pd.notna(v)), None),
            axis=1,
        )

    return pd.DataFrame(merged, index=df.index)


def apply_canonical_columns(
    df: pd.DataFrame, rename_map: dict[str, str]
) -> pd.DataFrame:
    """Rename source headers to the standard names."""

    df = df.copy()
    df.columns = [
        rename_map.get(normalize_column(col), str(col).strip())
        for col in df.columns
    ]
    return _coalesce_duplicate_columns(df)


def validate_required_columns(
    df: pd.DataFrame,
    required_columns: frozenset[str],
    table_name: str,
) -> tuple[pd.DataFrame, list[str]]:
    """Add any missing required columns (blank) and report which."""

    missing = sorted(required_columns - set(df.columns))

    if missing:
        logger.warning("%s missing columns: %s", table_name, missing)
        for column in missing:
            df[column] = None

    return df, missing


# ---- value tidying --------------------------------------------------

_AMOUNT_PREFIX_RE = re.compile(r"^(?:NGN|USD|EURO?|N|₦|\$|€)\s*", re.I)
_AMOUNT_RE = re.compile(r"-?\d+(?:\.\d+)?")


def parse_amount(value: Any) -> Any:
    """
    Turn text such as '₦1,250,000.50' into a number.

    Anything that is not clearly a plain amount (for example 'TBA')
    is returned unchanged.
    """

    if not isinstance(value, str):
        return value

    text = value.replace(",", "").replace("\xa0", " ").strip()
    text = _AMOUNT_PREFIX_RE.sub("", text)

    return float(text) if _AMOUNT_RE.fullmatch(text) else value


def policy_number_text(value: Any) -> str | None:
    """Return a policy number as text (12345.0 becomes '12345')."""

    if pd.isna(value):
        return None

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


# ============================================================
# 4. IDENTIFY THE TWO TARGET HTML TABLES
# ============================================================

EXPECTED_HEADERS = {
    "INSURED", "INSURED NAME", "NSURED NAME", "PROSPECT", "PROPOSER",
    "CLASS", "POLICY CLASS", "INTERMEDIARIES", "INTERMEDIARY",
    "BROKER", "BROKER AGENT", "TRANSACTION TYPE", "TRNS TYPE",
    "AMOUNT N", "PREMIUM N",
}

TABLE_TARGETS = {
    "quote": {
        "label": "MAJOR QUOTE",
        "title_terms": (
            "MAJOR QUOTE", "QUOTES", "QUOTATION", "QUOTE FOR THE WEEK",
        ),
        "expected": {
            "PROPOSER", "INSURED", "CLASS", "POLICY CLASS",
            "INTERMEDIARIES", "PREMIUM N", "PREMIUM USD",
        },
        # +3 for each group that has at least one matching header.
        "bonus_groups": (
            {"PROPOSER", "INSURED"},
            {"PREMIUM N", "PREMIUM USD"},
        ),
    },
    "undebited": {
        "label": "UNDEBITED TRANSACTIONS",
        "title_terms": ("UNDEBITED", "PENDING DEBITS"),
        "expected": {
            "POLICY CLASS", "INTERMEDIARIES", "INTERMEDIARY",
            "AMOUNT N", "AMOUNT USD", "TRANSACTION TYPE", "TRANS TYPE",
            "DATE OF INSTRUCTIONS", "REQUEST DATE", "INSURED NAME",
            "PREMIUM", "STATUS",
        },
        "bonus_groups": (
            {"AMOUNT N", "AMOUNT USD", "PREMIUM"},
            {"TRANSACTION TYPE", "TRANS TYPE"},
            {"REQUEST DATE", "DATE OF INSTRUCTIONS"},
        ),
    },
}


def get_table_context(table) -> str:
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
        limit=8,
    ):
        text = previous.get_text(" ", strip=True)

        if text:
            parts.append(text)

    return " ".join(parts).upper()


def promote_report_headers(df: pd.DataFrame) -> pd.DataFrame:
    """Identify actual column headers beneath a report title."""

    df = df.copy()

    current_headers = {normalize_column(col) for col in df.columns}

    # Keep existing headers if already correctly identified.
    if len(current_headers & EXPECTED_HEADERS) >= 2:
        return df

    # Search the first four rows for actual column headings.
    for row_index in range(min(4, len(df))):
        candidate = [
            str(value).strip() for value in df.iloc[row_index].tolist()
        ]
        matches = {normalize_column(v) for v in candidate} & EXPECTED_HEADERS

        if len(matches) >= 2:
            df.columns = candidate
            return df.iloc[row_index + 1:].reset_index(drop=True)

    return df


def read_html_table(table) -> pd.DataFrame:
    """Convert one HTML table into a cleaned DataFrame."""

    frames = pd.read_html(StringIO(str(table)))

    if not frames:
        raise ValueError("Could not read an HTML table.")

    return clean_dataframe(promote_report_headers(frames[0]))


def score_table(df: pd.DataFrame, context: str, target: str) -> int:
    """Score how likely a table is to be the requested report table."""

    config = TABLE_TARGETS[target]
    headers = {normalize_column(col) for col in df.columns}

    score = 0

    # Explicit table titles receive the strongest weight.
    if any(term in context for term in config["title_terms"]):
        score += 10

    score += len(headers & config["expected"]) * 2

    # A matching table must have recognizable columns.
    for group in config["bonus_groups"]:
        if headers & group:
            score += 3

    return score


def _make_soup(html: str) -> BeautifulSoup:
    """Parse HTML with lxml, falling back to the built-in parser."""

    try:
        return BeautifulSoup(html, "lxml")
    except FeatureNotFound:
        return BeautifulSoup(html, "html.parser")


def extract_target_tables(html_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Find Major Quote and Undebited Transactions by content."""

    with open(html_path, "r", encoding="utf-8-sig", errors="replace") as f:
        soup = _make_soup(f.read())

    candidates = []

    for index, table in enumerate(soup.find_all("table")):
        try:
            df = read_html_table(table)

            if df.empty and len(df.columns) == 0:
                continue

            context = get_table_context(table)
            quote_score = score_table(df, context, "quote")
            undebited_score = score_table(df, context, "undebited")

            logger.info(
                "TABLE %s | QUOTE=%s | UNDEBITED=%s | HEADERS=%s | "
                "CONTEXT=%s",
                index, quote_score, undebited_score,
                list(df.columns), context[:200],
            )

            candidates.append({
                "index": index,
                "df": df,
                "quote_score": quote_score,
                "undebited_score": undebited_score,
            })

        except Exception as exc:
            logger.warning(
                "Could not parse HTML table %s in %s: %s",
                index, html_path.name, exc,
            )

    # Never silently fall back to a fixed table position: pick the
    # strongest candidate for each report and insist on a minimum score.
    quote = max(candidates, key=lambda c: c["quote_score"], default=None)
    undebited = max(
        candidates, key=lambda c: c["undebited_score"], default=None
    )

    if quote is None or quote["quote_score"] < MIN_TABLE_SCORE:
        raise ValueError(
            "Could not confidently identify the MAJOR QUOTE table."
        )

    if undebited is None or undebited["undebited_score"] < MIN_TABLE_SCORE:
        raise ValueError(
            "Could not confidently identify the UNDEBITED "
            "TRANSACTIONS table."
        )

    if quote["index"] == undebited["index"]:
        raise ValueError(
            "Both target tables matched the same HTML table. "
            "Review the table identification rules."
        )

    logger.info(
        "Matched Major Quote to HTML table %s; "
        "Undebited Transactions to HTML table %s.",
        quote["index"], undebited["index"],
    )

    return quote["df"], undebited["df"]


# ============================================================
# 5. LOAD BRANCH AND REGION MAPPING
# ============================================================

def load_branch_mapping() -> dict[str, dict[str, str]]:
    """Read and validate the sender-to-branch mapping."""

    mapping = pd.read_excel(
        MASTER_FILE, sheet_name=BRANCH_SHEET, dtype=str
    )

    mapping.columns = [normalize_column(col) for col in mapping.columns]

    required = {"SENDER EMAIL", "BRANCH", "REGION"}
    missing = required - set(mapping.columns)

    if missing:
        raise ValueError(
            f"Missing columns in {BRANCH_SHEET}: {sorted(missing)}. "
            "Add the missing columns to the worksheet."
        )

    # Blank cells arrive as NaN; turn them into "" so a blank branch
    # is caught later instead of being written out as the text "nan".
    for column in required:
        mapping[column] = mapping[column].fillna("").str.strip()

    mapping["SENDER EMAIL"] = mapping["SENDER EMAIL"].str.lower()
    mapping = mapping[mapping["SENDER EMAIL"] != ""]

    duplicated = mapping["SENDER EMAIL"].duplicated(keep=False)
    if duplicated.any():
        duplicates = mapping.loc[duplicated, "SENDER EMAIL"].unique()
        raise ValueError(
            "Duplicate sender emails in Branch Mapping: "
            f"{duplicates.tolist()}"
        )

    return mapping.set_index("SENDER EMAIL").to_dict("index")


def lookup_branch(
    branch_mapping: dict[str, dict[str, str]], sender: str
) -> tuple[str, str]:
    """Return (branch, region) for a sender, or raise if unusable."""

    if sender not in branch_mapping:
        raise ValueError(f"Sender {sender} not found in Branch Mapping.")

    branch = str(branch_mapping[sender]["BRANCH"]).strip()
    region = str(branch_mapping[sender]["REGION"]).strip()

    if not branch or not region:
        raise ValueError(f"Branch or region is blank for sender {sender}.")

    return branch, region


# ============================================================
# 6. METADATA HELPERS
# ============================================================

_EMAIL_RE = re.compile(r"[\w.+-]+@[\w.-]+")


def metadata_path_for(html_path: Path) -> Path:
    """Location of the JSON file that pairs with an HTML email."""

    return METADATA_DIR / f"{html_path.stem}.json"


def read_metadata(html_path: Path) -> tuple[dict, str]:
    """Read the paired JSON file; return (metadata, sender address)."""

    json_path = metadata_path_for(html_path)

    if not json_path.exists():
        raise FileNotFoundError(f"Missing metadata JSON: {json_path.name}")

    with open(json_path, "r", encoding="utf-8-sig") as file:
        metadata = json.load(file)

    if not isinstance(metadata, dict):
        raise ValueError("The metadata JSON must contain an object.")

    raw_sender = str(metadata.get("sender", "")).strip().lower()
    match = _EMAIL_RE.search(raw_sender)
    sender = match.group(0) if match else raw_sender

    if not sender:
        raise ValueError("The metadata JSON has no sender.")

    if not metadata.get("received_date"):
        raise ValueError("The metadata JSON has no received_date.")

    return metadata, sender


def get_message_id(html_path: Path, metadata: dict) -> str:
    """
    Prefer the original Outlook message ID from metadata.
    Fall back to the HTML filename when it is unavailable.
    """

    return str(
        metadata.get("message_id")
        or metadata.get("internet_message_id")
        or html_path.stem
    ).strip()


def get_reporting_date(metadata: dict) -> date:
    """Return the report's calendar date in Nigerian time."""

    raw_date = metadata.get("reporting_date") or metadata["received_date"]

    value = pd.to_datetime(raw_date, errors="raise", utc=True)
    return value.tz_convert(TIMEZONE).date()


# ============================================================
# 7. EXCEL HELPERS
# ============================================================

T = TypeVar("T")

# Number formats applied to specific columns (keyed by normalized name).
CELL_FORMATS = {
    "REPORTING DATE": REPORTING_DATE_FORMAT,
    "POLICY NUMBER": "@",
}

# Errors that usually mean OneDrive/Excel has the file locked or is
# still syncing it, so waiting and trying again may work.
RETRYABLE_ERRORS = (OSError, zipfile.BadZipFile)


def retry_on_file_lock(action: Callable[[], T]) -> T:
    """Run an action, retrying only on file-access problems."""

    attempts = max(1, SAVE_RETRIES)

    for attempt in range(1, attempts + 1):
        try:
            return action()
        except FileNotFoundError:
            raise
        except RETRYABLE_ERRORS:
            if attempt == attempts:
                raise

            logger.warning(
                "Workbook access failed (attempt %s of %s); retrying.",
                attempt, attempts, exc_info=True,
            )
            time.sleep(attempt * 2)

    raise RuntimeError("retry loop ended unexpectedly")  # not reachable


def get_sheet_headers(ws) -> list:
    """Read worksheet headers from row 1."""

    first_row = next(
        ws.iter_rows(min_row=1, max_row=1, values_only=True), ()
    )
    headers = list(first_row)

    while headers and headers[-1] is None:
        headers.pop()

    if not headers:
        raise ValueError(f"Worksheet '{ws.title}' has no header row.")

    names = [normalize_column(h) for h in headers if h is not None]
    if len(set(names)) != len(names):
        raise ValueError(
            f"Worksheet '{ws.title}' contains duplicate headers."
        )

    return headers


def header_lookup(headers: list) -> dict[str, int]:
    """Map each normalized header to its 1-based column number."""

    return {
        normalize_column(header): index
        for index, header in enumerate(headers, start=1)
        if header is not None
    }


def find_next_row(ws) -> int:
    """First empty row after the last row that holds any data."""

    for row_number in range(ws.max_row, 1, -1):
        row = next(
            ws.iter_rows(
                min_row=row_number, max_row=row_number, values_only=True
            )
        )
        if any(value is not None for value in row):
            return row_number + 1

    return 2


def clean_cell_value(value: Any) -> Any:
    """Make a pandas value safe to write into an Excel cell."""

    if value is None:
        return None

    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass  # not a scalar

    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()

    if isinstance(value, str):
        # Characters Excel cannot store would make the save fail.
        return ILLEGAL_CHARACTERS_RE.sub("", value)

    return value


def write_row(ws, row: int, lookup: dict[str, int], values: dict) -> None:
    """Write values into a row, matching columns by header name."""

    for key, value in values.items():
        normalized = normalize_column(key)
        column = lookup.get(normalized)

        if column is None:
            continue

        value = clean_cell_value(value)
        cell = ws.cell(row=row, column=column, value=value)

        # Email text that starts with '=' must stay text, not a formula.
        if isinstance(value, str) and value.startswith("="):
            cell.data_type = "s"

        number_format = CELL_FORMATS.get(normalized)
        if number_format:
            cell.number_format = number_format


def append_dataframe(ws, df: pd.DataFrame) -> int:
    """Append records by matching column names, not positions."""

    lookup = header_lookup(get_sheet_headers(ws))

    unexpected = [
        col for col in df.columns if normalize_column(col) not in lookup
    ]

    if unexpected:
        logger.warning(
            "Ignoring unexpected columns in %s: %s", ws.title, unexpected
        )
        df = df.drop(columns=unexpected)

    next_row = find_next_row(ws)

    for record in df.to_dict(orient="records"):
        write_row(ws, next_row, lookup, record)
        next_row += 1

    return len(df)


def get_processed_message_ids(workbook) -> set[str]:
    """Read processed message IDs; fail safely if the log is invalid."""

    ws = workbook[IMPORT_LOG_SHEET]
    lookup = header_lookup(get_sheet_headers(ws))

    if "MESSAGE ID" not in lookup:
        raise ValueError("IMPORT_LOG must contain a 'Message ID' column.")

    column = lookup["MESSAGE ID"]

    return {
        str(value).strip()
        for (value,) in ws.iter_rows(
            min_row=2, min_col=column, max_col=column, values_only=True
        )
        if value is not None
    }


def load_processed_ids() -> set[str]:
    """Open the master workbook read-only and return logged IDs."""

    workbook = load_workbook(MASTER_FILE, read_only=True)
    try:
        return get_processed_message_ids(workbook)
    finally:
        workbook.close()


# ============================================================
# 8. SAFE WORKBOOK SAVING AND UPDATING
# ============================================================

def create_backup() -> None:
    """Copy the master workbook to backups/ and prune old copies."""

    BACKUP_DIR.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    shutil.copy2(
        MASTER_FILE, BACKUP_DIR / f"{MASTER_FILE.stem}_{timestamp}.xlsx"
    )

    try:
        backups = sorted(
            BACKUP_DIR.glob(f"{MASTER_FILE.stem}_*.xlsx"),
            key=lambda path: path.stat().st_mtime,
        )
        for old_backup in backups[:-BACKUP_KEEP]:
            old_backup.unlink(missing_ok=True)
    except OSError:
        logger.warning("Could not prune old backups.", exc_info=True)


def save_workbook_safely(workbook) -> None:
    """
    Save to a temporary file, back up the master, then swap it in.

    The master is replaced only after the new copy has been written
    completely, so a crash mid-save cannot corrupt it.
    """

    fd, temp_name = tempfile.mkstemp(
        prefix="weekly_import_",
        suffix=".xlsx",
        dir=str(MASTER_FILE.parent),
    )
    os.close(fd)
    temp_path = Path(temp_name)

    try:
        workbook.save(temp_path)

        if CREATE_BACKUP:
            create_backup()

        os.replace(temp_path, MASTER_FILE)
    finally:
        temp_path.unlink(missing_ok=True)


REQUIRED_LOG_HEADERS = frozenset({
    "MESSAGE ID", "SENDER", "SUBJECT", "PROCESSING DATE",
    "MAJOR QUOTE ROWS", "UNDEBITED ROWS", "STATUS",
})


def _update_workbook_once(
    message_id: str,
    sender: str,
    subject: str,
    quote_df: pd.DataFrame,
    undebited_df: pd.DataFrame,
) -> bool:
    if not MASTER_FILE.exists():
        raise FileNotFoundError(f"Master workbook not found: {MASTER_FILE}")

    workbook = load_workbook(MASTER_FILE)

    try:
        missing_sheets = set(REQUIRED_SHEETS) - set(workbook.sheetnames)
        if missing_sheets:
            raise ValueError(
                f"Missing worksheets: {sorted(missing_sheets)}"
            )

        # Recheck duplicates immediately before writing.
        if message_id in get_processed_message_ids(workbook):
            return False

        log_ws = workbook[IMPORT_LOG_SHEET]
        log_lookup = header_lookup(get_sheet_headers(log_ws))

        missing_log_headers = REQUIRED_LOG_HEADERS - set(log_lookup)
        if missing_log_headers:
            raise ValueError(
                "IMPORT_LOG is missing required headers: "
                f"{sorted(missing_log_headers)}"
            )

        # All three writes are staged in memory; nothing reaches the
        # master file unless every one of them succeeds.
        quote_rows = append_dataframe(workbook[QUOTE_SHEET], quote_df)
        undebited_rows = append_dataframe(
            workbook[UNDEBITED_SHEET], undebited_df
        )

        write_row(log_ws, find_next_row(log_ws), log_lookup, {
            "MESSAGE ID": message_id,
            "SENDER": sender,
            "SUBJECT": subject,
            "PROCESSING DATE": datetime.now(),
            "MAJOR QUOTE ROWS": quote_rows,
            "UNDEBITED ROWS": undebited_rows,
            "STATUS": "SUCCESS",
        })

        save_workbook_safely(workbook)

        logger.info(
            "Workbook updated for %s: %s quote rows, %s undebited rows.",
            message_id, quote_rows, undebited_rows,
        )
        return True

    finally:
        workbook.close()


def update_workbook(
    message_id: str,
    sender: str,
    subject: str,
    quote_df: pd.DataFrame,
    undebited_df: pd.DataFrame,
) -> bool:
    """
    Append both report tables and the import log in one save.

    Returns True when saved, or False if the message ID turned out
    to be in the log already. Only file-lock style errors are
    retried; validation errors fail immediately.
    """

    return retry_on_file_lock(
        lambda: _update_workbook_once(
            message_id, sender, subject, quote_df, undebited_df
        )
    )


def _write_exception_once(
    message_id: str, sender: str, error_text: str, status: str
) -> None:
    workbook = load_workbook(MASTER_FILE)

    try:
        ws = workbook[EXCEPTIONS_SHEET]
        lookup = header_lookup(get_sheet_headers(ws))

        write_row(ws, find_next_row(ws), lookup, {
            "MESSAGE ID": message_id,
            "SENDER": sender,
            "ERROR": error_text[:5000],  # Excel cell limit is 32,767
            "DATE": datetime.now(),
            "STATUS": status,
        })

        save_workbook_safely(workbook)

    finally:
        workbook.close()


def write_exception_record(
    message_id: str,
    sender: str,
    error_text: str,
    status: str = "FAILED",
) -> None:
    """Add a row to the EXCEPTIONS sheet (uses the same safe save)."""

    retry_on_file_lock(
        lambda: _write_exception_once(
            message_id, sender, str(error_text), status
        )
    )


# ============================================================
# 9. PREPARE REPORT DATA
# ============================================================

def prepare_report_data(
    quote_df: pd.DataFrame,
    undebited_df: pd.DataFrame,
    reporting_date: date,
    branch: str,
    region: str,
    sender: str,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str]]:
    """
    Standardize both reports and add audit information.

    Returns (quote_df, undebited_df, warnings), where warnings lists
    any required columns that were missing from the email.
    """

    quote_df = apply_canonical_columns(quote_df, QUOTE_RENAME)
    undebited_df = apply_canonical_columns(undebited_df, UNDEBITED_RENAME)

    quote_df, missing_quote = validate_required_columns(
        quote_df, REQUIRED_QUOTE_COLUMNS, "MAJOR QUOTE"
    )
    undebited_df, missing_undebited = validate_required_columns(
        undebited_df, REQUIRED_UNDEBITED_COLUMNS, "UNDEBITED TRANSACTIONS"
    )

    warnings = []
    if missing_quote:
        warnings.append(f"MAJOR QUOTE missing columns: {missing_quote}")
    if missing_undebited:
        warnings.append(
            f"UNDEBITED TRANSACTIONS missing columns: {missing_undebited}"
        )

    for df in (quote_df, undebited_df):
        if "POLICY_NUMBER" in df.columns:
            df["POLICY_NUMBER"] = df["POLICY_NUMBER"].map(policy_number_text)

        for column in AMOUNT_COLUMNS:
            if column in df.columns:
                df[column] = df[column].map(parse_amount)

        df["REPORTING_DATE"] = reporting_date
        df["BRANCH"] = branch
        df["REGION"] = region
        df["SOURCE_EMAIL"] = sender

    return quote_df, undebited_df, warnings


# ============================================================
# 10. MOVE EMAIL FILES SAFELY
# ============================================================

def move_email_files(
    html_path: Path, json_path: Path, destination: Path
) -> None:
    """Move an HTML file and its JSON sidecar together."""

    destination.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    for source in (html_path, json_path):
        if not source.exists():
            continue

        target = destination / source.name

        # Avoid overwriting an existing file.
        counter = 0
        while target.exists():
            suffix = f"_{timestamp}" + (f"_{counter}" if counter else "")
            target = destination / f"{source.stem}{suffix}{source.suffix}"
            counter += 1

        shutil.move(str(source), str(target))


# ============================================================
# 11. PROCESS ONE EMAIL
# ============================================================

def _is_logged(message_id: str) -> bool:
    """True if the message is already in IMPORT_LOG (False if unknown)."""

    try:
        return MASTER_FILE.exists() and message_id in load_processed_ids()
    except Exception:
        logger.exception("Could not check IMPORT_LOG for %s", message_id)
        return False


def _handle_failure(
    html_path: Path,
    json_path: Path,
    message_id: str,
    sender: str,
    error: Exception,
) -> str:
    """Record a failure and decide where the email files go."""

    # The workbook may have been updated even if a later step (such as
    # moving the files) failed. Such an email is not marked failed:
    # check the import log before retrying.
    already_logged = _is_logged(message_id)

    try:
        write_exception_record(
            message_id,
            sender,
            str(error),
            status="REVIEW" if already_logged else "FAILED",
        )
    except Exception:
        logger.exception("Could not write EXCEPTIONS record")

    if already_logged:
        logger.error(
            "The email is already in IMPORT_LOG. "
            "Check file movement before retrying."
        )
        return "REVIEW"

    if html_path.exists():
        try:
            move_email_files(html_path, json_path, FAILED_DIR)
        except Exception:
            logger.exception(
                "Could not move failed email %s", html_path.name
            )

    logger.error("Error: %s", error)
    return "FAILED"


def process_email(
    html_path: Path, branch_mapping: dict[str, dict[str, str]]
) -> str:
    """
    Process one HTML email and its matching JSON metadata.

    Returns SUCCESS, DUPLICATE, FAILED or REVIEW.
    """

    json_path = metadata_path_for(html_path)
    message_id = html_path.stem
    sender = "UNKNOWN"

    try:
        metadata, sender = read_metadata(html_path)
        reporting_date = get_reporting_date(metadata)
        message_id = get_message_id(html_path, metadata)

        # Check duplicates before parsing HTML.
        if message_id in load_processed_ids():
            logger.info("Skipping duplicate email: %s", html_path.name)
            move_email_files(html_path, json_path, PROCESSED_DIR)
            return "DUPLICATE"

        branch, region = lookup_branch(branch_mapping, sender)

        quote_df, undebited_df = extract_target_tables(html_path)

        quote_df, undebited_df, warnings = prepare_report_data(
            quote_df, undebited_df, reporting_date, branch, region, sender
        )

        # Missing columns do not stop the import (the cells are left
        # blank), but they are flagged on the EXCEPTIONS sheet.
        if warnings:
            try:
                write_exception_record(
                    message_id, sender, "; ".join(warnings), status="REVIEW"
                )
            except Exception:
                logger.exception("Could not write EXCEPTIONS record")

        subject = str(metadata.get("subject", "Weekly Report"))

        saved = update_workbook(
            message_id, sender, subject, quote_df, undebited_df
        )

        if not saved:
            logger.info(
                "Email already recorded during processing: %s",
                html_path.name,
            )
            move_email_files(html_path, json_path, PROCESSED_DIR)
            return "DUPLICATE"

        # Move files only after a successful workbook update.
        move_email_files(html_path, json_path, PROCESSED_DIR)
        return "SUCCESS"

    except Exception as exc:
        logger.exception("Failed to process %s", html_path.name)
        return _handle_failure(html_path, json_path, message_id, sender, exc)


# ============================================================
# 12. MAIN BATCH PROCESS
# ============================================================

def main() -> int:
    """
    Process all incoming emails independently.

    Returns an exit code: 0 when every email was imported or skipped
    as a duplicate, 1 when any email failed or needs review, and 2
    when the run could not start.
    """

    setup_logging()

    try:
        for folder in (
            INCOMING_DIR, PROCESSED_DIR, FAILED_DIR, METADATA_DIR, LOG_DIR,
        ):
            folder.mkdir(parents=True, exist_ok=True)

        if not MASTER_FILE.exists():
            raise FileNotFoundError(
                f"Master workbook not found: {MASTER_FILE}"
            )

        branch_mapping = load_branch_mapping()

    except Exception:
        logger.exception("Startup check failed; no emails were processed.")
        return 2

    email_files = sorted(
        path for path in INCOMING_DIR.iterdir()
        if path.is_file() and path.suffix.lower() == ".html"
    )

    if not email_files:
        logger.info("No HTML email files found in incoming_emails.")
        return 0

    results = dict.fromkeys(("SUCCESS", "DUPLICATE", "FAILED", "REVIEW"), 0)

    for html_path in email_files:
        logger.info("Processing %s", html_path.name)

        result = process_email(html_path, branch_mapping)
        results[result] += 1

    logger.info("=" * 55)
    logger.info("BATCH PROCESSING SUMMARY")
    logger.info("Total emails: %s", len(email_files))
    logger.info("Successful imports: %s", results["SUCCESS"])
    logger.info("Duplicates skipped: %s", results["DUPLICATE"])
    logger.info("Failed emails: %s", results["FAILED"])
    logger.info("Emails requiring review: %s", results["REVIEW"])
    logger.info("=" * 55)

    return 1 if results["FAILED"] or results["REVIEW"] else 0


if __name__ == "__main__":
    sys.exit(main())
