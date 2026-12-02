"""Shared helpers for the CASRA KPI pipeline.

This module consolidates what used to live in five separate files:
    casra_constants  ->  Shared column lists
    casra_dates      ->  Date parsing / range utilities
    casra_config     ->  config.txt reader (SAP credentials)
    casra_paths      ->  Output folder layout
    casra_excel      ->  Excel read/write helpers

The pipeline scripts (access-db, apply_snp_exceptions, generate_hazmat_kpi,
generate_kpi_metrics, the SAP extracts, Run_KPI) all import from here.

Sections are ordered by dependency: constants and dates are defined first
because the Excel helpers at the bottom rely on them.
"""

from __future__ import annotations

import argparse
import subprocess
import time
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd


# ============================================================================
# Constants  (was casra_constants.py)
# ============================================================================

# Columns that contribute to the per-row Errors total (order matches Access q47).
CHECK_COLUMNS = [
    "Check_SNP",
    "Check_UofM",
    "Check_QMAT Extra",
    "Check_QMAT Missing",
    "Check_VType Extra",
    "Check_VType Missing",
    "Check_VType Error",
    "Check_SLoc Missing",
    "Check_SLoc_MRPInd",
    "Check_Batch",
    "Check_MOA",
    "Check_Missing_Model",
    "Check_Missing_MOA_Class",
    "Check_Class_Status",
    "Check_MRPArea",
    "Check_Hazards",
]

CHECK_HAZARDS_COL = "Check_Hazards"
PARTS_CREATED_COL = "Parts Created (ZMNM rows)"
REPORT_DATE_COL = "Report Date"

# Data Quality workbook — column names vary by monthly download.
DQ_DATE_COLUMNS = [
    "Date",
    "DATE",
    "Created on",
    "Created On",
    "Created Date",
    "Creation Date",
]
DQ_PART_COLUMNS = [
    "P/N",
    "P / N",
    "PN",
    "P-N",
    "Part Number",
    "Part No",
    "Part No.",
    "Material Number",
    "Material",
]
DQ_AUDIT_COLUMNS = [
    "Item Category Group",
    "REF",
    "Comment",
    "By",
]


# ============================================================================
# Dates  (was casra_dates.py)
# ============================================================================
#
# Every step of the pipeline (SAP extracts, access-db, apply_snp_exceptions)
# agrees on a single date range. Each script accepts:
#
#     --date-from YYYYMMDD
#     --date-to   YYYYMMDD
#
# When omitted, both default to the previous calendar month. This way each
# script still runs standalone, while Run_KPI.py can drive the whole chain
# with one consistent range.

DATE_FORMAT = "%Y%m%d"


def previous_month_range() -> tuple[str, str]:
    """Return (date_from, date_to) for the previous calendar month, YYYYMMDD."""
    first_of_this_month = date.today().replace(day=1)
    last_of_prev_month = first_of_this_month - timedelta(days=1)
    first_of_prev_month = last_of_prev_month.replace(day=1)
    return (
        first_of_prev_month.strftime(DATE_FORMAT),
        last_of_prev_month.strftime(DATE_FORMAT),
    )


def _validate_yyyymmdd(value: str) -> str:
    try:
        datetime.strptime(value, DATE_FORMAT)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            f"Invalid date '{value}'. Expected YYYYMMDD (e.g. 20260330)."
        ) from exc
    return value


def parse_date_range(description: str = "CASRA KPI step") -> tuple[str, str]:
    """Parse --date-from / --date-to from sys.argv with prev-month fallback.

    Both args are accepted by every step so Run_KPI.py can pass the same
    pair of arguments to all child scripts uniformly. Steps that only
    care about date_from can simply ignore date_to.
    """
    default_from, default_to = previous_month_range()
    parser = argparse.ArgumentParser(description=description)
    parser.add_argument(
        "--date-from",
        type=_validate_yyyymmdd,
        default=default_from,
        help=f"Start date (YYYYMMDD). Default: {default_from} (start of previous month).",
    )
    parser.add_argument(
        "--date-to",
        type=_validate_yyyymmdd,
        default=default_to,
        help=f"End date (YYYYMMDD). Default: {default_to} (end of previous month).",
    )
    args = parser.parse_args()
    return args.date_from, args.date_to


def yyyymmdd_to_date(value) -> date | None:
    """Convert YYYYMMDD (string or Excel int) to a calendar date for Excel output."""
    if value is None:
        return None

    if hasattr(value, "to_pydatetime"):
        try:
            value = value.to_pydatetime()
        except (ValueError, TypeError):
            return None

    if isinstance(value, date) and not isinstance(value, datetime):
        return value
    if isinstance(value, datetime):
        return value.date()

    text = str(value).strip()
    if not text or text.lower() in ("nan", "nat", "none"):
        return None

    # Excel sometimes stores 20260531 as float 20260531.0
    if "." in text:
        text = text.split(".", 1)[0]

    if len(text) >= 8 and text[:8].isdigit():
        try:
            return datetime.strptime(text[:8], DATE_FORMAT).date()
        except ValueError:
            return None

    try:
        parsed = datetime.fromisoformat(text[:10])
        return parsed.date()
    except ValueError:
        return None


# ============================================================================
# Config  (was casra_config.py)
# ============================================================================
#
# Reads config.txt next to the pipeline scripts (SAP credentials, etc.).


def read_config(config_dir: Path | None = None) -> dict[str, str]:
    base = config_dir or Path(__file__).resolve().parent
    config_path = base / "config.txt"
    config_data: dict[str, str] = {}

    with open(config_path, encoding="utf-8") as file:
        for line in file:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "==" in line:
                key, value = line.split("==", 1)
            elif "=" in line:
                key, value = line.split("=", 1)
            else:
                continue
            config_data[key.strip()] = value.strip().strip('"').strip("'")

    return config_data


# ============================================================================
# SAP GUI
# ============================================================================
#
# One copy of the session handling that the ZMNM / ZMMR2199M extracts and the
# HazMat MM03 pass each used to carry their own duplicate of.

SAPSHCUT_EXE = r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\sapshcut.exe"
SAP_SYSTEM = "PR2"
SAP_CLIENT = "320"
SAP_SESSION_TIMEOUT_SECONDS = 60


def launch_sap_gui(username: str, password: str) -> None:
    """Start SAP GUI through sapshcut.exe and log the user on."""
    subprocess.run(
        [
            SAPSHCUT_EXE,
            f"-system={SAP_SYSTEM}",
            f"-client={SAP_CLIENT}",
            f"-user={username}",
            f"-pw={password}",
        ],
        check=False,
    )


def attach_sap_session(timeout_seconds: int = SAP_SESSION_TIMEOUT_SECONDS):
    """Poll for the SAP GUI scripting session. Returns the session, or None on timeout."""
    import win32com.client

    for _ in range(timeout_seconds):
        time.sleep(1)
        try:
            sap_gui_auto = win32com.client.GetObject("SAPGUI")
            if not isinstance(sap_gui_auto, win32com.client.CDispatch):
                continue
            application = sap_gui_auto.GetScriptingEngine
            if not isinstance(application, win32com.client.CDispatch):
                continue
            connection = application.Children(0)
            if not isinstance(connection, win32com.client.CDispatch):
                continue
            session = connection.Children(0)
            if isinstance(session, win32com.client.CDispatch):
                return session
        except Exception:
            continue
    return None


def open_sap_session(username: str, password: str,
                     timeout_seconds: int = SAP_SESSION_TIMEOUT_SECONDS):
    """Log on and return a scripting session, or None if one never appears."""
    launch_sap_gui(username, password)
    session = attach_sap_session(timeout_seconds)
    if session is not None:
        # Printed on every run so that when an extract does fail, the log already
        # says which session it was driving and what was on screen.
        print(f"  SAP session attached - {describe_sap_screen(session)}")
    return session


def describe_sap_screen(session) -> str:
    """Summarise what a session is currently showing, for logs and error messages.

    Every lookup is guarded: this is called when something has already gone
    wrong, and it must not raise on top of the real error.
    """
    parts = []
    for label, read in (
        ("transaction", lambda: session.info.transaction),
        ("program", lambda: session.info.program),
        ("screen", lambda: session.info.screenNumber),
        ("title", lambda: session.findById("wnd[0]").text),
    ):
        try:
            value = read()
        except Exception:
            continue
        if str(value).strip():
            parts.append(f"{label}={value!r}")

    try:
        parts.append(f"POPUP OPEN: {session.findById('wnd[1]').text!r}")
    except Exception:
        pass

    try:
        status = session.findById("wnd[0]/sbar").text
        if str(status).strip():
            parts.append(f"status bar={status!r}")
    except Exception:
        pass

    return ", ".join(parts) or "(could not read the screen)"


def start_transaction(session, tcode: str) -> None:
    """Start a transaction from wherever the session happens to be.

    The '/n' prefix ends whatever transaction is already running first. Without
    it, typing the code into the command field only works from the SAP Easy
    Access screen, and does nothing at all when the session is already inside
    another transaction - which is how a session left over from an earlier run,
    or one the operator already had open, turns into "The control could not be
    found by id" on the first field of the selection screen.
    """
    session.findById("wnd[0]").maximize()
    session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{tcode}"
    session.findById("wnd[0]").sendVKey(0)


def require_control(session, control_id: str, tcode: str,
                    retries: int = 10, wait_seconds: int = 1):
    """Wait for a control to appear, and say what is on screen if it never does.

    Covers the slow case (the selection screen had not finished painting) and
    turns the wrong-screen case into an error that names the cause instead of a
    bare COM "control could not be found by id".
    """
    last_error = None
    for _ in range(retries):
        try:
            return session.findById(control_id)
        except Exception as exc:
            last_error = exc
            time.sleep(wait_seconds)

    raise RuntimeError(
        f"{tcode}: the selection screen never appeared.\n"
        f"  Waited {retries * wait_seconds}s for: {control_id}\n"
        f"  SAP is showing: {describe_sap_screen(session)}\n"
        f"\n"
        f"  If a popup is listed above, clear it in SAP GUI and run again.\n"
        f"  If an unrelated transaction is listed, close the SAP sessions you\n"
        f"  already have open and run again: the script attaches to the first\n"
        f"  session SAP GUI reports, which is not always the one it logged on.\n"
        f"  If {tcode} is listed but the field is not, the selection screen\n"
        f"  itself has changed and the recording needs redoing."
    ) from last_error


def close_sap_session(session) -> None:
    """Close the main window, confirming the "unsaved data" popup if it appears."""
    if session is None:
        return
    try:
        session.findById("wnd[0]").close()
        try:
            session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()
        except Exception:
            pass
    except Exception:
        pass


def config_list(config: dict[str, str], key: str) -> list[str]:
    """Read a comma-separated config.txt value as a list of trimmed strings."""
    return [item.strip() for item in config.get(key, "").split(",") if item.strip()]


# ============================================================================
# Paths  (was casra_paths.py)
# ============================================================================
#
# Folder layout for CASRA_KPI_OUTPUT. Each pipeline stage's files live in their
# own subfolder (same idea as SAP_Extracts/ZMNM and SAP_Extracts/ZMMR2199M).

# The project root is the folder holding src/, LookUp Tables/ and SAP_Extracts/.
# Resolved from this file so the pipeline runs from wherever the folder lives,
# with no machine-specific path to maintain.
ROOT_DIR = Path(__file__).resolve().parent.parent

OUTPUT_ROOT = ROOT_DIR / "CASRA_KPI_OUTPUT"

# access-db.py — KPI output before SNP exceptions
INTERMEDIATE_DIR = OUTPUT_ROOT / "Intermediate"

# apply_snp_exceptions.py — final detail output after SNP exceptions
SNP_FINAL_DIR = OUTPUT_ROOT / "SNP_Final"

# generate_kpi_metrics.py — one-row metrics workbook per run
KPI_METRICS_DIR = OUTPUT_ROOT / "KPI_Metrics"

# generate_hazmat_kpi.py — HazMat KPI debug workbook
HAZMAT_KPI_DIR = OUTPUT_ROOT / "HazMat_KPI"

# generate_kpi_metrics.py — accumulating history for Power BI
KPI_MASTER_DIR = OUTPUT_ROOT / "KPI_Master"

LOOKUP_DIR = ROOT_DIR / "LookUp Tables"
SAP_DIR = ROOT_DIR / "SAP_Extracts"


def ensure_output_dirs() -> None:
    for folder in (
        INTERMEDIATE_DIR,
        SNP_FINAL_DIR,
        KPI_METRICS_DIR,
        HAZMAT_KPI_DIR,
        KPI_MASTER_DIR,
    ):
        folder.mkdir(parents=True, exist_ok=True)


def output_period_suffix(date_from: str, date_to: str) -> str:
    return f"{date_from}_{date_to}"


def intermediate_output(date_from: str, date_to: str) -> Path:
    suffix = output_period_suffix(date_from, date_to)
    return INTERMEDIATE_DIR / f"CASRA_KPI_OUTPUT_{suffix}.xlsx"


def snp_final_output(date_from: str, date_to: str) -> Path:
    suffix = output_period_suffix(date_from, date_to)
    return SNP_FINAL_DIR / f"CASRA_KPI_OUTPUT_{suffix}_FINAL.xlsx"


def kpi_metrics_output(date_from: str, date_to: str) -> Path:
    suffix = output_period_suffix(date_from, date_to)
    return KPI_METRICS_DIR / f"CASRA_KPI_METRICS_{suffix}.xlsx"


def kpi_master_output() -> Path:
    return KPI_MASTER_DIR / "CASRA_KPI_METRICS_MASTER.xlsx"


def hazmat_kpi_output(run_date: str) -> Path:
    return HAZMAT_KPI_DIR / f"CASRA_HAZMAT_KPI_{run_date}.xlsx"


# ============================================================================
# Excel helpers  (was casra_excel.py)
# ============================================================================
#
# Read/write helpers shared across the pipeline. These rely on the constants
# and date utilities defined above.


def validate_file(path: Path, label: str) -> Path:
    if not path.exists():
        raise FileNotFoundError(f"{label} file not found: {path}")
    return path


def normalize_header(value) -> str:
    text = str(value).replace("\u00a0", " ")
    return " ".join(text.strip().split())


def normalize_material_key(value) -> str:
    """Stable part-number key for matching ZMNM, Final Output, and DQ files."""
    if pd.isna(value):
        return ""
    if isinstance(value, bool):
        return str(value).strip().upper()
    if isinstance(value, int):
        return str(value).upper()
    if isinstance(value, float):
        if value == int(value):
            return str(int(value))
        text = str(value).strip()
    else:
        text = str(value).replace("\u00a0", " ").strip()
    if text.endswith(".0"):
        head = text[:-2]
        if head.isdigit() or (head.startswith("-") and head[1:].isdigit()):
            text = head
    return text.upper()


def find_col(df: pd.DataFrame, possible_names: list[str], label: str | None = None) -> str:
    lookup = {normalize_header(col).lower(): col for col in df.columns}
    for name in possible_names:
        key = normalize_header(name).lower()
        if key in lookup:
            return lookup[key]
    display = label or possible_names[0]
    raise KeyError(
        f"Missing {display} column. Tried: {possible_names}\n"
        f"Columns found in file: {list(df.columns)}"
    )


def read_excel_access(path: Path) -> pd.DataFrame:
    """Load workbook for access-db (string dtype, Access-style null handling)."""
    df = pd.read_excel(path, dtype=str)
    df.columns = [normalize_header(c) for c in df.columns]
    for col in df.columns:
        df[col] = df[col].astype("string").replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})
    return df


def read_excel_table(path: Path, dtype=object) -> pd.DataFrame:
    df = pd.read_excel(path, dtype=dtype)
    df.columns = [normalize_header(c) for c in df.columns]
    return df


def add_report_date_column(df: pd.DataFrame, report_date: date | None = None) -> pd.DataFrame:
    """Insert Report Date as the first column on a detail output sheet."""
    df = df.copy()
    if REPORT_DATE_COL in df.columns:
        df = df.drop(columns=[REPORT_DATE_COL])
    df.insert(0, REPORT_DATE_COL, report_date or date.today())
    return df


def read_run_summary(path: Path) -> pd.DataFrame:
    try:
        return pd.read_excel(path, sheet_name="Run Summary", dtype=object)
    except (ValueError, KeyError):
        return pd.DataFrame()


def read_data_quality_file(path: Path) -> pd.DataFrame:
    """Load DQ workbook; auto-detect sheet and header row."""
    xl = pd.ExcelFile(path)

    for sheet_name in xl.sheet_names:
        raw = pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=object)
        for header_row in range(min(20, len(raw))):
            headers = [normalize_header(v) for v in raw.iloc[header_row].tolist()]
            probe = pd.DataFrame(raw.iloc[header_row + 1 :].values, columns=headers)
            probe = probe.dropna(how="all").reset_index(drop=True)
            if probe.empty:
                continue
            try:
                find_col(probe, DQ_DATE_COLUMNS, "Date")
                find_col(probe, DQ_PART_COLUMNS, "P/N")
                print(f"  Data Quality: sheet '{sheet_name}', header row {header_row + 1}")
                return probe
            except KeyError:
                continue

    df = read_excel_table(path)
    find_col(df, DQ_DATE_COLUMNS, "Date")
    find_col(df, DQ_PART_COLUMNS, "P/N")
    return df


def coerce_check_columns(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    df = df.copy()
    for col in columns:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0).astype(int)
    return df