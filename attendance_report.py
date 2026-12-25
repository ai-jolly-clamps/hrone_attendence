"""
Employee Shift Attendance Reporting
-----------------------------------
Day shift:   06:30 to 15:00
Night shift: 18:30 to 03:00 next day

Run examples:
    python attendance_report.py --shift day
    python attendance_report.py --shift night
    python attendance_report.py --shift night --shift-date 2026-12-21

Install:
    pip install -r requirements.txt
"""

import argparse
import logging
import os
from pathlib import Path
import sys
from datetime import date, datetime, time, timedelta


import pandas as pd
import pyodbc
from dotenv import load_dotenv


BASE_DIR = Path(__file__).resolve().parent

load_dotenv(BASE_DIR / ".env")


# Load .env before importing modules that initialize output/state directories.
from attendance_analysis import (
    load_employee_master, build_report, build_mapped_ids, write_excel_report,
    build_shift_wise_trend, write_shift_trend_workbook,
    build_shift_attendance_metrics,
)
from attendance_absenteeism import build_absenteeism_report
from attendance_email import (
    send_email,
    send_production_subsection_emails,
    success_marker,
    maybe_cleanup_previous_month,
)

OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", BASE_DIR / "attendance_reports"))
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


DATA_DIR = Path(os.getenv("ATTENDANCE_DATA_DIR", BASE_DIR / "attendance_data"))
PERMANENT_DIR = DATA_DIR / "permanent"
ORIGINAL_DIR = DATA_DIR / "original"
FILTERED_DIR = DATA_DIR / "filtered"
SHIFT_COUNT_DIR = Path(os.getenv("SHIFT_COUNT_DIR", r"D:\hrone_attendence\attendence_count"))
STATE_DIR = DATA_DIR / "email_success"

for folder in (PERMANENT_DIR, ORIGINAL_DIR, FILTERED_DIR, STATE_DIR):
    folder.mkdir(parents=True, exist_ok=True)

PERMANENT_DAY_FILE = PERMANENT_DIR / "day_attendence.xlsx"
LOG_DIR = BASE_DIR / "logs"
LOG_DIR.mkdir(parents=True, exist_ok=True)
LOG_FILE = LOG_DIR / "attendance_report.log"
try:
    logging.basicConfig(
        filename=LOG_FILE,
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        encoding="utf-8",
        force=True
    )
except PermissionError:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        force=True
    )
    print(f"WARNING: Cannot write to log file: {LOG_FILE}")


console = logging.StreamHandler(sys.stdout)
console.setLevel(logging.INFO)
logging.getLogger().addHandler(console)


def env_required(name):
    value = os.getenv(name)
    if not value:
        raise ValueError(f"Missing required setting in .env: {name}")
    return value

def get_sql_connection():
    driver = os.getenv("SQL_DRIVER", "ODBC Driver 18 for SQL Server")
    server = env_required("SQL_SERVER")
    database = env_required("SQL_DATABASE")
    trusted = os.getenv("SQL_TRUSTED_CONNECTION", "yes").lower() in ("yes", "true", "1")

    parts = [
        f"DRIVER={{{driver}}}",
        f"SERVER={server}",
        f"DATABASE={database}",
        "TrustServerCertificate=yes",
    ]

    if trusted:
        parts.append("Trusted_Connection=yes")
    else:
        parts.extend([
            f"UID={env_required('SQL_USERNAME')}",
            f"PWD={env_required('SQL_PASSWORD')}",
        ])

    return pyodbc.connect(";".join(parts) + ";")


def get_shift_window(shift, shift_date):
    """shift_date is the date on which the shift starts."""
    if shift == "day":
        start_dt = datetime.combine(shift_date, time(6, 30))
        end_dt = datetime.combine(shift_date, time(15, 0))
    elif shift == "night":
        start_dt = datetime.combine(shift_date, time(18, 30))
        end_dt = datetime.combine(shift_date + timedelta(days=1), time(3, 0))
    else:
        raise ValueError("Shift must be 'day' or 'night'")
    return start_dt, end_dt

def fetch_attendance(start_dt, end_dt):
    table = env_required("SQL_ATTENDANCE_TABLE")
    # Configure SQL_ATTENDANCE_TABLE as a trusted table name, e.g. dbo.EmployeePunchIn.
    query = f"""
        SELECT EmpCode, LogDate, Deviceid, Direction
        FROM {table}
        WHERE LogDate >= ? AND LogDate < ?
          AND EmpCode IS NOT NULL
    """
    with get_sql_connection() as connection:
        df = pd.read_sql_query(query, connection, params=[start_dt, end_dt])

    if df.empty:
        return pd.DataFrame(columns=["EmpCode", "LogDate", "Deviceid", "Direction"])

    df["EmpCode"] = df["EmpCode"].astype("string").str.strip()
    df = df[df["EmpCode"].notna() & (df["EmpCode"] != "")]
    return df

def attendance_file(directory, shift, shift_date, suffix):
    return directory / f"{shift}_{suffix}_{shift_date:%Y%m%d}.xlsx"

def save_emp_codes(codes, path):
    """Save unique EmpCodes as a one-column Excel file."""
    path.parent.mkdir(parents=True, exist_ok=True)
    codes[["EmpCode"]].to_excel(path, index=False, engine="openpyxl")
    logging.info("Saved %s EmpCodes to %s", len(codes), path)

def load_emp_codes(path):
    if not path.exists():
        raise FileNotFoundError(
            f"Required previous-shift filtered file is missing: {path}. "
            "Processing stopped to avoid an incorrect attendance calculation."
        )
    df = pd.read_excel(path, dtype={"EmpCode": "string"})
    if "EmpCode" not in df.columns:
        raise ValueError(f"EmpCode column is missing in {path}")
    df["EmpCode"] = df["EmpCode"].astype("string").str.strip()
    df = df[df["EmpCode"].notna() & (df["EmpCode"] != "")]
    return df.drop_duplicates(subset=["EmpCode"])[["EmpCode"]].reset_index(drop=True)

def unique_emp_codes(attendance):
    if attendance.empty:
        return pd.DataFrame(columns=["EmpCode"])
    codes = attendance[["EmpCode"]].copy()
    codes["EmpCode"] = codes["EmpCode"].astype("string").str.strip()
    codes = codes[codes["EmpCode"].notna() & (codes["EmpCode"] != "")]
    return (
        codes.drop_duplicates(subset=["EmpCode"])
        .sort_values("EmpCode")
        .reset_index(drop=True)
    )

def calculate_filtered_attendance(shift, shift_date, original_codes):
    """
    Day D = original day D minus filtered night D-1.
    Night D = original night D minus filtered day D.
    First-ever day is the bootstrap: it is saved permanently and used as
    that date's day-filter file.
    """
    original_path = attendance_file(
        ORIGINAL_DIR, shift, shift_date, "attendence"
    )
    filtered_path = attendance_file(
        FILTERED_DIR, shift, shift_date, "filter"
    )

    # Date-wise source and filtered files are immutable. A rerun must not
    # silently replace historical inputs or alter later calculations.
    if original_path.exists():
        raise FileExistsError(
            f"Original attendance file already exists: {original_path}. "
            "No existing date-wise file was overwritten."
        )
    if filtered_path.exists():
        raise FileExistsError(
            f"Filtered attendance file already exists: {filtered_path}. "
            "No existing date-wise file was overwritten."
        )

    # Save every unique SQL EmpCode before master mapping, including unmapped IDs.
    save_emp_codes(original_codes, original_path)

    if shift == "day":
        previous_night_date = shift_date - timedelta(days=1)
        previous_night_file = attendance_file(
            FILTERED_DIR, "night", previous_night_date, "filter"
        )

        if previous_night_file.exists():
            previous_codes = load_emp_codes(previous_night_file)
            previous_set = set(previous_codes["EmpCode"].tolist())
            filtered = original_codes[
                ~original_codes["EmpCode"].isin(previous_set)
            ].copy()
            logging.info(
                "Day filtering: original day minus previous filtered night: %s",
                previous_night_file,
            )
        elif not PERMANENT_DAY_FILE.exists():
            # First-ever day only. This permanent file is never changed/deleted.
            filtered = original_codes.copy()
            save_emp_codes(original_codes, PERMANENT_DAY_FILE)
            logging.info("Created permanent first-day reference: %s", PERMANENT_DAY_FILE)
        else:
            raise FileNotFoundError(
                f"Previous night's filtered file is missing: {previous_night_file}. "
                "Permanent bootstrap already exists; refusing to use it as a "
                "substitute for a missing previous-shift file."
            )
    else:
        same_day_file = attendance_file(
            FILTERED_DIR, "day", shift_date, "filter"
        )
        same_day_codes = load_emp_codes(same_day_file)
        same_day_set = set(same_day_codes["EmpCode"].tolist())
        filtered = original_codes[
            ~original_codes["EmpCode"].isin(same_day_set)
        ].copy()
        logging.info(
            "Night filtering: original night minus same-date filtered day: %s",
            same_day_file,
        )

    filtered = (
        filtered.drop_duplicates(subset=["EmpCode"])
        .sort_values("EmpCode")
        .reset_index(drop=True)
    )
    save_emp_codes(filtered, filtered_path)
    return filtered, original_path, filtered_path


def main():
    parser = argparse.ArgumentParser(
        description="Generate sequential employee shift attendance report."
    )
    parser.add_argument("--shift", choices=["day", "night"], required=True)
    parser.add_argument(
        "--shift-date",
        help="Date on which the shift starts, in YYYY-MM-DD format. "
             "Defaults to today; night runs before 06:30 AM default to yesterday.",
    )
    args = parser.parse_args()

    now = datetime.now()
    if args.shift_date:
        shift_date = date.fromisoformat(args.shift_date)
    elif args.shift == "night" and now.time() < time(6, 30):
        shift_date = now.date() - timedelta(days=1)
    else:
        shift_date = now.date()

    start_dt, end_dt = get_shift_window(args.shift, shift_date)
    logging.info(
        "Starting %s shift report for %s (%s to %s)",
        args.shift, shift_date, start_dt, end_dt,
    )

    # 1. Fetch SQL attendance and reduce to unique EmpCodes before master mapping.
    attendance = fetch_attendance(start_dt, end_dt)
    original_codes = unique_emp_codes(attendance)
    logging.info("Unique EmpCodes fetched from SQL: %s", len(original_codes))

    # 2. Save original date-wise data and calculate filtered date-wise data.
    filtered_codes, original_path, filtered_path = calculate_filtered_attendance(
        args.shift, shift_date, original_codes
    )

    # 3. Build Mapped IDs first. This is the single source for employee,
    #    department-wise and gender-wise report calculations.
    master = load_employee_master()
    mapped_ids = build_mapped_ids(filtered_codes, master, attendance)

    (
        summary, unmapped_ids, unmapped_count, mapped_count, grand_total,
        gender_analysis,
    ) = build_report(filtered_codes, master, mapped_ids)

    # 4. Build absenteeism from ORIGINAL ESSL files only. Existing shift filtering
    #    and its output files remain unchanged.
    # Finalize absenteeism during the night-shift run (normally the
    # following morning). The builder verifies that BOTH original day and
    # night files exist for shift_date. Normal attendance reporting continues
    # even when the absenteeism report is not ready.
    absenteeism_details = None
    absenteeism_summary = None
    absenteeism_meta = {
        "ready": False,
        "report_skipped_reason": "Absenteeism is generated only during the night-shift run.",
    }

    if args.shift == "night":
        absenteeism_details, absenteeism_summary, absenteeism_meta = (
            build_absenteeism_report(shift_date, master)
        )
        if not absenteeism_meta.get("ready"):
            logging.info(
                "Absenteeism worksheet skipped: %s",
                absenteeism_meta.get(
                    "report_skipped_reason",
                    "the required original day and night files are not both available",
                ),
            )
        else:
            logging.info("Absenteeism report is ready for %s", shift_date.isoformat())

    # 5. Build the trend from historical report Total Count values and the
    #    current build_report() grand_total. This adds the current shift
    #    immediately while leaving the other shift blank until available.
    shift_trend_data = build_shift_wise_trend(
        SHIFT_COUNT_DIR, args.shift, shift_date, grand_total
    )
    trend_report_path = write_shift_trend_workbook(shift_trend_data, shift_date)

    # 5a. Build day-wise (day + night) metrics & HROne Unmapped report during night shift only.
    if args.shift == "night":
        attendance_metrics_daily, attendance_metrics_averages, hrone_unmapped_data = (
            build_shift_attendance_metrics(
                args.shift,
                shift_date,
                mapped_ids,
                unmapped_ids,
                filtered_codes,
                sql_connection_fn=get_sql_connection,
            )
        )
    else:
        attendance_metrics_daily, attendance_metrics_averages, hrone_unmapped_data = (
            None, None, None
        )

    # 6. Generate the same daily workbook with the shift-wise trend graph.
    report_path = write_excel_report(
        args.shift, shift_date, start_dt, end_dt,
        summary, unmapped_ids, gender_analysis,
        absenteeism_details=absenteeism_details,
        absenteeism_summary=absenteeism_summary,
        absenteeism_meta=absenteeism_meta,
        mapped_ids=mapped_ids,
        shift_trend_data=shift_trend_data,
        attendance_metrics_daily=attendance_metrics_daily,
        attendance_metrics_averages=attendance_metrics_averages,
        hrone_unmapped_data=hrone_unmapped_data,
    )

    # 7. Email report. Mark success only after SMTP confirms send_message.
    send_email(
        args.shift, shift_date, start_dt, end_dt, report_path,
        summary, unmapped_count, mapped_count, grand_total,
        trend_attachment=trend_report_path,
    )
    success_marker(args.shift, shift_date).write_text(
        datetime.now().isoformat(timespec="seconds"), encoding="utf-8"
    )

    # 7a. Send Production subsection-wise summary emails (non-blocking).
    try:
        send_production_subsection_emails(
            args.shift, shift_date, start_dt, end_dt, summary
        )
    except Exception:
        logging.exception("Production subsection email step failed.")
        

    # 8. After both first-day and first-night emails of a new month succeed,
    # remove the previous month's original/filtered working files only.
    maybe_cleanup_previous_month(shift_date)

    logging.info(
        "Completed successfully. Original=%s | Filtered=%s | Report=%s | Trend=%s",
        original_path, filtered_path, report_path, trend_report_path,
    )


if __name__ == "__main__":
    try:
        main()
    except Exception:
        logging.exception("Attendance report process failed.")
        raise
