"""
Employee Shift Attendance Reporting
-----------------------------------
Day shift:   06:30 to 15:00
Night shift: 18:30 to 03:00 next day

Run examples:
    python attendance_report.py --shift day
    python attendance_report.py --shift night
    python attendance_report.py --shift night --shift-date 2026-11-27

Install:
    pip install pandas openpyxl pyodbc python-dotenv xlrd
"""

import argparse
import logging
import os
import re
import smtplib
import sys
from datetime import date, datetime, time, timedelta
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
import pyodbc
from dotenv import load_dotenv


BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", BASE_DIR / "attendance_reports"))
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

# Attendance working files. The permanent bootstrap file is never overwritten
# or deleted. Original and filtered shift files are stored date-wise.
DATA_DIR = Path(os.getenv("ATTENDANCE_DATA_DIR", BASE_DIR / "attendance_data"))
PERMANENT_DIR = DATA_DIR / "permanent"
ORIGINAL_DIR = DATA_DIR / "original"
FILTERED_DIR = DATA_DIR / "filtered"
STATE_DIR = DATA_DIR / "email_success"

for folder in (PERMANENT_DIR, ORIGINAL_DIR, FILTERED_DIR, STATE_DIR):
    folder.mkdir(parents=True, exist_ok=True)

PERMANENT_DAY_FILE = PERMANENT_DIR / "day_attendence.xlsx"

logging.basicConfig(
    filename=BASE_DIR / "attendance_report.log",
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)
console = logging.StreamHandler(sys.stdout)
console.setLevel(logging.INFO)
logging.getLogger().addHandler(console)


def env_required(name):
    value = os.getenv(name)
    if not value:
        raise ValueError(f"Missing required setting in .env: {name}")
    return value


def parse_recipients(value):
    return [item.strip() for item in (value or "").split(",") if item.strip()]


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


def load_employee_master():
    file_path = Path(env_required("EMPLOYEE_MASTER_FILE"))
    sheet_name = os.getenv("EMPLOYEE_MASTER_SHEET", "0")

    if not file_path.is_absolute():
        file_path = BASE_DIR / file_path

    if not file_path.exists():
        raise FileNotFoundError(f"Employee master Excel file not found: {file_path}")

    # Read identifiers as text to preserve codes that contain leading zeroes.
    sheet_arg = int(sheet_name) if sheet_name.isdigit() else sheet_name
    master = pd.read_excel(file_path, sheet_name=sheet_arg, dtype="string")

    required_columns = [
        "Employee Code", "First name", "Middle name", "Last name",
        "Department", "Sub department"
    ]
    missing = [col for col in required_columns if col not in master.columns]
    if missing:
        raise ValueError(f"Missing columns in employee Excel file: {missing}")

    master["Employee Code"] = master["Employee Code"].astype("string").str.strip()
    master = master[
        master["Employee Code"].notna() & (master["Employee Code"] != "")
    ].copy()

    # If duplicate employee master codes exist, keep the first and log the issue.
    duplicate_count = int(master["Employee Code"].duplicated().sum())
    if duplicate_count:
        logging.warning(
            "%s duplicate Employee Code entries found in master; keeping first occurrence.",
            duplicate_count,
        )
        master = master.drop_duplicates(subset=["Employee Code"], keep="first")

    name_columns = ["First name", "Middle name", "Last name"]
    master["Employee Name"] = (
        master[name_columns].fillna("").astype(str).agg(" ".join, axis=1)
        .str.replace(r"\s+", " ", regex=True).str.strip()
    )

    for col in ["Department", "Sub department"]:
        master[col] = master[col].fillna("Not specified").astype(str).str.strip()
        master.loc[master[col] == "", col] = "Not specified"

    return master[["Employee Code", "Employee Name", "Department", "Sub department"]]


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


def load_staff_snapshot_codes():
    """Load employee codes from the separate staff snapshot Excel file."""
    file_path = BASE_DIR / "master_data" / "Snapshot_attendence_staff.xls"

    if not file_path.exists():
        raise FileNotFoundError(f"Staff snapshot Excel file not found: {file_path}")

    staff = pd.read_excel(file_path, dtype="string")

    # Normalize whitespace so headers such as 'Employee   Code' are accepted.
    normalized_columns = {
        re.sub(r"\s+", " ", str(column)).strip().casefold(): column
        for column in staff.columns
    }
    employee_code_column = normalized_columns.get("employee code")
    if employee_code_column is None:
        raise ValueError(
            f"Employee Code column is missing in staff snapshot: {file_path}. "
            f"Available columns: {list(staff.columns)}"
        )

    codes = staff[employee_code_column].astype("string").str.strip()
    codes = codes[codes.notna() & (codes != "")]
    return set(codes.drop_duplicates().tolist())


def build_report(filtered_codes, master):
    """Map filtered codes to worker master, then exclude staff snapshot matches from unmatched."""
    merged = filtered_codes.merge(
        master,
        left_on="EmpCode",
        right_on="Employee Code",
        how="left",
        indicator=True,
    )

    # Worker-master matches are the only employees counted department-wise.
    mapped = merged[merged["_merge"] == "both"].copy()

    # Check only worker-master nonmatches against the separate staff snapshot.
    worker_unmapped_rows = merged[merged["_merge"] == "left_only"].copy()
    worker_unmapped_ids = (
        worker_unmapped_rows[["EmpCode"]]
        .drop_duplicates()
        .reset_index(drop=True)
    )

    if not worker_unmapped_ids.empty:
        staff_snapshot_codes = load_staff_snapshot_codes()
        staff_match_mask = worker_unmapped_ids["EmpCode"].isin(staff_snapshot_codes)
        staff_match_count = int(staff_match_mask.sum())
        unmapped_ids = worker_unmapped_ids[~staff_match_mask].copy()
        logging.info(
            "Staff snapshot matches excluded from unmatched employees: %s",
            staff_match_count,
        )
    else:
        unmapped_ids = worker_unmapped_ids
        logging.info("No worker-master unmatched codes; staff snapshot check skipped.")

    unmapped_ids = (
        unmapped_ids.drop_duplicates(subset=["EmpCode"])
        .sort_values("EmpCode")
        .reset_index(drop=True)
    )
    unmapped_count = len(unmapped_ids)

    if mapped.empty:
        summary = pd.DataFrame(
            columns=["Department", "Sub department", "Total Count"]
        )
    else:
        summary = (
            mapped.groupby(
                ["Department", "Sub department"], dropna=False
            )["EmpCode"]
            .nunique()
            .reset_index(name="Total Count")
            .sort_values(["Department", "Sub department"])
            .reset_index(drop=True)
        )

    if unmapped_count:
        summary = pd.concat(
            [
                summary,
                pd.DataFrame([{
                    "Department": "Unmapped Employees",
                    "Sub department": "Unmapped Employees",
                    "Total Count": unmapped_count,
                }]),
            ],
            ignore_index=True,
        )

    grand_total = int(filtered_codes["EmpCode"].nunique())
    summary = pd.concat(
        [
            summary,
            pd.DataFrame([{
                "Department": "Grand Total",
                "Sub department": "",
                "Total Count": grand_total,
            }]),
        ],
        ignore_index=True,
    )

    mapped_count = int(mapped["EmpCode"].nunique())
    return summary, unmapped_ids, unmapped_count, mapped_count, grand_total


def write_excel_report(shift, shift_date, start_dt, end_dt, summary, unmapped_ids):
    filename = f"{shift}_shift_attendance_{shift_date:%Y%m%d}.xlsx"
    output_path = OUTPUT_DIR / filename

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Attendance Summary", index=False)
        unmapped_ids.to_excel(writer, sheet_name="Unmapped Employees", index=False)

        for sheet_name in ("Attendance Summary", "Unmapped Employees"):
            worksheet = writer.book[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:
                max_length = max(
                    (len(str(cell.value)) if cell.value is not None else 0)
                    for cell in column_cells
                )
                worksheet.column_dimensions[
                    column_cells[0].column_letter
                ].width = min(max(max_length + 2, 16), 40)

        summary_sheet = writer.book["Attendance Summary"]
        for cell in summary_sheet[summary_sheet.max_row]:
            cell.font = cell.font.copy(bold=True)

    logging.info(
        "Report saved: %s | %s shift | %s to %s",
        output_path, shift, start_dt, end_dt,
    )
    return output_path


def send_email(shift, shift_date, start_dt, end_dt, attachment,
               summary, unmapped_count, mapped_count, grand_total):
    recipients_key = "DAY_SHIFT_EMAILS" if shift == "day" else "NIGHT_SHIFT_EMAILS"
    cc_key = "DAY_SHIFT_CC" if shift == "day" else "NIGHT_SHIFT_CC"

    recipients = parse_recipients(os.getenv(recipients_key))
    cc_recipients = parse_recipients(os.getenv(cc_key))

    if not recipients:
        raise ValueError(f"No recipients configured in .env setting {recipients_key}")

    smtp_host = env_required("SMTP_HOST")
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    smtp_username = env_required("SMTP_USERNAME")
    smtp_password = env_required("SMTP_PASSWORD")
    sender = os.getenv("EMAIL_FROM", smtp_username)
    use_ssl = os.getenv("SMTP_USE_SSL", "false").lower() in ("true", "yes", "1")

    message = EmailMessage()
    message["Subject"] = f"{shift.title()} Shift Attendance Report - {shift_date:%d-%b-%Y}"
    message["From"] = sender
    message["To"] = ", ".join(recipients)
    if cc_recipients:
        message["Cc"] = ", ".join(cc_recipients)
    message.set_content(
        f"""Dear Team,

Please find attached the {shift} shift attendance report.

employees in hrone data: {mapped_count}
employees not in hrone data: {unmapped_count}
Total employee : {grand_total}

Regards,
Automated Attendance Reporting
"""
    )

    with open(attachment, "rb") as file:
        message.add_attachment(
            file.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=attachment.name,
        )

    if use_ssl:
        with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=30) as server:
            server.login(smtp_username, smtp_password)
            server.send_message(message, to_addrs=recipients + cc_recipients)
    else:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
            server.ehlo()
            server.starttls()
            server.ehlo()
            server.login(smtp_username, smtp_password)
            server.send_message(message, to_addrs=recipients + cc_recipients)

    logging.info("Email sent to: %s | CC: %s", ", ".join(recipients), ", ".join(cc_recipients) or "(none)")


def success_marker(shift, shift_date):
    return STATE_DIR / f"{shift}_email_sent_{shift_date:%Y%m%d}.success"


def cleanup_previous_month_files(current_month_first_date):
    """
    Delete previous month's date-wise original and filtered files only.
    Never delete the permanent bootstrap reference or generated reports.
    """
    previous_month = current_month_first_date.replace(day=1) - timedelta(days=1)
    month_token = previous_month.strftime("%Y%m")
    deleted_count = 0

    for folder in (ORIGINAL_DIR, FILTERED_DIR):
        for path in folder.glob("*.xlsx"):
            date_token = path.stem[-8:]
            if len(date_token) == 8 and date_token.isdigit() and date_token.startswith(month_token):
                try:
                    path.unlink()
                    deleted_count += 1
                    logging.info("Monthly cleanup deleted: %s", path)
                except OSError:
                    logging.exception("Could not delete monthly file: %s", path)

    logging.info(
        "Monthly cleanup completed for %s. Deleted %s files. "
        "Permanent reference and generated reports were preserved.",
        month_token, deleted_count,
    )


def maybe_cleanup_previous_month(shift_date):
    """
    Called after a shift email succeeds. Cleanup only after both day and night
    reports for the first calendar date of the new month have emailed.
    """
    if shift_date.day != 1:
        return

    day_marker = success_marker("day", shift_date)
    night_marker = success_marker("night", shift_date)
    if day_marker.exists() and night_marker.exists():
        cleanup_previous_month_files(shift_date)
    else:
        logging.info(
            "Monthly cleanup deferred; waiting for both first-day email markers."
        )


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

    # 3. Only now map filtered EmpCodes against the Employee Master.
    master = load_employee_master()
    summary, unmapped_ids, unmapped_count, mapped_count, grand_total = build_report(
        filtered_codes, master
    )

    # 4. Generate the Excel report with summary and unmapped-ID worksheets.
    report_path = write_excel_report(
        args.shift, shift_date, start_dt, end_dt, summary, unmapped_ids
    )

    # 5. Email report. Mark success only after SMTP confirms send_message.
    send_email(
        args.shift, shift_date, start_dt, end_dt, report_path,
        summary, unmapped_count, mapped_count, grand_total,
    )
    success_marker(args.shift, shift_date).write_text(
        datetime.now().isoformat(timespec="seconds"), encoding="utf-8"
    )

    # 6. After both first-day and first-night emails of a new month succeed,
    # remove the previous month's original/filtered working files only.
    maybe_cleanup_previous_month(shift_date)

    logging.info(
        "Completed successfully. Original=%s | Filtered=%s | Report=%s",
        original_path, filtered_path, report_path,
    )


if __name__ == "__main__":
    try:
        main()
    except Exception:
        logging.exception("Attendance report process failed.")
        raise
