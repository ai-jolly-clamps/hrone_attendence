"""
Absenteeism analysis based on immutable ORIGINAL ESSL attendance files.

A calendar date is considered complete only when both day and night original
attendance files exist. An employee is present for a date if their EmpCode
appears in either shift. Incomplete dates never increase an absence streak.
"""
import logging
import os
from datetime import timedelta
from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.getenv("ATTENDANCE_DATA_DIR", BASE_DIR / "attendance_data"))
ORIGINAL_DIR = DATA_DIR / "original"


def _attendance_file(shift, attendance_date, original_dir):
    return Path(original_dir) / (
        f"{shift}_attendence_{attendance_date:%Y%m%d}.xlsx"
    )


def _read_codes(path):
    frame = pd.read_excel(path, dtype={"EmpCode": "string"})
    if "EmpCode" not in frame.columns:
        raise ValueError(f"EmpCode column is missing in original attendance file: {path}")
    codes = frame["EmpCode"].astype("string").str.strip()
    codes = codes[codes.notna() & (codes != "")]
    return set(codes.drop_duplicates().tolist())


def build_absenteeism_report(as_of_date, employee_master, original_dir=None,
                              lookback_days=None):
    """
    Build absenteeism for a completed attendance date.

    Call this on the following morning, passing the previous attendance date
    as ``as_of_date``. A report is ready only when BOTH original day and night
    files exist for that date. If either is missing, the function returns an
    empty result and metadata with ``ready=False``; callers should not publish
    the absenteeism sheet/report until it is ready.

    Sundays are excluded completely for every employee: Sunday files and
    punches are ignored, Sundays do not break or extend absence streaks, and
    they are not included in complete-history counts. Monday-Saturday count
    as attendance days (including Saturdays).

    Categories are mutually exclusive:
      * 3-4 consecutive working-day absences: Major Absenteeism
      * 5-10 consecutive working-day absences: On Leave
      * 11+ consecutive working-day absences: Left

    One- or two-day absences are omitted. Possible Left remains a prediction
    status only; it is not a fourth category.

    Returns (details_df, category_summary_df, metadata).
    """
    original_dir = Path(original_dir or ORIGINAL_DIR)
    if lookback_days is None:
        lookback_days = int(os.getenv("ABSENTEEISM_LOOKBACK_DAYS", "15"))
    lookback_days = max(1, min(int(lookback_days), 15))

    columns = [
        "EmpCode", "Employee Name", "Department", "Sub department", "Business Unit",
        "Consecutive Absence Days", "Category", "Last Seen Date",
        "Latest Complete Date", "Current Day Status",
        "Complete History Days Available", "Contiguous Complete Days Used",
        "Prediction Status",
    ]
    category_order = ["Major Absenteeism", "On Leave", "Left"]

    def empty_result(metadata):
        details = pd.DataFrame(columns=columns)
        summary = pd.DataFrame([
            {"Category": category, "Employee Count": 0}
            for category in category_order
        ])
        return details, summary, metadata

    # Sunday is a non-attendance day and must never be treated as an absence
    # day or as a reportable attendance date.
    if as_of_date.weekday() == 6:
        metadata = {
            "ready": False,
            "report_skipped_reason": "Sunday is excluded from absenteeism reporting",
            "lookback_start": as_of_date - timedelta(days=lookback_days - 1),
            "lookback_end": as_of_date,
            "lookback_days": lookback_days,
            "complete_history_days": 0,
            "contiguous_complete_days": 0,
            "latest_complete_date": None,
            "current_day_complete": False,
            "potential_left_prediction_count": 0,
            "missing_dates": [],
        }
        logging.info("Absenteeism report skipped: %s is Sunday", as_of_date)
        return empty_result(metadata)

    start_date = as_of_date - timedelta(days=lookback_days - 1)
    calendar_dates = [
        start_date + timedelta(days=i) for i in range(lookback_days)
    ]
    # Retain the 15-calendar-day lookback cap, but only assess Monday-Saturday.
    working_dates = [d for d in calendar_dates if d.weekday() != 6]

    target_day_file = _attendance_file("day", as_of_date, original_dir)
    target_night_file = _attendance_file("night", as_of_date, original_dir)
    if not (target_day_file.exists() and target_night_file.exists()):
        missing = []
        if not target_day_file.exists():
            missing.append("day")
        if not target_night_file.exists():
            missing.append("night")
        metadata = {
            "ready": False,
            "report_skipped_reason": (
                "Waiting for both original day and night files for "
                f"{as_of_date}: missing {', '.join(missing)}"
            ),
            "lookback_start": start_date,
            "lookback_end": as_of_date,
            "lookback_days": lookback_days,
            "complete_history_days": 0,
            "contiguous_complete_days": 0,
            "latest_complete_date": None,
            "current_day_complete": False,
            "potential_left_prediction_count": 0,
            "missing_dates": [{
                "Date": as_of_date,
                "Missing Shift File": ", ".join(missing),
            }],
        }
        logging.info("Absenteeism report not ready: %s", metadata["report_skipped_reason"])
        return empty_result(metadata)

    daily_presence = {}
    all_seen_codes = set()
    complete_dates = []
    missing_dates = []

    for current_date in working_dates:
        day_file = _attendance_file("day", current_date, original_dir)
        night_file = _attendance_file("night", current_date, original_dir)
        day_exists, night_exists = day_file.exists(), night_file.exists()

        if day_exists and night_exists:
            seen = _read_codes(day_file) | _read_codes(night_file)
            daily_presence[current_date] = seen
            complete_dates.append(current_date)
            all_seen_codes.update(seen)
        else:
            daily_presence[current_date] = None
            missing = []
            if not day_exists:
                missing.append("day")
            if not night_exists:
                missing.append("night")
            missing_dates.append({
                "Date": current_date,
                "Missing Shift File": ", ".join(missing),
            })

    # The target date was validated above, so it is the latest complete date.
    # Walk backwards across working days; Sundays are skipped, while a missing
    # Monday-Saturday pair breaks the contiguous history.
    contiguous_dates = []
    cursor = as_of_date
    while cursor >= start_date:
        if cursor.weekday() == 6:
            cursor -= timedelta(days=1)
            continue
        if daily_presence.get(cursor) is None:
            break
        contiguous_dates.append(cursor)
        cursor -= timedelta(days=1)

    latest_complete_date = contiguous_dates[0] if contiguous_dates else None
    contiguous_dates_set = set(contiguous_dates)

    master = employee_master.copy()
    master["Employee Code"] = master["Employee Code"].astype("string").str.strip()
    master = master.drop_duplicates(subset=["Employee Code"], keep="first")
    master_lookup = master.set_index("Employee Code", drop=False)

    records = []
    for emp_code in sorted(all_seen_codes):
        absence_streak = 0
        last_seen_date = max(
            (
                check_date for check_date in working_dates
                if daily_presence.get(check_date) is not None
                and emp_code in daily_presence[check_date]
            ),
            default=None,
        )

        for check_date in contiguous_dates:
            if emp_code in daily_presence[check_date]:
                break
            absence_streak += 1

        # Do not show one- or two-working-day absences.
        if absence_streak < 3:
            continue

        older_seen = any(
            daily_presence.get(d) is not None and emp_code in daily_presence[d]
            for d in working_dates
            if d not in contiguous_dates_set
        )
        history_limited_prediction = (
            absence_streak == len(contiguous_dates)
            and 0 < absence_streak < 11
            and older_seen
        )

        if absence_streak <= 4:
            category = "Major Absenteeism"
        elif absence_streak <= 10:
            category = "On Leave"
        else:
            category = "Left"

        if emp_code in master_lookup.index:
            employee = master_lookup.loc[emp_code]
            if isinstance(employee, pd.DataFrame):
                employee = employee.iloc[0]
            employee_name = employee.get("Employee Name", "")
            department = employee.get("Department", "Not specified")
            sub_department = employee.get("Sub department", "Not specified")
            business_unit = employee.get("Business Unit", "Not specified")
        else:
            employee_name = "Not mapped"
            department = "Not mapped"
            sub_department = "Not mapped"
            business_unit = "Not mapped"

        prediction_status = "Observed"
        if history_limited_prediction:
            prediction_status = "Possible Left - insufficient history to confirm"

        records.append({
            "EmpCode": emp_code,
            "Employee Name": employee_name,
            "Department": department,
            "Sub department": sub_department,
            "Business Unit": business_unit,
            "Consecutive Absence Days": absence_streak,
            "Category": category,
            "Last Seen Date": last_seen_date,
            "Latest Complete Date": latest_complete_date,
            "Current Day Status": "Complete - both shifts available",
            "Complete History Days Available": len(complete_dates),
            "Contiguous Complete Days Used": len(contiguous_dates),
            "Prediction Status": prediction_status,
        })

    details = pd.DataFrame(records, columns=columns)
    if not details.empty:
        details = details.sort_values(
            ["Category", "Department", "Sub department",
             "Consecutive Absence Days", "Employee Name"],
            ascending=[True, True, True, False, True],
        ).reset_index(drop=True)

    counts = details["Category"].value_counts() if not details.empty else {}
    summary = pd.DataFrame([
        {"Category": category, "Employee Count": int(counts.get(category, 0))}
        for category in category_order
    ])

    metadata = {
        "ready": True,
        "report_skipped_reason": None,
        "lookback_start": start_date,
        "lookback_end": as_of_date,
        "lookback_days": lookback_days,
        "complete_history_days": len(complete_dates),
        "contiguous_complete_days": len(contiguous_dates),
        "latest_complete_date": latest_complete_date,
        "current_day_complete": True,
        "potential_left_prediction_count": (
            int(details["Prediction Status"].astype(str).str.startswith("Possible Left").sum())
            if not details.empty else 0
        ),
        "missing_dates": missing_dates,
        "sundays_excluded": True,
    }
    logging.info(
        "Absenteeism analysis: %s employees | %s complete working dates | "
        "%s contiguous working dates | report ready=%s",
        len(details), len(complete_dates), len(contiguous_dates),
        metadata["ready"],
    )
    return details, summary, metadata
