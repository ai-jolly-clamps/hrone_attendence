"""
HROne employee mapping, attendance summaries and Gender ratio.
The original department/subdepartment count logic is preserved; gender metrics
are added as supplementary columns and a separate detailed worksheet.
"""
import ast
import logging
from datetime import date, datetime
import os
import re
from pathlib import Path

import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", BASE_DIR / "attendance_reports"))
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

def load_employee_master():
    file_path = Path(os.getenv("EMPLOYEE_MASTER_FILE", "master_data/Basic_details.xls"))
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
        "Department", "Sub department", "Gender",
        "Business Unit", "Employment type", "Reporting manager"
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

    # Normalize gender into Male, Female or Unknown. Blank and all other
    # non-Male/Female values are grouped as Unknown.
    raw_gender = master["Gender"].fillna("").astype(str).str.strip()
    def normalize_gender(value):
        token = value.strip().casefold()
        if token in ("male", "m"):
            return "Male"
        if token in ("female", "f"):
            return "Female"
        if token in ("", "nan", "none", "na", "n/a", "not specified", "unknown", "-"):
            return "Unknown"
        return "Unknown"

    master["Gender"] = raw_gender.map(normalize_gender)
    return master[
        [
            "Employee Code", "Employee Name", "Gender", "Department",
            "Sub department", "Business Unit", "Employment type",
            "Reporting manager",
        ]
    ]

def load_reporting_sub_department():
    """Load Employee Code -> Reporting Sub Department from Bus Stop.xlsx."""
    file_path = Path(os.getenv(
        "REPORTING_SUB_DEPARTMENT_FILE",
        "master_data/Bus Stop.xlsx"
    ))
    if not file_path.is_absolute():
        file_path = BASE_DIR / file_path

    if not file_path.exists():
        raise FileNotFoundError(f"Bus Stop Excel file not found: {file_path}")

    details = pd.read_excel(
        file_path,
        sheet_name="Other details",
        dtype="string",
        usecols=["Employee Code", "Reporting Sub Department"]
    )
    details["Employee Code"] = details["Employee Code"].astype("string").str.strip()
    details["Reporting Sub Department"] = (
        details["Reporting Sub Department"].fillna("").astype("string").str.strip()
    )
    details = details[
        details["Employee Code"].notna() & details["Employee Code"].ne("")
    ].drop_duplicates(subset=["Employee Code"], keep="first")

    return dict(zip(details["Employee Code"], details["Reporting Sub Department"]))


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


def build_gender_analysis(mapped):
    """Build gender counts using Reporting Sub Department for subdepartment analysis."""
    mapped = mapped.copy()
    if "Reporting Sub Department" in mapped.columns:
        subdepartment = mapped["Reporting Sub Department"].astype("string").str.strip()
        missing = (
            subdepartment.isna()
            | subdepartment.eq("")
            | subdepartment.str.casefold().isin(["nan", "none", "<na>"])
        )
        mapped["Sub department"] = subdepartment.mask(missing, "Unknown")
    elif "Sub department" in mapped.columns:
        subdepartment = mapped["Sub department"].astype("string").str.strip()
        missing = (
            subdepartment.isna()
            | subdepartment.eq("")
            | subdepartment.str.casefold().isin(["nan", "none", "<na>"])
        )
        mapped["Sub department"] = subdepartment.mask(missing, "Unknown")
    gender_columns = ["Male", "Female", "Unknown"]
    output_columns = [
        "Level", "Department", "Sub department", *gender_columns,
        "Total Count", "Male %", "Female %", "Unknown %",
    ]
    rows = []

    def append_row(level, department, sub_department, frame):
        counts = frame["Gender"].value_counts()
        values = {gender: int(counts.get(gender, 0)) for gender in gender_columns}
        total = sum(values.values())
        row = {
            "Level": level,
            "Department": department,
            "Sub department": sub_department,
            **values,
            "Total Count": total,
        }
        for gender in gender_columns:
            row[f"{gender} %"] = round((values[gender] / total * 100), 2) if total else 0.0
        rows.append(row)

    if mapped.empty:
        append_row("Overall", "All Departments", "All Subdepartments", mapped)
    else:
        append_row("Overall", "All Departments", "All Subdepartments", mapped)
        for department, dept_frame in mapped.groupby("Department", dropna=False, sort=True):
            append_row("Department", str(department), "All Subdepartments", dept_frame)
            # Show subdepartment-level gender rows only when a reporting
            # subdepartment is known. Unknown employees remain included in the
            # department-level gender totals, but do not get an Unknown sub-row.
            known_subdepartments = dept_frame[
                dept_frame["Sub department"].astype("string").str.strip().str.casefold()
                .ne("unknown")
            ]
            for sub_department, sub_frame in known_subdepartments.groupby(
                "Sub department", dropna=False, sort=True
            ):
                append_row("Subdepartment", str(department), str(sub_department), sub_frame)

    return pd.DataFrame(rows, columns=output_columns)


def build_report(filtered_codes, master, mapped_ids):
    """
    Build department-wise and gender-wise reports from employee tracing,
    while retaining the existing worker-master unmatched-ID check.
    """
    # Keep the existing unmatched employee identification logic unchanged.
    merged = filtered_codes.merge(
        master,
        left_on="EmpCode",
        right_on="Employee Code",
        how="left",
        indicator=True,
    )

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

    # employee tracing is the single source for employee and grouping calculations.
    report_data = mapped_ids.copy()
    if "EmpCode" not in report_data.columns:
        raise ValueError("employee tracing data must contain an EmpCode column.")

    report_data["EmpCode"] = report_data["EmpCode"].astype("string").str.strip()
    report_data = report_data[
        report_data["EmpCode"].notna() & report_data["EmpCode"].ne("")
    ].drop_duplicates(subset=["EmpCode"]).copy()

    # Use Reporting Sub Department for all subdepartment analysis, while
    # retaining the existing Excel output heading: "Sub department".
    if "Reporting Sub Department" in report_data.columns:
        analysis_subdepartment = (
            report_data["Reporting Sub Department"]
            .astype("string")
            .str.strip()
        )
        missing_subdepartment = (
            analysis_subdepartment.isna()
            | analysis_subdepartment.eq("")
            | analysis_subdepartment.str.casefold().isin(["nan", "none", "<na>"])
        )
        report_data["Sub department"] = analysis_subdepartment.mask(
            missing_subdepartment, "Unknown"
        )
    else:
        # Keep missing reporting classifications visible as their own category.
        report_data["Sub department"] = "Unknown"

    # Existing department/subdepartment unique-employee grouping logic.
    if report_data.empty:
        summary = pd.DataFrame(
            columns=["Department", "Sub department", "Total Count"]
        )
    else:
        summary = (
            report_data.groupby(
                ["Department", "Sub department"], dropna=False
            )["EmpCode"]
            .nunique()
            .reset_index(name="Total Count")
            .sort_values(["Department", "Sub department"])
            .reset_index(drop=True)
        )

    # Existing gender-wise counts within each department/subdepartment.
    gender_columns = ["Male", "Female", "Unknown"]
    if not report_data.empty:
        gender_counts = (
            report_data.groupby(
                ["Department", "Sub department", "Gender"], dropna=False
            )["EmpCode"]
            .nunique()
            .unstack(fill_value=0)
            .reindex(columns=gender_columns, fill_value=0)
            .reset_index()
        )
        summary = summary.merge(
            gender_counts,
            on=["Department", "Sub department"],
            how="left",
        )
    else:
        for gender_column in gender_columns:
            summary[gender_column] = 0
    summary[gender_columns] = summary[gender_columns].fillna(0).astype(int)

    # Unmatched master records already occur in employee tracing as Unknown.
    # Do not append a separate Unmapped Employees row and double-count them.
    grand_total = int(report_data["EmpCode"].nunique())
    summary = pd.concat(
        [
            summary,
            pd.DataFrame([{
                "Department": "Grand Total",
                "Sub department": "",
                "Total Count": grand_total,
                "Male": int(
                    report_data.loc[report_data["Gender"].eq("Male"), "EmpCode"].nunique()
                ),
                "Female": int(
                    report_data.loc[report_data["Gender"].eq("Female"), "EmpCode"].nunique()
                ),
                "Unknown": int(
                    report_data.loc[report_data["Gender"].eq("Unknown"), "EmpCode"].nunique()
                ),
            }]),
        ],
        ignore_index=True,
    )

    mapped_count = grand_total - unmapped_count

    gender_analysis = build_gender_analysis(report_data)
    return summary, unmapped_ids, unmapped_count, mapped_count, grand_total, gender_analysis



def _format_mapped_value(value):
    """Convert SQL/master values to clean Excel-cell text."""
    if pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.strftime("%d-%b-%Y %H:%M:%S")
    return str(value).strip()


def _aggregate_values(series):
    """Keep one value as a scalar; show multiple distinct values as a list."""
    values = []
    seen = set()
    for value in series:
        formatted = _format_mapped_value(value)
        if not formatted:
            continue
        if formatted not in seen:
            seen.add(formatted)
            values.append(formatted)
    if not values:
        return ""
    return values[0] if len(values) == 1 else str(values)


def build_mapped_ids(filtered_codes, master, attendance):
    """
    Build employee-level details strictly from filtered EmpCodes.

    Employee attributes come from the employee master. LogDate, Deviceid and
    Direction come from the SQL attendance rows fetched for this shift.
    Multiple distinct values for one employee are displayed as a list.
    """
    output_columns = [
        "EmpCode", "Employee Name", "Gender", "Department",
        "Sub department", "Reporting Sub Department", "Business Unit", "Employment type",
        "Reporting manager", "LogDate", "Deviceid", "Direction",
    ]

    ids = filtered_codes[["EmpCode"]].copy()
    ids["EmpCode"] = ids["EmpCode"].astype("string").str.strip()
    ids = (
        ids[ids["EmpCode"].notna() & (ids["EmpCode"] != "")]
        .drop_duplicates(subset=["EmpCode"])
        .reset_index(drop=True)
    )

    # Exclude employees present in the separate staff snapshot from this sheet.
    # Use the same staff-master loader already used by the existing unmatched-ID
    # reporting logic; no filtering/output logic elsewhere is changed.
    staff_snapshot_codes = load_staff_snapshot_codes()
    staff_match_mask = ids["EmpCode"].isin(staff_snapshot_codes)
    excluded_staff_count = int(staff_match_mask.sum())
    ids = ids.loc[~staff_match_mask].reset_index(drop=True)
    logging.info(
        "Staff snapshot matches excluded from employee tracing worksheet: %s",
        excluded_staff_count,
    )

    master_columns = [
        "Employee Code", "Employee Name", "Gender", "Department",
        "Sub department", "Business Unit", "Employment type",
        "Reporting manager",
    ]
    employee_details = ids.merge(
        master[master_columns],
        left_on="EmpCode",
        right_on="Employee Code",
        how="left",
    ).drop(columns=["Employee Code"])

    # Map Reporting Sub Department by EmpCode, alongside the basic employee details.
    reporting_sub_department = load_reporting_sub_department()
    employee_details["Reporting Sub Department"] = (
        employee_details["EmpCode"].astype("string").str.strip().map(reporting_sub_department)
    )

    if attendance is None or attendance.empty:
        for column in ["LogDate", "Deviceid", "Direction"]:
            employee_details[column] = ""
    else:
        sql_details = attendance.copy()
        sql_details["EmpCode"] = sql_details["EmpCode"].astype("string").str.strip()
        sql_details = sql_details[
            sql_details["EmpCode"].notna() & (sql_details["EmpCode"] != "")
        ]

        aggregated = (
            sql_details.groupby("EmpCode", sort=False)
            .agg({
                "LogDate": _aggregate_values,
                "Deviceid": _aggregate_values,
                "Direction": _aggregate_values,
            })
            .reset_index()
        )
        employee_details = employee_details.merge(
            aggregated, on="EmpCode", how="left"
        )

    for column in output_columns:
        if column not in employee_details.columns:
            employee_details[column] = ""

    # Missing employee-master matches and blank master attributes are explicit.
    employee_master_columns = [
        "Employee Name", "Gender", "Department", "Sub department",
        "Business Unit", "Employment type", "Reporting manager", "Reporting Sub Department",
    ]
    for column in employee_master_columns:
        values = employee_details[column].astype("string").str.strip()
        missing_mask = values.isna() | values.eq("") | values.str.casefold().isin(
            ["nan", "none", "<na>"]
        )
        employee_details.loc[missing_mask, column] = "Unknown"

    employee_details = employee_details[output_columns]
    return employee_details.fillna("")


def _device_ids_for_summary(value):
    """Return normalized device IDs from scalar or aggregated list values."""
    if value is None or pd.isna(value):
        return ["Unknown"]

    text = str(value).strip()
    if not text or text.casefold() in {"nan", "none", "<na>"}:
        return ["Unknown"]

    # build_mapped_ids stores multiple distinct device IDs as a Python-list string.
    if text.startswith("[") and text.endswith("]"):
        try:
            parsed = ast.literal_eval(text)
            if isinstance(parsed, (list, tuple, set)):
                values = [str(item).strip() for item in parsed]
                values = [
                    item for item in values
                    if item and item.casefold() not in {"nan", "none", "<na>"}
                ]
                return list(dict.fromkeys(values)) or ["Unknown"]
        except (ValueError, SyntaxError):
            # Treat an unparseable value as one literal device ID.
            pass

    return [text]


def _build_dimension_summary(mapped_ids, dimension, output_name):
    """
    Count unique employees by one employee tracing attribute.
    Device IDs are expanded because one employee may have multiple devices.
    """
    columns = [output_name, "Employee Count"]
    if mapped_ids is None or mapped_ids.empty or dimension not in mapped_ids.columns:
        return pd.DataFrame(columns=columns)

    source = mapped_ids[["EmpCode", dimension]].copy()
    source["EmpCode"] = source["EmpCode"].astype("string").str.strip()
    source = source[
        source["EmpCode"].notna() & source["EmpCode"].ne("")
    ].drop_duplicates(subset=["EmpCode", dimension])

    if dimension == "Deviceid":
        source[dimension] = source[dimension].apply(_device_ids_for_summary)
        source = source.explode(dimension)
    else:
        values = source[dimension].astype("string").str.strip()
        missing = values.isna() | values.eq("") | values.str.casefold().isin(
            ["nan", "none", "<na>"]
        )
        source[dimension] = values.mask(missing, "Unknown")

    result = (
        source.groupby(dimension, dropna=False)["EmpCode"]
        .nunique()
        .reset_index(name="Employee Count")
        .rename(columns={dimension: output_name})
        .sort_values(output_name, key=lambda col: col.astype(str).str.casefold())
        .reset_index(drop=True)
    )

    # The total for Device ID is the number of distinct employees represented
    # across all devices, not the sum of device-wise counts (employees may use
    # more than one device).
    total_label = "Grand Total (unique employees)"
    total_count = int(source["EmpCode"].nunique())
    result = pd.concat(
        [result, pd.DataFrame([{output_name: total_label, "Employee Count": total_count}])],
        ignore_index=True,
    )
    return result


_SHIFT_DATE_PATTERNS = (
    (re.compile(r"(?<!\d)(20\d{2})[-_. ]?(\d{2})[-_. ]?(\d{2})(?!\d)"), "%Y%m%d"),
    (re.compile(r"(?<!\d)(\d{2})[-_. ](\d{2})[-_. ](20\d{2})(?!\d)"), "%d%m%Y"),
)


def _parse_shift_date(text):
    """Find a date in a source filename or workbook cell text."""
    value = str(text)
    for pattern, fmt in _SHIFT_DATE_PATTERNS:
        match = pattern.search(value)
        if not match:
            continue
        digits = "".join(match.groups())
        try:
            return datetime.strptime(digits, fmt).date()
        except ValueError:
            continue
    return None


def _normalize_shift_name(text):
    """Normalize common shift labels while retaining the two source shifts."""
    value = re.sub(r"[_-]+", " ", str(text)).casefold()
    value = re.sub(r"\s+", " ", value).strip()
    if re.search(r"\b(day|morning|first|1st)\b", value) or re.search(r"\bshift\s*1\b", value):
        return "Day Shift" if re.search(r"\b(day|morning)\b", value) else "Shift 1"
    if re.search(r"\b(night|evening|second|2nd)\b", value) or re.search(r"\bshift\s*2\b", value):
        return "Night Shift" if re.search(r"\b(night|evening)\b", value) else "Shift 2"
    return None


def _find_shift_and_date(path, sheet):
    shift = _normalize_shift_name(path.stem)
    shift_date = _parse_shift_date(path.stem)

    # Some exports place the shift/date in the workbook heading instead of the filename.
    if shift is None or shift_date is None:
        for row in sheet.head(12).itertuples(index=False, name=None):
            for cell in row:
                if cell is None or pd.isna(cell):
                    continue
                cell_text = str(cell)
                if shift is None:
                    shift = _normalize_shift_name(cell_text)
                if shift_date is None:
                    shift_date = _parse_shift_date(cell_text)
                if shift is not None and shift_date is not None:
                    break
            if shift is not None and shift_date is not None:
                break
    return shift, shift_date



def _extract_report_grand_total(source_path):
    """Read the Total Count value from the report's Grand Total row."""
    summary = pd.read_excel(source_path, sheet_name="Departmentwise Summary")
    required = {"Department", "Total Count"}
    if not required.issubset(summary.columns):
        raise ValueError(
            f"Departmentwise Summary must contain {sorted(required)} columns: {source_path}"
        )

    department_values = (
        summary["Department"].fillna("").astype(str).str.strip().str.casefold()
    )
    total_rows = summary.loc[department_values.eq("grand total"), "Total Count"]
    if total_rows.empty:
        raise ValueError(f"Grand Total row not found in Departmentwise Summary: {source_path}")

    value = pd.to_numeric(total_rows.iloc[-1], errors="coerce")
    if pd.isna(value):
        raise ValueError(f"Grand Total / Total Count is not numeric: {source_path}")
    return int(value) if float(value).is_integer() else float(value)


def build_shift_wise_trend(source_dir, current_shift=None, current_date=None,
                           current_grand_total=None):
    """
    Build date-wise Day Shift and Night Shift totals.

    Historical totals are read from each generated workbook's
    Departmentwise Summary -> Grand Total -> Total Count. The current run's
    grand_total is added directly from build_report(), so the current shift
    is included even before its workbook is present in the history folder.
    """
    source_dir = Path(source_dir)
    columns = ["Date", "Day Shift", "Night Shift"]
    records = []

    if source_dir.exists():
        supported_extensions = {".xlsx", ".xls", ".xlsm"}
        files = sorted(
            path for path in source_dir.rglob("*")
            if path.is_file()
            and path.suffix.casefold() in supported_extensions
            and not path.name.startswith("~$")
            and "trend" not in path.stem.casefold()
        )
        skipped = []
        for path in files:
            try:
                # Read the first sheet only to identify the shift/date from
                # the generated workbook filename or heading.
                first_sheet = pd.read_excel(path, sheet_name=0, header=None)
                shift_name, shift_date = _find_shift_and_date(path, first_sheet)
                if shift_name is None or shift_date is None:
                    skipped.append(f"{path.name}: shift/date not identifiable")
                    continue

                total = _extract_report_grand_total(path)
                records.append({
                    "Date": shift_date,
                    "Shift": shift_name,
                    "Total Attendance": total,
                    "Source File": path.name,
                })
            except Exception as exc:
                skipped.append(f"{path.name}: {exc}")
                logging.warning("Skipping shift trend source %s: %s", path, exc)

        if skipped:
            logging.warning("Shift-wise trend skipped source files: %s", " | ".join(skipped))
    else:
        logging.warning("Shift-wise attendance source folder does not exist: %s", source_dir)

    # The in-memory value is authoritative for the shift currently being run.
    if current_shift and current_date is not None and current_grand_total is not None:
        normalized_shift = (
            "Day Shift" if str(current_shift).casefold() == "day" else "Night Shift"
        )
        records.append({
            "Date": pd.Timestamp(current_date).date(),
            "Shift": normalized_shift,
            "Total Attendance": int(current_grand_total),
            "Source File": "Current build_report() grand_total",
        })

    if not records:
        return pd.DataFrame(columns=columns)

    details = pd.DataFrame(records)
    details["Date"] = pd.to_datetime(details["Date"]).dt.date
    # Current build_report() value appears last and overrides any older export
    # for the same date/shift. Other duplicate exports remain deterministic.
    details = details.drop_duplicates(subset=["Date", "Shift"], keep="last")

    pivot = details.pivot(
        index="Date", columns="Shift", values="Total Attendance"
    ).reset_index()
    pivot.columns.name = None

    # Standardize accepted legacy shift labels.
    rename = {}
    for candidate in ("Day Shift", "Shift 1"):
        if candidate in pivot.columns:
            rename[candidate] = "Day Shift"
            break
    for candidate in ("Night Shift", "Shift 2"):
        if candidate in pivot.columns:
            rename[candidate] = "Night Shift"
            break
    pivot = pivot.rename(columns=rename)

    for column in ("Day Shift", "Night Shift"):
        if column not in pivot.columns:
            pivot[column] = pd.NA

    pivot["Date"] = pd.to_datetime(pivot["Date"])
    pivot = pivot[columns].sort_values("Date").reset_index(drop=True)
    pivot["Date"] = pivot["Date"].dt.date
    return pivot


def write_shift_trend_workbook(shift_trend_data, shift_date):
    """Create a standalone Excel workbook containing trend data and a line chart."""
    output_path = OUTPUT_DIR / f"shift_wise_attendance_trend_{shift_date:%Y%m%d}.xlsx"
    trend_data = (
        shift_trend_data.copy()
        if shift_trend_data is not None
        else pd.DataFrame(columns=["Date", "Day Shift", "Night Shift"])
    )

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        trend_data.to_excel(writer, sheet_name="Shift Wise Trend", index=False)
        worksheet = writer.book["Shift Wise Trend"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        worksheet.column_dimensions["A"].width = 18
        worksheet.column_dimensions["B"].width = 18
        worksheet.column_dimensions["C"].width = 18
        for cell in worksheet[1]:
            cell.font = cell.font.copy(bold=True)
        for row_idx in range(2, worksheet.max_row + 1):
            worksheet.cell(row_idx, 1).number_format = "dd-mmm-yyyy"
            worksheet.cell(row_idx, 2).number_format = "0"
            worksheet.cell(row_idx, 3).number_format = "0"

        if not trend_data.empty:
            from openpyxl.chart import LineChart, Reference
            chart = LineChart()
            chart.title = "Day-wise Shift Attendance Trend"
            chart.style = 13
            chart.y_axis.title = "Total Attendance"
            chart.x_axis.title = "Attendance Date"
            chart.height = 10
            chart.width = 22
            data = Reference(
                worksheet, min_col=2, max_col=3, min_row=1,
                max_row=worksheet.max_row,
            )
            dates = Reference(
                worksheet, min_col=1, min_row=2, max_row=worksheet.max_row
            )
            chart.add_data(data, titles_from_data=True)
            chart.set_categories(dates)
            for series in chart.series:
                series.marker.symbol = "circle"
                series.marker.size = 6
            chart.legend.position = "b"
            worksheet.add_chart(chart, "E2")

    logging.info("Standalone shift trend workbook saved: %s", output_path)
    return output_path



def build_shift_attendance_metrics(shift, shift_date, mapped_ids=None, unmapped_ids=None,
                                   filtered_codes=None, sql_connection_fn=None):
    """
    Build day-wise (Day + Night combined) attendance metrics and HROne Unmapped
    reports. Runs only during the night shift.
    """
    if str(shift).casefold() != "night":
        return pd.DataFrame(), pd.DataFrame(), None

    from datetime import timedelta

    data_dir = Path(os.getenv("ATTENDANCE_DATA_DIR", BASE_DIR / "attendance_data"))
    filtered_dir = data_dir / "filtered"

    # Reuse existing loaders
    staff_snapshot_codes = load_staff_snapshot_codes()
    master_df = load_employee_master().copy()
    master_df["Employee Code"] = master_df["Employee Code"].astype("string").str.strip()
    master_lookup = master_df.set_index("Employee Code")[
        ["Employee Name", "Department", "Reporting manager"]
    ]
    master_codes = set(master_lookup.index.dropna().tolist())

    # ── Part 1 Baseline: Total Workforce from LAST MONTH in SQL ──────────────
    this_month_start = shift_date.replace(day=1)
    prev_month_end = this_month_start
    prev_month_start = (this_month_start - timedelta(days=1)).replace(day=1)

    attendance_table = os.getenv("SQL_ATTENDANCE_TABLE")
    if not attendance_table:
        raise ValueError("Missing required setting in .env: SQL_ATTENDANCE_TABLE")

    workforce_query = f"""
        SELECT DISTINCT EmpCode
        FROM {attendance_table}
        WHERE LogDate >= ? AND LogDate < ?
          AND EmpCode IS NOT NULL
          AND (Deviceid <> 'JCPL07_Staff' OR Deviceid IS NULL)
    """

    if sql_connection_fn is None:
        raise ValueError("sql_connection_fn is required to fetch Total Workforce from SQL.")

    with sql_connection_fn() as conn:
        wf_df = pd.read_sql_query(
            workforce_query,
            conn,
            params=[prev_month_start, prev_month_end],
        )

    wf_codes = (
        wf_df["EmpCode"].astype("string").str.strip()
        if not wf_df.empty else pd.Series(dtype="string")
    )
    wf_codes = set(wf_codes[wf_codes.notna() & wf_codes.ne("")].tolist())
    total_workforce = len(wf_codes - staff_snapshot_codes)

    def load_filtered_set(day_shift, day):
        path = filtered_dir / f"{day_shift}_filter_{day:%Y%m%d}.xlsx"
        if not path.exists():
            return None
        df = pd.read_excel(path, dtype={"EmpCode": "string"})
        if "EmpCode" not in df.columns or df.empty:
            return set()
        codes = df["EmpCode"].astype("string").str.strip()
        return set(codes[codes.notna() & codes.ne("")].tolist())

    def codes_to_details_df(code_set):
        if not code_set:
            return pd.DataFrame(
                columns=["EmpCode", "Employee Name", "Department", "Reporting manager"]
            )
        rows = []
        for code in sorted(code_set):
            if code in master_lookup.index:
                rec = master_lookup.loc[code]
                rows.append({
                    "EmpCode": code,
                    "Employee Name": rec["Employee Name"],
                    "Department": rec["Department"],
                    "Reporting manager": rec["Reporting manager"],
                })
            else:
                rows.append({
                    "EmpCode": code,
                    "Employee Name": "Unknown",
                    "Department": "Unknown",
                    "Reporting manager": "Unknown",
                })
        return pd.DataFrame(rows)

    week_start = shift_date - timedelta(days=shift_date.weekday())

    daily_rows = []
    unmapped_daily_rows = []
    monthly_unmapped_sets = []
    weekly_unmapped_sets = []

    # Collect current month-to-date excluding Sundays (weekday() == 6)
    day = this_month_start
    while day <= shift_date:
        if day.weekday() != 6:
            day_codes = load_filtered_set("day", day)
            night_codes = load_filtered_set("night", day)
            if day_codes is not None and night_codes is not None:
                combined_codes = day_codes | night_codes

                # Part 1: Present & Absent % (excluding staff snapshot)
                present_codes = combined_codes - staff_snapshot_codes
                total_present = len(present_codes)
                total_absent = total_workforce - total_present
                present_pct = (total_present / total_workforce) if total_workforce else 0.0
                absent_pct = (total_absent / total_workforce) if total_workforce else 0.0

                daily_rows.append({
                    "Date": day,
                    "Total Workforce": total_workforce,
                    "Total Present": total_present,
                    "Total Absent": total_absent,
                    "Present %": present_pct,
                    "Absent %": absent_pct,
                })

                # Part 2: HROne Unmapped (Basic_details minus combined day+night filters)
                hrone_unmapped_codes = master_codes - combined_codes
                unmapped_daily_rows.append({
                    "Date": day,
                    "HROne Unmapped Count": len(hrone_unmapped_codes),
                    "Employee Codes": ", ".join(sorted(hrone_unmapped_codes)),
                })

                monthly_unmapped_sets.append(hrone_unmapped_codes)
                if week_start <= day <= shift_date:
                    weekly_unmapped_sets.append(hrone_unmapped_codes)
        day += timedelta(days=1)

    daily_df = pd.DataFrame(
        daily_rows,
        columns=["Date", "Total Workforce", "Total Present", "Total Absent", "Present %", "Absent %"],
    )

    week_df = (
        daily_df[(daily_df["Date"] >= week_start) & (daily_df["Date"] <= shift_date)]
        if not daily_df.empty else daily_df
    )
    pct_columns = ["Present %", "Absent %"]
    averages = []
    for period, frame in (("Weekly Average", week_df), ("Monthly Average", daily_df)):
        row = {"Period": period, "Days Included": int(len(frame))}
        for column in pct_columns:
            row[column] = float(frame[column].mean()) if not frame.empty else 0.0
        averages.append(row)

    # Intersection across every included day (Weekly & Monthly common codes)
    weekly_common = set.intersection(*weekly_unmapped_sets) if weekly_unmapped_sets else set()
    monthly_common = set.intersection(*monthly_unmapped_sets) if monthly_unmapped_sets else set()

    hrone_unmapped_summary = pd.DataFrame([
        {
            "Period": "Weekly Common",
            "Days Included": len(weekly_unmapped_sets),
            "Common Count": len(weekly_common),
            "Employee Codes": ", ".join(sorted(weekly_common)),
        },
        {
            "Period": "Monthly Common",
            "Days Included": len(monthly_unmapped_sets),
            "Common Count": len(monthly_common),
            "Employee Codes": ", ".join(sorted(monthly_common)),
        },
    ])

    hrone_unmapped_data = {
        "summary": hrone_unmapped_summary,
        "daily": pd.DataFrame(
            unmapped_daily_rows,
            columns=["Date", "HROne Unmapped Count", "Employee Codes"],
        ),
        "weekly_details": codes_to_details_df(weekly_common),
        "monthly_details": codes_to_details_df(monthly_common),
    }

    return daily_df, pd.DataFrame(averages), hrone_unmapped_data

def write_excel_report(shift, shift_date, start_dt, end_dt, summary, unmapped_ids, gender_analysis, absenteeism_details=None, absenteeism_summary=None, absenteeism_meta=None, mapped_ids=None, shift_trend_data=None, attendance_metrics_daily=None, attendance_metrics_averages=None, hrone_unmapped_data=None):
    filename = f"{shift}_shift_attendance_{shift_date:%Y%m%d}.xlsx"
    output_path = OUTPUT_DIR / filename

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Departmentwise Summary", index=False)
        unmapped_ids.to_excel(writer, sheet_name="Unmapped Employees", index=False)
        gender_analysis.to_excel(writer, sheet_name="Gender ratio", index=False)

        # Additional employee-level sheet and dimension-wise summaries,
        # all derived from the same employee tracing source.
        if mapped_ids is not None:
            mapped_ids.to_excel(writer, sheet_name="employee tracing", index=False)

            business_unit_summary = _build_dimension_summary(
                mapped_ids, "Business Unit", "Business Unit"
            )
            employment_type_summary = _build_dimension_summary(
                mapped_ids, "Employment type", "Employment Type"
            )
            device_id_summary = _build_dimension_summary(
                mapped_ids, "Deviceid", "Device ID"
            )

            # Keep the three dimension-wise reports together on one worksheet.
            # Each table starts after the previous table plus two blank columns.
            dimension_sheet = "Category Wise Summary"
            business_unit_summary.to_excel(
                writer, sheet_name=dimension_sheet, index=False, startrow=1, startcol=0
            )
            employment_start_col = len(business_unit_summary.columns) + 2
            employment_type_summary.to_excel(
                writer, sheet_name=dimension_sheet, index=False,
                startrow=1, startcol=employment_start_col
            )
            device_start_col = (
                employment_start_col + len(employment_type_summary.columns) + 2
            )
            device_id_summary.to_excel(
                writer, sheet_name=dimension_sheet, index=False,
                startrow=1, startcol=device_start_col
            )

            ws_mapped = writer.book["employee tracing"]
            ws_mapped.freeze_panes = "A2"
            ws_mapped.auto_filter.ref = ws_mapped.dimensions
            for column_cells in ws_mapped.columns:
                column_letter = column_cells[0].column_letter
                max_length = max(
                    (len(str(cell.value)) if cell.value is not None else 0)
                    for cell in column_cells
                )
                ws_mapped.column_dimensions[column_letter].width = min(
                    max(max_length + 2, 14), 42
                )
            for cell in ws_mapped[1]:
                cell.font = cell.font.copy(bold=True)
                cell.alignment = cell.alignment.copy(wrap_text=True)

        # Historical shift-wise totals are sourced from the dedicated
        # D:\hrone_attendence\atendence count folder and shown as a date-wise trend.
        shift_trend_data = shift_trend_data if shift_trend_data is not None else pd.DataFrame(
            columns=["Date", "Day Shift", "Night Shift"]
        )
        trend_sheet = writer.book.create_sheet("Shift Wise Trend")
        trend_sheet.append(["Date", "Day Shift", "Night Shift"])
        for row in shift_trend_data.itertuples(index=False, name=None):
            trend_sheet.append(None if pd.isna(value) else value for value in row[:3])
        for cell in trend_sheet[1]:
            cell.font = cell.font.copy(bold=True)
        trend_sheet.freeze_panes = "A2"
        trend_sheet.auto_filter.ref = trend_sheet.dimensions
        trend_sheet.column_dimensions["A"].width = 16
        trend_sheet.column_dimensions["B"].width = 18
        trend_sheet.column_dimensions["C"].width = 18
        for row_idx in range(2, trend_sheet.max_row + 1):
            trend_sheet.cell(row_idx, 1).number_format = "dd-mmm-yyyy"
            trend_sheet.cell(row_idx, 2).number_format = "0"
            trend_sheet.cell(row_idx, 3).number_format = "0"

        if not shift_trend_data.empty:
            from openpyxl.chart import LineChart, Reference
            line_chart = LineChart()
            line_chart.title = "Day-wise Shift Attendance Trend"
            line_chart.style = 13
            line_chart.y_axis.title = "Total Attendance"
            line_chart.x_axis.title = "Attendance Date"
            line_chart.height = 10
            line_chart.width = 22
            chart_data = Reference(trend_sheet, min_col=2, max_col=3, min_row=1,
                                   max_row=trend_sheet.max_row)
            chart_dates = Reference(trend_sheet, min_col=1, min_row=2,
                                    max_row=trend_sheet.max_row)
            line_chart.add_data(chart_data, titles_from_data=True)
            for series in line_chart.series:
                series.marker.symbol = "circle"
                series.marker.size = 6
            line_chart.set_categories(chart_dates)
            line_chart.legend.position = "b"
            trend_sheet.add_chart(line_chart, "E2")

        # Shift-specific attendance and mapping percentage sheet, placed
        # immediately after Shift Wise Trend in workbook tab order.
        # Shift-specific attendance percentage sheet, placed immediately after Shift Wise Trend.
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
        metrics_daily = attendance_metrics_daily if attendance_metrics_daily is not None else pd.DataFrame()
        metrics_averages = attendance_metrics_averages if attendance_metrics_averages is not None else pd.DataFrame()
        ws_metrics = writer.book.create_sheet("Absentism %")
        ws_metrics["A1"] = f"{shift.upper()} SHIFT - ATTENDANCE METRICS"
        ws_metrics["A1"].font = Font(bold=True, size=14, color="FFFFFF")
        ws_metrics["A1"].fill = PatternFill("solid", fgColor="1F4E78")
        ws_metrics.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
        ws_metrics["A3"] = "WEEKLY AND MONTHLY AVERAGE PERCENTAGES"
        ws_metrics["A3"].font = Font(bold=True, color="FFFFFF")
        ws_metrics["A3"].fill = PatternFill("solid", fgColor="4472C4")
        for col_idx, name in enumerate(metrics_averages.columns, start=1):
            cell = ws_metrics.cell(4, col_idx, name)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="5B9BD5")
        for row_idx, row in enumerate(metrics_averages.itertuples(index=False, name=None), start=5):
            for col_idx, value in enumerate(row, start=1):
                ws_metrics.cell(row_idx, col_idx, value)
        ws_metrics["A8"] = "DAILY ATTENDANCE METRICS"
        ws_metrics["A8"].font = Font(bold=True, color="FFFFFF")
        ws_metrics["A8"].fill = PatternFill("solid", fgColor="4472C4")
        for col_idx, name in enumerate(metrics_daily.columns, start=1):
            cell = ws_metrics.cell(9, col_idx, name)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="5B9BD5")
        for row_idx, row in enumerate(metrics_daily.itertuples(index=False, name=None), start=10):
            for col_idx, value in enumerate(row, start=1):
                ws_metrics.cell(row_idx, col_idx, value)
        for row_idx in range(5, 7):
            for col_idx in range(3, 5):
                ws_metrics.cell(row_idx, col_idx).number_format = "0.00%"
        for row_idx in range(10, ws_metrics.max_row + 1):
            ws_metrics.cell(row_idx, 1).number_format = "dd-mmm-yyyy"
            for col_idx in range(5, 7):
                ws_metrics.cell(row_idx, col_idx).number_format = "0.00%"
        ws_metrics.freeze_panes = "A10"
        ws_metrics.auto_filter.ref = f"A9:F{max(9, ws_metrics.max_row)}"
        for col_idx in range(1, 7):
            ws_metrics.column_dimensions[get_column_letter(col_idx)].width = 20

        # HROne Unmapped sheet (night-shift run only)
        if hrone_unmapped_data:
            ws_unm = writer.book.create_sheet("HROne Unmapped")
            ws_unm["A1"] = "HRONE UNMAPPED EMPLOYEES REPORT"
            ws_unm["A1"].font = Font(bold=True, size=14, color="FFFFFF")
            ws_unm["A1"].fill = PatternFill("solid", fgColor="1F4E78")
            ws_unm.merge_cells("A1:D1")

            def write_section(start_row, title, df, date_col=False):
                ws_unm.cell(start_row, 1, title).font = Font(bold=True, color="FFFFFF")
                ws_unm.cell(start_row, 1).fill = PatternFill("solid", fgColor="4472C4")
                header_row = start_row + 1
                for col_idx, col_name in enumerate(df.columns, start=1):
                    c = ws_unm.cell(header_row, col_idx, col_name)
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = PatternFill("solid", fgColor="5B9BD5")
                for offset, row in enumerate(df.itertuples(index=False, name=None), start=1):
                    for col_idx, value in enumerate(row, start=1):
                        c = ws_unm.cell(header_row + offset, col_idx, value)
                        if date_col and col_idx == 1:
                            c.number_format = "dd-mmm-yyyy"
                return header_row + max(len(df), 1) + 2

            next_row = write_section(
                3, "WEEKLY & MONTHLY COMMON SUMMARY", hrone_unmapped_data["summary"]
            )
            next_row = write_section(
                next_row, "DAILY HRONE UNMAPPED", hrone_unmapped_data["daily"], date_col=True
            )
            next_row = write_section(
                next_row, "WEEKLY COMMON UNMAPPED EMPLOYEES", hrone_unmapped_data["weekly_details"]
            )
            write_section(
                next_row, "MONTHLY COMMON UNMAPPED EMPLOYEES", hrone_unmapped_data["monthly_details"]
            )

            ws_unm.column_dimensions["A"].width = 20
            ws_unm.column_dimensions["B"].width = 26
            ws_unm.column_dimensions["C"].width = 24
            ws_unm.column_dimensions["D"].width = 45

        # Add the absenteeism worksheet only when both original shift files
        # are available and the analysis explicitly marks the report ready.
        absenteeism_meta = absenteeism_meta or {}
        if absenteeism_meta.get("ready"):
            absenteeism_details = absenteeism_details if absenteeism_details is not None else pd.DataFrame()
            absenteeism_summary = absenteeism_summary if absenteeism_summary is not None else pd.DataFrame(
                columns=["Category", "Employee Count"]
            )
            ws_abs = writer.book.create_sheet("Absenteeism")

            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.chart import BarChart, Reference
            from openpyxl.chart.label import DataLabelList
            from openpyxl.utils import get_column_letter

            ws_abs["A1"] = "EMPLOYEE ABSENTEEISM ANALYSIS"
            ws_abs["A1"].font = Font(bold=True, size=15, color="FFFFFF")
            ws_abs["A1"].fill = PatternFill("solid", fgColor="1F4E78")
            ws_abs.merge_cells("A1:F1")
            ws_abs["A2"] = f"Report as of: {shift_date:%d-%b-%Y}"
            ws_abs["A3"] = (
                f"Lookback: {absenteeism_meta.get('lookback_days', 15)} calendar days "
                f"({absenteeism_meta.get('lookback_start', '')} to "
                f"{absenteeism_meta.get('lookback_end', shift_date)})"
            )
            latest_complete = absenteeism_meta.get("latest_complete_date")
            ws_abs["A4"] = (
                f"Latest complete attendance date: {latest_complete}"
                if latest_complete else "Latest complete attendance date: Not available"
            )
            ws_abs["A5"] = (
                "Current date status: Complete (day + night files available)"
                if absenteeism_meta.get("current_day_complete")
                else "Current date status: Incomplete; current date is not counted as an absence day"
            )
            ws_abs["A6"] = (
                f"Complete dates available: {absenteeism_meta.get('complete_history_days', 0)} | "
                f"Contiguous complete dates used: {absenteeism_meta.get('contiguous_complete_days', 0)}"
            )
            ws_abs["A7"] = (
                "Possible Left predictions (not a separate category): "
                f"{absenteeism_meta.get('potential_left_prediction_count', 0)}"
            )

            ws_abs["A8"] = "CATEGORY SUMMARY"
            ws_abs["A8"].font = Font(bold=True, color="FFFFFF")
            ws_abs["A8"].fill = PatternFill("solid", fgColor="4472C4")
            ws_abs["A9"] = "Category"
            ws_abs["B9"] = "Employee Count"
            for cell in ws_abs[9][:2]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="5B9BD5")
            for row_num, row in enumerate(absenteeism_summary.itertuples(index=False), start=10):
                ws_abs.cell(row=row_num, column=1, value=row[0])
                ws_abs.cell(row=row_num, column=2, value=int(row[1]))

            # Detail table starts below the category summary.
            detail_header_row = 17
            ws_abs.cell(detail_header_row, 1, "EMPLOYEE-WISE ABSENTEEISM DETAILS")
            ws_abs.cell(detail_header_row, 1).font = Font(bold=True, color="FFFFFF")
            ws_abs.cell(detail_header_row, 1).fill = PatternFill("solid", fgColor="4472C4")
            if len(absenteeism_details.columns):
                for col_num, column_name in enumerate(absenteeism_details.columns, start=1):
                    cell = ws_abs.cell(detail_header_row + 1, col_num, column_name)
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = PatternFill("solid", fgColor="5B9BD5")
                    cell.alignment = Alignment(wrap_text=True, vertical="center")
                for row_num, row in enumerate(absenteeism_details.itertuples(index=False, name=None),
                                              start=detail_header_row + 2):
                    for col_num, value in enumerate(row, start=1):
                        if pd.isna(value):
                            value = None
                        cell = ws_abs.cell(row_num, col_num, value)
                        if isinstance(value, (pd.Timestamp,)):
                            cell.number_format = "dd-mmm-yyyy"
                ws_abs.freeze_panes = f"A{detail_header_row + 2}"
                ws_abs.auto_filter.ref = (
                    f"A{detail_header_row + 1}:"
                    f"{get_column_letter(len(absenteeism_details.columns))}"
                    f"{detail_header_row + 1 + len(absenteeism_details)}"
                )
            else:
                ws_abs.cell(detail_header_row + 1, 1, "No employees currently meet the absenteeism criteria.")

            # Category count chart.
            chart = BarChart()
            chart.type = "bar"
            chart.style = 10
            chart.title = "Employees by Absenteeism Category"
            chart.y_axis.title = "Category"
            chart.x_axis.title = "Employee Count"
            chart.height = 7
            chart.width = 13
            if len(absenteeism_summary):
                data = Reference(ws_abs, min_col=2, min_row=9, max_row=9 + len(absenteeism_summary))
                cats = Reference(ws_abs, min_col=1, min_row=10, max_row=9 + len(absenteeism_summary))
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True
                ws_abs.add_chart(chart, "D8")

            # Department-wise counts by category in a compact table, plus a chart.
            dept_start = 17
            dept_table_col = 15
            ws_abs.cell(dept_start, dept_table_col, "DEPARTMENT-WISE BREAKDOWN")
            ws_abs.cell(dept_start, dept_table_col).font = Font(bold=True, color="FFFFFF")
            ws_abs.cell(dept_start, dept_table_col).fill = PatternFill("solid", fgColor="4472C4")
            dept_columns = ["Department", "Category", "Employee Count"]
            for col_num, col_name in enumerate(dept_columns, start=dept_table_col):
                cell = ws_abs.cell(dept_start + 1, col_num, col_name)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="5B9BD5")
            if not absenteeism_details.empty:
                dept_breakdown = (
                    absenteeism_details.groupby(["Department", "Category"], dropna=False)
                    .size().reset_index(name="Employee Count")
                    .sort_values(["Department", "Category"])
                )
                for row_num, row in enumerate(dept_breakdown.itertuples(index=False, name=None),
                                              start=dept_start + 2):
                    for col_num, value in enumerate(row, start=dept_table_col):
                        ws_abs.cell(row_num, col_num, value)
            else:
                dept_breakdown = pd.DataFrame(columns=dept_columns)
                ws_abs.cell(dept_start + 2, dept_table_col, "No data")

            if not absenteeism_details.empty:
                dept_totals = (
                    absenteeism_details.groupby("Department", dropna=False)
                    .size().reset_index(name="Employee Count")
                    .sort_values("Employee Count", ascending=False)
                    .head(12)
                )
                total_start = 17
                total_col = 19
                ws_abs.cell(total_start, total_col, "TOP DEPARTMENTS BY ABSENTEEISM")
                ws_abs.cell(total_start, total_col).font = Font(bold=True, color="FFFFFF")
                ws_abs.cell(total_start, total_col).fill = PatternFill("solid", fgColor="4472C4")
                ws_abs.cell(total_start + 1, total_col, "Department")
                ws_abs.cell(total_start + 1, total_col + 1, "Employee Count")
                for c in (total_col, total_col + 1):
                    ws_abs.cell(total_start + 1, c).font = Font(bold=True, color="FFFFFF")
                    ws_abs.cell(total_start + 1, c).fill = PatternFill("solid", fgColor="5B9BD5")
                for row_num, row in enumerate(dept_totals.itertuples(index=False, name=None),
                                              start=total_start + 2):
                    ws_abs.cell(row_num, total_col, row[0])
                    ws_abs.cell(row_num, total_col + 1, int(row[1]))

                dept_chart = BarChart()
                dept_chart.type = "bar"
                dept_chart.style = 11
                dept_chart.title = "Top Departments by Absenteeism"
                dept_chart.y_axis.title = "Department"
                dept_chart.x_axis.title = "Employee Count"
                dept_chart.height = 8
                dept_chart.width = 14
                dept_data = Reference(
                    ws_abs, min_col=total_col + 1, min_row=total_start + 1,
                    max_row=total_start + 1 + len(dept_totals)
                )
                dept_cats = Reference(
                    ws_abs, min_col=total_col, min_row=total_start + 2,
                    max_row=total_start + 1 + len(dept_totals)
                )
                dept_chart.add_data(dept_data, titles_from_data=True)
                dept_chart.set_categories(dept_cats)
                dept_chart.dataLabels = DataLabelList()
                dept_chart.dataLabels.showVal = True
                ws_abs.add_chart(dept_chart, "D24")

            # Format all used columns and add a note about category boundaries.
            for col_idx in range(1, max(ws_abs.max_column, 2) + 1):
                values = [
                    len(str(ws_abs.cell(r, col_idx).value))
                    for r in range(1, ws_abs.max_row + 1)
                    if ws_abs.cell(r, col_idx).value is not None
                ]
                ws_abs.column_dimensions[get_column_letter(col_idx)].width = min(
                    max(max(values, default=12) + 2, 14), 42
                )
            ws_abs["A14"] = "Rules: 1-2 days excluded | 3-4 Major Absenteeism | 5-10 On Leave | >10 Left."
            ws_abs["A15"] = (
                "The three categories are mutually exclusive. Possible Left predictions are shown separately."
            )
            ws_abs["A14"].font = Font(italic=True, color="666666")
            ws_abs["A15"].font = Font(italic=True, color="666666")

        for sheet_name in (
            "Departmentwise Summary",
            "Unmapped Employees",
            "Gender ratio",
            "Category Wise Summary",
            "Shift Wise Trend",
        ):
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

        summary_sheet = writer.book["Departmentwise Summary"]
        for cell in summary_sheet[summary_sheet.max_row]:
            cell.font = cell.font.copy(bold=True)

        gender_sheet = writer.book["Gender ratio"]
        for cell in gender_sheet[1]:
            cell.font = cell.font.copy(bold=True)


        # Format the title rows and headers for all three side-by-side tables.
        dimension_sheet = writer.book["Category Wise Summary"]
        dimension_titles = [
            ("Business Unit Wise", 1),
            ("Employee Type Wise", 1 + len(business_unit_summary.columns) + 2),
            (
                "Device ID Wise",
                1 + len(business_unit_summary.columns) + 2
                + len(employment_type_summary.columns) + 2,
            ),
        ]
        for title, start_col in dimension_titles:
            dimension_sheet.cell(row=1, column=start_col + 1, value=title)
            dimension_sheet.cell(row=1, column=start_col + 1).font = Font(bold=True)
            table_df = {
                "Business Unit Wise": business_unit_summary,
                "Employee Type Wise": employment_type_summary,
                "Device ID Wise": device_id_summary,
            }[title]
            header_row = 2
            for col_offset in range(len(table_df.columns)):
                dimension_sheet.cell(
                    row=header_row, column=start_col + col_offset + 1
                ).font = Font(bold=True)
            if len(table_df):
                last_row = header_row + len(table_df)
                for col_offset in range(len(table_df.columns)):
                    dimension_sheet.cell(
                        row=last_row, column=start_col + col_offset + 1
                    ).font = Font(bold=True)

        # The gender report covers employees mapped to the HROne master.
        # Unmapped attendance IDs remain in the existing Unmapped Employees sheet.
        note_row = gender_sheet.max_row + 2
        gender_sheet.cell(
            row=note_row,
            column=1,
            value="Note: Gender totals include mapped employees only. Unmapped attendance IDs are listed separately."
        )

        # Embed Matplotlib charts directly in the same workbook.
        try:
            import matplotlib
            matplotlib.use("Agg")
            import matplotlib.pyplot as plt
            from openpyxl.drawing.image import Image as XLImage

            chart_dir = OUTPUT_DIR / "_attendance_chart_temp"
            chart_dir.mkdir(parents=True, exist_ok=True)
            gender_columns = ["Male", "Female", "Unknown"]
            overall = gender_analysis[gender_analysis["Level"] == "Overall"]
            dept = gender_analysis[gender_analysis["Level"] == "Department"]
            subdept = gender_analysis[gender_analysis["Level"] == "Subdepartment"]

            chart_paths = []

            # 1. Overall gender distribution.
            fig, ax = plt.subplots(figsize=(7, 4))
            if not overall.empty and int(overall.iloc[0][gender_columns].sum()) > 0:
                vals = [int(overall.iloc[0][g]) for g in gender_columns]
                labels = [g for g, v in zip(gender_columns, vals) if v > 0]
                vals = [v for v in vals if v > 0]
                ax.pie(vals, labels=labels, autopct="%1.1f%%", startangle=90,
                       wedgeprops={"width": 0.42})
                ax.set_title("Overall Gender Distribution")
            else:
                ax.text(0.5, 0.5, "No mapped employee data", ha="center", va="center")
                ax.set_title("Overall Gender Distribution")
            fig.tight_layout()
            p = chart_dir / "overall_gender.png"
            fig.savefig(p, dpi=150, bbox_inches="tight")
            plt.close(fig)
            chart_paths.append(p)

            # 2. Department-wise gender distribution.
            fig, ax = plt.subplots(figsize=(8, max(3.5, 0.45 * max(len(dept), 1))))
            if not dept.empty:
                left = [0] * len(dept)
                for gender in gender_columns:
                    vals = dept[gender].astype(int).tolist()
                    ax.barh(dept["Department"].astype(str), vals, left=left, label=gender)
                    left = [a + b for a, b in zip(left, vals)]
                ax.set_title("Department-wise Gender Distribution")
                ax.set_xlabel("Employee Count")
                ax.legend()
            else:
                ax.text(0.5, 0.5, "No department data", ha="center", va="center")
            fig.tight_layout()
            p = chart_dir / "department_gender.png"
            fig.savefig(p, dpi=150, bbox_inches="tight")
            plt.close(fig)
            chart_paths.append(p)

            # 3. Subdepartment-wise gender distribution.
            fig, ax = plt.subplots(figsize=(9, max(4, 0.35 * max(len(subdept), 1))))
            if not subdept.empty:
                labels = subdept["Department"].astype(str) + " / " + subdept["Sub department"].astype(str)
                left = [0] * len(subdept)
                for gender in gender_columns:
                    vals = subdept[gender].astype(int).tolist()
                    ax.barh(labels, vals, left=left, label=gender)
                    left = [a + b for a, b in zip(left, vals)]
                ax.set_title("Subdepartment-wise Gender Distribution")
                ax.set_xlabel("Employee Count")
                ax.legend()
            else:
                ax.text(0.5, 0.5, "No subdepartment data", ha="center", va="center")
            fig.tight_layout()
            p = chart_dir / "subdepartment_gender.png"
            fig.savefig(p, dpi=150, bbox_inches="tight")
            plt.close(fig)
            chart_paths.append(p)

            # 4. Department-wise total mapped attendance.
            fig, ax = plt.subplots(figsize=(8, max(3.5, 0.45 * max(len(dept), 1))))
            if not dept.empty:
                ax.barh(dept["Department"].astype(str), dept["Total Count"].astype(int))
                ax.set_title("Department-wise Attendance Count")
                ax.set_xlabel("Employee Count")
            else:
                ax.text(0.5, 0.5, "No department data", ha="center", va="center")
            fig.tight_layout()
            p = chart_dir / "department_total.png"
            fig.savefig(p, dpi=150, bbox_inches="tight")
            plt.close(fig)
            chart_paths.append(p)

            # Arrange the four charts in the requested two-column layout:
            #   Overall gender distribution       -> M2:P2 area
            #   Subdepartment-wise distribution   -> below overall (M22)
            #   Department-wise gender distribution -> T2:X2 area
            #   Department-wise gender count      -> below department chart (T22)
            # chart_paths order is: overall, department distribution,
            # subdepartment distribution, department total count.
            image_anchors = ["M2", "T2", "M22", "T22"]
            for chart_path, anchor in zip(chart_paths, image_anchors):
                image = XLImage(str(chart_path))
                image.width = 400
                image.height = 260
                gender_sheet.add_image(image, anchor)

        except Exception:
            logging.exception("Could not create/embed Matplotlib attendance charts.")
            raise

        # Reorder worksheets only; do not modify any report data, formatting,
        # chart placement, calculations, or worksheet contents.
        preferred_sheet_order = [
            "Departmentwise Summary",
            "Gender ratio",
            "Absentism %",
            "Shift Wise Trend",
            "Absenteeism",
            "Unmapped Employees",
            "HROne Unmapped",
            "Category Wise Summary",
            "employee tracing",
        ]
        existing_sheets = {sheet.title: sheet for sheet in writer.book.worksheets}
        ordered_sheets = [
            existing_sheets[name]
            for name in preferred_sheet_order
            if name in existing_sheets
        ]
        ordered_sheets.extend(
            sheet for sheet in writer.book.worksheets
            if sheet.title not in preferred_sheet_order
        )
        writer.book._sheets = ordered_sheets

    logging.info(
        "Report saved: %s | %s shift | %s to %s",
        output_path, shift, start_dt, end_dt,
    )
    return output_path

