 #
"""
SMTP delivery, email success markers and post-email monthly cleanup.
"""
import logging
import os
import smtplib
from datetime import timedelta
from email.message import EmailMessage
from pathlib import Path
import html
import re
import pandas as pd

from dotenv import load_dotenv

load_dotenv()  # Load .env settings into environment variables


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.getenv("ATTENDANCE_DATA_DIR", BASE_DIR / "attendance_data"))
ORIGINAL_DIR = DATA_DIR / "original"
FILTERED_DIR = DATA_DIR / "filtered"
STATE_DIR = DATA_DIR / "email_success"
OUTPUT_DIR = Path(os.getenv("OUTPUT_DIR", BASE_DIR / "attendance_reports"))
for folder in (ORIGINAL_DIR, FILTERED_DIR, STATE_DIR, OUTPUT_DIR):
    folder.mkdir(parents=True, exist_ok=True)

def env_required(name):
    value = os.getenv(name)
    if not value:
        raise ValueError(f"Missing required setting in .env: {name}")
    return value

def parse_recipients(value):
    return [item.strip() for item in (value or "").split(",") if item.strip()]

def send_email(shift, shift_date, start_dt, end_dt, attachment,
               summary, unmapped_count, mapped_count, grand_total,
               trend_attachment=None):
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

    if trend_attachment is not None:
        trend_attachment = Path(trend_attachment)
        if not trend_attachment.exists():
            raise FileNotFoundError(
                f"Shift trend attachment not found: {trend_attachment}"
            )
        with open(trend_attachment, "rb") as file:
            message.add_attachment(
                file.read(),
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=trend_attachment.name,
            )

    MAX_RETRIES = 3
    SMTP_TIMEOUT = 180

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            print(f"Sending email: Attempt {attempt}/{MAX_RETRIES}")

            if use_ssl:
                with smtplib.SMTP_SSL(
                    smtp_host, smtp_port, timeout=SMTP_TIMEOUT
                ) as server:
                    server.login(smtp_username, smtp_password)
                    server.send_message(
                        message,
                        to_addrs=recipients + cc_recipients
                    )
            else:
                with smtplib.SMTP(
                    smtp_host, smtp_port, timeout=SMTP_TIMEOUT
                ) as server:
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                    server.login(smtp_username, smtp_password)
                    server.send_message(
                        message,
                        to_addrs=recipients + cc_recipients
                    )

            print("Email sent successfully.")
            break

        except (smtplib.SMTPException, OSError) as e:
            print(f"Email sending failed: {e}")

            if attempt == MAX_RETRIES:
                raise

            print("Retrying in 15 seconds...")
            time.sleep(15)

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




def _parse_email_list(value):
    """Parse comma- or semicolon-separated email addresses from Excel cells."""
    if value is None or pd.isna(value):
        return []
    text = str(value).strip()
    if not text or text.casefold() in ("nan", "none", "<na>"):
        return []
    return [item.strip() for item in re.split(r"[,;]", text) if item.strip()]


def load_production_email_mapping():
    """
    Load Production subsection -> To / CC email mapping from Excel.
    Default path: master_data/production_emails.xlsx
    Override via .env: PRODUCTION_EMAIL_MAP_FILE, PRODUCTION_EMAIL_MAP_SHEET
    """
    file_path = Path(
        os.getenv("PRODUCTION_EMAIL_MAP_FILE", "master_data/production_emails.xlsx")
    )
    sheet_name = os.getenv("PRODUCTION_EMAIL_MAP_SHEET", "0")

    if not file_path.is_absolute():
        file_path = BASE_DIR / file_path

    if not file_path.exists():
        raise FileNotFoundError(
            f"Production email mapping Excel file not found: {file_path}"
        )

    sheet_arg = int(sheet_name) if sheet_name.isdigit() else sheet_name
    df = pd.read_excel(file_path, sheet_name=sheet_arg, dtype="string")

    normalized_cols = {
        re.sub(r"\s+", " ", str(col)).strip().casefold(): col
        for col in df.columns
    }

    sub_col = (
        normalized_cols.get("sub department")
        or normalized_cols.get("subdepartment")
        or normalized_cols.get("subsection")
    )
    to_col = (
        normalized_cols.get("to")
        or normalized_cols.get("to email")
        or normalized_cols.get("to emails")
    )
    cc_col = (
        normalized_cols.get("cc")
        or normalized_cols.get("cc email")
        or normalized_cols.get("cc emails")
    )

    if not sub_col or not to_col:
        raise ValueError(
            f"Production email mapping must contain 'Sub department' and 'To' columns. "
            f"Found: {list(df.columns)}"
        )

    mapping = {}
    for _, row in df.iterrows():
        raw_sub = row[sub_col]
        if raw_sub is None or pd.isna(raw_sub):
            continue
        sub_key = str(raw_sub).strip().casefold()
        if not sub_key or sub_key in ("nan", "none", "<na>"):
            continue

        to_list = _parse_email_list(row[to_col])
        cc_list = _parse_email_list(row[cc_col]) if cc_col else []

        if sub_key not in mapping:
            mapping[sub_key] = {"to": [], "cc": []}

        mapping[sub_key]["to"] = list(dict.fromkeys(mapping[sub_key]["to"] + to_list))
        mapping[sub_key]["cc"] = list(dict.fromkeys(mapping[sub_key]["cc"] + cc_list))

    return mapping


def _build_production_email_bodies(shift, shift_date, start_dt, end_dt,
                                   subsection_name, sub_counts, prod_totals):
    """Build plain-text fallback and HTML table body for a Production subsection."""
    shift_label = f"{shift.title()} Shift"
    date_label = f"{shift_date:%d-%b-%Y}"
    window_label = f"{start_dt:%d-%b-%Y %H:%M} to {end_dt:%d-%b-%Y %H:%M}"

    plain_text = (
        f"Dear Team,\n\n"
        f"Please find below the {shift_label} attendance summary for Production - {subsection_name} "
        f"({date_label}, {window_label}).\n\n"
        f"{subsection_name} (Subsection):\n"
        f"  Male: {sub_counts['Male']} | Female: {sub_counts['Female']} | "
        f"Unknown: {sub_counts['Unknown']} | Total Count: {sub_counts['Total Count']}\n\n"
        f"Overall Production:\n"
        f"  Male: {prod_totals['Male']} | Female: {prod_totals['Female']} | "
        f"Unknown: {prod_totals['Unknown']} | Total Count: {prod_totals['Total Count']}\n\n"
        f"Regards,\nAutomated Attendance Reporting\n"
    )

    safe_sub = html.escape(subsection_name)
    html_body = f"""\
<html>
  <body style="font-family: Arial, sans-serif; color: #222222; font-size: 14px;">
    <p>Dear Team,</p>
    <p>
      Please find below the <strong>{html.escape(shift_label)}</strong> attendance summary for
      <strong>Production &ndash; {safe_sub}</strong> ({html.escape(date_label)}).<br>
      <span style="color: #555555; font-size: 12px;">Shift Window: {html.escape(window_label)}</span>
    </p>
    <table style="border-collapse: collapse; width: 100%; max-width: 640px; margin-top: 12px;">
      <thead>
        <tr style="background-color: #1F4E78; color: #FFFFFF;">
          <th style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: left;">Section / Subsection</th>
          <th style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">Male</th>
          <th style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">Female</th>
          <th style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">Unknown</th>
          <th style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">Total Count</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px;"><strong>{safe_sub}</strong></td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">{sub_counts['Male']}</td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">{sub_counts['Female']}</td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;">{sub_counts['Unknown']}</td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;"><strong>{sub_counts['Total Count']}</strong></td>
        </tr>
        <tr style="background-color: #EDF3FA;">
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px;"><strong>Overall Production</strong></td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;"><strong>{prod_totals['Male']}</strong></td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;"><strong>{prod_totals['Female']}</strong></td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;"><strong>{prod_totals['Unknown']}</strong></td>
          <td style="border: 1px solid #CCCCCC; padding: 8px 12px; text-align: right;"><strong>{prod_totals['Total Count']}</strong></td>
        </tr>
      </tbody>
    </table>
    <p style="margin-top: 16px;">Regards,<br>Automated Attendance Reporting</p>
  </body>
</html>
"""
    return plain_text, html_body


def send_production_subsection_emails(shift, shift_date, start_dt, end_dt, summary):
    """
    Send body-only HTML summary emails for each Production subsection configured
    in the email mapping Excel file. Errors are logged and never block the main workflow.
    """
    if summary is None or summary.empty:
        logging.info("Production subsection emails skipped: summary is empty.")
        return

    required_cols = {"Department", "Sub department", "Total Count", "Male", "Female", "Unknown"}
    if not required_cols.issubset(summary.columns):
        logging.warning(
            "Production subsection emails skipped: missing columns %s",
            sorted(required_cols - set(summary.columns)),
        )
        return

    dept_series = summary["Department"].fillna("").astype(str).str.strip().str.casefold()
    prod_rows = summary.loc[dept_series.eq("production")].copy()
    if prod_rows.empty:
        logging.info("Production subsection emails skipped: no Production rows found.")
        return

    try:
        email_mapping = load_production_email_mapping()
    except Exception:
        logging.exception("Could not load Production subsection email mapping; skipping emails.")
        return

    # Overall Production totals include all Production rows from Departmentwise Summary.
    prod_totals = {
        "Male": int(prod_rows["Male"].fillna(0).sum()),
        "Female": int(prod_rows["Female"].fillna(0).sum()),
        "Unknown": int(prod_rows["Unknown"].fillna(0).sum()),
        "Total Count": int(prod_rows["Total Count"].fillna(0).sum()),
    }

    queued = []
    for _, row in prod_rows.iterrows():
        sub_name = str(row["Sub department"]).strip()
        sub_key = sub_name.casefold()

        if not sub_key or sub_key in ("unknown", "not specified", "nan", "none", "<na>"):
            logging.warning(
                "Skipping Production subsection email for '%s' (unknown/unspecified).",
                sub_name,
            )
            continue

        entry = email_mapping.get(sub_key)
        if not entry or not entry["to"]:
            logging.warning(
                "Skipping Production subsection email for '%s': no 'To' email configured.",
                sub_name,
            )
            continue

        sub_counts = {
            "Male": int(row["Male"]),
            "Female": int(row["Female"]),
            "Unknown": int(row["Unknown"]),
            "Total Count": int(row["Total Count"]),
        }
        queued.append((sub_name, entry["to"], entry["cc"], sub_counts))

    if not queued:
        logging.info("No configured Production subsections to email for %s shift.", shift)
        return

    try:
        smtp_host = env_required("SMTP_HOST")
        smtp_port = int(os.getenv("SMTP_PORT", "587"))
        smtp_username = env_required("SMTP_USERNAME")
        smtp_password = env_required("SMTP_PASSWORD")
        sender = os.getenv("EMAIL_FROM", smtp_username)
        use_ssl = os.getenv("SMTP_USE_SSL", "false").lower() in ("true", "yes", "1")
    except Exception:
        logging.exception("SMTP configuration error; skipping Production subsection emails.")
        return

    def _deliver(server):
        for sub_name, to_list, cc_list, sub_counts in queued:
            try:
                plain_text, html_body = _build_production_email_bodies(
                    shift, shift_date, start_dt, end_dt,
                    sub_name, sub_counts, prod_totals,
                )
                message = EmailMessage()
                message["Subject"] = (
                    f"Production - {sub_name} | {shift.title()} Shift Attendance - {shift_date:%d-%b-%Y}"
                )
                message["From"] = sender
                message["To"] = ", ".join(to_list)
                if cc_list:
                    message["Cc"] = ", ".join(cc_list)
                message.set_content(plain_text)
                message.add_alternative(html_body, subtype="html")

                all_recipients = list(dict.fromkeys(to_list + cc_list))
                server.send_message(message, to_addrs=all_recipients)
                logging.info(
                    "Production subsection email sent | Subsection: %s | To: %s | CC: %s",
                    sub_name, ", ".join(to_list), ", ".join(cc_list) or "(none)",
                )
            except Exception:
                logging.exception(
                    "Failed to send Production subsection email for '%s'.", sub_name
                )

    try:
        if use_ssl:
            with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=30) as server:
                server.login(smtp_username, smtp_password)
                _deliver(server)
        else:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(smtp_username, smtp_password)
                _deliver(server)
    except Exception:
        logging.exception("SMTP connection failed during Production subsection emails.")