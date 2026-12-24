"""
SMTP delivery, email success markers and post-email monthly cleanup.
"""
import logging
import os
import smtplib
from datetime import timedelta
from email.message import EmailMessage
from pathlib import Path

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
    message["Subject"] = f"{shift.title()} Shift Attendance Report - {shift_date:%d-%b-%Y} - revised"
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

