import os
from pathlib import Path
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import smtplib
from email.message import EmailMessage
from dotenv import load_dotenv


BASE = Path(__file__).resolve().parent
REPORTS_DIR = BASE / "reports"
IST = ZoneInfo("Asia/Kolkata")


def clean_list(s: str) -> list[str]:
    return [x.strip() for x in (s or "").split(",") if x.strip()]


def report_filenames_for(d: datetime) -> tuple[str, str]:
    ddmmyy = d.strftime("%d.%m.%y")
    adoption = f"Adoption Report Darwix x ABHI {ddmmyy}.xlsx"
    nudges = f"Live Nudges {ddmmyy}.csv"
    return adoption, nudges


def main():
    load_dotenv()

    smtp_host = os.getenv("SMTP_HOST", "smtp.gmail.com")
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    smtp_user = os.environ["SMTP_USER"]
    smtp_pass = os.environ["SMTP_PASS"]

    sender = os.environ.get("MAIL_SENDER", smtp_user)
    to_list = clean_list(os.environ["MAIL_TO"])
    cc_list = clean_list(os.getenv("MAIL_CC", ""))

    # Since mail goes at 10:30 AM tomorrow, we send YESTERDAY's report.
    now_ist = datetime.now(IST)
    target_day = (now_ist - timedelta(days=1))

    adoption_name, nudges_name = report_filenames_for(target_day)

    adoption_path = REPORTS_DIR / adoption_name
    nudges_path = REPORTS_DIR / nudges_name

    missing = [str(p.name) for p in [adoption_path, nudges_path] if not p.exists()]
    if missing:
        raise FileNotFoundError(
            f"Missing report files for {target_day.strftime('%d.%m.%y')} in reports/: {missing}\n"
            f"Expected:\n - {adoption_name}\n - {nudges_name}\n"
            "Make sure Step 2+3 ran yesterday at 7:30 PM."
        )

    # Email content (date should match target_day)
    d_str = target_day.strftime("%d %b %Y")
    body = (
        "Hi Team,\n"
        f"Please find attached the Adoption Report on {d_str} (00:00:00–23:23:59 IST).\n"
        "Regards,\n"
        "Darwix\n"
    )

    msg = EmailMessage()
    msg["Subject"] = f"Adoption Report - {d_str}"
    msg["From"] = sender
    msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)

    msg.set_content(body)

    # Attach Adoption Report XLSX
    msg.add_attachment(
        adoption_path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=adoption_path.name,
    )

    # Attach Live Nudges CSV
    msg.add_attachment(
        nudges_path.read_bytes(),
        maintype="text",
        subtype="csv",
        filename=nudges_path.name,
    )

    print(f"✅ Attaching: {adoption_path.name}")
    print(f"✅ Attaching: {nudges_path.name}")
    print(f"✅ Sending to: {msg['To']}" + (f" | CC: {msg['Cc']}" if cc_list else ""))

    with smtplib.SMTP(smtp_host, smtp_port) as s:
        s.ehlo()
        s.starttls()
        s.ehlo()
        s.login(smtp_user, smtp_pass)
        s.send_message(msg)

    print("✅ Email sent successfully (yesterday's reports).")


if __name__ == "__main__":
    main()
