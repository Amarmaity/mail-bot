import pandas as pd
import smtplib
import time
import os
import csv
from datetime import datetime, timezone
from dotenv import load_dotenv

from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart


# Load .env file
load_dotenv()

# Your Outlook Mail
EMAIL = (os.getenv("EMAIL") or "").strip()
PASSWORD = (os.getenv("PASSWORD") or os.getenv("PSSWORD") or "").strip()

if not EMAIL or not PASSWORD:
    missing = []
    if not EMAIL:
        missing.append("EMAIL")
    if not PASSWORD:
        missing.append("PASSWORD")
    raise RuntimeError(
        "Missing required environment variable(s): "
        + ", ".join(missing)
        + ". Set them in `.env` (e.g. EMAIL=... and PASSWORD=...)."
        + (" Note: found `PSSWORD` typo; use `PASSWORD` instead." if os.getenv("PSSWORD") else "")
    )

# Provider / SMTP settings
MAIL_PROVIDER = (os.getenv("MAIL_PROVIDER") or "").strip().lower()
if not MAIL_PROVIDER:
    if EMAIL.lower().endswith("@gmail.com"):
        MAIL_PROVIDER = "gmail"
    else:
        MAIL_PROVIDER = "outlook"
SMTP_HOST = (os.getenv("SMTP_HOST") or "").strip()
SMTP_PORT = int(os.getenv("SMTP_PORT") or "0")
SMTP_SSL = (os.getenv("SMTP_SSL") or "").strip().lower() in ("1", "true", "yes", "y", "on")

if not SMTP_HOST:
    if MAIL_PROVIDER in ("gmail", "google"):
        SMTP_HOST = "smtp.gmail.com"
        SMTP_PORT = 465 if SMTP_SSL else 587
    elif MAIL_PROVIDER in ("outlook", "office365", "microsoft", "hotmail", "live"):
        SMTP_HOST = "smtp.office365.com"
        SMTP_PORT = 587
    else:
        raise RuntimeError(
            "Unknown MAIL_PROVIDER. Set MAIL_PROVIDER=gmail or MAIL_PROVIDER=outlook, "
            "or provide SMTP_HOST and SMTP_PORT in `.env`."
        )

if not SMTP_PORT:
    SMTP_PORT = 465 if SMTP_SSL else 587

# Read Excel
df = pd.read_excel("leads.xlsx")

# Remove extra spaces from column names
df.columns = df.columns.str.strip()

required_cols = {
    "First Name",
    "Title",
    "Company Name",
    "Email",
    "Icebreaker"
}
missing_cols = required_cols - set(df.columns)
if missing_cols:
    raise RuntimeError(f"Missing required column(s) in leads.xlsx: {', '.join(sorted(missing_cols))}")

# Read Email Template
with open("email_template.txt", "r", encoding="utf-8") as file:
    template = file.read()

# SMTP Setup
if SMTP_SSL:
    server = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT)
else:
    server = smtplib.SMTP(SMTP_HOST, SMTP_PORT)
    server.starttls()

# Login
try:
    server.login(EMAIL, PASSWORD)
except smtplib.SMTPAuthenticationError as e:
    hint = ""
    if MAIL_PROVIDER in ("outlook", "office365", "microsoft", "hotmail", "live"):
        hint = (
            "\nHint: For personal outlook.com accounts, Microsoft often blocks SMTP username/password sign-in. "
            "Use `send_mail_graph.py` (Microsoft Graph / device login) instead."
        )
    elif MAIL_PROVIDER in ("gmail", "google"):
        hint = (
            "\nHint: Gmail requires an App Password (enable 2-Step Verification, then create an App Password) "
            "— your normal Gmail password usually won't work."
        )
    raise smtplib.SMTPAuthenticationError(
        e.smtp_code,
        e.smtp_error + hint.encode("utf-8"),
    ) from e

# Loop through all leads

delay_seconds = int(os.getenv("MAIL_DELAY_SECONDS") or "10")
utc_now = lambda: datetime.now(timezone.utc).isoformat()

sent_rows: list[dict] = []
failed_rows: list[dict] = []

for index, row in df.iterrows():

    first_name = str(row["First Name"]).strip()
    title = str(row["Title"]).strip()
    company = str(row["Company Name"]).strip()
    receiver_email = str(row["Email"]).strip()
    icebreaker = str(row["Icebreaker"]).strip()

    # Dynamic Subject
    subject = f"Quick question, {first_name}"

    if not receiver_email or "@" not in receiver_email:
        failed_rows.append(
            {
                "timestamp_utc": utc_now(),
                "row_index": index,
                "email": receiver_email,
                "error": "Invalid or empty email address",
            }
        )
        print(f"Skipped (invalid email): {receiver_email!r}")
        continue
    
    # Personalized Body
    body = template.format(
        first_name=first_name,
        title=title,
        company=company,
        icebreaker=icebreaker
    )
    # Mail Structure
    msg = MIMEMultipart()

    msg["From"] = EMAIL
    msg["To"] = receiver_email
    msg["Subject"] = subject

    msg.attach(MIMEText(body, "plain"))

    try:
        server.sendmail(EMAIL, receiver_email, msg.as_string())

        print(f"Mail Sent To: {receiver_email}")
        sent_rows.append(
            {
                "timestamp_utc": utc_now(),
                "row_index": index,
                "email": receiver_email,
            }
        )

    except Exception as e:
        print(f"Failed: {receiver_email}")
        print(e)
        failed_rows.append(
            {
                "timestamp_utc": utc_now(),
                "row_index": index,
                "email": receiver_email,
                "error": str(e),
            }
        )

    # Delay
    time.sleep(delay_seconds)

# Close Server
server.quit()

def _write_csv(path: str, rows: list[dict]) -> None:
    if not rows:
        return
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


_write_csv("sent_log.csv", sent_rows)
_write_csv("failed_log.csv", failed_rows)

print(f"Done. Sent: {len(sent_rows)} | Failed: {len(failed_rows)}")
if failed_rows:
    print("See: failed_log.csv")
