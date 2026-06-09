"""
Cold-Outreach Email Sender
Reads contacts from Sheet 2 (Contact Tracker) of the tracker Excel file,
sends personalized emails via Gmail SMTP (App Password), and updates
the Send Status column in the Excel file.

Usage:
    1. Fill in contacts in Sheet 2 of the tracker (Company Name, Contact Name, Email required)
    2. Create a .env file with GMAIL_ADDRESS and GMAIL_APP_PASSWORD
    3. Run: python send_emails.py

Requirements:
    - openpyxl
    - python-dotenv
"""

import os
import sys
import smtplib
import random
import time
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

from dotenv import load_dotenv
from openpyxl import load_workbook

# ─── Configuration ─────────────────────────────────────────────────────────────

TRACKER_FILE = "Cold_Outreach_Tracker_DataEngineer.xlsx"
CONTACT_SHEET = "Contact Tracker"
OUTREACH_SHEET = "Outreach Log"
TEMPLATE_SHEET = "Email Templates"

# Column indices in Contact Tracker (1-based)
COL_COMPANY = 2       # B: Company Name
COL_CONTACT_NAME = 3  # C: Contact Name
COL_TITLE = 4         # D: Title/Role
COL_EMAIL = 6         # F: Email
COL_SEND_STATUS = 10  # J: Send Status
COL_SENT_DATE = 11    # K: Sent Date
COL_ERROR_MSG = 12    # L: Error Message

# Column indices in Outreach Log (1-based)
OL_SNO = 1            # A: S.No
OL_COMPANY = 2        # B: Company Name
OL_CONTACT = 3        # C: Contact Name
OL_EMAIL = 4          # D: Email Used
OL_DATE_SENT = 5      # E: Date Sent
OL_SUBJECT = 6        # F: Subject Line
OL_HOOK = 7           # G: Personalized Hook
OL_TOOL = 8           # H: Mail Merge Tool
OL_FOLLOWUP1 = 9      # I: Follow-up 1 Date
OL_FOLLOWUP2 = 10     # J: Follow-up 2 Date
OL_RESPONSE = 11      # K: Response Status
OL_NEXT_ACTION = 12   # L: Next Action
OL_NOTES = 13         # M: Notes

# Delay between emails (seconds) — randomized to avoid rate limits
MIN_DELAY = 30
MAX_DELAY = 60

# ─── Email Template (default) ──────────────────────────────────────────────────
# This is used if the template can't be read from Sheet 4.
# Variables: {contact_name}, {company_name}, {title}

DEFAULT_SUBJECT = "Data Engineer with Snowflake expertise — interested in {company_name}"

DEFAULT_BODY = """Hi {contact_name},

I came across {company_name}'s data team and was impressed by the work your team is doing.

I'm a Data Engineer with 4+ years of hands-on experience building and optimizing data pipelines on Snowflake. My recent work includes:

• Designing and managing 50+ TB data warehouses on Snowflake with optimized clustering and materialized views
• Building end-to-end ELT pipelines using dbt, Airflow, and Fivetran reducing data latency by 60%
• Implementing cost governance frameworks that cut Snowflake compute costs by 35%

I'd love to explore if there's a fit on your data engineering team. Would you be open to a brief 15-minute chat this week?

Happy to share more details or my portfolio if helpful.

Best regards,
{your_name}
"""


def load_env():
    """Load and validate environment variables."""
    load_dotenv()

    gmail_address = os.getenv("GMAIL_ADDRESS")
    gmail_password = os.getenv("GMAIL_APP_PASSWORD")
    your_name = os.getenv("YOUR_NAME", "Your Name")
    your_linkedin = os.getenv("YOUR_LINKEDIN", "")

    if not gmail_address or not gmail_password:
        print("❌ ERROR: GMAIL_ADDRESS and GMAIL_APP_PASSWORD must be set in .env file")
        print("   Create a .env file with:")
        print("     GMAIL_ADDRESS=your.email@gmail.com")
        print("     GMAIL_APP_PASSWORD=xxxx xxxx xxxx xxxx")
        sys.exit(1)

    return gmail_address, gmail_password, your_name, your_linkedin


def connect_smtp(gmail_address, gmail_password):
    """Establish SMTP connection to Gmail."""
    try:
        server = smtplib.SMTP_SSL("smtp.gmail.com", 465)
        server.login(gmail_address, gmail_password)
        print("✅ Connected to Gmail SMTP")
        return server
    except smtplib.SMTPAuthenticationError:
        print("❌ Authentication failed. Check your GMAIL_APP_PASSWORD.")
        print("   Make sure you're using an App Password, not your regular password.")
        print("   Generate one at: https://myaccount.google.com/apppasswords")
        sys.exit(1)
    except Exception as e:
        print(f"❌ SMTP connection failed: {e}")
        sys.exit(1)


def personalize_template(template, contact_name, company_name, title, your_name, your_linkedin):
    """Replace template variables with actual values."""
    result = template.replace("{contact_name}", contact_name or "there")
    result = result.replace("{company_name}", company_name or "your company")
    result = result.replace("{title}", title or "")
    result = result.replace("{your_name}", your_name)
    result = result.replace("{your_linkedin}", your_linkedin)
    result = result.replace("{experience}", "4+")
    result = result.replace("{personalized_hook}", "the work your team is doing in data engineering")
    return result


def send_email(server, from_addr, to_addr, subject, body):
    """Send a single email via SMTP."""
    msg = MIMEMultipart("alternative")
    msg["From"] = from_addr
    msg["To"] = to_addr
    msg["Subject"] = subject

    # Send as plain text
    msg.attach(MIMEText(body, "plain"))

    server.sendmail(from_addr, to_addr, msg.as_string())


def log_to_outreach_sheet(wb, company, contact_name, email, subject, hook):
    """Append a row to the Outreach Log sheet after a successful send."""
    ws_log = wb[OUTREACH_SHEET]

    # Find next empty row (skip header)
    next_row = ws_log.max_row + 1
    # If max_row is just the header row with pre-filled S.No rows, find first empty Company cell
    for r in range(2, ws_log.max_row + 2):
        if not ws_log.cell(row=r, column=OL_COMPANY).value:
            next_row = r
            break

    ws_log.cell(row=next_row, column=OL_SNO, value=next_row - 1)
    ws_log.cell(row=next_row, column=OL_COMPANY, value=company)
    ws_log.cell(row=next_row, column=OL_CONTACT, value=contact_name)
    ws_log.cell(row=next_row, column=OL_EMAIL, value=email)
    ws_log.cell(row=next_row, column=OL_DATE_SENT, value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    ws_log.cell(row=next_row, column=OL_SUBJECT, value=subject)
    ws_log.cell(row=next_row, column=OL_HOOK, value=hook)
    ws_log.cell(row=next_row, column=OL_TOOL, value="Manual Gmail")
    ws_log.cell(row=next_row, column=OL_RESPONSE, value="No Reply")
    ws_log.cell(row=next_row, column=OL_NEXT_ACTION, value="Follow-up in 3-5 days")


def get_contacts_to_send(ws):
    """Get list of rows that need emails sent."""
    contacts = []
    for row in range(2, ws.max_row + 1):
        email = ws.cell(row=row, column=COL_EMAIL).value
        send_status = ws.cell(row=row, column=COL_SEND_STATUS).value

        # Skip if no email or already sent
        if not email or not str(email).strip():
            continue
        if send_status and str(send_status).strip().lower() == "sent":
            continue

        company = ws.cell(row=row, column=COL_COMPANY).value or ""
        contact_name = ws.cell(row=row, column=COL_CONTACT_NAME).value or ""
        title = ws.cell(row=row, column=COL_TITLE).value or ""

        contacts.append({
            "row": row,
            "email": str(email).strip(),
            "company": str(company).strip(),
            "contact_name": str(contact_name).strip(),
            "title": str(title).strip(),
        })

    return contacts


def main():
    print("=" * 60)
    print("  COLD OUTREACH EMAIL SENDER")
    print("  Data Engineer (Snowflake) — Personalized Emails via Gmail")
    print("=" * 60)
    print()

    # Load config
    gmail_address, gmail_password, your_name, your_linkedin = load_env()
    print(f"📧 Sending from: {gmail_address}")
    print(f"👤 Your name: {your_name}")
    print()

    # Load workbook
    if not os.path.exists(TRACKER_FILE):
        print(f"❌ Tracker file not found: {TRACKER_FILE}")
        print("   Run generate_tracker.py first to create it.")
        sys.exit(1)

    wb = load_workbook(TRACKER_FILE)
    ws = wb[CONTACT_SHEET]

    # Get contacts to send
    contacts = get_contacts_to_send(ws)

    if not contacts:
        print("ℹ️  No contacts to send to.")
        print("   Make sure Sheet 2 (Contact Tracker) has rows with:")
        print("   - Email filled in column F")
        print("   - Send Status (column J) is blank or 'Not Sent'")
        return

    print(f"📋 Found {len(contacts)} contact(s) to email:")
    for c in contacts:
        print(f"   • {c['contact_name']} ({c['company']}) — {c['email']}")
    print()

    # Confirm before sending
    confirm = input(f"⚠️  Send {len(contacts)} email(s)? (yes/no): ").strip().lower()
    if confirm not in ("yes", "y"):
        print("❌ Cancelled.")
        return

    print()

    # Connect to SMTP
    server = connect_smtp(gmail_address, gmail_password)

    # Send emails
    sent_count = 0
    failed_count = 0

    for i, contact in enumerate(contacts):
        row = contact["row"]
        email_to = contact["email"]
        company = contact["company"]
        contact_name = contact["contact_name"]
        title = contact["title"]

        print(f"[{i+1}/{len(contacts)}] Sending to {contact_name} ({company})...", end=" ")

        # Personalize
        subject = personalize_template(DEFAULT_SUBJECT, contact_name, company, title, your_name, your_linkedin)
        body = personalize_template(DEFAULT_BODY, contact_name, company, title, your_name, your_linkedin)

        try:
            send_email(server, gmail_address, email_to, subject, body)

            # Update Excel — Success
            ws.cell(row=row, column=COL_SEND_STATUS, value="Sent")
            ws.cell(row=row, column=COL_SENT_DATE, value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            ws.cell(row=row, column=COL_ERROR_MSG, value="")

            # Auto-log to Outreach Log (Sheet 3)
            hook = "the work your team is doing in data engineering"
            log_to_outreach_sheet(wb, company, contact_name, email_to, subject, hook)

            sent_count += 1
            print("✅ Sent + logged to Outreach Log")

        except Exception as e:
            # Update Excel — Failure
            error_msg = str(e)[:200]  # Truncate long errors
            ws.cell(row=row, column=COL_SEND_STATUS, value="Failed")
            ws.cell(row=row, column=COL_SENT_DATE, value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            ws.cell(row=row, column=COL_ERROR_MSG, value=error_msg)
            failed_count += 1
            print(f"❌ Failed: {error_msg}")

        # Save after each send (preserves progress if interrupted)
        wb.save(TRACKER_FILE)

        # Delay between emails (skip after last one)
        if i < len(contacts) - 1:
            delay = random.randint(MIN_DELAY, MAX_DELAY)
            print(f"   ⏳ Waiting {delay}s before next email...")
            time.sleep(delay)

    # Cleanup
    server.quit()
    wb.save(TRACKER_FILE)

    # Summary
    print()
    print("=" * 60)
    print("  SEND SUMMARY")
    print("=" * 60)
    print(f"  ✅ Sent:    {sent_count}")
    print(f"  ❌ Failed:  {failed_count}")
    print(f"  ⏭️  Skipped: {len(contacts) - sent_count - failed_count}")
    print(f"\n  📊 Status updated in: {TRACKER_FILE} → Sheet 2 (Contact Tracker)")
    print("=" * 60)


if __name__ == "__main__":
    main()
