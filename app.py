"""
iMatiz Technology - Performance Evaluation Test
================================================

Flow
----
1. Employee enters NAME + EMAIL on the start page.
2. A mail is sent to the employee: "You are attending the Performance Evaluation
   Test - <Month Year>" with the date and time.
3. Test starts. Same rules as before: switching tab / minimising / leaving the
   window terminates the session.
4. If a session was terminated, the employee enters the same email again and sees
   "Your last session was terminated - this is attempt N" with a CONTINUE button.
   The test continues from the same question with the same answers and the
   remaining time.
5. When the test is finished (or time runs out):
     - the employee gets ONLY their own result by mail
     - ADMIN_EMAIL (santhoshkumar@imatiz.com) gets every employee's result,
       with the full Excel sheet attached
     - the result is saved in performance_results.xlsx
       (sheet "Results" = final scores, sheet "Activity Log" = start /
        terminated / resumed / completed events)

Mail setup (once)
-----------------
Your PC : fill in GMAIL_APP_PASSWORD in the "GMAIL SETTINGS" section below,
          then run:  python app.py
Render  : set GMAIL_APP_PASSWORD in Render > Environment (see README.md).

If the password is left empty, mails are not sent; they are saved as .html files
in the "outbox" folder instead so you can still test everything.
"""

from flask import Flask, render_template_string, request, session, redirect, url_for
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.image import MIMEImage
import base64
from datetime import datetime
import pandas as pd
import threading
import smtplib
import secrets
import hashlib
import hmac
import random
import html
import json
import time
import csv
import os
import re

app = Flask(__name__)
app.secret_key = os.environ.get(
    "KT_SECRET_KEY",
    "super-secret-key-2025-change-this-to-something-very-random-and-long",
)

# ════════════════════════════════════════════════════════════════════
#  SETTINGS
# ════════════════════════════════════════════════════════════════════
BASE_DIR = os.path.dirname(os.path.abspath(__file__))       # the kt folder
# DATA_DIR = where results / running tests are saved.
# On Render, set DATA_DIR to a Persistent Disk path (e.g. /var/data) so results
# are not lost on restart/redeploy. Locally it is the kt folder, same as before.
DATA_DIR = os.environ.get("DATA_DIR", BASE_DIR)
os.makedirs(DATA_DIR, exist_ok=True)
EXCEL_FILE = os.path.join(BASE_DIR, "questions.xlsx")       # questions (comes from GitHub)
RESULT_FILE = os.path.join(DATA_DIR, "performance_results.xlsx")
PENDING_FILE = os.path.join(DATA_DIR, "performance_results_pending.csv")
STATE_FILE = os.path.join(DATA_DIR, "test_sessions.json")   # running/terminated tests
OUTBOX_DIR = os.path.join(DATA_DIR, "outbox")               # mails when SMTP is off

TEST_NAME = "Performance Evaluation Test"
COMPANY = "iMatiz Technology"
EXAM_DURATION_SECONDS = 30 * 60          # 30 minutes
ALLOW_RETAKE_SAME_MONTH = False          # True = can take the test again after completing
OTP_VALID_SECONDS = 60                   # OTP expires after this many seconds -> "Resend OTP"
OTP_MAX_WRONG = 3                        # wrong OTP entries allowed before a new OTP is needed

# Every employee's result is sent to this mail id
ADMIN_EMAIL = "santhoshkumar@imatiz.com"

# ┌──────────────────────────── GMAIL SETTINGS ────────────────────────────┐
# │ All mails (start mail + result mails) are sent FROM this Gmail ID.      │
# │ GMAIL_APP_PASSWORD must be a Gmail *App Password* (16 letters), NOT the │
# │ normal Gmail login password:                                            │
# │   Google Account > Security > 2-Step Verification (turn ON)             │
# │   > App passwords > create one > copy the 16 letters here.              │
# │ Spaces in the app password are fine (they are removed automatically).   │
# └─────────────────────────────────────────────────────────────────────────┘
#
# The password stays HERE in this one place. Two ways to give it:
#   1) Render (recommended): Render > your service > Environment > add
#      GMAIL_APP_PASSWORD = your 16-letter app password. Nothing goes to GitHub.
#   2) Paste it between the quotes below. Only do this if the GitHub repo is
#      PRIVATE - anyone who can see the repo can read it.
GMAIL_ID = os.environ.get("GMAIL_ID", "santhoshimatiz@gmail.com")
GMAIL_APP_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD") or ""   # e.g. "abcd efgh ijkl mnop"

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
SENDER_EMAIL = GMAIL_ID.strip()
SENDER_PASSWORD = GMAIL_APP_PASSWORD.replace(" ", "").strip()

RESULT_HEADERS = [
    "Date & Time", "Employee Name", "Email", "Test Month", "Status",
    "Correct Answers", "Wrong Answers", "Answered Questions", "Skipped Questions",
    "Total Questions", "Score %", "Attempts", "Times Terminated", "Time Taken (mm:ss)",
]
LOG_HEADERS = ["Date & Time", "Employee Name", "Email", "Test Month", "Event", "Attempt", "Details"]

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")

_state_lock = threading.Lock()
_excel_lock = threading.Lock()


def current_test_month():
    """The test is identified by month, e.g. '2026-12' (shown as 'December 2026')."""
    return datetime.now().strftime("%Y-%m")


def month_label(test_month):
    return datetime.strptime(test_month, "%Y-%m").strftime("%B %Y")


def fmt_seconds(sec):
    sec = max(0, int(sec))
    return f"{sec // 60:02d}:{sec % 60:02d}"


# ════════════════════════════════════════════════════════════════════
#  QUESTIONS
# ════════════════════════════════════════════════════════════════════
_q_cache = {"mtime": None, "questions": None}


def load_questions():
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"File not found: {EXCEL_FILE}\nClose Excel and try again.")
    mtime = os.path.getmtime(EXCEL_FILE)
    if _q_cache["questions"] is not None and _q_cache["mtime"] == mtime:
        return _q_cache["questions"]

    df = pd.read_excel(EXCEL_FILE, header=None)
    if df.shape[1] < 6:
        raise ValueError("Excel needs 6 columns: Question + A + B + C + D + Answer (A/B/C/D)")

    def clean(v):
        if pd.isna(v):
            return ""
        return str(v).strip()

    questions = []
    for _, row in df.iterrows():
        q = clean(row[0])
        opts = [clean(row[i]) for i in range(1, 5)]
        correct = clean(row[5]).upper()
        if not q or correct not in ("A", "B", "C", "D") or not all(opts):
            continue  # skips header row / blank rows / bad rows
        questions.append({"question": q, "options": opts, "correct": correct})

    if not questions:
        raise ValueError("No valid questions found in file")

    print(f"Loaded {len(questions)} questions")
    _q_cache.update(mtime=mtime, questions=questions)
    return questions


# ════════════════════════════════════════════════════════════════════
#  TEST STATE (kept on the server so a terminated test can continue)
# ════════════════════════════════════════════════════════════════════
def _read_states():
    if not os.path.exists(STATE_FILE):
        return {}
    try:
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print("Could not read state file:", e)
        return {}


def _write_states(states):
    tmp = STATE_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(states, f, indent=1)
    os.replace(tmp, STATE_FILE)


def state_key(email, test_month=None):
    return f"{test_month or current_test_month()}|{email.lower()}"


def get_state(email):
    with _state_lock:
        return _read_states().get(state_key(email))


def save_state(st):
    with _state_lock:
        states = _read_states()
        states[state_key(st["email"], st["test_month"])] = st
        _write_states(states)


def remaining_seconds(st):
    """Time left. The clock only runs while a session is active."""
    if st.get("active"):
        return max(0.0, st["remaining_at_resume"] - (time.time() - st["resumed_at"]))
    return max(0.0, st["remaining_at_resume"])


def current_session_state():
    """State for this browser, or None if the browser's session is no longer valid
    (e.g. the test was continued in another tab/browser)."""
    email = session.get("email")
    token = session.get("token")
    if not email or not token:
        return None
    st = get_state(email)
    if not st or st.get("token") != token or st.get("status") != "in_progress":
        return None
    return st


# ════════════════════════════════════════════════════════════════════
#  EXCEL RESULTS
# ════════════════════════════════════════════════════════════════════
def _new_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    log = wb.create_sheet("Activity Log")
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="007BFF")
    for sheet, headers in ((ws, RESULT_HEADERS), (log, LOG_HEADERS)):
        sheet.append(headers)
        for cell in sheet[1]:
            cell.font = head_font
            cell.fill = head_fill
        for i, h in enumerate(headers, start=1):
            sheet.column_dimensions[sheet.cell(1, i).column_letter].width = max(14, len(h) + 4)
        sheet.freeze_panes = "A2"
    return wb


def _append_rows(rows):
    """rows = list of (sheet_name, [values]). Raises if the file is locked (open in Excel)."""
    wb = load_workbook(RESULT_FILE) if os.path.exists(RESULT_FILE) else _new_workbook()
    for sheet_name, values in rows:
        wb[sheet_name].append(values)
    wb.save(RESULT_FILE)


def excel_write(sheet_name, values):
    """Append one row. If the Excel file is open/locked, the row is parked in a CSV
    and added automatically the next time the file can be written."""
    with _excel_lock:
        rows = []
        if os.path.exists(PENDING_FILE):
            with open(PENDING_FILE, newline="", encoding="utf-8") as f:
                for r in csv.reader(f):
                    if r:
                        rows.append((r[0], r[1:]))
        rows.append((sheet_name, values))
        try:
            _append_rows(rows)
            if os.path.exists(PENDING_FILE):
                os.remove(PENDING_FILE)
            return True
        except Exception as e:
            print(f"Could not write {RESULT_FILE} ({e}). Is it open in Excel? Saved to {PENDING_FILE}")
            with open(PENDING_FILE, "a", newline="", encoding="utf-8") as f:
                csv.writer(f).writerow([sheet_name] + list(values))
            return False


def log_event(st, event, details=""):
    excel_write("Activity Log", [
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"), st["name"], st["email"],
        month_label(st["test_month"]), event, st.get("attempts", 1), details,
    ])


# ════════════════════════════════════════════════════════════════════
#  EMAIL
# ════════════════════════════════════════════════════════════════════
def _safe_header(text):
    return re.sub(r"[\r\n]+", " ", text)


def send_email_async(to_email, subject, body_html, attachment_path=None):
    """Send in a background thread so the page does not wait for the mail server."""
    subject = _safe_header(subject)
    attachment = None
    if attachment_path and os.path.exists(attachment_path):
        with _excel_lock:
            with open(attachment_path, "rb") as f:
                attachment = (os.path.basename(attachment_path), f.read())

    def send():
        msg = MIMEMultipart("mixed")
        msg["From"] = f"{COMPANY} <{SENDER_EMAIL}>"
        msg["To"] = to_email
        msg["Subject"] = subject
        related = MIMEMultipart("related")
        related.attach(MIMEText(body_html, "html", "utf-8"))
        logo = MIMEImage(base64.b64decode(LOGO_PNG_B64), "png")
        logo.add_header("Content-ID", "<imatizlogo>")
        logo.add_header("Content-Disposition", "inline", filename="imatiz-logo.png")
        related.attach(logo)
        msg.attach(related)
        if attachment:
            part = MIMEApplication(attachment[1], Name=attachment[0])
            part["Content-Disposition"] = f'attachment; filename="{attachment[0]}"'
            msg.attach(part)

        if not SENDER_PASSWORD:
            os.makedirs(OUTBOX_DIR, exist_ok=True)
            fname = f"{datetime.now():%Y%m%d_%H%M%S_%f}_{re.sub(r'[^A-Za-z0-9]+', '_', to_email)}.html"
            with open(os.path.join(OUTBOX_DIR, fname), "w", encoding="utf-8") as f:
                f.write(f"<!-- To: {html.escape(to_email)} | Subject: {html.escape(subject)}"
                        f"{' | Attachment: ' + attachment[0] if attachment else ''} -->\n"
                        + body_html.replace("cid:imatizlogo", "data:image/png;base64," + LOGO_PNG_B64))
            print(f"[MAIL NOT SENT - GMAIL_APP_PASSWORD is empty] saved to outbox/{fname}  ({subject} -> {to_email})")
            return
        try:
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as server:
                server.starttls()
                server.login(SENDER_EMAIL, SENDER_PASSWORD)
                server.send_message(msg)
            print(f"Mail sent to {to_email}: {subject}")
        except smtplib.SMTPAuthenticationError:
            print(f"Failed to send mail to {to_email}: Gmail login failed. Check GMAIL_ID and "
                  f"GMAIL_APP_PASSWORD (app.py or Render Environment). It must be an App Password, "
                  f"not the normal password.")
        except smtplib.SMTPException as e:
            print(f"Failed to send mail to {to_email}: {e}")
        except OSError as e:
            print(f"Failed to send mail to {to_email}: cannot reach {SMTP_SERVER}:{SMTP_PORT} ({e}). "
                  f"On Render, FREE instances block mail ports 465/587 - use a paid instance.")
        except Exception as e:
            print(f"Failed to send mail to {to_email}: {e}")

    threading.Thread(target=send, daemon=True).start()


BRAND = "#0b3a82"
BRAND_LIGHT = "#eaf1fd"


def _mail_wrap(title, inner, preheader=""):
    """Professional, table-based layout that renders well in Gmail / Outlook."""
    year = datetime.now().year
    return f"""<!DOCTYPE html><html><head><meta charset="UTF-8"></head>
<body style="margin:0;padding:0;background:#f3f5f9;font-family:'Segoe UI',Roboto,Arial,sans-serif;color:#1f2937;">
<span style="display:none;max-height:0;overflow:hidden;">{html.escape(preheader)}</span>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f3f5f9;padding:28px 12px;">
<tr><td align="center">
  <table role="presentation" width="600" cellpadding="0" cellspacing="0" style="max-width:600px;width:100%;background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid #e5e7eb;">
    <tr><td style="background:{BRAND};padding:22px 32px;">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0"><tr>
        <td style="width:52px;"><div style="width:48px;height:48px;border-radius:10px;background:#ffffff;text-align:center;">
          <img src="cid:imatizlogo" width="40" height="40" alt="iMatiz" style="display:inline-block;margin-top:4px;border:0;"></div></td>
        <td style="padding-left:12px;">
          <div style="color:#ffffff;font-size:19px;font-weight:700;letter-spacing:.2px;">{COMPANY}</div>
          <div style="color:#c7d7f5;font-size:13px;margin-top:2px;">{TEST_NAME}</div>
        </td>
      </tr></table>
    </td></tr>
    <tr><td style="padding:30px 32px 8px;">
      <h1 style="margin:0 0 18px;font-size:21px;color:#111827;font-weight:600;">{title}</h1>
      {inner}
    </td></tr>
    <tr><td style="padding:18px 32px 26px;">
      <p style="margin:0;font-size:14px;color:#374151;">Regards,<br><strong>HR &amp; Assessment Team</strong><br>{COMPANY}</p>
    </td></tr>
    <tr><td style="background:#f9fafb;border-top:1px solid #e5e7eb;padding:16px 32px;font-size:12px;color:#9ca3af;text-align:center;">
      This is an automatically generated email. Please do not reply.<br>
      &copy; {year} {COMPANY}. Confidential &ndash; intended only for the addressee.
    </td></tr>
  </table>
</td></tr></table></body></html>"""


def _row(label, value, color=None):
    style = f"color:{color};font-weight:600;" if color else "color:#111827;"
    return (f'<tr><td style="padding:10px 14px;border-bottom:1px solid #eef0f3;color:#6b7280;font-size:14px;width:42%;">{label}</td>'
            f'<td style="padding:10px 14px;border-bottom:1px solid #eef0f3;font-size:14px;{style}">{value}</td></tr>')


def _table(rows_html):
    return (f'<table role="presentation" width="100%" cellpadding="0" cellspacing="0" '
            f'style="border:1px solid #e5e7eb;border-radius:8px;border-collapse:separate;margin:6px 0 20px;">{rows_html}</table>')


def send_otp_mail(name, email, otp, resuming=False):
    """'Assessment Attendance Confirmation' mail with the one-time password."""
    now = datetime.now()
    month = month_label(current_test_month())
    name_h = html.escape(name)
    action = "continue your assessment" if resuming else "start your assessment"
    inner = f"""
  <p style="font-size:15px;line-height:1.6;margin:0 0 14px;">Dear {name_h},</p>
  <p style="font-size:15px;line-height:1.6;margin:0 0 18px;">
    This is to confirm that you are attending the <strong>{TEST_NAME} &ndash; {month}</strong>.
    Please use the One-Time Password (OTP) below to {action}.</p>
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:{BRAND_LIGHT};border-radius:8px;margin:4px 0 18px;">
    <tr><td style="padding:22px;text-align:center;">
      <div style="font-size:12px;letter-spacing:1px;text-transform:uppercase;color:#4b5563;">Your OTP</div>
      <div style="font-size:36px;font-weight:700;letter-spacing:10px;color:{BRAND};margin:6px 0 6px;font-family:Consolas,'Courier New',monospace;">{otp}</div>
      <div style="font-size:13px;color:#b91c1c;font-weight:600;">Valid for {OTP_VALID_SECONDS} seconds only</div>
    </td></tr></table>
  {_table(
      _row("Candidate name", name_h) +
      _row("Email ID", html.escape(email)) +
      _row("Assessment", f"{TEST_NAME} &ndash; {month}") +
      _row("Date", now.strftime("%d %B %Y, %A")) +
      _row("Time", now.strftime("%I:%M %p")) +
      _row("Duration", f"{EXAM_DURATION_SECONDS // 60} minutes"))}
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 8px;">
    <tr><td style="background:#fff8e6;border-left:4px solid #d97706;padding:14px 16px;border-radius:6px;font-size:13.5px;line-height:1.6;color:#7c4a03;">
      <strong>Assessment guidelines</strong><br>
      &bull; Do not share this OTP with anyone.<br>
      &bull; If the OTP expires, click <em>Resend OTP</em> on the test page to get a new one.<br>
      &bull; Do not switch tabs, minimise, or click outside the test window &ndash; the session will be terminated.<br>
      &bull; If your session is terminated, sign in again with the same email ID to continue.<br>
      &bull; Your result will be emailed to you once the assessment is submitted.
    </td></tr></table>
  <p style="font-size:13px;color:#6b7280;margin:12px 0 0;">If you did not request this, please ignore this email.</p>"""
    send_email_async(email,
                     f"OTP {otp} - Assessment Attendance Confirmation - {TEST_NAME} {month} | {COMPANY}",
                     _mail_wrap("Assessment Attendance Confirmation", inner,
                                f"Your OTP is {otp} (valid for {OTP_VALID_SECONDS} seconds)"))


# ════════════════════════════════════════════════════════════════════
#  OTP (kept in server memory, never in the browser)
# ════════════════════════════════════════════════════════════════════
_otps = {}
_otp_lock = threading.Lock()


def _otp_hash(email, otp):
    return hashlib.sha256(f"{app.secret_key}|{email}|{otp}".encode()).hexdigest()


def issue_otp(name, email, resuming=False):
    otp = f"{secrets.randbelow(1000000):06d}"
    with _otp_lock:
        _otps[email] = {"hash": _otp_hash(email, otp), "expires": time.time() + OTP_VALID_SECONDS,
                        "wrong": 0, "name": name}
    send_otp_mail(name, email, otp, resuming)
    print(f"OTP issued for {email}")


def otp_seconds_left(email):
    with _otp_lock:
        rec = _otps.get(email)
        return max(0, int(round(rec["expires"] - time.time()))) if rec else 0


def check_otp(email, entered):
    """Returns (ok, message)."""
    with _otp_lock:
        rec = _otps.get(email)
        if not rec:
            return False, "OTP is invalid. Please click Resend OTP to get a new one."
        if time.time() > rec["expires"]:
            _otps.pop(email, None)
            return False, "OTP has expired. Please click Resend OTP to get a new one."
        if not hmac.compare_digest(rec["hash"], _otp_hash(email, entered)):
            rec["wrong"] += 1
            if rec["wrong"] >= OTP_MAX_WRONG:
                _otps.pop(email, None)
                return False, "Too many wrong attempts. This OTP is now invalid &ndash; please click Resend OTP."
            left = OTP_MAX_WRONG - rec["wrong"]
            return False, f"Incorrect OTP. {left} attempt{'s' if left != 1 else ''} left."
        _otps.pop(email, None)
        return True, ""


def _score_block(r):
    ok = r["Status"] == "Completed"
    pill_bg, pill_fg = ("#e7f6ec", "#15803d") if ok else ("#fdecec", "#b91c1c")
    return f"""
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:{BRAND_LIGHT};border-radius:8px;margin:4px 0 18px;">
    <tr><td style="padding:20px;text-align:center;">
      <div style="font-size:12px;letter-spacing:1px;text-transform:uppercase;color:#4b5563;">Score</div>
      <div style="font-size:34px;font-weight:700;color:{BRAND};margin:4px 0;">{r['Correct Answers']} / {r['Total Questions']}</div>
      <div style="font-size:15px;color:#374151;">{r['Score %']}%</div>
      <div style="display:inline-block;margin-top:10px;padding:4px 12px;border-radius:20px;background:{pill_bg};color:{pill_fg};font-size:12px;font-weight:600;">{html.escape(r['Status'])}</div>
    </td></tr></table>"""


def _result_rows(r):
    return _table(
        _row("Candidate name", html.escape(r["Employee Name"])) +
        _row("Email ID", html.escape(r["Email"])) +
        _row("Assessment", f"{TEST_NAME} &ndash; {r['Test Month']}") +
        _row("Submitted on", r["Date & Time"]) +
        _row("Correct answers", r["Correct Answers"], "#15803d") +
        _row("Wrong answers", r["Wrong Answers"], "#b91c1c") +
        _row("Questions answered", r["Answered Questions"]) +
        _row("Questions skipped", r["Skipped Questions"]) +
        _row("Time taken", r["Time Taken (mm:ss)"]) +
        _row("Attempts", r["Attempts"]) +
        _row("Sessions terminated", r["Times Terminated"]))


def send_result_mails(r):
    # 1) Employee: only their own result
    inner = f"""
  <p style="font-size:15px;line-height:1.6;margin:0 0 14px;">Dear {html.escape(r['Employee Name'])},</p>
  <p style="font-size:15px;line-height:1.6;margin:0 0 16px;">Thank you for completing the
    <strong>{TEST_NAME} &ndash; {r['Test Month']}</strong>. Your result is given below.</p>
  {_score_block(r)}
  {_result_rows(r)}
  <p style="font-size:13.5px;color:#6b7280;line-height:1.6;margin:0;">For any clarification regarding your result, please contact your reporting manager.</p>"""
    send_email_async(r["Email"], f"Your Result - {TEST_NAME} - {r['Test Month']} | {COMPANY}",
                     _mail_wrap("Your Assessment Result", inner,
                                f"You scored {r['Correct Answers']}/{r['Total Questions']}"))

    # 2) Admin: this employee's result + the full Excel sheet of all employees
    inner = f"""
  <p style="font-size:15px;line-height:1.6;margin:0 0 16px;">A candidate has submitted the
    <strong>{TEST_NAME} &ndash; {r['Test Month']}</strong>. Summary below.</p>
  {_score_block(r)}
  {_result_rows(r)}
  <p style="font-size:13.5px;color:#6b7280;line-height:1.6;margin:0;">
    The attached Excel workbook (<em>{os.path.basename(RESULT_FILE)}</em>) contains the consolidated results
    of all employees and the full activity log.</p>"""
    send_email_async(ADMIN_EMAIL,
                     f"Result: {r['Employee Name']} - {r['Correct Answers']}/{r['Total Questions']} ({r['Score %']}%) - {TEST_NAME} {r['Test Month']}",
                     _mail_wrap("Assessment Result Notification", inner,
                                f"{r['Employee Name']} scored {r['Correct Answers']}/{r['Total Questions']}"),
                     attachment_path=RESULT_FILE)

# ════════════════════════════════════════════════════════════════════
#  FINISH TEST
# ════════════════════════════════════════════════════════════════════
def finalize_exam(st, status="Completed"):
    questions = load_questions()
    order = st["question_order"]
    total = len(order)
    correct = answered = 0
    for i in range(total):
        ans = st["answers"].get(str(i))
        if ans:
            answered += 1
            if order[i] < len(questions) and ans == questions[order[i]]["correct"]:
                correct += 1
    skipped = total - answered
    used = EXAM_DURATION_SECONDS - remaining_seconds(st)

    r = {
        "Date & Time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Employee Name": st["name"],
        "Email": st["email"],
        "Test Month": month_label(st["test_month"]),
        "Status": status,
        "Correct Answers": correct,
        "Wrong Answers": answered - correct,
        "Answered Questions": answered,
        "Skipped Questions": skipped,
        "Total Questions": total,
        "Score %": round(correct * 100 / total, 1) if total else 0,
        "Attempts": st.get("attempts", 1),
        "Times Terminated": st.get("terminations", 0),
        "Time Taken (mm:ss)": fmt_seconds(min(used, EXAM_DURATION_SECONDS)),
    }

    st["remaining_at_resume"] = remaining_seconds(st)
    st["status"] = "completed"
    st["active"] = False
    st["result"] = r
    st["token"] = None
    save_state(st)

    excel_write("Results", [r[h] for h in RESULT_HEADERS])
    log_event(st, status, f"Score {correct}/{total}")
    send_result_mails(r)
    return r


# ════════════════════════════════════════════════════════════════════
#  HTML
# ════════════════════════════════════════════════════════════════════
BASE_CSS = """
:root{--brand:#0b3a82;--brand2:#1d5bd8;--brand-soft:#eaf1fd;--ink:#111827;--text:#374151;--muted:#6b7280;
--line:#e5e7eb;--bg:#f3f5f9;--ok:#15803d;--ok-soft:#e7f6ec;--bad:#b91c1c;--bad-soft:#fdecec;--warn:#92400e;--warn-soft:#fff8e6;}
*{box-sizing:border-box;}
html,body{margin:0;}
body{font-family:"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;background:var(--bg);color:var(--text);
-webkit-font-smoothing:antialiased;min-height:100vh;display:flex;flex-direction:column;}
.topbar{background:#fff;border-bottom:1px solid var(--line);}
.topbar .in{max-width:1080px;margin:auto;padding:14px 24px;display:flex;align-items:center;justify-content:space-between;gap:16px;}
.brand{display:flex;align-items:center;gap:12px;}
.logo{width:46px;height:46px;display:block;object-fit:contain;}
.brand .n{font-weight:700;color:var(--ink);font-size:17px;line-height:1.2;}
.brand .s{font-size:12.5px;color:var(--muted);}
.chip{font-size:13px;color:var(--brand);background:var(--brand-soft);padding:6px 12px;border-radius:20px;font-weight:600;white-space:nowrap;}
main{flex:1;width:100%;max-width:1080px;margin:auto;padding:36px 24px;}
.footer{text-align:center;font-size:12px;color:#9ca3af;padding:18px;border-top:1px solid var(--line);background:#fff;}
.card{background:#fff;border:1px solid var(--line);border-radius:14px;box-shadow:0 10px 30px rgba(17,24,39,.06);}
h1{color:var(--ink);font-size:24px;margin:0 0 6px;font-weight:650;}
.lead{color:var(--muted);margin:0 0 24px;font-size:15px;}
label.f{display:block;font-size:13.5px;font-weight:600;color:var(--ink);margin:16px 0 6px;}
input[type=text],input[type=email]{width:100%;padding:12px 14px;font-size:15px;border:1px solid #d1d5db;border-radius:8px;
background:#fff;color:var(--ink);transition:border .15s,box-shadow .15s;}
input[type=text]:focus,input[type=email]:focus{outline:none;border-color:var(--brand2);box-shadow:0 0 0 3px rgba(29,91,216,.15);}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:8px;padding:12px 26px;font-size:15px;font-weight:600;
border-radius:8px;border:1px solid transparent;cursor:pointer;text-decoration:none;transition:background .15s,border .15s;}
.btn-primary{background:var(--brand);color:#fff;} .btn-primary:hover{background:#082c63;}
.btn-ghost{background:#fff;color:var(--text);border-color:#d1d5db;} .btn-ghost:hover{background:#f9fafb;}
.btn-block{width:100%;margin-top:22px;}
.alert{padding:13px 16px;border-radius:8px;font-size:14px;line-height:1.55;margin-bottom:18px;}
.alert-bad{background:var(--bad-soft);color:var(--bad);border:1px solid #f7caca;}
.alert-info{background:var(--brand-soft);color:#0b3a82;border:1px solid #cddcf7;}
.alert-warn{background:var(--warn-soft);color:var(--warn);border:1px solid #f5dfae;}
.muted{color:var(--muted);}
.pill{display:inline-block;padding:4px 12px;border-radius:20px;font-size:12.5px;font-weight:600;}
.pill-ok{background:var(--ok-soft);color:var(--ok);} .pill-bad{background:var(--bad-soft);color:var(--bad);}
.bar{height:8px;background:#e8ebf1;border-radius:8px;overflow:hidden;}
.bar>span{display:block;height:100%;background:linear-gradient(90deg,var(--brand),var(--brand2));border-radius:8px;}
"""

TOPBAR = """<header class="topbar"><div class="in">
  <div class="brand"><img class="logo" src="data:image/png;base64,{{ logo }}" alt="iMatiz Technology">
    <div><div class="n">{{ company }}</div><div class="s">{{ test_name }}</div></div></div>
  <div class="chip">{{ chip }}</div>
</div></header>"""

FOOTER = """<footer class="footer">&copy; {{ year }} {{ company }} &middot; Confidential assessment &middot; Do not share questions</footer>"""

LOGIN_HTML = """<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<link rel="icon" type="image/png" href="data:image/png;base64,{{ logo }}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{{ test_name }} | {{ company }}</title>
<style>{{ css|safe }}
.grid{display:grid;grid-template-columns:1.05fr 1fr;overflow:hidden;}
.hero{background:linear-gradient(150deg,#0b3a82 0%,#1d5bd8 100%);color:#fff;padding:40px;}
.hero h2{margin:0 0 6px;font-size:26px;font-weight:650;}
.hero .m{color:#c7d7f5;margin-bottom:28px;}
.facts{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-bottom:28px;}
.fact{background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.18);border-radius:10px;padding:14px;}
.fact b{display:block;font-size:20px;} .fact span{font-size:12.5px;color:#dbe6fb;}
.hero h3{font-size:14px;letter-spacing:.6px;text-transform:uppercase;color:#c7d7f5;margin:0 0 10px;}
.hero ol{margin:0;padding-left:20px;line-height:1.75;font-size:14.5px;color:#eef3fd;}
.form{padding:40px;}
@media(max-width:820px){.grid{grid-template-columns:1fr;}.hero,.form{padding:28px;}}
</style></head><body>
""" + TOPBAR + """
<main><div class="card grid">
  <section class="hero">
    <h2>{{ test_name }}</h2>
    <div class="m">{{ month }}</div>
    <div class="facts">
      <div class="fact"><b>{{ minutes }}</b><span>Minutes</span></div>
      <div class="fact"><b>{{ qcount or '—' }}</b><span>Questions</span></div>
      <div class="fact"><b>MCQ</b><span>Format</span></div>
    </div>
    <h3>Assessment guidelines</h3>
    <ol>
      <li>Verify your email ID with the OTP sent to your mail (valid for {{ otp_secs }} seconds).</li>
      <li>The timer runs for the whole assessment ({{ minutes }} minutes).</li>
      <li>Do not switch tabs, minimise, or click outside this window &ndash; the session will be terminated.</li>
      <li>If terminated, sign in again with the same email ID to continue where you left off.</li>
      <li>Your result will be emailed to you after submission.</li>
    </ol>
  </section>
  <section class="form">
    <h1>Candidate sign in</h1>
    <p class="lead">Enter your details to begin the assessment.</p>
    {% if msg %}<div class="alert alert-bad">{{ msg }}</div>{% endif %}
    {% if info %}<div class="alert alert-info">{{ info }}</div>{% endif %}
    <form method="post" autocomplete="on">
      <label class="f" for="name">Full name</label>
      <input id="name" type="text" name="name" placeholder="e.g. Priya Sharma" value="{{ name or '' }}" maxlength="80" required autofocus>
      <label class="f" for="email">Email ID</label>
      <input id="email" type="email" name="email" placeholder="name@imatiz.com" value="{{ email or '' }}" maxlength="120" required>
      <button type="submit" class="btn btn-primary btn-block">Send OTP &rarr;</button>
    </form>
    <p class="muted" style="font-size:13px;margin-top:16px;line-height:1.6;">
      An OTP will be sent to this email ID in the Assessment Attendance Confirmation mail. It is valid for {{ otp_secs }} seconds.</p>
  </section>
</div></main>
""" + FOOTER + """</body></html>"""

RESUME_HTML = """<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<link rel="icon" type="image/png" href="data:image/png;base64,{{ logo }}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Continue Assessment | {{ company }}</title>
<style>{{ css|safe }}
.box{max-width:560px;margin:auto;padding:36px;}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin:20px 0 8px;}
.stat{border:1px solid var(--line);border-radius:10px;padding:14px;text-align:center;}
.stat b{display:block;font-size:20px;color:var(--ink);} .stat span{font-size:12.5px;color:var(--muted);}
</style></head><body>
""" + TOPBAR + """
<main><div class="card box">
  <h1>Welcome back, {{ name }}</h1>
  <p class="lead">{{ email }}</p>
  <div class="alert alert-warn">
    {% if was_terminated %}
      <strong>Your last session was terminated</strong> &ndash; {{ reason }} on {{ terminated_at }}.
    {% else %}
      <strong>Your last session was not completed</strong> &ndash; the test window was closed.
    {% endif %}
    You can continue from where you left off. This will be <strong>attempt {{ attempt }}</strong>.
  </div>
  <div class="stats">
    <div class="stat"><b>{{ done }}/{{ total }}</b><span>Questions done</span></div>
    <div class="stat"><b>{{ time_left }}</b><span>Time remaining</span></div>
    <div class="stat"><b>{{ attempt }}</b><span>Attempt</span></div>
  </div>
  <div class="bar" style="margin:14px 0 4px;"><span style="width:{{ (done * 100 / total)|round(1) if total else 0 }}%"></span></div>
  <form method="post" action="/resume">
    <button type="submit" class="btn btn-primary btn-block">Continue Assessment &rarr;</button>
  </form>
  <p class="muted" style="font-size:13px;margin-top:14px;text-align:center;">Reminder: switching tabs or leaving the window will terminate the session again.</p>
</div></main>
""" + FOOTER + """</body></html>"""

QUESTION_HTML = """<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<link rel="icon" type="image/png" href="data:image/png;base64,{{ logo }}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Question {{ qnum }} of {{ total }} | {{ company }}</title>
<style>{{ css|safe }}
main{max-width:860px;}
.head{display:flex;justify-content:space-between;align-items:center;gap:12px;margin-bottom:12px;}
.qno{font-size:13px;font-weight:600;letter-spacing:.6px;text-transform:uppercase;color:var(--muted);}
.timer{font-variant-numeric:tabular-nums;font-weight:700;font-size:18px;padding:8px 16px;border-radius:8px;
background:var(--brand-soft);color:var(--brand);display:flex;align-items:center;gap:8px;}
.timer.low{background:var(--bad-soft);color:var(--bad);}
.qcard{padding:32px;margin-top:18px;}
.question{font-size:19px;line-height:1.65;color:var(--ink);margin:0 0 24px;white-space:pre-wrap;font-weight:500;}
.opt{display:flex;align-items:center;gap:14px;padding:14px 16px;margin:10px 0;border:1.5px solid var(--line);border-radius:10px;
cursor:pointer;transition:border .15s,background .15s;font-size:16px;color:var(--ink);}
.opt:hover{border-color:#b8c9ee;background:#fafcff;}
.opt input{position:absolute;opacity:0;pointer-events:none;}
.opt .k{flex:0 0 32px;height:32px;border-radius:8px;border:1.5px solid #cfd6e3;display:flex;align-items:center;justify-content:center;
font-weight:700;font-size:14px;color:var(--muted);}
.opt:has(input:checked){border-color:var(--brand2);background:var(--brand-soft);}
.opt:has(input:checked) .k{background:var(--brand);border-color:var(--brand);color:#fff;}
.actions{display:flex;justify-content:space-between;align-items:center;margin-top:28px;gap:12px;flex-wrap:wrap;}
.actions .l,.actions .r{display:flex;gap:10px;}
.btn[disabled]{opacity:.4;cursor:not-allowed;}
.linkbtn{background:none;border:none;color:var(--muted);font-size:13.5px;cursor:pointer;text-decoration:underline;padding:0;margin-top:4px;}
.who{font-size:13px;color:var(--muted);}
.pal{padding:20px 24px;margin-top:18px;}
.pal h4{margin:0 0 12px;font-size:13px;letter-spacing:.6px;text-transform:uppercase;color:var(--muted);display:flex;justify-content:space-between;}
.pal h4 span{text-transform:none;letter-spacing:0;font-weight:600;color:var(--ink);}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(38px,1fr));gap:8px;}
.grid button{height:38px;border-radius:8px;border:1.5px solid var(--line);background:#fff;color:var(--muted);font-weight:600;cursor:pointer;font-size:13.5px;}
.grid button.ans{background:var(--brand);border-color:var(--brand);color:#fff;}
.grid button.skip{background:var(--warn-soft);border-color:#f0c36d;color:var(--warn);}
.grid button.cur{outline:3px solid rgba(29,91,216,.35);outline-offset:1px;}
.legend{display:flex;gap:16px;flex-wrap:wrap;margin-top:12px;font-size:12.5px;color:var(--muted);}
.legend i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:6px;vertical-align:-1px;border:1.5px solid var(--line);}
</style></head><body>
""" + TOPBAR + """
<main>
  <div class="head">
    <div>
      <div class="qno">Question {{ qnum }} of {{ total }}</div>
      <div class="who">{{ name }} &middot; Attempt {{ attempt }}</div>
    </div>
    <div class="timer" id="timer-box" title="Time remaining">&#9201; <span id="timer">--:--</span></div>
  </div>
  <div class="bar"><span style="width:{{ ((qnum - 1) * 100 / total)|round(1) }}%"></span></div>

  <div class="card qcard">
    <div class="question">{{ question }}</div>
    <form method="post" id="form">
      <button type="submit" name="action" value="next" tabindex="-1" aria-hidden="true"
              style="position:absolute;left:-9999px;width:1px;height:1px;"></button>
      {% for opt in options %}
      <label class="opt"><input type="radio" name="ans" value="{{ 'ABCD'[loop.index0] }}"{% if selected == 'ABCD'[loop.index0] %} checked{% endif %}>
        <span class="k">{{ 'ABCD'[loop.index0] }}</span><span>{{ opt }}</span></label>
      {% endfor %}
      <button type="button" class="linkbtn" id="clear-btn">Clear selection</button>
      <input type="hidden" name="to" id="goto-to" value="">
      <div class="actions">
        <div class="l">
          <button type="submit" name="action" value="back" class="btn btn-ghost" {% if qnum == 1 %}disabled{% endif %}>&larr; Back</button>
          {% if qnum < total %}<button type="submit" name="action" value="skip" class="btn btn-ghost">Skip</button>{% endif %}
        </div>
        <div class="r">
          <button type="submit" name="action" value="next" class="btn btn-primary">
            {% if qnum == total %}Save &amp; Submit Assessment{% else %}Save &amp; Next &rarr;{% endif %}</button>
        </div>
      </div>
      {% if qnum == total and unanswered %}
      <div class="alert alert-warn" style="margin:18px 0 0;">You have <strong>{{ unanswered }}</strong> unanswered
        question{{ 's' if unanswered != 1 }}. Use <strong>Back</strong> or the question numbers below to review before submitting.</div>
      {% endif %}
    </form>
  </div>

  <div class="card pal">
    <h4>Questions <span>{{ answered }} of {{ total }} answered</span></h4>
    <div class="grid">
      {% for st in statuses %}
      <button type="submit" form="form" name="action" value="goto" data-to="{{ loop.index0 }}"
        class="{{ st }}{% if loop.index == qnum %} cur{% endif %}" title="Question {{ loop.index }}">{{ loop.index }}</button>
      {% endfor %}
    </div>
    <div class="legend"><span><i style="background:var(--brand);border-color:var(--brand)"></i>Answered</span>
      <span><i style="background:var(--warn-soft);border-color:#f0c36d"></i>Skipped / not answered</span>
      <span><i></i>Not visited</span></div>
  </div>
</main>
""" + FOOTER + """
<script>
let remainingSeconds = {{ remaining_seconds }};
let leaving = false;   // true while WE navigate (Next/Skip/time up) so it is not treated as cheating
let terminated = false;
const box = document.getElementById('timer-box');

function show() {
  const m = Math.floor(remainingSeconds / 60), s = remainingSeconds % 60;
  document.getElementById('timer').innerText = String(m).padStart(2,'0') + ':' + String(s).padStart(2,'0');
  box.classList.toggle('low', remainingSeconds <= 300);
}
show();
const timerInterval = setInterval(() => {
  remainingSeconds--;
  if (remainingSeconds <= 0) {
    remainingSeconds = 0; show(); clearInterval(timerInterval);
    leaving = true; document.getElementById('form').submit();
    return;
  }
  show();
}, 1000);

document.getElementById('form').addEventListener('submit', () => { leaving = true; });
document.querySelectorAll('[data-to]').forEach(b => b.addEventListener('click', () => {
  document.getElementById('goto-to').value = b.dataset.to;
}));
document.getElementById('clear-btn').addEventListener('click', () => {
  document.querySelectorAll('input[name=ans]').forEach(r => r.checked = false);
});

// Same rules as before: tab switch / minimise / window loses focus = terminated
function terminate(reason) {
  if (leaving || terminated) return;
  terminated = true;
  const url = '/tab_cheat_end?reason=' + encodeURIComponent(reason);
  try { navigator.sendBeacon(url); } catch (e) {}   // tell the server immediately
  alert(reason + " detected.\\n\\nYour session has been terminated.\\nSign in again with the same email ID to continue.");
  window.location.href = url;
}
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') terminate('Tab switch / minimise');
});
window.addEventListener('blur', () => terminate('Window focus lost'));
</script>
</body></html>"""

RESULT_HTML = """<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<link rel="icon" type="image/png" href="data:image/png;base64,{{ logo }}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Assessment Submitted | {{ company }}</title>
<style>{{ css|safe }}
.box{max-width:560px;margin:auto;padding:44px 40px;text-align:center;}
.tick{width:76px;height:76px;border-radius:50%;background:var(--ok-soft);color:var(--ok);display:flex;align-items:center;
justify-content:center;margin:0 auto 20px;font-size:40px;font-weight:700;}
.mailbox{display:flex;align-items:center;gap:14px;text-align:left;background:var(--brand-soft);border:1px solid #cddcf7;
border-radius:10px;padding:16px 18px;margin:24px 0;}
.mailbox .i{font-size:26px;} .mailbox b{color:var(--ink);word-break:break-all;}
table{width:100%;border-collapse:collapse;font-size:14px;text-align:left;margin-top:6px;}
td{padding:10px 4px;border-bottom:1px solid var(--line);} td:first-child{color:var(--muted);width:45%;}
</style></head><body>
""" + TOPBAR + """
<main><div class="card box">
  <div class="tick">&#10003;</div>
  {% if already %}
    <h1>Assessment already completed</h1>
    <p class="lead" style="margin-bottom:0;">You have already completed the {{ test_name }} for {{ r['Test Month'] }}.</p>
  {% else %}
    <h1>Thank you, {{ r['Employee Name'] }}!</h1>
    <p class="lead" style="margin-bottom:0;">Your {{ test_name }} &ndash; {{ r['Test Month'] }} has been submitted successfully.</p>
  {% endif %}
  {% if note %}<div class="alert alert-warn" style="margin:20px 0 0;text-align:left;">{{ note }}</div>{% endif %}
  <div class="mailbox"><div class="i">&#9993;</div>
    <div>Your result {% if already %}was{% else %}has been{% endif %} sent to your email ID<br><b>{{ r['Email'] }}</b></div></div>
  <table>
    <tr><td>Candidate name</td><td>{{ r['Employee Name'] }}</td></tr>
    <tr><td>Submitted on</td><td>{{ r['Date & Time'] }}</td></tr>
  </table>
  <p class="muted" style="font-size:13px;margin:22px 0 0;line-height:1.6;">
    Please check your inbox (and the Spam / Promotions folder) in a few minutes.<br>
    You may now close this window.</p>
</div></main>
""" + FOOTER + """</body></html>"""


OTP_HTML = """<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8">
<link rel="icon" type="image/png" href="data:image/png;base64,{{ logo }}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Verify OTP | {{ company }}</title>
<style>{{ css|safe }}
.box{max-width:500px;margin:auto;padding:40px;text-align:center;}
.ic{width:64px;height:64px;border-radius:50%;background:var(--brand-soft);color:var(--brand);display:flex;align-items:center;
justify-content:center;margin:0 auto 18px;font-size:30px;}
.otp{width:100%;text-align:center;font-size:30px !important;letter-spacing:14px;font-weight:700;padding:14px !important;
font-family:Consolas,"Courier New",monospace;}
.count{margin:16px 0 4px;font-size:14px;color:var(--muted);}
.count b{color:var(--brand);font-variant-numeric:tabular-nums;}
.count.exp{color:var(--bad);font-weight:600;}
.row{display:flex;gap:12px;margin-top:18px;}
.row .btn{flex:1;}
.btn[disabled]{opacity:.45;cursor:not-allowed;}
</style></head><body>
""" + TOPBAR + """
<main><div class="card box">
  <div class="ic">&#128274;</div>
  <h1>Verify your email</h1>
  <p class="lead">We have sent a 6-digit OTP in the <strong>Assessment Attendance Confirmation</strong> mail to<br>
    <strong style="color:var(--ink)">{{ email }}</strong></p>
  {% if msg %}<div class="alert {{ 'alert-info' if ok_msg else 'alert-bad' }}">{{ msg|safe }}</div>{% endif %}
  <form method="post" id="vf">
    <input type="hidden" name="action" value="verify">
    <input class="otp" type="text" name="otp" id="otp" inputmode="numeric" autocomplete="one-time-code"
           pattern="[0-9]{6}" maxlength="6" placeholder="------" required autofocus>
    <div class="count" id="count">OTP valid for <b id="secs">{{ seconds_left }}</b> seconds</div>
    <button type="submit" class="btn btn-primary btn-block" id="verify-btn">Verify &amp; Continue &rarr;</button>
  </form>
  <form method="post" id="rf">
    <input type="hidden" name="action" value="resend">
    <div class="row">
      <a href="/" class="btn btn-ghost">Change email</a>
      <button type="submit" class="btn btn-ghost" id="resend-btn" disabled>Resend OTP</button>
    </div>
  </form>
  <p class="muted" style="font-size:12.5px;margin-top:18px;">Didn't get it? Check Spam / Promotions. You can resend once the OTP expires.</p>
</div></main>
""" + FOOTER + """
<script>
let left = {{ seconds_left }};
const secs = document.getElementById('secs'), count = document.getElementById('count');
const resend = document.getElementById('resend-btn'), verify = document.getElementById('verify-btn');
const otp = document.getElementById('otp');
otp.addEventListener('input', () => { otp.value = otp.value.replace(/[^0-9]/g, '').slice(0, 6); });
function tick() {
  if (left <= 0) {
    count.className = 'count exp';
    count.innerHTML = 'OTP expired &ndash; please click <b style="color:inherit">Resend OTP</b>';
    resend.disabled = false; verify.disabled = true; otp.disabled = true;
    return false;
  }
  secs.textContent = left;
  return true;
}
if (tick()) {
  const t = setInterval(() => { left--; if (!tick()) clearInterval(t); }, 1000);
}
</script>
</body></html>"""


def _page(template, chip=None, **kw):
    return render_template_string(
        template, css=BASE_CSS, company=COMPANY, test_name=TEST_NAME,
        year=datetime.now().year, chip=chip or month_label(current_test_month()),
        logo=LOGO_PNG_B64, **kw)


def render_login(msg="", info="", name="", email=""):
    try:
        qcount = len(load_questions())
    except Exception:
        qcount = None
    return _page(LOGIN_HTML, month=month_label(current_test_month()),
                 minutes=EXAM_DURATION_SECONDS // 60, qcount=qcount, otp_secs=OTP_VALID_SECONDS,
                 msg=msg, info=info, name=name, email=email)


def render_result(r, note="", already=False):
    """Confirmation page only - the score is NOT shown here, it is sent by mail."""
    return _page(RESULT_HTML, chip=r["Test Month"], r=r, note=note, already=already)

# ════════════════════════════════════════════════════════════════════
#  ROUTES
# ════════════════════════════════════════════════════════════════════
@app.route("/", methods=["GET", "POST"])
def login():
    if request.method == "GET":
        msg = ""
        if request.args.get("terminated") == "yes":
            msg = ("Your session was terminated because the test window lost focus "
                   "(tab switch / minimise). Sign in with the same email ID to continue.")
        elif request.args.get("expired") == "yes":
            msg = "This session is no longer active (it was continued in another window). Sign in with your email ID to continue."
        return render_login(msg=msg)

    name = re.sub(r"\s+", " ", request.form.get("name", "")).strip()
    email = request.form.get("email", "").strip().lower()

    if not name or len(name) > 80:
        return render_login(msg="Please enter your full name.", name=name, email=email)
    if not EMAIL_RE.match(email) or len(email) > 120:
        return render_login(msg="Please enter a valid email ID.", name=name, email=email)

    st = get_state(email)

    # Already finished this month's test
    if st and st["status"] == "completed" and not ALLOW_RETAKE_SAME_MONTH:
        return render_result(st["result"], already=True)

    # Send OTP (inside the Assessment Attendance Confirmation mail) and ask for it
    resuming = bool(st and st["status"] == "in_progress")
    issue_otp(st["name"] if resuming else name, email, resuming)
    session.clear()
    session["otp_email"] = email
    session["otp_name"] = name
    return redirect(url_for("verify_otp"))


def render_otp(email, msg="", ok_msg=False):
    return _page(OTP_HTML, email=email, msg=msg, ok_msg=ok_msg,
                 seconds_left=otp_seconds_left(email))


@app.route("/verify", methods=["GET", "POST"])
def verify_otp():
    email = session.get("otp_email")
    name = session.get("otp_name")
    if not email:
        return redirect(url_for("login"))

    if request.method == "GET":
        return render_otp(email)

    st = get_state(email)
    resuming = bool(st and st["status"] == "in_progress")

    if request.form.get("action") == "resend":
        if otp_seconds_left(email) > 0:
            return render_otp(email, "Your current OTP is still valid. You can resend it once it expires.")
        issue_otp(st["name"] if resuming else name, email, resuming)
        return render_otp(email, "A new OTP has been sent to your email ID.", ok_msg=True)

    ok, err = check_otp(email, request.form.get("otp", "").strip())
    if not ok:
        return render_otp(email, err)

    # ── OTP verified ──
    session.pop("otp_email", None)
    session.pop("otp_name", None)
    st = get_state(email)

    if st and st["status"] == "completed":
        if not ALLOW_RETAKE_SAME_MONTH:
            return render_result(st["result"], already=True)
        st = None

    # Unfinished / terminated test -> show "last session was terminated" + Continue
    if st and st["status"] == "in_progress":
        if remaining_seconds(st) <= 0:
            r = finalize_exam(st, status="Time Expired")
            session.clear()
            return render_result(r, note="Your time had run out, so your test was submitted automatically.")
        session.clear()
        session["pending_resume_email"] = email
        return _page(
            RESUME_HTML, chip=month_label(st["test_month"]),
            name=st["name"], email=st["email"],
            was_terminated=st.get("last_terminated_at") is not None and not st.get("active"),
            reason=st.get("last_termination_reason", "tab switch"),
            terminated_at=st.get("last_terminated_at", ""),
            attempt=st.get("attempts", 1) + 1,
            done=st["current"], total=len(st["question_order"]),
            time_left=fmt_seconds(remaining_seconds(st)),
        )

    # New test
    try:
        questions = load_questions()
    except Exception as e:
        return render_login(msg=f"Error loading questions: {e}", name=name, email=email), 500

    order = list(range(len(questions)))
    random.shuffle(order)          # every employee gets a different random order
    st = {
        "name": name,
        "email": email,
        "test_month": current_test_month(),
        "status": "in_progress",
        "question_order": order,
        "current": 0,
        "answers": {},
        "attempts": 1,
        "terminations": 0,
        "active": True,
        "started_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "resumed_at": time.time(),
        "remaining_at_resume": float(EXAM_DURATION_SECONDS),
        "token": secrets.token_hex(16),
    }
    save_state(st)
    session.clear()
    session["email"] = email
    session["token"] = st["token"]
    log_event(st, "Started", "OTP verified")
    return redirect(url_for("test"))


@app.route("/resume", methods=["POST"])
def resume():
    email = session.get("pending_resume_email")
    if not email:
        return redirect(url_for("login"))
    st = get_state(email)
    if not st or st["status"] != "in_progress":
        return redirect(url_for("login"))

    # Freeze the clock where it was, then restart it now
    st["remaining_at_resume"] = remaining_seconds(st)
    st["resumed_at"] = time.time()
    st["active"] = True
    st["attempts"] = st.get("attempts", 1) + 1
    st["token"] = secrets.token_hex(16)   # old tab/browser can no longer continue
    save_state(st)

    session.clear()
    session["email"] = email
    session["token"] = st["token"]
    log_event(st, "Resumed", f"From question {st['current'] + 1}, time left {fmt_seconds(st['remaining_at_resume'])}")
    return redirect(url_for("test"))


@app.route("/test", methods=["GET", "POST"])
def test():
    st = current_session_state()
    if not st:
        if session.get("email"):
            return redirect(url_for("login", expired="yes"))
        return redirect(url_for("login"))

    try:
        questions = load_questions()
    except Exception as e:
        return render_login(msg=f"Error loading questions: {e}"), 500

    order = st["question_order"]
    total = len(order)

    # Time up
    if remaining_seconds(st) <= 0:
        if request.method == "POST":   # keep the last answer if one was selected
            ans = request.form.get("ans")
            if ans in ("A", "B", "C", "D") and st["current"] < total:
                st["answers"][str(st["current"])] = ans
        r = finalize_exam(st, status="Time Expired")
        session.clear()
        return render_result(r, note="Time is up, so your test was submitted automatically.")

    if request.method == "POST":
        action = request.form.get("action", "next")
        ans = request.form.get("ans")
        cur = st["current"]
        if cur < total:
            key = str(cur)
            if action == "skip":
                # move on without changing a saved answer; unseen -> unanswered
                st["answers"].setdefault(key, None)
            else:
                # Next / Back / jump: save exactly what is selected now (none = unanswered)
                st["answers"][key] = ans if ans in ("A", "B", "C", "D") else None

        if action == "back":
            st["current"] = max(0, cur - 1)
        elif action == "goto":
            try:
                to = int(request.form.get("to", ""))
            except ValueError:
                to = cur
            st["current"] = min(max(0, to), total - 1)
        else:  # next / skip
            st["current"] = cur + 1
        save_state(st)
        return redirect(url_for("test"))

    # All questions done
    if st["current"] >= total:
        r = finalize_exam(st, status="Completed")
        session.clear()
        return render_result(r)

    q_index = order[st["current"]]
    if q_index >= len(questions):
        st["answers"][str(st["current"])] = None
        st["current"] += 1
        save_state(st)
        return redirect(url_for("test"))
    q = questions[q_index]

    answers = st["answers"]
    statuses = []
    for i in range(total):
        a = answers.get(str(i), "unseen")
        statuses.append("ans" if a in ("A", "B", "C", "D") else ("skip" if a is None else ""))
    answered = statuses.count("ans")

    return _page(
        QUESTION_HTML, chip=month_label(st["test_month"]),
        name=st["name"], attempt=st.get("attempts", 1),
        qnum=st["current"] + 1, total=total,
        question=q["question"], options=q["options"],
        selected=answers.get(str(st["current"])),
        statuses=statuses, answered=answered, unanswered=total - answered,
        remaining_seconds=int(remaining_seconds(st)),
    )


@app.route("/tab_cheat_end", methods=["GET", "POST"])
def tab_cheat_end():
    """Called when the employee switches tab / minimises / leaves the window.
    The test is paused (clock stopped) and can be continued later with the same email."""
    st = current_session_state()
    if st and st.get("active"):
        reason = (request.args.get("reason") or "Tab switch")[:60]
        st["remaining_at_resume"] = remaining_seconds(st)
        st["active"] = False
        st["terminations"] = st.get("terminations", 0) + 1
        st["last_terminated_at"] = datetime.now().strftime("%d %b %Y, %I:%M %p")
        st["last_termination_reason"] = reason
        st["token"] = None
        save_state(st)
        log_event(st, "Terminated", f"{reason} at question {st['current'] + 1}, "
                                    f"time left {fmt_seconds(st['remaining_at_resume'])}")
    if request.method == "POST":       # sendBeacon
        return ("", 204)
    session.clear()
    return redirect(url_for("login", terminated="yes"))



# iMatiz Technology logo (PNG, built in so no separate image file is needed)
LOGO_PNG_B64 = (
    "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"
)


if __name__ == "__main__":
    print("\n" + "═" * 80)
    print(f"   {COMPANY} - {TEST_NAME}")
    print(f"   Questions : {EXCEL_FILE}")
    print(f"   Results   : {RESULT_FILE}")
    print(f"   Admin mail: {ADMIN_EMAIL}")
    if SENDER_PASSWORD:
        print(f"   Mail      : sending from {SENDER_EMAIL}")
    else:
        print("   Mail      : GMAIL_APP_PASSWORD is empty in app.py -> mails saved in the 'outbox' folder")
    port = int(os.environ.get("PORT", 5000))
    print(f"   Open → http://127.0.0.1:{port}")
    print("═" * 80)
    # debug only on your own PC; Render runs the app with gunicorn (see render.yaml)
    app.run(host="0.0.0.0", port=port, debug=os.environ.get("FLASK_DEBUG", "1") == "1")
