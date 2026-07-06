"""
cv_email_agent.py
==================
CV Screening & Email Automation Agent (single-file version)

WHAT IT DOES
------------
1. Connects to an inbox (IMAP) and fetches new/unseen emails from a
   DEDICATED LABEL/FOLDER (default: "CVs") that have a CV attachment
   (.pdf or .docx).
2. Extracts text from the CV.
3. Evaluates the candidate against JOB_REQUIREMENTS (skills, years of
   experience, education) and decides: Eligible / Not Eligible.
4. Sends the candidate an automatic email:
     - Interview invitation  -> if eligible
     - Rejection email with the exact missing requirements -> if not eligible
5. Logs every candidate + decision into an Excel file (candidates_report.xlsx).

WHY A DEDICATED LABEL/FOLDER
-----------------------------
Your main INBOX almost certainly contains newsletters, bank statements,
market reports, etc. If the bot scans INBOX directly it will pick up any
PDF attachment as if it were a CV. Instead:

  1. In Gmail, create a filter:
       - Go to Settings -> Filters and Blocked Addresses -> Create a new filter
       - Match on something specific to job applications, e.g.:
           To: jobs+cv@yourdomain.com   (a "+" alias of your address)
         or
           Subject contains: "application" OR "CV" OR "resume"
       - Under "Apply the label", create/choose a label such as "CVs"
       - Optionally also "Skip the Inbox" so these don't clutter INBOX
  2. Point candidates to that address / subject line when they apply.
  3. Set IMAP_FOLDER below to that label's name.

This means the bot only ever looks at genuine applications, not your
entire mailbox history.

SETUP
-----
pip install pypdf python-docx openpyxl python-dotenv imapclient

Set your email credentials as environment variables (recommended) in a
.env file next to this script, or edit CONFIG directly:

    IMAP_HOST=imap.gmail.com
    IMAP_USER=your_hr_inbox@gmail.com
    IMAP_PASSWORD=your_app_password
    IMAP_FOLDER=CVs
    SMTP_USER=your_hr_inbox@gmail.com
    SMTP_PASSWORD=your_app_password
    SENDER_NAME=HR Recruitment Team
    LOOKBACK_DAYS=30

(For Gmail, use an "App Password" - enable 2FA, then generate one under
Google Account -> Security -> App Passwords. Do NOT use your real password.)

RUN ONCE (recommended: schedule this with Windows Task Scheduler / cron
every 5-10 minutes instead of using --loop; simpler and more robust)
---------------------------------------------------------------------
python cv_email_agent.py

RUN CONTINUOUSLY (polls forever every N seconds)
-------------------------------------------------
python cv_email_agent.py --loop 300

ONE-TIME BACKLOG CLEANUP
-------------------------
If IMAP_FOLDER already has a huge backlog of old unseen mail (e.g. because
you're switching an existing label over to this bot), mark it all as read
ONCE before turning the bot on, so it doesn't try to process years of old
mail on its first run:

python cv_email_agent.py --mark-all-read
"""

import os
import re
import sys
import time
import email
import imaplib
import smtplib
import socket
import argparse
from datetime import datetime, timedelta
from email.header import decode_header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import parseaddr

from dotenv import load_dotenv
load_dotenv()

from pypdf import PdfReader
import docx  # python-docx
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# =====================================================================
# 1. CONFIGURATION - edit this section for your mailbox & job vacancy
# =====================================================================

# ---- Inbox that RECEIVES candidate CVs (IMAP) ----
IMAP_HOST = os.getenv("IMAP_HOST", "imap.gmail.com")
IMAP_PORT = int(os.getenv("IMAP_PORT", "993"))
IMAP_USER = os.getenv("IMAP_USER", "your_hr_inbox@gmail.com")
IMAP_PASSWORD = os.getenv("IMAP_PASSWORD", "your_app_password")

# IMPORTANT: point this at a dedicated label/folder that ONLY receives
# job applications (see module docstring above), NOT your raw "INBOX".
IMAP_FOLDER = os.getenv("IMAP_FOLDER", "CVs")

# Socket timeout in seconds. Raised from 15 -> 60 because scanning many
# messages one-by-one over a slow link can exceed a short timeout.
IMAP_TIMEOUT = int(os.getenv("IMAP_TIMEOUT", "60"))

# Only look at messages from the last N days, so a sudden backlog (or a
# folder that already has old mail in it) can't cause a multi-thousand
# message scan. Set to 0 to disable (scan all unseen, not recommended).
LOOKBACK_DAYS = int(os.getenv("LOOKBACK_DAYS", "30"))

# Safety cap: never process more than this many messages in a single run.
MAX_MESSAGES_PER_RUN = int(os.getenv("MAX_MESSAGES_PER_RUN", "200"))

# How many times to retry a transient IMAP failure (timeout/connection
# reset) before giving up for this run.
MAX_RETRIES = int(os.getenv("MAX_RETRIES", "3"))
RETRY_BACKOFF_SECONDS = int(os.getenv("RETRY_BACKOFF_SECONDS", "10"))

# ---- Account used to SEND interview/rejection emails (SMTP) ----
SMTP_HOST = os.getenv("SMTP_HOST", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USER = os.getenv("SMTP_USER", IMAP_USER)
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", IMAP_PASSWORD)
SENDER_NAME = os.getenv("SENDER_NAME", "HR Recruitment Team")

# ---- Local storage ----
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ATTACHMENTS_DIR = os.path.join(BASE_DIR, "attachments")
EXCEL_FILE = os.path.join(BASE_DIR, "candidates_report.xlsx")
PROCESSED_LOG = os.path.join(BASE_DIR, "processed_uids.txt")
os.makedirs(ATTACHMENTS_DIR, exist_ok=True)

# ---- Job requirements - EDIT PER VACANCY ----
JOB_REQUIREMENTS = {
    "job_title": "Python Backend Developer",
    "required_skills": ["python", "django", "rest api", "sql", "git"],
    "preferred_skills": ["docker", "aws", "redis"],
    "min_experience_years": 1,
    "required_education_keywords": [
        "bachelor", "bsc", "b.sc", "b.s.", "b.tech", "btech",
        "computer science", "software engineering", "information technology",
        "computer engineering", "information systems", "software engineer",
        "computer application", "bca", "b.c.a",
    ],
    "min_skill_match_ratio": 0.7,  # 70% of required_skills must be found
}

INTERVIEW_MODE = "Online (Google Meet link will follow separately)"
HR_SIGNATURE = f"""
Best regards,
{SENDER_NAME}
{JOB_REQUIREMENTS['job_title']} Hiring Panel
"""

SUPPORTED_EXTENSIONS = (".pdf", ".docx", ".doc")

EXCEL_HEADERS = [
    "Timestamp", "Candidate Name", "Email", "Job Title", "Subject",
    "Eligible", "Matched Skills", "Missing Skills", "Preferred Skills Matched",
    "Skill Match Ratio", "Experience Found (yrs)", "Experience OK",
    "Education OK", "Rejection Reasons", "Email Sent", "CV File Path",
]


# =====================================================================
# 2. CV TEXT EXTRACTION
# =====================================================================

def extract_text_from_pdf(filepath: str) -> str:
    text_chunks = []
    try:
        reader = PdfReader(filepath)
        for page in reader.pages:
            text_chunks.append(page.extract_text() or "")
    except Exception as e:
        print(f"[cv_parser] Failed to read PDF '{filepath}': {e}")
    return "\n".join(text_chunks)


def extract_text_from_docx(filepath: str) -> str:
    text_chunks = []
    try:
        document = docx.Document(filepath)
        for para in document.paragraphs:
            text_chunks.append(para.text)
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    text_chunks.append(cell.text)
    except Exception as e:
        print(f"[cv_parser] Failed to read DOCX '{filepath}': {e}")
    return "\n".join(text_chunks)


def extract_cv_text(filepath: str) -> str:
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".pdf":
        return extract_text_from_pdf(filepath)
    elif ext in (".docx", ".doc"):
        # Note: legacy binary .doc is NOT supported by python-docx.
        return extract_text_from_docx(filepath)
    else:
        print(f"[cv_parser] Unsupported CV file type: {ext}")
        return ""


# =====================================================================
# 3. EVALUATION LOGIC
# =====================================================================

def _normalize(text: str) -> str:
    return re.sub(r"\s+", " ", text).lower()


def find_matched_and_missing_skills(cv_text: str, skills):
    text = _normalize(cv_text)
    matched, missing = [], []
    for skill in skills:
        pattern = r"\b" + re.escape(skill.lower()) + r"\b"
        (matched if re.search(pattern, text) else missing).append(skill)
    return matched, missing


def extract_experience_years(cv_text: str) -> float:
    """Best-effort regex for phrases like '5 years of experience'."""
    text = _normalize(cv_text)
    patterns = [
        r"(\d+(?:\.\d+)?)\+?\s*(?:years|yrs|year)\s+(?:of\s+)?experience",
        r"experience\s*[:\-]?\s*(\d+(?:\.\d+)?)\+?\s*(?:years|yrs|year)",
    ]
    found = []
    for pattern in patterns:
        for match in re.finditer(pattern, text):
            try:
                found.append(float(match.group(1)))
            except (ValueError, IndexError):
                continue
    return max(found) if found else 0.0


def check_education(cv_text: str, education_keywords) -> bool:
    text = _normalize(cv_text)
    return any(kw.lower() in text for kw in education_keywords)


def evaluate_cv(cv_text: str, requirements: dict) -> dict:
    required_skills = requirements["required_skills"]
    preferred_skills = requirements.get("preferred_skills", [])
    min_years = requirements["min_experience_years"]
    education_keywords = requirements["required_education_keywords"]
    min_ratio = requirements.get("min_skill_match_ratio", 0.7)

    matched, missing = find_matched_and_missing_skills(cv_text, required_skills)
    preferred_matched, _ = find_matched_and_missing_skills(cv_text, preferred_skills)

    skill_ratio = len(matched) / len(required_skills) if required_skills else 1.0
    experience_years = extract_experience_years(cv_text)
    experience_ok = experience_years >= min_years
    education_ok = check_education(cv_text, education_keywords)

    reasons = []
    if skill_ratio < min_ratio:
        reasons.append(
            f"Insufficient required skills match ({len(matched)}/{len(required_skills)} found, "
            f"needed at least {int(min_ratio * 100)}%). Missing: {', '.join(missing) if missing else 'N/A'}."
        )
    if not experience_ok:
        reasons.append(
            f"Experience requirement not met (needed {min_years}+ years, "
            f"found approximately {experience_years} years, or experience section unclear)."
        )
    if not education_ok:
        reasons.append(
            "Required educational qualification not clearly found in CV "
            f"(expected a Bachelor's degree in a Computer Science-related field, e.g.: "
            f"{', '.join(education_keywords)})."
        )

    eligible = len(reasons) == 0
    return {
        "eligible": eligible,
        "matched_skills": matched,
        "missing_skills": missing,
        "preferred_matched": preferred_matched,
        "experience_years_found": experience_years,
        "experience_ok": experience_ok,
        "education_ok": education_ok,
        "skill_match_ratio": round(skill_ratio, 2),
        "reasons": reasons,
        "summary": "Candidate meets all core requirements." if eligible
                   else "Candidate does not meet one or more core requirements.",
    }


# =====================================================================
# 4. EMAIL TEMPLATES
# =====================================================================

def interview_invitation(candidate_name: str, evaluation: dict):
    job_title = JOB_REQUIREMENTS["job_title"]
    subject = f"Interview Invitation - {job_title} Position"
    matched = ", ".join(evaluation["matched_skills"]) or "your listed skills"
    body = f"""Dear {candidate_name},

Thank you for applying for the {job_title} position.

We reviewed your CV and are pleased to inform you that your profile matches
our requirements for this role, particularly in: {matched}.

We would like to invite you for an interview. Details:

  Position   : {job_title}
  Mode       : {INTERVIEW_MODE}
  Duration   : Approximately 30-45 minutes

Our team will follow up shortly with the exact date/time slot. If you have
any scheduling constraints, please reply to this email or contact us at
{SMTP_USER}.

We look forward to speaking with you.
{HR_SIGNATURE}"""
    return subject, body


def rejection_email(candidate_name: str, evaluation: dict):
    job_title = JOB_REQUIREMENTS["job_title"]
    subject = f"Application Update - {job_title} Position"
    reasons_text = "\n".join(f"  - {reason}" for reason in evaluation["reasons"])
    body = f"""Dear {candidate_name},

Thank you for your interest in the {job_title} position and for taking the
time to apply.

After careful review of your CV, we are unable to move forward with your
application at this time. The main gaps identified against the role's
requirements were:

{reasons_text}

We encourage you to apply again in the future as your experience and skills
develop further, or for other openings that may be a closer match.

Thank you again for considering us, and we wish you the best in your job
search.
{HR_SIGNATURE}"""
    return subject, body


def build_response(candidate_name: str, evaluation: dict):
    if evaluation["eligible"]:
        return interview_invitation(candidate_name, evaluation)
    return rejection_email(candidate_name, evaluation)


# =====================================================================
# 5. EMAIL CLIENT (IMAP fetch + SMTP send)
# =====================================================================

def load_processed_uids() -> set:
    if not os.path.exists(PROCESSED_LOG):
        return set()
    with open(PROCESSED_LOG, "r") as f:
        return set(line.strip() for line in f if line.strip())


def mark_uid_processed(uid: str):
    with open(PROCESSED_LOG, "a") as f:
        f.write(f"{uid}\n")


def _decode_mime_words(s: str) -> str:
    result = ""
    for part, encoding in decode_header(s):
        if isinstance(part, bytes):
            result += part.decode(encoding or "utf-8", errors="ignore")
        else:
            result += part
    return result


def _connect_imap():
    """Open and log in to the IMAP connection. Raises on failure."""
    print(f"[main] Connecting to {IMAP_HOST}:{IMAP_PORT} as {IMAP_USER} ...")
    imap = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=IMAP_TIMEOUT)
    print("[main] Connected. Logging in...")
    imap.login(IMAP_USER, IMAP_PASSWORD)
    print(f"[main] Login successful. Selecting folder '{IMAP_FOLDER}'...")
    status, _ = imap.select(IMAP_FOLDER)
    if status != "OK":
        imap.logout()
        raise RuntimeError(
            f"Could not select folder/label '{IMAP_FOLDER}'. "
            f"Check IMAP_FOLDER matches an existing Gmail label exactly "
            f"(labels with spaces/slashes may need quoting)."
        )
    return imap


def fetch_cv_emails():
    """Fetch UNSEEN emails (within LOOKBACK_DAYS) with a supported CV
    attachment, from IMAP_FOLDER only. Returns a list of dicts.
    Retries transient failures up to MAX_RETRIES times."""
    last_error = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            return _fetch_cv_emails_once()
        except (imaplib.IMAP4.error, socket.timeout, ConnectionError, OSError) as e:
            last_error = e
            print(f"[main] Transient IMAP error on attempt {attempt}/{MAX_RETRIES}: {e}")
            if attempt < MAX_RETRIES:
                print(f"[main] Retrying in {RETRY_BACKOFF_SECONDS}s...")
                time.sleep(RETRY_BACKOFF_SECONDS)
    print(f"[main] Giving up after {MAX_RETRIES} attempts. Last error: {last_error}")
    return []


def _fetch_cv_emails_once():
    results = []
    processed_uids = load_processed_uids()

    imap = _connect_imap()
    try:
        search_criteria = ["UNSEEN"]
        if LOOKBACK_DAYS > 0:
            since_date = (datetime.now() - timedelta(days=LOOKBACK_DAYS)).strftime("%d-%b-%Y")
            search_criteria += ["SINCE", since_date]
            print(f"[main] Searching for UNSEEN messages since {since_date} in '{IMAP_FOLDER}'...")
        else:
            print(f"[main] Searching for all UNSEEN messages in '{IMAP_FOLDER}'...")

        status, message_numbers = imap.search(None, *search_criteria)
        if status != "OK":
            print(f"[main] IMAP search failed with status: {status}")
            return results

        msg_nums = message_numbers[0].split()
        if len(msg_nums) > MAX_MESSAGES_PER_RUN:
            print(
                f"[main] WARNING: {len(msg_nums)} unseen messages found, "
                f"capping this run at MAX_MESSAGES_PER_RUN={MAX_MESSAGES_PER_RUN}. "
                f"Remaining will be picked up on the next run."
            )
        msg_nums = msg_nums[:MAX_MESSAGES_PER_RUN]
        print(f"[main] Will process {len(msg_nums)} message(s) this run.")

        for i, num in enumerate(msg_nums, start=1):
            print(f"[main] Fetching message {i}/{len(msg_nums)} (id={num.decode(errors='ignore')})...")
            status, data = imap.fetch(num, "(RFC822 UID)")
            if status != "OK" or not data or data[0] is None:
                print(f"[main] -> Could not fetch message {num}. Skipping.")
                continue

            uid_line = data[0][0].decode(errors="ignore")
            if "UID" in uid_line:
                try:
                    uid = uid_line.split("UID")[1].strip().split()[0].strip("()")
                except Exception:
                    uid = num.decode()
            else:
                uid = num.decode()

            if uid in processed_uids:
                continue

            msg = email.message_from_bytes(data[0][1])
            subject = _decode_mime_words(msg.get("Subject", "(No Subject)"))
            sender_name, sender_email = parseaddr(msg.get("From", ""))
            sender_name = _decode_mime_words(sender_name) if sender_name else sender_email

            attachment_path = None
            for part in msg.walk():
                if part.get_content_maintype() == "multipart":
                    continue
                filename = part.get_filename()
                if not filename:
                    continue
                filename = _decode_mime_words(filename)
                ext = os.path.splitext(filename)[1].lower()
                if ext in SUPPORTED_EXTENSIONS:
                    safe_name = f"{uid}_{filename}".replace(" ", "_")
                    save_path = os.path.join(ATTACHMENTS_DIR, safe_name)
                    with open(save_path, "wb") as f:
                        f.write(part.get_payload(decode=True))
                    attachment_path = save_path
                    break

            if attachment_path:
                results.append({
                    "uid": uid,
                    "sender_email": sender_email,
                    "sender_name": sender_name or sender_email,
                    "subject": subject,
                    "attachment_path": attachment_path,
                })
                print(f"[main] -> CV attachment saved: {attachment_path}")
            else:
                print("[main] -> No supported CV attachment found in this email. "
                      "Marking as processed so it isn't rescanned every run.")
                mark_uid_processed(uid)
    finally:
        try:
            imap.logout()
            print("[main] IMAP logout complete.")
        except Exception:
            pass

    return results


def send_email(to_email: str, subject: str, body: str) -> bool:
    try:
        msg = MIMEMultipart()
        msg["From"] = f"{SENDER_NAME} <{SMTP_USER}>"
        msg["To"] = to_email
        msg["Subject"] = subject
        msg.attach(MIMEText(body, "plain"))

        with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=30) as server:
            server.starttls()
            server.login(SMTP_USER, SMTP_PASSWORD)
            server.sendmail(SMTP_USER, to_email, msg.as_string())
        return True
    except Exception as e:
        print(f"[email_client] Failed to send email to {to_email}: {e}")
        return False


def mark_all_unseen_as_read():
    """One-time helper: mark every unseen message in IMAP_FOLDER as read,
    without processing them. Use this once before turning the bot on, if
    the folder already has a large backlog of old unseen mail."""
    imap = _connect_imap()
    try:
        status, message_numbers = imap.search(None, "UNSEEN")
        if status != "OK":
            print(f"[cleanup] Search failed: {status}")
            return
        msg_nums = message_numbers[0].split()
        print(f"[cleanup] Found {len(msg_nums)} unseen message(s) in '{IMAP_FOLDER}'.")
        if not msg_nums:
            return
        confirm = input(
            f"[cleanup] This will mark ALL {len(msg_nums)} unseen messages in "
            f"'{IMAP_FOLDER}' as read WITHOUT processing them. Continue? [y/N] "
        )
        if confirm.strip().lower() != "y":
            print("[cleanup] Cancelled.")
            return
        id_set = b",".join(msg_nums)
        imap.store(id_set, "+FLAGS", "\\Seen")
        print(f"[cleanup] Marked {len(msg_nums)} message(s) as read.")
    finally:
        imap.logout()


# =====================================================================
# 6. EXCEL LOGGING
# =====================================================================

def _init_workbook(filepath: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Candidates"
    ws.append(EXCEL_HEADERS)

    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    for col_idx in range(1, len(EXCEL_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    wb.save(filepath)


def log_candidate(candidate_name, sender_email, subject, evaluation, attachment_path, email_sent):
    if not os.path.exists(EXCEL_FILE):
        _init_workbook(EXCEL_FILE)

    wb = load_workbook(EXCEL_FILE)
    ws = wb["Candidates"]

    row = [
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        candidate_name,
        sender_email,
        JOB_REQUIREMENTS["job_title"],
        subject,
        "Yes" if evaluation["eligible"] else "No",
        ", ".join(evaluation["matched_skills"]),
        ", ".join(evaluation["missing_skills"]),
        ", ".join(evaluation["preferred_matched"]),
        evaluation["skill_match_ratio"],
        evaluation["experience_years_found"],
        "Yes" if evaluation["experience_ok"] else "No",
        "Yes" if evaluation["education_ok"] else "No",
        " | ".join(evaluation["reasons"]),
        "Yes" if email_sent else "No",
        attachment_path,
    ]
    ws.append(row)

    for col_idx, header in enumerate(EXCEL_HEADERS, start=1):
        col_letter = get_column_letter(col_idx)
        current_width = ws.column_dimensions[col_letter].width or 10
        content_len = len(str(row[col_idx - 1])) if row[col_idx - 1] is not None else 0
        ws.column_dimensions[col_letter].width = min(max(current_width, content_len + 2, len(header) + 2), 50)

    wb.save(EXCEL_FILE)


# =====================================================================
# 7. MAIN ORCHESTRATION
# =====================================================================

def process_once() -> int:
    print("[main] Checking inbox for new CV submissions...")
    try:
        candidates = fetch_cv_emails()
    except Exception as e:
        print(f"[main] ERROR while fetching emails: {e}")
        return 0

    if not candidates:
        print("[main] No new CV emails found.")
        return 0

    for candidate in candidates:
        uid = candidate["uid"]
        sender_email = candidate["sender_email"]
        sender_name = candidate["sender_name"]
        subject = candidate["subject"]
        attachment_path = candidate["attachment_path"]

        print(f"[main] Processing CV from {sender_email} ({attachment_path})")

        cv_text = extract_cv_text(attachment_path)
        if not cv_text.strip():
            print(f"[main] WARNING: Could not extract text from {attachment_path}. Skipping (manual review needed).")
            mark_uid_processed(uid)
            continue

        result = evaluate_cv(cv_text, JOB_REQUIREMENTS)
        print(f"[main] Evaluation for {sender_email}: eligible={result['eligible']} reasons={result['reasons']}")

        subj, body = build_response(sender_name, result)
        email_sent = send_email(sender_email, subj, body)

        log_candidate(sender_name, sender_email, subject, result, attachment_path, email_sent)
        mark_uid_processed(uid)

        print(f"[main] Done with {sender_email}. Email sent: {email_sent}. Logged to {EXCEL_FILE}")

    return len(candidates)


def main():
    parser = argparse.ArgumentParser(description="CV Screening & Email Automation Agent")
    parser.add_argument("--loop", type=int, default=0,
                         help="If set, keep running and poll the inbox every N seconds.")
    parser.add_argument("--mark-all-read", action="store_true",
                         help="One-time cleanup: mark all unseen messages in IMAP_FOLDER "
                              "as read WITHOUT processing them, then exit.")
    args = parser.parse_args()

    if args.mark_all_read:
        mark_all_unseen_as_read()
        return

    if args.loop and args.loop > 0:
        print(f"[main] Polling every {args.loop} seconds. Press Ctrl+C to stop.")
        try:
            while True:
                process_once()
                time.sleep(args.loop)
        except KeyboardInterrupt:
            print("\n[main] Stopped by user.")
            sys.exit(0)
    else:
        process_once()


if __name__ == "__main__":
    main()