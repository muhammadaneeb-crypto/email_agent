"""
list_imap_folders.py
=====================
Quick standalone helper: connects to your mailbox and prints every
folder/label name IMAP can see, exactly as it must be spelled in
IMAP_FOLDER in cv_email_agent.py / your .env file.

RUN
---
python list_imap_folders.py
"""

import os
import imaplib
from dotenv import load_dotenv

load_dotenv()

IMAP_HOST = os.getenv("IMAP_HOST", "imap.gmail.com")
IMAP_PORT = int(os.getenv("IMAP_PORT", "993"))
IMAP_USER = os.getenv("IMAP_USER", "your_hr_inbox@gmail.com")
IMAP_PASSWORD = os.getenv("IMAP_PASSWORD", "your_app_password")

print(f"Connecting to {IMAP_HOST}:{IMAP_PORT} as {IMAP_USER} ...")
imap = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=30)
imap.login(IMAP_USER, IMAP_PASSWORD)
print("Logged in. Listing folders/labels visible over IMAP:\n")

status, folders = imap.list()
if status != "OK":
    print(f"LIST command failed: {status}")
else:
    for raw in folders:
        line = raw.decode(errors="ignore")
        print(line)

imap.logout()
print("\nDone. Use the exact name shown in quotes above (after the last set "
      "of parentheses) as IMAP_FOLDER in your .env file.")