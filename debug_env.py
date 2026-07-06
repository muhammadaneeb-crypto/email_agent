"""
debug_env.py
============
Quick check: shows exactly what IMAP_FOLDER (and other config) your
script is actually loading, and from where. Run this from the SAME
folder and SAME terminal/venv you run cv_email_agent.py from.

RUN
---
python debug_env.py
"""

import os
from dotenv import load_dotenv, find_dotenv

dotenv_path = find_dotenv(usecwd=True)
print(f"Current working directory : {os.getcwd()}")
print(f".env file found at        : {dotenv_path or '(NOT FOUND)'}")

load_dotenv(dotenv_path)

folder = os.getenv("IMAP_FOLDER", "CVs")
print(f"IMAP_FOLDER value         : {folder!r}")
print(f"IMAP_USER value           : {os.getenv('IMAP_USER', '(not set)')!r}")

if dotenv_path:
    print("\n--- Raw lines in .env mentioning IMAP_FOLDER ---")
    with open(dotenv_path, "r", encoding="utf-8", errors="replace") as f:
        for i, line in enumerate(f, start=1):
            if "IMAP_FOLDER" in line:
                print(f"line {i}: {line!r}")