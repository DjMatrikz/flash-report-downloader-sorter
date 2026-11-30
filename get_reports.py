"""Step 1: save report attachments from Outlook (classic) to a folder on this computer."""
import re
import sys
from datetime import date, datetime
from pathlib import Path

import win32com.client

# ---------------- SETTINGS: fill these in ----------------
MAILBOX = "INSERT HERE"          # your mailbox name as Outlook shows it, e.g. "name@company.com"
FOLDERS = ["INSERT HERE"]        # Outlook folder(s) with the reports, e.g. ["Reports", "Inbox/Daily"]
LAST_SAVED = date(2026, 1, 1)    # only reports AFTER this date are saved: date(year, month, day)
SAVE_TO = Path.home() / "Downloads" / "FlashReports"
FILE_TYPES = (".pdf", ".xls")
# ---------------------------------------------------------


def find_folder(mailbox, path):
    """Follow a path such as "Inbox/Daily", ignoring capitals and stray spaces."""
    folder = mailbox
    for part in path.split("/"):
        children = {child.Name.strip().lower(): child for child in folder.Folders}
        if part.strip().lower() not in children:
            names = [child.Name for child in folder.Folders]
            sys.exit(f"Folder '{part}' not found. Folders available here: {names}")
        folder = children[part.strip().lower()]
    return folder


if MAILBOX == "INSERT HERE" or "INSERT HERE" in FOLDERS:
    sys.exit("Fill in MAILBOX and FOLDERS at the top of this file first.")

outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
mailboxes = {box.Name.strip().lower(): box for box in outlook.Folders}
if MAILBOX.strip().lower() not in mailboxes:
    sys.exit(f"Mailbox not found. Mailboxes available: {[box.Name for box in outlook.Folders]}")
mailbox = mailboxes[MAILBOX.strip().lower()]

SAVE_TO.mkdir(parents=True, exist_ok=True)
saved = 0
for path in FOLDERS:
    emails = find_folder(mailbox, path).Items
    emails.Sort("[ReceivedTime]", True)         # newest first
    for mail in emails:
        if mail.Class != 43:                    # skip anything that isn't an email
            continue
        if mail.ReceivedTime.date() <= LAST_SAVED:
            break                               # everything after this is older
        stamp = mail.ReceivedTime.strftime("%Y-%m-%d_%H%M%S")
        for file in mail.Attachments:
            name = file.FileName
            if not name.lower().endswith(FILE_TYPES):
                continue
            found = re.search(r"\d{1,2} [A-Za-z]{3} \d{4}", name)
            if found and datetime.strptime(found[0], "%d %b %Y").date() <= LAST_SAVED:
                continue                        # older than the cutoff
            file.SaveAsFile(str(SAVE_TO / f"{stamp}__{name}"))
            saved += 1
            print("Saved", name)

print(saved, "files saved to", SAVE_TO)
