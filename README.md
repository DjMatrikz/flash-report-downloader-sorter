# Flash Report Downloader and Sorter

Saves report attachments from Outlook to your computer, then renames them and files them by month and day.

```
Outlook folder -> get_reports.py -> Downloads\FlashReports -> sort_reports.py -> Documents\Flash Reports
```

Result:

```
Documents\Flash Reports\
  November\
    11.25.2026\
      Report Name - 11.25.26.pdf
```

Neither script deletes, moves or sends email. The sorter copies files, so your downloads stay where they are.

## What you need

- Windows
- **Classic** Outlook, signed in to your work account (the new Outlook will not work)
- Python 3, from https://www.python.org/downloads/
- Permission to run scripts on your work computer (check with IT if unsure)

Report filenames must **end with the report date** like this: `Report Name 25 Nov 2026.pdf`. The date format is day, three-letter English month, year.

## One-time setup

1. Open PowerShell normally, **not** as administrator, and install the Outlook library:

   ```powershell
   py -m pip install pywin32
   ```

2. Put `get_reports.py` and `sort_reports.py` in your Downloads folder.

3. Open each file in Notepad (right-click, then Edit) and fill in the settings at the top.

### Settings in `get_reports.py`

| Setting | What to enter | Example |
|---|---|---|
| `MAILBOX` | Your mailbox name, as shown at the top of your Outlook folder list | `"name@company.com"` |
| `FOLDERS` | Folder or folders holding the reports. Use `/` for a folder inside another | `["Reports", "Inbox/Daily"]` |
| `LAST_SAVED` | Only reports after this date are downloaded | `date(2026, 8, 25)` |
| `FILE_TYPES` | Attachment types to save | `(".pdf", ".xls")` |

### Settings in `sort_reports.py`

Replace the `INSERT HERE` lines in `NAMES` with one line per report. The left side is how the incoming filename **starts**. The right side is the name you want.

```python
NAMES = {
    "daily summary": "Daily Summary",
    "vehicles per hour": "Vehicles per Hour",
}
```

Capital letters don't matter on the left. The number of different names on the right is how many reports the summary expects each day.

## Running it

Keep classic Outlook open and finished syncing.

1. Download the reports:

   ```powershell
   py "$HOME\Downloads\get_reports.py"
   ```

2. Preview the sorting (`PREVIEW = True`):

   ```powershell
   py "$HOME\Downloads\sort_reports.py"
   ```

3. Check the summary that opens in your browser.
4. Change `PREVIEW = True` to `PREVIEW = False`, save, and run step 2 again.

## Reading the summary

| Section | Meaning |
|---|---|
| Files sorted | New files copied (or that would be copied, in preview) |
| Already there or duplicate | Skipped because that report and date is already covered |
| Months hit | New files per month |
| Days with missing reports | Days with fewer reports than listed in `NAMES`. A day with no reports at all is **not** listed |
| Not recognized | Files that match no line in `NAMES` or have no date at the end. Some may be reports you don't want |

## Good to know

- The folder date comes from the date in the filename, not the day the email arrived.
- Existing sorted files are never overwritten. If a corrected report arrives later, delete the old sorted copy, then run again.
- Two reports with the same name and date count as duplicates. The one from the newest email is kept.
- Month folders have no year. January 2026 and January 2027 share a `January` folder, with separate day folders.
- Move `LAST_SAVED` forward over time to keep downloads quick, but keep it earlier than any day still missing reports.

## Troubleshooting

| Problem | Fix |
|---|---|
| `Server execution failed` | Close PowerShell and reopen it **without** "Run as administrator" |
| `Mailbox not found` or `Folder not found` | Copy a name from the list shown in the message |
| `0 files saved` | Let Outlook finish syncing, then check `FOLDERS` and `LAST_SAVED` |
| `No module named win32com` | Run the install command in the setup section |
| `py` is not recognized | Install Python, then open a new PowerShell window |

## Sharing

Share only the two scripts and this file. Downloaded reports and the summary page can contain company information and people's names.
