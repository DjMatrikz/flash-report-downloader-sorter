"""Step 2: copy downloaded reports into Month / Day folders with clean names."""
import html
import os
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

# ---------------- SETTINGS: fill these in ----------------
SOURCE = Path.home() / "Downloads" / "FlashReports"     # same as SAVE_TO in get_reports.py
DEST = Path.home() / "Documents" / "Flash Reports"      # where the sorted folders go
SUMMARY = Path.home() / "Downloads" / "sort_summary.html"
PREVIEW = True      # True = only show the plan. Set to False to copy the files.

# One line per report:  "how the incoming filename starts": "the name you want",
NAMES = {
    "INSERT HERE": "INSERT HERE",
    "INSERT HERE 2": "INSERT HERE",
}
# ---------------------------------------------------------


def plan(filename):
    """Return (report date, new path), or None if the name isn't recognized."""
    original = filename.split("__", 1)[-1]      # drop the email timestamp
    date_part = re.search(r"(\d{1,2} [A-Za-z]{3} \d{4})\.([A-Za-z]+)$", original)
    # longest match first, so a short entry can't steal a longer report's files
    starts = sorted(NAMES, key=len, reverse=True)
    start = next((s for s in starts if original.lower().startswith(s.lower())), None)
    if not date_part or not start:
        return None
    date = datetime.strptime(date_part[1], "%d %b %Y")
    new_name = f"{NAMES[start]} - {date:%m.%d.%y}.{date_part[2].lower()}"
    return date, DEST / f"{date:%B}" / f"{date:%m.%d.%Y}" / new_name


def write_summary(sorted_dates, days, already, unknown):
    months = {}                                 # (year, month) -> number of files
    for date in sorted_dates:
        key = (date.year, date.month)
        months[key] = months.get(key, 0) + 1

    expected = len(set(NAMES.values()))
    rows = "".join(
        f"<tr><td>{datetime(y, m, 1):%B %Y}</td><td>{count}</td></tr>"
        for (y, m), count in sorted(months.items())
    )
    short = "".join(
        f"<li>{day:%m.%d.%Y}: {len(files)} of {expected}</li>"
        for day, files in sorted(days.items()) if len(files) < expected
    )
    missed = "".join(f"<li>{html.escape(name)}</li>" for name in unknown)
    verb = "would be sorted (preview)" if PREVIEW else "sorted"

    SUMMARY.parent.mkdir(parents=True, exist_ok=True)
    SUMMARY.write_text(f"""<!doctype html>
<meta charset="utf-8">
<title>Report sorting summary</title>
<style>
  body {{ font-family: Segoe UI, sans-serif; max-width: 700px; margin: 40px auto; }}
  td, th {{ border: 1px solid #ccc; padding: 6px 16px; text-align: left; }}
  table {{ border-collapse: collapse; }}
</style>
<h1>{len(sorted_dates)} files {verb}</h1>
<p>Already there or duplicate: {already}. Not recognized: {len(unknown)}.</p>
<h2>Months hit</h2>
<table><tr><th>Month</th><th>Files</th></tr>{rows}</table>
<h2>Days with missing reports</h2>
<ul>{short or "<li>None</li>"}</ul>
<h2>Not recognized</h2>
<ul>{missed or "<li>None</li>"}</ul>
""", encoding="utf-8")


if any("INSERT HERE" in text for pair in NAMES.items() for text in pair):
    sys.exit("Fill in NAMES at the top of this file first.")
if not SOURCE.is_dir():
    sys.exit(f"{SOURCE} does not exist. Run get_reports.py first.")

planned = set()
sorted_dates, unknown, days, already = [], [], {}, 0
for file in sorted(SOURCE.iterdir(), reverse=True):     # newest email first
    result = plan(file.name)
    if result is None:
        unknown.append(file.name)
        print("SKIPPED, not recognized:", file.name)
        continue
    date, target = result
    days.setdefault(date, set()).add(target.stem)
    if target.exists() or target in planned:
        already += 1
        continue
    planned.add(target)
    sorted_dates.append(date)
    print(file.name, "->", target.relative_to(DEST))
    if not PREVIEW:
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(file, target)              # copy, so the original stays

write_summary(sorted_dates, days, already, unknown)
print("Summary:", SUMMARY)
os.startfile(SUMMARY)                           # opens it in your browser
