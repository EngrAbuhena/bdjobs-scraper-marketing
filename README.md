# BDJobs Marketing & Sales Scraper

A Python script that searches BDJobs for marketing, sales, and business-development jobs and keeps a local Excel application tracker. The current script is **v11.0.0**.

## Features

- Choose one or several locations from a numbered menu, or search all of Bangladesh. Non-interactive runs use Dhaka by default.
- Search full-time roles for marketing, sales, business development, B2B sales, and corporate sales.
- Exclude titles containing **Digital Marketing** or **Merchandising**, and company names containing **Real Estate**, **Properties**, **Travels**, or **Insurance** (case-insensitive substring matching).
- For new listings, keep known salaries strictly above BDT 16,000, and explicitly negotiable salaries. If only a maximum is available, that maximum is used; undisclosed salaries without "Negotiable" are excluded. Unknown deadlines are allowed; known deadlines must meet the minimum-days-remaining setting.
- Keep an Excel tracker with live status-based row colors, clickable links, deadline/follow-up highlights, and a formula-based Summary.
- Remove past-deadline jobs on a run, except those marked **Applied**. Rows with today's deadline or an unknown deadline remain.
- On the next run, remove **Not a Fit** rows and suppress the individual listing ID/URL for one calendar month. Other listings—even with the same title and company—are not suppressed by this rule. After one month, the original listing may return if it still matches the filters.
- A colored terminal interface shows a startup banner, section headers, a numbered location menu, status-colored log messages, detail-fetch progress, and a final summary box with a wrapped tip line. Colors are disabled automatically for non-interactive runs, `TERM=dumb`, or when `NO_COLOR` is set.

> **Back up an existing tracker before your first v11.0.0 run.** Title and company exclusions also remove matching existing tracker rows, including Applied rows. Not a Fit rows and expired non-Applied rows are removed on the next run. These removals discard their notes and dates.

## Requirements

- Python 3.10 or newer
- Internet access for JobSpy and the BDJobs details API
- Microsoft Excel (recommended for the workbook formulas, dropdowns, and conditional formatting)

## Setup

Clone this repository and enter its folder:

```bash
git clone https://github.com/EngrAbuhena/bdjobs-scraper-marketing.git
cd bdjobs-scraper-marketing
```

Create and activate a virtual environment:

**Windows PowerShell**

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

**macOS / Linux**

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

Run the script from a terminal:

```bash
python bdjobs_scraper_v11_0_0.py
```

Choose a location by number, e.g. `1`, choose multiple with `1,2`, or select **ALL**. Press Enter to use Dhaka. You can also type a location; names are validated when the installed JobSpy version exposes its BDJobs location list. Edit the `LOCATION_MENU` and `DEFAULT_LOCATIONS` settings near the end of the script to change the choices and non-interactive default.

### Terminal design

The script now displays a styled terminal interface when run interactively:

- A boxed banner with the version and title.
- Magenta section headers (`▶ ...`) with dim dividers.
- Numbered location menu with cyan option numbers and a green prompt.
- Colored log levels — INFO (cyan), WARNING (yellow), ERROR (red).
- Detail-fetch progress messages (`Checked details X/Y`).
- A green summary box at the end with a wrapped tip line that fits inside the border.

Colors are automatically disabled when output is not a terminal (e.g. redirected to a file), when `TERM=dumb`, or when `NO_COLOR` is set. A standalone `show_terminal_design.py` demo is included to preview the interface without needing the scraper dependencies.

## Your Excel workflow

The script writes these files **beside the script**, regardless of the current working directory:

- `bdjobs_job_tracker.xlsx` — persistent master workbook. If upgrading, put your existing tracker beside the script before running it.
- `bdjobs_new_jobs_<DD_Month_YYYY>.xlsx` — a snapshot of new jobs from that run. A later run on the same date replaces that day's snapshot.

Open the master workbook and edit **only its Tracker sheet** for persistent updates. Set Status with the dropdown, enter Applied Date, Follow-up Date, and Notes, then save and close the workbook before running the script again. Applied Date cells use the `DD-MM-YYYY` display format; Excel's date-entry interpretation depends on your regional settings.

| Sheet | Purpose |
| --- | --- |
| Summary | Status and deadline counts, action/follow-up counts, run information, and the color legend. Its metrics are Excel formulas based on Tracker and recalculate in Excel. |
| Tracker | **Your input sheet** and the persistent master job list. |
| New Today | Listings added in the latest run. |
| Action Queue | New, Needs Review, To Apply, and due Review Later jobs. |
| Due Follow-ups | Review Later jobs with a due or blank follow-up date. |
| Excluded Job Keys (hidden) | Individual Not a Fit listing keys and their suppression expiry dates. Keep this sheet to retain the one-month suppression history. |

New Today, Action Queue and Due Follow-ups are snapshots rebuilt when the script runs; changes made there are not written back to Tracker. Summary totals and row colors are formula/conditional-formatting based, but other workbook viewers may not calculate them until the file is opened in an Excel-compatible application. The Summary's date-based formulas use Excel's local `TODAY()`; script cleanup uses the Bangladesh date. Summary formulas cover at least 10,000 tracker rows and expand when the workbook is regenerated for a larger tracker.

### How Not a Fit works

When the script next runs, it removes a Not a Fit row and stores only its listing key and the date one calendar month later in the hidden sheet. The block starts on that run, not the date you selected the status, and expires on the same day of the following month (or its last day if needed). After expiry, it can be scraped again. If a row lacks a usable listing URL, it cannot be reliably suppressed. Old permanent keys from an earlier v10 workbook are migrated to a one-month period beginning on the first run of this version. Jobs already removed by an earlier version cannot be recovered from the tracker.

The blocklist stays in `bdjobs_job_tracker.xlsx`; moving the script without this workbook loses the history. Older script versions may not preserve the hidden sheet. **Do not publish your tracker:** it may contain application notes and personal data. `.gitignore` excludes Excel workbooks, but it cannot untrack files that were already committed.

## Configuration

Edit the settings block at the bottom of `bdjobs_scraper_v11_0_0.py` to change search terms, locations, job type, salary threshold, result count, and deadline handling. The additional title/company exclusions are in `_excluded_listing`. Defaults preserve the requested search and salary settings.

The script uses JobSpy and a BDJobs details endpoint. Site changes, rate limits, missing fields, or network failures can affect results. Review listings and confirm their details before applying; use the service responsibly and follow its applicable terms.

## Tests

Run the included offline tests (after installing requirements):

```bash
python -m unittest discover -s tests -v
```

Tests use mocked scraping and do not contact BDJobs. They verify the listing filters, one-month suppression, workbook layout, and tracker behavior; they do not visually evaluate Excel's formula rendering.

## Privacy and licensing

Generated Excel files and virtual environments are ignored by Git. Review files before uploading, especially if you have previously tracked a workbook. No project license has been selected; add one only if you intend to grant others permission to use the code.
