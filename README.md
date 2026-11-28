# BDJobs Marketing & Sales Scraper

A Python script that searches BDJobs for marketing, sales, and business-development jobs and keeps a local Excel application tracker. The current modular release is **v12.0.0**, built from the uploaded v11.0.0. The original v10 and uploaded v11.0.0 scripts are included unchanged as references.

## Features

- Choose one or several locations from a numbered menu, or search all of Bangladesh. Non-interactive runs use Dhaka by default.
- Search full-time roles for marketing, sales, business development, B2B sales, and corporate sales.
- Exclude titles containing **Digital Marketing** or **Merchandising**, and company names containing **Real Estate**, **Properties**, **Travels**, or **Insurance** (case-insensitive substring matching).
- For new listings, keep known salaries strictly above BDT 16,000, and explicitly negotiable salaries. If only a maximum is available, that maximum is used; undisclosed salaries without "Negotiable" are excluded. Unknown deadlines are allowed; known deadlines must meet the minimum-days-remaining setting.
- Keep an Excel tracker with live status-based row colors, clickable links, deadline/follow-up highlights, and a formula-based Summary.
- Remove past-deadline jobs on a run, except those marked **Applied**. Rows with today's deadline or an unknown deadline remain.
- On the next run, remove **Not a Fit** rows and suppress the individual listing ID/URL for one calendar month. Other listings—even with the same title and company—are not suppressed by this rule. After one month, the original listing may return if it still matches the filters.

> **Back up an existing tracker before your first v12.0.0 run.** Title and company exclusions also remove matching existing tracker rows, including Applied rows. Not a Fit rows and expired non-Applied rows are removed on the next run. These removals discard their notes and dates.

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
python bdjobs_scraper_v12_0_0.py
```

Choose a location by number, e.g. `1`, choose multiple with `1,2`, or select **ALL**. Press Enter to use Dhaka. You can also type a location; names are validated when the installed JobSpy version exposes its BDJobs location list. Edit `bdjobs_scraper/config.py` to change the defaults, or provide locations using the CLI.

## Your Excel workflow

The modular script writes these files in the **project root**, regardless of the current working directory:

- `bdjobs_job_tracker.xlsx` — persistent master workbook. If upgrading, put your existing tracker in the project root before running it.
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

## Command line and configuration

```bash
# Use the numbered menu
python bdjobs_scraper_v12_0_0.py

# Non-interactive; multiple locations; strict salary threshold > BDT 20,000
python bdjobs_scraper_v12_0_0.py --locations Dhaka,Rangpur --min-salary 20000

# Nationwide dry run: contacts BDJobs but does not write or modify workbooks
python bdjobs_scraper_v12_0_0.py --locations ALL --dry-run

# More logs; optional JSON formatting for this application's log entries
python bdjobs_scraper_v12_0_0.py --locations Dhaka --debug --json-logs

python bdjobs_scraper_v12_0_0.py --help
```

The default configuration is the frozen `Config` dataclass in `bdjobs_scraper/config.py`. Search terms, locations, salary, result count, and deadline settings can be changed there; `--locations` and `--min-salary` override settings for one run. Title/company exclusions are in `bdjobs_scraper/core.py`. The v10 and uploaded v11.0.0 files are standalone references and use their original configuration; run the v12 entry point above to use v12.0.0. The v12 entry point is a small launcher and **requires the adjacent `bdjobs_scraper/` folder**; keep the project files together. You can also use `python -m bdjobs_scraper`.

The original v11.0.0 terminal banner, colored log levels, numbered menu, details progress, and run summary are retained. Color is disabled in non-interactive output, with `NO_COLOR` set, or when `TERM=dumb`.

The optional JSON log format applies to this application's logging; JobSpy and other dependencies can emit their own differently formatted output. A dry run can make network requests, but never writes, replaces, or cleans up either workbook.

### Project structure

```text
bdjobs_scraper/
  config.py       Immutable configuration defaults
  models.py       Tracker schema, status enum, and colors
  core.py         Job filters and identity rules
  scraper.py      JobSpy searches and BDJobs details requests
  tracker.py      Tracker merge, cleanup, and suppression history
  excel.py        Workbook generation and formatting
  cli.py          CLI, location menu, and run orchestration
  ui.py           v11-style terminal colors, banner, and summary
  __main__.py     python -m bdjobs_scraper entry point
tests/            Offline regression tests
bdjobs_scraper_v12_0_0.py  v12 launcher (requires bdjobs_scraper/)
bdjobs_scraper_v11_0_0.py  Original uploaded v11 standalone reference
bdjobs_scraper_v10.py      Original standalone reference
```

New scraped rows with invalid or missing HTTP(S) job URLs are skipped with a warning. Unparseable non-empty deadline fields are logged and treated as unknown according to the existing deadline setting.

Transient details-API connection failures and HTTP 429/500/502/503/504 responses are retried up to twice after the first request with backoff; requests remain sequential. API failures are logged, and missing details still use the existing salary/deadline rules. When every search raises an error, the run stops without writing workbooks; a partially failed search produces a warning. An empty result returned by JobSpy itself cannot always be distinguished from an upstream failure. JobSpy's BDJobs implementation paginates internally until `results_wanted` or the final page, so this project does not add a separate pagination loop.

The script uses JobSpy and a BDJobs details endpoint. Site changes, rate limits, missing fields, or network failures can affect results. Review listings and confirm their details before applying; use the service responsibly and follow its applicable terms.

## Tests and development

Install development tools, then run tests and checks:

```bash
python -m pip install -r requirements-dev.txt
python -m pytest -q
python -m ruff check bdjobs_scraper bdjobs_scraper_v12_0_0.py tests
python -m black --check bdjobs_scraper bdjobs_scraper_v12_0_0.py tests
```

Tests use mocked scraping and do not contact BDJobs. They cover the business rules, old tracker compatibility, a one-month suppression across multiple runs, dry-run safety, retries, workbook layout, and CLI behavior. Excel conditional-formatting rules and formulas are inspected programmatically; visual calculation in Excel is not tested. Regression tests compare the modular code with your exact uploaded v11.0.0 and include the v10 reference tests.

## Privacy and licensing

Generated Excel files and virtual environments are ignored by Git. Review files before uploading, especially if you have previously tracked a workbook. No project license has been selected; add one only if you intend to grant others permission to use the code.
