#!/usr/bin/env python3
"""BDJobs scraper v10 with a persistent Excel application tracker.

Features:
    * Interactive location menu at startup (pick one, several, or ALL Bangladesh).
    * Full-row status colors (live in Excel via conditional formatting), plus
      urgent/expired deadline and due follow-up highlighting.
    * Clickable Job URL links on every sheet.
    * A Summary dashboard sheet with counts, deadline stats, and a color legend.
    * Auto-cleanup: expired jobs (except Applied) and Not a Fit rows are
      removed from the tracker on the next run.
    * Summary metrics recalculate in Excel as Tracker data changes.
    * Excludes merchandising titles and specified company names.
    * Temporarily remembers individual Not a Fit listings for one calendar month.

Requirements (Python 3.10+):
    python -m pip install -U python-jobspy pandas openpyxl requests

Run:
    python bdjobs_scraper_v11_0_0.py

The permanent workbook is bdjobs_job_tracker.xlsx. Edit statuses, follow-up
dates, and notes on its Tracker sheet; these fields are preserved next run.
The first run can import v5 workbooks named bdjobs_jobs_*.xlsx from this script's
folder, so those postings are marked Needs Review instead of appearing as new.
"""

from __future__ import annotations

import logging
import os
import re
import sys
import textwrap
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any
from urllib.parse import urlparse
from zoneinfo import ZoneInfo

import pandas as pd
import requests

try:
    from jobspy import scrape_jobs
except ImportError as exc:
    raise SystemExit(
        "JobSpy is not installed. Activate your virtual environment, then run:\n"
        "  python -m pip install -U python-jobspy pandas openpyxl requests"
    ) from exc

try:
    # Used to validate typed-in location names against BDJobs' own district list.
    from jobspy.bdjobs.constant import locations as BDJOBS_KNOWN_LOCATIONS
except Exception:  # older jobspy builds may not expose the constants
    BDJOBS_KNOWN_LOCATIONS = {}

try:
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation
except ImportError as exc:
    raise SystemExit(
        "openpyxl is not installed. Activate your virtual environment, then run:\n"
        "  python -m pip install openpyxl"
    ) from exc


# ---------------------------------------------------------------------------
# Terminal styling: colored log levels, banner, menu, progress, and summary box.
# Colors switch off automatically for non-interactive runs or when NO_COLOR is set.
# ---------------------------------------------------------------------------
_COLOR_ENABLED = (
    sys.stdout.isatty()
    and os.environ.get("TERM", "") != "dumb"
    and "NO_COLOR" not in os.environ
)


class _C:
    RESET = "\033[0m"
    BOLD = "\033[1m"
    DIM = "\033[2m"
    RED = "\033[91m"
    GREEN = "\033[92m"
    YELLOW = "\033[93m"
    BLUE = "\033[94m"
    MAGENTA = "\033[95m"
    CYAN = "\033[96m"
    WHITE = "\033[97m"


_ANSI_RE = re.compile(r"\x1b\[[0-9;]*m")


def _style(text: str, *codes: str) -> str:
    if not _COLOR_ENABLED or not codes:
        return text
    return "".join(codes) + text + _C.RESET


def _visible_len(text: str) -> int:
    # Length of the string once ANSI escape codes are stripped, for box alignment.
    return len(_ANSI_RE.sub("", text))


def _box(lines: list[str], color: str = _C.CYAN, width: int = 58) -> None:
    """Draw a rounded box; stays aligned even when lines contain color codes."""
    if not _COLOR_ENABLED:
        for line in lines:
            print(line)
        return
    top = _style("╔" + "═" * width + "╗", color, _C.BOLD)
    bottom = _style("╚" + "═" * width + "╝", color, _C.BOLD)
    print(top)
    for line in lines:
        padding = max(width - 1 - _visible_len(line), 0)
        print(_style("║", color, _C.BOLD) + " " + line + " " * padding + _style("║", color, _C.BOLD))
    print(bottom)


def print_banner() -> None:
    if _COLOR_ENABLED:
        print()
        _box(
            [
                _style("BDJOBS SCRAPER v11.0.0", _C.CYAN, _C.BOLD),
                _style("Bangladesh job search & application tracker", _C.WHITE),
            ],
            _C.CYAN,
        )
    else:
        print()
        print("BDJOBS SCRAPER v11.0.0 — Bangladesh job search & application tracker")


def print_section(title: str) -> None:
    if _COLOR_ENABLED:
        print()
        print(_style(f"▶ {title}", _C.MAGENTA, _C.BOLD))
        print(_style("─" * 60, _C.DIM))
    else:
        print(f"\n== {title} ==")


def print_summary(count: int, tracker_file: Path, new_file: Path) -> None:
    count_text = _style(str(count), _C.GREEN if count else _C.YELLOW, _C.BOLD)
    tip = "Tip: start with the Summary sheet, then edit Status / Notes in Tracker."
    # Wrap the tip so it never touches the right border (box inner width = width - 1).
    tip_lines = [_style(part, _C.DIM) for part in textwrap.wrap(tip, width=55)]
    lines = [
        _style("Run complete", _C.GREEN, _C.BOLD),
        f"New matching jobs : {count_text}",
        f"Tracker workbook  : {_style(tracker_file.name, _C.CYAN)}",
        f"New-jobs workbook : {_style(new_file.name, _C.CYAN)}",
        *tip_lines,
    ]
    print()
    _box(lines, _C.GREEN)


class _LogFormatter(logging.Formatter):
    _LEVEL_COLORS = {
        logging.DEBUG: _C.DIM,
        logging.INFO: _C.CYAN,
        logging.WARNING: _C.YELLOW,
        logging.ERROR: _C.RED,
        logging.CRITICAL: _C.RED + _C.BOLD,
    }

    def format(self, record: logging.LogRecord) -> str:
        original = record.levelname
        color = self._LEVEL_COLORS.get(record.levelno, "")
        record.levelname = _style(f"{original:<8}", color, _C.BOLD)
        try:
            return super().format(record)
        finally:
            record.levelname = original


_handler = logging.StreamHandler()
_handler.setFormatter(_LogFormatter("%(asctime)s | %(levelname)s | %(message)s", datefmt="%H:%M:%S"))
logging.basicConfig(level=logging.INFO, handlers=[_handler])
log = logging.getLogger("bdjobs-v11.0.0")

SCRIPT_DIR = Path(__file__).resolve().parent
DETAILS_API = "https://gateway.bdjobs.com/jobapply/api/JobSubsystem/Job-Details"
BANGLADESH_TZ = ZoneInfo("Asia/Dhaka")
JOB_ID_RE = re.compile(r"/h/details/(\d+)", re.IGNORECASE)
EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
ONLY_FEMALE_RE = re.compile(r"\bonly\s+females?\b|\bfemales?\s+only\b", re.IGNORECASE)
JUNK_MAIL_DOMAINS = {"bdjobs.com", "example.com", "gmail.com.bd"}

JOB_COLUMNS = [
    "Job Position",
    "Company Name",
    "Salary",
    "Location",
    "Email",
    "Job Type",
    "Posted Date",
    "Application Deadline",
    "Job URL",
]
TRACKER_COLUMNS = [
    "Status", "Job URL", "Job Position", "Company Name", "Salary", "Location",
    "Email", "Job Type", "Posted Date", "Application Deadline", "Applied Date",
    "First Seen", "Last Seen", "Job Key", "Follow-up Date", "Notes",
]
STATUS_OPTIONS = ["New", "Needs Review", "To Apply", "Applied", "Review Later", "Not a Fit", "Previously Seen"]

# (fill color, font color) pairs used for full-row coloring, the live Excel
# conditional-formatting rules, and the Summary legend.
STATUS_COLORS: dict[str, tuple[str, str]] = {
    "New": ("D6EAF8", "1A5276"),            # light blue / dark blue — fresh, needs attention
    "Needs Review": ("E8DAEF", "6C3483"),   # light purple / dark purple — evaluate
    "To Apply": ("FCF3CF", "7D6608"),       # light yellow / dark amber — action pending
    "Applied": ("D5F5E3", "1E8449"),        # light green / dark green — success
    "Review Later": ("FDEBD0", "935116"),   # light orange / dark orange — deferred
    "Not a Fit": ("E5E7E9", "616A6B"),      # light grey / dark grey — dismissed
    "Previously Seen": ("EFEBE9", "6D4C41"),  # pale beige / muted brown — old, already seen
}
DEADLINE_EXPIRED_COLORS = ("F5B7B1", "922B21")  # red: deadline already passed
DEADLINE_SOON_COLORS = ("FAD7A0", "9C640C")  # orange: 3 days or fewer left
DEADLINE_WEEK_COLORS = ("FCF3CF", "9A7D0A")  # yellow: 7 days or fewer left
DEADLINE_LEGEND_COLORS = {
    "Deadline expired": DEADLINE_EXPIRED_COLORS,
    "Deadline within 3 days": DEADLINE_SOON_COLORS,
    "Deadline within 7 days": DEADLINE_WEEK_COLORS,
}


def _column(frame: pd.DataFrame, name: str, default: Any = "") -> pd.Series:
    if name in frame.columns:
        return frame[name].fillna(default)
    return pd.Series(default, index=frame.index, dtype="object")


def _positive_number(value: Any) -> float | None:
    if value is None:
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    try:
        amount = float(str(value).replace(",", "").strip())
    except (TypeError, ValueError):
        match = re.search(r"\d[\d,]*(?:\.\d+)?", str(value))
        if not match:
            return None
        try:
            amount = float(match.group(0).replace(",", ""))
        except ValueError:
            return None
    return amount if amount > 0 else None


def _parse_deadline(value: Any) -> date | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text or text.lower() in {"none", "null", "n/a", "na", "--", "-"}:
        return None
    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return None
    parsed_date = parsed.date()
    return parsed_date if parsed_date.year >= 2000 else None


def extract_emails(text: Any) -> str:
    if text is None:
        return ""
    try:
        if pd.isna(text):
            return ""
    except (TypeError, ValueError):
        pass
    emails = EMAIL_RE.findall(str(text))
    emails = [email for email in emails if email.rsplit("@", 1)[-1].lower() not in JUNK_MAIL_DOMAINS]
    return "; ".join(dict.fromkeys(emails))


def fetch_bdjobs_details(job_url: Any, session: requests.Session) -> dict[str, Any]:
    if job_url is None:
        return {}
    try:
        if pd.isna(job_url):
            return {}
    except (TypeError, ValueError):
        pass
    match = JOB_ID_RE.search(urlparse(str(job_url)).path)
    if not match:
        return {}
    job_id = match.group(1)
    try:
        response = session.get(
            DETAILS_API,
            params={"jobId": job_id, "ln": 1, "IsCorporate": "false"},
            timeout=15,
        )
        response.raise_for_status()
        payload = response.json()
        records = payload.get("data") or []
        return records[0] if records else {}
    except (requests.RequestException, ValueError, TypeError, KeyError, AttributeError) as exc:
        log.warning("Could not fetch BDJobs details for %s: %s", job_id, exc)
        return {}


def _detail_text(details: dict[str, Any]) -> str:
    return " ".join(str(value) for value in details.values() if value not in (None, ""))


def _salary_values(raw_row: pd.Series, details: dict[str, Any]) -> tuple[float | None, float | None]:
    # Rows from collect_current_jobs carry _raw_* columns; raw jobspy rows carry the plain names.
    minimum = _positive_number(raw_row.get("_raw_min", raw_row.get("min_amount")))
    maximum = _positive_number(raw_row.get("_raw_max", raw_row.get("max_amount")))
    if minimum is None:
        minimum = _positive_number(details.get("JobSalaryMinSalary"))
    if maximum is None:
        maximum = _positive_number(details.get("JobSalaryMaxSalary"))
    return minimum, maximum


def _salary_label(raw_row: pd.Series, details: dict[str, Any]) -> str:
    minimum, maximum = _salary_values(raw_row, details)
    currency = raw_row.get("_raw_currency", raw_row.get("currency"))
    currency = str(currency).strip() if currency is not None and not pd.isna(currency) else "BDT"
    interval = raw_row.get("_raw_interval", raw_row.get("interval"))
    interval = str(interval).strip() if interval is not None and not pd.isna(interval) else ""

    if minimum is not None and maximum is not None:
        label = f"{currency} {minimum:,.0f} - {maximum:,.0f}"
    elif minimum is not None:
        label = f"{currency} from {minimum:,.0f}"
    elif maximum is not None:
        label = f"{currency} up to {maximum:,.0f}"
    else:
        label = str(details.get("JobSalaryRangeText") or details.get("JobSalaryRange") or "").strip()
        return label or "Not disclosed"
    return f"{label} / {interval}" if interval else label


def _salary_passes(raw_row: pd.Series, details: dict[str, Any]) -> bool:
    minimum, maximum = _salary_values(raw_row, details)
    if minimum is not None:
        return minimum > MIN_SALARY_BDT
    if maximum is not None:
        return maximum > MIN_SALARY_BDT
    label = str(details.get("JobSalaryRangeText") or details.get("JobSalaryRange") or "")
    return KEEP_NEGOTIABLE_SALARY and "negotiable" in label.casefold()


def _title_is_relevant(title: str) -> bool:
    normalized = title.casefold()
    if EXCLUDED_TITLE_PHRASE.strip() and EXCLUDED_TITLE_PHRASE.casefold() in normalized:
        return False
    return any(term.strip().casefold() in normalized for term in ROLE_KEYWORDS if term.strip())


def _excluded_listing(title: Any, company: Any) -> bool:
    """Case-insensitive substring exclusions; applies to old and newly scraped rows."""
    title_text = "" if _blank(title) else str(title).casefold()
    company_text = "" if _blank(company) else str(company).casefold()
    return ("merchandising" in title_text or
            any(term in company_text for term in ("real estate", "properties", "travels", "insurance")))


def _job_key(row: dict[str, Any] | pd.Series) -> str:
    """Use the stable BDJobs listing ID, falling back to URL or title/company/location."""
    def clean(value: Any) -> str:
        if value is None:
            return ""
        try:
            if pd.isna(value):
                return ""
        except (TypeError, ValueError):
            pass
        return str(value).strip()

    url = clean(row.get("Job URL", ""))
    if url:
        match = JOB_ID_RE.search(urlparse(url).path)
        if match:
            return f"bdjobs:{match.group(1)}"
        parsed = urlparse(url)
        canonical = f"{parsed.netloc.lower()}{parsed.path.rstrip('/').lower()}"
        if canonical:
            return canonical
    fallback = "|".join(
        clean(row.get(field, "")).casefold()
        for field in ("Job Position", "Company Name", "Location")
    )
    return fallback or "unknown-job"


def _safe_filename_part(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", value.lower()).strip("_") or "all"


def choose_locations() -> list[str]:
    """Show a numbered location menu; return a list of locations ([""] = all Bangladesh)."""
    fallback = list(DEFAULT_LOCATIONS) or [""]
    if not ASK_LOCATION_EACH_RUN or not sys.stdin or not sys.stdin.isatty():
        log.info("Location menu skipped; using default: %s", ", ".join(l or "ALL Bangladesh" for l in fallback))
        return fallback

    options = list(LOCATION_MENU) + ["ALL (whole Bangladesh)"]
    print_section("Where should I search?")
    for number, name in enumerate(options, start=1):
        marker = _style(f"{number:>2}", _C.CYAN, _C.BOLD)
        print(f"  {marker}) {name}")
    print(_style("Pick one or more: e.g. 1  |  1,2  |  or type a district name like Gazipur.", _C.DIM))
    default_label = ", ".join(l or "ALL Bangladesh" for l in fallback)
    while True:
        try:
            prompt = _style("Location choice", _C.GREEN, _C.BOLD) + f" [Enter = {default_label}]: "
            raw = input(prompt).strip()
        except EOFError:
            return fallback
        if not raw:
            return fallback
        chosen: list[str] = []
        valid = True
        for token in (part.strip() for part in re.split(r"[,;]+", raw)):
            if not token:
                continue
            if token.casefold() in {"all", "a"} or token == str(len(options)):
                return [""]
            if token.isdigit() and 1 <= int(token) <= len(LOCATION_MENU):
                chosen.append(LOCATION_MENU[int(token) - 1])
            elif not BDJOBS_KNOWN_LOCATIONS or token.casefold() in BDJOBS_KNOWN_LOCATIONS:
                chosen.append(token)
            else:
                print(f"  '{token}' is not on the menu or BDJobs' district list — try again.")
                valid = False
                break
        if valid and chosen:
            return list(dict.fromkeys(chosen))


def collect_current_jobs(
    known_job_keys: set[str] | None = None,
    locations: list[str] | None = None,
    blocked_job_keys: set[str] | None = None,
) -> pd.DataFrame:
    """Search locations; exclude blocked jobs before fetching details."""
    locations = locations or [""]
    collected: list[pd.DataFrame] = []
    for location in locations:
        for term in SEARCH_TERMS:
            log.info(
                "Searching %r | location=%s | job type=%s",
                term, location or "all Bangladesh", JOB_TYPE or "any",
            )
            try:
                raw = scrape_jobs(
                    site_name="bdjobs",
                    search_term=term,
                    location=location,
                    job_type=JOB_TYPE or None,
                    results_wanted=RESULTS_PER_SEARCH,
                    hours_old=HOURS_OLD,
                    fetch_description=False,
                    verbose=1,
                )
            except Exception as exc:
                log.warning("Search %r in %r failed: %s", term, location or "all Bangladesh", exc)
                continue
            if raw is not None and not raw.empty:
                collected.append(raw)
                log.info("Received %d result(s) for %r in %s", len(raw), term, location or "all Bangladesh")

    if not collected:
        return pd.DataFrame(columns=JOB_COLUMNS)

    raw = pd.concat(collected, ignore_index=True, sort=False)
    out = pd.DataFrame(index=raw.index)
    out["Job Position"] = _column(raw, "title").astype(str).str.strip()
    out["Company Name"] = _column(raw, "company").astype(str).str.strip()
    city = _column(raw, "city").astype(str).str.strip()
    state = _column(raw, "state").astype(str).str.strip()
    combined_location = (city + ", " + state).str.strip(", ").str.strip()
    board_location = _column(raw, "location").astype(str).str.strip()
    out["Location"] = combined_location.where(combined_location.ne(""), board_location)
    out["Email"] = ""
    out["Job Type"] = _column(raw, "job_type").astype(str)
    out["Posted Date"] = _column(raw, "date_posted").astype(str)
    out["Application Deadline"] = ""
    out["Job URL"] = _column(raw, "job_url").astype(str)
    out["Salary"] = ""
    out["_raw_min"] = _column(raw, "min_amount", pd.NA)
    out["_raw_max"] = _column(raw, "max_amount", pd.NA)
    out["_raw_currency"] = _column(raw, "currency", "BDT")
    out["_raw_interval"] = _column(raw, "interval")

    out["_key"] = out.apply(_job_key, axis=1)
    out = out.drop_duplicates(subset="_key", keep="first").reset_index(drop=True)
    before = len(out)
    out = out.loc[~out["_key"].isin(blocked_job_keys or set())].copy()
    log.info("Not a Fit blocklist removed %d result(s).", before - len(out))
    before = len(out)
    out = out.loc[~out.apply(lambda row: _excluded_listing(row["Job Position"], row["Company Name"]), axis=1)].copy() if not out.empty else out
    log.info("Title/company exclusions removed %d result(s).", before - len(out))
    before = len(out)
    out = out.loc[out["Job Position"].map(_title_is_relevant)].reset_index(drop=True)
    log.info("Title filter removed %d result(s).", before - len(out))
    if out.empty:
        return pd.DataFrame(columns=JOB_COLUMNS)

    known_job_keys = known_job_keys or set()
    already_tracked_mask = out["_key"].isin(known_job_keys)
    already_tracked = out.loc[already_tracked_mask, JOB_COLUMNS].copy()
    new_candidates = out.loc[~already_tracked_mask].copy().reset_index(drop=True)
    log.info(
        "Already tracked: %d | new candidates needing detail checks: %d",
        len(already_tracked),
        len(new_candidates),
    )
    if new_candidates.empty:
        return already_tracked.reset_index(drop=True)
    out = new_candidates

    details_list: list[dict[str, Any]] = []
    total_details = len(out)
    log.info("Fetching details for %d new title-matching result(s).", total_details)
    with requests.Session() as session:
        session.headers.update(
            {
                "User-Agent": "Mozilla/5.0 (X11; Ubuntu; Linux x86_64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
                "Referer": "https://bdjobs.com/",
            }
        )
        for index, job_url in enumerate(out["Job URL"].tolist(), start=1):
            details_list.append(fetch_bdjobs_details(job_url, session))
            if index % 10 == 0 or index == total_details:
                log.info("Checked details %d/%d", index, total_details)
            if DETAIL_REQUEST_DELAY_SECONDS and index < len(out):
                time.sleep(DETAIL_REQUEST_DELAY_SECONDS)

    deadlines: list[str] = []
    emails: list[str] = []
    salaries: list[str] = []
    gender_ok: list[bool] = []
    salary_ok: list[bool] = []
    for (_, row), details in zip(out.iterrows(), details_list):
        deadline = _parse_deadline(details.get("DeadlineDB")) or _parse_deadline(details.get("Deadline"))
        deadlines.append(deadline.isoformat() if deadline else "")
        text = _detail_text(details)
        emails.append(extract_emails(text))
        salaries.append(_salary_label(row, details))
        gender_ok.append(not bool(ONLY_FEMALE_RE.search(text)))
        salary_ok.append(_salary_passes(row, details))

    out["Application Deadline"] = deadlines
    out["Email"] = emails
    out["Salary"] = salaries
    out["_gender_ok"] = gender_ok
    out["_salary_ok"] = salary_ok
    before = len(out)
    out = out.loc[out["_gender_ok"]].copy()
    log.info("Only-female filter removed %d result(s).", before - len(out))
    before = len(out)
    out = out.loc[out["_salary_ok"]].copy()
    log.info("Salary filter removed %d result(s).", before - len(out))

    today = datetime.now(BANGLADESH_TZ).date()
    cutoff = today + timedelta(days=MIN_DAYS_REMAINING)
    parsed_deadline = pd.to_datetime(out["Application Deadline"], errors="coerce").dt.date
    known = parsed_deadline.notna()
    deadline_ok = (known & (parsed_deadline >= cutoff)) | (~known & INCLUDE_UNKNOWN_DEADLINES)
    before = len(out)
    out = out.loc[deadline_ok].copy()
    log.info("Deadline cutoff %s removed %d result(s).", cutoff.isoformat(), before - len(out))

    if out.empty:
        new_valid = pd.DataFrame(columns=JOB_COLUMNS)
    else:
        new_valid = out[JOB_COLUMNS].reset_index(drop=True)
    return pd.concat([already_tracked, new_valid], ignore_index=True, sort=False)[JOB_COLUMNS]


def _blank(value: Any) -> bool:
    if value is None:
        return True
    try:
        return bool(pd.isna(value)) or str(value).strip() == ""
    except (TypeError, ValueError):
        return str(value).strip() == ""


def _normalize_tracker(frame: pd.DataFrame, default_status: str) -> pd.DataFrame:
    frame = frame.copy()
    for column in TRACKER_COLUMNS:
        if column not in frame.columns:
            frame[column] = ""
    for column in ("Follow-up Date", "Applied Date", "Notes", "First Seen", "Last Seen"):
        frame[column] = frame[column].where(frame[column].notna(), "")
    for index, row in frame.iterrows():
        if _blank(row.get("Job Key")):
            frame.at[index, "Job Key"] = _job_key(row)
        if _blank(row.get("Status")):
            frame.at[index, "Status"] = default_status
    frame["Status"] = frame["Status"].fillna(default_status).astype(str).str.strip()
    frame["Status"] = frame["Status"].replace("", default_status)
    return frame[TRACKER_COLUMNS]


def load_tracker(tracker_path: Path) -> pd.DataFrame:
    """Load the persistent tracker or import previous dated v5 spreadsheets."""
    if tracker_path.exists():
        log.info("Loading existing tracker: %s", tracker_path.name)
        try:
            saved = pd.read_excel(tracker_path, sheet_name="Tracker")
        except ValueError:
            saved = pd.read_excel(tracker_path, sheet_name=0)
        return _normalize_tracker(saved, default_status="New")

    seed_paths: list[Path] = []
    for configured in LEGACY_EXCEL_FILES:
        path = Path(configured)
        if not path.is_absolute():
            path = SCRIPT_DIR / path
        if path.exists() and path not in seed_paths:
            seed_paths.append(path)
    if not seed_paths:
        seed_paths = sorted(SCRIPT_DIR.glob("bdjobs_jobs_*.xlsx"))

    imported: list[pd.DataFrame] = []
    for path in seed_paths:
        if path.name == tracker_path.name:
            continue
        try:
            old = pd.read_excel(path, sheet_name=0)
            if "Job Position" not in old.columns or "Job URL" not in old.columns:
                log.warning("Skipping %s: it doesn't look like a BDJobs export.", path.name)
                continue
            old = _normalize_tracker(old, default_status="Needs Review")
            # Make the seed import visible as history, not as newly scraped jobs.
            old["Status"] = old["Status"].replace("New", "Needs Review")
            today = datetime.now(BANGLADESH_TZ).date().isoformat()
            old["First Seen"] = old["First Seen"].replace("", today)
            old["Last Seen"] = old["Last Seen"].replace("", today)
            imported.append(old)
            log.info("Imported %d previously seen listing(s) from %s", len(old), path.name)
        except Exception as exc:
            log.warning("Could not import %s: %s", path.name, exc)

    if not imported:
        log.info("No old tracker/export found; starting a fresh tracker.")
        return pd.DataFrame(columns=TRACKER_COLUMNS)

    combined = pd.concat(imported, ignore_index=True, sort=False)
    combined = _normalize_tracker(combined, default_status="Needs Review")
    combined = combined.drop_duplicates(subset="Job Key", keep="first").reset_index(drop=True)
    return combined


BLOCKLIST_SHEET = "Excluded Job Keys"


def _one_month_after(today: date) -> date:
    """Expiry is exclusive: a dismissal on 15 Jan ends on 15 Feb."""
    return (pd.Timestamp(today) + pd.DateOffset(months=1)).date()


def _listing_key(row: pd.Series) -> str | None:
    """Only use a listing URL/ID, never the title-company fallback."""
    value = row.get("Job URL", "")
    if _blank(value):
        return None
    url = urlparse(str(value).strip())
    if url.scheme.lower() not in {"http", "https"} or not url.netloc:
        return None
    return _job_key(row)


def _is_listing_key(key: str) -> bool:
    # Old URL-based keys are host/path, or bdjobs:<numeric listing ID>.
    return bool(re.fullmatch(r"bdjobs:\d+", key) or
                ("|" not in key and "." in key.split("/")[0]))


def load_blocked_keys(tracker_path: Path, today: date) -> dict[str, date]:
    """Read active listing suppressions; migrate old permanent URL-only keys."""
    if not tracker_path.exists():
        return {}
    from openpyxl import load_workbook
    wb = load_workbook(tracker_path, read_only=True, data_only=True)
    try:
        if BLOCKLIST_SHEET not in wb.sheetnames:
            return {}
        rows = wb[BLOCKLIST_SHEET].iter_rows(values_only=True)
        header = next(rows, None)
        if not header or header[0] != "Job Key":
            raise ValueError("Invalid Excluded Job Keys sheet; refusing to erase dismissal history.")
        if len(header) > 1 and header[1] not in (None, "Blocked Until"):
            raise ValueError("Invalid suppression expiry column in Excluded Job Keys sheet.")
        result: dict[str, date] = {}
        for row in rows:
            if not row or _blank(row[0]):
                continue
            key = str(row[0]).strip()
            if not _is_listing_key(key):
                log.warning("Ignoring old dismissal without a listing URL/ID: %s", key)
                continue
            value = row[1] if len(row) > 1 else None
            if _blank(value):
                # Old v10 had no recorded dismissal date, so begin one month now.
                expiry = _one_month_after(today)
            else:
                parsed = pd.to_datetime(value, errors="coerce")
                if pd.isna(parsed):
                    raise ValueError(f"Invalid suppression expiry for {key!r}; cannot safely load history.")
                expiry = parsed.date()
            if expiry > today:
                result[key] = max(expiry, result.get(key, expiry))
        return result
    finally:
        wb.close()


def merge_into_tracker(
    tracker: pd.DataFrame,
    new_scrape: pd.DataFrame,
    today: str,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Upsert today's jobs without overwriting user-managed tracking fields."""
    tracker = _normalize_tracker(tracker, default_status="New")
    records: dict[str, dict[str, Any]] = {}
    for _, row in tracker.iterrows():
        record = row.to_dict()
        key = str(record.get("Job Key") or _job_key(record))
        record["Job Key"] = key
        records.setdefault(key, record)

    new_records: list[dict[str, Any]] = []
    for _, row in new_scrape.iterrows():
        scrape_record = row.to_dict()
        key = _job_key(scrape_record)
        if key in records:
            record = records[key]
            # Refresh listing data only when this run has a non-empty value.
            for column in JOB_COLUMNS:
                value = scrape_record.get(column, "")
                if not _blank(value):
                    record[column] = value
            record["Last Seen"] = today
        else:
            record = {column: "" for column in TRACKER_COLUMNS}
            record.update(scrape_record)
            record.update(
                {
                    "Status": "New",
                    "Follow-up Date": "",
                    "Applied Date": "",
                    "Notes": "",
                    "First Seen": today,
                    "Last Seen": today,
                    "Job Key": key,
                }
            )
            records[key] = record
            new_records.append(record.copy())

    all_rows = pd.DataFrame(records.values())
    all_rows = _normalize_tracker(all_rows, default_status="New")
    # Keep one row per stable key even if an old workbook contained duplicates.
    all_rows = all_rows.drop_duplicates(subset="Job Key", keep="first").reset_index(drop=True)
    new_today = pd.DataFrame(new_records, columns=TRACKER_COLUMNS)
    return all_rows, new_today


def remove_expired_jobs(tracker: pd.DataFrame, today: date) -> tuple[pd.DataFrame, int]:
    """Delete rows whose application deadline has passed; Applied jobs are always kept."""
    if tracker.empty:
        return tracker, 0
    deadlines = pd.to_datetime(tracker["Application Deadline"], errors="coerce")
    status = tracker["Status"].fillna("").astype(str).str.strip().str.casefold()
    expired = deadlines.notna() & (deadlines < pd.Timestamp(today))
    removable = expired & ~status.eq("applied")
    removed = int(removable.sum())
    if removed:
        tracker = tracker.loc[~removable].reset_index(drop=True)
    return tracker, removed


def _date_series(values: pd.Series) -> pd.Series:
    return pd.to_datetime(values, errors="coerce")


def _sorted_by_deadline(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return frame.copy()
    temporary = frame.copy()
    temporary["_sort_deadline"] = pd.to_datetime(temporary["Application Deadline"], errors="coerce")
    temporary = temporary.sort_values("_sort_deadline", na_position="last", kind="stable")
    return temporary.drop(columns="_sort_deadline").reset_index(drop=True)


def build_summary_sheet(
    tracker: pd.DataFrame,
    new_today: pd.DataFrame,
    action_queue: pd.DataFrame,
    due_followups: pd.DataFrame,
    today: date,
    locations: list[str],
    removed_expired: int = 0,
    removed_not_fit: int = 0,
) -> pd.DataFrame:
    """One-page dashboard: run info, status counts, deadline pressure, color legend."""
    rows: list[tuple[str, Any]] = [
        ("Run date", today.isoformat()),
        ("Locations searched", ", ".join(loc or "ALL Bangladesh" for loc in locations)),
        ("Total jobs tracked", len(tracker)),
        ("New today", len(new_today)),
        ("Action queue", len(action_queue)),
        ("Due follow-ups", len(due_followups)),
        ("Expired jobs removed this run", removed_expired),
        ("Not a Fit jobs removed this run", removed_not_fit),
        ("", ""),
        ("STATUS COUNTS", ""),
    ]
    status_counts = tracker["Status"].fillna("").astype(str).str.strip().value_counts()
    for status in STATUS_OPTIONS:
        rows.append((status, int(status_counts.get(status, 0))))

    deadlines = pd.to_datetime(tracker["Application Deadline"], errors="coerce")
    today_ts = pd.Timestamp(today)
    days_left = (deadlines - today_ts).dt.days
    rows += [
        ("", ""),
        ("DEADLINES", ""),
        ("Deadline expired", int((days_left < 0).sum())),
        ("Deadline within 3 days", int(((days_left >= 0) & (days_left <= 3)).sum())),
        ("Deadline within 7 days", int(((days_left >= 0) & (days_left <= 7)).sum())),
        ("Deadline unknown", int(deadlines.isna().sum())),
        ("", ""),
        ("COLOR LEGEND", ""),
        ("Entire row", "Whole row colored by status — updates instantly when you change Status"),
        ("Deadline expired", "Red — already past"),
        ("Deadline within 3 days", "Orange — apply now"),
        ("Deadline within 7 days", "Yellow — apply this week"),
        ("Follow-up Date due", "Orange — follow-up is due (Review Later rows)"),
        ("Job URL", "Blue underlined — click to open the listing"),
    ]
    return pd.DataFrame(rows, columns=["Summary", "Value"])


def build_work_sheets(
    tracker: pd.DataFrame,
    new_today: pd.DataFrame,
    today: date,
    locations: list[str],
    removed_expired: int = 0,
    removed_not_fit: int = 0,
) -> dict[str, pd.DataFrame]:
    tracker = _sorted_by_deadline(tracker)
    new_today = _sorted_by_deadline(new_today)
    status = tracker["Status"].fillna("").astype(str).str.strip().str.casefold()
    follow_up_dates = _date_series(tracker["Follow-up Date"])
    due_review = status.eq("review later") & (
        follow_up_dates.isna() | (follow_up_dates <= pd.Timestamp(today))
    )
    action_mask = status.isin({"new", "needs review", "to apply"}) | due_review
    action_queue = _sorted_by_deadline(tracker.loc[action_mask].copy())
    due_followups = _sorted_by_deadline(tracker.loc[due_review].copy())
    return {
        "Summary": build_summary_sheet(
            tracker, new_today, action_queue, due_followups, today, locations, removed_expired, removed_not_fit
        ),
        "Tracker": tracker,
        "New Today": new_today,
        "Action Queue": action_queue,
        "Due Follow-ups": due_followups,
    }


def _apply_cell_colors(cell, colors: tuple[str, str], bold: bool = True) -> None:
    cell.fill = PatternFill("solid", fgColor=colors[0])
    cell.font = Font(bold=bold, color=colors[1])


def _highlight_rows(worksheet, header_map: dict[str, int], today: date) -> None:
    """Make URLs clickable; colors are entirely controlled by live Excel rules."""
    if "Job URL" not in header_map:
        return
    for row in worksheet.iter_rows(min_row=2):
        cell = row[header_map["Job URL"] - 1]
        url = str(cell.value or "").strip()
        if url.startswith(("http://", "https://")):
            cell.hyperlink = url
            cell.font = Font(color="0563C1", underline="single")


def _excel_date_value(cell: str) -> str:
    """Excel serial from a real date or ISO date text, 0 for blank/invalid."""
    # Explicit ISO parsing avoids dependence on the computer's regional settings.
    return (f'IFERROR(IF(ISNUMBER({cell}),INT({cell}),'
            f'IFERROR(DATE(VALUE(LEFT({cell},4)),VALUE(MID({cell},6,2)),'
            f'VALUE(MID({cell},9,2))),DATEVALUE({cell}))),0)')


def _add_live_color_rules(worksheet, header_map: dict[str, int], last_row: int) -> None:
    """Urgency rules take precedence; status rules cover every cell of each row."""
    status_col = get_column_letter(header_map["Status"])
    status_ref = f'${status_col}2'
    deadline_col = header_map.get("Application Deadline")
    if deadline_col:
        col = get_column_letter(deadline_col)
        cell = f'{col}2'
        parsed = _excel_date_value(cell)
        target = f'{col}2:{col}{last_row}'
        for test, (fill_color, font_color) in (
            (f'{parsed}<TODAY()', DEADLINE_EXPIRED_COLORS),
            (f'{parsed}<=TODAY()+3', DEADLINE_SOON_COLORS),
            (f'{parsed}<=TODAY()+7', DEADLINE_WEEK_COLORS),
        ):
            worksheet.conditional_formatting.add(target, FormulaRule(
                formula=[f'AND({parsed}>0,{test})'], stopIfTrue=True,
                fill=PatternFill("solid", fgColor=fill_color),
                font=Font(bold=True, color=font_color)))
    follow_col = header_map.get("Follow-up Date")
    if follow_col:
        col = get_column_letter(follow_col)
        parsed = _excel_date_value(f'{col}2')
        worksheet.conditional_formatting.add(f'{col}2:{col}{last_row}', FormulaRule(
            formula=[f'AND(TRIM({status_ref})="Review Later",OR({parsed}=0,{parsed}<=TODAY()))'],
            stopIfTrue=True, fill=PatternFill("solid", fgColor=DEADLINE_SOON_COLORS[0]),
            font=Font(bold=True, color=DEADLINE_SOON_COLORS[1])))
    # URL gets the same fill but keeps its recognizable blue underlined link font.
    url_col = header_map.get("Job URL")
    excluded = {url_col} if url_col else set()
    ranges = _column_ranges(worksheet.max_column, excluded, last_row)
    for status, (fill_color, font_color) in STATUS_COLORS.items():
        for target in ranges:
            worksheet.conditional_formatting.add(target, FormulaRule(
                formula=[f'TRIM({status_ref})="{status}"'],
                fill=PatternFill("solid", fgColor=fill_color),
                font=Font(color=font_color)))
        if url_col:
            col = get_column_letter(url_col)
            worksheet.conditional_formatting.add(f'{col}2:{col}{last_row}', FormulaRule(
                formula=[f'TRIM({status_ref})="{status}"'],
                fill=PatternFill("solid", fgColor=fill_color)))


def _format_summary_sheet(worksheet) -> None:
    """Dashboard layout: bold section headers, colored status/legend swatches."""
    worksheet.freeze_panes = "A2"
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="34495E")
    worksheet.column_dimensions["A"].width = 30
    worksheet.column_dimensions["B"].width = 58
    section_titles = {"STATUS COUNTS", "DEADLINES", "COLOR LEGEND"}
    for row in worksheet.iter_rows(min_row=2):
        label = str(row[0].value or "").strip()
        if label in section_titles:
            row[0].font = Font(bold=True, color="FFFFFF")
            row[0].fill = PatternFill("solid", fgColor="7F8C8D")
            row[1].fill = PatternFill("solid", fgColor="7F8C8D")
        elif label in STATUS_COLORS:
            _apply_cell_colors(row[0], STATUS_COLORS[label])
            row[1].font = Font(bold=True)
        elif label in DEADLINE_LEGEND_COLORS:
            _apply_cell_colors(row[0], DEADLINE_LEGEND_COLORS[label])
        elif label == "Follow-up Date due":
            _apply_cell_colors(row[0], DEADLINE_SOON_COLORS)
        elif label == "Job URL":
            row[0].font = Font(color="0563C1", underline="single")
        elif label:
            row[0].font = Font(bold=True)


def _column_ranges(last_col: int, excluded: set[int], last_row: int) -> list[str]:
    """Contiguous A2-style ranges covering columns 1..last_col except `excluded`."""
    ranges: list[str] = []
    start = 1
    for col in range(1, last_col + 2):  # last_col + 1 acts as a closing sentinel
        if col in excluded or col == last_col + 1:
            if start <= col - 1:
                ranges.append(f"{get_column_letter(start)}2:{get_column_letter(col - 1)}{last_row}")
            start = col + 1
    return ranges


def _format_worksheet(worksheet, hide_job_key: bool = False, today: date | None = None) -> None:
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    if worksheet.max_row >= 1:
        header_map = {cell.value: cell.column for cell in worksheet[1]}
        if "Status" in header_map:
            status_col = get_column_letter(header_map["Status"])
            last_row = max(worksheet.max_row + 200, 500)
            validation = DataValidation(
                type="list", formula1='"' + ",".join(STATUS_OPTIONS) + '"',
                allow_blank=True,
            )
            worksheet.add_data_validation(validation)
            validation.add(f"{status_col}2:{status_col}{last_row}")
            _add_live_color_rules(worksheet, header_map, last_row)
        for date_column in ("Follow-up Date", "Applied Date", "First Seen", "Last Seen", "Posted Date", "Application Deadline"):
            if date_column in header_map:
                col = header_map[date_column]
                # Format extra Applied Date cells for future manual entries, too.
                end = max(worksheet.max_row, 500) if date_column == "Applied Date" else worksheet.max_row
                for cells in worksheet.iter_rows(min_row=2, max_row=end, min_col=col, max_col=col):
                    for cell in cells:
                        if date_column == "Applied Date":
                            if isinstance(cell.value, str) and cell.value.strip():
                                value = cell.value.strip()
                                try:
                                    if re.match(r"^\d{4}-\d{2}-\d{2}", value):
                                        parsed = pd.to_datetime(value, errors="coerce")
                                    else:
                                        parsed = pd.to_datetime(value, dayfirst=True, errors="coerce")
                                    if not pd.isna(parsed):
                                        cell.value = parsed.to_pydatetime()
                                except (TypeError, ValueError, OverflowError):
                                    pass  # Preserve unparseable user text rather than deleting it.
                            cell.number_format = "dd-mm-yyyy"
                        elif cell.value:
                            cell.number_format = "yyyy-mm-dd"
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="34495E")
        _highlight_rows(worksheet, header_map, today or datetime.now(BANGLADESH_TZ).date())
    for column_cells in worksheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        values = [len(str(cell.value)) for cell in list(column_cells)[:200] if cell.value is not None]
        width = min(max(max(values, default=10) + 2, 12), 42)
        worksheet.column_dimensions[column_letter].width = width
    if hide_job_key and "Job Key" in [cell.value for cell in worksheet[1]]:
        key_column = [cell.value for cell in worksheet[1]].index("Job Key") + 1
        worksheet.column_dimensions[get_column_letter(key_column)].hidden = True



def _add_dynamic_summary(worksheet, tracker_worksheet) -> None:
    """Use live Tracker formulas; calculated by Excel when the workbook opens/edits."""
    headers = {cell.value: get_column_letter(cell.column) for cell in tracker_worksheet[1]}
    key_col = headers["Job Key"]
    # Expand with the tracker on later script runs and allow room for manual additions.
    last = max(10000, tracker_worksheet.max_row + 1000)
    def col(name: str) -> str:
        letter = headers[name]
        return f"'Tracker'!${letter}$2:${letter}${last}"
    key = col("Job Key")
    status = col("Status")
    first_seen = _excel_date_value(col("First Seen"))
    deadline = _excel_date_value(col("Application Deadline"))
    follow = _excel_date_value(col("Follow-up Date"))
    present = f'--({key}<>"")'
    due = f'SUMPRODUCT({present},--(TRIM({status})="Review Later"),--({follow}<=TODAY()))'
    formulas = {
        "Total jobs tracked": f'=COUNTIF({key},"?*")',
        "New today": f'=SUMPRODUCT({present},--({first_seen}=TODAY()))',
        "Due follow-ups": f'={due}',
        "Action queue": f'=COUNTIFS({key},"?*",{status},"New")+COUNTIFS({key},"?*",{status},"Needs Review")+COUNTIFS({key},"?*",{status},"To Apply")+{due}',
        "Deadline expired": f'=SUMPRODUCT({present},--({deadline}>0),--({deadline}<TODAY()))',
        "Deadline within 3 days": f'=SUMPRODUCT({present},--({deadline}>=TODAY()),--({deadline}<=TODAY()+3))',
        "Deadline within 7 days": f'=SUMPRODUCT({present},--({deadline}>=TODAY()),--({deadline}<=TODAY()+7))',
        "Deadline unknown": f'=SUMPRODUCT({present},--({deadline}=0))',
    }
    for status_name in STATUS_OPTIONS:
        formulas[status_name] = f'=COUNTIFS({key},"?*",{status},"{status_name}")'
    # Only update dashboard sections; repeated labels in the color legend stay text.
    for row in worksheet.iter_rows(min_row=2):
        label = row[0].value
        if label == "COLOR LEGEND":
            break
        if label in formulas:
            row[1].value = formulas[label]


def write_workbook(path: Path, sheets: dict[str, pd.DataFrame], today: date | None = None,
                   blocked_job_keys: dict[str, date] | None = None) -> None:
    """Write sheets via a temporary file so an interrupted save won't corrupt the tracker."""
    temp_path = path.with_name(path.stem + ".tmp" + path.suffix)
    with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=sheet_name)
            if sheet_name == "Summary":
                _format_summary_sheet(writer.sheets[sheet_name])
            else:
                _format_worksheet(writer.sheets[sheet_name], hide_job_key=(sheet_name == "Tracker"), today=today)
        if blocked_job_keys is not None:
            pd.DataFrame(
                [(key, expiry.isoformat()) for key, expiry in sorted(blocked_job_keys.items())],
                columns=["Job Key", "Blocked Until"],
            ).to_excel(writer, index=False, sheet_name=BLOCKLIST_SHEET)
            writer.sheets[BLOCKLIST_SHEET].sheet_state = "hidden"
        if "Summary" in sheets and "Tracker" in sheets:
            _add_dynamic_summary(writer.sheets["Summary"], writer.sheets["Tracker"])
            writer.book.calculation.fullCalcOnLoad = True
            writer.book.calculation.forceFullCalc = True
            writer.book.calculation.calcMode = "auto"
    temp_path.replace(path)


def run_tracker() -> tuple[int, Path, Path]:
    print_section("BDJobs run started")
    if not SEARCH_TERMS or not ROLE_KEYWORDS:
        raise ValueError("Add at least one search term and role keyword in the CONFIG block.")
    if RESULTS_PER_SEARCH < 1 or MIN_SALARY_BDT < 0 or MIN_DAYS_REMAINING < 0:
        raise ValueError("Check RESULTS_PER_SEARCH, MIN_SALARY_BDT, and MIN_DAYS_REMAINING settings.")

    locations = choose_locations()
    tracker_path = SCRIPT_DIR / TRACKER_FILENAME
    tracker = load_tracker(tracker_path)
    today = datetime.now(BANGLADESH_TZ).date()
    blocked_job_keys = load_blocked_keys(tracker_path, today)
    not_fit = tracker["Status"].fillna("").astype(str).str.strip().str.casefold().eq("not a fit")
    removed_not_fit = int(not_fit.sum())
    for _, row in tracker.loc[not_fit].iterrows():
        key = _listing_key(row)
        if key:
            blocked_job_keys[key] = _one_month_after(today)
        else:
            log.warning("Not a Fit row has no usable listing URL; it cannot be suppressed reliably.")
    tracker = tracker.loc[~not_fit].reset_index(drop=True)
    if removed_not_fit:
        log.info("Removed and remembered %d Not a Fit job(s).", removed_not_fit)
    # Enforce the current exclusions on existing tracker rows too, regardless of status.
    excluded = tracker.apply(lambda row: _excluded_listing(row["Job Position"], row["Company Name"]), axis=1) if not tracker.empty else pd.Series(False, index=tracker.index)
    excluded_count = int(excluded.sum())
    tracker = tracker.loc[~excluded].reset_index(drop=True)
    if excluded_count:
        log.info("Removed %d existing job(s) matching title/company exclusions.", excluded_count)
    known_job_keys = {
        str(value).strip()
        for value in tracker.get("Job Key", pd.Series(dtype="object")).tolist()
        if not _blank(value)
    }
    current_jobs = collect_current_jobs(known_job_keys, locations, set(blocked_job_keys))
    tracker, new_today = merge_into_tracker(tracker, current_jobs, today.isoformat())
    tracker, removed_expired = remove_expired_jobs(tracker, today)
    if removed_expired:
        log.info("Removed %d expired job(s) from the tracker (Applied jobs kept).", removed_expired)
    sheets = build_work_sheets(tracker, new_today, today, locations, removed_expired, removed_not_fit)

    write_workbook(tracker_path, sheets, today, blocked_job_keys)
    daily_filename = f"bdjobs_new_jobs_{today.strftime('%d_%B_%Y')}.xlsx"
    daily_path = SCRIPT_DIR / daily_filename
    write_workbook(daily_path, {"New Today": sheets["New Today"]}, today)

    log.info("Tracker updated: %s", tracker_path)
    if new_today.empty:
        log.info("No previously unseen matching jobs today.")
    else:
        log.info("Added %d new job(s). Daily new-jobs file: %s", len(new_today), daily_path)
    log.info("Action queue: %d | Due follow-ups: %d", len(sheets["Action Queue"]), len(sheets["Due Follow-ups"]))
    return len(new_today), tracker_path, daily_path


# ============================ EDIT SEARCH SETTINGS HERE ============================
ASK_LOCATION_EACH_RUN = True  # Show the numbered location menu at startup (interactive runs only).
DEFAULT_LOCATIONS = ["Dhaka"]  # Used when you press Enter, or when running non-interactively (e.g. Task Scheduler).
LOCATION_MENU = [  # The menu shown at startup; "ALL (whole Bangladesh)" is always appended.
    "Dhaka",
    "Rangpur",
    "Chattogram",
    "Gazipur",
    "Narayanganj",
    "Sylhet",
    "Rajshahi",
    "Khulna",
]
JOB_TYPE = "fulltime"  # fulltime / parttime / internship / contract; "" means any type
SEARCH_TERMS = ["marketing", "sales", "business development", "B2B sales", "corporate sales"]
ROLE_KEYWORDS = ["marketing", "sales", "business development", "B2B sales", "corporate sales"]
EXCLUDED_TITLE_PHRASE = "Digital Marketing"
RESULTS_PER_SEARCH = 100
HOURS_OLD = None
MIN_DAYS_REMAINING = 1
INCLUDE_UNKNOWN_DEADLINES = True
MIN_SALARY_BDT = 16000  # Known minimum salary must be strictly above this amount.
KEEP_NEGOTIABLE_SALARY = True  # Include listings explicitly marked Negotiable.
DETAIL_REQUEST_DELAY_SECONDS = 0.15

TRACKER_FILENAME = "bdjobs_job_tracker.xlsx"
# Optional: add old v5 Excel filenames here. If empty, v6 auto-imports
# bdjobs_jobs_*.xlsx files found beside this script on its first run.
LEGACY_EXCEL_FILES: list[str] = []
# ==================================================================================


if __name__ == "__main__":
    try:
        print_banner()
        count, tracker_file, new_file = run_tracker()
        print_summary(count, tracker_file, new_file)
    except KeyboardInterrupt:
        print(_style("\nStopped.", _C.YELLOW, _C.BOLD))
    except Exception as exc:
        log.exception("Run failed: %s", exc)
        raise
