"""Tracker merging, cleanup, suppression history and sheet contents."""

from __future__ import annotations

import logging
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pandas as pd

from .config import BANGLADESH_TZ, DEFAULT_CONFIG, Config
from .core import _blank, _job_key
from .models import BLOCKLIST_SHEET, JOB_COLUMNS, STATUS_OPTIONS, TRACKER_COLUMNS, Status

log = logging.getLogger(__name__)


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


def load_tracker(tracker_path: Path, cfg: Config = DEFAULT_CONFIG) -> pd.DataFrame:
    """Load the persistent tracker or import previous dated v5 spreadsheets."""
    if tracker_path.exists():
        log.info("Loading existing tracker: %s", tracker_path.name)
        try:
            saved = pd.read_excel(tracker_path, sheet_name="Tracker")
        except ValueError:
            saved = pd.read_excel(tracker_path, sheet_name=0)
        return _normalize_tracker(saved, default_status=Status.NEW.value)

    seed_paths: list[Path] = []
    for configured in cfg.legacy_excel_files:
        path = Path(configured)
        if not path.is_absolute():
            path = cfg.data_dir / path
        if path.exists() and path not in seed_paths:
            seed_paths.append(path)
    if not seed_paths:
        seed_paths = sorted(cfg.data_dir.glob("bdjobs_jobs_*.xlsx"))

    imported: list[pd.DataFrame] = []
    for path in seed_paths:
        if path.name == tracker_path.name:
            continue
        try:
            old = pd.read_excel(path, sheet_name=0)
            if "Job Position" not in old.columns or "Job URL" not in old.columns:
                log.warning("Skipping %s: it doesn't look like a BDJobs export.", path.name)
                continue
            old = _normalize_tracker(old, default_status=Status.NEEDS_REVIEW.value)
            # Make the seed import visible as history, not as newly scraped jobs.
            old["Status"] = old["Status"].replace(Status.NEW.value, Status.NEEDS_REVIEW.value)
            today = datetime.now(BANGLADESH_TZ).date().isoformat()
            old["First Seen"] = old["First Seen"].replace("", today)
            old["Last Seen"] = old["Last Seen"].replace("", today)
            imported.append(old)
            log.info("Imported %d previously seen listing(s) from %s", len(old), path.name)
        except (OSError, ValueError, KeyError, TypeError) as exc:
            log.warning("Could not import %s: %s", path.name, exc)

    if not imported:
        log.info("No old tracker/export found; starting a fresh tracker.")
        return pd.DataFrame(columns=TRACKER_COLUMNS)

    combined = pd.concat(imported, ignore_index=True, sort=False)
    combined = _normalize_tracker(combined, default_status=Status.NEEDS_REVIEW.value)
    combined = combined.drop_duplicates(subset="Job Key", keep="first").reset_index(drop=True)
    return combined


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
    return bool(re.fullmatch(r"bdjobs:\d+", key) or ("|" not in key and "." in key.split("/")[0]))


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
            raise ValueError(
                "Invalid Excluded Job Keys sheet; refusing to erase dismissal history."
            )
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
                    raise ValueError(
                        f"Invalid suppression expiry for {key!r}; cannot safely load history."
                    )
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
    tracker = _normalize_tracker(tracker, default_status=Status.NEW.value)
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
                    "Status": Status.NEW.value,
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
    all_rows = _normalize_tracker(all_rows, default_status=Status.NEW.value)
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
    removable = expired & ~status.eq(Status.APPLIED.value.casefold())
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
    due_review = status.eq(Status.REVIEW_LATER.value.casefold()) & (
        follow_up_dates.isna() | (follow_up_dates <= pd.Timestamp(today))
    )
    action_mask = (
        status.isin(
            {
                Status.NEW.value.casefold(),
                Status.NEEDS_REVIEW.value.casefold(),
                Status.TO_APPLY.value.casefold(),
            }
        )
        | due_review
    )
    action_queue = _sorted_by_deadline(tracker.loc[action_mask].copy())
    due_followups = _sorted_by_deadline(tracker.loc[due_review].copy())
    return {
        "Summary": build_summary_sheet(
            tracker,
            new_today,
            action_queue,
            due_followups,
            today,
            locations,
            removed_expired,
            removed_not_fit,
        ),
        "Tracker": tracker,
        "New Today": new_today,
        "Action Queue": action_queue,
        "Due Follow-ups": due_followups,
    }
