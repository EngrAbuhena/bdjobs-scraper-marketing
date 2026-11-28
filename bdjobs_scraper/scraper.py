"""JobSpy searches and resilient BDJobs details requests."""

from __future__ import annotations

import logging
import re
import time
from datetime import datetime, timedelta
from typing import Any
from urllib.parse import urlparse

import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from .config import BANGLADESH_TZ, DEFAULT_CONFIG, DETAILS_API, Config
from .core import (
    JOB_ID_RE,
    _column,
    _detail_text,
    _job_key,
    _parse_deadline,
    _salary_label,
    _salary_passes,
    _title_is_relevant,
    exclusion_mask,
    extract_emails,
    valid_http_url,
)
from .models import JOB_COLUMNS

log = logging.getLogger(__name__)
ONLY_FEMALE_RE = re.compile(r"\bonly\s+females?\b|\bfemales?\s+only\b", re.IGNORECASE)


def scrape_jobs(**kwargs):
    """Import lazily: offline tests and CLI help do not require JobSpy."""
    try:
        from jobspy import scrape_jobs as jobspy_scrape
    except ImportError as exc:
        raise RuntimeError(
            "Install dependencies: python -m pip install -r requirements.txt"
        ) from exc
    return jobspy_scrape(**kwargs)


def create_details_session() -> requests.Session:
    """Retry transient GET failures only; keep requests sequential and rate-limited."""
    session = requests.Session()
    retry = Retry(
        total=2,
        connect=2,
        read=2,
        status=2,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset({"GET"}),
        respect_retry_after_header=True,
    )
    session.mount("https://", HTTPAdapter(max_retries=retry))
    return session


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


def collect_current_jobs(
    known_job_keys: set[str] | None = None,
    locations: list[str] | None = None,
    blocked_job_keys: set[str] | None = None,
    cfg: Config = DEFAULT_CONFIG,
) -> pd.DataFrame:
    """Search locations; exclude blocked jobs before fetching details."""
    locations = locations or [""]
    collected: list[pd.DataFrame] = []
    successful_searches = 0
    failed_searches = 0
    for location in locations:
        for term in cfg.search_terms:
            log.info(
                "Searching %r | location=%s | job type=%s",
                term,
                location or "all Bangladesh",
                cfg.job_type or "any",
            )
            try:
                raw = scrape_jobs(
                    site_name="bdjobs",
                    search_term=term,
                    location=location,
                    job_type=cfg.job_type or None,
                    results_wanted=cfg.results_per_search,
                    hours_old=cfg.hours_old,
                    fetch_description=False,
                    verbose=1,
                )
            except (requests.RequestException, ValueError, TypeError, RuntimeError, OSError) as exc:
                log.warning("Search %r in %r failed: %s", term, location or "all Bangladesh", exc)
                failed_searches += 1
                continue
            if raw is None:
                log.warning(
                    "Search %r in %r returned no result object.", term, location or "all Bangladesh"
                )
                failed_searches += 1
                continue
            successful_searches += 1
            if not raw.empty:
                collected.append(raw)
                log.info(
                    "Received %d result(s) for %r in %s",
                    len(raw),
                    term,
                    location or "all Bangladesh",
                )

    if failed_searches and not successful_searches:
        raise RuntimeError(
            "All searches failed; tracker was not modified. Check your network and JobSpy installation."
        )
    if failed_searches:
        log.warning("Results may be incomplete: %d search(es) failed.", failed_searches)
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

    # Do not export malformed links or use them for listing identity.
    valid = out["Job URL"].map(valid_http_url)
    if (~valid).any():
        log.warning("Dropped %d result(s) with invalid Job URL.", int((~valid).sum()))
    out = out.loc[valid].copy()
    if out.empty:
        return pd.DataFrame(columns=JOB_COLUMNS)
    out["_key"] = out.apply(_job_key, axis=1)
    out = out.drop_duplicates(subset="_key", keep="first").reset_index(drop=True)
    before = len(out)
    out = out.loc[~out["_key"].isin(blocked_job_keys or set())].copy()
    log.info("Not a Fit blocklist removed %d result(s).", before - len(out))
    before = len(out)
    out = out.loc[~exclusion_mask(out)].copy()
    log.info("Title/company exclusions removed %d result(s).", before - len(out))
    before = len(out)
    out = out.loc[
        out["Job Position"].map(lambda title: _title_is_relevant(title, cfg))
    ].reset_index(drop=True)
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
    log.info("Fetching details for %d new title-matching result(s).", len(out))
    with create_details_session() as session:
        session.headers.update(
            {
                "User-Agent": "Mozilla/5.0 (X11; Ubuntu; Linux x86_64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
                "Referer": "https://bdjobs.com/",
            }
        )
        for index, job_url in enumerate(out["Job URL"].tolist(), start=1):
            details_list.append(fetch_bdjobs_details(job_url, session))
            if index % 10 == 0 or index == len(out):
                log.info("Checked details %d/%d", index, len(out))
            if cfg.detail_request_delay_seconds and index < len(out):
                time.sleep(cfg.detail_request_delay_seconds)

    deadlines: list[str] = []
    emails: list[str] = []
    salaries: list[str] = []
    gender_ok: list[bool] = []
    salary_ok: list[bool] = []
    for (_, row), details in zip(out.iterrows(), details_list):
        deadline = _parse_deadline(details.get("DeadlineDB")) or _parse_deadline(
            details.get("Deadline")
        )
        if deadline is None and (details.get("DeadlineDB") or details.get("Deadline")):
            log.warning("Unparseable deadline for %s; treating as unknown.", row["Job URL"])
        deadlines.append(deadline.isoformat() if deadline else "")
        text = _detail_text(details)
        emails.append(extract_emails(text))
        salaries.append(_salary_label(row, details))
        gender_ok.append(not bool(ONLY_FEMALE_RE.search(text)))
        salary_ok.append(_salary_passes(row, details, cfg))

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
    cutoff = today + timedelta(days=cfg.min_days_remaining)
    parsed_deadline = pd.to_datetime(out["Application Deadline"], errors="coerce").dt.date
    known = parsed_deadline.notna()
    deadline_ok = (known & (parsed_deadline >= cutoff)) | (~known & cfg.include_unknown_deadlines)
    before = len(out)
    out = out.loc[deadline_ok].copy()
    log.info("Deadline cutoff %s removed %d result(s).", cutoff.isoformat(), before - len(out))

    if out.empty:
        new_valid = pd.DataFrame(columns=JOB_COLUMNS)
    else:
        new_valid = out[JOB_COLUMNS].reset_index(drop=True)
    return pd.concat([already_tracked, new_valid], ignore_index=True, sort=False)[JOB_COLUMNS]
