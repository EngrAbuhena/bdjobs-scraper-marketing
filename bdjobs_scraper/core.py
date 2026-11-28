"""Pure data validation, identity and business rules."""

from __future__ import annotations

import re
from datetime import date
from typing import Any
from urllib.parse import urlparse

import pandas as pd

from .config import DEFAULT_CONFIG, Config

JOB_ID_RE = re.compile(r"/h/details/(\d+)", re.IGNORECASE)
EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
JUNK_MAIL_DOMAINS = {"bdjobs.com", "example.com", "gmail.com.bd"}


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
    emails = [
        email for email in emails if email.rsplit("@", 1)[-1].lower() not in JUNK_MAIL_DOMAINS
    ]
    return "; ".join(dict.fromkeys(emails))


def _detail_text(details: dict[str, Any]) -> str:
    return " ".join(str(value) for value in details.values() if value not in (None, ""))


def _salary_values(
    raw_row: pd.Series, details: dict[str, Any]
) -> tuple[float | None, float | None]:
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
        label = str(
            details.get("JobSalaryRangeText") or details.get("JobSalaryRange") or ""
        ).strip()
        return label or "Not disclosed"
    return f"{label} / {interval}" if interval else label


def _salary_passes(
    raw_row: pd.Series, details: dict[str, Any], cfg: Config = DEFAULT_CONFIG
) -> bool:
    minimum, maximum = _salary_values(raw_row, details)
    if minimum is not None:
        return minimum > cfg.min_salary_bdt
    if maximum is not None:
        return maximum > cfg.min_salary_bdt
    label = str(details.get("JobSalaryRangeText") or details.get("JobSalaryRange") or "")
    return cfg.keep_negotiable_salary and "negotiable" in label.casefold()


def _title_is_relevant(title: str, cfg: Config = DEFAULT_CONFIG) -> bool:
    normalized = title.casefold()
    if cfg.excluded_title_phrase.strip() and cfg.excluded_title_phrase.casefold() in normalized:
        return False
    return any(term.strip().casefold() in normalized for term in cfg.role_keywords if term.strip())


def _excluded_listing(title: Any, company: Any) -> bool:
    """Case-insensitive substring exclusions; applies to old and newly scraped rows."""
    title_text = "" if _blank(title) else str(title).casefold()
    company_text = "" if _blank(company) else str(company).casefold()
    return "merchandising" in title_text or any(
        term in company_text for term in ("real estate", "properties", "travels", "insurance")
    )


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


def _blank(value: Any) -> bool:
    if value is None:
        return True
    try:
        return bool(pd.isna(value)) or str(value).strip() == ""
    except (TypeError, ValueError):
        return str(value).strip() == ""


def exclusion_mask(frame: pd.DataFrame) -> pd.Series:
    """Vectorized equivalent of _excluded_listing, including null/non-string values."""
    title = frame["Job Position"].fillna("").astype(str).str.casefold()
    company = frame["Company Name"].fillna("").astype(str).str.casefold()
    return title.str.contains("merchandising", regex=False) | company.str.contains(
        r"real estate|properties|travels|insurance", regex=True
    )


def valid_http_url(value: Any) -> bool:
    if _blank(value):
        return False
    try:
        parts = urlparse(str(value).strip())
        return parts.scheme.lower() in {"http", "https"} and bool(parts.hostname)
    except ValueError:
        return False
