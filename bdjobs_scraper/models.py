"""Shared tracker schema, status choices and Excel color palette."""

from enum import Enum


class Status(str, Enum):
    NEW = "New"
    NEEDS_REVIEW = "Needs Review"
    TO_APPLY = "To Apply"
    APPLIED = "Applied"
    REVIEW_LATER = "Review Later"
    NOT_A_FIT = "Not a Fit"
    PREVIOUSLY_SEEN = "Previously Seen"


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
    "Status",
    "Job URL",
    "Job Position",
    "Company Name",
    "Salary",
    "Location",
    "Email",
    "Job Type",
    "Posted Date",
    "Application Deadline",
    "Applied Date",
    "First Seen",
    "Last Seen",
    "Job Key",
    "Follow-up Date",
    "Notes",
]
STATUS_OPTIONS = [status.value for status in Status]

# (fill color, font color) pairs used for full-row coloring, the live Excel
# conditional-formatting rules, and the Summary legend.
STATUS_COLORS: dict[str, tuple[str, str]] = {
    Status.NEW.value: ("D6EAF8", "1A5276"),  # light blue / dark blue — fresh, needs attention
    Status.NEEDS_REVIEW.value: ("E8DAEF", "6C3483"),  # light purple / dark purple — evaluate
    Status.TO_APPLY.value: ("FCF3CF", "7D6608"),  # light yellow / dark amber — action pending
    Status.APPLIED.value: ("D5F5E3", "1E8449"),  # light green / dark green — success
    Status.REVIEW_LATER.value: ("FDEBD0", "935116"),  # light orange / dark orange — deferred
    Status.NOT_A_FIT.value: ("E5E7E9", "616A6B"),  # light grey / dark grey — dismissed
    Status.PREVIOUSLY_SEEN.value: (
        "EFEBE9",
        "6D4C41",
    ),  # pale beige / muted brown — old, already seen
}
DEADLINE_EXPIRED_COLORS = ("F5B7B1", "922B21")  # red: deadline already passed
DEADLINE_SOON_COLORS = ("FAD7A0", "9C640C")  # orange: 3 days or fewer left
DEADLINE_WEEK_COLORS = ("FCF3CF", "9A7D0A")  # yellow: 7 days or fewer left
DEADLINE_LEGEND_COLORS = {
    "Deadline expired": DEADLINE_EXPIRED_COLORS,
    "Deadline within 3 days": DEADLINE_SOON_COLORS,
    "Deadline within 7 days": DEADLINE_WEEK_COLORS,
}


BLOCKLIST_SHEET = "Excluded Job Keys"
