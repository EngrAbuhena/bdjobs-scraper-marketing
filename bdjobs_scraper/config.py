"""Default configuration. CLI options override these settings per run."""

from dataclasses import dataclass
from pathlib import Path
from zoneinfo import ZoneInfo

PROJECT_DIR = Path(__file__).resolve().parent.parent
BANGLADESH_TZ = ZoneInfo("Asia/Dhaka")
DETAILS_API = "https://gateway.bdjobs.com/jobapply/api/JobSubsystem/Job-Details"


@dataclass(frozen=True)
class Config:
    ask_location_each_run: bool = True
    default_locations: tuple[str, ...] = ("Dhaka",)
    location_menu: tuple[str, ...] = (
        "Dhaka",
        "Rangpur",
        "Chattogram",
        "Gazipur",
        "Narayanganj",
        "Sylhet",
        "Rajshahi",
        "Khulna",
    )
    job_type: str = "fulltime"
    search_terms: tuple[str, ...] = (
        "marketing",
        "sales",
        "business development",
        "B2B sales",
        "corporate sales",
    )
    role_keywords: tuple[str, ...] = (
        "marketing",
        "sales",
        "business development",
        "B2B sales",
        "corporate sales",
    )
    excluded_title_phrase: str = "Digital Marketing"
    results_per_search: int = 100
    hours_old: int | None = None
    min_days_remaining: int = 1
    include_unknown_deadlines: bool = True
    min_salary_bdt: int = 16000
    keep_negotiable_salary: bool = True
    detail_request_delay_seconds: float = 0.15
    tracker_filename: str = "bdjobs_job_tracker.xlsx"
    legacy_excel_files: tuple[str, ...] = ()
    data_dir: Path = PROJECT_DIR


DEFAULT_CONFIG = Config()
