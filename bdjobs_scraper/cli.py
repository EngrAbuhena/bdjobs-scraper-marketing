"""Command line and run orchestration."""

from __future__ import annotations

import argparse
import json
import logging
import re
import sys
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from typing import Sequence

from .config import BANGLADESH_TZ, DEFAULT_CONFIG, Config
from .core import _blank, exclusion_mask
from .excel import write_workbook
from .models import Status
from .scraper import collect_current_jobs
from .tracker import (
    _listing_key,
    _one_month_after,
    build_work_sheets,
    load_blocked_keys,
    load_tracker,
    merge_into_tracker,
    remove_expired_jobs,
)
from .ui import _C, _LogFormatter, _style, print_banner, print_section, print_summary

log = logging.getLogger(__name__)


def _known_locations() -> dict:
    try:
        from jobspy.bdjobs.constant import locations

        return locations
    except (ImportError, AttributeError):
        return {}


def choose_locations(cfg: Config) -> list[str]:
    """Show the existing numbered menu; non-interactive runs use defaults."""
    fallback = list(cfg.default_locations) or [""]
    if not cfg.ask_location_each_run or not sys.stdin or not sys.stdin.isatty():
        log.info(
            "Location menu skipped; using default: %s",
            ", ".join(x or "ALL Bangladesh" for x in fallback),
        )
        return fallback
    known = _known_locations()
    options = list(cfg.location_menu) + ["ALL (whole Bangladesh)"]
    print_section("Where should I search?")
    for number, name in enumerate(options, start=1):
        marker = _style(f"{number:>2}", _C.CYAN, _C.BOLD)
        print(f"  {marker}) {name}")
    print(
        _style("Pick one or more: e.g. 1  |  1,2  |  or type a district name like Gazipur.", _C.DIM)
    )
    while True:
        try:
            label = _style("Location choice", _C.GREEN, _C.BOLD)
            raw = input(
                f"{label} [Enter = {', '.join(x or 'ALL Bangladesh' for x in fallback)}]: "
            ).strip()
        except EOFError:
            return fallback
        if not raw:
            return fallback
        chosen = []
        for token in (part.strip() for part in re.split(r"[,;]+", raw)):
            if not token:
                continue
            if token.casefold() in {"all", "a"} or token == str(len(options)):
                return [""]
            if token.isdigit() and 1 <= int(token) <= len(cfg.location_menu):
                chosen.append(cfg.location_menu[int(token) - 1])
            elif not known or token.casefold() in known:
                chosen.append(token)
            else:
                print(f"  '{token}' is not on the menu or BDJobs' district list — try again.")
                break
        else:
            if chosen:
                return list(dict.fromkeys(chosen))


def run_tracker(
    cfg: Config = DEFAULT_CONFIG,
    *,
    locations: Sequence[str] | None = None,
    dry_run: bool = False,
) -> tuple[int, Path, Path]:
    """Collect and prepare the tracker. A dry run performs no workbook writes."""
    if not cfg.search_terms or not cfg.role_keywords:
        raise ValueError("At least one search term and role keyword is required.")
    if cfg.results_per_search < 1 or cfg.min_salary_bdt < 0 or cfg.min_days_remaining < 0:
        raise ValueError(
            "Results must be positive; salary and days remaining must be non-negative."
        )
    if cfg.detail_request_delay_seconds < 0:
        raise ValueError("Detail request delay must be non-negative.")
    locations = list(locations) if locations is not None else choose_locations(cfg)
    if not locations:
        raise ValueError("Select at least one location (use ALL for nationwide).")
    tracker_path = cfg.data_dir / cfg.tracker_filename
    tracker = load_tracker(tracker_path, cfg)
    today = datetime.now(BANGLADESH_TZ).date()
    blocked = load_blocked_keys(tracker_path, today)
    not_fit = (
        tracker["Status"]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.casefold()
        .eq(Status.NOT_A_FIT.value.casefold())
    )
    removed_not_fit = int(not_fit.sum())
    for _, row in tracker.loc[not_fit].iterrows():
        key = _listing_key(row)
        if key:
            blocked[key] = _one_month_after(today)
        else:
            log.warning(
                "Not a Fit row has no usable listing URL; it cannot be suppressed reliably."
            )
    tracker = tracker.loc[~not_fit].reset_index(drop=True)
    if removed_not_fit:
        log.info("Removed and remembered %d Not a Fit job(s).", removed_not_fit)
    excluded = exclusion_mask(tracker)
    excluded_count = int(excluded.sum())
    tracker = tracker.loc[~excluded].reset_index(drop=True)
    if excluded_count:
        log.info("Removed %d existing job(s) matching title/company exclusions.", excluded_count)
    known = {str(value).strip() for value in tracker["Job Key"].tolist() if not _blank(value)}
    current = collect_current_jobs(known, locations, set(blocked), cfg)
    tracker, new_today = merge_into_tracker(tracker, current, today.isoformat())
    tracker, removed_expired = remove_expired_jobs(tracker, today)
    if removed_expired:
        log.info("Removed %d expired job(s) from the tracker (Applied jobs kept).", removed_expired)
    sheets = build_work_sheets(
        tracker, new_today, today, list(locations), removed_expired, removed_not_fit
    )
    daily_path = cfg.data_dir / f"bdjobs_new_jobs_{today.strftime('%d_%B_%Y')}.xlsx"
    if dry_run:
        log.info(
            "DRY RUN: would add %d job(s), remove %d Not a Fit and %d expired; no files changed.",
            len(new_today),
            removed_not_fit,
            removed_expired,
        )
    else:
        write_workbook(tracker_path, sheets, today, blocked)
        write_workbook(daily_path, {"New Today": sheets["New Today"]}, today)
        log.info("Tracker updated: %s", tracker_path)
    log.info(
        "Action queue: %d | Due follow-ups: %d",
        len(sheets["Action Queue"]),
        len(sheets["Due Follow-ups"]),
    )
    return len(new_today), tracker_path, daily_path


def _parse_locations(value: str) -> list[str]:
    locations = [part.strip() for part in value.split(",") if part.strip()]
    if not locations:
        raise argparse.ArgumentTypeError(
            "Provide at least one location, e.g. Dhaka,Rangpur or ALL."
        )
    if any(part.casefold() in {"all", "bangladesh"} for part in locations):
        if len(locations) != 1:
            raise argparse.ArgumentTypeError("ALL must be the only location.")
        return [""]
    known = _known_locations()
    if known:
        invalid = [part for part in locations if part.casefold() not in known]
        if invalid:
            raise argparse.ArgumentTypeError(f"Unknown BDJobs location(s): {', '.join(invalid)}")
    else:
        log.warning("Could not load JobSpy location list; provided names cannot be validated.")
    return list(dict.fromkeys(locations))


class JsonLogFormatter(logging.Formatter):
    def format(self, record: logging.LogRecord) -> str:
        data = {"level": record.levelname, "logger": record.name, "message": record.getMessage()}
        if record.exc_info:
            data["exception"] = self.formatException(record.exc_info)
        return json.dumps(data, ensure_ascii=False)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Search BDJobs and maintain an Excel application tracker."
    )
    parser.add_argument(
        "--locations", help="Comma-separated BDJobs locations, or ALL. Skips the menu."
    )
    parser.add_argument(
        "--min-salary", type=int, help="Strict minimum salary threshold in BDT (default: 16000)."
    )
    parser.add_argument(
        "--dry-run", action="store_true", help="Search and report results without writing files."
    )
    parser.add_argument("--debug", action="store_true", help="Show debug logging.")
    parser.add_argument(
        "--json-logs", action="store_true", help="Emit application log entries as JSON lines."
    )
    args = parser.parse_args(argv)
    handler = logging.StreamHandler()
    handler.setFormatter(
        JsonLogFormatter()
        if args.json_logs
        else _LogFormatter("%(asctime)s | %(levelname)s | %(message)s", datefmt="%H:%M:%S")
    )
    root = logging.getLogger()
    root.handlers.clear()
    root.addHandler(handler)
    root.setLevel(logging.DEBUG if args.debug else logging.INFO)
    if args.min_salary is not None and args.min_salary < 0:
        parser.error("--min-salary must be non-negative")
    cfg = (
        replace(DEFAULT_CONFIG, min_salary_bdt=args.min_salary)
        if args.min_salary is not None
        else DEFAULT_CONFIG
    )
    try:
        locations = _parse_locations(args.locations) if args.locations is not None else None
    except argparse.ArgumentTypeError as exc:
        parser.error(str(exc))
    if not args.json_logs:
        print_banner()
        print_section("BDJobs run started")
    try:
        count, tracker, daily = run_tracker(cfg, locations=locations, dry_run=args.dry_run)
    except KeyboardInterrupt:
        log.warning("Stopped by user.")
        return 130
    except (ValueError, OSError, RuntimeError) as exc:
        log.error("Run failed: %s", exc, exc_info=args.debug)
        return 1
    if not args.json_logs:
        if args.dry_run:
            print(f"Dry run: {count} new matching job(s); no files changed.")
        else:
            print_summary(count, tracker, daily)
    return 0
