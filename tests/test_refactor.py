"""Offline tests for v11: business rules, workbook compatibility, and CLI safety."""

import hashlib
from dataclasses import replace
from datetime import date, datetime
from unittest.mock import patch

import pandas as pd
import pytest
import requests
from openpyxl import load_workbook

from bdjobs_scraper import cli, core, excel, scraper, tracker
from bdjobs_scraper.config import DEFAULT_CONFIG
from bdjobs_scraper.models import BLOCKLIST_SHEET, STATUS_OPTIONS, TRACKER_COLUMNS, Status


@pytest.fixture
def cfg(tmp_path):
    return replace(
        DEFAULT_CONFIG,
        data_dir=tmp_path,
        ask_location_each_run=False,
        search_terms=("sales",),
        detail_request_delay_seconds=0,
    )


@pytest.mark.parametrize(
    "amount,detail,expected",
    [
        (16000, {}, False),
        (16001, {}, True),
        (20000, {}, True),
        (10000, {}, False),
        (None, {"JobSalaryRangeText": "Negotiable"}, True),
        (None, {"JobSalaryRangeText": "Not disclosed"}, False),
    ],
)
def test_salary_rules(amount, detail, expected):
    assert core._salary_passes(pd.Series({"_raw_min": amount}), detail) is expected


def test_config_is_injected_without_mutating_default():
    custom = replace(DEFAULT_CONFIG, min_salary_bdt=25000, role_keywords=("finance",))
    assert not core._salary_passes(pd.Series({"_raw_min": 20000}), {}, custom)
    assert core._salary_passes(pd.Series({"_raw_min": 20000}), {}, DEFAULT_CONFIG)
    assert core._title_is_relevant("Finance Officer", custom)
    assert not core._title_is_relevant("Finance Officer", DEFAULT_CONFIG)


@pytest.mark.parametrize(
    "title,company,expected",
    [
        ("Sales Merchandising", "Acme", True),
        ("Sales", "ABC Real Estate", True),
        ("Sales", "XYZ Properties", True),
        ("Sales", "X Travels", True),
        ("Sales", "X INSURANCE", True),
        ("Sales", "Acme", False),
        (None, None, False),
    ],
)
def test_vectorized_and_single_listing_exclusions_match(title, company, expected):
    frame = pd.DataFrame([{"Job Position": title, "Company Name": company}])
    assert bool(core.exclusion_mask(frame).iloc[0]) is expected
    assert core._excluded_listing(title, company) is expected


@pytest.mark.parametrize(
    "url,expected",
    [
        ("https://bdjobs.com/h/details/101?ref=abc", True),
        ("http://example.com/2", True),
        ("example.com/no-scheme", False),
        ("https:///broken", False),
        ("", False),
    ],
)
def test_valid_url(url, expected):
    assert core.valid_http_url(url) is expected


def test_status_schema_and_columns():
    assert Status.APPLIED.value == "Applied"
    assert len(STATUS_OPTIONS) == 7
    assert TRACKER_COLUMNS[:3] == ["Status", "Job URL", "Job Position"]
    assert TRACKER_COLUMNS[-2:] == ["Follow-up Date", "Notes"]


def test_calendar_month_and_identifiers():
    assert tracker._one_month_after(date(2026, 1, 31)) == date(2026, 2, 28)
    assert (
        tracker._listing_key(pd.Series({"Job URL": "https://bdjobs.com/h/details/99?a=b"}))
        == "bdjobs:99"
    )
    assert tracker._listing_key(pd.Series({"Job Position": "Sales", "Company Name": "X"})) is None


def test_empty_and_applied_cleanup():
    frame = tracker._normalize_tracker(
        pd.DataFrame(
            [
                {"Status": "New", "Job Position": "A", "Application Deadline": "2026-10-31"},
                {"Status": "Applied", "Job Position": "B", "Application Deadline": "2026-10-31"},
                {"Status": "New", "Job Position": "C", "Application Deadline": "2026-11-01"},
                {"Status": "New", "Job Position": "D", "Application Deadline": ""},
            ]
        ),
        "New",
    )
    out, removed = tracker.remove_expired_jobs(frame, date(2026, 11, 1))
    assert removed == 1
    assert set(out["Job Position"]) == {"B", "C", "D"}
    assert tracker.remove_expired_jobs(out.iloc[:0], date(2026, 11, 1))[1] == 0


def test_url_specific_block_and_related_jobs(cfg):
    raw = pd.DataFrame(
        [
            {
                "title": "Sales Executive",
                "company": company,
                "job_url": f"https://bdjobs.com/h/details/{i}",
                "min_amount": 25000,
            }
            for i, company in [(101, "Acme"), (102, "Acme"), (103, "Other")]
        ]
    )
    with (
        patch.object(scraper, "scrape_jobs", return_value=raw),
        patch.object(scraper, "fetch_bdjobs_details", return_value={"Deadline": "2099-12-20"}),
    ):
        got = scraper.collect_current_jobs(set(), ["Dhaka"], {"bdjobs:101"}, cfg)
    assert {core._job_key(row) for _, row in got.iterrows()} == {"bdjobs:102", "bdjobs:103"}


def test_retries_only_transient_requests():
    with scraper.create_details_session() as session:
        retry = session.get_adapter("https://bdjobs.com").max_retries
        assert retry.total == 2 and "GET" in retry.allowed_methods
        assert {429, 500, 502, 503, 504}.issubset(retry.status_forcelist)
        assert "POST" not in retry.allowed_methods


def test_transient_failure_logged_and_no_exception(caplog):
    session = requests.Session()
    with patch.object(session, "get", side_effect=requests.ConnectionError("unavailable")):
        assert scraper.fetch_bdjobs_details("https://bdjobs.com/h/details/5", session) == {}
    assert "Could not fetch BDJobs details" in caplog.text


def test_workbook_and_suppression_compatibility(tmp_path):
    today = date(2026, 11, 1)
    row = {
        "Status": "Applied",
        "Job Position": "Sales",
        "Job URL": "https://bdjobs.com/h/details/2",
        "Applied Date": "13-02-2026",
        "Notes": "keep",
        "First Seen": "2026-11-01",
    }
    frame = tracker._normalize_tracker(pd.DataFrame([row]), "New")
    sheets = tracker.build_work_sheets(frame, frame.iloc[:0], today, ["Dhaka"])
    path = tmp_path / "tracker.xlsx"
    excel.write_workbook(path, sheets, today, {"bdjobs:99": date(2026, 12, 1)})
    w = load_workbook(path)
    assert w[BLOCKLIST_SHEET].sheet_state == "hidden"
    assert tracker.load_blocked_keys(path, date(2026, 11, 30)) == {"bdjobs:99": date(2026, 12, 1)}
    assert tracker.load_blocked_keys(path, date(2026, 12, 1)) == {}
    ws = w["Tracker"]
    h = {c.value: c.column for c in ws[1]}
    assert [c.value for c in ws[1]] == TRACKER_COLUMNS
    assert ws.cell(2, h["Applied Date"]).value == datetime(2026, 2, 13)
    assert ws.cell(2, h["Applied Date"]).number_format == "dd-mm-yyyy"
    assert ws.cell(2, h["Notes"]).value == "keep"
    assert ws.cell(2, h["Job URL"]).hyperlink
    assert ws.conditional_formatting and ws.data_validations.dataValidation
    assert dict(w["Summary"].values)["Total jobs tracked"].startswith("=")


def test_legacy_v10_blocklist_migrates(tmp_path):
    path = tmp_path / "old.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        pd.DataFrame({"Status": ["New"]}).to_excel(writer, sheet_name="Tracker", index=False)
        pd.DataFrame({"Job Key": ["bdjobs:50", "sales|acme|dhaka"]}).to_excel(
            writer, sheet_name=BLOCKLIST_SHEET, index=False
        )
    assert tracker.load_blocked_keys(path, date(2026, 11, 1)) == {"bdjobs:50": date(2026, 12, 1)}


def test_dry_run_never_writes_or_changes_existing_file(cfg, tmp_path):
    frame = tracker._normalize_tracker(
        pd.DataFrame(
            [
                {
                    "Status": "Not a Fit",
                    "Job URL": "https://bdjobs.com/h/details/101",
                    "Job Position": "Sales",
                }
            ]
        ),
        "New",
    )
    path = tmp_path / cfg.tracker_filename
    excel.write_workbook(path, {"Tracker": frame}, date.today())
    before = hashlib.sha256(path.read_bytes()).hexdigest()
    with (
        patch.object(
            cli, "collect_current_jobs", return_value=pd.DataFrame(columns=tracker.JOB_COLUMNS)
        ),
        patch.object(cli, "write_workbook") as writer,
    ):
        cli.run_tracker(cfg, locations=["Dhaka"], dry_run=True)
    writer.assert_not_called()
    assert hashlib.sha256(path.read_bytes()).hexdigest() == before
    assert len(list(tmp_path.iterdir())) == 1


def test_all_failed_searches_raise_before_workbook_write(cfg, tmp_path):
    with patch.object(scraper, "scrape_jobs", side_effect=requests.ConnectionError("offline")):
        with pytest.raises(RuntimeError, match="All searches failed"):
            cli.run_tracker(cfg, locations=["Dhaka"])
    assert list(tmp_path.iterdir()) == []


def test_location_cli(monkeypatch):
    monkeypatch.setattr(cli, "_known_locations", lambda: {"dhaka": 1, "rangpur": 2})
    assert cli._parse_locations("Dhaka,Rangpur") == ["Dhaka", "Rangpur"]
    assert cli._parse_locations("ALL") == [""]
    with pytest.raises(Exception):
        cli._parse_locations("ALL,Dhaka")


def test_v10_tracker_migration_and_one_month_across_runs(cfg):
    path = cfg.data_dir / cfg.tracker_filename
    rows = pd.DataFrame(
        [
            {
                "Status": "Not a Fit",
                "Job Position": "Sales Executive",
                "Company Name": "Acme",
                "Job URL": "https://bdjobs.com/h/details/101",
                "Application Deadline": "2099-12-20",
            },
            {
                "Status": "Applied",
                "Job Position": "Sales",
                "Company Name": "Other",
                "Job URL": "https://bdjobs.com/h/details/104",
                "Application Deadline": "2026-10-01",
                "Applied Date": "13-02-2026",
                "Notes": "Interview",
            },
        ]
    )
    # v10 order is read by header names, not position.
    rows.to_excel(path, sheet_name="Tracker", index=False)
    raw = pd.DataFrame(
        [
            {
                "title": "Sales Executive",
                "company": "Acme",
                "job_url": f"https://bdjobs.com/h/details/{i}",
                "min_amount": 25000,
            }
            for i in (101, 102)
        ]
    )

    def run(day):
        with (
            patch.object(cli, "datetime") as dt,
            patch.object(scraper, "datetime") as scrape_dt,
            patch.object(scraper, "scrape_jobs", return_value=raw),
            patch.object(scraper, "fetch_bdjobs_details", return_value={"Deadline": "2099-12-20"}),
        ):
            now = pd.Timestamp(day + " 10:00", tz="Asia/Dhaka").to_pydatetime()
            dt.now.return_value = scrape_dt.now.return_value = now
            cli.run_tracker(cfg, locations=["Dhaka"])

    run("2026-11-01")
    assert tracker.load_blocked_keys(path, date(2026, 11, 1)) == {"bdjobs:101": date(2026, 12, 1)}
    frame = pd.read_excel(path, sheet_name="Tracker")
    assert set(frame["Job Key"]) == {"bdjobs:102", "bdjobs:104"}
    assert frame.loc[frame["Job Key"] == "bdjobs:104", "Notes"].iloc[0] == "Interview"
    run("2026-11-30")
    assert "bdjobs:101" not in set(pd.read_excel(path, sheet_name="Tracker")["Job Key"])
    run("2026-12-01")
    assert "bdjobs:101" in set(pd.read_excel(path, sheet_name="Tracker")["Job Key"])
    assert tracker.load_blocked_keys(path, date(2026, 12, 1)) == {}
