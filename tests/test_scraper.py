"""Offline tests. No BDJobs network requests are made."""

import importlib.util
import sys
import tempfile
import types
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

import pandas as pd
from openpyxl import load_workbook

# Use a stub so tests never depend on JobSpy's network behavior.
if "jobspy" not in sys.modules:
    jobspy = types.ModuleType("jobspy")
    jobspy.scrape_jobs = lambda **kwargs: pd.DataFrame()
    sys.modules["jobspy"] = jobspy

ROOT = Path(__file__).resolve().parents[1]
spec = importlib.util.spec_from_file_location("scraper", ROOT / "bdjobs_scraper_v10.py")
scraper = importlib.util.module_from_spec(spec)
spec.loader.exec_module(scraper)


class ScraperTests(unittest.TestCase):
    def test_exclusions_are_case_insensitive(self):
        self.assertTrue(scraper._excluded_listing("Sales Merchandising", "Acme"))
        for company in ("ABC Real Estate", "ABC Properties", "ABC Travels", "ABC Insurance"):
            with self.subTest(company=company):
                self.assertTrue(scraper._excluded_listing("Sales", company.upper()))
        self.assertFalse(scraper._excluded_listing("Sales Executive", "Acme"))

    def test_salary_threshold(self):
        self.assertFalse(scraper._salary_passes(pd.Series({"_raw_min": 16000}), {}))
        self.assertTrue(scraper._salary_passes(pd.Series({"_raw_min": 16001}), {}))
        self.assertTrue(
            scraper._salary_passes(pd.Series(dtype=object), {"JobSalaryRangeText": "Negotiable"})
        )

    def test_one_calendar_month_and_listing_identity(self):
        self.assertEqual(scraper._one_month_after(date(2026, 1, 31)), date(2026, 2, 28))
        self.assertEqual(scraper._one_month_after(date(2026, 11, 1)), date(2026, 12, 1))
        self.assertEqual(
            scraper._listing_key(pd.Series({"Job URL": "https://bdjobs.com/h/details/101?x=1"})),
            "bdjobs:101",
        )
        self.assertIsNone(
            scraper._listing_key(pd.Series({"Job Position": "Sales", "Company Name": "Acme"}))
        )

    def test_cleanup_and_workbook_layout(self):
        today = date(2026, 11, 1)
        rows = [
            {
                "Status": "New",
                "Job Position": "Sales A",
                "Job URL": "https://bdjobs.com/h/details/1",
                "Application Deadline": "2026-10-30",
            },
            {
                "Status": "Applied",
                "Job Position": "Sales B",
                "Job URL": "https://bdjobs.com/h/details/2",
                "Application Deadline": "2026-10-30",
                "Applied Date": "13-02-2026",
                "Notes": "keep",
            },
        ]
        frame = scraper._normalize_tracker(pd.DataFrame(rows), "New")
        cleaned, count = scraper.remove_expired_jobs(frame, today)
        self.assertEqual(count, 1)
        self.assertEqual(cleaned.iloc[0]["Status"], "Applied")
        self.assertEqual(scraper.TRACKER_COLUMNS[:3], ["Status", "Job URL", "Job Position"])
        self.assertEqual(scraper.TRACKER_COLUMNS[-2:], ["Follow-up Date", "Notes"])
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "test.xlsx"
            sheets = scraper.build_work_sheets(cleaned, cleaned.iloc[:0], today, ["Dhaka"])
            scraper.write_workbook(path, sheets, today, {"bdjobs:1": date(2026, 12, 1)})
            book = load_workbook(path)
            self.assertEqual(book[scraper.BLOCKLIST_SHEET].sheet_state, "hidden")
            self.assertEqual(
                scraper.load_blocked_keys(path, today), {"bdjobs:1": date(2026, 12, 1)}
            )
            self.assertEqual(scraper.load_blocked_keys(path, date(2026, 12, 1)), {})
            tracker = book["Tracker"]
            headers = {c.value: c.column for c in tracker[1]}
            cell = tracker.cell(2, headers["Applied Date"])
            self.assertEqual(cell.value, datetime(2026, 2, 13))
            self.assertEqual(cell.number_format, "dd-mm-yyyy")
            self.assertEqual(tracker.cell(2, headers["Notes"]).value, "keep")
            self.assertTrue(tracker.cell(2, headers["Job URL"]).hyperlink)
            self.assertTrue(tracker.conditional_formatting)
            summary = dict(book["Summary"].values)
            self.assertTrue(summary["Total jobs tracked"].startswith("="))

    def test_same_title_and_company_other_listing_is_not_blocked(self):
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
            patch.object(scraper, "SEARCH_TERMS", ["sales"]),
            patch.object(scraper, "DETAIL_REQUEST_DELAY_SECONDS", 0),
        ):
            found = scraper.collect_current_jobs(set(), ["Dhaka"], {"bdjobs:101"})
        keys = {scraper._job_key(row) for _, row in found.iterrows()}
        self.assertEqual(keys, {"bdjobs:102", "bdjobs:103"})


if __name__ == "__main__":
    unittest.main()
