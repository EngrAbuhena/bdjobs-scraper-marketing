"""Regression comparisons against the retained v11 reference implementation."""

import importlib.util
from datetime import date
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from bdjobs_scraper import core, excel, models, tracker


@pytest.fixture(scope="module")
def v11():
    path = Path(__file__).resolve().parents[1] / "bdjobs_scraper_v11_0_0.py"
    spec = importlib.util.spec_from_file_location("legacy_v11", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_schema_and_color_parity(v11):
    assert models.JOB_COLUMNS == v11.JOB_COLUMNS
    assert models.TRACKER_COLUMNS == v11.TRACKER_COLUMNS
    assert models.STATUS_OPTIONS == v11.STATUS_OPTIONS
    assert models.STATUS_COLORS == v11.STATUS_COLORS


@pytest.mark.parametrize(
    "title,company",
    [
        ("Sales Merchandising Manager", "Acme"),
        ("Sales Manager", "Great Properties"),
        ("Marketing Officer", "Usual Company"),
        ("Digital Marketing", "Acme"),
        ("Business Development", "ACME Travels"),
        ("Sales", None),
    ],
)
def test_filters_match_v11(v11, title, company):
    assert core._title_is_relevant(title) == v11._title_is_relevant(title)
    assert core._excluded_listing(title, company) == v11._excluded_listing(title, company)


@pytest.mark.parametrize(
    "data,details",
    [
        ({"_raw_min": 16000}, {}),
        ({"_raw_min": 16001}, {}),
        ({"_raw_max": 25000}, {}),
        ({}, {"JobSalaryRangeText": "Negotiable"}),
        ({}, {"JobSalaryRangeText": "Not disclosed"}),
    ],
)
def test_salary_matches_v11(v11, data, details):
    row = pd.Series(data, dtype=object)
    assert core._salary_passes(row, details) == v11._salary_passes(row, details)
    assert core._salary_label(row, details) == v11._salary_label(row, details)


def test_derived_sheets_and_excel_rules_match_v11(v11, tmp_path):
    frame = pd.DataFrame(
        [
            {
                "Status": "New",
                "Job URL": "https://bdjobs.com/h/details/1",
                "Job Position": "Sales",
                "Company Name": "Acme",
                "Application Deadline": "2026-11-15",
                "First Seen": "2026-11-13",
            },
            {
                "Status": "Review Later",
                "Job URL": "https://bdjobs.com/h/details/2",
                "Job Position": "Marketing",
                "Company Name": "Other",
                "Application Deadline": "2026-11-20",
                "Follow-up Date": "2026-11-12",
            },
        ]
    )
    f1 = v11._normalize_tracker(frame, "New")
    f2 = tracker._normalize_tracker(frame, "New")
    today = date(2026, 11, 13)
    old = v11.build_work_sheets(f1, f1.iloc[:1], today, ["Dhaka"])
    new = tracker.build_work_sheets(f2, f2.iloc[:1], today, ["Dhaka"])
    for sheet in old:
        pd.testing.assert_frame_equal(old[sheet], new[sheet])
    p1, p2 = tmp_path / "old.xlsx", tmp_path / "new.xlsx"
    v11.write_workbook(p1, old, today, {"bdjobs:10": date(2026, 12, 1)})
    excel.write_workbook(p2, new, today, {"bdjobs:10": date(2026, 12, 1)})
    w1, w2 = load_workbook(p1), load_workbook(p2)
    assert w1.sheetnames == w2.sheetnames
    for sheet in w1.sheetnames:
        if sheet == "Excluded Job Keys":
            assert list(w1[sheet].values) == list(w2[sheet].values)
        elif sheet == "Summary":
            assert list(w1[sheet].values) == list(w2[sheet].values)
        else:
            a, b = w1[sheet], w2[sheet]
            assert [x.value for x in a[1]] == [x.value for x in b[1]]
            assert len(a.conditional_formatting) == len(b.conditional_formatting)
            assert len(a.data_validations.dataValidation) == len(b.data_validations.dataValidation)
