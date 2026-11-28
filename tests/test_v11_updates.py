"""Regression checks for updates present in the user's uploaded v11.0.0."""

import hashlib
import logging
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

import pandas as pd

from bdjobs_scraper import cli, scraper, ui
from bdjobs_scraper.config import DEFAULT_CONFIG


def test_reference_is_exact_uploaded_v11():
    source = Path(__file__).resolve().parents[1] / "bdjobs_scraper_v11_0_0.py"
    assert hashlib.sha256(source.read_bytes()).hexdigest() == (
        "6aee289fdd5218c49d37f7c9e8db9f06144a1c53204db7731ab11776ecc9efc8"
    )


def test_banner_summary_and_colors_inherited(capsys, monkeypatch, tmp_path):
    monkeypatch.setattr(ui, "_COLOR_ENABLED", False)
    ui.print_banner()
    ui.print_section("BDJobs run started")
    ui.print_summary(3, tmp_path / "bdjobs_job_tracker.xlsx", tmp_path / "new.xlsx")
    output = capsys.readouterr().out
    assert "BDJOBS SCRAPER v12.0.0" in output
    assert "== BDJobs run started ==" in output
    assert "Run complete" in output and "New matching jobs : 3" in output
    assert "bdjobs_job_tracker.xlsx" in output
    assert "\x1b[" not in output
    monkeypatch.setattr(ui, "_COLOR_ENABLED", True)
    assert ui._style("hello", ui._C.GREEN).startswith("\x1b[")
    assert ui._visible_len(ui._style("hello", ui._C.GREEN)) == 5


def test_v11_styled_log_does_not_modify_original_record(monkeypatch):
    monkeypatch.setattr(ui, "_COLOR_ENABLED", True)
    record = logging.LogRecord("test", logging.INFO, __file__, 1, "message", (), None)
    formatted = ui._LogFormatter("%(levelname)s | %(message)s").format(record)
    assert "\x1b[" in formatted and "message" in formatted
    assert record.levelname == "INFO"


def test_progress_reports_each_ten_and_final(caplog):
    cfg = replace(DEFAULT_CONFIG, search_terms=("sales",), detail_request_delay_seconds=0)
    raw = pd.DataFrame(
        [
            {
                "title": "Sales Executive",
                "company": "Acme",
                "job_url": f"https://bdjobs.com/h/details/{i}",
                "min_amount": 25000,
            }
            for i in range(100, 111)
        ]
    )
    with (
        caplog.at_level(logging.INFO),
        patch.object(scraper, "scrape_jobs", return_value=raw),
        patch.object(scraper, "fetch_bdjobs_details", return_value={"Deadline": "2099-12-20"}),
    ):
        jobs = scraper.collect_current_jobs(set(), ["Dhaka"], set(), cfg)
    assert len(jobs) == 11
    assert "Checked details 10/11" in caplog.text
    assert "Checked details 11/11" in caplog.text


def test_main_preserves_banner_and_summary_without_writing(capsys, monkeypatch, tmp_path):
    monkeypatch.setattr(ui, "_COLOR_ENABLED", False)
    monkeypatch.setattr(
        cli, "run_tracker", lambda *a, **k: (2, tmp_path / "tracker.xlsx", tmp_path / "today.xlsx")
    )
    monkeypatch.setattr(cli, "_known_locations", lambda: {"dhaka": 1})
    assert cli.main(["--locations", "Dhaka"]) == 0
    output = capsys.readouterr().out
    assert "BDJOBS SCRAPER v12.0.0" in output and "Run complete" in output
    assert "tracker.xlsx" in output and "New matching jobs : 2" in output
