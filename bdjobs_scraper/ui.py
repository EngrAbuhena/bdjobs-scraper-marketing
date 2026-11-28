"""Terminal presentation adapted from the uploaded v11.0.0 script."""

from __future__ import annotations

import logging
import os
import re
import sys
import textwrap
from pathlib import Path
from typing import ClassVar

_COLOR_ENABLED = (
    sys.stdout.isatty() and os.environ.get("TERM", "") != "dumb" and "NO_COLOR" not in os.environ
)
_ANSI_RE = re.compile(r"\x1b\[[0-9;]*m")


class _C:
    RESET: ClassVar[str] = "\033[0m"
    BOLD: ClassVar[str] = "\033[1m"
    DIM: ClassVar[str] = "\033[2m"
    RED: ClassVar[str] = "\033[91m"
    GREEN: ClassVar[str] = "\033[92m"
    YELLOW: ClassVar[str] = "\033[93m"
    BLUE: ClassVar[str] = "\033[94m"
    MAGENTA: ClassVar[str] = "\033[95m"
    CYAN: ClassVar[str] = "\033[96m"
    WHITE: ClassVar[str] = "\033[97m"


def _style(text: str, *codes: str) -> str:
    if not _COLOR_ENABLED or not codes:
        return text
    return "".join(codes) + text + _C.RESET


def _visible_len(text: str) -> int:
    # Length of the string once ANSI escape codes are stripped, for box alignment.
    return len(_ANSI_RE.sub("", text))


def _box(lines: list[str], color: str = _C.CYAN, width: int = 58) -> None:
    """Draw a rounded box; stays aligned even when lines contain color codes."""
    if not _COLOR_ENABLED:
        for line in lines:
            print(line)
        return
    top = _style("╔" + "═" * width + "╗", color, _C.BOLD)
    bottom = _style("╚" + "═" * width + "╝", color, _C.BOLD)
    print(top)
    for line in lines:
        padding = max(width - 1 - _visible_len(line), 0)
        print(
            _style("║", color, _C.BOLD) + " " + line + " " * padding + _style("║", color, _C.BOLD)
        )
    print(bottom)


def print_banner() -> None:
    if _COLOR_ENABLED:
        print()
        _box(
            [
                _style("BDJOBS SCRAPER v12.0.0", _C.CYAN, _C.BOLD),
                _style("Bangladesh job search & application tracker", _C.WHITE),
            ],
            _C.CYAN,
        )
    else:
        print()
        print("BDJOBS SCRAPER v12.0.0 — Bangladesh job search & application tracker")


def print_section(title: str) -> None:
    if _COLOR_ENABLED:
        print()
        print(_style(f"▶ {title}", _C.MAGENTA, _C.BOLD))
        print(_style("─" * 60, _C.DIM))
    else:
        print(f"\n== {title} ==")


def print_summary(count: int, tracker_file: Path, new_file: Path) -> None:
    count_text = _style(str(count), _C.GREEN if count else _C.YELLOW, _C.BOLD)
    tip = "Tip: start with the Summary sheet, then edit Status / Notes in Tracker."
    # Wrap the tip so it never touches the right border (box inner width = width - 1).
    tip_lines = [_style(part, _C.DIM) for part in textwrap.wrap(tip, width=55)]
    lines = [
        _style("Run complete", _C.GREEN, _C.BOLD),
        f"New matching jobs : {count_text}",
        f"Tracker workbook  : {_style(tracker_file.name, _C.CYAN)}",
        f"New-jobs workbook : {_style(new_file.name, _C.CYAN)}",
        *tip_lines,
    ]
    print()
    _box(lines, _C.GREEN)


class _LogFormatter(logging.Formatter):
    _LEVEL_COLORS: ClassVar[dict[int, str]] = {
        logging.DEBUG: _C.DIM,
        logging.INFO: _C.CYAN,
        logging.WARNING: _C.YELLOW,
        logging.ERROR: _C.RED,
        logging.CRITICAL: _C.RED + _C.BOLD,
    }

    def format(self, record: logging.LogRecord) -> str:
        original = record.levelname
        color = self._LEVEL_COLORS.get(record.levelno, "")
        record.levelname = _style(f"{original:<8}", color, _C.BOLD)
        try:
            return super().format(record)
        finally:
            record.levelname = original
