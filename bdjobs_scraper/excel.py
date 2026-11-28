"""Workbook persistence and live Excel formatting."""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .config import BANGLADESH_TZ
from .models import (
    BLOCKLIST_SHEET,
    DEADLINE_EXPIRED_COLORS,
    DEADLINE_LEGEND_COLORS,
    DEADLINE_SOON_COLORS,
    DEADLINE_WEEK_COLORS,
    STATUS_COLORS,
    STATUS_OPTIONS,
)


def _apply_cell_colors(cell, colors: tuple[str, str], bold: bool = True) -> None:
    cell.fill = PatternFill("solid", fgColor=colors[0])
    cell.font = Font(bold=bold, color=colors[1])


def _highlight_rows(worksheet, header_map: dict[str, int], today: date) -> None:
    """Make URLs clickable; colors are entirely controlled by live Excel rules."""
    if "Job URL" not in header_map:
        return
    for row in worksheet.iter_rows(min_row=2):
        cell = row[header_map["Job URL"] - 1]
        url = str(cell.value or "").strip()
        if url.startswith(("http://", "https://")):
            cell.hyperlink = url
            cell.font = Font(color="0563C1", underline="single")


def _excel_date_value(cell: str) -> str:
    """Excel serial from a real date or ISO date text, 0 for blank/invalid."""
    # Explicit ISO parsing avoids dependence on the computer's regional settings.
    return (
        f"IFERROR(IF(ISNUMBER({cell}),INT({cell}),"
        f"IFERROR(DATE(VALUE(LEFT({cell},4)),VALUE(MID({cell},6,2)),"
        f"VALUE(MID({cell},9,2))),DATEVALUE({cell}))),0)"
    )


def _add_live_color_rules(worksheet, header_map: dict[str, int], last_row: int) -> None:
    """Urgency rules take precedence; status rules cover every cell of each row."""
    status_col = get_column_letter(header_map["Status"])
    status_ref = f"${status_col}2"
    deadline_col = header_map.get("Application Deadline")
    if deadline_col:
        col = get_column_letter(deadline_col)
        cell = f"{col}2"
        parsed = _excel_date_value(cell)
        target = f"{col}2:{col}{last_row}"
        for test, (fill_color, font_color) in (
            (f"{parsed}<TODAY()", DEADLINE_EXPIRED_COLORS),
            (f"{parsed}<=TODAY()+3", DEADLINE_SOON_COLORS),
            (f"{parsed}<=TODAY()+7", DEADLINE_WEEK_COLORS),
        ):
            worksheet.conditional_formatting.add(
                target,
                FormulaRule(
                    formula=[f"AND({parsed}>0,{test})"],
                    stopIfTrue=True,
                    fill=PatternFill("solid", fgColor=fill_color),
                    font=Font(bold=True, color=font_color),
                ),
            )
    follow_col = header_map.get("Follow-up Date")
    if follow_col:
        col = get_column_letter(follow_col)
        parsed = _excel_date_value(f"{col}2")
        worksheet.conditional_formatting.add(
            f"{col}2:{col}{last_row}",
            FormulaRule(
                formula=[
                    f'AND(TRIM({status_ref})="Review Later",OR({parsed}=0,{parsed}<=TODAY()))'
                ],
                stopIfTrue=True,
                fill=PatternFill("solid", fgColor=DEADLINE_SOON_COLORS[0]),
                font=Font(bold=True, color=DEADLINE_SOON_COLORS[1]),
            ),
        )
    # URL gets the same fill but keeps its recognizable blue underlined link font.
    url_col = header_map.get("Job URL")
    excluded = {url_col} if url_col else set()
    ranges = _column_ranges(worksheet.max_column, excluded, last_row)
    for status, (fill_color, font_color) in STATUS_COLORS.items():
        for target in ranges:
            worksheet.conditional_formatting.add(
                target,
                FormulaRule(
                    formula=[f'TRIM({status_ref})="{status}"'],
                    fill=PatternFill("solid", fgColor=fill_color),
                    font=Font(color=font_color),
                ),
            )
        if url_col:
            col = get_column_letter(url_col)
            worksheet.conditional_formatting.add(
                f"{col}2:{col}{last_row}",
                FormulaRule(
                    formula=[f'TRIM({status_ref})="{status}"'],
                    fill=PatternFill("solid", fgColor=fill_color),
                ),
            )


def _format_summary_sheet(worksheet) -> None:
    """Dashboard layout: bold section headers, colored status/legend swatches."""
    worksheet.freeze_panes = "A2"
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="34495E")
    worksheet.column_dimensions["A"].width = 30
    worksheet.column_dimensions["B"].width = 58
    section_titles = {"STATUS COUNTS", "DEADLINES", "COLOR LEGEND"}
    for row in worksheet.iter_rows(min_row=2):
        label = str(row[0].value or "").strip()
        if label in section_titles:
            row[0].font = Font(bold=True, color="FFFFFF")
            row[0].fill = PatternFill("solid", fgColor="7F8C8D")
            row[1].fill = PatternFill("solid", fgColor="7F8C8D")
        elif label in STATUS_COLORS:
            _apply_cell_colors(row[0], STATUS_COLORS[label])
            row[1].font = Font(bold=True)
        elif label in DEADLINE_LEGEND_COLORS:
            _apply_cell_colors(row[0], DEADLINE_LEGEND_COLORS[label])
        elif label == "Follow-up Date due":
            _apply_cell_colors(row[0], DEADLINE_SOON_COLORS)
        elif label == "Job URL":
            row[0].font = Font(color="0563C1", underline="single")
        elif label:
            row[0].font = Font(bold=True)


def _column_ranges(last_col: int, excluded: set[int], last_row: int) -> list[str]:
    """Contiguous A2-style ranges covering columns 1..last_col except `excluded`."""
    ranges: list[str] = []
    start = 1
    for col in range(1, last_col + 2):  # last_col + 1 acts as a closing sentinel
        if col in excluded or col == last_col + 1:
            if start <= col - 1:
                ranges.append(f"{get_column_letter(start)}2:{get_column_letter(col - 1)}{last_row}")
            start = col + 1
    return ranges


def _format_worksheet(worksheet, hide_job_key: bool = False, today: date | None = None) -> None:
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    if worksheet.max_row >= 1:
        header_map = {cell.value: cell.column for cell in worksheet[1]}
        if "Status" in header_map:
            status_col = get_column_letter(header_map["Status"])
            last_row = max(worksheet.max_row + 200, 500)
            validation = DataValidation(
                type="list",
                formula1='"' + ",".join(STATUS_OPTIONS) + '"',
                allow_blank=True,
            )
            worksheet.add_data_validation(validation)
            validation.add(f"{status_col}2:{status_col}{last_row}")
            _add_live_color_rules(worksheet, header_map, last_row)
        for date_column in (
            "Follow-up Date",
            "Applied Date",
            "First Seen",
            "Last Seen",
            "Posted Date",
            "Application Deadline",
        ):
            if date_column in header_map:
                col = header_map[date_column]
                # Format extra Applied Date cells for future manual entries, too.
                end = (
                    max(worksheet.max_row, 500)
                    if date_column == "Applied Date"
                    else worksheet.max_row
                )
                for cells in worksheet.iter_rows(min_row=2, max_row=end, min_col=col, max_col=col):
                    for cell in cells:
                        if date_column == "Applied Date":
                            if isinstance(cell.value, str) and cell.value.strip():
                                value = cell.value.strip()
                                try:
                                    if re.match(r"^\d{4}-\d{2}-\d{2}", value):
                                        parsed = pd.to_datetime(value, errors="coerce")
                                    else:
                                        parsed = pd.to_datetime(
                                            value, dayfirst=True, errors="coerce"
                                        )
                                    if not pd.isna(parsed):
                                        cell.value = parsed.to_pydatetime()
                                except (TypeError, ValueError, OverflowError):
                                    pass  # Preserve unparseable user text rather than deleting it.
                            cell.number_format = "dd-mm-yyyy"
                        elif cell.value:
                            cell.number_format = "yyyy-mm-dd"
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="34495E")
        _highlight_rows(worksheet, header_map, today or datetime.now(BANGLADESH_TZ).date())
    for column_cells in worksheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        values = [
            len(str(cell.value)) for cell in list(column_cells)[:200] if cell.value is not None
        ]
        width = min(max(max(values, default=10) + 2, 12), 42)
        worksheet.column_dimensions[column_letter].width = width
    if hide_job_key and "Job Key" in [cell.value for cell in worksheet[1]]:
        key_column = [cell.value for cell in worksheet[1]].index("Job Key") + 1
        worksheet.column_dimensions[get_column_letter(key_column)].hidden = True


def _add_dynamic_summary(worksheet, tracker_worksheet) -> None:
    """Use live Tracker formulas; calculated by Excel when the workbook opens/edits."""
    headers = {cell.value: get_column_letter(cell.column) for cell in tracker_worksheet[1]}
    # Expand with the tracker on later script runs and allow room for manual additions.
    last = max(10000, tracker_worksheet.max_row + 1000)

    def col(name: str) -> str:
        letter = headers[name]
        return f"'Tracker'!${letter}$2:${letter}${last}"

    key = col("Job Key")
    status = col("Status")
    first_seen = _excel_date_value(col("First Seen"))
    deadline = _excel_date_value(col("Application Deadline"))
    follow = _excel_date_value(col("Follow-up Date"))
    present = f'--({key}<>"")'
    due = f'SUMPRODUCT({present},--(TRIM({status})="Review Later"),--({follow}<=TODAY()))'
    formulas = {
        "Total jobs tracked": f'=COUNTIF({key},"?*")',
        "New today": f"=SUMPRODUCT({present},--({first_seen}=TODAY()))",
        "Due follow-ups": f"={due}",
        "Action queue": f'=COUNTIFS({key},"?*",{status},"New")+COUNTIFS({key},"?*",{status},"Needs Review")+COUNTIFS({key},"?*",{status},"To Apply")+{due}',
        "Deadline expired": f"=SUMPRODUCT({present},--({deadline}>0),--({deadline}<TODAY()))",
        "Deadline within 3 days": f"=SUMPRODUCT({present},--({deadline}>=TODAY()),--({deadline}<=TODAY()+3))",
        "Deadline within 7 days": f"=SUMPRODUCT({present},--({deadline}>=TODAY()),--({deadline}<=TODAY()+7))",
        "Deadline unknown": f"=SUMPRODUCT({present},--({deadline}=0))",
    }
    for status_name in STATUS_OPTIONS:
        formulas[status_name] = f'=COUNTIFS({key},"?*",{status},"{status_name}")'
    # Only update dashboard sections; repeated labels in the color legend stay text.
    for row in worksheet.iter_rows(min_row=2):
        label = row[0].value
        if label == "COLOR LEGEND":
            break
        if label in formulas:
            row[1].value = formulas[label]


def write_workbook(
    path: Path,
    sheets: dict[str, pd.DataFrame],
    today: date | None = None,
    blocked_job_keys: dict[str, date] | None = None,
) -> None:
    """Write sheets via a temporary file so an interrupted save won't corrupt the tracker."""
    temp_path = path.with_name(path.stem + ".tmp" + path.suffix)
    with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=sheet_name)
            if sheet_name == "Summary":
                _format_summary_sheet(writer.sheets[sheet_name])
            else:
                _format_worksheet(
                    writer.sheets[sheet_name], hide_job_key=(sheet_name == "Tracker"), today=today
                )
        if blocked_job_keys is not None:
            pd.DataFrame(
                [(key, expiry.isoformat()) for key, expiry in sorted(blocked_job_keys.items())],
                columns=["Job Key", "Blocked Until"],
            ).to_excel(writer, index=False, sheet_name=BLOCKLIST_SHEET)
            writer.sheets[BLOCKLIST_SHEET].sheet_state = "hidden"
        if "Summary" in sheets and "Tracker" in sheets:
            _add_dynamic_summary(writer.sheets["Summary"], writer.sheets["Tracker"])
            writer.book.calculation.fullCalcOnLoad = True
            writer.book.calculation.forceFullCalc = True
            writer.book.calculation.calcMode = "auto"
    temp_path.replace(path)
