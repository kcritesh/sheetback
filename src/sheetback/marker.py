"""Write the marked copy that goes back to the customer."""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import TYPE_CHECKING

from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

from .reader import SUMMARY_SHEET, SheetError, put

if TYPE_CHECKING:
    from .core import Problem, Report

AUTHOR = "sheetback"
RED = PatternFill("solid", start_color="FFFFC7CE", end_color="FFFFC7CE")
DARK = PatternFill("solid", start_color="FF1F2937", end_color="FF1F2937")


def mark(report: Report, path: str | Path) -> Path:
    path = Path(path)
    book = report._book
    if book is None:
        raise SheetError("This report has no workbook to mark.")
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise SheetError("The marked copy has to be an .xlsx file.")
    sheet = book[report.sheet]

    # A file that comes back a second time still carries our old marks.
    for row in sheet.iter_rows():
        for cell in row:
            if cell.comment and cell.comment.author == AUTHOR:
                cell.comment = None
                cell.fill = PatternFill()
    if SUMMARY_SHEET in book.sheetnames:
        del book[SUMMARY_SHEET]

    grouped: dict[tuple[int, int], list[Problem]] = defaultdict(list)
    for problem in report.problems:
        grouped[problem.row, problem.column].append(problem)
    for (row, column), problems in grouped.items():
        cell = sheet.cell(row, column)
        if type(cell).__name__ == "MergedCell":
            continue
        text = "\n".join(problem.message for problem in problems)
        if cell.comment:
            text = f"{text}\n\n(Earlier note: {cell.comment.text})"
        cell.fill = RED
        cell.comment = Comment(text, AUTHOR, width=280, height=90)

    if report.problems:
        _summary(report, book)
    try:
        book.save(path)
    except PermissionError as error:
        raise SheetError(f"Can't write {path}. Is it open in Excel?") from error
    return path


def _summary(report: Report, book) -> None:
    sheet = book.create_sheet(SUMMARY_SHEET, 0)
    for column, (title, width) in enumerate(
        [("Cell", 10), ("Column", 22), ("What's there now", 28), ("What to change", 70)], 1
    ):
        cell = sheet.cell(1, column, title)
        cell.font = Font(name="Calibri", bold=True, color="FFFFFFFF")
        cell.fill = DARK
        sheet.column_dimensions[cell.column_letter].width = width
    target = report.sheet.replace("'", "''")
    for row, problem in enumerate(report.problems, 2):
        link = sheet.cell(row, 1, problem.cell)
        link.hyperlink = f"#'{target}'!{problem.cell}"
        link.font = Font(name="Calibri", color="FF1D4ED8", underline="single")
        put(sheet.cell(row, 2), problem.label)
        put(sheet.cell(row, 3), problem.value or "(empty)")
        put(sheet.cell(row, 4), problem.message)
        for column in (3, 4):
            sheet.cell(row, column).alignment = Alignment(wrap_text=True, vertical="top")
    sheet.freeze_panes = "A2"
    for other in book.worksheets:
        other.sheet_view.tabSelected = False
    book.active = 0
