"""Open .xlsx, .xlsm and .csv files, and tidy cells without changing their meaning."""

from __future__ import annotations

import csv
import io
import re
import zipfile
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.worksheet.worksheet import Worksheet

from .fields import Field

THOUSANDS = re.compile(r"[+-]?\d{1,3}(,\d{3})+(\.\d+)?")
SLASHED_DATE = re.compile(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})")
SUMMARY_SHEET = "Fix these"


class SheetError(ValueError):
    """The file can't be checked at all."""


def put(cell, value: object) -> None:
    """Write a value as data. Text that starts with "=" must never become a formula."""
    cell.value = value
    if isinstance(value, str) and cell.data_type == "f":
        cell.data_type = "s"


def _open_csv(path: Path) -> Workbook:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252", errors="replace")
    try:
        dialect: type[csv.Dialect] | csv.Dialect = csv.Sniffer().sniff(text[:8192], ",;\t|")
    except csv.Error:
        dialect = csv.excel
    book = Workbook()
    for r, row in enumerate(csv.reader(io.StringIO(text, newline=""), dialect), 1):
        for c, value in enumerate(row, 1):
            if value != "":
                put(book.active.cell(r, c), value)
    return book


def open_books(path: Path) -> tuple[Workbook, Workbook]:
    """Return (book to mark up, book with formula results)."""
    if not path.exists():
        raise SheetError(f"File not found: {path}")
    suffix = path.suffix.lower()
    if suffix in (".csv", ".tsv", ".txt"):
        book = _open_csv(path)
        return book, book
    if suffix not in (".xlsx", ".xlsm"):
        raise SheetError(f"Can't read {suffix or 'this'} files. Save it as .xlsx or .csv first.")
    try:
        return load_workbook(path, keep_vba=suffix == ".xlsm"), load_workbook(path, data_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError) as error:
        raise SheetError(f"{path.name} is not a readable Excel file. Is it locked?") from error


def pick_sheet(book: Workbook, name: str | None) -> str:
    names = [sheet.title for sheet in book.worksheets if sheet.title != SUMMARY_SHEET]
    if name is None:
        if not names:
            raise SheetError("The file has no worksheet to check.")
        return names[0]
    if name not in names:
        raise SheetError(f'No sheet called "{name}". The file has: {", ".join(names)}.')
    return name


def is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.replace("\u00a0", " ").strip())


def tidy(value: object, field: Field, dates: str | None) -> object:
    """Fix only what has a single possible reading. Everything else stays for the customer."""
    if isinstance(value, str):
        value = value.replace("\u00a0", " ").strip()
    kinds = field.types

    if field.choices and isinstance(value, str):
        for choice in field.choices:
            if choice.casefold() == value.casefold():
                return choice
    if str in kinds and not isinstance(value, str) and not isinstance(value, bool):
        if isinstance(value, float) and value.is_integer():
            value = int(value)  # Excel stores a phone number as 9841000000.0
        if isinstance(value, (int, float)):
            return str(value)
    if isinstance(value, str) and any(kind in kinds for kind in (int, float, Decimal)):
        if THOUSANDS.fullmatch(value):
            return value.replace(",", "")
    if str not in kinds and any(issubclass(kind, date) for kind in kinds):
        if isinstance(value, str):
            return _read_date(value, dates)
        if isinstance(value, (int, float)):
            return NotADate(value)
    return value


def _read_date(value: str, order: str | None) -> object:
    match = SLASHED_DATE.fullmatch(value)
    if not match:
        return NotADate(value) if value.replace(".", "", 1).isdigit() else value
    first, second, year = (int(part) for part in match.groups())
    if order is None and first != second and first <= 12 and second <= 12:
        return AmbiguousDate(value)
    day_first = order == "dmy" or (order is None and first > 12)
    day, month = (first, second) if day_first else (second, first)
    try:
        return datetime(year, month, day)
    except ValueError:
        return value


class AmbiguousDate(str):
    """03/04/2026: 3 April or 4 March? Guessing here corrupts data silently."""


class NotADate(str):
    """A bare number. Pydantic would read it as a unix timestamp and return a date in 1970."""


def last_row(sheet: Worksheet) -> int:
    return sheet.max_row or 0
