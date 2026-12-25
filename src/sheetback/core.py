"""The check itself."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from dataclasses import field as default
from pathlib import Path
from typing import Generic, TypeVar

from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from pydantic import BaseModel, ValidationError

from .fields import Field, fields_of, match_headers, normalize
from .messages import NOT_A_DATE, explain, show
from .reader import (
    AmbiguousDate,
    NotADate,
    SheetError,
    is_blank,
    last_row,
    open_books,
    pick_sheet,
    tidy,
)

M = TypeVar("M", bound=BaseModel)
HEADER_SEARCH_ROWS = 20


@dataclass(frozen=True)
class Problem:
    row: int
    column: int
    label: str
    value: str
    message: str

    @property
    def cell(self) -> str:
        return f"{get_column_letter(self.column)}{self.row}"


@dataclass
class Report(Generic[M]):
    """The result of a check. `rows` holds every valid row as a model instance."""

    source: str
    sheet: str
    header_row: int
    rows: list[M] = default(default_factory=list)
    problems: list[Problem] = default(default_factory=list)
    notes: list[str] = default(default_factory=list)
    checked: int = 0
    _book: Workbook | None = default(default=None, repr=False)

    @property
    def ok(self) -> bool:
        return not self.problems

    @property
    def bad_rows(self) -> int:
        return self.checked - len(self.rows)

    def save_marked(self, path: str | Path) -> Path:
        """Write a copy of the original file with every problem marked."""
        from .marker import mark

        return mark(self, path)

    def message(self) -> str:
        """A short note to send to the customer along with the marked file."""
        if self.ok:
            return f"Thanks, {self.source} looks good. All {self.checked} rows are ready to import."
        count = len(self.problems)
        cells = "1 cell needs" if count == 1 else f"{count} cells need"
        return (
            f"Thanks for sending {self.source}. {len(self.rows)} of {self.checked} rows are ready, "
            f"and {cells} a quick fix before we can import the rest.\n\n"
            "I've marked them in red in the attached copy. Hover over a red cell to see what to "
            'change, or work through the list on the "Fix these" tab. '
            "Then save the file and send it back."
        )


def check(
    path: str | Path,
    model: type[M],
    *,
    sheet: str | None = None,
    unique: Sequence[str] = (),
    dates: str | None = None,
) -> Report[M]:
    """Check every row of a spreadsheet against a Pydantic model.

    sheet:   worksheet name; the first one by default.
    unique:  field names whose values must not repeat.
    dates:   "dmy" or "mdy", for dates typed as text like 03/04/2026.
             Without it, dates with two possible readings are reported.
    """
    if dates not in (None, "dmy", "mdy"):
        raise ValueError('dates must be "dmy", "mdy" or None')
    path = Path(path)
    fields = fields_of(model)
    by_name = {name: f for name, f in zip(model.model_fields, fields, strict=True)}
    unknown = [name for name in unique if name not in by_name]
    if unknown:
        raise ValueError(f"unique: {model.__name__} has no field {', '.join(unknown)}")

    book, values = open_books(path)
    title = pick_sheet(book, sheet)
    source, data = book[title], values[title]

    header_row = _find_header(data, fields)
    headers = {
        cell.column: str(cell.value).strip()
        for cell in data[header_row]
        if not is_blank(cell.value)
    }
    columns, guesses, unused = match_headers(headers, fields)
    report: Report[M] = Report(path.name, title, header_row, _book=book)
    report.notes += [f'Read column "{header}" as "{f.label}".' for header, f in guesses]
    if unused:
        report.notes.append(f"Ignored columns: {', '.join(unused)}.")

    present = set(columns.values())
    absent = [f for f in fields if f.required and f not in present]
    for offset, f in enumerate(absent, 1):
        message = f'There is no "{f.label}" column. Please add one.'
        spot = max(headers) + offset
        report.problems.append(Problem(header_row, spot, f.label, "", message))

    column_of = {f.key: column for column, f in columns.items()}
    absent_keys = {f.key for f in absent}
    by_key = {f.key: f for f in fields}
    seen: dict[tuple[str, str], int] = {}

    for row in range(header_row + 1, last_row(data) + 1):
        raw = {column: data.cell(row, column).value for column in columns}
        formulas = {
            column
            for column in columns
            if raw[column] is None and source.cell(row, column).data_type == "f"
        }
        if all(is_blank(value) for value in raw.values()) and not formulas:
            continue
        report.checked += 1
        found: list[Problem] = []

        def add(column: int, message: str, row: int = row, raw: dict = raw, to: list = found):
            f = columns[column]
            to.append(Problem(row, column, f.label, show(raw[column] or ""), message))

        payload: dict[str, object] = {}
        handled: set[str] = set()
        for column, f in columns.items():
            if column in formulas:
                add(column, "This formula has no saved result. Please type the value instead.")
                handled.add(f.key)
                continue
            if is_blank(raw[column]):
                continue
            value = tidy(raw[column], f, dates)
            if isinstance(value, (AmbiguousDate, NotADate)):
                two_ways = "This date can be read two ways. Please write it like 2026-01-31."
                add(column, two_ways if isinstance(value, AmbiguousDate) else NOT_A_DATE)
                handled.add(f.key)
                continue
            payload[f.key] = value

        instance = None
        try:
            instance = model.model_validate(payload)
        except ValidationError as error:
            reported = set(handled)
            for item in error.errors():
                key = str(item["loc"][0]) if item["loc"] else None
                if key in absent_keys or key in reported:
                    continue
                if key in column_of:
                    reported.add(key)
                    column = column_of[key]
                    add(column, explain(item, by_key[key], payload.get(key)))
                else:  # a rule about the whole row, or about a column that isn't there
                    add(min(columns), explain(item, None, None))

        for name in unique:
            f = by_name[name]
            if f.key not in payload:
                continue
            mark = (f.key, str(payload[f.key]).casefold())
            if mark in seen:
                add(column_of[f.key], f"This repeats row {seen[mark]}. Each one must be different.")
            else:
                seen[mark] = row

        report.problems += found
        if instance is not None and not found:
            report.rows.append(instance)

    if report.checked == 0:
        raise SheetError(f'No rows found under the headers in "{title}".')
    return report


def _find_header(sheet, fields: list[Field]) -> int:
    """Customers put logos and titles on top, so look for the row that names our columns."""
    known = {normalize(name) for f in fields for name in f.names}
    best, best_score = 0, 0
    for row in range(1, min(last_row(sheet), HEADER_SEARCH_ROWS) + 1):
        score = len({normalize(c.value) for c in sheet[row] if not is_blank(c.value)} & known)
        if score > best_score:
            best, best_score = row, score
    if not best:
        wanted = ", ".join(f.label for f in fields)
        raise SheetError(f"Couldn't find a header row. Expected columns like: {wanted}.")
    return best
