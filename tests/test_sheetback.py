from datetime import date
from enum import Enum
from typing import Literal

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from pydantic import AliasChoices, BaseModel, Field, field_validator, model_validator

from sheetback import SheetError, check
from sheetback.cli import main


class Person(BaseModel):
    name: str
    phone: str = "none"
    plan: Literal["Monthly", "Yearly"] = "Monthly"
    fee: int | None = None
    joined: date | None = Field(None, title="Join date")


@pytest.fixture
def sheet(tmp_path):
    def write(*rows, name="in.xlsx"):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(tmp_path / name)
        return tmp_path / name

    return write


def only(report):
    assert len(report.problems) == 1, report.problems
    return report.problems[0]


def test_valid_rows_become_models(sheet):
    report = check(sheet(["Name", "Fee"], ["Asha", 10], ["Bik", 20]), Person)
    assert report.ok
    assert [row.fee for row in report.rows] == [10, 20]


def test_finds_header_below_a_title_and_skips_blank_rows(sheet):
    report = check(sheet(["My gym"], [], ["name", "fee"], ["Asha", 1], [], ["Bik", 2]), Person)
    assert (report.header_row, report.checked, report.ok) == (3, 2, True)


def test_excel_numbers_become_text_without_a_decimal(sheet):
    assert (
        check(sheet(["name", "phone"], ["A", 9800000001.0]), Person).rows[0].phone == "9800000001"
    )


def test_thousands_separator_and_choice_case(sheet):
    row = check(sheet(["name", "fee", "plan"], [" A ", "24,000", "YEARLY"]), Person).rows[0]
    assert (row.name, row.fee, row.plan) == ("A", 24000, "Yearly")


def test_odd_thousands_are_not_guessed(sheet):
    assert "whole number" in only(check(sheet(["name", "fee"], ["A", "1,2"]), Person)).message


def test_typo_gets_a_suggestion_at_the_right_cell(sheet):
    problem = only(check(sheet(["name", "plan"], ["A", "Yearley"]), Person))
    assert problem.cell == "B2"
    assert 'Did you mean "Yearly"?' in problem.message


def test_missing_required_value(sheet):
    problem = only(check(sheet(["name", "fee"], [None, 5]), Person))
    assert (problem.cell, problem.message) == ("A2", "This is required. Please fill it in.")


def test_missing_required_column_is_reported_once(sheet):
    report = check(sheet(["fee"], [1], [2], [3]), Person)
    assert 'no "Name" column' in only(report).message
    assert report.rows == []


@pytest.mark.parametrize(
    ("order", "expected"), [("dmy", date(2026, 4, 3)), ("mdy", date(2026, 3, 4))]
)
def test_date_order(sheet, order, expected):
    path = sheet(["name", "join date"], ["A", "03/04/2026"])
    assert check(path, Person, dates=order).rows[0].joined == expected


def test_ambiguous_date_is_reported_not_guessed(sheet):
    assert "two ways" in only(check(sheet(["name", "joined"], ["A", "03/04/2026"]), Person)).message


def test_unambiguous_text_date_is_read(sheet):
    report = check(sheet(["name", "joined"], ["A", "25/04/2026"]), Person)
    assert report.rows[0].joined == date(2026, 4, 25)


@pytest.mark.parametrize("value", [2026, "2026", 86400, "soon", "31/02/2026"])
def test_non_dates_are_never_read_as_timestamps(sheet, value):
    assert "date" in only(check(sheet(["name", "joined"], ["A", value]), Person)).message


def test_duplicates(sheet):
    report = check(sheet(["name", "phone"], ["A", "1"], ["B", 1]), Person, unique=["phone"])
    assert (only(report).cell, only(report).message[:18]) == ("B3", "This repeats row 2")
    assert len(report.rows) == 1


def test_near_miss_header_is_used_and_noted(sheet):
    report = check(sheet(["Name", "Phonee", "Locker"], ["A", "1", 4]), Person)
    assert report.rows[0].phone == "1"
    assert report.notes == ['Read column "Phonee" as "Phone".', "Ignored columns: Locker."]


def test_aliases_and_enums(sheet):
    class Size(Enum):
        S = "small"
        L = "large"

    class Item(BaseModel):
        size: Size
        code: int = Field(validation_alias=AliasChoices("SKU", "Item no"))

    report = check(sheet(["item no", "size"], [4, "Large"], ["x", "smal"]), Item)
    assert (report.rows[0].size, report.rows[0].code) == (Size.L, 4)
    assert [p.cell for p in report.problems] == ["B3", "A3"]


def test_custom_validator_messages_are_kept(sheet):
    class Trip(BaseModel):
        start: int
        end: int

        @field_validator("start")
        @classmethod
        def even(cls, value):
            if value % 2:
                raise ValueError("start must be even")
            return value

        @model_validator(mode="after")
        def order(self):
            if self.end < self.start:
                raise ValueError("The end comes before the start")
            return self

    report = check(sheet(["start", "end"], [1, 5], [4, 2]), Trip)
    assert [(p.cell, p.message) for p in report.problems] == [
        ("A2", "Start must be even."),
        ("A3", "The end comes before the start."),
    ]


def test_marked_copy_keeps_data_and_leaves_original_alone(sheet, tmp_path):
    path = sheet(["name", "fee"], ["A", "abc"])
    before = path.read_bytes()
    out = check(path, Person).save_marked(tmp_path / "out.xlsx")
    book = load_workbook(out)
    assert book.sheetnames[0] == "Fix these"
    assert book["Fix these"]["A2"].value == "B2"
    assert book["Sheet"]["B2"].value == "abc"
    assert "whole number" in book["Sheet"]["B2"].comment.text
    assert path.read_bytes() == before


def test_customer_comments_survive(tmp_path):
    book = Workbook()
    book.active.append(["name", "fee"])
    book.active.append(["A", "abc"])
    book.active["B2"].comment = Comment("ask Ram", "Owner")
    book.save(tmp_path / "in.xlsx")
    out = check(tmp_path / "in.xlsx", Person).save_marked(tmp_path / "out.xlsx")
    assert "ask Ram" in load_workbook(out)["Sheet"]["B2"].comment.text


def test_round_trip_clears_old_marks(sheet, tmp_path):
    first = check(sheet(["name", "fee"], ["A", "abc"], ["B", "x"]), Person)
    out = first.save_marked(tmp_path / "out.xlsx")
    book = load_workbook(out)
    book["Sheet"]["B2"] = 5
    book.save(out)
    again = check(out, Person)
    assert only(again).cell == "B3"
    marked = load_workbook(again.save_marked(tmp_path / "again.xlsx"))
    assert marked["Sheet"]["B2"].comment is None
    assert marked["Sheet"]["B3"].comment is not None
    assert marked.sheetnames.count("Fix these") == 1


def test_csv_text_never_becomes_a_formula(tmp_path):
    path = tmp_path / "in.csv"
    path.write_text('name;fee\n"=HYPERLINK(""http://x"")";=1+1\n', encoding="utf-8")
    out = check(path, Person).save_marked(tmp_path / "out.xlsx")
    for worksheet in load_workbook(out).worksheets:
        assert all(cell.data_type != "f" for row in worksheet.iter_rows() for cell in row)


def test_csv_in_an_old_windows_encoding(tmp_path):
    (tmp_path / "in.csv").write_bytes("name,fee\nJosé,5\n".encode("cp1252"))
    assert check(tmp_path / "in.csv", Person).rows[0].name == "José"


def test_formula_without_a_result_is_reported(sheet):
    assert "formula" in only(check(sheet(["name", "fee"], ["A", "=1+1"]), Person)).message


def test_unreadable_files(sheet, tmp_path):
    (tmp_path / "bad.xlsx").write_text("nope")
    for path in (tmp_path / "bad.xlsx", tmp_path / "gone.xlsx", tmp_path / "x.pdf"):
        with pytest.raises(SheetError):
            check(path, Person)
    with pytest.raises(SheetError, match="header row"):
        check(sheet(["foo", "bar"], [1, 2]), Person)
    with pytest.raises(SheetError, match="No rows"):
        check(sheet(["name", "fee"]), Person)


def test_cli(sheet, tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "cli_models.py").write_text(
        "from pydantic import BaseModel\nclass P(BaseModel):\n    name: str\n    fee: int\n"
    )
    bad = sheet(["name", "fee"], ["A", 1], ["B", "x"])
    args = ["--model", "cli_models:P"]
    assert main([str(bad), *args, "--json", "good.json", "--message"]) == 1
    assert "1 of 2 rows are ready" in capsys.readouterr().out
    assert (tmp_path / "in-fix.xlsx").exists()
    assert '"name": "A"' in (tmp_path / "good.json").read_text()
    good = sheet(["name", "fee"], ["A", 1], name="good.xlsx")
    assert main([str(good), *args]) == 0
    assert not (tmp_path / "good-fix.xlsx").exists()
    assert main([str(bad), *args, "--out", str(bad)]) == 2
    assert main([str(bad), "--model", "cli_models:Nope"]) == 2
