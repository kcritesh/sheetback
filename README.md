# sheetback: validate Excel and CSV files with Pydantic

**Your customer sent a messy spreadsheet. Send it back with every mistake marked.**

sheetback is a Python library and command line tool that validates Excel (`.xlsx`) and CSV files against a Pydantic model. Good rows come back as model instances. For everything else, it writes an Excel copy of the customer's own file with the invalid cells highlighted in red, a plain-English comment on each, and a "Fix these" tab that links to every one.

![Excel spreadsheet with validation errors highlighted in red and explained in cell comments](https://raw.githubusercontent.com/kcritesh/sheetback/main/docs/marked.png)

No upload widget, no account, no server. The file never leaves your machine.

## When to use it

- Customers email you spreadsheets to import, and you keep writing back to explain what's wrong.
- You need row and cell level validation errors from an Excel or CSV file, not a stack trace.
- You already have Pydantic models and want to check a spreadsheet against them before a database import.

## Install

```sh
pip install sheetback
```

Needs Python 3.10 or newer.

## Validate a spreadsheet from the command line

```python
# models.py
from datetime import date
from typing import Literal
from pydantic import BaseModel, Field


class Member(BaseModel):
    name: str = Field(title="Full name")
    phone: str = Field(pattern=r"^\d{10}$")
    plan: Literal["Monthly", "Quarterly", "Yearly"]
    fee: int = Field(gt=0)
    joined: date = Field(title="Join date")
```

```console
$ sheetback members.xlsx --model models:Member --unique phone
3 of 8 rows are ready to import.
note: Ignored columns: Locker.
  B6    Phone: This isn't in the expected format.
  C7    Plan: Did you mean "Quarterly"? Allowed: Monthly, Quarterly, Yearly.
  A8    Full name: This is required. Please fill it in.
  D9    Fee: This needs to be a whole number, using digits only.
  E10   Join date: This date can be read two ways. Please write it like 2026-01-31.
  B10   Phone: This repeats row 4. Each one must be different.
Marked copy: members-fix.xlsx
```

Add `--json good.json` to save the valid rows, or `--message` for a note you can paste into the email. The exit code is 0 when everything is valid, 1 when there are problems, and 2 when the file can't be checked.

When the customer returns the file, run the same command on it. Old marks are cleared first.

## Validate Excel rows with Pydantic in Python

```python
from sheetback import check

report = check("members.xlsx", Member, unique=["phone"])

save_to_database(report.rows)  # list[Member]
if not report.ok:
    report.save_marked("members-fix.xlsx")
    print(report.message())
```

## How it handles messy spreadsheet data

It only fixes what has one possible reading:

- spaces around values, and upper or lower case in a fixed list of choices
- `24,000` in a number column
- phone numbers and codes that Excel stored as numbers
- a title or logo above the header row, and blank rows
- headers with a small typo, which it always tells you about

It never guesses at the rest. `03/04/2026` typed as text is 3 April to some people and 4 March to others, so it gets marked. If you know the order, pass `--dates dmy` or `--dates mdy`.

Your own validator messages are shown to the customer as written.

## Common questions

### How do I highlight invalid cells in Excel with Python?

Call `check()` with your file and model, then `report.save_marked("fixed.xlsx")`. Each invalid cell gets a red fill and a comment saying what to change.

### How do I get the row and column of each validation error?

Loop over `report.problems`. Each one has `cell` (like `B6`), `row`, `column`, `label`, `value` and `message`.

### Can it validate CSV files too?

Yes. Commas, semicolons, tabs and pipes are detected as separators. The marked copy is saved as `.xlsx`, because CSV can't hold colors or comments.

### Can it find duplicate values in a column?

Yes. Pass `unique=["phone"]` in Python or `--unique phone` on the command line. Every repeat is marked with the row it copies.

### Is it an alternative to an embedded CSV importer?

Only if your customers send you files. sheetback has no upload screen or column mapping interface. If you need one inside your web app, use an embedded importer.

## Limits

- Charts and images inside the workbook are not kept in the marked copy. The original file is never changed.
- Clearing old marks also clears any fill color those cells had before.
- A leading zero that Excel already dropped can't be recovered.
- Old `.xls` files need to be saved as `.xlsx` first.
- One header row per sheet. Models with nested objects aren't supported.

## Develop

```sh
pip install -e ".[dev]"
pytest
python examples/make_messy_file.py
```

MIT licensed. If a real customer file breaks it, open an issue with a small invented example.
