# sheetback

**Your customer sent a messy spreadsheet. Send it back with every mistake marked.**

sheetback checks an Excel or CSV file against a Pydantic model. Good rows come back as model instances. For everything else, it writes a copy of the customer's own file with the problem cells in red, a plain-English comment on each, and a "Fix these" tab that links to every one.

![A customer's member list with the problem cells marked in red](docs/marked.png)

No upload widget, no account, no server. The file never leaves your machine.

## Install

```sh
git clone https://github.com/kcritesh/sheetback
pip install ./sheetback
```

## Use it from the command line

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

## Use it from Python

```python
from sheetback import check

report = check("members.xlsx", Member, unique=["phone"])

save_to_database(report.rows)  # list[Member]
if not report.ok:
    report.save_marked("members-fix.xlsx")
    print(report.message())
```

## What it fixes and what it asks about

It only fixes what has one possible reading:

- spaces around values, and upper or lower case in a fixed list of choices
- `24,000` in a number column
- phone numbers and codes that Excel stored as numbers
- a title or logo above the header row, and blank rows
- headers with a small typo, which it always tells you about

It never guesses at the rest. `03/04/2026` typed as text is 3 April to some people and 4 March to others, so it gets marked. If you know the order, pass `--dates dmy` or `--dates mdy`.

Your own validator messages are shown to the customer as written.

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
