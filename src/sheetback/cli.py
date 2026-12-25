"""Command line: sheetback members.xlsx --model app.models:Member"""

from __future__ import annotations

import argparse
import importlib
import json
import sys
from pathlib import Path

from pydantic import BaseModel

from . import __version__
from .core import SheetError, check

SHOWN = 10


def load_model(target: str) -> type[BaseModel]:
    module_name, _, class_name = target.partition(":")
    if not class_name:
        raise SheetError("--model needs the form module:Class, for example app.models:Member")
    sys.path.insert(0, str(Path.cwd()))
    try:
        model = getattr(importlib.import_module(module_name), class_name)
    except ModuleNotFoundError as error:
        raise SheetError(f"Can't import {error.name}. Run this from your project folder.") from None
    except AttributeError:
        raise SheetError(f"{module_name} has no class called {class_name}.") from None
    if not (isinstance(model, type) and issubclass(model, BaseModel)):
        raise SheetError(f"{target} is not a Pydantic model.")
    return model


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="sheetback",
        description="Check a spreadsheet against a Pydantic model and hand it back marked up.",
        epilog="Exit codes: 0 all valid, 1 problems found, 2 the file couldn't be checked.",
    )
    parser.add_argument("file", type=Path, help=".xlsx, .xlsm or .csv file")
    parser.add_argument("-m", "--model", required=True, help="module:Class of a Pydantic model")
    parser.add_argument("-o", "--out", type=Path, help="marked copy (default: <file>-fix.xlsx)")
    parser.add_argument("--sheet", help="worksheet name (default: the first one)")
    parser.add_argument("--unique", action="append", default=[], metavar="FIELD")
    parser.add_argument("--dates", choices=["dmy", "mdy"], help="order of dates typed as text")
    parser.add_argument("--json", type=Path, metavar="FILE", help="write the valid rows as JSON")
    parser.add_argument("--message", action="store_true", help="print a note for the customer")
    parser.add_argument("--version", action="version", version=__version__)
    args = parser.parse_args(argv)

    try:
        report = check(
            args.file,
            load_model(args.model),
            sheet=args.sheet,
            unique=args.unique,
            dates=args.dates,
        )
        out = None
        if not report.ok:
            suffix = ".xlsm" if args.file.suffix.lower() == ".xlsm" else ".xlsx"
            out = args.out or args.file.with_name(f"{args.file.stem}-fix{suffix}")
            if out.resolve() == args.file.resolve():
                raise SheetError("--out would overwrite the original file. Pick another name.")
            report.save_marked(out)
    except (SheetError, ValueError) as error:
        print(f"sheetback: {error}", file=sys.stderr)
        return 2

    print(f"{len(report.rows)} of {report.checked} rows are ready to import.")
    for note in report.notes:
        print(f"note: {note}")
    for problem in report.problems[:SHOWN]:
        print(f"  {problem.cell:<6}{problem.label}: {problem.message}")
    if len(report.problems) > SHOWN:
        print(f"  ...and {len(report.problems) - SHOWN} more")
    if out:
        print(f"Marked copy: {out}")
    if args.json:
        rows = [row.model_dump(mode="json") for row in report.rows]
        args.json.write_text(json.dumps(rows, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"Valid rows: {args.json}")
    if args.message:
        print(f"\n{report.message()}")
    return 0 if report.ok else 1


if __name__ == "__main__":
    sys.exit(main())
