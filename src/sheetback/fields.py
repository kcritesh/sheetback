"""What the model expects, in terms a spreadsheet can be matched against."""

from __future__ import annotations

import enum
import re
import types
import typing
from dataclasses import dataclass
from difflib import SequenceMatcher, get_close_matches

from pydantic import AliasChoices, BaseModel


@dataclass(frozen=True)
class Field:
    key: str  # the key pydantic expects in its input
    label: str  # what a person would call it
    names: tuple[str, ...]  # every header we accept
    required: bool
    types: tuple[type, ...]  # the plain types inside the annotation
    choices: tuple[str, ...]  # allowed values, for Literal and Enum fields


def _flatten(annotation: object) -> list[object]:
    origin = typing.get_origin(annotation)
    if origin is typing.Annotated:
        return _flatten(typing.get_args(annotation)[0])
    if origin in (typing.Union, types.UnionType):
        return [t for arg in typing.get_args(annotation) for t in _flatten(arg)]
    return [annotation]


def _choices(parts: list[object]) -> tuple[str, ...]:
    found: list[str] = []
    for part in parts:
        if typing.get_origin(part) is typing.Literal:
            found += [str(value) for value in typing.get_args(part)]
        elif isinstance(part, type) and issubclass(part, enum.Enum):
            found += [str(member.value) for member in part]
    return tuple(found)


def fields_of(model: type[BaseModel]) -> list[Field]:
    result = []
    for name, info in model.model_fields.items():
        alias = info.validation_alias or info.alias
        if isinstance(alias, AliasChoices):
            aliases = [choice for choice in alias.choices if isinstance(choice, str)]
        else:
            aliases = [alias] if isinstance(alias, str) else []
        label = info.title or (aliases[0] if aliases else name.replace("_", " ").capitalize())
        parts = _flatten(info.annotation)
        result.append(
            Field(
                key=aliases[0] if aliases else name,
                label=label,
                names=tuple(dict.fromkeys([label, *aliases, name])),
                required=info.is_required(),
                types=tuple(part for part in parts if isinstance(part, type)),
                choices=_choices(parts),
            )
        )
    return result


def normalize(text: object) -> str:
    """Compare headers by their letters and digits only, in any script."""
    return re.sub(r"[\W_]+", "", str(text or "").casefold())


def match_headers(
    headers: dict[int, str], fields: list[Field]
) -> tuple[dict[int, Field], list[tuple[str, Field]], list[str]]:
    """Return (column -> field, guesses made on a near match, headers nobody claimed)."""
    exact = {normalize(name): field for field in fields for name in field.names}
    columns: dict[int, Field] = {}
    leftover: dict[int, str] = {}
    for column, header in headers.items():
        field = exact.get(normalize(header))
        if field and field not in columns.values():
            columns[column] = field
        else:
            leftover[column] = header

    guesses: list[tuple[str, Field]] = []
    candidates = [
        (SequenceMatcher(None, normalize(header), normalize(name)).ratio(), column, header, field)
        for column, header in leftover.items()
        for field in fields
        if field not in columns.values()
        for name in field.names
    ]
    for score, column, header, field in sorted(candidates, key=lambda c: (-c[0], c[1])):
        if score < 0.85:
            break
        if column not in columns and field not in columns.values():
            columns[column] = field
            guesses.append((header, field))

    unused = [header for column, header in leftover.items() if column not in columns]
    return columns, guesses, unused


def closest(value: object, choices: tuple[str, ...]) -> str | None:
    lowered = {choice.casefold(): choice for choice in choices}
    hit = get_close_matches(str(value).casefold(), list(lowered), n=1, cutoff=0.7)
    return lowered[hit[0]] if hit else None
