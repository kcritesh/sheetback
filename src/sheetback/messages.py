"""Turn pydantic errors into sentences a non-developer can act on."""

from __future__ import annotations

from datetime import date, datetime

from .fields import Field, closest

NOT_A_DATE = "This isn't a date we can read. Please write it like 2026-01-31."


def show(value: object) -> str:
    if isinstance(value, datetime):
        value = value.date() if value.time() == datetime.min.time() else value
    text = str(value)
    return text if len(text) <= 60 else text[:57] + "..."


def explain(error: dict, field: Field | None, value: object) -> str:
    kind, ctx = error["type"], error.get("ctx") or {}

    if field and field.choices and kind in ("literal_error", "enum"):
        guess = closest(value, field.choices)
        if guess:
            return f'Did you mean "{guess}"? Allowed: {", ".join(field.choices)}.'
        return f"Use one of: {', '.join(field.choices)}."

    if kind == "missing":
        return "This is required. Please fill it in."
    if kind.startswith(("date_", "datetime_")) and field and _is_date(field):
        limits = {"date_past": "in the past", "date_future": "in the future"}
        if kind in limits:
            return f"This date needs to be {limits[kind]}."
        return NOT_A_DATE
    if kind in ("int_parsing", "int_type"):
        return "This needs to be a whole number, using digits only."
    if kind == "int_from_float":
        return "This needs to be a whole number, without decimals."
    if kind in ("float_parsing", "float_type", "decimal_parsing", "decimal_type"):
        return "This needs to be a number, using digits only."
    if kind in ("bool_parsing", "bool_type"):
        return "Please write yes or no."

    limits = {
        "greater_than": ("gt", "more than"),
        "greater_than_equal": ("ge", "at least"),
        "less_than": ("lt", "less than"),
        "less_than_equal": ("le", "at most"),
    }
    if kind in limits:
        key, words = limits[kind]
        return f"This needs to be {words} {show(ctx.get(key))}."
    if kind == "string_too_short":
        return f"This is too short. It needs at least {ctx.get('min_length')} characters."
    if kind == "string_too_long":
        return f"This is too long. It can have at most {ctx.get('max_length')} characters."
    if kind == "string_pattern_mismatch":
        return "This isn't in the expected format."

    # Messages from the developer's own validators are already written for people.
    text = (
        str(error.get("msg", "")).removeprefix("Value error, ").removeprefix("Assertion failed, ")
    )
    text = text.strip() or "This value isn't valid"
    text = text[0].upper() + text[1:]
    return text if text.endswith((".", "!", "?")) else text + "."


def _is_date(field: Field) -> bool:
    return any(issubclass(kind, date) for kind in field.types)
