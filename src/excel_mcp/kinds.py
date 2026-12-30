"""Kinds of values in the report: SQL type → kind (number, date …), kind → number format, and the rules for
categories that Excel would compare differently from SQL."""
from __future__ import annotations

import re

from . import money
from .util import ToolError

FAMILIES = {  # kind of an SQL type; other types (list, time, interval …) are no use for calculations or as categories
    "number": re.compile(r"U?(TINY|SMALL|BIG|HUGE)?INT(EGER)?|FLOAT|DOUBLE|REAL|DECIMAL(\(\d+,\d+\))?"),
    "date": re.compile(r"DATE"),
    "timestamp": re.compile(r"TIMESTAMP[A-Z_ ]*"),
    "text": re.compile(r"VARCHAR"),
    "boolean": re.compile(r"BOOLEAN"),
}
TEMPORAL = ("date", "timestamp")
NUMBER_FORMATS = {"int": "#,##0", "number": "#,##0.00", "percent": "0.0%",
                  "delta_pct": "+0.0%;[Red]-0.0%;0.0%", "id": "0", "text": "@"}  # currency and date: Writer.number_format
KIND_TO_FORMAT = {"currency": "currency", "percent": "percent", "int": "int", "id": "id", "date": "date"}  # otherwise number
_MONTHS = ("januar|january|jan|februar|february|feb|märz|march|mär|mrz|mar|april|apr|mai|may|juni|june|jun|juli|july|"
           "jul|august|aug|september|sept|sep|oktober|october|okt|oct|november|nov|dezember|december|dez|dec")
_TRUTH = ("true", "false", "wahr", "falsch")


def family(sql_type: str) -> str | None:
    """'DECIMAL(18,3)' → 'number', 'TIMESTAMP WITH TIME ZONE' → 'timestamp'; None for lists, times …"""
    return next((name for name, pattern in FAMILIES.items() if pattern.fullmatch(sql_type)), None)


def shown(value, number_format: str) -> str:
    """Roughly how Excel shows a number – for the column width."""
    positive = number_format.split(";")[0].replace('"', "")
    if not (digits := re.search(r"(#,##)?0(?:\.(0+))?", positive)):  # text or date
        return str(value)
    if "%" in positive:
        value *= 100
    number = f"{value:{',' if digits[1] else ''}.{len(digits[2] or '')}f}"
    return positive[:digits.start()] + number + positive[digits.end():]


def _like_number(text: str) -> bool:
    """Does Excel's criteria parser read the text as a number, date or time? Digits with separators, parentheses,
    exponent or month names: 2026-01, 01/2026, Jan 2026, 1/2, 12:30, 2 PM, (5), +5, 3e5 – not "+1+1"."""
    rest = re.sub(rf"(?i)\b({_MONTHS}|[ap]m)\b|(?<=\d)e[+-]?(?=\d)", "", text.strip())
    return bool(re.search(r"\d", rest) and re.fullmatch(rf"\+?[\d\s.,:/()\-%{money.SIGNS}]+", rest))


def check_categories(categories: list, by: str) -> None:
    """Refuses text categories that Excel compares differently from SQL (case, number, date or boolean as text,
    empty text, criterion over 255 characters). Wildcards are escaped by formulas.grouped."""
    folded: dict[str, str] = {}
    hint = f"adjust in the SQL (column '{by}')"
    for k in categories:
        if not isinstance(k, str):
            continue
        if not k.strip():
            raise ToolError(f"Category in '{by}' is empty – {hint}, e.g. coalesce(nullif({by}, ''), '(none)')")
        if 1 + len(k) + sum(map(k.count, "~*?")) > 255:  # criterion: = in front, wildcards escaped
            raise ToolError(f"Category in '{by}' is too long – at most 254 characters, of which ~ * ? count twice: Excel "
                            f"compares only 255, with = in front; {hint}")
        if k.strip().casefold() in _TRUTH:
            raise ToolError(f"Category '{k}' is a boolean for Excel – {hint}, e.g. with text in front")
        if _like_number(k):
            raise ToolError(f"Category '{k[:40]}' looks like a number or date to Excel – {hint}: as a number "
                            "(CAST) or with text in front")
        other = folded.setdefault(k.casefold(), k)
        if other != k:
            raise ToolError(f"Categories '{other}' and '{k}' are equal for Excel (case-insensitive) – "
                            f"{hint}, e.g. upper({by})")
