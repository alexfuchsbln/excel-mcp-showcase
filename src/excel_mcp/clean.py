"""Clean values: whitespace, empty rows/columns, numbers and dates from text (German, British and American).

A column is converted only if all its texts match; decimal mark and order of day and month apply per column, not per
value. What the values leave open (1,234 or 01/02/2026) is decided by the locale of the source – without one it is
read as German ($1,234 as English), with a note. If a column then holds values of different kinds (number and text …), it becomes text.
"""
from __future__ import annotations

import numbers
import re
from collections.abc import Callable
from datetime import date, datetime, time, timedelta
from functools import partial
from typing import Literal

import pandas as pd

from .kinds import SYMBOLS

Locale = Literal["de", "en-GB", "en-US"]
AMBIGUOUS = "ambiguous (like 1,234 or 01/02/2026) – if read wrongly, set locale (de, en-GB, en-US)"

_NUMBER = {",": re.compile(r"-?((\d{1,3}(\.\d{3})+|\d+)(,\d+)?|,\d+)"),  # 1.234,56
           ".": re.compile(r"-?((\d{1,3}(,\d{3})+|\d+)(\.\d+)?|\.\d+)")}  # 1,234.56
_NUMERIC_TEXT = re.compile(r"-?[\d.,]*\d")
_LEADING_ZERO = re.compile(r"0[\d ]*\d")  # postal code, article or phone number: stays text
MAX_DIGITS = 15  # an Excel number holds no more digits: longer whole numbers are identifiers and stay text
_CURRENCIES = {**{symbol: code for code, symbol in SYMBOLS.items()}, **{code: code for code in SYMBOLS}}
_CURRENCY = re.compile("|".join(map(re.escape, _CURRENCIES)))
_ENGLISH = re.compile(r"[-(]*[$£]")  # symbol in front: $1,234 – but USD 1.234 is common in German
_DATE_FORMATS = [(re.compile(shape, re.I), fmt) for shape, fmt in (
    (r"\d{4}-\d{1,2}-\d{1,2}", "%Y-%m-%d"),
    (r"\d{1,2}\.\d{1,2}\.\d{4}", "%d.%m.%Y"),
    (r"\d{1,2}\.\d{1,2}\.\d{2}", "%d.%m.%y"),
    (r"\d{1,2}/\d{1,2}/\d{4}", "%d/%m/%Y"),  # American: month first
    (r"\d{1,2}/\d{1,2}/\d{2}", "%d/%m/%y"),
    (r"\d{1,2}-[a-z]{3}-\d{4}", "%d-%b-%Y"),  # 15-Jan-2026
    (r"\d{1,2}-[a-z]{3}-\d{2}", "%d-%b-%y"),
    (r"\d{1,2} [a-z]{3} \d{4}", "%d %b %Y"),  # 15 Jan 2026
    (r"\d{1,2} [a-z]{4,9} \d{4}", "%d %B %Y"),
    (r"[a-z]{3} \d{1,2}, \d{4}", "%b %d, %Y"),  # Jan 15, 2026
    (r"[a-z]{4,9} \d{1,2}, \d{4}", "%B %d, %Y"),
)]
_CLOCK = re.compile(r"[ T](\d{1,2}:\d\d(:\d\d)?( [AP]M)?)$", re.I)


def _bare(v: str) -> str:
    """Without currency and spaces: '1.234,50 €' → '1.234,50'. Minus: '($5.00)' and '5.00-' → '-5.00'; '$ -' → '0'.
    Spaces between digits only as thousands separators: 1 234 567, but not the phone number 555 123 4567."""
    amount = _CURRENCY.sub("", v)
    s = re.sub(r"(?<!\d)\s|\s(?!\d)|\s(?=\d{3}(?!\d))", "", amount)
    if s == "-" and amount != v:  # Excel's accounting format
        return "0"
    negative = re.fullmatch(r"\(([\d.,]+%?)\)|([\d.,]+)-", s)
    return "-" + (negative[1] or negative[2]) if negative else s


def decimal_marks(texts: list[str]) -> set[str]:
    """Decimal marks the values of a column prove: none (all ambiguous), one, or both (contradiction). A value is
    unambiguous with both characters (the last one separates the decimals), with one character several times
    (thousands: 1.234.567) or once where it cannot separate thousands (1,5 and 1.25, 0.125). 1234.567 stays open: it may be
    an identifier like 2026.010."""
    marks = set()
    for v in texts:
        s = _bare(v).removesuffix("%")
        if not _NUMERIC_TEXT.fullmatch(s):
            continue
        if "," in s and "." in s:
            marks.add(s[max(s.rfind(","), s.rfind("."))])
        elif s.count(",") + s.count(".") > 1:
            marks.add("," if "." in s else ".")
        elif re.search(r"[.,](\d{1,2}|\d{4,})$", s) or re.match(r"-?0?[.,]", s):
            marks.add("," if "," in s else ".")
    return marks


def parse_number(v: str, decimal: str) -> float | None:
    """Number from text with the column's decimal mark; '12,5 %' → 0.125."""
    s = _bare(v)
    pct = s.endswith("%")
    s = s.removesuffix("%")
    if not _NUMBER[decimal].fullmatch(s) or sum(c.isdigit() for c in s.split(decimal)[0]) > MAX_DIGITS:
        return None
    n = float(s.replace("." if decimal == "," else ",", "").replace(decimal, "."))
    return n / 100 if pct else n


def parse_date(v: str, month_first: bool = False) -> datetime | None:
    """Date from text, optionally with a time; month_first: 01/02/2026 is January 2."""
    v = re.sub(r"(?i)\bsept\b", "Sep", v.strip())
    clock = _CLOCK.search(v)
    day = v[:clock.start()] if clock else v
    fmt = next((f for shape, f in _DATE_FORMATS if shape.fullmatch(day)), None)
    if not fmt:
        return None
    if month_first:
        fmt = fmt.replace("%d/%m", "%m/%d")
    if clock:
        day += f" {clock[1]}"
        _, seconds, half = clock.groups()
        fmt += (" %I:%M" if half else " %H:%M") + (":%S" if seconds else "") + (" %p" if half else "")
    try:
        return datetime.strptime(day, fmt)
    except ValueError:
        return None


def _squash(v):
    """Collapse and strip whitespace; empty text becomes None."""
    if not isinstance(v, str):
        return v
    return re.sub(r"\s+", " ", v).strip() or None


def _parsed(texts: list[str], parse: Callable) -> dict | None:
    """Text → value for a whole column; None as soon as one text does not match."""
    values = {}
    for v in texts:
        if v not in values:
            value = parse(v)
            if value is None:
                return None
            values[v] = value
    return values


def converted_from(currency: str = "") -> str:
    """Note for a number column, with its currency; report.py looks for it."""
    return "numbers converted" + (f" ({currency})" if currency else "")


def _converted(s: pd.Series, locale: Locale | None) -> tuple[pd.Series, str | None]:
    """Texts → date or number if all texts of the column match; plus a note for the log."""
    texts = [v for v in s.dropna() if isinstance(v, str)]
    if not texts or any(_LEADING_ZERO.fullmatch(v) for v in texts):
        return s, None
    day_first, month_first = _parsed(texts, parse_date), _parsed(texts, partial(parse_date, month_first=True))
    if values := (month_first or day_first) if locale == "en-US" else (day_first or month_first):
        if (day_first is None or month_first is None) and any(isinstance(v, date) for v in s):
            return s, ("dates partly as text (like 01/13/2026) – Excel has probably swapped day and month in the others; "
                       "stays text, get the original file")
        note, reading = f"{len(texts)} dates converted", "German"
        ambiguous = bool(day_first and month_first and day_first != month_first)
        if any(d.year >= 2030 and str(d.year) not in v for v, d in values.items()):
            note += " (two-digit years from 30 to 68 read as 20xx)"
    else:
        currencies = sorted({_CURRENCIES[c] for v in texts for c in _CURRENCY.findall(v)})
        marks = decimal_marks(texts)
        english = locale in ("en-GB", "en-US") or not locale and any(map(_ENGLISH.match, texts))
        decimal = next(iter(marks), "." if english else ",")
        parse = partial(parse_number, decimal=decimal)
        values = _parsed(texts, parse) if len(marks) < 2 else None
        if not values:
            if len(marks) > 1:
                return s, "inconsistent decimal marks (comma and point) – stays text"
            sample = texts[:1000]
            mostly = sum(parse(v) is not None for v in sample) * 2 > len(sample)
            return s, "mostly numbers, but not all values can be read as one – stays text" if mostly else None
        if len(currencies) > 1:
            return s, f"several currencies ({', '.join(currencies)}) – stays text"
        separators = any("," in v or "." in v for v in values)
        if not currencies and not separators and any("(" in v for v in values):
            return s, "whole numbers in parentheses (numbering or negative?) – stays text"
        note, reading = f"{len(texts)} " + converted_from(*currencies), "English" if english else "German"
        ambiguous = not marks and separators
    if ambiguous and not locale:
        note += f", read as {reading} – {AMBIGUOUS}"
    return s.map(lambda v: values[v] if isinstance(v, str) else v), note


def _kind(v) -> str:
    if isinstance(v, bool):
        return "boolean"
    if isinstance(v, numbers.Number):
        return "number"
    if isinstance(v, date):  # datetime too: DuckDB stores both as TIMESTAMP
        return "date"
    return {time: "time", timedelta: "duration", str: "text"}.get(type(v), type(v).__name__)


def _as_text(v):
    if v is None or isinstance(v, str):
        return v
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime) and v.time() == time():
        return v.date().isoformat()
    return v.isoformat(" ") if isinstance(v, datetime) else str(v)


def clean_dataframe(df: pd.DataFrame, locale: Locale | None = None) -> tuple[pd.DataFrame, list[str]]:
    """Returns the cleaned DataFrame and a log of the changes. Duplicates stay (they can be genuine).
    locale: how the source writes numbers and dates – only for columns whose values leave it open."""
    log: list[str] = []
    rows, cols = df.shape
    df = df.dropna(how="all").dropna(axis=1, how="all")
    if rows - len(df):
        log.append(f"{rows - len(df)} empty rows removed")
    if cols - df.shape[1]:
        log.append(f"{cols - df.shape[1]} empty columns removed")

    for i, col in enumerate(df.columns):  # by position, headers can be duplicated
        s = df.iloc[:, i].astype(object)  # object: pandas must not turn dates and numbers back into text
        if changed := sum(isinstance(v, str) and _squash(v) != v for v in s):
            log.append(f"'{col}': {changed} values trimmed")
        s = s.map(_squash)
        converted, note = _converted(s, locale)
        kinds = {_kind(v) for v in converted.dropna()}
        if len(kinds) > 1:  # otherwise DuckDB would not create the table at all (or turn 1 into the text "1.0")
            reason = note if converted is s else None  # _converted already says why
            converted, note = s.map(_as_text), reason or f"mixed values ({', '.join(sorted(kinds))}) – stays text"
        elif kinds == {"number"}:
            converted = pd.to_numeric(converted)  # real number column instead of object
            if pd.api.types.is_float_dtype(converted) and (converted.dropna() % 1 == 0).all() and converted.abs().max() < 2**63:
                converted = converted.astype("Int64")  # 10023 instead of 10023.0
        if note:
            log.append(f"'{col}': {note}")
        df.isetitem(i, converted)
    return df.reset_index(drop=True), log
