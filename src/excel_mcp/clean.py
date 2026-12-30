"""Clean values: whitespace, empty rows/columns, numbers and dates from text (German, British and American).

A column is converted only if all its texts match; decimal mark and order of day and month apply per column, not per
value. What the values leave open (1,234 or 01/02/2026) is decided by the locale of the source – without one it is
read as German ($1,234 as English), with a note. If a column then holds values of different kinds (number and text …), it becomes text.
"""
from __future__ import annotations

import numbers
import re
from collections.abc import Callable, Iterable
from datetime import date, datetime, time, timedelta
from functools import partial
from typing import Literal

import pandas as pd

from . import money
from .doubts import Doubt
from .util import is_amount

Locale = Literal["de", "en-GB", "en-US"]
AMBIGUOUS = "ambiguous (like 1,234 or 01/02/2026) – if read wrongly, set locale (de, en-GB, en-US)"

_NUMBER = {",": re.compile(r"-?((\d{1,3}(\.\d{3})+|\d+)(,\d+)?|,\d+)"),  # 1.234,56
           ".": re.compile(r"-?((\d{1,3}(,\d{3})+|\d+)(\.\d+)?|\.\d+)")}  # 1,234.56
_INDIAN = re.compile(r"-?(\d{1,2}(,\d{2})*,\d{3}|\d+)(\.\d+)?")  # 1,23,456.00 – only with these currencies: otherwise a list
INDIAN = {"INR", "Rs", "PKR", "BDT", "NPR", "LKR"}
MAX_AMOUNT = 60  # characters: longer texts are no numbers or dates, looking closer took half a minute
_NUMERIC_TEXT = re.compile(r"-?[\d.,]*\d")
_LEADING_ZERO = re.compile(r"[-−]?0 *\d([\d .]*\d)?")  # postal code, article, phone or item number (01.10): stays text
_ZEROS = Doubt(
    "leading zeros with a point or minus (like 01.10) – stays text; if these are numbers, convert them in the SQL",
    de="Werte mit führender Null und Punkt oder Minus (wie 01.10) bleiben Text – sind es Zahlen, "
       "stimmen Reihenfolge, Minimum und Maximum nicht",
    en="values with a leading zero and a point or minus (like 01.10) stay text – if they are numbers, order, minimum and maximum are wrong")
MAX_DIGITS = 15  # an Excel number holds no more digits: longer whole numbers are identifiers and stay text
_DATE_FORMATS = [(re.compile(shape, re.I), fmt) for shape, fmt in (
    (r"\d{4}-\d{1,2}-\d{1,2}", "%Y-%m-%d"),
    (r"\d{4}/\d{1,2}/\d{1,2}", "%Y/%m/%d"),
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


class Notes(list):
    """What reading a table has changed or left open, one text each – and what follows for the currencies of its columns."""
    def __init__(self) -> None:
        super().__init__()
        self.marks: dict[str, set[str]] = {}  # header → currency marks in its texts and cell formats
        self.unnamed: set[str] = set()  # amounts whose cell format leaves the currency to the computer
        self.codes: dict[str, list[str]] = {}  # codes in the header that may be a currency or something else (source.py)


def _bare(v: str) -> str:
    """Without currency and spaces: '1.234,50 €' → '1.234,50'. Minus: '($5.00)' and '5.00-' → '-5.00'; '$ -' → '0'.
    Spaces and apostrophes between digits only as thousands separators: 1 234 567 and Swiss 1'234, but not the phone
    number 555 123 4567."""
    amount = money.without(v).replace("−", "-")
    if amount != v:
        amount = re.sub(r"(?<=\d)[.,][-–—]+\s*$", "", amount)  # CHF 12.–
    s = re.sub(r"(?<!\d)\s|\s(?!\d)|(\s|(?<=\d)['’])(?=\d{3}(?!\d))", "", amount)
    if s == "-" and amount != v:  # Excel's accounting format
        return "0"
    negative = re.fullmatch(r"\(([\d.,]+%?)\)|([\d.,]+)-", s)
    return "-" + (negative[1] or negative[2]) if negative else s


def decimal_marks(bare: Iterable[str]) -> set[str]:
    """Decimal marks the values of a column (see _bare) prove: none (all ambiguous), one, or both (contradiction). A value is
    unambiguous with both characters (the last one separates the decimals), with one character several times
    (thousands: 1.234.567) or once where it cannot separate thousands (1,5 and 1.25, 0.125). 1234.567 stays open: it may be
    an identifier like 2026.010."""
    marks = set()
    for v in bare:
        s = v.removesuffix("%")
        if not _NUMERIC_TEXT.fullmatch(s):
            continue
        if "," in s and "." in s:
            marks.add(s[max(s.rfind(","), s.rfind("."))])
        elif s.count(",") + s.count(".") > 1:
            marks.add("," if "." in s else ".")
        elif re.search(r"[.,](\d{1,2}|\d{4,})$", s) or re.match(r"-?0?[.,]", s):
            marks.add("," if "," in s else ".")
    return marks


def is_english(locale: Locale | None) -> bool:
    return (locale or "").startswith("en")


def _number(s: str, decimal: str, indian: bool) -> float | None:
    """Number from bare text with the column's decimal mark; '12,5%' → 0.125. indian: 1,23,456 is a number too."""
    pct = s.endswith("%")
    s = s.removesuffix("%")
    shaped = _NUMBER[decimal].fullmatch(s) or indian and decimal == "." and _INDIAN.fullmatch(s)
    if not shaped or sum(c.isdigit() for c in s.split(decimal)[0]) > MAX_DIGITS:
        return None
    n = float(s.replace("." if decimal == "," else ",", "").replace(decimal, "."))
    return n / 100 if pct else n


def is_number(v) -> bool:
    """A number, or a text that is one: '1.234,50 €' – but no date."""
    if isinstance(v, str):
        return (len(v) <= MAX_AMOUNT and any(map(str.isdigit, v))
                and bool(_NUMERIC_TEXT.fullmatch(_bare(v).removesuffix("%")))
                and not parse_date(v) and not parse_date(v, month_first=True))
    return isinstance(v, (numbers.Number, timedelta)) and not isinstance(v, bool)


def parse_date(v: str, month_first: bool = False) -> datetime | None:
    """Date from text, optionally with a time; month_first: 01/02/2026 is January 2."""
    if len(v) > MAX_AMOUNT:
        return None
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


def _doubtful(v: str, amounts: bool) -> str | None:
    """A currency in the text that may be something else: 'TOP 10' or '30 SEK' outside of amounts, 'SVC-1001', 'STN 001'."""
    for s in money.spellings(v):
        if s[-1] not in money.SIGNS and s not in ("EUR", "USD", "GBP") and (
                not amounts and s not in money.TRUSTED or re.search(rf"{re.escape(s)}-?\d", v)
                or "." not in (bare := _bare(v)) and _LEADING_ZERO.fullmatch(bare)):
            return s
    return None


def _plain(v, values: dict) -> bool:
    """Next to percentages: is this no percentage? 0 is the same either way, and a real number up to 1 may be a cell
    in percent format (0.08 = 8 %)."""
    return bool(values[v]) and not v.endswith("%") if isinstance(v, str) else isinstance(v, numbers.Number) and abs(v) > 1


def _converted(column: pd.Series, locale: Locale | None, amounts: bool) -> tuple[pd.Series, str | None, list[str]]:
    """Texts → date or number if all texts of the column match; plus a note and the currency marks.
    amounts: named as money."""
    texts = [v for v in column.dropna() if isinstance(v, str)]
    if not texts:
        return column, None, []
    centuries, currencies = False, []
    day_first, month_first = _parsed(texts, parse_date), _parsed(texts, partial(parse_date, month_first=True))
    if values := (month_first or day_first) if locale == "en-US" else (day_first or month_first):
        if (day_first is None or month_first is None) and any(isinstance(v, date) for v in column):
            return column, ("dates partly as text (like 01/13/2026) – Excel has probably swapped day and month in the others; "
                            "stays text, get the original file"), []
        note, reading = f"{len(texts)} dates converted", "German"
        ambiguous = bool(day_first and month_first and day_first != month_first)
        centuries = any(d.year >= 2030 and str(d.year) not in v for v, d in values.items())
    elif zeros := [v for v in texts if _LEADING_ZERO.fullmatch(v)]:
        if not all("." in v for v in zeros) or not (amounts or any(map(money.spellings, texts))):  # an amount 00.00 is a number
            return column, _ZEROS if any(re.search(r"[-−.]", v) and not parse_date(v) for v in zeros) else None, []
    if not values:
        bare = {v: _bare(v) for v in texts[:1000] if len(v) <= MAX_AMOUNT}
        if sum(bool(_NUMERIC_TEXT.fullmatch(bare.get(v, "").removesuffix("%"))) for v in texts[:1000]) * 2 <= len(texts[:1000]):
            return column, None, []  # mostly words: no need to look at all of them
        bare = {v: _bare(v) for v in texts if len(v) <= MAX_AMOUNT}
        currencies = sorted(money.merged({mark for v in bare if (found := money.spellings(v)) for mark in money.marks(found)}))
        marks = decimal_marks(bare.values())
        english = is_english(locale) or not locale and any(map(money.ENGLISH.match, bare))
        decimals = money.DECIMALS.get(currencies[0]) if len(currencies) == 1 else None
        used = {c for v in bare.values() for c in ",." if c in v}
        decimal = next(iter(marks), "." if english else ",")
        if not marks and len(used) == 1 and (decimals == 0 or decimals == 3 and not locale):  # ¥1,234 is no 1.234, 12.500 KWD may be
            decimal = next(iter(used if decimals == 3 else {",", "."} - used))
        indian = bool(INDIAN.intersection(currencies))

        def parse(v: str) -> float | None:
            return _number(bare.get(v, ""), decimal, indian)
        values = _parsed(texts, parse) if len(marks) < 2 else None
        if not values:
            if len(marks) > 1:
                return column, "inconsistent decimal marks (comma and point) – stays text", []
            sample = texts[:1000]
            mostly = sum(parse(v) is not None for v in sample) * 2 > len(sample)
            return column, "mostly numbers, but not all values can be read as one – stays text" if mostly else None, []
        if len(currencies) > 1:
            return column, f"several currencies ({', '.join(currencies)}) – stays text", []
        if doubtful := next((s for v in values if (s := _doubtful(v, amounts))), None):
            return column, f"numbers with '{doubtful}' (currency or something else?) – stays text", []
        if any(v.endswith("%") for v in texts) and any(_plain(v, values) for v in column.dropna()):
            return column, "percentages and plain numbers mixed – stays text", []
        if not currencies and not used and any("(" in v for v in values):
            return column, "whole numbers in parentheses (numbering or negative?) – stays text", []
        note = f"{len(texts)} numbers converted" + (f" ({currencies[0]})" if currencies else "")
        reading = "English" if decimal == "." else "German"
        ambiguous = not marks and bool(used) and decimals != 0
    de, en = [], []  # for readers of the report
    if centuries:
        note += " (two-digit years from 30 to 68 read as 20xx)"
        de.append("zweistellige Jahre 30 bis 68 als 2030 bis 2068 gelesen – ein Geburtsjahr läge dann 100 Jahre zu spät")
        en.append("two-digit years from 30 to 68 read as 2030 to 2068 – a year of birth would be 100 years too late")
    if ambiguous and not locale:
        note += f", read as {reading} – {AMBIGUOUS}"
        de.append("mehrdeutige Schreibweise (wie 1,234 oder 01/02/2026), "
                  f"{'deutsch' if reading == 'German' else 'englisch'} gelesen – ist das falsch, sind es auch die Werte")
        en.append(f"ambiguous notation (like 1,234 or 01/02/2026), read as {reading} – if that is wrong, so are the values")
    if de:
        note = Doubt(note, de="; ".join(de), en="; ".join(en))
    return column.map(lambda v: values[v] if isinstance(v, str) else v), note, currencies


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


def clean_dataframe(df: pd.DataFrame, locale: Locale | None = None) -> tuple[pd.DataFrame, Notes]:
    """Returns the cleaned DataFrame and a log of the changes. Duplicates stay (they can be genuine).
    locale: how the source writes numbers and dates – only for columns whose values leave it open."""
    log = Notes()
    rows, cols = df.shape
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df = df.loc[~(df.isna() | df.map(lambda v: isinstance(v, str) and not v.strip())).to_numpy().all(axis=1)]  # only spaces
    if rows - len(df):
        log.append(f"{rows - len(df)} empty rows removed")
    if cols - df.shape[1]:
        log.append(f"{cols - df.shape[1]} empty columns removed")

    for i, col in enumerate(df.columns):  # by position, headers can be duplicated
        s = df.iloc[:, i].astype(object)  # object: pandas must not turn dates and numbers back into text
        if changed := sum(isinstance(v, str) and _squash(v) != v for v in s):
            log.append(f"'{col}': {changed} values trimmed")
        s = s.map(_squash)
        converted, note, marks = _converted(s, locale, is_amount(str(col)))
        kinds = {_kind(v) for v in converted.dropna()}
        if len(kinds) > 1:  # otherwise DuckDB would not create the table at all (or turn 1 into the text "1.0")
            reason = note if converted is s else None  # _converted already says why
            marks, converted, note = [], s.map(_as_text), reason or f"mixed values ({', '.join(sorted(kinds))}) – stays text"
        elif kinds == {"number"}:
            converted = pd.to_numeric(converted)  # real number column instead of object
            if pd.api.types.is_float_dtype(converted) and (converted.dropna() % 1 == 0).all() and converted.abs().max() < 2**63:
                converted = converted.astype("Int64")  # 10023 instead of 10023.0
        if marks:
            log.marks[col] = set(marks)
        if note:
            place = f"'{col}': "
            log.append(note.at(place) if isinstance(note, Doubt) else place + note)
        df.isetitem(i, converted)
    return df.reset_index(drop=True), log
