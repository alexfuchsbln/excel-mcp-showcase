"""Shared helpers: errors for the AI, cleaning up when the server is ended, finding the header row and making it unique,
detecting the column kind, values as in Excel."""
from __future__ import annotations

import errno
import math
import numbers
import os
import re
import shutil
import signal
import tempfile
import time as clock
from collections.abc import Callable, Iterable, Iterator, Sequence
from contextlib import contextmanager
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from itertools import islice
from pathlib import Path
from threading import Lock

import pandas as pd
from mcp.server.mcpserver.exceptions import ToolError as MCPToolError

from . import money


class ToolError(MCPToolError, ValueError):
    """Error with a clear message for the AI. The MCP SDK passes the text on only for its own ToolError."""


_REFUSED = {errno.ENOSPC, errno.EDQUOT, errno.EACCES, errno.EPERM, errno.EROFS, errno.EIO, errno.EMFILE, errno.ENFILE, errno.ESTALE,
            errno.ETIMEDOUT}


def by_computer(error: Exception) -> bool:
    """Disk, permissions or drive – and not a damaged file, for which zipfile raises an OSError too."""
    return isinstance(error, OSError) and error.errno in _REFUSED


def refused(error: OSError) -> str:
    """What to say if the computer refuses something: nobody has to change the input for that."""
    if error.errno == errno.ENAMETOOLONG:
        return "file name too long – choose a shorter one"
    path = error.filename2 or error.filename  # of a swap the target, not the temporary file
    place = f" {path}" if path else ""
    return (f"the computer refused to read or write{place} ({error.strerror or type(error).__name__}) – not caused by the input: the user "
            "has to check free disk space, permissions and whether the drive is connected")


UNFINISHED: set[Path] = set()  # own temporary files and folders
RUNNING: set[int] = set()  # process groups of LibreOffice
STARTING = Lock()  # held while something of the two is created and entered


@contextmanager
def temporary_folder() -> Iterator[Path]:
    """Only readable for the user, always deleted afterwards."""
    with STARTING:
        temporary = tempfile.TemporaryDirectory(prefix="excel-mcp-")
        folder = Path(temporary.name)
        UNFINISHED.add(folder)
    try:
        yield folder
    finally:
        temporary.cleanup()
        UNFINISHED.discard(folder)


def kill_group(group: int) -> None:
    """Ends a process and everything it has started itself."""
    try:
        os.killpg(group, signal.SIGKILL)
    except (ProcessLookupError, PermissionError):  # already ended; macOS says PermissionError until they are collected
        pass


def clean_up_when_ended() -> None:
    """AI clients end the server with a signal, even during a build: then LibreOffice, which has a process group of its own,
    is ended too and nothing unfinished stays behind. Only SIGKILL leaves no time for that."""
    def clean_up(number, _) -> None:
        STARTING.acquire(timeout=1)  # and never released: from here on nothing new begins
        for _ in range(20):  # LibreOffice may still be writing
            for group in tuple(RUNNING):
                kill_group(group)
            for path in tuple(UNFINISHED):
                shutil.rmtree(path, ignore_errors=True) if path.is_dir() else path.unlink(missing_ok=True)
            if not any(path.exists() for path in tuple(UNFINISHED)):
                break
            clock.sleep(0.05)
        signal.signal(number, signal.SIG_DFL)
        os.kill(os.getpid(), number)
    for number in (signal.SIGTERM, signal.SIGINT, signal.SIGHUP):
        if signal.getsignal(number) != signal.SIG_IGN:  # e.g. SIGHUP under nohup
            signal.signal(number, clean_up)


_CONTROL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufffe\uffff]")  # break the XML of an Excel table
_ESCAPE = re.compile(r"_(x[0-9A-Fa-f]{4}_)")  # Excel would read _x0041_ in a table header as "A"
MAX_HEADER = 255  # characters per column header of an Excel table
MAX_TEXT = 32_767  # characters per cell, as in Excel


def numbered(base: str, taken: Callable[[str], bool], separator: str = " ", stem: str | None = None) -> str:
    """base, otherwise "base 2", "base 3" … until taken(name) is false; stem replaces base before the counter
    (e.g. shortened so the counter fits)."""
    name, n = base, 2
    while taken(name):
        name, n = f"{stem or base}{separator}{n}", n + 1
    return name


def unique_headers(values, empty: str = "Spalte") -> list[str]:
    """Header row → unique, non-empty names: whitespace collapsed, empty → 'Spalte 3' (word: empty), duplicate → 'Betrag 2';
    without control characters and Excel escapes, at most MAX_HEADER characters."""
    out, seen = [], set()
    for i, v in enumerate(values, 1):
        base = re.sub(r"\s+", " ", _CONTROL.sub("", str(v))).strip() if v is not None else ""
        base = _ESCAPE.sub(r"-\1", base)[:MAX_HEADER - 4]  # room for " 999"
        name = numbered(base or f"{empty} {i}", lambda n: n.lower() in seen)
        seen.add(name.lower())
        out.append(name)
    return out


def cell_text(text: str) -> str:
    """Text as a cell stores it: without control characters, at most MAX_TEXT characters."""
    return _CONTROL.sub("", text)[:MAX_TEXT]


def detect_header_row(rows: Iterable[Sequence], scan: int = 20) -> int:
    """First row that is at least two thirds as wide as the widest of the first rows (1-based).
    Title, filter and group rows above it are narrower, as is a preamble like "Mandant | 1000";
    years in the header do not get in the way."""
    widths = [sum(v not in (None, "") for v in row) for row in islice(rows, scan)]
    widest = max(widths, default=0)
    return next((i for i, n in enumerate(widths, 1) if n and n * 3 >= widest * 2), 1)


# Keywords in the column name. *_HEADS also match at the end of German compounds ("Reisekosten", but not
# "Kostenstelle"), *_WORDS only as a whole word ("Ist", but not "Liste"). Identifiers and months only on the last word
# ("Kunden Nr.", not "Konto Saldo"), years only with values that look like years ("Geschäftsjahr" 2026, not "Vorjahr"
# 1.250.000). English: AMOUNT_WORDS on the last word ("Net Sales", not "Sales Qty"); ENGLISH_IDS also win over an
# English amount ("Cost Center", "Price List No", but not "Cost per Center" or "Umsatz Konto").
CURRENCY_HEADS = ("umsatz", "betrag", "preis", "kosten", "gehalt", "budget", "wert", "erlös", "netto", "brutto", "summe")
CURRENCY_WORDS = ("ist", "plan", "revenue", "amount", "price", "cost")
AMOUNT_WORDS = ("revenue", "revenues", "amount", "amounts", "price", "prices", "cost", "costs", "sales", "turnover",
                "expense", "expenses", "salary", "salaries", "wages", "profit", "income", "earnings", "fee", "fees",
                "actual", "debit", "credit", "subtotal")
COUNT_WORDS = ("number", "count", "qty", "quantity")  # "Number of Sales"
PERCENT_HEADS = ("quote", "anteil", "marge", "prozent")
PERCENT_WORDS = ("%", "rate", "share", "margin", "percent", "percentage", "pct", "growth")
ID_HEADS = ("nummer", "kennung", "nr", "leitzahl")  # Kundennr, Postleitzahl
ID_WORDS = ("id", "plz", "konto", "kostenstelle", "monat", "month")
ENGLISH_IDS = ("id", "no", "num", "number", "#", "code", "zip", "zipcode", "postcode", "account", "center", "centre")
YEAR_HEADS, YEAR_WORDS = ("jahr",), ("year",)  # Geschäftsjahr


def tokenize(name: str) -> list[str]:
    """Lower-case words and symbols of a column name: 'Umsatz_netto (€)' → umsatz, netto, €."""
    return re.findall(r"[a-zäöüß]+|[%€$£#]", name.lower())


def _named(name: str, heads: tuple, words: tuple, last: bool = False) -> bool:
    tokens = tokenize(name)
    return any(t in words or t.endswith(heads) for t in (tokens[-1:] if last else tokens))


def is_amount(name: str) -> bool:
    """Does the column name speak of money: 'Umsatz', 'Net Sales', 'Fee'?"""
    return _named(name, CURRENCY_HEADS, CURRENCY_WORDS + AMOUNT_WORDS)


def is_percent(name: str) -> bool:
    """Does the column name speak of percentages: 'Quote', 'Growth', 'Abweichung %'?"""
    return _named(name, PERCENT_HEADS, PERCENT_WORDS)


_RATE_IN_NAME = re.compile(r"(?<!\d)(100|\d{1,2}([.,]\d+)?)\s?%")  # "Umsatz inkl. 19 % MwSt" are amounts


def is_rate(name: str) -> bool:
    """Certainly percentages or exchange rates, which no total may add up."""
    name = _RATE_IN_NAME.sub(" ", name)
    return _named(name, ("prozent", "wechselkurs"), ("%", "percent", "percentage", "pct")) or (
        _named(name, (), ("exchange",)) and _named(name, (), ("rate", "rates")))


def maybe_rate(name: str, values: list) -> bool:
    """Up to 100, "Marge" and "Rate" count as percentages, but they may be money."""
    return is_percent(_RATE_IN_NAME.sub(" ", name)) and max((abs(v) for v in values if v is not None), default=0) <= 100


def currencies_of(name: str) -> set[str]:
    """Marks (money.py) in a column name: 'Amount USD', 'amount_chf', 'umsatz_sek' and 'Q1 (TRY)' – but not 'Dauer SEK',
    'Teile NOK' or 'sales_all' (unsure_codes)."""
    words = re.findall(r"[^\W\d_]+", name)
    found = [s for s in money.spellings(name) if s not in money.DECIMALS and (
        not s[0].isalpha() or s[-1] in "$¥" or s in money.TRUSTED or f"({s})" in name)]
    for i, word in enumerate(words):
        code, last = word.upper(), i == len(words) - 1
        if code in money.DECIMALS and (
                code in ("EUR", "USD", "GBP") or code in money.TRUSTED and (word.isupper() or last)
                or word.isupper() and (f"({word})" in name or f"[{word}]" in name)
                or last and code not in money.WORDS and is_amount(" ".join(words[:-1]))):
            found.append(code)
    return money.merged(money.marks(found))


def unsure_codes(name: str) -> list[str]:
    """Codes in capitals that do not count as the currency of the column, because they may mean something else."""
    known = currencies_of(name)
    return [] if known else [w for w in re.findall(r"[^\W\d_]+", name) if w in money.DECIMALS]


def named_currency(name: str) -> str | None:
    """The currency mark of a column name; None without or with several ('EUR/USD')."""
    found = currencies_of(name)
    return found.pop() if len(found) == 1 else None


def column_kind(name: str, series: pd.Series, money: bool = False) -> str:
    """date, percent, currency, id, int, number or text – by the values, refined by the name. money: the source writes or
    formats the column as amounts, whatever its name ("Belopp").
    Formulas (e.g. a total row) do not count."""
    vals = [v for v in series.dropna() if not (isinstance(v, str) and v.startswith("="))]
    if not vals:
        return "text"
    if all(isinstance(v, date) for v in vals):
        return "date"
    if not all(isinstance(v, (numbers.Real, Decimal)) and not isinstance(v, bool) for v in vals):
        return "text"
    nums = pd.Series(vals, dtype=float)
    whole = bool((nums % 1 == 0).all())
    english = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", name)  # CustomerID, NetSales
    if _named(name, (), ("exchange",)):  # Exchange Rate EUR/USD: neither percent nor amount
        return "number"
    if is_percent(name) and nums.abs().max() <= 1.5:
        return "percent"
    if (whole and _named(english, (), ENGLISH_IDS, last=True) and tokenize(name) not in (["number"], ["total", "number"])
            and not _named(name, CURRENCY_HEADS, ("ist", "plan", "per", "by", "for"))):
        return "id"
    if (_named(name, CURRENCY_HEADS, CURRENCY_WORDS) or currencies_of(name)) and not _named(name, (), ("%", "percent", "pct")):
        return "currency"
    if whole and (_named(name, ID_HEADS, ID_WORDS, last=True) or
                  (_named(name, YEAR_HEADS, YEAR_WORDS) and nums.between(1900, 2100).all())):
        return "id"
    if _named(english, (), AMOUNT_WORDS, last=True) and not _named(english, (), COUNT_WORDS):
        return "currency"
    return "currency" if money else "int" if whole else "number"


def to_excel(value):
    """Value as Excel stores it: date/time as serial number (days since 1899-12-30, one less before 1900-03-01, as Excel
    counts a 29.02.1900), time of day and duration as a fraction of days, Decimal as float, NaN/±inf empty. Report and check
    thus compare the same representation."""
    if value is None or (isinstance(value, float) and not math.isfinite(value)):
        return None
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, datetime):
        days = (value.replace(tzinfo=None) - datetime(1899, 12, 30)).total_seconds() / 86400
        return days if days >= 61 else days - 1
    if isinstance(value, date):
        days = (value - date(1899, 12, 30)).days
        return days if days >= 61 else days - 1
    if isinstance(value, time):
        return (value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6) / 86400
    if isinstance(value, timedelta):
        return value.total_seconds() / 86400
    return value
