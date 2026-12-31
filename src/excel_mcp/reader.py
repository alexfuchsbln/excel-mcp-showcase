"""File → raw rows per sheet. Empty cells are None.

Excel formats (xlsx, xlsm, xls, ods) via calamine: stored values only – macros and formulas never run.
CSV: a quote that is never closed is an error; encoding UTF-8, UTF-16 (with BOM), Windows-1252 or Latin-1; the delimiter is detected.
Limits against crafted files: at most MAX_CELLS cells and MAX_COLUMNS columns per sheet, MAX_TOTAL_CELLS cells and
MAX_TOTAL_TEXT characters per file, at most MAX_UNPACKED unpacked – checked before calamine opens the file (extent.py);
cell text at most MAX_TEXT characters, as in Excel.
"""
from __future__ import annotations

import csv
import io
import re
from collections.abc import Sequence
from itertools import chain, groupby
from pathlib import Path

from python_calamine import CalamineError, CalamineWorkbook, PasswordError, XmlError, ZipError

from . import extent
from .doubts import Doubt
from .util import MAX_TEXT, ToolError, by_computer

MAX_CELLS = 2_000_000
MAX_COLUMNS = 1000
MAX_TOTAL_CELLS = 6_000_000  # in all sheets of a file together: they are in memory at the same time
MAX_TOTAL_TEXT = 300_000_000  # characters in all cells of a file, as calamine copies a shared text for every cell
SAMPLE = 64 * 1024  # characters of a CSV file that decide its delimiter
_ONE_VALUE = re.compile(r"[^,]+, [^,]+|-?[\d.]+,\d+\D*")  # "Meier, Hans" or "1,50 EUR" in a file with a single column
_DIGIT, _LETTER = re.compile(r"\d"), re.compile(r"[^\W\d_]")
_LINE_END = re.compile(r"\r\n|\r|\n")
ERROR = "#ERROR!"  # an error cell of an xlsx/xlsm/ods file, whichever error it is; table.py reports it
NO_RESULT = "#NO_RESULT!"  # a formula without a stored value: the program that wrote the file did not compute; also for table.py
XLS_NOTE = Doubt("error cells (#DIV/0! …) of .xls files cannot be told from empty ones – if in doubt, save the file as .xlsx",
                 de="Fehlerzellen (#DIV/0! …) sind in .xls-Dateien nicht von leeren zu unterscheiden – hinter leeren Zellen können "
                    "fehlende Zahlen stecken",
                 en="error cells (#DIV/0! …) of .xls files cannot be told from empty ones – numbers may be missing behind empty cells")
MAX_UNPACKED = 300 * 1024 * 1024  # unpacked size of an xlsx/ods; a sheet with 2 million cells needs about 150 MB


class Swallowed(str):
    """Cell of a CSV file whose quote was closed too late, so that it probably holds the rows after it; table.py reports it."""


class CsvRows(list):
    """Rows of a CSV file without the blank ones, and their numbers in the file as Excel counts them (with the blank ones)."""

    def __init__(self) -> None:
        super().__init__()
        self.numbers: list[int] = []


def row_numbers(rows: list[list]) -> Sequence[int]:
    """The number of each row in its file, 1-based."""
    return rows.numbers if isinstance(rows, CsvRows) else range(1, len(rows) + 1)


def limits() -> extent.Limits:
    return extent.Limits(MAX_CELLS, MAX_COLUMNS, MAX_TOTAL_CELLS, MAX_TOTAL_TEXT, MAX_UNPACKED)


def read(path: Path) -> dict[str, list[list]]:
    """Sheet name → rows; a CSV file has one sheet named after the file."""
    try:
        if path.suffix.lower() == ".csv":
            sheets = {path.stem: _csv(path)}
        else:
            size = extent.Size(path, limits())
            sheets = {}
            with extent.checked(path, limits()) as (copy, found), CalamineWorkbook.from_path(str(copy)) as wb:
                found = found or {}
                for name in wb.sheet_names:
                    known = name if name in found else re.sub(r"\r\n|[\t\r\n]", " ", name)  # as XML parsers read an attribute
                    if found and known not in found:
                        raise ToolError(f"File not readable: {path.name} – the name of a sheet contains special characters")
                    sheet = wb.get_sheet_by_name(name)
                    size.sheet()
                    if sheet.end:  # last cell, counted from 0; None: empty
                        size.reach(sheet.end[0] + 1, sheet.end[1] + 1)
                    rows = sheets[name] = sheet.to_python(skip_empty_area=False)
                    for row, column in (divmod(cell, extent.ROW) for cell in found.get(known, ())):
                        missing = column > extent.NO_RESULT
                        _put(rows, row, column - extent.NO_RESULT * missing, NO_RESULT if missing else ERROR)
    except PasswordError as e:
        raise ToolError(f"File is password-protected: {path.name}") from e
    except (CalamineError, XmlError, ZipError, OSError, csv.Error) as e:
        if by_computer(e):
            raise
        raise ToolError(f"File not readable: {path.name} ({e})") from e
    for rows in sheets.values():
        rows[:] = [[_cell(v) for v in row] for row in rows]
    return sheets


def _put(rows: list[list], row: int, column: int, value: str) -> None:
    """Sets a cell (1-based), also beyond the last one with a value, where calamine stops."""
    rows += ([] for _ in range(row - len(rows)))
    cells = rows[row - 1]
    cells += [None] * (column - len(cells))
    cells[column - 1] = value


def _cell(v):
    """Empty text → None, other text at most MAX_TEXT characters."""
    if isinstance(v, str):
        return type(v)(v[:MAX_TEXT]) or None
    return v


def _decode(raw: bytes, name: str) -> str:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    if b"\x00" in raw:  # cp1252 would read UTF-16 without BOM as garbage, without an error
        raise ToolError(f"File not readable: {name} contains null bytes (UTF-16 without BOM?) – save it as UTF-8")
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")  # never fails: every byte is a character


def _delimiter(text: str) -> str:
    """The delimiter with the longest run of split lines – for the comma of equal width, so that neither title lines
    nor decimal commas win; lines split by ; may leave out empty cells at the end. On a tie ; before comma; a single
    column gets ;. Not csv.Sniffer: it fails on title lines and Windows line ends."""
    def score(delimiter: str) -> int:
        rows = list(csv.reader(io.StringIO(text[:SAMPLE], newline=""), delimiter=delimiter))
        rows = [r for r in (rows if len(text) <= SAMPLE else rows[:-1]) if any(r)]  # the last line may be cut off
        width = len if delimiter == "," else lambda row: min(len(row), 2)
        run = max((list(g) for w, g in groupby(rows, width) if w > 1), key=len, default=[])
        if run and delimiter == "," and len(rows[0]) == 1 and all(_ONE_VALUE.fullmatch(",".join(r)) for r in run):
            return 0
        return len(run)
    return max(";\t|,", key=score)


def _csv(path: Path) -> CsvRows:
    text = _decode(path.read_bytes(), path.name)
    rows, cells, delimiter = CsvRows(), 0, _delimiter(text)
    lines: list[str] = []  # of the current row
    end = "end"  # a line of its own after the text – unless an open quote takes it in

    def kept(line: str) -> str:
        lines.append(line)
        return line
    reader = csv.reader(map(kept, chain(io.StringIO(text, newline=""), [end])), delimiter=delimiter)
    for number, row in enumerate(reader, 1):
        if lines[0] is end:
            return rows
        first = reader.line_num - len(lines) + 1
        if len(lines) > 1:
            row = _swallowed(row, lines, delimiter)
        lines.clear()
        if not any(row):  # otherwise every blank line would take a list – 50 MB of them over 4 GB
            continue
        rows.append(row)
        rows.numbers.append(number)
        cells += len(row)
        if len(row) > MAX_COLUMNS or cells > MAX_CELLS:
            extent.check_size(path, len(rows), max(len(row), cells // len(rows)), MAX_CELLS, MAX_COLUMNS)
    raise ToolError(f"File not readable: {path.name} – a quote (\") opened in the row at line {first} is never closed, all rows "
                    "after it would be lost; correct it in the source")


def _swallowed(row: list[str], lines: list[str], delimiter: str) -> list[str]:
    """Marks the cells over several lines that probably hold whole rows: with delimiters and text after a closing quote,
    or with exactly the delimiters of the rows in it and numbers in the same columns – unlike an address with commas."""
    try:
        broken = not list(csv.reader(lines, delimiter=delimiter, strict=True))
    except csv.Error:
        broken = True

    def number(text: str) -> bool:
        """Also a date or an amount with a symbol."""
        return not _LETTER.search(text) and bool(_DIGIT.search(text))
    numbers = [number(v) for v in row]

    def holds_rows(j: int, first: str, *others: str) -> bool:
        fields = [*enumerate(first.split(delimiter), j), *(f for line in others for f in enumerate(line.split(delimiter)))]
        if others[-1].count(delimiter) != j or len(fields) != len(others) * len(row) + 1:
            return False
        pairs = [(number(text), numbers[c]) for c, text in fields if c != j and c < len(row)]
        return (True, True) in pairs and all(a == b for a, b in pairs)
    return [Swallowed(v) if delimiter in v and len(parts := _LINE_END.split(v)) > 1 and (broken or holds_rows(j, *parts)) else v
            for j, v in enumerate(row)]
