"""File → raw rows per sheet. Empty cells are None.

Excel formats (xlsx, xlsm, xls, ods) via calamine: stored values only – macros and formulas never run.
CSV: encoding UTF-8, UTF-16 (with BOM), Windows-1252 or Latin-1; the delimiter is detected.
Limits against crafted files: at most MAX_CELLS cells and MAX_COLUMNS columns per sheet, at most MAX_UNPACKED
unpacked – checked before calamine opens the file (extent.py); cell text at most MAX_TEXT characters, as in Excel.
"""
from __future__ import annotations

import csv
import io
import re
import zipfile
from itertools import groupby
from pathlib import Path

from python_calamine import CalamineError, CalamineWorkbook, PasswordError, XmlError, ZipError

from . import extent
from .doubts import Doubt
from .util import MAX_TEXT, ToolError

MAX_CELLS = 2_000_000
MAX_COLUMNS = 1000
SAMPLE = 64 * 1024  # characters of a CSV file that decide its delimiter
_ONE_VALUE = re.compile(r"[^,]+, [^,]+|-?[\d.]+,\d+\D*")  # "Meier, Hans" or "1,50 EUR" in a file with a single column
ERROR = "#ERROR!"  # an error cell of an xlsx/xlsm file, whichever error it is; table.py reports it
XLS_NOTE = Doubt("error cells (#DIV/0! …) of .xls files cannot be told from empty ones – if in doubt, save the file as .xlsx",
                 de="Fehlerzellen (#DIV/0! …) sind in .xls-Dateien nicht von leeren zu unterscheiden – hinter leeren Zellen können "
                    "fehlende Zahlen stecken",
                 en="error cells (#DIV/0! …) of .xls files cannot be told from empty ones – numbers may be missing behind empty cells")
MAX_UNPACKED = 300 * 1024 * 1024  # unpacked size of an xlsx/ods; a sheet with 2 million cells needs about 150 MB


def read(path: Path) -> dict[str, list[list]]:
    """Sheet name → rows; a CSV file has one sheet named after the file."""
    try:
        if path.suffix.lower() == ".csv":
            sheets = {path.stem: _csv(path)}
        else:
            errors = extent.check(path, MAX_CELLS, MAX_COLUMNS, MAX_UNPACKED)
            if errors:
                with zipfile.ZipFile(path) as z:
                    parts = extent.parts(z)
            wb = CalamineWorkbook.from_path(str(path))
            sheets = {}
            for name in wb.sheet_names:
                sheet = wb.get_sheet_by_name(name)
                extent.check_size(path, sheet.height, sheet.width, MAX_CELLS, MAX_COLUMNS)
                rows = sheets[name] = sheet.to_python(skip_empty_area=False)
                for row, column in (divmod(e, extent.ROW) for e in (errors and errors.get(parts.get(name), ()))):
                    if row <= len(rows) and column <= len(rows[row - 1]):
                        rows[row - 1][column - 1] = ERROR
    except PasswordError as e:
        raise ToolError(f"File is password-protected: {path.name}") from e
    except (CalamineError, XmlError, ZipError, OSError, csv.Error) as e:
        raise ToolError(f"File not readable: {path.name} ({e})") from e
    return {name: [[_cell(v) for v in row] for row in rows] for name, rows in sheets.items()}


def _cell(v):
    """Empty text → None, other text at most MAX_TEXT characters."""
    if isinstance(v, str):
        return v[:MAX_TEXT] or None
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


def _csv(path: Path) -> list[list]:
    text = _decode(path.read_bytes(), path.name)
    rows, cells = [], 0
    for row in csv.reader(io.StringIO(text, newline=""), delimiter=_delimiter(text)):
        if not any(row):  # otherwise every blank line would take a list – 50 MB of them over 4 GB
            continue
        rows.append(row)
        cells += len(row)
        if len(row) > MAX_COLUMNS or cells > MAX_CELLS:
            extent.check_size(path, len(rows), max(len(row), cells // len(rows)), MAX_CELLS, MAX_COLUMNS)
    return rows
