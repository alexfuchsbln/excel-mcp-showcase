"""How large will a sheet be? Determined before calamine opens the file – calamine allocates the whole area up to the
last cell, so a single cell far down and to the right in a 1.5 KB file took over 3 GB.

The file's XML is read as a stream: xlsx/xlsm via the addresses on rows and cells (r="B7", otherwise sequential as
in calamine), ods via repeated rows and cells – there only filled ones count, because empty repetitions up to the
edge are in every file. Before that: the unpacked size of all parts (zip bomb). xls is limited by its format to
65,536 × 256 cells; reader.py checks CSV while reading.
"""
from __future__ import annotations

import re
import zipfile
from collections.abc import Iterator
from pathlib import Path

from .util import ToolError

_XLSX = re.compile(rb"<(?:\w+:)?(row|c)\b([^>]*)>")
_ADDRESS = re.compile(rb'\br="([A-Z]*)(\d+)"')
_ODS = re.compile(rb"<(/?)table:(table-row|table-cell|covered-table-cell|table)\b([^>]*?)(/?)>")
_REPEATED = re.compile(rb'number-(?:rows|columns)-repeated="(\d+)"')


def check(path: Path, max_cells: int, max_columns: int, max_unpacked: int) -> None:
    """Rejects an xlsx/xlsm/ods file whose sheets would have more cells or columns than allowed."""
    suffix = path.suffix.lower()
    if suffix not in (".xlsx", ".xlsm", ".ods"):
        return
    ods = suffix == ".ods"
    try:
        with zipfile.ZipFile(path) as z:
            if sum(i.file_size for i in z.infolist()) > max_unpacked:
                raise ToolError(f"File larger than {max_unpacked // 1024 // 1024} MB unpacked: {path.name}")
            parts = ["content.xml"] if ods else [n for n in z.namelist() if n.startswith("xl/worksheets/") and n.endswith(".xml")]
            for part in parts:
                for rows, columns in (_ods if ods else _xlsx)(z, part):
                    check_size(path, rows, columns, max_cells, max_columns)
    except (zipfile.BadZipFile, KeyError, OSError):
        return  # calamine reports broken files right away with a clear message


def check_size(path: Path, rows: int, columns: int, max_cells: int, max_columns: int) -> None:
    """Rejects a sheet with more columns or cells than allowed (also used by reader.py while reading)."""
    if columns > max_columns or rows * columns > max_cells:
        raise ToolError(f"Sheet too large in {path.name}: {rows} rows × {columns} columns "
                        f"(at most {max_columns} columns and {max_cells:,} cells)")


def tags(z: zipfile.ZipFile, part: str, pattern: re.Pattern) -> Iterator[tuple]:
    """Matches of pattern in a zip part, read in chunks – the sheet never sits in memory as a whole."""
    rest = b""
    with z.open(part) as f:
        while chunk := f.read(1 << 20):
            data = rest + chunk
            cut = data.rfind(b">") + 1  # only complete tags; the rest goes in front of the next chunk
            yield from (m.groups() for m in pattern.finditer(data, 0, cut))
            rest = data[cut:]


def _column(letters: bytes) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ch - 64
    return n


def _xlsx(z: zipfile.ZipFile, part: str) -> Iterator[tuple[int, int]]:
    """One sheet → (rows, columns) up to the last cell; reported continuously so it is rejected early."""
    row = col = rows = columns = 0
    for kind, attrs in tags(z, part, _XLSX):
        address = _ADDRESS.search(attrs)
        if kind == b"row":
            row, col = int(address.group(2)) if address else row + 1, 0
        else:
            col = _column(address.group(1)) if address and address.group(1) else col + 1
            rows, columns = max(rows, row), max(columns, col)
            yield rows, columns


def _ods(z: zipfile.ZipFile, part: str) -> Iterator[tuple[int, int]]:
    """Per table → (rows up to the last filled one, columns up to the last filled cell)."""
    height = columns = repeat = width = filled_width = 0
    for closing, kind, attrs, empty in tags(z, part, _ODS):
        times = int(m.group(1)) if (m := _REPEATED.search(attrs)) else 1
        if kind == b"table" and not closing:
            height = columns = 0
        elif kind == b"table-row" and not closing:
            repeat, width, filled_width = times, 0, 0
            if empty:  # row without cells
                height += repeat
        elif kind == b"table-row":  # end of row: filled rows count with their repetition
            height += repeat
            if filled_width:
                columns = max(columns, filled_width)
                yield height, columns
        elif not closing:  # cell
            width += times
            if not empty:  # with content (open tag)
                filled_width = width
