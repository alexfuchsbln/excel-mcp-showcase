"""How large will a sheet be? Determined before calamine opens the file – calamine allocates the whole area up to the
last cell, so a single cell far down and to the right in a 1.5 KB file took over 3 GB.

The file's XML is read as a stream: xlsx/xlsm via the addresses on rows and cells (r="B7", otherwise sequential as
in calamine), ods via repeated rows and cells – there only filled ones count, because empty repetitions up to the
edge are in every file. Before that: the unpacked size of all parts (zip bomb). xls is limited by its format to
65,536 × 256 cells; reader.py checks CSV while reading.
"""
from __future__ import annotations

import html
import posixpath
import re
import zipfile
from array import array
from collections.abc import Iterator
from pathlib import Path

from .util import ToolError

_XLSX = re.compile(rb"<(?:\w+:)?(row|c)\b([^>]*)>")
_ADDRESS = re.compile(rb'\br="([A-Z]*)(\d+)"')
_ERROR = re.compile(rb"\st=[\"']e[\"']")
_TAG = re.compile(rb"<(?:\w+:)?(sheet|Relationship)\b([^<>]*)>")
_ATTRIBUTE = re.compile(r"(?<![\w:])([\w:]+)=(?:\"([^\"]*)\"|'([^']*)')")
ROW = 1 << 15  # error cells as row * ROW + column: a file can hold 20 million of them
_ODS = re.compile(rb"<(/?)table:(table-row|table-cell|covered-table-cell|table)\b([^>]*?)(/?)>")
_REPEATED = re.compile(rb'number-(?:rows|columns)-repeated="(\d+)"')


def check(path: Path, max_cells: int, max_columns: int, max_unpacked: int) -> dict[str, array]:
    """Rejects an xlsx/xlsm/ods file whose sheets would have more cells or columns than allowed. Returns the error cells
    (#DIV/0! …) of xlsx/xlsm found on the way: part → row * ROW + column, 1-based – calamine delivers them as empty."""
    errors: dict[str, array] = {}
    suffix = path.suffix.lower()
    if suffix not in (".xlsx", ".xlsm", ".ods"):
        return errors
    ods = suffix == ".ods"
    try:
        with zipfile.ZipFile(path) as z:
            if sum(i.file_size for i in z.infolist()) > max_unpacked:
                raise ToolError(f"File larger than {max_unpacked // 1024 // 1024} MB unpacked: {path.name}")
            parts = ["content.xml"] if ods else [n for n in z.namelist() if n.startswith("xl/worksheets/") and n.endswith(".xml")]
            for part in parts:
                for rows, columns, error in (_ods if ods else _xlsx)(z, part):
                    check_size(path, rows, columns, max_cells, max_columns)
                    if error:
                        errors.setdefault(part, array("Q")).append(error)
    except (zipfile.BadZipFile, KeyError, OSError):
        pass  # calamine reports broken files right away with a clear message
    return errors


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


def cells(z: zipfile.ZipFile, part: str) -> Iterator[tuple[int, int, bytes]]:
    """(row, column, attributes) of every cell of an xlsx/xlsm sheet, 1-based."""
    row = col = 0
    for kind, attrs in tags(z, part, _XLSX):
        address = _ADDRESS.search(attrs)
        if kind == b"row":
            row, col = int(address.group(2)) if address else row + 1, 0
        else:
            col = _column(address.group(1)) if address and address.group(1) else col + 1
            yield row, col, attrs


def _xlsx(z: zipfile.ZipFile, part: str) -> Iterator[tuple[int, int, int]]:
    """One sheet → (rows, columns) up to the last cell, plus the cell if it holds an error (otherwise 0); reported
    continuously so it is rejected early."""
    rows = columns = 0
    for row, col, attrs in cells(z, part):
        rows, columns = max(rows, row), max(columns, col)
        yield rows, columns, row * ROW + col if _ERROR.search(attrs) else 0


def parts(z: zipfile.ZipFile) -> dict[str, str]:
    """Sheet name → its part in an xlsx/xlsm file; the order in the workbook says nothing about the part numbers."""
    names = {n.lower(): n for n in z.namelist()}  # calamine ignores case as well

    def attributes(part: str) -> list[dict[str, str]]:
        return [{k: html.unescape(a or b) for k, a, b in _ATTRIBUTE.findall(found.decode("utf-8", "replace"))}
                for _, found in tags(z, names[part], _TAG)] if part in names else []
    targets = {r.get("Id"): posixpath.normpath(posixpath.join("/xl", r.get("Target", "")))[1:]
               for r in attributes("xl/_rels/workbook.xml.rels")}
    found = {s.get("name"): targets.get(next((v for k, v in s.items() if k.endswith(":id")), None), "")
             for s in attributes("xl/workbook.xml")}
    return {sheet: names.get(part.lower(), part) for sheet, part in found.items()}


def _ods(z: zipfile.ZipFile, part: str) -> Iterator[tuple[int, int, int]]:
    """Per table → (rows up to the last filled one, columns up to the last filled cell, 0: errors arrive as text)."""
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
                yield height, columns, 0
        elif not closing:  # cell
            width += times
            if not empty:  # with content (open tag)
                filled_width = width
