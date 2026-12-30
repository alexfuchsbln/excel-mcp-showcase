"""Currencies and percent signs in the cell formats of an Excel file – calamine only delivers values, so $1,250.50 arrives
as 1250.5 and 50 % as 0.5.

Only xlsx/xlsm: the number formats are in xl/styles.xml, every cell names its style. Read as a stream (extent.elements).
"""
from __future__ import annotations

import re
from pathlib import Path

from . import extent
from .money import in_format

_LITERAL = re.compile(r'"[^"]*"|[\\_*].')  # text or space in a format code: 0.0"%" shows 0.5 as 0.5 %, 0.0% as 50 %
PERCENT = "%"
UNNAMED = "currency of the computer"  # an amount, but the file does not say in which currency
# Formats that a file may name by number only
_BUILT_IN = {**dict.fromkeys(("9", "10"), {PERCENT}), **dict.fromkeys(("5", "6", "7", "8", "42", "44"), {UNNAMED})}


def currencies(path: Path) -> dict[str, dict[int, dict[str, int]]] | None:
    """Sheet → column (0-based) → currency mark (money.py), UNNAMED or PERCENT of its cells with content → last row (1-based) that has it.
    None if the file type does not tell (xls, ods). CSV has no formats."""
    if path.suffix.lower() in (".xls", ".ods"):
        return None
    if path.suffix.lower() == ".csv":
        return {}
    try:
        with extent.Package(path) as z:
            book = extent.workbook(z)
            styles = _styles(z, book.styles) if book.styles else {}
            return {name: _columns(z, sheet.part, styles) for name, sheet in book.sheets.items()} if styles else {}  # most files have none
    except extent.UNREADABLE:
        return {}


def _columns(z: extent.Package, part: str, styles: dict[str, set[str]]) -> dict[int, dict[str, int]]:
    found: dict[int, dict[str, int]] = {}
    for cell in extent.cells(z, part):
        if cell.filled:
            for mark in styles.get(cell.attributes.get("s"), ()):
                found.setdefault(cell.column - 1, {})[mark] = cell.row
    return found


def _styles(z: extent.Package, part: str) -> dict[str, set[str]]:
    """Cell style (position in cellXfs) → its currencies, UNNAMED and PERCENT; only styles with one of them."""
    codes: dict[str | None, set[str]] = dict(_BUILT_IN)
    styles: dict[str, set[str]] = {}
    position = None  # within cellXfs
    for tag, attributes, _ in extent.elements(z, part):
        kind = extent.local(tag)
        if kind == "cellXfs":
            position = None if attributes is None else 0
        elif attributes is None:
            continue
        elif kind == "numFmt":
            text = attributes.get("formatCode", "")
            codes[attributes.get("numFmtId")] = in_format(text) | ({PERCENT} if PERCENT in _LITERAL.sub("", text) else set())
        elif kind == "xf" and position is not None:
            if marks := codes.get(attributes.get("numFmtId")):
                styles[str(position)] = marks
            position += 1
    return styles
