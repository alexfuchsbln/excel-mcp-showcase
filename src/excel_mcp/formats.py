"""Currencies in the cell formats of an Excel file – calamine only delivers values, so $1,250.50 arrives as 1250.5.

Only xlsx/xlsm: the number formats are in xl/styles.xml, every cell names its style. Read as a stream (extent.tags).
"""
from __future__ import annotations

import html
import re
import zipfile
from pathlib import Path

from . import extent
from .money import in_format

_STYLES = re.compile(rb"<(/?)(?:\w+:)?(numFmt|cellXfs|xf)\b([^<>]*)>")
_NUMBER = re.compile(rb'\bnumFmtId="(\d+)"')
_CODE = re.compile(rb'\bformatCode="([^"]*)"')
_STYLE = re.compile(rb'\bs="(\d+)"')


def currencies(path: Path) -> dict[str, dict[int, dict[str, int]]] | None:
    """Sheet → column (0-based) → currency mark (money.py) of its cells with content → last row (1-based) that has it.
    None if the file type does not tell (xls, ods). CSV has no formats."""
    if path.suffix.lower() in (".xls", ".ods"):
        return None
    if path.suffix.lower() == ".csv":
        return {}
    try:
        with zipfile.ZipFile(path) as z:
            styles = _styles(z)
            return {sheet: _columns(z, part, styles) for sheet, part in extent.parts(z).items()
                    if part.startswith("xl/worksheets/")} if styles else {}  # most files have none at all
    except (zipfile.BadZipFile, KeyError, OSError):
        return {}


def _columns(z: zipfile.ZipFile, part: str, styles: dict[bytes, set[str]]) -> dict[int, dict[str, int]]:
    found: dict[int, dict[str, int]] = {}
    for row, col, attributes in extent.cells(z, part):
        style = _STYLE.search(attributes)
        if style and style[1] in styles and not attributes.endswith(b"/"):  # with content: not <c … />
            for mark in styles[style[1]]:
                found.setdefault(col - 1, {})[mark] = row
    return found


def _styles(z: zipfile.ZipFile) -> dict[bytes, set[str]]:
    """Cell style (position in cellXfs) → its currencies; only styles with a currency."""
    codes: dict[bytes, set[str]] = {}
    styles: dict[bytes, set[str]] = {}
    position = None  # within cellXfs
    for closing, kind, attributes in extent.tags(z, "xl/styles.xml", _STYLES):
        number = _NUMBER.search(attributes)
        if kind == b"cellXfs":
            position = None if closing else 0
        elif kind == b"numFmt" and number and (code := _CODE.search(attributes)):
            codes[number[1]] = in_format(html.unescape(code[1].decode("utf-8", "replace")))
        elif kind == b"xf" and not closing and position is not None:
            if number and codes.get(number[1]):
                styles[str(position).encode()] = codes[number[1]]
            position += 1
    return styles
