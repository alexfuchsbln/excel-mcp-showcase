"""Currencies in the cell formats of an Excel file – calamine only delivers values, so $1,250.50 arrives as 1250.5.

Only xlsx/xlsm: the number formats are in xl/styles.xml, every cell names its style. Read as a stream (extent.tags).
"""
from __future__ import annotations

import html
import re
import zipfile
from pathlib import Path

from .extent import tags
from .kinds import SYMBOLS, Currency

_STYLES = re.compile(rb"<(/?)(?:\w+:)?(numFmt|cellXfs|xf)\b([^<>]*)>")
_NUMBER = re.compile(rb'\bnumFmtId="(\d+)"')
_CODE = re.compile(rb'\bformatCode="([^"]*)"')
_CELL = re.compile(rb'<(?:\w+:)?c\b[^<>]*\bs="(\d+)"[^<>]*(?<!/)>')  # with content: not <c … />
_BRACKET = re.compile(r"\[\$([^\]-]*)[^\]]*\]")  # [$€-407] → €, but [$-409] is only the language of a date


def currencies(path: Path) -> set[Currency] | None:
    """Currencies in which cells with content are formatted, over all sheets; None if the file type does not tell
    (xls, ods). CSV has no formats."""
    if path.suffix.lower() in (".xls", ".ods"):
        return None
    if path.suffix.lower() == ".csv":
        return set()
    try:
        with zipfile.ZipFile(path) as z:
            styles = _styles(z)
            used = set()
            for part in z.namelist():
                if part.startswith("xl/worksheets/") and part.endswith(".xml"):
                    for (style,) in tags(z, part, _CELL):
                        if style in styles:
                            used |= styles.pop(style)
                        if not styles:  # all seen; most files have none at all
                            return used
            return used
    except (zipfile.BadZipFile, KeyError, OSError):
        return set()


def _styles(z: zipfile.ZipFile) -> dict[bytes, set[Currency]]:
    """Cell style (position in cellXfs) → its currencies; only styles with a currency."""
    codes: dict[bytes, set[Currency]] = {}
    styles: dict[bytes, set[Currency]] = {}
    position = None  # within cellXfs
    for closing, kind, attributes in tags(z, "xl/styles.xml", _STYLES):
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


def in_format(code: str) -> set[Currency]:
    """'"$"#,##0.00' and '[$$-409]#,##0.00' → USD; CA$ and A$ are other currencies."""
    code = _BRACKET.sub(r"\1", code)
    return {name for name, symbol in SYMBOLS.items()
            if re.search(rf"(?<![A-Za-z])(US)?{re.escape(symbol)}|\b{name}\b", code)}
