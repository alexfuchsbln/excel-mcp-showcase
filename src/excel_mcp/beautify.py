"""Style an existing file: generate a report description without report sheets from a source – one dataset per
visible sheet, with the source's sheet name and column headers and a total row.

It is built like any report (report.build): the source is only read (values only, never its formulas), formulas only
from formulas.py, checked against SQL, description alongside – so preview, check, PDF and rebuild via CLI work too.
What would be lost or become visible in the process (hidden rows, charts …) is reported in the notes.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

import yaml
from python_calamine import CalamineError, CalamineWorkbook, PasswordError, SheetVisibleEnum, XmlError, ZipError

from . import formats, money, reader, table
from .catalog import Catalog
from .clean import Locale, marks_of
from .formulas import quote
from .money import Currency
from .spec import MAX_ITEMS, MAX_TEXT, SHEET_FORBIDDEN
from .util import ToolError, named_currency, numbered

_HIDDEN = re.compile(rb"<(?:\w+:)?(?:row|col)\b[^<>]*\bhidden=\"(?:1|true)\"")
_EXTRAS = {"xl/charts/": "Charts", "xl/media/": "Images", "xl/pivotTables/": "Pivot tables",
           "xl/comments": "Comments"}


def describe(path: Path, theme: str, locale: Locale | None = None, currency: Currency | None = None) -> tuple[str, list[str]]:
    """Report description (YAML text) for the source path (checked via access.source) and notes.
    locale: of the source; the styled file gets the same language. currency: without it the one of the source, if there
    is exactly one in its cell formats and texts."""
    catalog = Catalog()  # only for the SQL names, as report.build assigns them when loading
    sheets = reader.read(path)  # first: the size limits apply before anything else opens the file
    hidden, notes = _hidden_sheets(path), _lost(path)
    sources, datasets, sheet_names, currencies = {}, {}, set(), set()
    cell_formats = formats.currencies(path) or {}
    for sheet, rows in sheets.items():
        if sheet in hidden:
            notes.append(f"Sheet '{sheet}' is hidden – not carried over")
            continue
        if len(datasets) == MAX_ITEMS:
            notes.append(f"more than {MAX_ITEMS} sheets – sheet '{sheet}' and all after it not carried over")
            break
        try:
            df, header_row, log = table.build(rows, None, locale, cell_formats.get(sheet))  # log starts with the header row
        except ToolError as e:
            notes.append(f"Sheet '{sheet}' skipped: {e}")
            continue
        notes.append(f"Sheet '{sheet}': " + "; ".join(log))
        currencies |= {mark for c in df.columns if not named_currency(c) for mark in marks_of(c, log)}
        taken = {*datasets, *sources}
        name = numbered(catalog.sql_name(sheet)[:18], lambda n, taken=taken: n in taken or f"{n}_q" in taken, "_")  # ≤ 24 chars
        columns = catalog.sql_columns(df.columns)  # SQL name → header in the source
        sources[f"{name}_q"] = {"path": str(path), "sheet": sheet, "header_row": header_row,
                                **({"locale": locale} if locale else {})}
        datasets[name] = {
            "sql": f"SELECT {', '.join(f'{quote(c)} AS {quote(h)}' for c, h in columns.items())} FROM {name}_q",
            "sheet": _sheet_title(sheet, sheet_names),
            "total": True,
        }
        sheet_names.add(datasets[name]["sheet"].casefold())
    if not datasets:
        raise ToolError(f"'{path.name}': no visible sheet with data found")
    currencies = money.merged(currencies)
    if not currency and len(currencies) == 1:
        mark = currencies.pop()
        currency = "USD" if mark == "$" else mark if mark in money.DECIMALS else None  # kr, ¥, Rs: report.build asks
        if currency and currency != "EUR":
            notes.append(f"amounts are shown in {currency}, as in the source"
                         + (" (which only says $ – for another dollar set currency)" if mark == "$" else ""))
    spec = {"title": path.stem, "theme": theme, "locale": "en" if locale in ("en-GB", "en-US") else "de",
            **({"currency": currency} if currency else {}), "sources": sources, "datasets": datasets}
    text = yaml.safe_dump(spec, allow_unicode=True, sort_keys=False, width=1000)
    if len(text) > MAX_TEXT:
        raise ToolError(f"'{path.name}': too many or too long column headers – the description would have {len(text)} "
                        f"characters (at most {MAX_TEXT}); split the source first")
    return text, notes


def _sheet_title(sheet: str, taken: set[str]) -> str:
    """Sheet name of the source, valid for Excel (CSV: file name) and unique ignoring case."""
    base = SHEET_FORBIDDEN.sub("_", sheet)[:31].strip("'") or "Tabelle"
    return numbered(base, lambda n: n.casefold() in taken, stem=base[:27].strip("'"))  # shortened only together with the counter


def _hidden_sheets(path: Path) -> set[str]:
    if path.suffix.lower() == ".csv":
        return set()
    try:
        meta = CalamineWorkbook.from_path(str(path)).sheets_metadata
    except (CalamineError, PasswordError, XmlError, ZipError, OSError):  # reader.read reports this clearly right away
        return set()
    return {m.name for m in meta if m.visible != SheetVisibleEnum.Visible}


def _lost(path: Path) -> list[str]:
    """Notes on content of the source (xlsx/xlsm only) that is not carried over or would become visible."""
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return []
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            notes = [f"{what} in the source are not carried over" for prefix, what in _EXTRAS.items()
                     if any(n.startswith(prefix) for n in names)]
            if any(_contains_hidden(z, n) for n in names if n.startswith("xl/worksheets/") and n.endswith(".xml")):
                notes.append("the source has hidden rows or columns – they are visible in the styled file; "
                             "check before passing it on or leave them out in the description's SQL")
            return notes
    except (OSError, zipfile.BadZipFile, KeyError):
        return []


def _contains_hidden(z: zipfile.ZipFile, name: str) -> bool:
    """Looks for hidden="1" on rows and columns – in chunks, so a large sheet never sits in memory as a whole."""
    tail = b""
    with z.open(name) as f:
        while chunk := f.read(1 << 20):
            if _HIDDEN.search(tail + chunk):
                return True
            tail = chunk[-512:]
    return False
