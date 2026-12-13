"""Raw rows of a sheet → cleaned table: find the header row, remove total rows, empty error cells, clean values."""
from __future__ import annotations

import re

import pandas as pd

from . import money
from .clean import Locale, clean_dataframe, in_cell_format
from .doubts import Doubt
from .util import ToolError, detect_header_row, unique_headers

# First non-empty cell of a total row: "Summe", "Summe Nord", "Zwischensumme Vertrieb", "Gesamt", "Total:", "Sub-total" –
# but not "Gesamtumsatz" or a category "Ergebnis". "North Total" may be one, "Total Energies" not: kept and reported
TOTAL = re.compile(r"((zwischen)?summe( .*)?|gesamt|gesamtsumme|gesamtergebnis|(grand |sub[- ]?)?totals?) ?:?", re.I)
MAYBE_TOTAL = re.compile(r"(total|gesamt) .*|.* (total|gesamt|ergebnis)", re.I)
MAYBE_NAME = re.compile(r"summe (.*[^: ]) ?:?", re.I)  # the company "Summe Consulting GmbH", but "Summe Nord" below rows with "Nord"
ERROR = re.compile(r"#(ERROR!|DIV/0!|N/A|NV|VALUE!|WERT!|REF!|BEZUG!|NAME\?|NUM!|ZAHL!|NULL!|SPILL!|ÜBERLAUF!|CALC!|KALK!)")


def _first(row: list) -> str:
    """First non-empty cell, if it is text – with single spaces (the patterns take ages on thousands of them)."""
    first = next((v for v in row if v is not None), None)
    return " ".join(first.split()) if isinstance(first, str) else ""


def _first_ten(items: list, separator: str = ", ") -> str:
    return separator.join(map(str, items[:10])) + (" …" if len(items) > 10 else "")


def _error_cells(errors: dict[int, list[int]], headers: list[str], removed: set[int], example: str) -> Doubt | None:
    """Error cells (column → rows) outside of the removed rows, with their places: 'Umsatz': row 3, 7; 'Menge': row 4."""
    kept = {headers[c]: left for c, rows in sorted(errors.items()) if (left := [r for r in rows if r not in removed])}
    if not kept:
        return None
    count = sum(map(len, kept.values()))

    def places(row: str) -> str:
        return _first_ten([f"'{header}': {row} {_first_ten(rows)}" for header, rows in kept.items()], "; ")
    return Doubt(
        f"{count} error cells (like {example}) read as empty ({places('row')}) – sums and averages leave them out",
        de=f"Fehlerzellen wie {example} als leer gelesen: {count} ({places('Zeile')}) – in Summen und Durchschnitten fehlen sie",
        en=f"error cells like {example} read as empty: {count} ({places('row')}) – sums and averages leave them out")


def _maybe_names(names: dict[int, str], data: list[list]) -> Doubt | None:
    """Removed total rows (row → what follows "Summe") whose name does not appear in the rows, as that of a subtotal does."""
    known = {" ".join(v.split()).casefold() for row in data for v in row if isinstance(v, str)} if names else set()
    unknown = {n: name[:60] for n, name in names.items() if name.casefold() not in known}
    if not unknown:
        return None

    def listed(row: str) -> str:
        return _first_ten([f"'Summe {name}' ({row} {n})" for n, name in unknown.items()])
    return Doubt(
        f"removed as totals, but may be names: {listed('row')} – if one is a name, its numbers are missing: it has to be "
        "renamed in the source",
        de=f"als Summenzeilen weggelassen, können aber Namen sein: {listed('Zeile')} – dann fehlen ihre Zahlen",
        en=f"left out as total rows, but may be names: {listed('row')} – if so, their numbers are missing")


def build(rows: list[list], header_row: int | None = None, locale: Locale | None = None,
          currencies: dict[int, dict[str, int]] | None = None) -> tuple[pd.DataFrame, int, list[str]]:
    """(cleaned table, header row 1-based, log). header_row overrides the detection, locale: see clean_dataframe,
    currencies: those in the cell formats of the sheet (formats.py)."""
    errors: dict[int, list[int]] = {}  # column → rows
    example, rows = "", list(rows)
    for i, row in enumerate(rows):
        if found := [j for j, v in enumerate(row) if isinstance(v, str) and v.startswith("#") and ERROR.fullmatch(v)]:
            example = example or next((row[j] for j in found if row[j] != "#ERROR!"), "")
            rows[i] = [None if j in found else v for j, v in enumerate(row)]
            for j in found:
                errors.setdefault(j, []).append(i + 1)
    if not any(v is not None for row in rows for v in row):
        raise ToolError("Sheet is empty")
    header_row = header_row or detect_header_row(rows)
    if not 1 <= header_row <= len(rows):
        raise ToolError(f"Header row {header_row} does not exist (sheet has {len(rows)} rows)")
    width = max(len(row) for row in rows)
    rows = [list(row) + [None] * (width - len(row)) for row in rows]
    data, totals, names, maybe = [], [], {}, []
    for number, row in enumerate(rows[header_row:], header_row + 1):
        first = _first(row)
        if TOTAL.fullmatch(first):
            totals.append(number)
            if name := MAYBE_NAME.fullmatch(first):
                names[number] = name[1]
            continue
        data.append(row)
        if MAYBE_TOTAL.fullmatch(first):
            maybe.append(number)
    empty = "Column" if locale in ("en-GB", "en-US") else "Spalte"
    headers = unique_headers(rows[header_row - 1], empty)
    df, log = clean_dataframe(pd.DataFrame(data, columns=headers), locale)
    if df.columns.empty:
        raise ToolError("Sheet has no data rows")
    log.insert(0, f"Header in row {header_row}")
    if totals:
        log.append(f"{len(totals)} total rows removed (row {', '.join(map(str, totals))})")
    if doubt := _maybe_names(names, data):
        log.append(doubt)
    if doubt := _error_cells(errors, headers, {*range(1, header_row + 1), *totals}, example or "#DIV/0!"):
        log.append(doubt)
    for column, found in sorted((currencies or {}).items()):
        marks = money.merged({mark for mark, last_row in found.items() if last_row > header_row})
        header = headers[column] if column < len(headers) else None
        if marks and header in df.columns and pd.api.types.is_numeric_dtype(df[header]):
            log.append(f"'{header}': {in_cell_format(marks)}")
    if maybe:
        rows_kept = _first_ten(maybe)
        log.append(Doubt(
            f"{len(maybe)} rows look like totals and were kept (row {rows_kept}) – if they are, leave them out in the SQL, "
            "otherwise they count twice",
            de=f"mitgelesen, sehen aber wie Summenzeilen aus: {len(maybe)} (Zeile {rows_kept}) – ihre Zahlen können doppelt zählen",
            en=f"kept, but look like total rows: {len(maybe)} (row {rows_kept}) – their numbers may count twice"))
    return df, header_row, log
