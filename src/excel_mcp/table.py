"""Raw rows of a sheet → cleaned table: find the header row, remove total rows, empty error cells, clean values."""
from __future__ import annotations

import re

import pandas as pd

from . import money
from .clean import AMBIGUOUS, Locale, clean_dataframe, in_cell_format
from .util import ToolError, detect_header_row, unique_headers

# First non-empty cell of a total row: "Summe", "Summe Nord", "Zwischensumme Vertrieb", "Gesamt", "Total:", "Sub-total" –
# but not "Gesamtumsatz" or a category "Ergebnis". "North Total" may be one, "Total Energies" not: kept and reported
TOTAL = re.compile(r"((zwischen)?summe( .*)?|gesamt|gesamtsumme|gesamtergebnis|(grand |sub[- ]?)?totals?) ?:?", re.I)
MAYBE_TOTAL = re.compile(r"(total|gesamt) .*|.* (total|gesamt|ergebnis)", re.I)
MAYBE_NAME = re.compile(r"summe (.*[^: ]) ?:?", re.I)  # the company "Summe Consulting GmbH", but "Summe Nord" below rows with "Nord"
ERROR = re.compile(r"#(ERROR!|DIV/0!|N/A|NV|VALUE!|WERT!|REF!|BEZUG!|NAME\?|NUM!|ZAHL!|NULL!|SPILL!|ÜBERLAUF!|CALC!|KALK!)")
DOUBTS = (AMBIGUOUS, "error cells", "look like totals", "may be names")  # change numbers silently: reports repeat them


def _first(row: list) -> str:
    """First non-empty cell, if it is text – with single spaces (the patterns take ages on thousands of them)."""
    first = next((v for v in row if v is not None), None)
    return " ".join(first.split()) if isinstance(first, str) else ""


def _places(errors: dict[int, list[int]], headers: list[str], removed: set[int]) -> tuple[int, str]:
    """Error cells (column → rows) without the removed rows → their number and places: 'Umsatz': row 3, 7; 'Menge': row 4."""
    kept = {headers[c]: left for c, rows in sorted(errors.items()) if (left := [r for r in rows if r not in removed])}
    listed = [f"'{h}': row {', '.join(map(str, r[:10]))}{' …' if len(r) > 10 else ''}" for h, r in kept.items()]
    return sum(map(len, kept.values())), "; ".join(listed[:10]) + ("; …" if len(listed) > 10 else "")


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
    if names:  # the name of a subtotal appears in the rows above it
        known = {" ".join(v.split()).casefold() for row in data for v in row if isinstance(v, str)}
        if unknown := [f"'Summe {name[:60]}' (row {n})" for n, name in names.items() if name.casefold() not in known]:
            log.append(f"removed as totals, but may be names: {', '.join(unknown[:10])}{' …' if len(unknown) > 10 else ''} – if "
                       "one is a name, its numbers are missing: it has to be renamed in the source")
    count, places = _places(errors, headers, {*range(1, header_row + 1), *totals})
    if count:
        log.append(f"{count} error cells (like {example or '#DIV/0!'}) read as empty ({places}) – sums and averages leave them out")
    for column, found in sorted((currencies or {}).items()):
        marks = money.merged({mark for mark, last_row in found.items() if last_row > header_row})
        header = headers[column] if column < len(headers) else None
        if marks and header in df.columns and pd.api.types.is_numeric_dtype(df[header]):
            log.append(f"'{header}': {in_cell_format(marks)}")
    if maybe:
        log.append(f"{len(maybe)} rows look like totals and were kept (row {', '.join(map(str, maybe[:10]))}"
                   f"{' …' if len(maybe) > 10 else ''}) – if they are, leave them out in the SQL, otherwise they count twice")
    return df, header_row, log
