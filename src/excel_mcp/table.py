"""Raw rows of a sheet → cleaned table: find the header row, remove total rows, clean values."""
from __future__ import annotations

import re

import pandas as pd

from .clean import Locale, clean_dataframe
from .util import ToolError, detect_header_row, unique_headers

# First non-empty cell of a total row: "Summe", "Summe Nord", "Zwischensumme Vertrieb", "Gesamt", "Total:", "Sub-total" –
# but not "Gesamtumsatz" or a category "Ergebnis". "North Total" may be one, "Total Energies" not: kept and reported
TOTAL = re.compile(r"((zwischen)?summe( .*)?|gesamt|gesamtsumme|gesamtergebnis|(grand |sub[- ]?)?totals?) ?:?", re.I)
MAYBE_TOTAL = re.compile(r"(total|gesamt) .*|.* (total|gesamt|ergebnis)", re.I)


def _first(row: list) -> str:
    """First non-empty cell, if it is text – with single spaces (the patterns take ages on thousands of them)."""
    first = next((v for v in row if v is not None), None)
    return " ".join(first.split()) if isinstance(first, str) else ""


def build(rows: list[list], header_row: int | None = None,
          locale: Locale | None = None) -> tuple[pd.DataFrame, int, list[str]]:
    """(cleaned table, header row 1-based, log). header_row overrides the detection, locale: see clean_dataframe."""
    if not any(v is not None for row in rows for v in row):
        raise ToolError("Sheet is empty")
    header_row = header_row or detect_header_row(rows)
    if not 1 <= header_row <= len(rows):
        raise ToolError(f"Header row {header_row} does not exist (sheet has {len(rows)} rows)")
    width = max(len(row) for row in rows)
    rows = [list(row) + [None] * (width - len(row)) for row in rows]
    data, totals, maybe = [], [], []
    for number, row in enumerate(rows[header_row:], header_row + 1):
        first = _first(row)
        if TOTAL.fullmatch(first):
            totals.append(number)
            continue
        data.append(row)
        if MAYBE_TOTAL.fullmatch(first):
            maybe.append(number)
    empty = "Column" if locale in ("en-GB", "en-US") else "Spalte"
    df, log = clean_dataframe(pd.DataFrame(data, columns=unique_headers(rows[header_row - 1], empty)), locale)
    if df.columns.empty:
        raise ToolError("Sheet has no data rows")
    log.insert(0, f"Header in row {header_row}")
    if totals:
        log.append(f"{len(totals)} total rows removed (row {', '.join(map(str, totals))})")
    if maybe:
        log.append(f"{len(maybe)} rows look like totals and were kept (row {', '.join(map(str, maybe[:10]))}"
                   f"{' …' if len(maybe) > 10 else ''}) – if they are, leave them out in the SQL, otherwise they count twice")
    return df, header_row, log
