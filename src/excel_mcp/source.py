"""A source file as every tool reads it: its sheets as tables, with all that has to be said about them."""
from __future__ import annotations

from pathlib import Path

import pandas as pd

from . import formats, reader, table
from .clean import Locale, Notes
from .util import unsure_codes


class File:
    def __init__(self, path: Path) -> None:
        self.path = path  # checked via access.source
        self.sheets = reader.read(path)  # name → raw rows; first: the size limits apply before anything else opens the file
        self.formats = formats.currencies(path)  # None if the file type does not tell

    def table(self, sheet: str, header_row: int | None = None, locale: Locale | None = None) -> tuple[pd.DataFrame, int, Notes]:
        """See table.build."""
        df, header_row, notes = table.build(self.sheets[sheet], header_row, locale, (self.formats or {}).get(sheet))
        for header in df.columns:
            if not notes.marks.get(header) and pd.api.types.is_numeric_dtype(df[header]) and (codes := unsure_codes(header)):
                notes.codes[header] = codes
        if self.path.suffix.lower() == ".xls":
            notes.append(reader.XLS_NOTE)
        return df, header_row, notes
