"""Write the workbook (XlsxWriter): report sheets with KPI tiles, tables and charts (blocks of a row side by side),
then the data sheets (data_sheet.py) and, if needed, the notes sheet (doubts.py).

Security: text never becomes a formula or link (workbook options, write_string only); formulas come only from
formulas.py, each with the value from SQL as its cached value (`expected` for the check). Categories that Excel
would compare differently from SQL are refused beforehand (kinds.py).
"""
from __future__ import annotations

import math
import unicodedata
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path

import pandas as pd
import xlsxwriter
from xlsxwriter.exceptions import FileCreateError
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

from . import access, charts, data_sheet, doubts, formulas, money, reader, themes
from .catalog import Catalog
from .formulas import quote
from .kinds import KIND_TO_FORMAT, NUMBER_FORMATS, TEMPORAL, check_categories, family, shown
from .spec import Block, Chart, Kpi, Spec, Table
from .util import MAX_TEXT, ToolError, cell_text, column_kind, named_currency, temporary_folder, to_excel

TEXTS = {
    "de": {"data": "Daten", "total": "Gesamt", "as_of": "Stand", "by": "nach", "date": "DD.MM.YYYY",
           "datetime": "DD.MM.YYYY hh:mm", "today": "%d.%m.%Y", "currency": '{number} "{symbol}"', "office": "de-DE"},
    "en": {"data": "Data", "total": "Total", "as_of": "As of", "by": "by", "date": "YYYY-MM-DD",
           "datetime": "YYYY-MM-DD hh:mm", "today": "%Y-%m-%d", "currency": '"{symbol}"{number}', "office": "en-US"},
}  # office: locale of LibreOffice for PDF and preview
MAX_DATA_ROWS = 1_048_575  # Excel limit without the header row
WIDTH = 14  # column width for values, tiles and charts
GAP = 2  # empty rows between block rows (with one, tiles stuck to the table below)
A4 = 9


def _width(block: Block) -> int:
    """Columns taken up by a block."""
    if block.kpi:
        return 2
    if block.table:
        return 1 + len(block.table.values)
    return charts.SPAN[0]


_LETTERS = str.maketrans({"ø": "o", "ł": "l", "đ": "d", "æ": "ae", "œ": "oe", "ı": "i"})  # what Unicode does not take apart


def _alphabetical(category) -> tuple:
    """Sort key: texts as in a dictionary (Ö with O, a with A), numbers and dates as they are."""
    if not isinstance(category, str):
        return (category,)
    letters = "".join(c for c in unicodedata.normalize("NFKD", category) if not unicodedata.combining(c))
    return letters.casefold().translate(_LETTERS), category


def _number_width(value, number_format: str) -> int:
    """Column width for a number, 0 for anything else (fits into WIDTH): 1.234.567.890 ₫ would otherwise show as ####."""
    return len(shown(value, number_format)) + 2 if isinstance(value, (int, float, Decimal)) else 0


def _chart_columns(rows: list[list[Block]]) -> dict[int, int]:
    """Charts at the same position in their row start in the same column – so they line up one below the other,
    even next to tables of different widths."""
    starts: dict[int, int] = {}
    for blocks in rows:
        col = 0
        for i, block in enumerate(blocks):
            if block.chart:
                starts[i] = max(starts.get(i, 0), col)
            col += _width(block) + 1
    return starts


def sheet_names(spec: Spec) -> list[str]:
    """All sheets of the workbook in order: report sheets, then the data sheets."""
    data = TEXTS[spec.locale]["data"]
    return [s.name for s in spec.sheets] + [d.sheet or f"{data} {name}" for name, d in spec.datasets.items()]


class Writer:
    """Writes a workbook; holds formats, datasets and the expected value per formula cell."""

    def __init__(self, spec: Spec, catalog: Catalog, amounts: dict[str, set[str]],
                 sources: dict[str, set[str]], visible_rows: int | None = None) -> None:
        """amounts: dataset → columns that its sources write as amounts (lower case), whatever their name.
        sources: dataset → the tables behind it, all if unknown.
        visible_rows: preview only – data sheets show this many rows, the rest is hidden."""
        self.spec, self.catalog, self.amounts, self.sources, self.visible_rows = spec, catalog, amounts, sources, visible_rows
        self.theme, self.texts = themes.load(spec.theme), TEXTS[spec.locale]
        self.columns: dict[str, list[str]] = {}
        self.types: dict[str, list[str]] = {}
        self.rows: dict[str, list[tuple]] = {}
        self.ranges: dict[str, formulas.DataRange] = {}
        self.early: set[tuple[str, str]] = set()  # (dataset, column) with dates before 1900
        self.notes: list[str] = []
        self.doubts: list[tuple[str, doubts.Doubt]] = []  # (what it concerns, doubt): for the notes sheet
        self.sheet_names = sheet_names(spec)
        taken = {s.name.casefold() for s in spec.sheets}
        for name, sheet in zip(spec.datasets, self.sheet_names[len(spec.sheets):], strict=True):
            if sheet.casefold() in taken:
                raise ToolError(f"Sheet name '{sheet}' (data sheet of '{name}') is already taken – set sheet")
            taken.add(sheet.casefold())
            self._fetch(name, sheet)
        self.expected: dict[tuple[str, str], object] = {}
        self.slack: dict[tuple[str, str], float] = {}  # what a formula cell may be off by, as cells hold fewer digits than SQL
        self.tables: dict[str, charts.TableCells] = {}  # id → position of the table, for charts
        self.totals: set[str] = set()  # datasets whose data sheet got a totals row

    def _fetch(self, name: str, sheet: str) -> None:
        """Columns, types and rows of a dataset – counted first (Python holds all rows), then fetched."""
        described = self.catalog.fetch(f"DESCRIBE {quote(name)}")
        columns, types = [r[0] for r in described], [r[1] for r in described]
        count = self.catalog.fetch(f"SELECT count(*) FROM {quote(name)}")[0][0]
        if not count:
            raise ToolError(f"Dataset '{name}' is empty")
        if count > MAX_DATA_ROWS or count * len(columns) > reader.MAX_CELLS:
            raise ToolError(f"Dataset '{name}' is too large ({count} rows × {len(columns)} columns; at most "
                            f"{reader.MAX_CELLS} cells) – aggregate in the SQL")
        rows = self.catalog.fetch(f"SELECT * FROM {quote(name)}")
        for j, kind in enumerate(types):  # Excel has no infinity, SQL computes with it differently
            if kind in ("FLOAT", "DOUBLE") and any(r[j] is not None and not math.isfinite(r[j]) for r in rows):
                raise ToolError(f"Column '{columns[j]}' in '{name}' contains infinity or NaN – catch it in the SQL, "
                                f"e.g. CASE WHEN isfinite({columns[j]}) THEN {columns[j]} END")
        rows = self._early_dates(name, sheet, columns, [j for j, kind in enumerate(types) if family(kind) in TEMPORAL], rows)
        self.columns[name], self.types[name], self.rows[name] = columns, types, rows
        self.ranges[name] = formulas.DataRange(sheet, columns, len(rows))

    def _early_dates(self, name: str, sheet: str, columns: list[str], temporal: list[int], rows: list[tuple]) -> list[tuple]:
        """Excel knows no date before 1900: such dates become text. LibreOffice counts no 29.02.1900 and shows the days before
        it one day too early. Both with a note. temporal: columns with dates. Years beyond 1 to 9999 are text already."""
        early = []
        for j in temporal:
            column, years = columns[j], [(r[j].year, r[j].month) for r in rows if isinstance(r[j], date)]
            if any(year == 1 for year, _ in years) and self.catalog.fetch(
                    f"SELECT bool_or(isinf({quote(column)})) FROM {quote(name)}")[0][0]:  # Python gets it as 01.01.0001
                raise ToolError(f"Column '{column}' in '{name}' contains infinity – catch it in the SQL")
            if before := sum(year < 1900 for year, _ in years):
                early.append(j)
                self.early.add((name, column))
                self._doubt(sheet, doubts.Doubt(
                    f"'{column}': dates before 1900 are text ({before} cells), as Excel does not know them – it sorts and filters "
                    "them as text",
                    de=f"'{column}': Daten vor 1900 stehen als Text (Anzahl: {before}), Excel kennt sie nicht als Datum",
                    en=f"'{column}': dates before 1900 are text (number: {before}), as Excel does not know them"))
            if any(year == 1900 and month < 3 for year, month in years):
                self._doubt(sheet, doubts.Doubt(
                    f"'{column}': PDF and preview show dates before 1900-03-01 one day too early, Excel shows them correctly",
                    de=f"'{column}': Daten vor dem 01.03.1900 erscheinen im PDF einen Tag zu früh, in Excel stimmen sie",
                    en=f"'{column}': dates before 1900-03-01 appear one day too early in the PDF, in Excel they are right"))
        if early:
            changed = [list(r) for r in rows]
            for r in changed:
                for j in early:
                    if isinstance(r[j], date) and r[j].year < 1900:
                        r[j] = self._date_text(r[j])
            rows = [tuple(r) for r in changed]
        return rows

    def _doubt(self, about: str, doubt: doubts.Doubt) -> None:
        self.notes.append(f"'{about}': {doubt}")
        self.doubts.append((about, doubt))

    def _date_text(self, value: date) -> str:
        """Date (and time) as the report shows it. No strftime: it writes the year 850 differently on every system."""
        text = self.texts["date"].replace("YYYY", f"{value.year:04}").replace("MM", f"{value.month:02}").replace("DD", f"{value.day:02}")
        if isinstance(value, datetime) and value.time() != time.min:
            text += f" {value:%H:%M:%S}" if value.second else f" {value:%H:%M}"
        return text

    # --------------------------------------------------------------- workbook
    def write(self, path: Path) -> None:
        self.wb = xlsxwriter.Workbook(path, {
            "use_future_functions": True,  # MINIFS/MAXIFS with _xlfn.
            "strings_to_formulas": False, "strings_to_urls": False,  # text never becomes a formula or link
            "remove_timezone": True,
        })
        self.wb.set_properties({"title": self.spec.title, "comments": "created with excel-mcp",
                                "keywords": access.MARKER})  # keyword: marker in the PDF as well
        self.wb.set_custom_property(access.MARKER, "report")
        self._formats: dict[tuple, object] = {}
        for sheet in self.spec.sheets:
            self._report_sheet(sheet)
        for name in self.spec.datasets:
            data_sheet.write(self, name)
        if self.doubts:
            doubts.write(self)
        with temporary_folder() as tmp:
            self.wb.tmpdir = str(tmp)  # for the parts of the workbook, with the data of the sources
            try:
                self.wb.close()
            except FileCreateError as e:  # hides the reason, e.g. a full disk
                raise e.args[0] from None

    def page(self, ws, landscape: bool) -> None:
        """Print: A4, one page wide."""
        ws.set_paper(A4)
        if landscape:
            ws.set_landscape()
        ws.fit_to_pages(1, 0)

    def fmt(self, **props):
        """Cell format with the theme font; equal properties yield the same format."""
        key = tuple(sorted(props.items()))
        if key not in self._formats:
            self._formats[key] = self.wb.add_format(
                {"font_name": self.theme["font"], "font_size": self.theme["font_size"], **props})
        return self._formats[key]

    def kind(self, data: str, column: str, values: list) -> str:
        return column_kind(column, pd.Series(values, dtype=object), column.lower() in self.amounts[data])

    def currency(self, column: str | None) -> tuple[str, int]:
        """(symbol, decimals): a currency in the column name wins over the report's ("Amount USD" next to "Amount GBP")."""
        return money.shown(named_currency(column or ""), self.spec.currency)

    def number_format(self, kind: str, column: str | None = None) -> str:
        if kind == "currency":
            symbol, decimals = self.currency(column)
            if self.spec.locale == "en" and symbol[-1].isalpha():
                symbol += " "  # CHF 5.00, but $5.00
            return self.texts["currency"].format(symbol=symbol, number="#,##0" + ("." + "0" * decimals if decimals else ""))
        return self.texts["date"] if kind == "date" else NUMBER_FORMATS[kind]

    def write_value(self, ws, row: int, col: int, value, **props) -> None:
        """Source data as values only: text stays text, even if it starts with = (without control characters, at most
        MAX_TEXT characters). Date, time and duration become numbers with their format."""
        if isinstance(value, Decimal):
            value = float(value)
        if to_excel(value) is None:  # None, NaN, ±inf
            if props:
                ws.write_blank(row, col, None, self.fmt(**props))
            return
        if isinstance(value, bool):
            ws.write_boolean(row, col, value, self.fmt(**props))
        elif isinstance(value, (int, float)):
            ws.write_number(row, col, value, self.fmt(**props))
        elif isinstance(value, datetime):
            kind = "date" if value.time() == datetime.min.time() else "datetime"
            ws.write_number(row, col, to_excel(value), self.fmt(**{**props, "num_format": self.texts[kind]}))
        elif isinstance(value, date):
            ws.write_number(row, col, to_excel(value), self.fmt(**{**props, "num_format": self.texts["date"]}))
        elif isinstance(value, (time, timedelta)):
            days = to_excel(value)
            seconds = round(days * 86400) % 60
            clock = f"{'[h]' if isinstance(value, timedelta) else 'hh'}:mm{':ss' if seconds else ''}"
            ws.write_number(row, col, days, self.fmt(**{**props, "num_format": clock}))
        else:
            text = str(value)
            note = f"Text over {MAX_TEXT:,} characters truncated (Excel limit)"
            if len(text) > MAX_TEXT and note not in self.notes:
                self.notes.append(note)
            ws.write_string(row, col, cell_text(text), self.fmt(**props))

    def formula(self, ws, row: int, col: int, text: str, cached, slack: float = 0, **props) -> None:
        cached = to_excel(cached)
        cached = "" if cached is None else cached
        ws.write_formula(row, col, text, self.fmt(**props), cached)
        cell = (ws.name, xl_rowcol_to_cell(row, col))
        self.expected[cell], self.slack[cell] = cached, slack if math.isfinite(slack) else 0

    def check_column(self, data: str, column: str, agg: str = "count") -> str:
        """Returns the SQL type of the column; checks that it exists and that the aggregation suits the type."""
        columns = self.columns[data]
        if column not in columns:
            raise ToolError(f"Column '{column}' missing in dataset '{data}'. Available: {', '.join(columns)}")
        kind = self.types[data][columns.index(column)]
        if agg in ("min", "max") and (data, column) in self.early:
            raise self._too_early(data, column)
        numeric, temporal = family(kind) == "number", family(kind) in TEMPORAL
        if (agg in ("sum", "avg") and not numeric) or (agg in ("min", "max") and not (numeric or temporal)):
            what = "a date" if temporal else family(kind) or "not a number"
            need = "numbers" if agg in ("sum", "avg") else "numbers or dates"
            raise ToolError(f"Column '{column}' in '{data}' is {what} ({kind}) – {agg} needs {need}")
        return kind

    def _too_early(self, data: str, column: str) -> ToolError:
        return ToolError(f"Column '{column}' in '{data}' contains dates before 1900, with which Excel cannot calculate – leave "
                         f"them out in the SQL, e.g. CASE WHEN {column} >= DATE '1900-01-01' THEN {column} END")

    # ---------------------------------------------------------- report sheets
    def _report_sheet(self, sheet) -> None:
        ws = self.wb.add_worksheet(sheet.name)
        ws.hide_gridlines(2)
        self.page(ws, landscape=True)
        ws.write_string(0, 0, self.spec.title, self.fmt(bold=True, font_size=18, font_color=self.theme["title_fg"]))
        sources = ", ".join(dict.fromkeys(Path(s.path).name for s in self.spec.sources.values()))  # each file once
        ws.write_string(1, 0, f"{self.texts['as_of']} {date.today().strftime(self.texts['today'])} · {sources}",
                        self.fmt(italic=True, font_color="666666"))
        widths: dict[int, float] = {}
        row = 3
        chart_cols = _chart_columns(sheet.rows)
        for blocks in sheet.rows:
            col, height = 0, 0
            for i, block in enumerate(blocks):
                if block.kpi:
                    h = self._kpi(ws, row, col, block.kpi, widths)
                elif block.table:
                    h = self._table(ws, row, col, block.table, widths)
                else:
                    col = max(col, chart_cols[i])
                    h = self._chart(ws, row, col, block.chart, widths)
                col, height = col + _width(block) + 1, max(height, h)
            row += height + GAP
        for col, width in widths.items():
            ws.set_column(col, col, width)

    def _value_format(self, agg: str, data: str, column: str | None, given: str | None) -> str:
        if given:
            return given
        if agg == "count":
            return "int"
        if family(self.check_column(data, column, agg)) in TEMPORAL:
            return "date"
        values = [r[self.columns[data].index(column)] for r in self.rows[data]]
        kind = KIND_TO_FORMAT.get(self.kind(data, column, values), "number")
        return "number" if agg == "avg" and kind in ("int", "id") else kind

    def _expected(self, agg: str, data: str, column: str | None, by: str | None = None) -> tuple[object, float]:
        """Expected value over a dataset (SQL, computed as Excel does without values) and its slack; by: see formulas.overall_sql."""
        kind = self.check_column(data, column, agg) if column else ""
        value, size = self.catalog.fetch(formulas.overall_sql(agg, data, column, kind, by))[0]
        return formulas.excel_value(agg, value, size), size * formulas.DIGITS

    def _kpi(self, ws, row: int, col: int, kpi: Kpi, widths: dict) -> int:
        tile = {"bg_color": self.theme["kpi_bg"], "left": 5, "left_color": self.theme["accents"][1], "indent": 1}
        label = self.fmt(font_color="666666", **tile)
        ws.merge_range(row, col, row, col + 1, "", label)
        ws.write_string(row, col, kpi.label, label)  # the AI's text: never via merge_range/write()
        big = {"bold": True, "font_size": 20, "font_color": self.theme["title_fg"], "align": "left",
               "num_format": self.number_format(self._value_format(kpi.agg, kpi.data, kpi.column, kpi.format), kpi.column),
               **tile}
        ws.merge_range(row + 1, col, row + 1, col + 1, "", self.fmt(**big))
        value, slack = self._expected(kpi.agg, kpi.data, kpi.column)
        self.formula(ws, row + 1, col, formulas.overall(kpi.agg, self.ranges[kpi.data], kpi.column), value, slack, **big)
        ws.set_row(row + 1, 34)
        for c in (col, col + 1):
            widths[c] = max(widths.get(c, 0), WIDTH, _number_width(value, big["num_format"]))  # font twice as large, two columns
        return 2

    def _categories(self, sheet: str, tbl: Table, sources: list) -> list:
        """Categories of all datasets used, in order of appearance; NULL is counted, not shown."""
        seen: dict = {}
        empty, counted = 0, set()
        first = None  # (dataset, kind of its category column) – all datasets must have the same kind
        for v in sources:
            kind = self.check_column(v.data, tbl.by)
            if (v.data, tbl.by) in self.early:
                raise self._too_early(v.data, tbl.by)
            if not (group := family(kind)):
                raise ToolError(f"Category column '{tbl.by}' has type {kind} – allowed: text, number, date, boolean")
            first = first or (v.data, group)
            if group != first[1]:
                raise ToolError(f"Category column '{tbl.by}' is {first[1]} in '{first[0]}', {group} in '{v.data}' – "
                                f"align in the SQL (CAST)")
            i = self.columns[v.data].index(tbl.by)
            for record in self.rows[v.data] if v.data not in counted else ():
                if record[i] is None:
                    empty += 1
                else:
                    seen.setdefault(record[i], None)
            counted.add(v.data)
        if not seen:
            raise ToolError(f"Table by '{tbl.by}' has no categories (all values empty)")
        if empty:
            doubt = doubts.Doubt(f"Table by '{tbl.by}': {empty} rows without a category are not included",
                                 de=f"Tabelle nach '{tbl.by}': Zeilen ohne Kategorie fehlen darin (Anzahl: {empty})",
                                 en=f"Table by '{tbl.by}': rows without a category are missing from it (number: {empty})")
            self.notes.append(doubt)
            self.doubts.append((sheet, doubt))
        categories = list(seen)
        check_categories(categories, tbl.by)
        return sorted(categories, key=_alphabetical) if tbl.sort == "name" else categories

    def _table(self, ws, row: int, col: int, tbl: Table, widths: dict) -> int:
        sources = [v for v in tbl.values if v.data]
        categories = self._categories(ws.name, tbl, sources)
        cached, slacks = {}, {}
        for v in sources:
            kind = self.check_column(v.data, v.column, v.agg) if v.column else ""
            groups = {k: (value, size) for k, value, size in self.catalog.fetch(
                formulas.grouped_sql(v.agg, v.data, v.column, kind, tbl.by))}
            cached[v.label] = {k: formulas.excel_value(v.agg, *groups.get(k, (None, 0))) for k in categories}
            slacks[v.label] = {k: groups.get(k, (None, 0))[1] * formulas.DIGITS for k in categories}
        if tbl.sort == "value":  # by the first column from data, largest first, empty last
            first = cached[sources[0].label]
            categories.sort(key=lambda k: (first[k] == "", -(to_excel(first[k]) or 0) if first[k] != "" else 0))

        by_label = tbl.by.replace("_", " ").capitalize() if tbl.by == tbl.by.lower() else tbl.by  # PLZ stays PLZ
        head = {"bold": True, "bg_color": self.theme["header_bg"], "font_color": self.theme["header_fg"], "align": "center"}
        ws.write_string(row, col, by_label, self.fmt(**head))
        for j, v in enumerate(tbl.values, 1):
            ws.write_string(row, col + j, v.label, self.fmt(**head))
        number = {v.label: self.number_format(self._value_format(v.agg, v.data, v.column, v.format) if v.data
                                              else v.format or "number", v.column or v.label) for v in tbl.values}
        numbers: dict[str, list[float]] = {v.label: [] for v in tbl.values}
        for i, category in enumerate(categories, 1):
            r = row + i
            style = {"bottom": 1, "bottom_color": self.theme["border"],
                     **({"bg_color": self.theme["band_bg"]} if i % 2 == 0 else {})}
            self.write_value(ws, r, col, category, **style)
            cells, values, slack = {}, {}, {}
            for j, v in enumerate(tbl.values, 1):
                cells[v.label] = xl_rowcol_to_cell(r, col + j)
                if v.data:
                    values[v.label], slack[v.label] = cached[v.label][category], slacks[v.label][category]
                    text = formulas.grouped(v.agg, self.ranges[v.data], v.column, tbl.by, f"${xl_col_to_name(col)}{r + 1}",
                                            isinstance(category, str))
                else:
                    values[v.label], slack[v.label], rounded = formulas.computed(v.expr, values, slack)
                    text = formulas.expression(v.expr, cells, rounded)
                self.formula(ws, r, col + j, text, values[v.label], slack[v.label], num_format=number[v.label], **style)
                if isinstance(shown := to_excel(values[v.label]), (int, float)):
                    numbers[v.label].append(shown)
                widths[col + j] = max(widths.get(col + j, 0), _number_width(values[v.label], number[v.label]))
        height = 1 + len(categories)
        if self.visible_rows is not None and len(categories) > self.visible_rows:  # preview: at most this many
            for r in range(row + 1 + self.visible_rows, row + 1 + len(categories)):
                ws.set_row(r, None, None, {"hidden": True})
            self.notes.append(f"Table by '{tbl.by}': only the first {self.visible_rows} of {len(categories)} rows")
        if tbl.id:
            dated = any(isinstance(c, date) for c in categories)
            self.tables[tbl.id] = charts.TableCells(
                ws.name, row, row + 1, row + len(categories), col, {v.label: col + j for j, v in enumerate(tbl.values, 1)},
                number, [v.label for v in tbl.values if v.data], by_label,
                {label: (min(found), max(found)) for label, found in numbers.items() if found}, self.texts["date"] if dated else None)
        if tbl.total:
            self._total_row(ws, row + height, col, row + 1, tbl, cached, slacks, number, widths)
            height += 1
        widths[col] = max(widths.get(col, 0), WIDTH, *(len(str(c)) + 3 for c in categories))
        for j, v in enumerate(tbl.values, 1):
            widths[col + j] = max(widths.get(col + j, 0), WIDTH, len(v.label) + 3)
        return height

    def _total_row(self, ws, r: int, col: int, first: int, tbl: Table, cached: dict, slacks: dict,
                   number: dict, widths: dict) -> None:
        """Totals row over the same rows as the table: sum/count of the cells above, avg/min/max with a category
        (rows without a category do not count)."""
        top = {"bold": True, "top": 2, "top_color": self.theme["header_bg"]}
        ws.write_string(r, col, self.texts["total"], self.fmt(**top))
        cells, values, slack = {}, {}, {}
        for j, v in enumerate(tbl.values, 1):
            cells[v.label] = xl_rowcol_to_cell(r, col + j)
            if v.expr:
                values[v.label], slack[v.label], rounded = formulas.computed(v.expr, values, slack)
                text = formulas.expression(v.expr, cells, rounded)
            elif v.agg in ("sum", "count"):
                slack[v.label] = formulas.add(slacks[v.label].values())
                values[v.label] = formulas.settled(formulas.add(cached[v.label].values()), slack[v.label] / formulas.DIGITS)
                text = formulas.column_sum(xl_col_to_name(col + j), first + 1, r)
            else:
                values[v.label], slack[v.label] = self._expected(v.agg, v.data, v.column, tbl.by)
                text = formulas.total(v.agg, self.ranges[v.data], v.column, tbl.by)
            self.formula(ws, r, col + j, text, values[v.label], slack[v.label], num_format=number[v.label], **top)
            widths[col + j] = max(widths.get(col + j, 0), _number_width(values[v.label], number[v.label]))

    def _chart(self, ws, row: int, col: int, chart: Chart, widths: dict) -> int:
        ws.insert_chart(row, col, charts.make(self.wb, chart, self.tables[chart.table], self.theme, self.texts["by"]))
        span, height = charts.SPAN
        for c in range(col, col + span):  # columns at least WIDTH wide, otherwise the chart reaches into the next block
            widths[c] = max(widths.get(c, 0), WIDTH)
        return height
