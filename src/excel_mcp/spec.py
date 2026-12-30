"""Report description (YAML) → validated structure. YAML is read as data only (safe_load, no anchors or aliases,
at most MAX_TEXT characters); messages are meant for the AI. Whether columns and tables exist in the data is
checked while building: tables by catalog.py, columns by writer.py (check_column)."""
from __future__ import annotations

import re
from typing import Annotated, Literal

import yaml
from pydantic import AfterValidator, BaseModel, ConfigDict, Field, ValidationError, field_validator, model_validator

from . import charts, formulas, themes, util
from .clean import Locale
from .money import Currency
from .util import ToolError

MAX_TEXT = 100_000  # characters per description
MAX_ITEMS = 30  # sources and datasets per description
MAX_SHEETS, MAX_ROWS, MAX_BLOCKS, MAX_VALUES = 20, 30, 8, 30  # report sheets, rows per sheet, blocks per row, columns per table
MAX_DEPTH = 12  # levels; the deepest point in the example needs 7
Agg = Literal["sum", "avg", "count", "min", "max"]
Format = Literal["currency", "int", "number", "percent", "delta_pct", "id", "date", "text"]
_NAME = re.compile(r"[a-z_][a-z0-9_]{0,23}")  # ≤ 24 characters: "Daten <name>" fits into a 31-character sheet name


def _no_reference(text: str) -> str:
    if "!" in text:
        raise ValueError("labels without ! – Excel would otherwise read the text as a cell reference")
    return text


Label = Annotated[str, AfterValidator(_no_reference)]


SHEET_FORBIDDEN = re.compile(r"[\[\]:*?/\\\x00-\x1f\x7f]")  # forbidden in Excel sheet names, plus control characters


def _sheet_name(name: str) -> str:
    if not 1 <= len(name) <= 31 or SHEET_FORBIDDEN.search(name) or name.startswith("'") or name.endswith("'"):
        raise ValueError("Sheet name: 1–31 characters, without [ ] : * ? / \\ and without ' at the start or end")
    return name


SheetName = Annotated[str, AfterValidator(_sheet_name)]
Highlight = Literal["data_bar", "negative_red"]


def _agg_column(agg: str, column: str | None) -> None:
    """count counts rows (without column), all others need column."""
    if agg == "count" and column:
        raise ValueError("count counts rows – without column; filter out empty values in the SQL beforehand")
    if agg != "count" and not column:
        raise ValueError("column missing (only agg: count does without)")


class _Model(BaseModel):
    model_config = ConfigDict(extra="forbid")  # typos are reported, not silently ignored


class Source(_Model):
    path: str
    sheet: str | None = None
    header_row: int | None = None
    locale: Locale | None = None  # how the file writes numbers and dates as text; unlike Spec.locale (the report)


class Kpi(_Model):
    label: Label
    data: str
    column: str | None = None  # not needed for count
    agg: Agg = "sum"
    format: Format | None = None

    @model_validator(mode="after")
    def _column(self):
        _agg_column(self.agg, self.column)
        return self


class Value(_Model):
    label: Label
    data: str | None = None
    column: str | None = None
    agg: Agg = "sum"
    expr: str | None = None
    format: Format | None = None

    @model_validator(mode="after")
    def _source_or_expr(self):
        if bool(self.expr) == bool(self.data):
            raise ValueError("give either data (with column) or expr")
        if self.expr and self.model_fields_set & {"column", "agg"}:
            raise ValueError("expr stands alone – without column and agg")
        if self.data:
            _agg_column(self.agg, self.column)
        return self


class Table(_Model):
    id: str | None = None  # so a chart can refer to it
    by: str
    values: list[Value] = Field(min_length=1, max_length=MAX_VALUES)
    total: bool = True
    sort: Literal["name", "value", "source"] = "name"

    @field_validator("values")
    @classmethod
    def _labels_and_expressions(cls, values):
        labels = [v.label for v in values]
        if len(set(labels)) != len(labels):
            raise ValueError("duplicate label – expressions refer to columns via [label]")
        if not any(v.data for v in values):
            raise ValueError("at least one column from data (data) – otherwise there are no categories")
        for i, v in enumerate(values):
            if v.expr:
                formulas.parse(v.expr, labels[:i])  # only columns before it
        return values


class Chart(_Model):
    table: str  # id of a table that comes before it (on this or an earlier sheet)
    type: Literal["column", "bar", "line", "pie", "combo"] = "column"
    values: list[str] | None = None  # columns of the table; if omitted, all columns from data
    line: str | None = None  # combo: this column as a line on the secondary axis
    title: Label | None = None

    @model_validator(mode="after")
    def _shape(self):
        if self.type == "combo" and not self.line:
            raise ValueError("combo needs line: the column shown as a line on the secondary axis")
        if self.type == "pie" and self.values and len(self.values) > 1:
            raise ValueError("a pie chart shows exactly one column (values: [label])")
        return self


class Block(_Model):
    kpi: Kpi | None = None
    table: Table | None = None
    chart: Chart | None = None

    @model_validator(mode="after")
    def _one(self):
        if sum(x is not None for x in (self.kpi, self.table, self.chart)) != 1:
            raise ValueError("exactly one entry per block: kpi, table or chart")
        return self


class Sheet(_Model):
    name: SheetName
    rows: list[Annotated[list[Block], Field(min_length=1, max_length=MAX_BLOCKS)]] = Field(min_length=1, max_length=MAX_ROWS)


class Dataset(_Model):
    """A dataset: exactly one SELECT query, plus how its data sheet looks."""
    sql: str
    sheet: SheetName | None = None  # default: "Daten <name>" (locale de)
    total: bool = False  # totals row with SUM formulas below the number columns
    highlight: dict[str, Highlight] = Field(default_factory=dict, max_length=30)  # column → highlight


class Spec(_Model):
    title: str
    theme: str = "corporate"
    locale: Literal["de", "en"] = "de"
    currency: Currency = "EUR"  # only how amounts are shown, nothing is converted
    sources: dict[str, Source] = Field(min_length=1, max_length=MAX_ITEMS)
    datasets: dict[str, Dataset] = Field(min_length=1, max_length=MAX_ITEMS)
    sheets: list[Sheet] = Field(default_factory=list, max_length=MAX_SHEETS)  # empty: data sheets only (beautify_workbook)

    @field_validator("datasets", mode="before")
    @classmethod
    def _plain_sql(cls, datasets):
        """Short form: name → SQL text."""
        if isinstance(datasets, dict):
            return {name: {"sql": d} if isinstance(d, str) else d for name, d in datasets.items()}
        return datasets

    @field_validator("theme")
    @classmethod
    def _theme(cls, name):
        if name not in themes.available():
            raise ValueError(f"Theme '{name}' does not exist. Available: {', '.join(themes.available())}")
        return name

    @model_validator(mode="after")
    def _names_and_references(self):
        for name in [*self.sources, *self.datasets]:
            if not _NAME.fullmatch(name):
                raise ValueError(f"Name '{name}': a–z, 0–9, _ (no leading digit), at most 24 characters")
        if both := set(self.sources) & set(self.datasets):
            raise ValueError(f"Name used as both source and dataset: {', '.join(sorted(both))}")
        tables: dict[str, Table] = {}  # in reading order: a chart needs its table before it
        for sheet in self.sheets:
            for block in (b for row in sheet.rows for b in row):
                if block.chart:
                    _check_chart(block.chart, tables)
                    continue
                used = [block.kpi.data] if block.kpi else [v.data for v in block.table.values if v.data]
                for data in used:
                    if data not in self.datasets:
                        raise ValueError(f"Dataset '{data}' missing under datasets")
                if block.table and block.table.id:
                    if block.table.id in tables:
                        raise ValueError(f"Duplicate table id '{block.table.id}'")
                    tables[block.table.id] = block.table
        names = [s.name for s in self.sheets] + [d.sheet for d in self.datasets.values() if d.sheet]
        if len({n.casefold() for n in names}) != len(names):
            raise ValueError("Duplicate sheet name (Excel ignores case)")
        return self


def _check_chart(chart: Chart, tables: dict[str, Table]) -> None:
    if chart.table not in tables:
        raise ValueError(f"Chart: table with id '{chart.table}' must come before the chart. "
                         f"Available: {', '.join(tables) or 'no table with id'}")
    labels = [v.label for v in tables[chart.table].values]
    for label in [*(chart.values or []), *([chart.line] if chart.line else [])]:
        if label not in labels:
            raise ValueError(f"Chart: column '{label}' missing in table '{chart.table}'. Available: {', '.join(labels)}")


def parse_spec(text: str) -> Spec:
    if len(text) > MAX_TEXT:
        raise ToolError(f"Description too long (at most {MAX_TEXT} characters)")
    try:
        depth = 0
        for event in yaml.parse(text, Loader=yaml.SafeLoader):  # anchors multiply content (YAML bomb)
            if isinstance(event, yaml.AliasEvent) or getattr(event, "anchor", None):
                raise ToolError("YAML: anchors and aliases (& and *) are not allowed")
            depth += isinstance(event, yaml.CollectionStartEvent) - isinstance(event, yaml.CollectionEndEvent)
            if depth > MAX_DEPTH:  # deep brackets took minutes or ended in a RecursionError
                raise ToolError(f"YAML nested too deeply (at most {MAX_DEPTH} levels)")
        data = yaml.safe_load(text)  # data only: tags like !!python/object are refused
    except yaml.YAMLError as e:
        raise ToolError(f"YAML not readable: {e}") from e
    if not isinstance(data, dict):
        raise ToolError("YAML must be a mapping (title:, sources:, datasets:, sheets:)")
    try:
        return Spec.model_validate(data)
    except ValidationError as e:
        lines = [f"- {'.'.join(map(str, err['loc'])) or 'description'}: {err['msg'].removeprefix('Value error, ')}"
                 for err in e.errors()]
        if any(err["loc"][:1] == ("datasets",) and not set(err["loc"][2:3]) & {"sheet", "total", "highlight"}
               for err in e.errors()):
            lines.append('Hint: write SQL in block style (one "name: SELECT …" per line), not in { } – there '
                         "commas separate the entries.")
        raise ToolError("Report description is invalid:\n" + "\n".join(lines)) from e


REFERENCE = """Report description (YAML) for build_report.

- title: title at the top of every report sheet.
- theme: corporate (default), emerald or minimal. locale: de (default) or en – labels, date and number format.
- currency: EUR (default) or any other ISO code (USD, CHF, JPY …) – symbol and decimals of amounts (format currency);
  nothing is converted. A currency in the column name wins (amount_usd, "Amount GBP"; where the code may mean
  something else, put it in brackets: "Q1 (SEK)"). If cells or texts of a source are in another currency, or in one that its symbol
  leaves open ($, kr, ¥, Rs), build_report says so in notes. Never add up different
  currencies: separate them or convert them in the SQL (join a source with exchange rates).
- sources: name → file (absolute path in an approved folder), with sheet if the file has several sheets, optional
  header_row and locale (de, en-GB or en-US: how the file writes numbers and dates as text – give the same one as in
  open_sources). Read as with open_sources; the name is the SQL table. Tables and datasets from the session
  (open_sources, define_dataset) do not apply here – the report reads its sources itself.
- datasets: name → exactly one SELECT query over the sources (and earlier datasets). Each dataset becomes a
  visible data sheet ("Daten <name>", locale en: "Data <name>") at the end of the workbook; every number in the
  report is a formula on these sheets. You choose column names in the SQL (AS); the header of a table is the name of
  the by column (all in lower case: land_code becomes "Land code").
  Long form (in block style, see ist in the example): sql, plus optional sheet (name of the data sheet), total: true
  (totals row below number columns, not percentages and rates) and highlight (column → data_bar or negative_red) – this is also how
  beautify_workbook describes a styled file.
- sheets: list of report sheets (may be missing – then the workbook contains only data sheets); rows is a list of
  rows, each row a list of blocks side by side.
  - kpi: tile with one figure over a whole dataset: label, data, column, agg.
  - table: summary per value of the column by (present in all datasets used), with a totals row (total).
    values: columns of the summary, each with label and either data + column + agg or expr – a calculation from
    columns before it in the same row: [label], numbers, + - * / and parentheses, e.g. "[Ist] / [Plan] - 1".
    At least one column comes from data. sort: name (A–Z, default), value (first column from data, largest first)
    or source (order in the dataset – e.g. months Jan to Dec). id (optional): name for charts.
  - chart: chart from a table with id that comes before it: table (id), type (column, bar, line, pie, combo),
    values (columns; if omitted all from data except line, for pie the first), line (for combo: column as a line on the
    secondary axis), title (optional). A chart takes up about """ + "{} columns × {} rows".format(*charts.SPAN) + """.
- agg: sum (default), avg, count (number of rows, without column), min, max. sum/avg need numbers, min/max numbers
  or dates.
- format (optional): currency, int, number, percent, delta_pct (+12.3 % / red when negative), id, date, text.
  percent and delta_pct expect fractions (0.25 = 25 %). If omitted, detected from column name and values.

Rules imposed by Excel (otherwise build_report stops with a message):
- Categories (values of by) have the same type in all datasets of a table (text, number, date, timestamp,
  boolean – otherwise align them in the SQL with CAST). Text categories must not differ only in case, must not look
  like a number, date or time ("01", "2026-01", "Jan 2026", "12:30" – then use a number or date in the SQL), must
  not be a boolean ("TRUE", "falsch"), must not be empty and must be at most 254 characters long, of which
  ~ * ? count twice. Rows without a category (NULL) do not appear in the table and do not count in the totals row either.
- Dates before 1900 become text on the data sheet, with a note; min, max and by refuse such a column (leave them out in the SQL).
- Number columns without infinity/NaN (catch them in the SQL); text over """ + f"{util.MAX_TEXT:,}" + """ characters is truncated.
- Labels and titles without "!" (Excel would read them as a cell reference).
- After the build, LibreOffice recalculates every formula; if one differs from SQL, the old report stays in place.
  Without LibreOffice only the structure is checked (check.recalculated: false).

YAML: SQL in block style (one "name: SELECT …" per line), not in { } – there commas separate the entries. Put texts
containing : , [ ] { } # & * ! | > ' " % @ or starting with - in quotes. No anchors (& and *).
""" + f"""Limits: {MAX_TEXT:,} characters, {MAX_ITEMS} sources and datasets, {MAX_SHEETS} sheets, {MAX_ROWS} rows per sheet, \
{MAX_BLOCKS} blocks per row,
{MAX_VALUES} columns per table, names of sources and datasets at most 24 characters.
""" + """
Example:
```yaml
title: Plan/Ist 2026
theme: corporate
locale: de
sources:
  crm: {path: /Pfad/zur/Freigabe/crm_export.xlsx}
  planung: {path: /Pfad/zur/Freigabe/planung_2026.xlsx, sheet: Plan}
datasets:
  ist:
    sql: SELECT region, produkt, umsatz_netto FROM crm
    total: true
    highlight: {umsatz_netto: data_bar}
  plan: SELECT region, monat, plan FROM (UNPIVOT planung ON COLUMNS(* EXCLUDE (region)) INTO NAME monat VALUE plan)
sheets:
  - name: Übersicht
    rows:
      - - kpi: {label: Umsatz Ist, data: ist, column: umsatz_netto}
        - kpi: {label: Plan, data: plan, column: plan}
        - kpi: {label: Aufträge, data: ist, agg: count}
      - - table:
            id: regionen
            by: region
            values:
              - {label: Plan, data: plan, column: plan}
              - {label: Ist, data: ist, column: umsatz_netto}
              - {label: Abw. %, expr: "[Ist] / [Plan] - 1", format: delta_pct}
        - chart: {table: regionen, type: combo, values: [Plan, Ist], line: Abw. %}
      - - table:
            id: monate
            by: monat
            sort: source
            values:
              - {label: Plan, data: plan, column: plan}
        - chart: {table: monate, type: line, title: Plan je Monat}
      - - table:
            id: produkte
            by: produkt
            values:
              - {label: Aufträge, data: ist, agg: count}
              - {label: Ø Umsatz, data: ist, column: umsatz_netto, agg: avg}
        - chart: {table: produkte, type: pie, values: [Aufträge], title: Aufträge je Produkt}
```
"""
