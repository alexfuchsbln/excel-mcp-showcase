"""Build, check, preview and print a report: description → Excel workbook with formulas in <approved folder>/Ausgabe/.

Flow: read the sources afresh (own catalog, independent of the session) → datasets via SQL → write the workbook
(writer.py) → check formula = SQL and data sheets → only then does the new report replace the old one.
Preview and PDF always come from a fresh build in a temporary folder – LibreOffice only gets such a workbook.
"""
from __future__ import annotations

import tempfile
from contextlib import contextmanager
from pathlib import Path

from . import access, formats, pdf, reader, table, validate
from .catalog import MAX_ROWS, Catalog
from .clean import AMBIGUOUS, converted_from
from .kinds import SYMBOLS, named_currency
from .spec import Spec
from .util import ToolError, unique_headers
from .writer import Writer, sheet_names


def build(spec: Spec, target: Path, text: str, checked: list[Path] | None = None) -> dict:
    """Builds the report at target (checked via access.output) and puts the description next to it – only if the
    check formula = SQL passes. checked collects the checked source files, even if the build fails."""
    writer = _writer(spec, [] if checked is None else checked)
    with access.replacing(target) as tmp:
        writer.write(tmp)
        check = _with_data(validate.compare(tmp, writer.expected), tmp, writer)
        if not check["ok"]:
            problems = (check["errors"] + check["mismatches"])[:10]
            raise ToolError("Check formula = SQL failed, report not written:\n" + "\n".join(problems))
    with access.replacing(target.with_suffix(".yaml")) as tmp:
        tmp.write_text(f"{access.YAML_MARKER}\n{access.without_marker(text)}\n", encoding="utf-8")
    return {"sheets": writer.sheet_names, "check": check, "notes": writer.notes}


def check(spec: Spec, target: Path, checked: list[Path]) -> dict:
    """Is the report still current? New categories show up as missing formulas, changed numbers as mismatches."""
    with _fresh(spec, checked) as (_, writer):
        return _current(target, writer)


def preview(spec: Spec, target: Path, sheet: str | None, checked: list[Path]) -> tuple[bytes, str, list[str], list[str]]:
    """PNG of a sheet (freshly built), plus sheet, all sheets and notes. Of data sheets and tables only the first
    MAX_ROWS rows: the AI never sees more rows at once than with query."""
    names = sheet_names(spec)
    sheet = sheet or names[0]
    if sheet not in names:  # before the build
        raise ToolError(f"Sheet '{sheet}' missing. Available: {', '.join(names)}")
    with _fresh(spec, checked, MAX_ROWS) as (path, writer):
        notes = writer.notes + ([] if _current(target, writer)["ok"] else [
            "the report file no longer matches today's sources – the preview shows today's state; "
            "rebuild with build_report"])
        data = next((n for n, r in writer.ranges.items() if r.sheet == sheet), None)
        if data and len(writer.rows[data]) > MAX_ROWS:
            notes.append(f"only the first {MAX_ROWS} of {len(writer.rows[data])} rows – more via query")
        image, more = pdf.preview(path, len(names), names.index(sheet), writer.texts["office"])
    return image, sheet, names, notes + more


def export_pdf(spec: Spec, target: Path, checked: list[Path]) -> Path:
    """<name>.pdf next to the report, from a fresh build – only if the report is still current, so PDF and Excel
    file show the same numbers."""
    out = target.with_suffix(".pdf")
    access.replaceable(out)  # before the LibreOffice run
    with _fresh(spec, checked) as (path, writer):
        if not _current(target, writer)["ok"]:
            raise ToolError(f"'{target.name}' no longer matches today's sources – rebuild with build_report first")
        pdf.export(path, out, writer.texts["office"])
    return out


def _writer(spec: Spec, checked: list[Path], visible_rows: int | None = None) -> Writer:
    """Read sources like open_sources (each file once), create datasets as views. Into the notes: ambiguous columns and
    currencies of the sources that the report does not show.
    visible_rows: see Writer (preview)."""
    catalog, notes, found = Catalog(), [], {}  # found: (source, currency, in the name?) → columns
    files: dict[Path, tuple] = {}  # sheets and currencies of the cell formats
    for name, src in spec.sources.items():
        path = access.source(src.path)
        checked.append(path)
        sheets, currencies = files[path] = files.get(path) or (reader.read(path), formats.currencies(path))
        if src.sheet and src.sheet not in sheets:
            raise ToolError(f"Source '{name}': sheet '{src.sheet}' missing in {path.name}. Available: {', '.join(sheets)}")
        if not src.sheet and len(sheets) > 1:
            raise ToolError(f"Source '{name}': {path.name} has several sheets – set sheet ({', '.join(sheets)})")
        rows = sheets[src.sheet] if src.sheet else next(iter(sheets.values()))
        df, _, log = table.build(rows, src.header_row, src.locale)
        notes += [f"Source '{name}': {line}" for line in log if AMBIGUOUS in line]
        for column in df.columns:
            named = named_currency(column)
            line = next((line for line in log if line.startswith(f"'{column}': ")), "")
            if code := named or next((c for c in SYMBOLS if converted_from(c) in line), None):
                found.setdefault((name, code, bool(named)), []).append(column)
        for code in sorted(currencies or ()):
            found.setdefault((name, code, False), []).append("cell format")
        if currencies is None and "currency" not in spec.model_fields_set:
            notes.append(f"Source '{name}': currency formats cannot be read from {path.suffix} files – the report shows "
                         f"{spec.currency}; set currency")
        catalog.add_table(name, df)
    for name, dataset in spec.datasets.items():
        catalog.define(name, dataset.sql)
    writer = Writer(spec, catalog, visible_rows)
    shown = {spec.currency, *(named_currency(c) for columns in writer.columns.values() for c in columns)}
    notes += [f"Source '{name}': amounts in {code} ({', '.join(columns[:5])}), but the report shows {spec.currency} – set "
              f"currency, put {code} into the column name or convert in the SQL"
              for (name, code, named), columns in found.items() if code != spec.currency and not (named and code in shown)]
    if spec.locale == "en" and "currency" not in spec.model_fields_set:
        notes.append("currency is not set – amounts are shown in EUR")
    writer.notes += notes
    return writer


@contextmanager
def _fresh(spec: Spec, checked: list[Path], visible_rows: int | None = None):
    """Builds the report from today's sources into a temporary folder."""
    writer = _writer(spec, checked, visible_rows)
    with tempfile.TemporaryDirectory(prefix="excel-mcp-") as tmp:
        path = Path(tmp) / "report.xlsx"
        writer.write(path)
        yield path, writer


def _with_data(check: dict, path: Path, writer: Writer) -> dict:
    """Adds the data sheets to the check: cached values against the expected ones. Also runs at build time – so
    build and check never contradict each other."""
    tables = {r.sheet: (unique_headers(writer.columns[n]), writer.rows[n], n in writer.totals)
              for n, r in writer.ranges.items()}  # headers as data_sheet writes them
    if differences := validate.data_differences(path, tables):
        check["errors"] += differences
        check["ok"] = False
    return check


def _current(target: Path, writer: Writer) -> dict:
    """Does the existing report match today's sources? Its cached values – formulas and data sheets – against the
    fresh build, without LibreOffice."""
    return _with_data(validate.compare(target, writer.expected, stored=True), target, writer)
