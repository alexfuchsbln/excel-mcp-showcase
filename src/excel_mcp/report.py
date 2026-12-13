"""Build, check, preview and print a report: description → Excel workbook with formulas in <approved folder>/Ausgabe/.

Flow: read the sources afresh (own catalog, independent of the session) → datasets via SQL → write the workbook
(writer.py) → check formula = SQL and data sheets → only then does the new report replace the old one.
Preview and PDF always come from a fresh build in a temporary folder – LibreOffice only gets such a workbook.
"""
from __future__ import annotations

import tempfile
from contextlib import contextmanager
from pathlib import Path

import pandas as pd

from . import access, doubts, formats, money, pdf, reader, table, validate
from .catalog import MAX_ROWS, Catalog
from .clean import marks_of
from .doubts import Doubt
from .spec import Spec
from .util import ToolError, named_currency, unique_headers, unsure_codes
from .writer import Writer


def build(spec: Spec, target: Path, text: str, checked: list[Path] | None = None) -> dict:
    """Builds the report at target (checked via access.output) and puts the description next to it – only if the
    check formula = SQL passes. checked collects the checked source files, even if the build fails."""
    writer = _writer(spec, [] if checked is None else checked)
    if not validate.soffice():
        writer.doubts.append(("Report", doubts.NOT_RECALCULATED))
    with access.replacing(target) as tmp:
        writer.write(tmp)
        check = _with_data(validate.compare(tmp, writer.expected), tmp, writer)
        if not check["ok"]:
            problems = (check["errors"] + check["mismatches"])[:10]
            raise ToolError("Check formula = SQL failed, report not written:\n" + "\n".join(problems))
    with access.replacing(target.with_suffix(".yaml")) as tmp:
        tmp.write_text(f"{access.YAML_MARKER}\n{access.without_marker(text)}\n", encoding="utf-8")
    if target.with_suffix(".pdf").exists():
        writer.notes.append(f"{target.with_suffix('.pdf').name} still shows the old state – call export_pdf again")
    return {"sheets": writer.sheet_names, "check": check, "notes": writer.notes}


def check(spec: Spec, target: Path, checked: list[Path]) -> dict:
    """Is the report still current? New categories show up as missing formulas, changed numbers as mismatches."""
    with _fresh(spec, checked) as (_, writer):
        return _current(target, writer)


def preview(spec: Spec, target: Path, sheet: str | None, checked: list[Path]) -> tuple[bytes, str, list[str], list[str]]:
    """PNG of a sheet (freshly built), plus sheet, all sheets and notes. Of data sheets and tables only the first
    MAX_ROWS rows: the AI never sees more rows at once than with query."""
    with _fresh(spec, checked, MAX_ROWS) as (path, writer):
        names = writer.sheet_names  # only the build knows whether there is a notes sheet
        sheet = sheet or names[0]
        if sheet not in names:
            raise ToolError(f"Sheet '{sheet}' missing. Available: {', '.join(names)}")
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
    """Read sources like open_sources (each file once), create datasets as views. Into the notes and onto the notes sheet:
    what may have changed numbers while reading (doubts.py) and currencies of the sources that the report does not show.
    visible_rows: see Writer (preview)."""
    catalog, notes, found, amounts = Catalog(), [], [], set()  # found: (source, SQL name, header, mark, in the name?)
    said: list[tuple[str, Doubt]] = []  # with the source
    places = {name: Path(src.path).name + (f" · {src.sheet}" if src.sheet else "") for name, src in spec.sources.items()}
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
        df, _, log = table.build(rows, src.header_row, src.locale, (currencies or {}).get(src.sheet or next(iter(sheets))))
        said += [(name, line) for line in log if isinstance(line, Doubt)]
        if path.suffix.lower() == ".xls":
            said.append((name, reader.XLS_NOTE))
        for sql, header in catalog.add_table(name, df).items():
            named = named_currency(header)
            marks = {named} if named else marks_of(header, log)
            codes = [c for c in unsure_codes(header) if not marks and pd.api.types.is_numeric_dtype(df[header])]
            if marks or spec.currency in codes:
                amounts |= {sql, header.lower()}
            found += [(name, sql, header, mark, bool(named)) for mark in sorted(marks)]
            found += [(name, sql, header, code, None) for code in codes if code != spec.currency]
        if currencies is None and "currency" not in spec.model_fields_set:
            notes.append(f"Source '{name}': currency formats cannot be read from {path.suffix} files – the report shows "
                         f"{spec.currency}; set currency")
    for name, dataset in spec.datasets.items():
        catalog.define(name, dataset.sql)
    writer = Writer(spec, catalog, amounts, visible_rows)
    said += _foreign(found, spec.currency, {c: named_currency(c) for columns in writer.columns.values() for c in columns}, catalog)
    if spec.locale == "en" and "currency" not in spec.model_fields_set:
        notes.append("currency is not set – amounts are shown in EUR")
    writer.notes += [f"Source '{source}': {doubt}" for source, doubt in said] + notes
    writer.doubts += [(places[source], doubt) for source, doubt in said]  # for people: file instead of the name in the spec
    return writer


def _foreign(found: list[tuple], currency: str, shown: dict[str, str | None], catalog: Catalog) -> list[tuple[str, Doubt]]:
    """(source, doubt) for amounts of the sources that the report shows in another currency. shown: its columns → currency in the name."""
    others: dict[tuple[str, str], list[str]] = {}
    said = []
    for source, sql, header, mark, named in found:
        if money.fits(mark, currency) or any(code and money.fits(mark, code) and (named or catalog.sql_name(c).startswith(sql))
                                             for c, code in shown.items()):
            continue
        if named is None:
            said.append((source, Doubt(
                f"'{header}' is not shown in {mark}, which may mean something else – if it is the currency, name the column "
                f'"… ({mark})" in the SQL',
                de=f"'{header}': {mark} kann eine Währung sein – der Report zeigt sie nicht an",
                en=f"'{header}': {mark} may be a currency – the report does not show it")))
        else:
            others.setdefault((source, mark), []).append(header)
    for (source, mark), headers in others.items():
        columns = ", ".join(headers[:5])
        said.append((source, Doubt(
            f"amounts in {mark} ({columns}), but the report shows {currency} – set currency{money.choices(mark)}, put {mark} into "
            "the column name or convert in the SQL",
            de=f"Beträge in {mark} ({columns}), der Report zeigt {currency} – richtig nur, wenn sie umgerechnet wurden",
            en=f"amounts in {mark} ({columns}), but the report shows {currency} – right only if they were converted")))
    return said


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
