"""Build, check, preview and print a report: description → Excel workbook with formulas in <approved folder>/Ausgabe/.

Flow: read the sources afresh (own catalog, independent of the session) → datasets via SQL → write the workbook
(writer.py) → check formula = SQL and data sheets → only then does the new report replace the old one.
Preview and PDF always come from a fresh build in a temporary folder – LibreOffice only gets such a workbook.
"""
from __future__ import annotations

from contextlib import contextmanager
from pathlib import Path

import pandas as pd

from . import access, doubts, money, pdf, validate
from .catalog import MAX_ROWS, Catalog
from .doubts import Doubt
from .source import File
from .spec import Spec
from .util import ToolError, column_kind, named_currency, temporary_folder, unique_headers
from .writer import Writer


def build(spec: Spec, target: Path, text: str, checked: list[Path] | None = None) -> dict:
    """Builds the report at target (checked via access.output) and its description next to it – both or none, and
    only if the check formula = SQL passes. checked collects the checked source files, even if the build fails."""
    writer = _writer(spec, [] if checked is None else checked)
    if not validate.soffice():
        writer.doubts.append(("Report", doubts.NOT_RECALCULATED))
    with access.replacing(target, target.with_suffix(".yaml")) as (tmp, description):
        writer.write(tmp)
        check = _with_data(validate.compare(tmp, writer.expected, slack=writer.slack), tmp, writer)
        if not check["ok"]:
            problems = (check["errors"] + check["mismatches"])[:10]
            raise ToolError("Check formula = SQL failed, report not written:\n" + "\n".join(problems))
        description.write_text(f"{access.YAML_MARKER}\n{access.without_marker(text)}\n", encoding="utf-8")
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
    catalog, notes, found = Catalog(), [], []  # found: (source, SQL name, header, mark, in the name?)
    said: list[tuple[str, Doubt]] = []  # with the source
    unknown: dict[str, list[str]] = {}  # source → headers of amounts without a currency in the file
    amounts: dict[str, dict[str, tuple[str, str]]] = {}  # source → SQL name and header (lower case) of its amounts → both
    others: dict[str, dict[str, tuple[str, str]]] = {}  # … of its other columns → both
    places = {name: Path(src.path).name + (f" · {src.sheet}" if src.sheet else "") for name, src in spec.sources.items()}
    files: dict[Path, File] = {}
    for name, src in spec.sources.items():
        path = access.source(src.path)
        checked.append(path)
        file = files[path] = files.get(path) or File(path)
        sheets = file.sheets
        if src.sheet and src.sheet not in sheets:
            raise ToolError(f"Source '{name}': sheet '{src.sheet}' missing in {path.name}. Available: {', '.join(sheets)}")
        if not src.sheet and len(sheets) > 1:
            raise ToolError(f"Source '{name}': {path.name} has several sheets – set sheet ({', '.join(sheets)})")
        df, _, read = file.table(src.sheet or next(iter(sheets)), src.header_row, src.locale)
        said += [(name, line) for line in read if isinstance(line, Doubt)]
        for sql, header in catalog.add_table(name, df).items():
            named = named_currency(header)
            marks = {named} if named else read.marks.get(header, set())
            codes = read.codes.get(header, [])
            unnamed = header in read.unnamed
            if unnamed:
                unknown.setdefault(name, []).append(header)
            kept = amounts if marks or unnamed or spec.currency in codes else others
            columns = kept.setdefault(name, {})
            columns[sql] = sql, header
            columns.setdefault(header.lower(), (sql, header))  # not over the SQL name of another column
            if (year := header.removesuffix(".0")) not in df.columns:
                columns.setdefault(year.lower(), (sql, header))  # beautify.py shows 2026.0 as 2026
            found += [(name, sql, header, mark, bool(named)) for mark in sorted(marks)]
            found += [(name, sql, header, code, None) for code in codes if code != spec.currency]
        if file.formats is None and "currency" not in spec.model_fields_set:
            notes.append(f"Source '{name}': currency formats cannot be read from {path.suffix} files – the report shows "
                         f"{spec.currency}; set currency")
    for name, dataset in spec.datasets.items():
        catalog.define(name, dataset.sql)
    used = _used(spec, catalog)
    sources = {name: read or set(spec.sources) for name, read in used.items()}
    writer = Writer(spec, catalog, {name: {c for s in read for c in amounts.get(s, ())} for name, read in sources.items()}, sources,
                    visible_rows)
    said += _mixed(writer, used, others)
    said += _foreign(found, spec.currency, {c: named_currency(c) for columns in writer.columns.values() for c in columns}, catalog)
    # A currency in the spec settles it – but beautify.py also sets one, if other amounts of the file have it
    marked = {spec.sources[source].path for source, *_, named in found if named is False}
    for source, headers in unknown.items():
        if "currency" not in spec.model_fields_set or spec.sources[source].path in marked:
            columns = ", ".join(headers[:5]) + (" …" if len(headers) > 5 else "")
            said.append((source, Doubt(
                f"the file names no currency for amounts ({columns}), Excel shows that of the computer there – ask the user whether the "
                "one in the report is right",
                de=f"die Datei nennt für Beträge keine Währung ({columns}), Excel zeigt dort die des Computers – bitte prüfen, ob die im "
                   "Report stimmt",
                en=f"the file names no currency for amounts ({columns}), Excel shows that of the computer there – please check whether "
                   "the one in the report is right")))
    if spec.locale == "en" and "currency" not in spec.model_fields_set:
        notes.append("currency is not set – amounts are shown in EUR")
    writer.notes += [f"Source '{source}': {doubt}" for source, doubt in said] + notes
    writer.doubts += [(places[source], doubt) for source, doubt in said]  # for people: file instead of the name in the spec
    return writer


def _used(spec: Spec, catalog: Catalog) -> dict[str, set[str] | None]:
    """Dataset → the sources it reads, also through other datasets; None: unknown."""
    used: dict[str, set[str] | None] = {}
    sources = {name.lower(): {name} for name in spec.sources}
    for name, dataset in spec.datasets.items():  # a dataset can only read those before it
        known = sources | {n.lower(): read for n, read in used.items()}
        read = [known[n] for n in catalog.sources(dataset.sql) or () if n in known]
        used[name] = set().union(*read) if read and None not in read else None
    return used


def _mixed(writer: Writer, used: dict[str, set[str] | None], others: dict) -> list[tuple[str, Doubt]]:
    """(source, doubt) for columns shown as amounts only because another source of the same dataset writes amounts there."""
    said = []
    for data, sources in used.items():
        shown = []
        for j, column in enumerate(writer.columns[data]):
            if column.lower() in writer.amounts[data]:
                values = [r[j] for r in writer.rows[data]]
                if writer.kind(data, column, values) == "currency" != column_kind(column, pd.Series(values, dtype=object)):
                    shown.append(column)
        for source in sorted(sources or ()):
            known = others.get(source, {})
            columns = {c: known[c.lower()][0] for c in shown if c.lower() in known}
            for column in writer.catalog.depends(data, columns, source) if columns else ():
                header = known[column.lower()][1]
                said.append((source, Doubt(
                    f"'{header}' has no currency here, but '{data}' shows '{column}' as an amount because of another source – if "
                    "they are not amounts, give them another name in the SQL",
                    de=f"'{header}' steht hier ohne Währung, '{data}' zeigt die Spalte wegen einer anderen Quelle als Betrag – "
                       "es können auch Stückzahlen sein",
                    en=f"'{header}' has no currency here, '{data}' shows the column as an amount because of another source – they "
                       "may be counts")))
    return said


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
    with temporary_folder() as tmp:
        path = tmp / "report.xlsx"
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
    return _with_data(validate.compare(target, writer.expected, stored=True, slack=writer.slack), target, writer)
