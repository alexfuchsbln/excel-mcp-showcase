"""Data sheets: one Excel table per dataset with values only, optional totals row (SUM formulas) and highlights;
widths from the formatted values, printed one page wide, only the first rows in the preview."""
from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
from typing import TYPE_CHECKING

from xlsxwriter.utility import xl_col_to_name

from . import formulas
from .doubts import Doubt
from .kinds import KIND_TO_FORMAT, TEMPORAL, family, shown
from .util import ToolError, is_rate, maybe_rate, unique_headers

if TYPE_CHECKING:
    from .writer import Writer


def write(w: Writer, name: str) -> None:
    """Data sheet of dataset name at the end of the workbook."""
    dataset, columns, rows = w.spec.datasets[name], w.columns[name], w.rows[name]
    ws = w.wb.add_worksheet(w.ranges[name].sheet)
    w.page(ws, landscape=len(columns) > 6)
    ws.repeat_rows(0)
    headers = unique_headers(columns)  # SQL aliases: control characters or more than 255 characters broke the workbook
    ws.add_table(0, 0, len(rows), len(columns) - 1, {"columns": [{"header": c} for c in headers],
                                                     "style": w.theme["table_style"]})
    kinds, props = zip(*(_format(w, name, c, t, [r[j] for r in rows])
                         for j, (c, t) in enumerate(zip(columns, w.types[name], strict=True))), strict=True)
    for i, record in enumerate(rows, 1):
        for j, value in enumerate(record):
            w.write_value(ws, i, j, value, **props[j])
    totals = _total(w, ws, name, kinds, props) if dataset.total else {}
    for column, kind in dataset.highlight.items():
        _highlight(w, ws, name, column, kind)
    if w.visible_rows is not None:  # preview: only the first data rows, the totals row stays visible
        for r in range(w.visible_rows + 1, len(rows) + 1):
            ws.set_row(r, None, None, {"hidden": True})
    for j, column in enumerate(columns):  # autofit measures numbers without format ("21000" instead of "21.000,00 €")
        number_format = props[j].get("num_format", "")
        widest = max((len(displayed(v, number_format)) for v in [*(r[j] for r in rows), totals.get(j)]), default=0)
        ws.set_column(j, j, min(60, max(len(column) + 3, widest + 2)))  # header: room for the filter button
    ws.freeze_panes(1, 0)


def _format(w: Writer, name: str, column: str, sql_type: str, values: list) -> tuple[str | None, dict]:
    """Kind of a column (currency, int, … or None for text) and its cell format."""
    kind = KIND_TO_FORMAT.get(w.kind(name, column, values))
    if kind is None and family(sql_type) == "number":
        kind = "number"
    if kind and kind != "date":
        return kind, {"num_format": w.number_format(kind, column)}
    return kind, {} if family(sql_type) in TEMPORAL else {"indent": 1}  # keep text from sticking to numbers


def _rate_in_source(w: Writer, name: str, column: str) -> bool:
    """Percentages or rates by the header in the source? The SQL name has lost the %."""
    sources = [s for s in w.sources[name] if is_rate(w.catalog.originals[s].get(column.lower(), ""))]
    return bool(sources) and w.catalog.holds(name, column, sources)


def _total(w: Writer, ws, name: str, kinds: tuple, props: tuple) -> dict[int, object]:
    """Totals row below the table: SUM over the number columns (not IDs, percentages, rates, dates). Expected is the exact
    sum of the SQL rows, as LibreOffice computes it. Returns column → content (for the column width)."""
    columns, last = w.columns[name], len(w.rows[name])
    numbers = [j for j in range(len(columns)) if kinds[j] in ("currency", "int", "number")]
    rates = [j for j in numbers if is_rate(columns[j]) or _rate_in_source(w, name, columns[j])]
    maybe = [j for j in numbers if j not in rates and kinds[j] != "currency" and maybe_rate(columns[j], [r[j] for r in w.rows[name]])]
    summed = [j for j in numbers if j not in rates and j not in maybe]
    if rates:
        w.notes.append(f"Dataset '{name}': percentages and rates are not added up ({', '.join(columns[j] for j in rates)})")
    if maybe:
        listed = ", ".join(f"'{columns[j]}'" for j in maybe)
        doubt = Doubt(
            f"no total for {listed}, as they may be percentages – if they are amounts, name the column so in the SQL, e.g. with (€)",
            de=f"keine Summe für {listed}, da es Prozentwerte sein können", en=f"no total for {listed}, as they may be percentages")
        w.notes.append(f"Dataset '{name}': {doubt}")
        w.doubts.append((w.ranges[name].sheet, doubt))
    if not summed:
        w.notes.append(f"Dataset '{name}': no number column – no totals row")
        return {}
    w.totals.add(name)
    top = {"bold": True, "top": 2, "top_color": w.theme["header_bg"]}
    label = next((j for j in range(len(columns)) if j not in summed), None)
    for j in range(len(columns)):  # line across the full width
        if j == label:
            ws.write_string(last + 1, j, w.texts["total"], w.fmt(**top, **props[j]))
        elif j not in summed:
            ws.write_blank(last + 1, j, None, w.fmt(**top))
    shown = {} if label is None else {label: w.texts["total"]}
    for j in summed:
        numbers = [float(r[j]) for r in w.rows[name] if r[j] is not None]
        size = formulas.add(map(abs, numbers))
        shown[j] = formulas.settled(formulas.add(numbers), size)
        w.formula(ws, last + 1, j, formulas.column_sum(xl_col_to_name(j), 2, last + 1), shown[j], size * formulas.DIGITS, **top, **props[j])
    return shown


def _highlight(w: Writer, ws, name: str, column: str, kind: str) -> None:
    """Conditional formatting on the data rows of a number column (no formula, only a comparison with 0)."""
    if family(w.check_column(name, column)) != "number":
        raise ToolError(f"highlight: column '{column}' in '{name}' contains no numbers")
    j, last = w.columns[name].index(column), len(w.rows[name])
    if kind == "data_bar":
        ws.conditional_format(1, j, last, j, {"type": "data_bar", "bar_color": w.theme["accents"][2],
                                              "bar_solid": True})
    else:  # negative_red
        red = w.wb.add_format({"font_color": "red"})  # like [Red] in delta_pct; without font (Excel rejects it)
        ws.conditional_format(1, j, last, j, {"type": "cell", "criteria": "<", "value": 0, "format": red})


def displayed(value, number_format: str) -> str:
    """Roughly how Excel displays a value – for the column width."""
    if value is None:
        return ""
    if isinstance(value, date):  # datetime included
        return "00.00.0000 00:00" if isinstance(value, datetime) and value.time() != datetime.min.time() else "00.00.0000"
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        return shown(value, number_format)
    return str(value)
