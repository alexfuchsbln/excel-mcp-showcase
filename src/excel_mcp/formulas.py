"""Formulas for the report – formulas are created only here, along with the SQL that yields their expected values.

Aggregations reference the data sheets with fixed A1 ranges (no structured table references: LibreOffice does not
recalculate them reliably). A text category is passed as an exact criterion ("="& with * ? ~ escaped) so Excel
does not read it as a pattern or comparison; number, date and boolean as the cell itself – via text Excel would
lose digits (15) and seconds. Computed columns are parsed by a small parser (no eval): only [column], numbers,
+ - * / and parentheses; formula and expected value come from the same syntax tree.
"""
from __future__ import annotations

import math
import re
from collections.abc import Collection
from dataclasses import dataclass

from xlsxwriter.utility import quote_sheetname, xl_col_to_name

from .util import ToolError, to_excel

IFS = {"sum": "SUMIFS", "avg": "AVERAGEIFS", "count": "COUNTIFS", "min": "MINIFS", "max": "MAXIFS"}
WHOLE = {"sum": "SUM", "avg": "AVERAGE", "min": "MIN", "max": "MAX"}
MAX_EXPR = 200  # characters per expression
_TOKEN = re.compile(r"\s*(?:\[([^\[\]]+)\]|(\d+(?:\.\d+)?)|([-+*/()]))")
_RANK = {"+": 1, "-": 1, "*": 2, "/": 2}


@dataclass
class DataRange:
    """A data sheet: name, columns (order = columns A, B, …), number of data rows (header in row 1)."""
    sheet: str
    columns: list[str]
    rows: int

    def column(self, name: str) -> str:
        letter = xl_col_to_name(self.columns.index(name))
        return f"{quote_sheetname(self.sheet)}!${letter}$2:${letter}${self.rows + 1}"


# ----------------------------------------------------------- matching SQL
def quote(name: str) -> str:
    """SQL identifier, safely quoted."""
    return '"' + name.replace('"', '""') + '"'


def measure(agg: str, column: str | None) -> str:
    """The same aggregation in SQL – yields the expected values."""
    return "count(*)" if agg == "count" else f"{agg}({quote(column)})"


def excel_value(agg: str, value):
    """What Excel computes without values: SQL returns NULL, SUMIFS/MINIFS/MAXIFS 0, AVERAGE with IFERROR empty."""
    if value is not None:
        return value
    return "" if agg == "avg" else 0


# --------------------------------------------------------------- formulas
def _exact(cell: str) -> str:
    """Criterion "exactly this value": = in front, wildcards * ? ~ escaped."""
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({cell},"~","~~"),"*","~*"),"?","~?")'


def _wrap(agg: str, formula: str) -> str:
    return f'=IFERROR({formula},"")' if agg == "avg" else f"={formula}"  # empty instead of #DIV/0!


def grouped(agg: str, data: DataRange, column: str | None, by: str, criteria: str, text: bool) -> str:
    """Value for one category (criteria: cell with the category, e.g. $A5; text: is the category text?)."""
    criteria = _exact(criteria) if text else criteria
    if agg == "count":
        return f"=COUNTIFS({data.column(by)},{criteria})"
    return _wrap(agg, f"{IFS[agg]}({data.column(column)},{data.column(by)},{criteria})")


def overall(agg: str, data: DataRange, column: str | None) -> str:
    """Value over the whole dataset (KPI); count is the number of rows."""
    if agg == "count":
        return f"=ROWS({data.column(data.columns[0])})"
    return _wrap(agg, f"{WHOLE[agg]}({data.column(column)})")


def total(agg: str, data: DataRange, column: str, by: str) -> str:
    """Avg/min/max of the totals row: over the same rows as the table, i.e. only rows with a category."""
    return _wrap(agg, f'{IFS[agg]}({data.column(column)},{data.column(by)},"<>")')


def column_sum(column: str, first_row: int, last_row: int) -> str:
    """Sum of the cells above (rows 1-based as in Excel)."""
    return f"=SUM({column}{first_row}:{column}{last_row})"


# -------------------------------------------------------- computed columns
def _error(expr: str) -> ToolError:
    return ToolError(f"Expression '{expr[:80]}': only [column], numbers, + - * / and parentheses are allowed")


def parse(expr: str, names: Collection[str]) -> tuple:
    """Syntax tree: ("col", name) | ("num", value) | ("neg", node) | (op, left, right)."""
    if not expr.strip() or len(expr) > MAX_EXPR:
        raise _error(expr)
    tokens, pos = [], 0
    while pos < len(expr.rstrip()):
        m = _TOKEN.match(expr, pos)
        if not m:
            raise _error(expr)
        tokens.append(m.groups())
        pos = m.end()
    i = 0

    def peek():
        return tokens[i][2] if i < len(tokens) else None

    def binary(next_level, ops):
        nonlocal i
        node = next_level()
        while peek() in ops:
            op = peek()
            i += 1
            node = (op, node, next_level())
        return node

    def factor():
        nonlocal i
        if i >= len(tokens):
            raise _error(expr)
        name, number, op = tokens[i]
        i += 1
        if name is not None:
            if name not in names:
                raise ToolError(f"Expression '{expr}': column [{name}] does not exist here. Possible: {', '.join(names)}")
            return ("col", name)
        if number is not None:
            return ("num", float(number))
        if op in ("+", "-"):
            node = factor()
            return ("neg", node) if op == "-" else node
        if op == "(":
            node = sum_()
            if peek() != ")":
                raise _error(expr)
            i += 1
            return node
        raise _error(expr)

    def sum_():
        return binary(lambda: binary(factor, ("*", "/")), ("+", "-"))

    tree = sum_()
    if i != len(tokens):
        raise _error(expr)
    return tree


def _render(node: tuple, cells: dict[str, str], rank: int = 0, right: bool = False) -> str:
    kind = node[0]
    if kind == "col":
        return cells[node[1]]
    if kind == "num":
        return str(int(node[1])) if node[1].is_integer() else repr(node[1])
    if kind == "neg":
        return "-" + _render(node[1], cells, 3)
    own = _RANK[kind]
    text = _render(node[1], cells, own) + kind + _render(node[2], cells, own, right=True)
    return f"({text})" if own < rank or (right and own == rank) else text


def expression(expr: str, cells: dict[str, str]) -> str:
    """[Ist] / [Plan] - 1 → =IFERROR(C5/B5-1,"") with cells: column name → cell in the same row."""
    return f'=IFERROR({_render(parse(expr, cells), cells)},"")'


class _Empty(Exception):
    """Excel returns an error that IFERROR turns into ""."""


def _value(node: tuple, values: dict) -> float:
    kind = node[0]
    if kind == "num":
        return node[1]
    if kind == "col":
        v = to_excel(values[node[1]])  # Decimal (DuckDB: 1.5) and dates compute as in Excel
        if v == "":
            raise _Empty
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            raise ToolError(f"Expression: column [{node[1]}] is not a number")
        return float(v)
    if kind == "neg":
        return -_value(node[1], values)
    a, b = _value(node[1], values), _value(node[2], values)
    if kind == "+":
        return a + b
    if kind == "-":
        return a - b
    if kind == "*":
        return a * b
    if b == 0:
        raise _Empty
    return a / b


def evaluate(expr: str, values: dict[str, float | str]) -> float | str:
    """Expected value as in Excel: division by 0, an empty cell or overflow yield "" like IFERROR."""
    try:
        result = _value(parse(expr, values), values)
    except _Empty:
        return ""
    return result if math.isfinite(result) else ""
