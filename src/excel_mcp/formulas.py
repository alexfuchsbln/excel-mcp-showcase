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
from collections.abc import Collection, Iterable
from dataclasses import dataclass

from xlsxwriter.utility import quote_sheetname, xl_col_to_name

from .util import ToolError, to_excel

IFS = {"sum": "SUMIFS", "avg": "AVERAGEIFS", "count": "COUNTIFS", "min": "MINIFS", "max": "MAXIFS"}
WHOLE = {"sum": "SUM", "avg": "AVERAGE", "min": "MIN", "max": "MAX"}
MAX_EXPR = 200  # characters per expression
_TOKEN = re.compile(r"\s*(?:\[([^\[\]]+)\]|(\d+(?:\.\d+)?)|([-+*/()]))")
DIGITS = 1e-15  # relative: a cell holds 16 digits, SQL a little more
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


def measure(agg: str, column: str | None, sql_type: str = "") -> str:
    """The same aggregation in SQL – yields the expected values. Floats are added up exactly like in LibreOffice (fsum, favg):
    amounts that cancel out were off by 1e-8 with sum."""
    if agg in ("sum", "avg") and sql_type in ("FLOAT", "DOUBLE"):
        agg = f"f{agg}"
    return "count(*)" if agg == "count" else f"{agg}({quote(column)})"


def magnitude(agg: str, column: str | None) -> str:
    """How large are the numbers behind a sum or an average, without their signs? 0 for the others. SQL to go with measure."""
    return f"coalesce(f{agg}(abs({quote(column)}::DOUBLE)), 0)" if agg in ("sum", "avg") else "0"


def overall_sql(agg: str, data: str, column: str | None, sql_type: str, by: str | None = None) -> str:
    """Value and magnitude over a whole dataset (overall); with by only over the rows with a category (total)."""
    return (f"SELECT {measure(agg, column, sql_type)}, {magnitude(agg, column)} FROM {quote(data)}"
            + (f" WHERE {quote(by)} IS NOT NULL" if by else ""))


def grouped_sql(agg: str, data: str, column: str | None, sql_type: str, by: str) -> str:
    """Category, value and magnitude for every category (grouped)."""
    return f"SELECT {quote(by)}, {measure(agg, column, sql_type)}, {magnitude(agg, column)} FROM {quote(data)} GROUP BY 1"


def add(numbers: Iterable) -> float:
    """Exact sum, as LibreOffice computes it; no finite number beyond the largest float (the check then names the cell)."""
    try:
        return math.fsum(numbers)
    except OverflowError:
        return math.inf
    except ValueError:  # inf - inf
        return math.nan


def settled(value, size: float):
    """A sum smaller than the rounding of its numbers is 0, as in LibreOffice: 1200.5 + 349.9 - 1550.4 is 2e-13 in binary.
    Never from 1e-6: 1e16 + 1.5 - 1e16 stays 1.5."""
    return 0 if isinstance(value, float) and abs(value) <= min(size * 2 ** -53, 1e-6) else value


def excel_value(agg: str, value, size: float = 0):
    """What the formulas yield: without values SQL returns NULL, SUMIFS 0, the others are empty. size: see magnitude."""
    if value is not None:
        return settled(value, size)
    return 0 if agg in ("sum", "count") else ""


# --------------------------------------------------------------- formulas
def _exact(cell: str) -> str:
    """Criterion "exactly this value": = in front, wildcards * ? ~ escaped."""
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({cell},"~","~~"),"*","~*"),"?","~?")'


def _wrap(agg: str, formula: str, count: str) -> str:
    """Empty without values, instead of #DIV/0! (avg) or 0 (min, max). count: formula for the number of values."""
    if agg == "avg":
        return f'=IFERROR({formula},"")'
    return f'=IF({count}=0,"",{formula})' if agg in ("min", "max") else f"={formula}"


def _where(agg: str, column: str, by: str, criteria: str) -> str:
    """Value over the rows whose category meets the criteria."""
    return _wrap(agg, f"{IFS[agg]}({column},{by},{criteria})", f'COUNTIFS({column},"<>",{by},{criteria})')


def grouped(agg: str, data: DataRange, column: str | None, by: str, criteria: str, text: bool) -> str:
    """Value for one category (criteria: cell with the category, e.g. $A5; text: is the category text?)."""
    criteria = _exact(criteria) if text else criteria
    if agg == "count":
        return f"=COUNTIFS({data.column(by)},{criteria})"
    return _where(agg, data.column(column), data.column(by), criteria)


def overall(agg: str, data: DataRange, column: str | None) -> str:
    """Value over the whole dataset (KPI); count is the number of rows."""
    if agg == "count":
        return f"=ROWS({data.column(data.columns[0])})"
    return _wrap(agg, f"{WHOLE[agg]}({data.column(column)})", f"COUNT({data.column(column)})")


def total(agg: str, data: DataRange, column: str, by: str) -> str:
    """Avg/min/max of the totals row: over the same rows as the table, i.e. only rows with a category."""
    return _where(agg, data.column(column), data.column(by), '"<>"')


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


def _render(node: tuple, cells: dict[str, str], rounded: tuple | None = None, rank: int = 0, right: bool = False) -> str:
    kind = node[0]
    if kind == "col":
        return cells[node[1]]
    if kind == "num":
        return str(int(node[1])) if node[1].is_integer() else repr(node[1])
    if kind == "neg":
        return "-" + _render(node[1], cells, rounded, 3)
    own = _RANK[kind]
    if kind == "/" and rounded and node[2] == rounded[0]:  # not the divisors inside it: their digits count
        second = f"ROUND({_render(node[2], cells)},{rounded[1]})"
    else:
        second = _render(node[2], cells, rounded, own, right=True)
    text = _render(node[1], cells, rounded, own) + kind + second
    return f"({text})" if own < rank or (right and own == rank) else text


def expression(expr: str, cells: dict[str, str], rounded: tuple | None = None) -> str:
    """[Ist] / [Plan] - 1 → =IFERROR(C5/B5-1,"") with cells: column name → cell in the same row. rounded: see computed."""
    return f'=IFERROR({_render(parse(expr, cells), cells, rounded)},"")'


class _Empty(Exception):
    """Excel returns an error that IFERROR turns into ""."""
    rounded: tuple | None = None  # see computed


def _plus(a: float, b: float) -> float:
    """a + b; what is left of a difference only by rounding is 0, as in Excel and LibreOffice (approxAdd: a relative
    2**-48, but whole numbers count exactly)."""
    result = a + b
    rounding = abs(result) < 2 ** -48 * min(abs(a), abs(b)) and not (a.is_integer() and b.is_integer())
    return 0.0 if rounding else result


def _value(node: tuple, values: dict, slack: dict[str, float]) -> tuple[float, float]:
    """(value, slack) of a node."""
    kind = node[0]
    if kind == "num":
        return node[1], 0.0
    if kind == "col":
        v = to_excel(values[node[1]])  # Decimal (DuckDB: 1.5) and dates compute as in Excel
        if v == "":
            raise _Empty
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            raise ToolError(f"Expression: column [{node[1]}] is not a number")
        return float(v), slack.get(node[1], 0.0)
    if kind == "neg":
        value, off = _value(node[1], values, slack)
        return -value, off
    (a, off_a), (b, off_b) = _value(node[1], values, slack), _value(node[2], values, slack)
    if kind in "+-":  # Excel and LibreOffice decide themselves what is only rounding
        return _plus(a, b if kind == "+" else -b), off_a + off_b + 2 ** -47 * min(abs(a), abs(b))
    if kind == "*":
        return a * b, off_a * abs(b) + off_b * abs(a)
    if b == 0:
        empty = _Empty()
        if off_b and math.isfinite(off_b):  # Excel keeps the rounding of a sum: divided by it, a huge number would appear
            empty.rounded = node[2], min(15, math.floor(-math.log10(off_b)) - 1)
        raise empty
    if off_b > 1e-9 * abs(b):
        return a / b, 0.0  # a divisor that is itself mostly rounding: never confirm such a quotient
    return a / b, (off_a + off_b * abs(a / b)) / abs(b)


def computed(expr: str, values: dict[str, float | str], slack: dict[str, float]) -> tuple[float | str, float, tuple | None]:
    """Expected value as in Excel: division by 0, an empty cell or overflow yield "" like IFERROR. Then how far the recalculated
    one may be off, if the columns may be off by slack. Then, only if a divisor is 0 but for rounding: (divisor, digits) for expression."""
    try:
        value, off = _value(parse(expr, values), values, slack)
    except _Empty as empty:
        return "", 0.0, empty.rounded
    return (value, off, None) if math.isfinite(value) else ("", 0.0, None)


def evaluate(expr: str, values: dict[str, float | str]) -> float | str:
    """The value alone, from exact columns."""
    return computed(expr, values, {})[0]
