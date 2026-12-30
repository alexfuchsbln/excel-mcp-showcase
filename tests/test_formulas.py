"""Formulas are created only here: aggregations over data sheets and computed columns from [column], numbers, + - * / ( )."""
import math
import time
from datetime import date
from decimal import Decimal

import pytest

from excel_mcp import formulas
from excel_mcp.formulas import DataRange
from excel_mcp.util import ToolError

DATA = DataRange("Daten ist", ["region", "umsatz"], 155)
CRITERIA = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE($A5,"~","~~"),"*","~*"),"?","~?")'


def test_ranges_and_aggregations():
    assert DATA.column("umsatz") == "'Daten ist'!$B$2:$B$156"
    assert formulas.grouped("sum", DATA, "umsatz", "region", "$A5", True) == \
        f"=SUMIFS('Daten ist'!$B$2:$B$156,'Daten ist'!$A$2:$A$156,\"=\"&{CRITERIA})"
    assert formulas.grouped("count", DATA, None, "region", "$A5", True) == \
        f"=COUNTIFS('Daten ist'!$A$2:$A$156,\"=\"&{CRITERIA})"
    assert formulas.grouped("avg", DATA, "umsatz", "region", "$A5", True).startswith("=IFERROR(AVERAGEIFS(")
    # number, date, boolean: the cell itself – via text Excel would lose digits (15) and seconds
    assert formulas.grouped("sum", DATA, "umsatz", "region", "$A5", False) == \
        "=SUMIFS('Daten ist'!$B$2:$B$156,'Daten ist'!$A$2:$A$156,$A5)"
    assert formulas.overall("count", DATA, None) == "=ROWS('Daten ist'!$A$2:$A$156)"
    assert formulas.overall("max", DATA, "umsatz") == "=IF(COUNT('Daten ist'!$B$2:$B$156)=0,\"\",MAX('Daten ist'!$B$2:$B$156))"
    assert formulas.overall("avg", DATA, "umsatz") == "=IFERROR(AVERAGE('Daten ist'!$B$2:$B$156),\"\")"
    assert formulas.total("max", DATA, "umsatz", "region") == (
        "=IF(COUNTIFS('Daten ist'!$B$2:$B$156,\"<>\",'Daten ist'!$A$2:$A$156,\"<>\")=0,\"\","
        "MAXIFS('Daten ist'!$B$2:$B$156,'Daten ist'!$A$2:$A$156,\"<>\"))")
    assert formulas.column_sum("C", 5, 8) == "=SUM(C5:C8)"


def test_sql_helpers():
    assert formulas.quote('a"b') == '"a""b"'
    assert formulas.measure("count", None) == "count(*)" and formulas.measure("avg", 'u"x') == 'avg("u""x")'
    assert [formulas.excel_value(a, None) for a in ("sum", "count", "min", "max", "avg")] == [0, 0, "", "", ""]


@pytest.mark.parametrize("expr,formula", [
    ("[Ist] / [Plan] - 1", '=IFERROR(C5/B5-1,"")'),
    ("[Ist] - ([Plan] - 1)", '=IFERROR(C5-(B5-1),"")'),
    ("([Ist] + [Plan]) * 2", '=IFERROR((C5+B5)*2,"")'),
    ("-[Ist] * 0.5", '=IFERROR(-C5*0.5,"")'),
    ("[Ist] * 007", '=IFERROR(C5*7,"")'),
])
def test_expression(expr, formula):
    assert formulas.expression(expr, {"Plan": "B5", "Ist": "C5"}) == formula


@pytest.mark.parametrize("expr,value,formula", [
    ("[a] - [b] - [c]", 30, "A1-B1-C1"), ("[a] - [b] + [c]", 50, "A1-B1+C1"), ("[a] / [b] / [c]", 100 / 60 / 10, "A1/B1/C1"),
    ("[a] / [b] * [c]", 100 / 60 * 10, "A1/B1*C1"), ("[a] - ([b] - [c])", 50, "A1-(B1-C1)"), ("[a] / ([b] * [c])", 100 / 600, "A1/(B1*C1)"),
    ("[a] + [b] * [c]", 700, "A1+B1*C1"), ("[a] - [b] / [c]", 94, "A1-B1/C1"), ("([a] + [b]) * [c]", 1600, "(A1+B1)*C1"),
])
def test_order_of_operations(expr, value, formula):
    """Formula and expected value come from the same syntax tree: LibreOffice would confirm a wrong one."""
    assert formulas.evaluate(expr, {"a": 100, "b": 60, "c": 10}) == pytest.approx(value)
    assert formulas.expression(expr, {"a": "A1", "b": "B1", "c": "C1"}) == f'=IFERROR({formula},"")'


def test_evaluate_like_excel():
    assert formulas.evaluate("[Ist] / [Plan] - 1", {"Plan": 200, "Ist": 250}) == pytest.approx(0.25)
    assert formulas.evaluate("[Ist] - ([Plan] - 1)", {"Plan": 3, "Ist": 10}) == 8
    assert formulas.evaluate("[Ist] / [Plan]", {"Plan": 0, "Ist": 5}) == ""  # like IFERROR in Excel
    assert formulas.evaluate("[Ist] * 2", {"Ist": ""}) == ""
    assert formulas.evaluate("[S] / [W]", {"S": Decimal("1.5"), "W": Decimal("2.5")}) == 0.6  # DuckDB: 1.5 is DECIMAL
    assert formulas.evaluate("[Letzter] - [Erster]", {"Letzter": date(2026, 1, 31), "Erster": date(2026, 1, 1)}) == 30
    with pytest.raises(ToolError, match="not a number"):
        formulas.evaluate("[Ist] * 2", {"Ist": "Nord"})


@pytest.mark.parametrize("expr", [
    '[Ist] & WEBSERVICE("https://example.com")', "SUM([Ist])", "[Ist] ^ 2", '"text"', "[Ist];[Plan]", "[Fehlt] + 1",
    "__import__('os')", "[Ist] = 1", "[Ist] ** 2", "[Ist] // 2", "()", "([Ist] * 2", "[Ist][Plan]", "[Ist] (2)",
    "9 ** 9 ** 9", "", "[Ist] +", "x" * 300,
])
def test_expression_attacks(expr):
    start = time.monotonic()
    with pytest.raises(ToolError, match="Expression"):
        formulas.expression(expr, {"Ist": "C5", "Plan": "B5"})
    assert time.monotonic() - start < 0.5


@pytest.mark.parametrize("a,b,expected", [
    (1e8 + 1e-7, 1e8, 0), (5e8 + 2e-7, 5e8, 0), (0.1 + 0.2, 0.3, 0),  # only rounding: 0 as in Excel and LibreOffice
    (1e12 + 0.01, 1e12, 0.010009765625), (1e15 + 1, 1e15, 1), (1e-20, 0, 1e-20), (3, 3, 0)])
def test_rounding_left_of_a_difference(a, b, expected):
    assert formulas.evaluate("[a] - [b]", {"a": a, "b": b}) == expected
    assert formulas.evaluate("[a] + [b]", {"a": -a, "b": b}) == -expected


def test_measure_adds_floats_exactly():
    assert formulas.measure("sum", "b", "DOUBLE") == 'fsum("b")' and formulas.measure("avg", "b", "FLOAT") == 'favg("b")'
    assert formulas.measure("sum", "b", "DECIMAL(18,2)") == 'sum("b")'  # exact already
    assert formulas.measure("max", "b", "DOUBLE") == 'max("b")'


def test_slack_of_a_computed_column():
    """How far the recalculated value may be off, if the columns may be off by theirs."""
    values, slack = {"a": 100.0, "b": 50.0, "c": 1e-7}, {"a": 0.5, "b": 1e-8, "c": 1e-8}

    def off(expr, slack=slack):
        return formulas.computed(expr, values, slack)[1]
    assert off("[a] * 3") == 1.5 and off("[a] * [b]") == pytest.approx(25) and off("-[a] + [b]") == pytest.approx(0.5)
    assert off("[a] / [b]") == pytest.approx(0.01) and off("[a] / 0") == 0
    assert off("[a] / [c]") == 0  # a divisor that is mostly rounding: the quotient is no number to rely on, never confirm it
    assert off("[a] - [b]", {}) < 1e-12  # exact columns: a wrong cent never passes


@pytest.mark.parametrize("expr,values,slack,formula", [
    ("[a] / [b]", {"a": 100.0, "b": 0}, {"b": 1e-12}, "A1/ROUND(B1,11)"),
    ("[a] / [b]", {"a": 100.0, "b": 0}, {"b": 3e-5}, "A1/ROUND(B1,3)"),
    ("[a] / [b]", {"a": 100.0, "b": 0}, {}, "A1/B1"),  # exactly 0
    ("[a] / [b]", {"a": 100.0, "b": 0}, {"b": math.inf}, "A1/B1"),
    ("[a] / ([b] - [c]) * 2", {"a": 1.0, "b": 0.1 + 0.2, "c": 0.3}, {}, "A1/ROUND(B1-C1,13)*2"),
    # only the divisor that is 0: with 1 / 0.92 rounded inside, 0.0184 would be left
    ("[a] / ([b] / [c] - [d])", {"a": 1.0, "b": 1e6, "c": 1 / 0.92, "d": 1e6 / (1 / 0.92)}, {"d": 1e-9}, "A1/ROUND(B1/C1-D1,7)"),
    ("[a] / ([c] / [b])", {"a": 1.0, "b": 0, "c": 2.0}, {"b": 1e-12}, "A1/(C1/ROUND(B1,11))"),
])
def test_divisor_that_is_0_but_for_rounding(expr, values, slack, formula):
    """Excel keeps the 6e-14 of such a sum and would show 100 / 6e-14: the formula rounds the divisor."""
    value, off, rounded = formulas.computed(expr, values, slack)
    assert (value, off) == ("", 0)
    assert formulas.expression(expr, {"a": "A1", "b": "B1", "c": "C1", "d": "D1"}, rounded) == f'=IFERROR({formula},"")'


def test_other_divisors_are_not_rounded():
    assert formulas.computed("[a] / [b]", {"a": 100.0, "b": 0.5}, {"b": 1e-12})[2] is None


def test_long_expressions_take_no_time():
    expr = "+".join(["[a]"] * 50)
    start = time.thread_time()
    for _ in range(2000):
        formulas.computed(expr, {"a": 1.5}, {"a": 1e-9})
    assert time.thread_time() - start < 2


def test_sum_beyond_the_largest_float():
    assert formulas.add([1e308, 1e308]) == float("inf") and formulas.add([1e16, 1.5, -1e16]) == 1.5
    assert math.isnan(formulas.add([float("inf"), float("-inf")]))
