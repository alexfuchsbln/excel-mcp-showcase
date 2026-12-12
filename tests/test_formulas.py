"""Formulas are created only here: aggregations over data sheets and computed columns from [column], numbers, + - * / ( )."""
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
    assert formulas.overall("max", DATA, "umsatz") == "=MAX('Daten ist'!$B$2:$B$156)"
    assert formulas.overall("avg", DATA, "umsatz") == "=IFERROR(AVERAGE('Daten ist'!$B$2:$B$156),\"\")"
    assert formulas.total("max", DATA, "umsatz", "region") == "=MAXIFS('Daten ist'!$B$2:$B$156,'Daten ist'!$A$2:$A$156,\"<>\")"
    assert formulas.column_sum("C", 5, 8) == "=SUM(C5:C8)"


def test_sql_helpers():
    assert formulas.quote('a"b') == '"a""b"'
    assert formulas.measure("count", None) == "count(*)" and formulas.measure("avg", 'u"x') == 'avg("u""x")'
    assert [formulas.excel_value(a, None) for a in ("sum", "count", "min", "max", "avg")] == [0, 0, 0, 0, ""]


@pytest.mark.parametrize("expr,formula", [
    ("[Ist] / [Plan] - 1", '=IFERROR(C5/B5-1,"")'),
    ("[Ist] - ([Plan] - 1)", '=IFERROR(C5-(B5-1),"")'),
    ("([Ist] + [Plan]) * 2", '=IFERROR((C5+B5)*2,"")'),
    ("-[Ist] * 0.5", '=IFERROR(-C5*0.5,"")'),
    ("[Ist] * 007", '=IFERROR(C5*7,"")'),
])
def test_expression(expr, formula):
    assert formulas.expression(expr, {"Plan": "B5", "Ist": "C5"}) == formula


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
