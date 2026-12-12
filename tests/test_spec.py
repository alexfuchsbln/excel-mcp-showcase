"""Report description: valid structure only, data only (no YAML tags), clear messages for the AI."""
import pytest

from excel_mcp import spec
from excel_mcp.util import ToolError

MINIMAL = """
title: Test
sources: {crm: {path: /daten/crm.xlsx}}
datasets:
  ist: SELECT region, umsatz FROM crm
sheets:
  - name: Übersicht
    rows:
      - - kpi: {label: Umsatz, data: ist, column: umsatz}
        - table: {by: region, values: [{label: Ist, data: ist, column: umsatz}, {label: Doppelt, expr: "[Ist] * 2"}]}
"""


def test_minimal_spec():
    s = spec.parse_spec(MINIMAL)
    assert s.locale == "de" and s.theme == "corporate"
    kpi, table = s.sheets[0].rows[0]
    assert kpi.kpi.agg == "sum" and table.table.values[1].expr == "[Ist] * 2"


def test_reference_example_is_valid():
    example = spec.REFERENCE[spec.REFERENCE.index("```yaml") + 7:spec.REFERENCE.rindex("```")]
    assert spec.parse_spec(example).sheets


@pytest.mark.parametrize("change,message", [
    (("title: Test", "titel: Test"), "titel"),  # a typo is reported, not silently ignored
    (("- name: Übersicht", "- name: 'Über:sicht'"), "Sheet name"),
    (("data: ist, column: umsatz}\n", "data: fehlt, column: umsatz}\n"), "fehlt"),
    (("{label: Doppelt, expr:", "{label: Ist, expr:"), "duplicate label"),
    (("- kpi: {label: Umsatz, data: ist, column: umsatz}", "- {}"), "exactly one"),
    (("{label: Umsatz, data: ist, column: umsatz}", "{label: Umsatz, data: ist, column: umsatz, agg: median}"), "agg"),
    (("  ist: SELECT", "  '1x': SELECT"), "Name"),
    (("title: Test", "title: !!python/object/apply:os.system ['echo angriff']"), "YAML"),
])
def test_invalid_specs(change, message):
    with pytest.raises(ToolError, match=message):
        spec.parse_spec(MINIMAL.replace(*change))


def test_not_a_mapping():
    with pytest.raises(ToolError, match="YAML"):
        spec.parse_spec("- nur eine Liste")


CHARTS = MINIMAL.replace("- table: {by: region,", "- table: {id: regionen, by: region,") + """
      - - chart: {table: regionen, type: combo, values: [Ist], line: Doppelt}
        - chart: {table: regionen, type: pie, values: [Ist], title: Anteil je Region}
"""


def test_charts():
    rows = spec.parse_spec(CHARTS).sheets[0].rows
    combo, pie = (b.chart for b in rows[1])
    assert combo.type == "combo" and combo.line == "Doppelt" and pie.title == "Anteil je Region"


@pytest.mark.parametrize("change,message", [
    (("table: regionen, type: combo", "table: gibtsnicht, type: combo"), "gibtsnicht"),
    (("values: [Ist], line: Doppelt", "values: [Ist]"), "line"),
    (("values: [Ist], title:", "values: [Ist, Doppelt], title:"), "pie"),
    (("values: [Ist], line: Doppelt", "values: [Fehlt], line: Doppelt"), "Fehlt"),
    (("type: pie", "type: radar"), "type"),
])
def test_invalid_charts(change, message):
    with pytest.raises(ToolError, match=message):
        spec.parse_spec(CHARTS.replace(*change))


def test_chart_needs_its_table_before_it():
    text = CHARTS.replace("      - - kpi: {label: Umsatz", "      - - chart: {table: regionen}\n        - kpi: {label: Umsatz")
    with pytest.raises(ToolError, match="before"):
        spec.parse_spec(text)


@pytest.mark.parametrize("change,message", [
    (("title: Test", "title: Test\ntheme: neon"), "Theme"),
    (('expr: "[Ist] * 2"', 'expr: "[Ist] ** 2"'), "Expression"),
    (('expr: "[Ist] * 2"', 'expr: "[Doppelt] * 2"'), "Doppelt"),  # only columns before it
    (('{label: Doppelt, expr: "[Ist] * 2"}', '{label: Doppelt, expr: "[Ist] * 2", agg: max}'), "expr"),
    (("{label: Ist, data: ist, column: umsatz}, ", ""), "at least one column"),  # computed columns only
    (("- name: Übersicht", "- name: Übersicht\n    rows: [[{kpi: {label: x, data: ist, column: umsatz}}]]\n  - name: übersicht"),
     "Duplicate sheet name"),
    (("{label: Umsatz, data: ist,", "{label: 'Sheet1!$A$1', data: ist,"), "!"),
    (("  ist: SELECT", "  ein_sehr_langer_datensatzname: SELECT"), "24"),
    (("{label: Ist, data: ist, column: umsatz}", "{label: Ist, data: ist, column: umsatz, agg: count}"), "count"),
])
def test_more_invalid_specs(change, message):
    with pytest.raises(ToolError, match=message):
        spec.parse_spec(MINIMAL.replace(*change))


def test_yaml_aliases_and_size_are_refused():
    bomb = "a: &a [x, x, x]\nb: [*a, *a, *a]\n"
    with pytest.raises(ToolError, match="anchors"):
        spec.parse_spec(bomb)
    with pytest.raises(ToolError, match="too long"):
        spec.parse_spec("title: " + "x" * spec.MAX_TEXT)


def test_flow_style_sql_gets_a_hint():
    with pytest.raises(ToolError, match="block style"):
        spec.parse_spec(MINIMAL.replace("datasets:\n  ist: SELECT region, umsatz FROM crm",
                                        "datasets: {ist: SELECT region, umsatz FROM crm}"))


def test_chart_error_names_the_ids():
    with pytest.raises(ToolError, match="Available: regionen"):
        spec.parse_spec(CHARTS.replace("table: regionen, type: pie", "table: Ist, type: pie"))


def test_sort_default_and_choices():
    table = spec.parse_spec(CHARTS).sheets[0].rows[0][1].table
    assert table.sort == "name"
    with pytest.raises(ToolError, match="sort"):
        spec.parse_spec(CHARTS.replace("by: region,", "by: region, sort: zufall,"))


@pytest.mark.parametrize("text", ["title: " + "[" * 50 + "]" * 50, "x: " + "[" * 30_000])
def test_deep_yaml_is_refused_quickly(text):
    """50,000 brackets took 69 s, 24,000 levels ended in a RecursionError ("internal error")."""
    import time
    t0 = time.time()
    with pytest.raises(ToolError, match="nested"):
        spec.parse_spec(text)
    assert time.time() - t0 < 2
