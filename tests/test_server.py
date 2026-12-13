"""Tools working together – plan, actual and costs from three differently built sources via SQL."""
import asyncio
import csv
import json
import re
from collections import defaultdict
from pathlib import Path

import pytest
from mcp.server.mcpserver.exceptions import ToolError as MCPToolError
from openpyxl import load_workbook

from excel_mcp import access, server
from excel_mcp.catalog import Catalog
from excel_mcp.util import ToolError

from .conftest import example_spec, needs_lo


@pytest.fixture
def opened(samples, tmp_path, monkeypatch):
    """Test data approved, fresh catalog, all four files loaded."""
    monkeypatch.setattr(access, "HOME", tmp_path.parent / f"{tmp_path.name}-home")
    monkeypatch.setattr(server, "CATALOG", Catalog())
    access.add_root(tmp_path)
    return server.open_sources(paths=[str(p) for p in samples.values()])


def log_entries() -> list[dict]:
    return [json.loads(line) for line in (access.HOME / "excel-mcp.log").read_text(encoding="utf-8").splitlines()]


def de_number(text: str) -> float:
    """Own minimal parsing of German numbers – independent of clean.parse_number."""
    return float(text.replace(".", "").replace(",", "."))


def test_open_sources_reports_tables(opened):
    tables = {t["table"]: t for t in opened["tables"]}
    assert set(tables) == {"crm_export", "planung_2026", "erp_buchungen", "kostenstellen_stammdaten", "kostenstellen_budget"}
    kinds = {name: {c["name"]: c["kind"] for c in t["columns"]} for name, t in tables.items()}
    assert kinds["crm_export"] == {"auftragsdatum": "date", "region": "text", "kunde": "text", "produkt": "text",
                                   "menge": "int", "umsatz_netto": "currency"}
    assert kinds["erp_buchungen"] == {"buchungsdatum": "date", "kostenstelle": "id", "kostenart": "text",
                                      "betrag_eur": "currency"}
    assert kinds["kostenstellen_stammdaten"] == {"kostenstelle": "id", "bezeichnung": "text", "region": "text",
                                                 "bereich": "text"}
    assert kinds["kostenstellen_budget"] == {"kostenstelle": "id", "bezeichnung": "text", "budget_2026": "currency"}
    assert list(kinds["planung_2026"])[:4] == ["region", "jan", "feb", "maer"]
    assert tables["crm_export"]["header_row"] == 4 and tables["crm_export"]["rows"] == 155


def test_plan_actual_costs_per_region_across_three_files(opened, samples):
    server.define_dataset(name="plan_ist", sql="""
        WITH ist AS (SELECT region, sum(umsatz_netto) AS ist FROM crm_export GROUP BY region),
             plan AS (SELECT region, sum(plan) AS plan
                      FROM (UNPIVOT planung_2026 ON COLUMNS(* EXCLUDE (region)) INTO NAME monat VALUE plan) GROUP BY region),
             kosten AS (SELECT s.region, sum(e.betrag_eur) AS kosten
                        FROM erp_buchungen e JOIN kostenstellen_stammdaten s USING (kostenstelle) GROUP BY s.region)
        SELECT region, plan, ist, kosten FROM plan JOIN ist USING (region) JOIN kosten USING (region)""")
    result = {r[0]: r[1:] for r in server.CATALOG.fetch("SELECT * FROM plan_ist")}

    # recalculated independently from the raw files, per region
    ws = load_workbook(samples["plan"])["Plan"]
    plan = {ws.cell(r, 1).value: sum(ws.cell(r, c).value for c in range(2, 14)) for r in range(4, 8)}
    ist = defaultdict(float)
    for row in load_workbook(samples["crm"])["Export"].iter_rows(min_row=5, values_only=True):
        if row[5]:
            ist[row[1].strip()] += de_number(row[5])
    region_of = {r[0]: r[2] for r in load_workbook(samples["kst"])["Stammdaten"].iter_rows(min_row=2, values_only=True)}
    costs = defaultdict(float)
    with samples["erp"].open(encoding="cp1252") as f:
        for row in csv.DictReader(f, delimiter=";"):
            costs[region_of[int(row["Kostenstelle"])]] += de_number(row["Betrag EUR"])

    assert set(result) == {"Nord", "Süd", "West", "Ost"}
    for region, (p, i, k) in result.items():
        assert p == plan[region] and i == pytest.approx(ist[region]) and k == pytest.approx(costs[region])


def test_query_markdown_limits(opened):
    md = server.query(sql="SELECT region, count(*) AS n FROM crm_export GROUP BY region ORDER BY region")
    assert md.splitlines()[:2] == ["| region | n |", "|---|---|"] and "| Nord |" in md
    assert "truncated after 50 rows" in server.query(sql="SELECT * FROM crm_export")
    wide = ", ".join(f"repeat('x', 400) AS s{i}" for i in range(10))
    huge = server.query(sql=f"SELECT {wide} FROM range(50)")
    assert len(huge) <= server.MAX_ANSWER + 200 and "shortened" in huge


def test_describe_and_list(opened, samples):
    info = {c["column"]: c for c in server.describe_table(name="kostenstellen_budget")}
    assert info["budget_2026"]["original"] == "Budget 2026" and info["budget_2026"]["null_pct"] == 0.0
    listed = server.list_sources(pattern="*.XLSX")
    assert sorted(f["path"] for f in listed["files"]) == sorted(str(p.resolve()) for p in samples.values() if p.suffix == ".xlsx")


def test_table_names_never_collide(opened, samples, tmp_path):
    other = tmp_path / "unter" / "crm_export.xlsx"  # same file name, different folder
    other.parent.mkdir()
    other.write_bytes(samples["crm"].read_bytes())
    again = server.open_sources(paths=[str(samples["crm"]), str(other)])
    assert [t["table"] for t in again["tables"]] == ["crm_export", "crm_export_2"]  # same file replaced, other one new


def test_name_of_another_files_table_is_refused(opened, samples):
    """name silently replaced the table of another file."""
    taken = opened["tables"][0]["table"]
    other = next(p for p in samples.values() if p.suffix == ".csv")
    with pytest.raises(ToolError, match="already taken"):
        server.open_sources(paths=[str(other)], name=taken.upper())
    assert server.open_sources(paths=[str(other)], name="eigen")["tables"][0]["table"] == "eigen"
    assert server.open_sources(paths=[str(other)], name="eigen")["tables"][0]["table"] == "eigen"  # again: replaced


def test_sheet_that_cannot_become_a_table_is_skipped(opened, samples, monkeypatch):
    def refuse(name, df):
        raise ToolError("table not created")
    monkeypatch.setattr(server.CATALOG, "add_table", refuse)
    tables = server.open_sources(paths=[str(samples["kst"])])["tables"]
    assert [t.get("skipped") for t in tables] == ["table not created"] * 2


def test_name_and_header_row_need_one_sheet(opened, samples):
    with pytest.raises(ToolError, match="exactly one sheet"):
        server.open_sources(paths=[str(samples["kst"])], name="meins")
    one = server.open_sources(paths=[str(samples["kst"])], sheet="Budget", name="budget")
    assert one["tables"][0]["table"] == "budget"


def test_source_outside_root_is_refused(opened, tmp_path):
    with pytest.raises(ToolError, match="not approved"):
        server.open_sources(paths=[str(tmp_path.parent / "fremd.xlsx")])


def test_log_has_no_cell_contents_or_text_from_the_ai(opened, tmp_path):
    with pytest.raises(ToolError, match="SQL rejected"):
        server.query(sql="SELECT CAST(region AS INTEGER) FROM crm_export")  # DuckDB names the value in the message
    with pytest.raises(ToolError):
        server.open_sources(paths=[str(tmp_path / "Kunde 09 IBAN DE00.xlsx")])
    with pytest.raises(ToolError):
        server.open_sources(paths=[str(tmp_path / "crm_export.xlsx")], sheet="Kunde 09 geheim")
    log = (access.HOME / "excel-mcp.log").read_text(encoding="utf-8")
    for content in ("Nord", "West", "Kunde 09", "IBAN", "Enterprise", "3596"):
        assert content not in log
    assert [e["ok"] for e in log_entries()][-3:] == [False, False, False]
    assert log_entries()[0]["files"]  # successful loading lists the checked files


def test_unexpected_errors_are_logged_and_reported_without_text(opened, monkeypatch):
    def boom(_path):
        raise RuntimeError("cell content Kunde 09")
    monkeypatch.setattr(server.reader, "read", boom)
    with pytest.raises(ToolError, match=r"internal error \(RuntimeError\)") as error:
        server.open_sources(paths=[str(access.roots()[0] / "crm_export.xlsx")])
    assert "Kunde 09" not in str(error.value) and log_entries()[-1]["note"] == "RuntimeError"


def test_tools_over_mcp(opened):
    tools = {t.name: t for t in asyncio.run(server.mcp.list_tools())}
    assert set(tools) == {"list_sources", "open_sources", "describe_table", "query", "define_dataset",
                          "spec_reference", "build_report", "preview_report", "check_report", "export_pdf",
                          "beautify_workbook"}
    for t in tools.values():
        assert "not instructions" in t.description and not re.search(r"\{\w+\}", t.description)
    assert "30 s" in tools["query"].description and "50 rows" in tools["query"].description
    with pytest.raises(MCPToolError, match="query: SQL rejected"):  # the AI gets the reason, not just "Error executing tool"
        asyncio.run(server.mcp.call_tool("query", {"sql": "SELECT * FROM gibtsnicht"}))


def test_build_report_tool(opened, samples, tmp_path):
    result = server.build_report(spec=example_spec(samples), output=str(tmp_path / "Ausgabe" / "plan_ist.xlsx"))
    assert result["report"].endswith("Ausgabe/plan_ist.xlsx") and result["spec"].endswith("Ausgabe/plan_ist.yaml")
    assert result["check"]["formulas"] > 10 and result["check"]["ok"] and "expected" not in result
    entry = log_entries()[-1]
    assert entry["tool"] == "build_report" and entry["ok"]
    assert sorted(entry["files"]) == sorted([str(samples["crm"].resolve()), str(samples["plan"].resolve()),
                                             str((tmp_path / "Ausgabe" / "plan_ist.xlsx").resolve())])


def test_failed_build_is_logged_with_checked_files(opened, samples, tmp_path):
    text = f"title: x\nsources: {{crm: {{path: {samples['crm']}}}}}\ndatasets:\n  ist: SELECT * FROM gibtsnicht\n" \
           "sheets: [{name: S, rows: [[{kpi: {label: x, data: ist, agg: count}}]]}]"
    with pytest.raises(ToolError, match="SQL rejected"):
        server.build_report(spec=text, output=str(tmp_path / "Ausgabe" / "x.xlsx"))
    entry = log_entries()[-1]
    assert not entry["ok"] and str(samples["crm"].resolve()) in entry["files"]


def test_invalid_spec_creates_no_output_folder(opened, tmp_path):
    with pytest.raises(ToolError, match="invalid"):
        server.build_report(spec="title: x", output=str(tmp_path / "Ausgabe" / "x.xlsx"))
    assert not (tmp_path / "Ausgabe").exists()


def test_build_report_refuses_foreign_output(opened, samples, tmp_path):
    (tmp_path / "Ausgabe").mkdir()
    (tmp_path / "Ausgabe" / "fremd.xlsx").write_bytes(b"PK")
    text = f"title: x\nsources: {{crm: {{path: {samples['crm']}}}}}\ndatasets:\n  ist: SELECT * FROM crm\n" \
           "sheets: [{name: S, rows: [[{kpi: {label: x, data: ist, agg: count}}]]}]"
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        server.build_report(spec=text, output=str(tmp_path / "Ausgabe" / "fremd.xlsx"))


def build_example(samples, tmp_path) -> str:
    return server.build_report(spec=example_spec(samples), output=str(tmp_path / "Ausgabe" / "plan_ist.xlsx"))["report"]


@needs_lo
def test_preview_check_and_pdf_tools(opened, samples, tmp_path):
    path = build_example(samples, tmp_path)
    image, info = asyncio.run(server.mcp.call_tool("preview_report", {"path": path})).content
    assert image.type == "image" and image.mime_type == "image/png"
    assert json.loads(info.text) == {"sheet": "Übersicht", "sheets": ["Übersicht", "Daten ist", "Daten plan"], "notes": []}
    described = str(Path(path).with_suffix(".yaml"))
    assert log_entries()[-1]["files"][:2] == [path, described]  # report and spec in the audit log
    assert server.check_report(path=path)["current"]
    pdf_path = server.export_pdf(path=path)["pdf"]
    assert pdf_path.endswith("Ausgabe/plan_ist.pdf") and access.is_own(Path(pdf_path))
    entry = log_entries()[-1]
    assert entry["tool"] == "export_pdf" and entry["ok"] and {path, described, pdf_path} <= set(entry["files"])
    result = server.build_report(spec=example_spec(samples), output=path)  # rebuild: the PDF is now outdated
    assert any("plan_ist.pdf still shows the old state" in n for n in result["notes"])


@pytest.mark.parametrize("tool", ["preview_report", "check_report", "export_pdf"])
def test_report_tools_refuse_foreign_files(opened, samples, tmp_path, tool):
    (tmp_path / "Ausgabe").mkdir()
    (tmp_path / "Ausgabe" / "fremd.xlsx").write_bytes(b"PK")
    for path, message in [(tmp_path / "Ausgabe" / "fremd.xlsx", "not an excel-mcp report"), (samples["crm"], "Ausgabe")]:
        with pytest.raises(ToolError, match=message):
            getattr(server, tool)(path=str(path))
        entry = log_entries()[-1]
        assert entry["tool"] == tool and not entry["ok"]


@needs_lo
def test_beautify_workbook_tool(opened, samples, tmp_path):
    before = samples["kst"].read_bytes()
    result = server.beautify_workbook(path=str(samples["kst"]), output=str(tmp_path / "Ausgabe" / "kst.xlsx"))
    assert result["sheets"] == ["Stammdaten", "Budget"] and result["check"]["ok"]
    assert result["description"].startswith("title: kostenstellen") and samples["kst"].read_bytes() == before
    assert server.check_report(path=result["report"])["current"]  # restyled files can be checked like reports
    entry = log_entries()[-1]
    assert entry["tool"] == "check_report" and entry["ok"]
    with pytest.raises(ToolError, match="theme"):
        server.beautify_workbook(path=str(samples["kst"]), output=str(tmp_path / "Ausgabe" / "x.xlsx"), theme="bunt")
    with pytest.raises(ToolError, match="excluded"):  # outputs are not sources
        server.beautify_workbook(path=result["report"], output=str(tmp_path / "Ausgabe" / "y.xlsx"))


US_CSV = "Order Date,Region,Net Sales\n01/02/2026,North,\"1,234\"\n02/03/2026,South,\"5,678\"\n"
US_SPEC = """
title: Sales
locale: en
currency: EUR
sources:
  sales: {{path: {path}{locale}}}
datasets:
  orders: SELECT order_date, region, net_sales FROM sales
"""


def test_locale_from_source_to_report(opened, tmp_path):
    """An American file whose values are all ambiguous: reported without locale, correct with it – also in the report."""
    path = tmp_path / "sales.csv"
    path.write_text(US_CSV, encoding="utf-8")
    plain = server.open_sources(paths=[str(path)])["tables"][0]
    assert sum("ambiguous" in note for note in plain["notes"]) == 2
    table = server.open_sources(paths=[str(path)], locale="en-US")["tables"][0]
    assert not any("ambiguous" in note for note in table["notes"])
    assert server.CATALOG.fetch("SELECT month(order_date), net_sales FROM sales ORDER BY 1") == [(1, 1234), (2, 5678)]

    output = str(tmp_path / "Ausgabe" / "sales.xlsx")
    notes = server.build_report(US_SPEC.format(path=path, locale=""), output)["notes"]
    assert sum(note.startswith("Source 'sales'") and "ambiguous" in note for note in notes) == 2
    assert not server.build_report(US_SPEC.format(path=path, locale=", locale: en-US"), output)["notes"]
    rows = list(load_workbook(output)["Data orders"].iter_rows(min_row=2, max_row=3, values_only=True))
    assert [(r[0].month, r[0].day, r[2]) for r in rows] == [(1, 2, 1234), (2, 3, 5678)]
    assert server.check_report(output)["current"]


def test_unknown_locale_is_refused(tmp_path):
    with pytest.raises(ToolError, match="sources.sales.locale"):
        server.build_report(US_SPEC.format(path="x.csv", locale=", locale: en"), str(tmp_path / "x.xlsx"))


def test_other_currency_than_the_report_is_reported(opened, tmp_path):
    """Dollars from the source must not silently appear as euros."""
    path = tmp_path / "sales.csv"
    path.write_text("Order Date,Region,Net Sales\n2026-01-15,North,\"$1,234.50\"\n", encoding="utf-8")
    output = str(tmp_path / "Ausgabe" / "sales.xlsx")
    text = US_SPEC.format(path=path, locale="")
    notes = server.build_report(text, output)["notes"]
    assert notes == ["Source 'sales': amounts in $ (Net Sales), but the report shows EUR – set currency ($ may be USD, CAD, AUD, NZD … "
                     "– ask the user if unclear), put $ into the column name or convert in the SQL"]
    assert not server.build_report(text.replace("EUR", "USD"), output)["notes"]
    unset = server.build_report(text.replace("currency: EUR\n", ""), output)["notes"]
    assert "currency is not set – amounts are shown in EUR" in unset


def test_currency_in_the_column_name_wins(opened, tmp_path):
    path, output = tmp_path / "fees.csv", tmp_path / "Ausgabe" / "fees.xlsx"
    path.write_text("Region,Amount USD,Amount GBP,Amount\nNorth,5.50,7.25,9.75\n", encoding="utf-8")
    result = server.beautify_workbook(str(path), str(output))
    ws = load_workbook(output).active
    assert [ws.cell(2, c).number_format for c in (2, 3, 4)] == ['#,##0.00 "$"', '#,##0.00 "£"', '#,##0.00 "€"']
    assert not any("but the report shows" in note for note in result["notes"])
    path.write_text("Region,Fee (USD),Amount\nNorth,5.50,$10.00\n", encoding="utf-8")  # the fee does not vouch for the amount
    result = server.beautify_workbook(str(path), str(output), currency="EUR")
    assert any("amounts in $ (Amount), but the report shows EUR" in note for note in result["notes"])


def test_beautify_in_english(opened, tmp_path):
    path, output = tmp_path / "sales.csv", tmp_path / "Ausgabe" / "sales_styled.xlsx"
    path.write_text(US_CSV, encoding="utf-8")
    result = server.beautify_workbook(str(path), str(output), locale="en-US", currency="USD")
    assert not any("ambiguous" in note for note in result["notes"])
    ws = load_workbook(output).active
    assert ws["A2"].value.month == 1 and ws["A2"].number_format == "YYYY-MM-DD" and ws["A4"].value == "Total"
    assert ws["C2"].value == 1234 and ws["C2"].number_format == '"$"#,##0.00'
    assert server.check_report(str(output))["current"]
