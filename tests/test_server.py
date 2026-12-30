"""Tools working together – plan, actual and costs from three differently built sources via SQL."""
import asyncio
import csv
import json
import os
import re
import signal
import subprocess
import sys
import tempfile
import time
from collections import defaultdict
from contextlib import contextmanager, suppress
from pathlib import Path

import pytest
import xlsxwriter
from mcp.server.mcpserver.exceptions import ToolError as MCPToolError
from openpyxl import load_workbook
from xlsxwriter.packager import Packager

from excel_mcp import access, server, util, validate
from excel_mcp.catalog import Catalog
from excel_mcp.util import ToolError

from .conftest import example_spec, needs_lo


@pytest.fixture
def opened(samples, tmp_path, monkeypatch):
    """Test data approved, fresh catalog, all four files loaded."""
    monkeypatch.setattr(server, "CATALOG", Catalog())
    access.add_root(tmp_path)
    return server.open_sources(paths=[str(p) for p in samples.values()])


def log_entries() -> list[dict]:
    return [json.loads(line) for line in (access.HOME / "excel-mcp.log").read_text(encoding="utf-8").splitlines()]


def de_number(text: str) -> float:
    """Own minimal parsing of German numbers – independent of clean.clean_dataframe."""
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


@pytest.mark.parametrize("name", [None, "gleich"])
def test_files_opened_at_once_get_different_tables(opened, tmp_path, name):
    """Both were called umsatz: queries for one silently showed the numbers of the other."""
    paths = []
    for region, value in (("nord", 1), ("sued", 1000)):
        (tmp_path / region).mkdir()
        paths.append(tmp_path / region / "umsatz.csv")
        paths[-1].write_text(f"Region;Umsatz\n{region};{value}\n{region};{value}\n", encoding="utf-8")

    async def both() -> list[dict]:
        results = await asyncio.gather(*(server.mcp.call_tool("open_sources", {"paths": [str(p)], "name": name}) for p in paths),
                                       return_exceptions=True)
        return [r for r in results if not isinstance(r, Exception)]
    for _ in range(10):
        server.CATALOG = Catalog()
        answers = [json.loads(r.content[0].text)["tables"][0] for r in asyncio.run(both())]
        loaded = [a for a in answers if "table" in a]
        assert len({a["table"] for a in loaded}) == len(loaded) == (1 if name else 2)  # the same name: one of them is refused
        for a in loaded:
            assert server.CATALOG.fetch(f"SELECT DISTINCT region FROM {a['table']}") == [(Path(a["file"]).parent.name,)]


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
    monkeypatch.setattr("excel_mcp.reader.read", boom)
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


def test_list_names_what_it_could_not_read(opened, samples, tmp_path):
    assert "notes" not in server.list_sources()
    locked = tmp_path / "gesperrt"
    locked.mkdir()
    (locked / "plan.csv").write_text("a;b")
    for mode in (0, 0o400):  # 0400: names can be read, the files cannot
        locked.chmod(mode)
        try:
            result = server.list_sources()
        finally:
            locked.chmod(0o700)
        assert len(result["files"]) == len(samples) and str(locked) in result["notes"][0]


def test_one_odd_file_does_not_stop_the_list(opened, samples, tmp_path, monkeypatch):
    """Deleted while listing, or a name that is no UTF-8 (Linux): the whole call failed."""
    real = access.list_sources

    def odd(*args):
        files, truncated = real(*args)
        return [tmp_path / "weg.csv", tmp_path / "alt\udce4.csv", *files], truncated
    monkeypatch.setattr(access, "list_sources", odd)
    result = asyncio.run(server.mcp.call_tool("list_sources", {}))
    answer = json.loads(result.content[0].text)
    assert len(answer["files"]) == len(samples)
    assert "weg.csv" in answer["notes"][0] and "alt?.csv" in answer["notes"][0]


def test_result_arrives_without_log(opened, samples, tmp_path):
    """The report was already replaced, but the AI got an error instead of the result and its notes."""
    log = access.HOME / "excel-mcp.log"
    log.unlink()
    log.mkdir()
    result = server.beautify_workbook(path=str(samples["crm"]), output=str(tmp_path / "Ausgabe" / "a.xlsx"))
    assert result["check"]["ok"] and "log" in result["log"] and Path(result["report"]).exists()
    answer = server.query(sql="SELECT 1 AS a")
    assert answer.startswith("| a |") and "missing in the log" in answer
    assert "missing in the log" in server.describe_table(name="crm_export")[-1]["log"]
    asyncio.run(server.mcp.call_tool("describe_table", {"name": "crm_export"}))  # fits the declared type
    with pytest.raises(ToolError, match="not approved.*missing in the log"):
        server.open_sources(paths=["/etc/a.csv"])


OFFICE = """#!/bin/sh
echo $$ > "{pid}.new"
mv "{pid}.new" "{pid}"
exec sleep 60
"""


@pytest.mark.parametrize("sent", [signal.SIGTERM, signal.SIGINT, signal.SIGHUP])
def test_ended_server_leaves_nothing_behind(tmp_path, sent):
    """Ended while building: LibreOffice kept running, and a hidden copy of the data stayed in Ausgabe/."""
    home, tmp, data, programs = (tmp_path / n for n in ("home", "tmp", "data", "bin"))
    for folder in (home / ".config" / "excel-mcp", tmp, data, programs):
        folder.mkdir(parents=True)
    (home / ".config" / "excel-mcp" / "config.json").write_text(json.dumps({"roots": [str(data.resolve())]}))
    (data / "u.csv").write_text("Ort;Menge\nNord;5\n")
    pid = tmp_path / "pid"
    (programs / "soffice").write_text(OFFICE.format(pid=pid))
    (programs / "soffice").chmod(0o755)
    proc = subprocess.Popen([sys.executable, "-m", "excel_mcp.cli", "serve"], stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.DEVNULL,
                            env={**os.environ, "HOME": str(home), "TMPDIR": str(tmp), "PATH": f"{programs}:/usr/bin:/bin"})

    def send(**message):
        proc.stdin.write(json.dumps({"jsonrpc": "2.0", **message}).encode() + b"\n")
        proc.stdin.flush()
    office = None
    try:
        send(id=1, method="initialize", params={"protocolVersion": "2025-06-18", "capabilities": {},
                                                "clientInfo": {"name": "t", "version": "1"}})
        proc.stdout.readline()
        send(method="notifications/initialized")
        send(id=2, method="tools/call", params={"name": "beautify_workbook", "arguments": {
            "path": str(data / "u.csv"), "output": str(data / "Ausgabe" / "r.xlsx")}})
        end = time.time() + 30
        while not pid.exists() and time.time() < end:
            time.sleep(0.05)
        office = int(pid.read_text())
        assert list(tmp.iterdir()) and list((data / "Ausgabe").iterdir())
        proc.send_signal(sent)
        assert proc.wait(8) == -sent
        time.sleep(0.2)
        with pytest.raises(ProcessLookupError):
            os.kill(office, 0)
        assert not list(tmp.iterdir()) and not list((data / "Ausgabe").iterdir())
    finally:
        proc.kill()
        proc.communicate()
        if office:
            with suppress(ProcessLookupError):
                os.killpg(office, signal.SIGKILL)


ENDED_WHILE_STARTING = """
import os, signal, subprocess, sys, threading, time
from pathlib import Path
from excel_mcp import util, validate
folder = Path(sys.argv[1])
real = subprocess.Popen
def slow(*args, **kwargs):
    proc = real(*args, **kwargs)
    time.sleep(0.5)
    return proc
subprocess.Popen, validate.soffice = slow, lambda: str(folder / "soffice")
signal.signal(signal.SIGHUP, signal.SIG_IGN)
util.clean_up_when_ended()
os.kill(os.getpid(), signal.SIGHUP)  # stays ignored, as under nohup
(folder / "a.xlsx").touch()
threading.Thread(target=lambda: validate.converted(folder / "a.xlsx", "pdf").__enter__(), daemon=True).start()
while not (folder / "pid").exists():
    time.sleep(0.01)
os.kill(os.getpid(), signal.SIGTERM)
time.sleep(10)
"""


def test_ended_while_libreoffice_is_starting(tmp_path):
    """It was not yet known then and kept running."""
    (tmp_path / "tmp").mkdir()
    (tmp_path / "soffice").write_text(OFFICE.format(pid=tmp_path / "pid"))
    (tmp_path / "soffice").chmod(0o755)
    result = subprocess.run([sys.executable, "-c", ENDED_WHILE_STARTING, str(tmp_path)], timeout=30,
                            env={**os.environ, "TMPDIR": str(tmp_path / "tmp")})
    office = int((tmp_path / "pid").read_text())
    try:
        time.sleep(0.2)
        assert result.returncode == -signal.SIGTERM and not list((tmp_path / "tmp").iterdir())
        with pytest.raises(ProcessLookupError):
            os.kill(office, 0)
    finally:
        with suppress(ProcessLookupError):
            os.killpg(office, signal.SIGKILL)


def test_everything_temporary_is_known(opened, samples, tmp_path, monkeypatch):
    """XlsxWriter's own files with the data of the sources stayed behind when the server was ended while it was writing."""
    folder, real, seen = tmp_path / "tmp", Packager._create_package, []
    folder.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(folder))

    def create(self):
        files = real(self)
        seen.append(set(folder.iterdir()) - util.UNFINISHED)
        return files
    monkeypatch.setattr(Packager, "_create_package", create)
    server.beautify_workbook(path=str(samples["crm"]), output=str(tmp_path / "Ausgabe" / "a.xlsx"))
    assert seen == [set()] and not list(folder.iterdir()) and not util.UNFINISHED


FOREIGN = b"made by hand"


@pytest.fixture
def without_office(monkeypatch):
    monkeypatch.setattr(validate, "soffice", lambda: None)


def test_file_that_appears_during_the_build_stays(opened, samples, tmp_path, monkeypatch, without_office):
    """Saved by hand under the same name while the report was being checked."""
    target, real = tmp_path / "Ausgabe" / "r.xlsx", validate.compare

    def compare(*args, **kwargs):
        target.write_bytes(FOREIGN)
        return real(*args, **kwargs)
    monkeypatch.setattr(validate, "compare", compare)
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        server.beautify_workbook(path=str(samples["crm"]), output=str(target))
    assert target.read_bytes() == FOREIGN and list(target.parent.iterdir()) == [target]


def test_pdf_that_appears_during_the_export_stays(opened, samples, tmp_path, monkeypatch, without_office):
    target = tmp_path / "Ausgabe" / "r.xlsx"
    server.beautify_workbook(path=str(samples["crm"]), output=str(target))

    @contextmanager
    def converted(*_):
        target.with_suffix(".pdf").write_bytes(FOREIGN)
        yield samples["crm"]  # stands in for the result of LibreOffice
    monkeypatch.setattr(validate, "converted", converted)
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        server.export_pdf(path=str(target))
    assert target.with_suffix(".pdf").read_bytes() == FOREIGN
    assert {f.name for f in target.parent.iterdir()} == {"r.xlsx", "r.yaml", "r.pdf"}


def answer(tool: str, **arguments) -> str:
    """What the AI gets."""
    return "\n".join(c.text for c in asyncio.run(server.mcp.call_tool(tool, arguments)).content)


def wide(path: Path, columns: int, header: str = "Spalte {}", text: str = "x" * 600, sheets: int = 1) -> Path:
    with xlsxwriter.Workbook(path) as wb:
        for s in range(sheets):
            ws = wb.add_worksheet(f"S{s}")
            for c in range(columns):
                ws.write_column(0, c, [header.format(c), f"a{c}{text}", f"b{c}{text}", f"c{c}{text}"])
    return path


def test_long_samples_get_shorter(opened, tmp_path):
    """7 KB with 80 columns made 128,000 characters: every column is still named, with samples."""
    path = wide(tmp_path / "breit.xlsx", 80)
    text = answer("open_sources", paths=[str(path)])
    table, = json.loads(text)["tables"]
    assert len(text) <= server.MAX_ANSWER and "texts are cut" in json.loads(text)["shortened"]
    assert [c["original"] for c in table["columns"]] == [f"Spalte {c}" for c in range(80)] and table["rows"] == 3
    assert all(s.startswith(f"{k}{i}x") for i, c in enumerate(table["columns"]) for k, s in zip("abc", c["sample"], strict=True))
    longest = server.CATALOG.fetch("SELECT max(length(spalte_7)) FROM breit")
    assert longest == [(602,)]  # the table itself is complete


def test_no_answer_floods_the_ai(opened, tmp_path):
    many = wide(tmp_path / "a.xlsx", 1000, header="Ü" * 200 + " {}")
    text = answer("open_sources", paths=[str(many)])
    result = json.loads(text)
    assert len(text) <= server.MAX_ANSWER and "up to 1000" in result["shortened"]
    assert 80 < len(result["tables"][0]["columns"]) < 1000 and result["tables"][0]["table"] == "a"
    described = asyncio.run(server.mcp.call_tool("describe_table", {"name": "a"})).content
    assert sum(len(c.text) for c in described) <= server.MAX_ANSWER and "up to 1000" in described[-1].text
    sheets = wide(tmp_path / "b.xlsx", 4, sheets=300)
    text = answer("open_sources", paths=[str(sheets)])
    assert len(text) <= server.MAX_ANSWER and "up to 300" in json.loads(text)["shortened"]
    wanted = " UNION ALL BY NAME ".join(f"SELECT 1 AS {'x' * 200}{i}" for i in range(700))
    text = answer("define_dataset", name="d", sql=wanted)
    assert len(text) <= server.MAX_ANSWER and "up to 700" in json.loads(text)["shortened"]


def test_restyling_a_wide_file_keeps_the_answer_short(opened, tmp_path, without_office):
    path = wide(tmp_path / "a.xlsx", 159, header="{} " + "Ü" * 200, text="")
    text = answer("beautify_workbook", path=str(path), output=str(tmp_path / "Ausgabe" / "a.xlsx"))
    result = json.loads(text)
    assert len(text) <= server.MAX_ANSWER and "description" in result["shortened"] and result["check"]["ok"]
    assert "title:" not in result["description"]  # half a description would build a report with parts missing
    assert Path(result["report"]).exists() and len(Path(result["spec"]).read_text(encoding="utf-8")) > 90_000


def test_long_errors_are_shortened(opened, monkeypatch):
    monkeypatch.setattr(server.CATALOG, "describe", lambda _: (_ for _ in ()).throw(ToolError("x" * 200_000)))
    with pytest.raises(ToolError, match="shortened") as error:
        server.describe_table(name="a")
    assert len(str(error.value)) <= server.MAX_ANSWER


def test_normal_answers_are_complete(opened):
    assert "shortened" not in opened and "shortened" not in server.describe_table(name="crm_export")[-1]


def test_shortening_many_wide_sheets_takes_no_time():
    """After every cut the whole answer was measured again: 48 sheets took 15 s, 300 would have taken 10 minutes."""
    columns = [{"name": f"c{c}", "original": f"C{c}", "kind": "text", "sample": ["x" * 300] * 3} for c in range(1000)]
    tables = [{"table": f"t{t}", "columns": columns, "notes": [f"note {n}" for n in range(400)]} for t in range(100)]
    start = time.process_time()
    result = server._limited({"tables": tables})
    assert time.process_time() - start < 8
    assert len(json.dumps(result, ensure_ascii=False, indent=2)) <= server.MAX_ANSWER and len(result["tables"]) > 5
    for lost in ("tables", "columns", "notes"):
        assert f"{lost} " in result["shortened"]
    assert "1000" in result["shortened"] and len(columns) == 1000 and len(columns[0]["sample"][0]) == 300


@pytest.mark.parametrize("last", [0, 380, 392, 396, 400])
def test_query_keeps_to_the_limit_with_its_notes(opened, last):
    """Also if the table alone just fits: then its notes, also the one on the log, went beyond the limit."""
    (access.HOME / "excel-mcp.log").unlink()
    (access.HOME / "excel-mcp.log").mkdir()
    wide = ", ".join(f"repeat('x', {length}) AS s{i}" for i, length in enumerate([395, 395, 395, 395, last]))
    text = answer("query", sql=f"SELECT {wide} FROM range(60)")
    assert "truncated after 50 rows" in text and "missing in the log" in text and len(text) <= server.MAX_ANSWER


def test_the_same_sheet_under_a_new_name_leaves_a_note(opened, tmp_path):
    """The old table stays with the wrong numbers, and so do the datasets on it."""
    path = tmp_path / "us.csv"
    path.write_text("Region;Umsatz\nNord;1,234\nWest;2,500\n", encoding="utf-8")
    assert server.open_sources(paths=[str(path)])["tables"][0]["table"] == "us"
    result = server.open_sources(paths=[str(path)], locale="en-US", name="sales")["tables"][0]
    assert "table 'us' still has this sheet as read before" in " ".join(result["notes"])
    again = server.open_sources(paths=[str(path)], locale="en-US")["tables"][0]
    assert again["table"] == "sales" and "table 'us' still" in " ".join(again["notes"])
    third = server.open_sources(paths=[str(path)], locale="en-US", name="third")["tables"][0]
    assert "tables 'us', 'sales' still have this sheet as read before" in " ".join(third["notes"])


def test_beautified_file_with_the_wrong_header_row(opened, tmp_path):
    """The way beautify_workbook describes: header_row alone is not enough, the SQL names the columns of the old one."""
    path = tmp_path / "export.csv"
    path.write_text("Export;CRM;2026\nRegion;Umsatz;Monat\nNord;10;1\n", encoding="utf-8")
    output = str(tmp_path / "Ausgabe" / "export.xlsx")
    text = server.beautify_workbook(path=str(path), output=output)["description"].replace("header_row: 1", "header_row: 2")
    with pytest.raises(ToolError, match="SQL rejected"):
        server.build_report(spec=text, output=output)
    text = re.sub(r"SELECT .* FROM", 'SELECT region AS "Region", umsatz AS "Umsatz", monat AS "Monat" FROM', text)
    assert server.build_report(spec=text, output=output)["check"]["ok"]
    hint = " ".join(server.beautify_workbook.__doc__.split())
    assert "change header_row in the spec and the column names in the SQL" in hint


def test_a_chosen_header_row_counts(opened, tmp_path):
    path = tmp_path / "export.csv"
    path.write_text("Export;CRM;2026\nRegion;Umsatz;Monat\nNord;10;1\n", encoding="utf-8")
    for chosen, row, names in [(None, 1, ["export", "crm", "_2026"]), (2, 2, ["region", "umsatz", "monat"])]:
        table = server.open_sources(paths=[str(path)], header_row=chosen)["tables"][0]
        assert table["header_row"] == row and [c["name"] for c in table["columns"]] == names
    text = f"title: T\nlocale: de\nsources: {{s: {{path: {path}, header_row: 2}}}}\ndatasets: {{d: FROM s}}"
    output = tmp_path / "Ausgabe" / "t.xlsx"
    server.build_report(spec=text, output=str(output))
    rows = load_workbook(output)["Daten d"].iter_rows(values_only=True)
    assert [row[1] for row in rows][:2] == ["umsatz", 10]


def test_a_code_that_may_be_a_currency_is_reported_on_opening(opened, tmp_path):
    """Only the report said so."""
    path = tmp_path / "q.csv"
    path.write_text("Region;Q1 SEK;Q2 (SEK)\nNord;5;5\n", encoding="utf-8")
    notes = server.open_sources(paths=[str(path)])["tables"][0]["notes"]
    assert [n for n in notes if "may be" in n] == [
        "'Q1 SEK': SEK may be a currency or something else – if it is one, name the column \"… (SEK)\" in the SQL"]


@pytest.mark.parametrize("currency,said", [(None, 1), ("SEK", 0)])
def test_a_styled_file_reports_such_a_code_once(opened, tmp_path, monkeypatch, currency, said):
    monkeypatch.setattr("excel_mcp.validate.soffice", lambda: None)
    path = tmp_path / "q.csv"
    path.write_text("Region;Q1 SEK\nNord;5\n", encoding="utf-8")
    notes = server.beautify_workbook(path=str(path), output=str(tmp_path / "Ausgabe" / "q.xlsx"), currency=currency)["notes"]
    assert sum("something else" in n for n in notes) == said
