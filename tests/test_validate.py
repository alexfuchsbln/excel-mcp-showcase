"""Check: every formula yields the expected value after recalculation – and there are no other formulas."""
import os
import re
import tempfile
import time
import zipfile
from datetime import date
from pathlib import Path
from xml.etree import ElementTree

import pytest
import xlsxwriter

from excel_mcp import validate
from excel_mcp.util import ToolError
from excel_mcp.validate import compare, computed_values, formula_cells

from .conftest import needs_lo


def book(tmp_path, cells: dict, name="t.xlsx") -> Path:
    """Workbook with cells {"A1": value or "=formula"}; text starting with = is written as a formula."""
    path = tmp_path / name
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("S")
    for coord, value in cells.items():
        ws.write(coord, value)
    wb.close()
    return path


def with_cached_value(path: Path, coord: str, value: str) -> Path:
    """Enters a stored formula value, as Excel does when saving."""
    out = path.with_name("cached.xlsx")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for item in src.infolist():
            data = src.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rf'(<c r="{coord}"[^>]*><f>[^<]*</f>)<v>[^<]*</v>'.encode(), rf"\1<v>{value}</v>".encode(), data)
            dst.writestr(item, data)
    return out


def test_formula_cells_by_cell_type(tmp_path):
    path = tmp_path / "text.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("S")
    ws.write_string("A1", '=WEBSERVICE("https://example.com")')  # text, not a formula
    ws.write_formula("A2", "=1+1")
    wb.close()
    assert formula_cells(path) == {("S", "A2")}


def test_structure_without_libreoffice(tmp_path, monkeypatch):
    monkeypatch.setattr("excel_mcp.validate.soffice", lambda: None)
    path = book(tmp_path, {"A1": 1, "A2": "=A1*2", "A3": '=IFERROR(WEBSERVICE("x"),"")'})
    check = compare(path, {("S", "A2"): 2, ("S", "B9"): 1})
    assert not check["ok"] and not check["recalculated"]
    assert check["errors"] == ["S!A3: formula without expected value", "S!B9: expected formula missing"]


@needs_lo
def test_recalculation_ignores_cached_values(tmp_path):
    path = with_cached_value(book(tmp_path, {"A1": 0, "B1": "=1/A1"}), "B1", "42")
    assert computed_values(path, formula_cells(path)) == {("S", "B1"): "#DIV/0!"}
    check = compare(path, {("S", "B1"): 42})
    assert check["errors"] == ["S!B1: #DIV/0!"] and not check["ok"]


@needs_lo
def test_libreoffice_locale_is_fixed(tmp_path):
    """How LibreOffice reads text as a number depended on the machine's locale (CI: en-US) – now always de-DE."""
    path = book(tmp_path, {"A1": '=VALUE("1,5")'})
    assert computed_values(path, formula_cells(path)) == {("S", "A1"): 1.5}


@needs_lo
def test_compare_values_and_dates(tmp_path):
    xlsx = tmp_path / "d.xlsx"
    wb = xlsxwriter.Workbook(xlsx)
    ws = wb.add_worksheet("S")
    ws.write_datetime("A1", date(2026, 4, 3), wb.add_format({"num_format": "DD.MM.YYYY"}))
    ws.write_formula("A2", "=A1", wb.add_format({"num_format": "DD.MM.YYYY"}))  # comes back as a date
    ws.write_formula("A3", "=2+3")
    wb.close()
    assert compare(xlsx, {("S", "A2"): 46115, ("S", "A3"): 5})["ok"]
    check = compare(xlsx, {("S", "A2"): 46115, ("S", "A3"): 6})
    assert check["mismatches"] == ["S!A3: formula 5, expected 6"]


@pytest.mark.parametrize("stored,expected,slack,ok", [
    ("100000", 100_000.00005, 0, True), ("100000", 100_000.0002, 0, False), ("100500", 100_000, 0, False),
    ("0.1", 0.1000000005, 0, True), ("0.1", 0.100000002, 0, False),
    ("-100000", -100_000.00005, 0, True), ("-100000", -100_000.0002, 0, False), ("-100500", -100_000, 0, False),
    ("100000", 100_000.3, 0.5, True), ("100000", 100_000.6, 0.5, False),
])
def test_tolerance_is_only_for_rounding(tmp_path, stored, expected, slack, ok):
    """1e-9 of the value, at least of 1, plus the slack of the cell: a formula that is 0.5 % off must not count as checked."""
    path = with_cached_value(book(tmp_path, {"A1": 0, "B1": "=A1+1"}), "B1", stored)
    check = compare(path, {("S", "B1"): expected}, stored=True, slack={("S", "B1"): slack})
    assert check["ok"] is ok and len(check["mismatches"]) == (not ok) and check["errors"] == []


HALF = 'while [ "$1" != --outdir ]; do shift; done; mkdir -p "$2"; echo half > "$2/t.xlsx"; exit 1'


@pytest.mark.parametrize("office,timeout,message", [
    (HALF, 60, "could not convert"), ("exit 1", 60, "could not convert"),
    ("exit 0", 60, "could not convert"), ("sleep 60", 1, "did not respond")])
def test_temp_files_removed_on_error(tmp_path, monkeypatch, office, timeout, message):
    """LibreOffice fails, also with half a file, delivers nothing or hangs."""
    program, temporary = tmp_path / "soffice", tmp_path / "tmp"
    program.write_text(f"#!/bin/sh\n{office}\n")
    program.chmod(0o755)
    temporary.mkdir()
    monkeypatch.setattr("excel_mcp.validate.soffice", lambda: str(program))
    monkeypatch.setattr("excel_mcp.validate.TIMEOUT", timeout)
    monkeypatch.setattr(tempfile, "tempdir", str(temporary))
    with pytest.raises(ToolError, match=message):
        computed_values(book(tmp_path, {"A1": "=1+1"}), {("S", "A1")})
    assert not list(temporary.iterdir())


def test_nothing_that_libreoffice_started_keeps_running(tmp_path, monkeypatch):
    program, pid = tmp_path / "soffice", tmp_path / "pid"
    program.write_text(f"#!/bin/sh\nsleep 60 > /dev/null 2>&1 &\necho $! > '{pid}'\nexit 1\n")
    program.chmod(0o755)
    monkeypatch.setattr("excel_mcp.validate.soffice", lambda: str(program))
    with pytest.raises(ToolError, match="could not convert"):
        computed_values(book(tmp_path, {"A1": "=1+1"}), {("S", "A1")})
    child, end = int(pid.read_text()), time.monotonic() + 5
    with pytest.raises(ProcessLookupError):  # collected by the system a moment later
        while time.monotonic() < end:
            os.kill(child, 0)
            time.sleep(0.05)


def test_compare_stored_values_without_libreoffice(tmp_path, monkeypatch):
    """Existing reports: stored values against SQL – LibreOffice never gets the file."""
    monkeypatch.setattr("excel_mcp.validate.converted", lambda *a: pytest.fail("LibreOffice started"))
    path = with_cached_value(book(tmp_path, {"A1": 0, "B1": "=A1+1"}), "B1", "42")
    assert compare(path, {("S", "B1"): 42}, stored=True) == {
        "formulas": 1, "recalculated": False, "mismatches": [], "errors": [], "ok": True}
    assert compare(path, {("S", "B1"): 43}, stored=True)["mismatches"] == ["S!B1: formula 42, expected 43"]


def test_formula_without_result_is_an_error(tmp_path, monkeypatch):
    """If LibreOffice does not return a formula cell, that is an error – not silently ok."""
    monkeypatch.setattr("excel_mcp.validate.soffice", lambda: "/bin/soffice")
    monkeypatch.setattr("excel_mcp.validate.computed_values", lambda path, cells=None: {})
    check = compare(book(tmp_path, {"A1": 1, "A2": "=A1*2"}), {("S", "A2"): 2})
    assert check["errors"] == ["S!A2: no result"] and not check["ok"]


def test_data_sheets_are_compared_in_any_order(tmp_path):
    """Without ORDER BY DuckDB returns the rows in changing order – that is not a change of the data."""
    from excel_mcp.validate import data_differences
    path = tmp_path / "d.xlsx"
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet("Daten")
    for r, row in enumerate([["a", "b"], ["x", 1], ["y", 2], ["y", 2], ["Gesamt", 5]]):
        ws.write_row(r, 0, row)
    wb.close()
    same = {"Daten": (["a", "b"], [("y", 2), ("x", 1), ("y", 2)], True)}
    assert data_differences(path, same) == []
    assert data_differences(path, {"Daten": (["a", "b"], [("y", 2), ("x", 1), ("x", 1)], True)}) == [
        "Daten: 1 rows differ"]  # duplicate replaced: the count matters
    assert data_differences(path, {"Daten": (["a", "c"], [], False)}) == ["Daten: column headers differ"]


def test_forged_dimension_is_refused(tmp_path):
    """A forged "own" report with <dimension ref="A1:XFD1048576"> kept formula_cells busy for about 15 minutes."""
    source, path = book(tmp_path, {"A1": 1, "A2": "=A1*2"}), tmp_path / "gross.xlsx"
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w") as dst:
        for item in src.infolist():
            data = src.read(item).replace(b'<dimension ref="A1:A2"/>', b'<dimension ref="A1:XFD1048576"/>')
            dst.writestr(item, data)
    with pytest.raises(ToolError, match="too large"):
        formula_cells(path)


def test_profile_locks_macros_and_links():
    """LibreOffice ignores a wrong path without a word, then the second line of defence is missing."""
    name = "{http://openoffice.org/2001/registry}"
    found = {(item.get(f"{name}path"), prop.get(f"{name}name"), prop.findtext("value"))
             for item in ElementTree.fromstring(validate._PROFILE.format(locale="de-DE").encode()) for prop in item}
    assert found == {
        ("/org.openoffice.Office.Calc/Formula/Load", "OOXMLRecalcMode", "0"),  # always
        ("/org.openoffice.Setup/L10N", "ooSetupSystemLocale", "de-DE"),
        ("/org.openoffice.Office.Calc/Content/Update", "Link", "1"),  # never
        ("/org.openoffice.Office.Common/Security/Scripting", "DisableMacrosExecution", "true"),
        ("/org.openoffice.Office.Common/Security/Scripting", "BlockUntrustedRefererLinks", "true")}
