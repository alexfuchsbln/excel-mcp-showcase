"""Check: every formula yields the expected value after recalculation – and there are no other formulas."""
import re
import tempfile
import zipfile
from datetime import date
from pathlib import Path

import pytest
import xlsxwriter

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
    assert computed_values(path) == {("S", "B1"): "#DIV/0!"}
    check = compare(path, {("S", "B1"): 42})
    assert check["errors"] == ["S!B1: #DIV/0!"] and not check["ok"]


@needs_lo
def test_libreoffice_locale_is_fixed(tmp_path):
    """How LibreOffice reads text as a number depended on the machine's locale (CI: en-US) – now always de-DE."""
    path = book(tmp_path, {"A1": '=VALUE("1,5")'})
    assert computed_values(path) == {("S", "A1"): 1.5}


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


@needs_lo
def test_temp_files_removed_on_error(tmp_path):
    broken = tmp_path / "kaputt.xlsx"
    broken.write_bytes(b"PK\x03\x04 kein Excel")
    before = set(Path(tempfile.gettempdir()).glob("excel-mcp-*"))
    with pytest.raises(ToolError):
        computed_values(broken)
    assert set(Path(tempfile.gettempdir()).glob("excel-mcp-*")) == before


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
