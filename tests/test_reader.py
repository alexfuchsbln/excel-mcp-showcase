import time
import zipfile
from datetime import date, datetime

import pytest

from excel_mcp.reader import ERROR, read
from excel_mcp.util import ToolError

from .conftest import workbook


def test_xlsx_all_sheets_values_only(samples):
    sheets = read(samples["kst"])
    assert list(sheets) == ["Stammdaten", "Budget"]
    assert sheets["Stammdaten"][0] == ["Kostenstelle", "Bezeichnung", "Region", "Bereich"]
    plan = read(samples["plan"])["Plan"]
    assert plan[1][:3] == [None, "Plan 2026", None]  # merged cell: value only in the first cell, empty is None


def test_csv_windows_1252_semicolon(samples):
    rows = read(samples["erp"])["erp_buchungen"]
    assert rows[0] == ["Buchungsdatum", "Kostenstelle", "Kostenart", "Betrag EUR"]
    assert any(row[2] == "Löhne" for row in rows[1:]) and len(rows) == 121


@pytest.mark.parametrize("text,expected", [
    ("Datum,Betrag\n31.12.2026,\"1,5\"\n", [["Datum", "Betrag"], ["31.12.2026", "1,5"]]),
    ("Name\nNord\nSüd\n", [["Name"], ["Nord"], ["Süd"]]),  # one column: no delimiter detectable
])
def test_csv_utf8_variants(tmp_path, text, expected):
    path = tmp_path / "x.csv"
    path.write_text(text, encoding="utf-8")
    assert read(path)["x"] == expected


@pytest.mark.parametrize("encoding", ["utf-16", "utf-16-be"])
def test_csv_utf16_with_bom(tmp_path, encoding):
    """cp1252 read UTF-16 as garbage without an error: headers like 'ÿþRegion', values full of null bytes."""
    path = tmp_path / "x.csv"
    bom = "\ufeff" if encoding == "utf-16-be" else ""  # "utf-16" writes its BOM itself
    path.write_bytes(f"{bom}Region;Umsatz\nNord;1,5\n".encode(encoding))
    assert read(path)["x"] == [["Region", "Umsatz"], ["Nord", "1,5"]]


def test_csv_with_null_bytes_is_refused(tmp_path):
    path = tmp_path / "x.csv"
    path.write_bytes("Region;Umsatz\n".encode("utf-16-le"))  # without BOM
    with pytest.raises(ToolError, match="null bytes"):
        read(path)


def test_dates_come_as_values(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.append(["Datum"])
    wb.active.append([datetime(2026, 5, 1)])
    wb.save(tmp_path / "d.xlsx")
    assert read(tmp_path / "d.xlsx")["Sheet"][1][0] == date(2026, 5, 1)  # calamine: midnight → date


def test_broken_file(tmp_path):
    path = tmp_path / "kaputt.xlsx"
    path.write_bytes(b"PK\x03\x04 kein Excel")
    with pytest.raises(ToolError, match="not readable"):
        read(path)


@pytest.mark.parametrize("cell", ["XFD1048576", "ALL1048576", "B1048576"])
def test_far_away_cell_is_refused_before_calamine(tmp_path, monkeypatch, cell):
    """Attack: tiny file, but one cell far down and to the right – calamine allocated the whole area (over 3 GB)
    before the size was checked. Now the sheet XML is read as a stream beforehand; calamine never sees the file."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.active["A1"] = "x"
    wb.active[cell] = "y"
    wb.save(tmp_path / "bombe.xlsx")
    assert (tmp_path / "bombe.xlsx").stat().st_size < 10_000
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    with pytest.raises(ToolError, match="too large"):
        read(tmp_path / "bombe.xlsx")


def ods(path, content: str) -> None:
    """Smallest ODS file: mimetype, manifest and content.xml."""
    import zipfile
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:'
                   'names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" '
                   'manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/><manifest:file-entry '
                   'manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>')
        z.writestr("content.xml", '<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:'
                   'opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
                   'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet>'
                   f'<table:table table:name="S">{content}</table:table></office:spreadsheet></office:body>'
                   '</office:document-content>')


def test_repeated_ods_cells_are_refused_before_calamine(tmp_path, monkeypatch):
    """ODS repeats cells via an attribute – one filled cell 16,384 times in 100,000 rows would be 1.6 billion cells."""
    cell = '<table:table-cell table:number-columns-repeated="16384"><text:p>x</text:p></table:table-cell>'
    ods(tmp_path / "bombe.ods", f'<table:table-row table:number-rows-repeated="100000">{cell}</table:table-row>')
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    with pytest.raises(ToolError, match="too large"):
        read(tmp_path / "bombe.ods")


def test_empty_repeats_in_ods_are_fine(tmp_path):
    """LibreOffice writes empty rows and columns up to the edge as a repetition – that is not a bomb."""
    rows = ('<table:table-row><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell>'
            '<table:table-cell table:number-columns-repeated="16383"/></table:table-row>'
            '<table:table-row table:number-rows-repeated="1048575"><table:table-cell '
            'table:number-columns-repeated="16384"/></table:table-row>')
    ods(tmp_path / "leer.ods", rows)
    assert read(tmp_path / "leer.ods")["S"][0][0] == "a"


def test_unpacked_size_and_cell_text_are_limited(tmp_path, monkeypatch):
    """Zip bomb via text length: first the unpacked size, then cell text at most as long as in Excel."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.active["A1"] = "x" * 40_000
    wb.save(tmp_path / "lang.xlsx")
    assert len(read(tmp_path / "lang.xlsx")["Sheet"][0][0]) == 32_767
    monkeypatch.setattr("excel_mcp.reader.MAX_UNPACKED", 10_000)
    with pytest.raises(ToolError, match="unpacked"):
        read(tmp_path / "lang.xlsx")


def test_blank_csv_lines_take_no_memory(tmp_path, monkeypatch):
    """Attack: 50 MB of blank lines became millions of empty lists (over 4 GB) – now they are skipped."""
    (tmp_path / "leer.csv").write_text("a\n" + "\n" * 1_000_000 + "b\n", encoding="utf-8")
    assert read(tmp_path / "leer.csv")["leer"] == [["a"], ["b"]]
    monkeypatch.setattr("excel_mcp.reader.MAX_CELLS", 1000)
    (tmp_path / "zeilen.csv").write_text("a\n" * 2000, encoding="utf-8")
    with pytest.raises(ToolError, match="too large"):
        read(tmp_path / "zeilen.csv")


@pytest.mark.parametrize("text,message", [
    (";".join(["a"] * 2000) + "\n", "columns"),
    ("a\n" + "x" * 200_000 + "\n", "not readable"),  # field above the csv limit of 128 KB
])
def test_csv_limits(tmp_path, text, message):
    path = tmp_path / "x.csv"
    path.write_text(text, encoding="utf-8")
    with pytest.raises(ToolError, match=message):
        read(path)


def test_csv_with_undefined_windows_byte(tmp_path):
    path = tmp_path / "x.csv"
    path.write_bytes(b"Name;Wert\nA\x81B;1\n")  # 0x81 is neither UTF-8 nor Windows-1252
    assert read(path)["x"][1] == ["A\x81B", "1"]


def test_formulas_never_arrive_as_text(tmp_path):
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.append(["Wert", "Doppelt", "Netz"])
    wb.active.append([2, "=A2*2", '=WEBSERVICE("https://example.com")'])
    wb.save(tmp_path / "f.xlsx")
    values = [v for row in read(tmp_path / "f.xlsx")["Sheet"] for v in row]
    assert not any(isinstance(v, str) and v.startswith("=") for v in values)


@pytest.mark.parametrize("newline", ["\n", "\r\n"])
@pytest.mark.parametrize("lines,first,last", [
    (["Invoice,Date,Amount", '1,03/02/2026,"£1,250.00"', "2,05/02/2026,£980.50"], 3, ["2", "05/02/2026", "£980.50"]),
    (["Sales Report 2026", "", "Region,Amount", "North,5.5", "South,7.25"], 1, ["South", "7.25"]),
    (["Umsätze Nord, Süd", "Region;Umsatz", "Nord;1.234,50", "Süd;2,5"], 1, ["Süd", "2,5"]),
    (["a;b;c", "1,5;2,5;3,5", "4,5;5,5;6,5"], 3, ["4,5", "5,5", "6,5"]),
    (["Betrag", "1,5", "2,5"], 1, ["2,5"]), (["Name", "Müller, Hans", "Schulz, Eva"], 1, ["Schulz, Eva"]),
    (["Betrag", "1,50 EUR", "2,50 EUR"], 1, ["2,50 EUR"]),
    (["Übersicht, Januar 2026", "Erstellt am 12.12.2026, 08:15 Uhr", "", "Region;Ort;Umsatz", "Nord;Bonn;1.234,50",
      "Ost;Halle;1,25"], 1, ["Ost", "Halle", "1,25"]),
    ([";2024;2025;2026", "Nord;1,5;2,5;3,5", "Süd;4,5;5,5;6,5"], 4, ["Süd", "4,5", "5,5", "6,5"]),
    ([",2024,2025", "North,1,2"], 3, ["North", "1", "2"]),
    (["Region;Monat;Umsatz", "Nord;Jan;1,5", "Nord;Feb;2,5", "Summe Nord;4,0", "Süd;Jan;1,5", "Süd;Feb;2,5"], 3,
     ["Süd", "Feb", "2,5"]),
    (["Name;Betrag;Bemerkung", "A;1,50;ok", "B;2,50", "C;3,50;x"], 3, ["C", "3,50", "x"]),
    (["Name, Vorname;Stunden, gesamt", "Müller, Hans;7,5"], 2, ["Müller, Hans", "7,5"]),
    (["a\tb", "1,5\t2"], 2, ["1,5", "2"]), (["a|b", "1|2"], 2, ["1", "2"]),
])
def test_csv_delimiter(tmp_path, newline, lines, first, last):
    """csv.Sniffer gave up on Windows line ends and title rows – an English file ended up in a single column."""
    path = tmp_path / "x.csv"
    path.write_bytes(newline.join([*lines, ""]).encode())
    rows = read(path)["x"]
    assert len(rows[0]) == first and rows[-1] == last


@pytest.mark.parametrize("newline", ["\n", "\r"])  # \r: Excel "CSV (Macintosh)"
def test_csv_delimiter_in_a_large_file(tmp_path, newline):
    (tmp_path / "x.csv").write_text(newline.join(["Region,Amount", *["North,5.5"] * 20_000]), encoding="utf-8", newline="")
    assert {len(row) for row in read(tmp_path / "x.csv")["x"]} == {2}


def test_error_cells_are_not_just_empty(tmp_path):
    """calamine delivers #DIV/0! as empty text. Two sheets whose file parts are not in the order of the workbook."""
    wb = workbook(["K", "Wert"], ["A", 10], ["B", "#DIV/0!"], ["C", None])
    wb.active.title = "Zahlen & mehr"
    wb.create_sheet("Ohne", 0).append(["nur", "Text"])
    wb.save(tmp_path / "a.xlsx")
    sheets = read(tmp_path / "a.xlsx")
    assert sheets["Zahlen & mehr"] == [["K", "Wert"], ["A", 10], ["B", ERROR], ["C", None]] and sheets["Ohne"] == [["nur", "Text"]]


def test_crafted_error_cells(tmp_path):
    """One endless attribute took 37 seconds, error cells in sheets nobody reads 2.6 GB."""
    workbook(["K", "Wert"], ["A", "#DIV/0!"]).save(tmp_path / "a.xlsx")
    with zipfile.ZipFile(tmp_path / "a.xlsx") as old, zipfile.ZipFile(tmp_path / "b.xlsx", "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            new.writestr(name, data.replace(b"<sheet ", b"<sheet " + b"a" * 80_000 + b" ") if name == "xl/workbook.xml" else data)
    start = time.perf_counter()
    try:
        read(tmp_path / "b.xlsx")
    except ToolError:
        pass
    assert time.perf_counter() - start < 2
