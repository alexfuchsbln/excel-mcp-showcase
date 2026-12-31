import re
import time
import tracemalloc
import zipfile
from datetime import date, datetime
from pathlib import Path

import pytest
import xlsxwriter
from python_calamine import CalamineWorkbook

from excel_mcp import extent
from excel_mcp.reader import ERROR, NO_RESULT, Swallowed, limits, read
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


NAMESPACE = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
SMALL = '<row r="1"><c r="A1"><v>1</v></c></row>'
FAR = SMALL + '<row r="300"><c r="D300"><v>1</v></c></row>'


def crafted(path, body: str, parts: dict | None = None, replaced: dict | None = None, declared: str = ""):
    """An xlsx/xlsm whose only sheet has these rows; parts: further or renamed parts, replaced: text in all other parts."""
    workbook(["x"]).save(path.with_suffix(".tmp"))
    sheet = f'<?xml version="1.0"{declared}?><worksheet {NAMESPACE}><sheetData>{body}</sheetData></worksheet>'
    with zipfile.ZipFile(path.with_suffix(".tmp")) as old, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        contents = {name: old.read(name).decode() for name in old.namelist()}
        for name, text in contents.items():
            for a, b in (replaced or {}).items():
                assert any(a in other for other in contents.values())
                text = text.replace(a, b)
            contents[name] = text
        del contents["xl/worksheets/sheet1.xml"]
        for name, text in {**contents, **({"xl/worksheets/sheet1.xml": sheet} if not parts else
                                          {n: sheet if part is None else part for n, part in parts.items()})}.items():
            new.writestr(name, text)
    return path


@pytest.fixture
def small_limits(monkeypatch):
    """Nothing big is ever allocated here: 1,000 cells are the limit, and calamine must not see the file."""
    monkeypatch.setattr("excel_mcp.reader.MAX_CELLS", 1000)
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))


@pytest.mark.parametrize("body", [
    FAR.replace('"', "'"), FAR.replace("D300", "d300"), FAR.replace('r="300"', ""), FAR.replace('r="D3', 'x=">" r="D3'),
    FAR.replace('r="D3', 'z:r="A1" r="D3'), FAR.replace('r="D3', "x='r=\"A1\"' r=\"D3"), FAR.replace('r="D3', 'r="A1" r="D3'),
    FAR.replace("<c ", "<x-y:c ").replace("</c>", "</x-y:c>"), FAR.replace("<v>1</v>", '<v><![CDATA[<row r="1"><c r="A1">]]></v>'),
])
def test_far_away_cell_in_any_spelling(tmp_path, small_limits, body):
    """The text search saw only the usual spelling, calamine reads them all."""
    with pytest.raises(ToolError, match="too large|not readable"):
        read(crafted(tmp_path / "a.xlsx", body))


@pytest.mark.parametrize("part,target", [
    ("xl/blatt/s.xml", "/xl/blatt/s.xml"), ("xl/Worksheets/sheet1.xml", "/xl/worksheets/sheet1.xml"),
    ("xl/worksheets/s.bin", "/xl/worksheets/s.bin"), ("xl\\worksheets\\sheet1.xml", "/xl/worksheets/sheet1.xml"), ("s.xml", "/s.xml")])
def test_far_away_cell_in_any_part(tmp_path, small_limits, part, target):
    """Only .xml parts in xl/worksheets/ were looked at."""
    replaced = {"/xl/worksheets/sheet1.xml": target}
    with pytest.raises(ToolError, match="too large"):
        read(crafted(tmp_path / "a.xlsx", FAR, {part: None}, replaced))


@pytest.mark.parametrize("body,options", [
    (SMALL, {"parts": {"xl/worksheets/sheet1.xml": None, "xl/WORKSHEETS/sheet1.xml": FAR}}),  # which one is meant?
    (SMALL, {"replaced": {"</Relationships>": '<Relationship Id="rId1" Target="/xl/styles.xml" Type="x"/></Relationships>'}}),
    (SMALL, {"replaced": {'r:id="rId1"': 'x:id="rId2" r:id="rId1"'}}),
    (SMALL, {"parts": {"xl/worksheets/sheet1.xml": f'<!DOCTYPE worksheet [<!ENTITY a "b">]><worksheet {NAMESPACE}/>'}}),
    (SMALL, {"replaced": {'r:id="rId1"': 'r:id="rId1" id="rId2"'}}), (SMALL + "<row>", {}),
    ('<row r="1"><c r="A1"><c r="D20"/></c></row>', {}), ('<row r="1"><c r="$A$1"/></row>', {})])
def test_ambiguous_or_damaged_files_are_refused(tmp_path, small_limits, body, options):
    """Where calamine could understand something else than the check."""
    with pytest.raises(ToolError, match="not readable"):
        read(crafted(tmp_path / "a.xlsx", body, **options))


def rewritten(path, change, target="b.xlsx"):
    """The same zip with other entries: change gets and returns a list of (name or ZipInfo, content)."""
    with zipfile.ZipFile(path) as old:
        entries = change([(name, old.read(name)) for name in old.namelist()])
    with zipfile.ZipFile(path.with_name(target), "w", zipfile.ZIP_DEFLATED) as new:
        for name, data in entries:
            new.writestr(name, data)
    return path.with_name(target)


def moved(entries: list, folder: str, workbook_name: str = "workbook.xml") -> list:
    """The workbook lies in another folder, or has another name."""
    names = {"xl/workbook.xml": f"{folder}/{workbook_name}", "xl/_rels/workbook.xml.rels": f"{folder}/_rels/{workbook_name}.rels"}
    return [(names.get(n, n.replace("xl/", f"{folder}/")), d.replace(b"xl/workbook.xml", f"{folder}/{workbook_name}".encode())
             .replace(b"/xl/", f"/{folder}/".encode())) for n, d in entries]


def test_workbook_in_another_place(tmp_path, monkeypatch):
    """_rels/.rels says where the workbook is: refused as damaged, or another one was checked than read."""
    small, far = crafted(tmp_path / "small.xlsx", SMALL), crafted(tmp_path / "far.xlsx", FAR)
    assert read(rewritten(small, lambda e: moved(e, "xl", "workbook2.xml"))) == {"Sheet": [[1]]}
    assert read(rewritten(small, lambda e: moved(e, "daten"))) == {"Sheet": [[1]]}
    monkeypatch.setattr("excel_mcp.reader.MAX_CELLS", 1000)
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    with zipfile.ZipFile(small) as z:
        harmless = [(n, z.read(n)) for n in z.namelist() if n.startswith("xl/")]
    with pytest.raises(ToolError, match="too large"):
        read(rewritten(far, lambda e: moved(e, "daten") + harmless))


def test_calamine_only_sees_what_was_checked(tmp_path, monkeypatch):
    """Two programs may understand one zip differently: calamine gets a copy with the checked parts, under plain names."""
    path = rewritten(crafted(tmp_path / "a.xlsx", SMALL, replaced={"/xl/worksheets/sheet1.xml": "./worksheets/sheet1.xml"}),
                     lambda e: [*e, ("xl/./worksheets/sheet1.xml", b"other"), ("xl/media/x.bin", b"more")])
    seen = []
    real = CalamineWorkbook.from_path

    def spy(copy):
        with zipfile.ZipFile(copy) as z:
            seen.append((copy, set(z.namelist())))
        return real(copy)
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", spy)
    assert read(path) == {"Sheet": [[1]]}
    (copy, names), = seen
    assert names == {"_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml",
                     "xl/worksheets/sheet1.xml"}
    assert copy != str(path) and not Path(copy).exists()


def test_ods_with_trailing_bytes_is_not_read_unchecked(tmp_path, small_limits):
    ods(tmp_path / "a.ods", ROW.format(TEXT))
    with (tmp_path / "a.ods").open("ab") as f:
        f.write(b"x" * 65_540)  # Python finds no zip any more, calamine still does
    with pytest.raises(ToolError, match="not readable"):
        read(tmp_path / "a.ods")


@pytest.mark.parametrize("junk", [
    "<a>" * 600_000 + "</a>" * 600_000,
    "".join(f"<a{i}/>" for i in range(500_000)),
    "<a b='" + "x" * 8_000_000 + "'/>", "😀" + "x" * 20_000_000])
def test_the_check_itself_takes_little_memory(tmp_path, junk):
    """10 MB of nested tags took 300 MB, so the allowed 300 MB would have taken 9 GB."""
    path = crafted(tmp_path / "a.xlsx", SMALL + "</sheetData>" + junk + "<sheetData>")
    tracemalloc.start()
    try:
        with pytest.raises(ToolError, match="not readable"):
            read(path)
        assert tracemalloc.get_traced_memory()[1] < 60_000_000
    finally:
        tracemalloc.stop()


def test_damaged_styles_are_refused(tmp_path):
    """The file was read, but its currencies and percent signs were silently lost."""
    with pytest.raises(ToolError, match="not readable"):
        read(crafted(tmp_path / "a.xlsx", SMALL, replaced={"</styleSheet>": '<x name="A & B"/></styleSheet>'}))


def test_harmless_oddities_are_read(tmp_path):
    body = '<row r="1"><c r="A1"><!-- Notiz --><v>1</v></c></row>'
    assert read(crafted(tmp_path / "a.xlsx", body)) == {"Sheet": [[1]]}
    ods(tmp_path / "a.ods", "<table:table-row>" + TEXT + "</table:table-row>")
    doctype = b'<!DOCTYPE manifest:manifest PUBLIC "-//OpenOffice.org//DTD Manifest 1.0//EN" "Manifest.dtd"><manifest:manifest/>'
    old = rewritten(tmp_path / "a.ods", lambda e: [(n, doctype if "manifest" in n else d) for n, d in e], "b.ods")
    assert read(old) == {"S": [["x", "x", "x"]]}


def test_password_protected_files_say_so(tmp_path):
    ods(tmp_path / "a.ods", "")
    locked = b"<m><manifest:file-entry><manifest:encryption-data/></manifest:file-entry></m>"
    tables = rewritten(tmp_path / "a.ods", lambda e: [(n, locked if "manifest" in n else b"\x01\x02") for n, d in e], "b.ods")
    (tmp_path / "c.xlsx").write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(600))
    for path in (tables, tmp_path / "c.xlsx"):
        with pytest.raises(ToolError, match="password-protected"):
            read(path)


def test_encoding_cannot_hide_cells(tmp_path, small_limits):
    with pytest.raises(ToolError, match="too large|not readable"):
        read(crafted(tmp_path / "a.xlsx", FAR, declared=' encoding="cp037"'))


@pytest.mark.parametrize("cell", ["XFD1048576", "B1048576"])
def test_xlsm_is_checked_like_xlsx(tmp_path, monkeypatch, cell):
    path = crafted(tmp_path / "a.xlsm", f'<row r="1"><c r="{cell}"><v>1</v></c></row>', replaced={
        "spreadsheetml.sheet.main+xml": "ms-excel.sheet.macroEnabled.main+xml"})
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    with pytest.raises(ToolError, match="too large"):
        read(path)


def test_xlsm_values_errors_and_formulas(tmp_path):
    body = ('<row r="1"><c r="A1"><v>1.5</v></c><c r="B1" t="e"><v>#DIV/0!</v></c><c r="C1"><f>A1*2</f></c>'
            '<c r="D1" t="str"><v>Süd</v></c></row>')
    assert read(crafted(tmp_path / "a.xlsm", body)) == {"Sheet": [[1.5, ERROR, NO_RESULT, "Süd"]]}


ROW = '<table:table-row table:number-rows-repeated="2000">{}</table:table-row>'
TEXT = '<table:table-cell office:value-type="string" table:number-columns-repeated="3"><text:p>x</text:p></table:table-cell>'


@pytest.mark.parametrize("row", [
    ROW.format(TEXT).replace('"', "'"), ROW.format(TEXT).replace("=", " = "), ROW.format(TEXT).replace("2000", "&#50;000"),
    ROW.format(TEXT).replace("2000", "+2000"), ROW.format(TEXT).replace("table:number-rows", 'x=">" table:number-rows'),
    ROW.format(TEXT).replace("table:number-rows", 'x:number-rows-repeated="1" table:number-rows'),
    ROW.format('<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="3"/>'),
    ROW.format('<table:table-cell office:value-type="string" office:string-value="x"/>'),
    ROW.format('<table:table-cell table:formula="of:=1"/>'), ROW.format(TEXT.replace("<text:p>", '<table:table table:name="i"/><text:p>')),
])
def test_repeated_ods_cells_in_any_spelling(tmp_path, small_limits, row):
    ods(tmp_path / "a.ods", row)
    with pytest.raises(ToolError, match="too large|not readable"):
        read(tmp_path / "a.ods")


def test_table_within_a_table_is_refused(tmp_path, small_limits):
    """It counted as two sheets, calamine reads one: 300 × 1 and 1 × 900 became 300 × 900."""
    single = TEXT.replace(' table:number-columns-repeated="3"', "")
    ods(tmp_path / "a.ods", ROW.format(single).replace("2000", "300") + '<table:table table:name="i"><table:table-row>'
        + TEXT.replace('"3"', '"900"') + "</table:table-row></table:table>")
    with pytest.raises(ToolError, match="not readable"):
        read(tmp_path / "a.ods")


def shared(path, texts: str, *indexes: str):
    """Text cells that refer to these entries of the shared texts."""
    body = "".join(f'<row><c t="s"><v>{i}</v></c></row>' for i in indexes)
    return crafted(path, body, {"xl/worksheets/sheet1.xml": None, "xl/sharedStrings.xml": f"<sst {NAMESPACE}>{texts}</sst>"})


@pytest.mark.parametrize("texts,indexes", [
    ("<si><t>a</t></si><si><t>{}</t></si>", ["1"] * 11), ("<si><r><t>{}</t></r><r><t>b</t></r></si><si/>", ["0"] * 11),
    ("<si><t>{}</t></si><si><t>a</t></si>", [" 1 "] * 11)])
def test_text_shared_by_many_cells_is_limited(tmp_path, monkeypatch, texts, indexes):
    """calamine copies it for every cell: 100 cells with 2 million characters in an 8 KB file took 390 MB."""
    monkeypatch.setattr("excel_mcp.reader.MAX_TOTAL_TEXT", 10_500)
    assert len(read(shared(tmp_path / "ok.xlsx", texts.format("x" * 1000), *indexes[:9]))["Sheet"]) == 9
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    with pytest.raises(ToolError, match="text"):
        read(shared(tmp_path / "a.xlsx", texts.format("x" * 1000), *indexes))


def test_shared_texts_are_counted_as_calamine_counts_them(tmp_path, monkeypatch):
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    entries = f"<si><t>{'x' * 1000}</t></si>"
    for texts in (f"</sst><sst>{entries}", f"<x><si/></x>{entries}", f"<si>{entries}</si>", f"<sst>{entries}</sst>"):
        with pytest.raises(ToolError, match="not readable"):
            read(shared(tmp_path / "a.xlsx", texts, "0"))
    path = shared(tmp_path / "b.xlsx", entries, "0")
    huge = rewritten(path, lambda e: [(n, d.replace(b"<sst ", b'<sst uniqueCount="99999999999" ')) for n, d in e])
    with pytest.raises(ToolError, match="not readable"):  # calamine reserves memory for that many
        read(huge)
    monkeypatch.setattr("excel_mcp.reader.MAX_TOTAL_CELLS", 100)
    with pytest.raises(ToolError, match="not readable"):
        read(shared(tmp_path / "c.xlsx", "<si/>" * 101, "0"))


@pytest.mark.parametrize("value", ["1&#48;", "&#49;0", "1<!-- -->0", "<![CDATA[10]]>"])
@pytest.mark.parametrize("kind", ["", ' t="s"', ' t="b"'])
def test_numbers_in_pieces_are_refused(tmp_path, monkeypatch, kind, value):
    """calamine reads 1&#48; as 1 instead of 10: a wrong number, or another shared text than the one that was counted."""
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    with pytest.raises(ToolError, match="not readable"):
        read(crafted(tmp_path / "a.xlsx", f'<row r="1"><c r="A1"{kind}><v>{value}</v></c></row>'))


LONG = " ".join(f"A{i}:B{i}" for i in range(1, 40_000))  # over 256 KB, the size of one step of the parser


def test_long_attributes_are_read(tmp_path):
    """A valid file with a long list of ranges ended in an internal error."""
    path = tmp_path / "a.xlsx"
    with xlsxwriter.Workbook(path) as wb:
        ws = wb.add_worksheet("S")
        ws.write(0, 0, 1)
        ws.conditional_format(0, 0, 0, 0, {"type": "no_blanks", "format": wb.add_format({"bold": True}), "multi_range": LONG})
        ws.data_validation(0, 0, 0, 0, {"validate": "list", "source": ["a & b", "c"]})
    assert read(path) == {"S": [[1]]}


@pytest.mark.parametrize("before", ["<x a='" + LONG + "'/>", "<!-- " + LONG + " -->", "\n" * 300_000])
def test_numbers_in_pieces_after_something_long(tmp_path, before):
    with pytest.raises(ToolError, match="pieces"):
        read(crafted(tmp_path / "a.xlsx", before + '<row r="1"><c r="A1"><v>1&#50;</v></c></row>'))


@pytest.mark.parametrize("name", ["a.xls", "a.XLS"])
def test_xlsx_with_the_name_of_an_xls_file(tmp_path, small_limits, name):
    """calamine goes by the content if it does not know the ending .XLS, and read it unchecked."""
    crafted(tmp_path / "b.xlsx", FAR).rename(tmp_path / name)
    with pytest.raises(ToolError, match="not readable"):
        read(tmp_path / name)


@pytest.mark.parametrize("method", [zipfile.ZIP_BZIP2, zipfile.ZIP_LZMA])
def test_unusual_compression_is_refused(tmp_path, small_limits, method):
    """bzip2 unpacks whole blocks, whatever size the file declares: 917 bytes took 215 MB."""
    with zipfile.ZipFile(crafted(tmp_path / "a.xlsx", SMALL)) as old, zipfile.ZipFile(tmp_path / "b.xlsx", "w", method) as new:
        for part in old.namelist():
            new.writestr(part, old.read(part))
    with pytest.raises(ToolError, match="not readable"):
        read(tmp_path / "b.xlsx")


def test_number_of_sheets_is_limited(tmp_path, monkeypatch):
    """16,000 empty sheets took 10 seconds, more of them hours."""
    names = range(6000)
    path = tmp_path / "a.xlsx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("_rels/.rels", '<R><Relationship Type="x/officeDocument" Target="xl/workbook.xml"/></R>')
        z.writestr("xl/workbook.xml", "<w>" + "".join(f'<sheet name="s{i}" r:id="r{i}"/>' for i in names) + "</w>")
        z.writestr("xl/_rels/workbook.xml.rels", "<R>" + "".join(
            f'<Relationship Id="r{i}" Type="x/worksheet" Target="{i}.xml"/>' for i in names) + "</R>")
        for i in names:
            z.writestr(f"xl/{i}.xml", "<w><sheetData/></w>")
    ods(tmp_path / "a.ods", "".join(f'</table:table><table:table table:name="s{i}">' for i in names))
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    for file in (path, tmp_path / "a.ods"):
        with pytest.raises(ToolError, match="sheets"):
            read(file)


@pytest.mark.parametrize("junk", ["<a/>", "\n", "&#49;"])
def test_number_of_tags_and_texts_is_limited(tmp_path, monkeypatch, junk):
    """300 MB of tiny tags would have taken 45 seconds, of line breaks 83: the parser reports each of them."""
    monkeypatch.setattr("excel_mcp.extent.MAX_TAGS", 100_000)
    assert read(crafted(tmp_path / "a.xlsx", SMALL + junk * 40_000)) == {"Sheet": [[1]]}
    with pytest.raises(ToolError, match="not readable"):
        read(crafted(tmp_path / "a.xlsx", SMALL + junk * 110_000))


def test_shared_texts_with_an_extension(tmp_path):
    texts = '<si><t>a</t></si><si><t>b</t></si><extLst><ext uri="x"><y>z</y></ext></extLst>'
    assert read(shared(tmp_path / "a.xlsx", texts, "1", "0")) == {"Sheet": [["b"], ["a"]]}


def test_entities_in_text_are_fine(tmp_path):
    body = ('<row r="1"><c r="A1" t="str"><f>A2&amp;"x"</f><v>A &amp; B&#10;C</v></c>'
            '<c r="B1" t="inlineStr"><is><t>&lt;D&gt;</t></is></c></row>')
    assert read(crafted(tmp_path / "a.xlsx", body)) == {"Sheet": [["A & B\nC", "<D>"]]}


@pytest.mark.parametrize("styles", [
    '<numFmts><numFmt numFmtId="164" formatCode="{long}"/></numFmts><cellXfs>{xf}</cellXfs>', "<fonts>{fonts}</fonts>"])
def test_styles_are_limited(tmp_path, monkeypatch, styles):
    """calamine copies the format code for every xf: 2 KB took 206 MB."""
    monkeypatch.setattr("excel_mcp.reader.MAX_TOTAL_TEXT", 1_000_000)
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    text = styles.format(long="0" * 30_000, xf='<xf numFmtId="164"/>' * 50, fonts="<font/>" * 1_000_001)
    with pytest.raises(ToolError, match="not readable|text"):
        read(crafted(tmp_path / "a.xlsx", SMALL, {"xl/worksheets/sheet1.xml": None, "xl/styles.xml": f"<styleSheet>{text}</styleSheet>"}))


@pytest.mark.parametrize("content", ["x" * 1000, "<text:tab/>" * 1000, "x</text:p><text:p>" * 1000,
                                    'a<text:s text:c="1000"/>', f"a<text:span>{'x' * 1000}</text:span>b"])
def test_text_repeated_in_ods_is_limited(tmp_path, monkeypatch, content):
    monkeypatch.setattr("excel_mcp.reader.MAX_TOTAL_TEXT", 10_500)
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    long = "2" * 1000
    for i, cell in enumerate((TEXT.replace(">x<", f">{content}<"),
                              f'<table:table-cell office:value-type="date" office:date-value="{long}"/>',
                              f'<table:table-cell office:value-type="float" office:value="1" table:formula="{long}"/>')):
        ods(tmp_path / "a.ods", ROW.format(cell).replace("2000", "12" if i else "4"))
        with pytest.raises(ToolError, match="text"):
            read(tmp_path / "a.ods")


def test_cells_of_all_sheets_together_are_limited(tmp_path, monkeypatch):
    """Every sheet may have 2 million cells, but a 7 KB file can hold hundreds of such sheets."""
    monkeypatch.setattr("excel_mcp.reader.MAX_TOTAL_CELLS", 100)
    wb = workbook([1] * 10, *[[2] * 10] * 3)
    wb.create_sheet()["J5"] = 1
    wb.save(tmp_path / "ok.xlsx")
    assert len(read(tmp_path / "ok.xlsx")) == 2  # 40 + 50 cells
    wb.create_sheet()["K1"] = 1
    wb.save(tmp_path / "a.xlsx")
    row = "<table:table-row>" + TEXT.replace('"3"', '"60"') + "</table:table-row>"
    ods(tmp_path / "a.ods", row + '</table:table><table:table table:name="T">' + row)
    monkeypatch.setattr("excel_mcp.reader.CalamineWorkbook.from_path", lambda *a: pytest.fail("calamine started"))
    for name in ("a.xlsx", "a.ods"):
        with pytest.raises(ToolError, match="all sheets"):
            read(tmp_path / name)


@pytest.mark.parametrize("value", ['office:value-type="string" office:string-value=""', 'office:value-type="float" office:value="0"'])
def test_error_cells_in_ods_do_not_depend_on_calamine(tmp_path, value):
    """Version 0.12 delivers them as empty, 0.10 as their text – and either one as 0 if the file says 0 besides."""
    error = (f'<table:table-cell {value} calcext:value-type="error" table:number-columns-repeated="2">'
             "<text:p>#DIV/0!</text:p></table:table-cell>")
    text = '<table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell>'
    ods(tmp_path / "a.ods", f'<table:table-row>{text}</table:table-row><table:table-row table:number-rows-repeated="2">{text}{error}'
        f'</table:table-row></table:table><table:table table:name="A &amp; B&apos;s"><table:table-row>{error}{text}</table:table-row>')
    sheets = read(tmp_path / "a.ods")
    assert [row[:3] for row in sheets["S"]][1:] == [["a", ERROR, ERROR]] * 2 and sheets["S"][0][0] == "a"
    assert sheets["A & B's"] == [[ERROR, ERROR, "a"]]


def test_sheet_names_in_ods(tmp_path):
    """A raw tab is read as a space by XML parsers, not by calamine; error cells of a sheet must not end up in another."""
    row = '<table:table-row><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell></table:table-row>'
    ods(tmp_path / "a.ods", f'{row}</table:table><table:table table:name="T\tU\nV">{row}')
    assert list(read(tmp_path / "a.ods").values()) == [[["a"]], [["a"]]]
    ods(tmp_path / "b.ods", f'{row}</table:table><table:table table:name="S">{row}')
    with pytest.raises(ToolError, match="damaged .two sheets with the same name"):
        read(tmp_path / "b.ods")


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


@pytest.mark.parametrize("attribute,damaged", [(b"a" * 80_000, True), (b'a="' + b"a" * 80_000 + b'"', False)])
def test_crafted_attributes_hide_no_error_cell(tmp_path, attribute, damaged):
    """One endless attribute took 37 seconds."""
    workbook(["K", "Wert"], ["A", "#DIV/0!"]).save(tmp_path / "a.xlsx")
    with zipfile.ZipFile(tmp_path / "a.xlsx") as old, zipfile.ZipFile(tmp_path / "b.xlsx", "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            for tag in (b"<sheet ", b"<c "):
                data = data.replace(tag, tag + attribute + b" ")
            new.writestr(name, data)
    start = time.thread_time()
    if damaged:
        with pytest.raises(ToolError, match="damaged"):
            read(tmp_path / "b.xlsx")
    else:
        assert read(tmp_path / "b.xlsx") == {"Sheet": [["K", "Wert"], ["A", ERROR]]}
    assert time.thread_time() - start < 2


def test_many_error_cells_take_little_memory(tmp_path):
    """In sheets nobody reads they took 2.6 GB: now 8 bytes for each."""
    workbook(["K"]).save(tmp_path / "a.xlsx")
    rows = b"".join(b'<row r="%d"><c r="A%d" t="e"><v>#N/A</v></c></row>' % (r, r) for r in range(1, 100_001))
    with zipfile.ZipFile(tmp_path / "a.xlsx") as old, zipfile.ZipFile(tmp_path / "b.xlsx", "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            new.writestr(name, re.sub(rb"<sheetData>.*</sheetData>", b"<sheetData>" + rows + b"</sheetData>", data, flags=re.S))
    found = extent.check(tmp_path / "b.xlsx", limits())["Sheet"]
    assert len(found) == 100_000 and found.itemsize == 8


def test_formulas_without_a_stored_value_are_not_just_empty(tmp_path):
    """Written by a program that does not compute: also in a last row that holds nothing else. "" as the result of a
    formula, an empty cell and a stored value are no doubt."""
    workbook(["K", "Wert", "Text"], ["A", 10, "x"], ["B", "=B2*5", "y"], ["=A2", "=B3"]).save(tmp_path / "a.xlsx")
    with zipfile.ZipFile(tmp_path / "a.xlsx") as old, zipfile.ZipFile(tmp_path / "b.xlsx", "w") as new:
        for name in old.namelist():
            data = old.read(name)
            if name == "xl/worksheets/sheet1.xml":
                assert data.count(b"<v />") == 3
                data = data.replace(b"<f>A2</f><v />", b"<f>A2</f><v></v>").replace(b"</sheetData>", (
                    b'<row r="5"><c r="A5" t="str"><f>""</f><v></v></c><c r="B5"><f>1+1</f><v>2</v></c><c r="C5"><f>1</f></c></row>'
                    b"</sheetData>"))
            new.writestr(name, data)
    assert read(tmp_path / "a.xlsx")["Sheet"] == [
        ["K", "Wert", "Text"], ["A", 10, "x"], ["B", NO_RESULT, "y"], [NO_RESULT, NO_RESULT]]
    assert read(tmp_path / "b.xlsx")["Sheet"][3:] == [[NO_RESULT, NO_RESULT, None], [None, 2, NO_RESULT]]


def test_formulas_after_the_cells_belong_to_none(tmp_path):
    """Excel writes drop-down lists, sparklines and data bars over other sheets as <xm:f> after the cells: the last cell lost its value."""
    workbook(["K", "Wert"], ["A", 10], ["B", 900]).save(tmp_path / "a.xlsx")
    after = (b'</sheetData><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" '
             b'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" '
             b'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list"><x14:formula1>'
             b'<xm:f>Listen!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>')
    with zipfile.ZipFile(tmp_path / "a.xlsx") as old, zipfile.ZipFile(tmp_path / "b.xlsx", "w") as new:
        for name in old.namelist():
            new.writestr(name, old.read(name).replace(b"</sheetData>", after))
    assert read(tmp_path / "b.xlsx")["Sheet"] == [["K", "Wert"], ["A", 10], ["B", 900]]


def test_formulas_on_a_sheet_without_cells(tmp_path):
    """An empty sheet has <sheetData/>, with nothing that closes it."""
    path = tmp_path / "a.xlsx"
    with xlsxwriter.Workbook(path) as wb:
        wb.add_worksheet("Daten").write_column(0, 0, ["K", 5])
        wb.add_worksheet("Bild").add_sparkline(0, 0, {"range": "Daten!A2:A2"})
    assert read(path) == {"Daten": [["K"], [5]], "Bild": []}


def test_crafted_cell_over_many_lines(tmp_path):
    """20 KB took 20 seconds, larger files hours."""
    (tmp_path / "x.csv").write_text("a;b\n" + "1" * 20_000 + 'x;"1\n' + "1;1\n" * 300 + '1;1"\n', encoding="utf-8")
    start = time.thread_time()
    read(tmp_path / "x.csv")
    assert time.thread_time() - start < 1


@pytest.mark.parametrize("text,line", [
    ('Nr;Region;Umsatz\n1;Ost;5\n2;"Nord;5\n3;Süd;6\n', 3), ('Nr;Region\n1;"a\nb"\n2;"Nord', 4), ('Nr;Region\n1;"', 2)])
def test_quote_that_is_never_closed(tmp_path, text, line):
    """It swallowed every row after it into one cell."""
    (tmp_path / "x.csv").write_text(text, encoding="utf-8")
    with pytest.raises(ToolError, match=rf"x\.csv.*line {line}\b"):
        read(tmp_path / "x.csv")


@pytest.mark.parametrize("text,swallowed", [
    ('Nr;Region;Umsatz\n2;"Nord;5\n3;Süd;6\n4;"West";7\n', True),  # closed by the quote of a later field
    ('Nr;Region;Umsatz\n2;"Nord;5\n3;Süd;6\n4;West";7\n', True),  # by a stray one
    ('Nr;Region;Umsatz\n2;"Nord;5\n4;"West";7\n', True),
    ('Nr;Region;Umsatz\n2;"Nord\nWest; Ost";5\n3;"5"" Rohr\nneu";7\n', False),  # a cell with several lines
    ('No,Address,Amount\n1,"12 High St, Flat 2\nLondon, UK",5\n', False),  # as many commas as a row
    ('Nr;Text;Teil;Umsatz\n1;"a\nb";"5" Rohr";5\n', False),  # the wrong quote is in another cell
    ('Nr;Umsatz\n1;"5\n2;6"\n', True),
    ('Nr;Region;Umsatz\n2;"5" Rohr";5\n', False),  # quote inside a text, no line is lost
    ('Nr;Region;Umsatz\n2;Nord;"5"', False)])
def test_quote_closed_too_late(tmp_path, text, swallowed):
    (tmp_path / "x.csv").write_text(text, encoding="utf-8")
    assert any(isinstance(v, Swallowed) for row in read(tmp_path / "x.csv")["x"] for v in row) is swallowed


@pytest.mark.parametrize("chunk,count", [(1, 30), (7, 200), (333, 200), (extent.CHUNK, 9000)])
def test_nothing_is_lost_between_two_chunks(tmp_path, monkeypatch, chunk, count):
    """A cell lost there would be an error without a note: the sum is silently too small. Every row has one of each kind."""
    monkeypatch.setattr(extent, "CHUNK", chunk)
    body = "".join(f'<row r="{i}"><c r="A{i}"><v>{i}.5</v></c><c r="B{i}" t="e"><v>#DIV/0!</v></c><c r="C{i}"><f>A{i}*2</f></c>'
                   f'<c r="D{i}"><f>A{i}*2</f><v>{i * 2 + 1}</v></c><c r="E{i}" t="inlineStr"><is><t>Süd &amp; {i}</t></is></c></row>'
                   for i in range(1, count + 1))
    assert chunk < extent.CHUNK or len(body) > 5 * chunk
    assert read(crafted(tmp_path / "a.xlsx", body)) == {"Sheet": [
        [i + 0.5, ERROR, NO_RESULT, i * 2 + 1, f"Süd & {i}"] for i in range(1, count + 1)]}
