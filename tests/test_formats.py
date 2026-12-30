"""Currencies in cell formats: a US workbook with real numbers silently came out in euros."""
import re
import time
import zipfile

import pytest
import xlsxwriter
from openpyxl import load_workbook

from excel_mcp import access, beautify, formats, report, spec, table
from excel_mcp.doubts import Doubt
from excel_mcp.reader import ERROR, read
from excel_mcp.util import ToolError

from .conftest import workbook


@pytest.mark.parametrize("code,expected", [
    ('"$"#,##0.00', {"$"}), ("[$$-409]#,##0.00", {"USD"}), ("[$£-809]#,##0.00", {"GBP"}), ('#,##0.00 "€"', {"EUR"}),
    ("#,##0.00\\ [$€-407]", {"EUR"}), ('_("$"* #,##0.00_);_("$"* (#,##0.00)', {"$"}), ("[$USD] #,##0.00", {"USD"}),
    ('"US$"#,##0', {"USD"}), ("[$-409]mmm yyyy", set()), ("[$CA$-1009]#,##0", {"CAD"}), ("[$kr.-406]#,##0", {"DKK"}),
    ("#,##0.00", set()), ("0.0%", set()),
    ("[$$-1009]#,##0.00", {"CAD"}), ("[$$-en-AU]#,##0.00", {"AUD"}),  # came out as US dollars
    ("#,##0.00\\ [$kr-41D]", {"SEK"}), ('#,##0.00 "kr"', {"kr"}), ("[$¥-411]#,##0", {"JPY"}), ("[$CHF] #,##0.00", {"CHF"}),
    ("#,##0.00\\ [$zł-415]", {"PLN"}), ("[$Fr.-807]\\ #,##0.00", {"CHF"}), ("[$€-1009]#,##0", {"EUR"}), ('"X$"0', set()),
])
def test_currency_in_a_format(code, expected):
    assert formats.in_format(code) == expected


def file(path, *codes: str | None, header: str = "Revenue"):
    """One row per format code, amounts as real numbers."""
    wb = workbook(["Region", header], *([f"R{i}", 1250.5 + i] for i in range(len(codes))))
    for row, code in enumerate(codes, 2):
        wb.active.cell(row, 2).number_format = code or "General"
    wb.save(path)
    return path


@pytest.fixture
def folder(tmp_path):
    access.add_root(tmp_path)
    return tmp_path


def test_only_cells_with_content_count(folder):
    path = file(folder / "a.xlsx", None, '"$"#,##0.00')
    assert formats.currencies(path) == {"Sheet": {1: {"$": 3}}}
    wb = load_workbook(path)
    wb.active["B3"].value = None  # the format stays in the file
    wb.save(path)
    assert formats.currencies(path) == {"Sheet": {}}


def numbered(path, headers: list[str], number: int = 44, own: dict[str, str] | None = None):
    """One row of amounts in a format that the file names only by its number, as other programs write it; own: header → code."""
    with xlsxwriter.Workbook(path) as wb:
        ws = wb.add_worksheet("S")
        ws.write_row(0, 0, headers)
        for column, header in enumerate(headers):
            ws.write_number(1, column, 10.5 + column, wb.add_format({"num_format": (own or {}).get(header, number)}))
    return path


@pytest.mark.parametrize("number,unnamed", [(5, True), (6, True), (7, True), (8, True), (42, True), (44, True),
                                            (4, False), (41, False), (43, False)])
def test_built_in_currency_formats(folder, number, unnamed):
    path = numbered(folder / "a.xlsx", ["Belopp"], number)
    assert formats.currencies(path) == ({"S": {0: {formats.UNNAMED: 2}}} if unnamed else {})


@pytest.mark.parametrize("currency,symbol,said", [("", "€", True), ("currency: EUR\n", "€", False), ("currency: USD\n", "$", False)])
def test_amounts_without_a_known_currency(folder, currency, symbol, said):
    """Excel shows them in the currency of the computer: dollars came out in euros without a word. One note for all columns, and
    none if the report says the currency."""
    path = numbered(folder / "a.xlsx", ["Belopp", "Avgift", "Umsatz CHF", "Montant"], own={"Montant": "0.0"})
    text = f"title: x\n{currency}sources: {{s: {{path: {path}}}}}\ndatasets: {{d: FROM s}}"
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    notes = [n for n in report.build(spec.parse_spec(text), target, text)["notes"] if "names no currency" in n]
    wb = load_workbook(target)
    assert [symbol in cell.number_format for cell in wb.worksheets[0][2]] == [True, True, False, False]
    assert len(notes) == said and all("(Belopp, Avgift)" in n for n in notes)
    lines = [row[1].value for name in wb.sheetnames[1:] for row in wb[name].iter_rows(min_row=5)]
    assert [s for s in lines if "Währung" in s] == [
        "die Datei nennt für Beträge keine Währung (Belopp, Avgift), Excel zeigt dort die des Computers – "
        "bitte prüfen, ob die im Report stimmt"] * said
    assert not any("$" in s for s in lines)


def test_the_other_currency_may_be_on_another_sheet(folder):
    with xlsxwriter.Workbook(folder / "a.xlsx") as wb:
        for sheet, header, code in (("A", "Price", "[$$-409]#,##0.00"), ("B", "Belopp", 44)):
            ws = wb.add_worksheet(sheet)
            ws.write(0, 0, header)
            ws.write_number(1, 0, 10.5, wb.add_format({"num_format": code}))
    text, _ = beautify.describe(folder / "a.xlsx", "corporate")
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    notes = report.build(spec.parse_spec(text), target, text)["notes"]
    note, = [n for n in notes if "the file names no currency" in n]
    assert "currency: USD" in text and "(Belopp)" in note


def test_restyling_says_that_the_other_currency_is_assumed(folder):
    """beautify_workbook sets the currency of the other column: whoever gets the file has to know that."""
    path = numbered(folder / "a.xlsx", ["Price", "Belopp"], own={"Price": "[$$-409]#,##0.00"})
    text, _ = beautify.describe(path, "corporate")
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    wb = load_workbook(target)
    assert "currency: USD" in text and "$" in wb.worksheets[0]["B2"].number_format
    assert any("(Belopp)" in row[1].value and "bitte prüfen" in row[1].value for row in wb["Hinweise"].iter_rows(min_row=5))


@pytest.mark.parametrize("headers,shown,names", [
    (["Region", 2025, 2026], ["Region", "2025", "2026"], ["region", "_2025_0", "_2026_0"]),
    (["Region", 2026, "2026 %"], ["Region", "2026", "2026 %"], ["region", "_2026_0", "_2026"]),
    (["Region", 2026, "2026"], ["Region", "2026.0", "2026"], ["region", "_2026_0", "_2026"]),
    (["Region", "1.0", 1.5], ["Region", "1.0", "1.5"], ["region", "_1_0", "_1_5"]),
    (["Region", 1e300, 2026], ["Region", "1e+300", "2026"], ["region", "_1e_300", "_2026_0"]),
])
def test_restyling_shows_years_as_in_the_source(folder, headers, shown, names):
    """2026 came out as 2026.0. The names in SQL stay: a saved description would silently read another column."""
    with xlsxwriter.Workbook(folder / "a.xlsx") as wb:
        ws = wb.add_worksheet("S")
        ws.write_row(0, 0, headers)
        ws.write_row(1, 0, ["Nord", 10.5, 20.5])
    text, _ = beautify.describe(folder / "a.xlsx", "corporate")
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    assert [cell.value for cell in load_workbook(target).worksheets[0][1]] == shown
    assert re.findall(r'"(\w+)" AS', text) == names


@pytest.mark.parametrize("code,total,expected", [
    ('"CHF" #,##0.00', "", '#,##0.00 "CHF"'), ('#,##0.00 "€"', "", '#,##0.00 "€"'), ('"JPY" #,##0', "", '#,##0 "JPY"'),
    (44, "", '#,##0.00 "€"'), ('"CHF" #,##0.00', "2026 %", '#,##0.00 "CHF"')])
def test_restyled_years_keep_their_currency(folder, code, total, expected):
    """Called 2026 instead of 2026.0, the amounts lost it."""
    with xlsxwriter.Workbook(folder / "a.xlsx") as wb:
        ws = wb.add_worksheet("S")
        ws.write_row(0, 0, ["Region", 2025, 2026, *([total] if total else [])])
        for row in (1, 2):
            ws.write(row, 0, f"R{row}")
            ws.write_row(row, 1, [100.5 * row, 200.5 * row], wb.add_format({"num_format": code}))
            if total:
                ws.write(row, 3, 0.5)
    text, _ = beautify.describe(folder / "a.xlsx", "corporate")
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    rows = list(load_workbook(target).worksheets[0].iter_rows())
    assert [cell.value for cell in rows[0][1:3]] == ["2025", "2026"]
    assert {cell.number_format for row in (rows[1], rows[2], rows[-1]) for cell in row[1:3]} == {expected}


def test_restyling_does_not_guess_a_currency(folder):
    number_format, notes = restyled(numbered(folder / "a.xlsx", ["Belopp", "Umsatz €"]))
    assert "€" in number_format and sum("the file names no currency" in n for n in notes) == 1


def test_own_code_wins_over_the_built_in_one(folder):
    """A German Excel writes number 44 with its own code."""
    path = file(folder / "a.xlsx", '"$"#,##0.00')
    with zipfile.ZipFile(path) as old, zipfile.ZipFile(folder / "b.xlsx", "w") as new:
        for name in old.namelist():
            new.writestr(name, old.read(name).replace(b"&quot;$&quot;#,##0.00", "#,##0.00 &quot;€&quot;".encode())
                         .replace(b'numFmtId="164"', b'numFmtId="44"'))
    assert formats.currencies(folder / "b.xlsx") == {"Sheet": {1: {"EUR": 2}}}


def test_attributes_in_single_quotes(folder):
    """Valid XML, though Excel writes double ones: dollars came out in euros."""
    path = file(folder / "a.xlsx", "[$$-409]#,##0.00")
    with zipfile.ZipFile(path) as old, zipfile.ZipFile(folder / "b.xlsx", "w") as new:
        for name in old.namelist():
            data = old.read(name)
            if name in ("xl/styles.xml", "xl/worksheets/sheet1.xml"):
                data = re.sub(rb'\b(numFmtId|formatCode|s)="([^"]*)"', rb"\1 = '\2'", data)
                assert b"s = '1'" in data or b"formatCode = '" in data
            new.writestr(name, data)
    assert formats.currencies(folder / "b.xlsx") == formats.currencies(path) == {"Sheet": {1: {"USD": 2}}}


def test_places_in_single_quotes(folder):
    """The currency went to the column before, as the empty cell in between was not counted; so did error cells."""
    wb = workbook(["Ort", "Lager", "Bestand", "Wertung"], ["Nord", None, 10, 99.5], ["Süd", None, "#DIV/0!", 5])
    wb.active["D2"].number_format = "[$$-409]#,##0.00"
    wb.save(folder / "a.xlsx")
    with zipfile.ZipFile(folder / "a.xlsx") as old, zipfile.ZipFile(folder / "b.xlsx", "w") as new:
        for name in old.namelist():
            data = old.read(name)
            new.writestr(name, re.sub(rb'\b(r|s|t)="([^"]*)"', rb"\1 = '\2'", data) if "sheet1" in name else data)
    assert formats.currencies(folder / "b.xlsx") == {"Sheet": {3: {"USD": 2}}}
    assert read(folder / "b.xlsx")["Sheet"][2] == ["Süd", None, ERROR, 5]


def test_other_file_types(folder):
    assert formats.currencies(folder / "a.csv") == {}
    assert formats.currencies(folder / "a.xls") is None and formats.currencies(folder / "a.ods") is None
    (folder / "broken.xlsx").write_bytes(b"no zip")
    assert formats.currencies(folder / "broken.xlsx") == {}


def restyled(path, **options) -> tuple[str, list[str]]:
    """(number format of the first amount, notes) after beautify_workbook."""
    text, notes = beautify.describe(path, "corporate", **options)
    target = access.output(str(path.parent / "Ausgabe" / "x.xlsx"))
    result = report.build(spec.parse_spec(text), target, text)
    return load_workbook(target).active["B2"].number_format, notes + result["notes"]


@pytest.mark.parametrize("codes,options,expected,note", [
    (['"$"#,##0.00'], {}, '#,##0.00 "$"', "amounts are shown in USD, as in the source"),
    (['"$"#,##0.00'], {"locale": "en-US"}, '"$"#,##0.00', "amounts are shown in USD, as in the source"),
    (['#,##0.00 "€"'], {}, '#,##0.00 "€"', None),
    ([None], {}, '#,##0.00 "€"', None),
    (['"$"#,##0.00', '"£"#,##0.00'], {}, '#,##0.00 "€"', "amounts in GBP (Revenue), but the report shows EUR"),
    (['"$"#,##0.00'], {"currency": "GBP"}, '#,##0.00 "£"', "amounts in $ (Revenue), but the report shows GBP"),
])
def test_restyled_file_keeps_the_currency(folder, codes, options, expected, note):
    number_format, notes = restyled(file(folder / "a.xlsx", *codes), **options)
    assert number_format == expected
    assert any(note in n for n in notes) if note else not any("amounts" in n for n in notes)


def test_currency_from_texts_is_kept_too(folder):
    workbook(["Region", "Revenue"], ["North", "$1,250.50"]).save(folder / "a.xlsx")
    assert restyled(folder / "a.xlsx")[0] == '#,##0.00 "$"'


def test_report_warns_about_another_currency(folder):
    path = file(folder / "a.xlsx", '"$"#,##0.00')
    text = f"title: x\nsources: {{s: {{path: {path}}}}}\ndatasets:\n  d: SELECT region, revenue FROM s\n"
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    notes = report.build(spec.parse_spec(text), target, text)["notes"]
    assert any("amounts in $ (Revenue), but the report shows EUR" in n for n in notes)
    for dollar in ("USD", "AUD"):  # the file only says $
        assert not report.build(spec.parse_spec(text + f"currency: {dollar}\n"), target, text)["notes"]


@pytest.mark.parametrize("valid", [True, False])
def test_crafted_files_take_no_time(tmp_path, valid):
    """Half a million formats and a million cells without content, or tags that are never closed."""
    path = tmp_path / "a.xlsx"
    formats_, cells = ("<xf/>" * 500_000, "<c/>" * 1_000_000) if valid else ("<xf " * 500_000, "<c " * 1_000_000)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/styles.xml", f'<styleSheet>{formats_}<numFmts><numFmt numFmtId="164" formatCode="$0"/></numFmts>'
                                    '<cellXfs><xf numFmtId="164"/></cellXfs></styleSheet>')
        z.writestr("xl/workbook.xml", '<workbook><sheet name="S" r:id="r1"/></workbook>')
        z.writestr("_rels/.rels", '<R><Relationship Type="x/officeDocument" Target="xl/workbook.xml"/></R>')
        z.writestr("xl/_rels/workbook.xml.rels", '<R><Relationship Id="r1" Target="worksheets/sheet1.xml"/></R>')
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet><sheetData><row>{cells}</row>'
                                               '<row><c r="A1" s="0"><v>1</v></c></row></sheetData></worksheet>')
    start = time.thread_time()
    found = formats.currencies(path)
    assert time.thread_time() - start < (5 if valid else 2)
    assert "$" in found["S"][0] if valid else found == {}
    if not valid:
        with pytest.raises(ToolError, match="not readable"):
            read(path)


def test_every_sheet_has_its_own_currency(folder):
    """The Canadian sheet of a workbook was reported for the Swiss one."""
    wb = workbook(["Region", "Belopp"], ["Nord", 5.5])
    wb.active.title = "CH"
    wb.active["B2"].number_format = "[$CHF] #,##0.00"
    other = wb.create_sheet("CA")
    for row in (["Region", "Montant"], ["Est", 7.5]):
        other.append(row)
    other["B2"].number_format = "[$$-1009]#,##0.00"
    wb.save(folder / "a.xlsx")
    text = (f"title: x\ncurrency: CHF\nsources: {{s: {{path: {folder / 'a.xlsx'}, sheet: CH}}}}\n"
            "datasets: {d: SELECT belopp FROM s}\n")
    target = access.output(str(folder / "Ausgabe" / "r.xlsx"))
    assert not report.build(spec.parse_spec(text), target, text)["notes"]
    assert load_workbook(target).active["A2"].number_format == '#,##0.00 "CHF"'  # an amount, though not by its name


def test_currency_above_the_header_does_not_count(folder):
    wb = workbook(["Budget", 5000], ["Region", "Anzahl", "Ort"], ["Nord", 3, "Kiel"], ["Süd", 4, "Ulm"])
    wb.active["B1"].number_format = '"$"#,##0.00'
    wb.save(folder / "a.xlsx")
    _, notes = beautify.describe(folder / "a.xlsx", "corporate")
    assert not any("cell format" in note for note in notes)


@pytest.mark.parametrize("code,proven", [("0%", True), ("0.00%", True), ('0.0 %;[Red]-0.0 %', True),
                                         (None, False), ("0.00", False), ('0.0"%"', False), ("0.0\\%", False), ("0.0_%", False)])
def test_percent_format_proves_fractions(folder, code, proven):
    """0% and 0.00% are built in (no numFmt); a quoted or escaped % is only text: 0.5 is shown as 0.5 %, not as 50 %."""
    path = file(folder / "a.xlsx", code, header="Quote")
    wb = load_workbook(path)
    wb.active["B2"].value = 0.5
    wb.save(path)
    df, _, log = table.build(read(path)["Sheet"], currencies=formats.currencies(path).get("Sheet"))
    assert df["Quote"].tolist() == [0.5]
    assert [isinstance(line, Doubt) for line in log] == ([False] if proven else [False, True])
