"""Currencies in cell formats: a US workbook with real numbers silently came out in euros."""
import time
import zipfile

import pytest
from openpyxl import load_workbook

from excel_mcp import access, beautify, formats, report, spec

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
def folder(tmp_path, monkeypatch):
    monkeypatch.setattr(access, "HOME", tmp_path.parent / f"{tmp_path.name}-home")
    access.add_root(tmp_path)
    return tmp_path


def test_only_cells_with_content_count(folder):
    path = file(folder / "a.xlsx", None, '"$"#,##0.00')
    assert formats.currencies(path) == {"Sheet": {1: {"$": 3}}}
    wb = load_workbook(path)
    wb.active["B3"].value = None  # the format stays in the file
    wb.save(path)
    assert formats.currencies(path) == {"Sheet": {}}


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


def test_crafted_files_take_no_time(tmp_path):
    path = tmp_path / "a.xlsx"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/styles.xml", "<xf " * 500_000 + '<numFmt numFmtId="164" formatCode="$0"/><cellXfs><xf numFmtId="164"/></cellXfs>')
        z.writestr("xl/workbook.xml", '<sheet name="S" r:id="r1"/>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationship Id="r1" Target="worksheets/sheet1.xml"/>')
        z.writestr("xl/worksheets/sheet1.xml", "<c " * 1_000_000 + '<c r="A1" s="0"><v>1</v></c>')
    start = time.perf_counter()
    assert "$" in formats.currencies(path)["S"][0] and time.perf_counter() - start < 2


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
