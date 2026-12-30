"""The notes sheet: whoever only gets the finished file learns which numbers may be missing or wrong."""
import pytest
from openpyxl import load_workbook

from excel_mcp import access, report, spec, validate
from excel_mcp.doubts import Doubt

from .conftest import needs_lo

DOUBTFUL = "Kunde;Umsatz\nNord AG;10\nSumme Consulting GmbH;20\nWest KG;#DIV/0!\n"


@pytest.fixture
def make(tmp_path, monkeypatch):
    """Report over one CSV file → (path, result, spec)."""
    monkeypatch.setattr(validate, "soffice", lambda: "soffice")  # as if it were there: no note on a missing LibreOffice
    monkeypatch.setattr(validate, "computed_values", lambda path, cells: validate._values(path, cells))
    access.add_root(tmp_path)

    def build(csv: str, locale: str = "de", extra: str = "", dataset: str = "SELECT * FROM s"):
        (tmp_path / "a.csv").write_text(csv, encoding="utf-8")
        text = (f"title: x\nlocale: {locale}\ncurrency: EUR\nsources: {{s: {{path: {tmp_path / 'a.csv'}}}}}\n"
                f"datasets: {{d: {dataset}}}\n{extra}")
        target = access.output(str(tmp_path / "Ausgabe" / "x.xlsx"))
        parsed = spec.parse_spec(text)
        return target, report.build(parsed, target, text), parsed
    return build


def notes(path, sheet: str = "Hinweise") -> list[tuple]:
    return [row for row in load_workbook(path)[sheet].iter_rows(min_row=5, values_only=True)]


def test_only_if_there_is_something_to_say(make):
    path, result, _ = make("Kunde;Umsatz\nNord AG;10\n")
    assert load_workbook(path).sheetnames == ["Daten d"] == result["sheets"]


def test_says_what_is_missing(make, tmp_path):
    path, result, _ = make(DOUBTFUL)
    assert load_workbook(path).sheetnames == ["Daten d", "Hinweise"] == result["sheets"]
    assert notes(path) == [
        ("a.csv", "als Summenzeilen weggelassen, können aber Namen sein: 'Summe Consulting GmbH' (Zeile 3) – dann fehlen ihre Zahlen"),
        ("a.csv", "Fehlerzellen wie #DIV/0! als leer gelesen: 1 ('Umsatz': Zeile 4) – in Summen und Durchschnitten fehlen sie")]
    assert str(tmp_path) not in str([row for row in load_workbook(path)["Hinweise"].iter_rows(values_only=True)])


def test_in_the_language_of_the_report(make):
    path, _, _ = make(DOUBTFUL, locale="en")
    assert [text.split(":")[0].split(" (")[0] for _, text in notes(path, "Notes")] == [
        "left out as total rows, but may be names", "error cells like #DIV/0! read as empty"]


@pytest.mark.parametrize("csv,expected", [
    ("Kunde;Umsatz\nNord;1,234\nWest;5,678\n", "'Umsatz': mehrdeutige Schreibweise"),
    ("Kunde;Umsatz\nNord;1\nNorth Total;1\n", "mitgelesen, sehen aber wie Summenzeilen aus: 1 (Zeile 3)"),
    ("Kunde;Umsatz\nNord;CHF 1.234,50\n", "Beträge in CHF (Umsatz), der Report zeigt EUR"),
    ("Kunde;Q1 SEK\nNord;5\n", "'Q1 SEK': SEK kann eine Währung sein"),
    ("Kunde;Geboren\nNord;15.03.55\nWest;20.07.61\n", "'Geboren': zweistellige Jahre 30 bis 68 als 2030 bis 2068 gelesen"),
    ("Werk;Fehlerquote %\nA;0,5\nB;1,2\n", "'Fehlerquote %': als Anteile gelesen (0,5 = 50 %)"),
    ("Jahr;Region;Umsatz\n2026;Nord;1\n2026;Summe;1\n", "wegen des Summenworts weggelassen: 'Summe' (Zeile 3)"),
])
def test_everything_that_concerns_numbers(make, csv, expected):
    path, result, _ = make(csv)
    assert [text.startswith(expected) for _, text in notes(path)] == [True] and len(result["notes"]) == 1


def test_rows_without_a_category(make):
    table = "sheets:\n  - {name: B, rows: [[{table: {by: kunde, values: [{label: U, data: d, column: umsatz}]}}]]}\n"
    path, _, _ = make("Kunde;Umsatz\nNord;1\n;2\n", extra=table)
    assert notes(path) == [("B", "Tabelle nach 'kunde': Zeilen ohne Kategorie fehlen darin (Anzahl: 1)")]


def test_rows_without_a_category_count_once(make):
    """Not once per value of the table."""
    values = ", ".join(f"{{label: {agg}, data: d, column: umsatz, agg: {agg}}}" for agg in ("sum", "max", "min"))
    table = f"sheets:\n  - {{name: B, rows: [[{{table: {{by: kunde, values: [{values}]}}}}]]}}\n"
    path, _, _ = make("Kunde;Umsatz\nNord;1\n;2\n", extra=table)
    assert notes(path) == [("B", "Tabelle nach 'kunde': Zeilen ohne Kategorie fehlen darin (Anzahl: 1)")]


def test_source_text_stays_text(make):
    """Attack: a header that looks like a formula or a link does not become one on the notes sheet."""
    path, result, _ = make('=WEBSERVICE("http://x");Umsatz\n#DIV/0!;1\nNord;2\n')
    sheet = load_workbook(path)["Hinweise"]
    assert "WEBSERVICE" in sheet["B5"].value and {c.data_type for row in sheet for c in row} <= {"s", "n"}
    assert not sheet._hyperlinks and result["check"]["formulas"] == 0


def test_own_sheet_with_the_same_name(make):
    path, _, _ = make(DOUBTFUL, dataset="{sql: SELECT * FROM s, sheet: hinweise}")
    assert load_workbook(path).sheetnames == ["hinweise", "Hinweise 2"]


def test_without_libreoffice_the_report_says_so(make, monkeypatch):
    monkeypatch.setattr(validate, "soffice", lambda: None)
    path, _, _ = make("Kunde;Umsatz\nNord AG;10\n")
    [(about, text)] = notes(path)
    assert about == "Report" and "nicht nachgerechnet" in text


def test_report_from_before_stays_current(make, monkeypatch):
    """Reports without the sheet were built before 13.12.2026: their numbers still count."""
    with monkeypatch.context() as before:
        before.setattr("excel_mcp.doubts.write", lambda w: None)
        path, _, parsed = make(DOUBTFUL)
    assert load_workbook(path).sheetnames == ["Daten d"] and report.check(parsed, path, [])["ok"]


@needs_lo
def test_preview_and_pdf_show_it(make, monkeypatch):
    path, _, parsed = make(DOUBTFUL)
    home = access.HOME
    monkeypatch.undo()  # the real LibreOffice …
    monkeypatch.setattr(access, "HOME", home)  # … and the test's approvals
    image, sheet, sheets, _ = report.preview(parsed, path, "Hinweise", [])
    assert image.startswith(b"\x89PNG") and sheet == "Hinweise" and sheets == ["Daten d", "Hinweise"]
    import pypdfium2
    doc = pypdfium2.PdfDocument(report.export_pdf(parsed, path, []))
    assert "Fehlerzellen" in doc[len(doc) - 1].get_textpage().get_text_range()
    doc.close()


def test_place_goes_in_front_of_every_wording():
    doubt = Doubt("a", de="b", en="c").at("'X': ")
    assert doubt == "'X': a" and doubt.readers == {"de": "'X': b", "en": "'X': c"}


def test_rows_swallowed_by_a_quote(make):
    path, result, _ = make('Nr;Region;Umsatz\n1;Ost;5\n2;"Nord;5\n3;Süd;6\n4;"West";7\n5;Mitte;8\n')
    assert notes(path) == [("a.csv", "ein Anführungszeichen wird zu spät geschlossen, die Zelle enthält vermutlich weitere Zeilen: "
                                     "'Region': Zeile 3 – deren Zahlen fehlen")]
    assert "closed too late" in result["notes"][0]
