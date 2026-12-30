"""Beautifying existing files – all four sample files styled, original unchanged, the source's
formulas only as values, total row as a formula checked against SQL."""
import hashlib
import time
import zipfile

import pytest
from openpyxl import Workbook, load_workbook

from excel_mcp import access, beautify, report, spec
from excel_mcp.util import ToolError
from excel_mcp.validate import formula_cells

from .conftest import needs_lo, workbook


@pytest.fixture
def granted(samples, tmp_path):
    access.add_root(tmp_path)
    return samples


def beautified(path, tmp_path, name="schoen"):
    """Styles path to Ausgabe/<name>.xlsx like beautify_workbook; returns (report, result, description)."""
    text, _ = beautify.describe(path, "corporate")
    target = access.output(str(tmp_path / "Ausgabe" / f"{name}.xlsx"))
    return target, report.build(spec.parse_spec(text), target, text), text


def digest(path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


@needs_lo
@pytest.mark.parametrize("sample,sheets,headers", [
    ("crm", ["Export"], ["Auftragsdatum", "Region", "Kunde", "Produkt", "Menge", "Umsatz netto"]),
    ("plan", ["Plan"], ["Region", "Jan", "Feb", "Mär"]),
    ("erp", ["erp_buchungen"], ["Buchungsdatum", "Kostenstelle", "Kostenart", "Betrag EUR"]),
    ("kst", ["Stammdaten", "Budget"], ["Kostenstelle", "Bezeichnung", "Region", "Bereich"]),
])
def test_every_sample_is_beautified_and_the_original_stays(granted, tmp_path, sample, sheets, headers):
    before = digest(granted[sample])
    target, result, _ = beautified(granted[sample], tmp_path)
    assert digest(granted[sample]) == before  # original unchanged
    assert result["sheets"] == sheets and result["check"]["ok"] and result["check"]["recalculated"]
    ws = load_workbook(target)[sheets[0]]
    assert [c.value for c in ws[1]][:len(headers)] == headers  # the source's headers
    assert ws.freeze_panes == "A2" and ws.tables
    assert access.is_own(target) and access.is_own(target.with_suffix(".yaml"))


@needs_lo
def test_total_row_sums_numbers_only(granted, tmp_path):
    target, result, _ = beautified(granted["kst"], tmp_path)
    budget = load_workbook(target)["Budget"]
    last = budget.max_row
    assert [c.value for c in budget[last]] == ["Gesamt", None, "=SUM(C2:C" + str(last - 1) + ")"]  # identifier not summed
    assert formula_cells(target) == {("Budget", f"C{last}")}  # Stammdaten without numbers: no total row
    assert result["check"]["ok"] and result["check"]["recalculated"]  # recalculated sum = SQL


@needs_lo
def test_source_formulas_and_formula_text_arrive_as_values(granted, tmp_path):
    path = tmp_path / "praepariert.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Daten"
    ws.append(["Name", "Betrag"])
    ws.append([None, 10])
    ws.append([None, "=1+1"])  # real formula without a stored value: calamine reads values only, so empty
    for cell, text in [(ws["A2"], '=WEBSERVICE("https://example.com")'), (ws["A3"], '=HYPERLINK("http://x")')]:
        cell.value, cell.data_type = text, "s"  # text that looks like a formula
    wb.save(path)
    target, _, _ = beautified(path, tmp_path)
    assert formula_cells(target) == {("Daten", "B4")}  # only our own total row
    values = [c.value for c in load_workbook(target)["Daten"]["A"]]
    assert values[1:3] == ['=WEBSERVICE("https://example.com")', '=HYPERLINK("http://x")']  # text, not a formula


@needs_lo
def test_description_can_be_adjusted_and_rebuilt(granted, tmp_path):
    target, _, text = beautified(granted["kst"], tmp_path)
    text = text.replace("    sheet: Budget\n    total: true",
                        "    sheet: Budget 2026\n    total: true\n    highlight: {Budget 2026: data_bar}")
    assert "highlight" in text
    result = report.build(spec.parse_spec(text), target, text)
    ws = load_workbook(target)["Budget 2026"]
    assert result["sheets"] == ["Stammdaten", "Budget 2026"]
    assert [rule.type for cf in ws.conditional_formatting for rule in cf.rules] == ["dataBar"]


@pytest.mark.parametrize("highlight,message", [
    ("{Bezeichnung: data_bar}", "no numbers"),
    ("{Gibtsnicht: negative_red}", "missing"),
])
def test_highlight_needs_a_number_column(granted, tmp_path, highlight, message):
    text = beautify.describe(granted["kst"], "corporate")[0].replace(
        "    sheet: Budget\n    total", f"    sheet: Budget\n    highlight: {highlight}\n    total")
    with pytest.raises(ToolError, match=message):
        report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / "x.xlsx")), text)


@needs_lo
def test_total_without_numbers_is_only_a_note(granted, tmp_path):
    target, result, _ = beautified(granted["kst"], tmp_path)
    assert "Dataset 'stammdaten': no number column – no totals row" in result["notes"]
    assert load_workbook(target)["Stammdaten"].max_row == 7  # header + 6 cost centers, no total row


def test_names_never_collide(granted, tmp_path):
    """Sheets "x_q" and "x": dataset and source names must not coincide; sheet names stay valid."""
    path = tmp_path / "namen.xlsx"
    wb = Workbook()
    for i, title in enumerate(["x_q", "x", "y" * 29 + "1", "y" * 29 + "2", "a" * 27 + "'bcd"]):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = title
        ws.append(["Wert"])
        ws.append([i])
    wb.save(path)
    text, _ = beautify.describe(path, "corporate")
    parsed = spec.parse_spec(text)
    assert [d.sheet for d in parsed.datasets.values()] == ["x_q", "x", "y" * 29 + "1", "y" * 29 + "2", "a" * 27 + "'bcd"]
    assert beautify._sheet_title("y" * 40, {"y" * 31}) == "y" * 27 + " 2"  # shortened only for the counter
    assert beautify._sheet_title("a\nb\x01'", set()) == "a_b_"
    assert not set(parsed.sources) & set(parsed.datasets)
    csv = tmp_path / "liste[2026].csv"  # CSV: the file name becomes the sheet name
    csv.write_text("Wert\n1\n", encoding="utf-8")
    assert [d.sheet for d in spec.parse_spec(beautify.describe(csv, "corporate")[0]).datasets.values()] == ["liste_2026_"]


def test_empty_file_is_refused(granted, tmp_path):
    path = tmp_path / "leer.xlsx"
    Workbook().save(path)
    with pytest.raises(ToolError, match="no visible sheet with data"):
        beautify.describe(path, "corporate")


def test_dataset_sheet_names_must_not_collide():
    base = "title: x\nsources: {q: {path: /x.csv}}\ndatasets:\n  d: {sql: SELECT 1 AS a, sheet: Übersicht}\n"
    with pytest.raises(ToolError, match="Duplicate sheet name"):
        spec.parse_spec(base + "sheets: [{name: übersicht, rows: [[{kpi: {label: n, data: d, agg: count}}]]}]")
    with pytest.raises(ToolError, match="Sheet name: 1–31"):
        spec.parse_spec(base.replace("Übersicht", "a/b"))
    assert spec.parse_spec(base).sheets == []  # data sheets only


def test_default_data_sheet_name_must_be_free(granted, tmp_path):
    """'Daten d' as a report sheet and dataset d without its own sheet name: rejected, not silently duplicated."""
    text = (f"title: x\nsources: {{q: {{path: {granted['kst']}, sheet: Budget}}}}\ndatasets:\n  d: SELECT * FROM q\n"
            "sheets: [{name: Daten d, rows: [[{kpi: {label: n, data: d, agg: count}}]]}]")
    with pytest.raises(ToolError, match="already taken"):
        report.build(spec.parse_spec(text), access.output(str(tmp_path / "Ausgabe" / "x.xlsx")), text)


def test_hidden_content_and_lost_parts_are_reported(granted, tmp_path):
    """Hidden sheets are not carried over; hidden rows and lost charts produce notes."""
    from openpyxl.chart import BarChart, Reference
    path = tmp_path / "versteckt.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Sichtbar"
    for row in [["Name", "Betrag"], ["a", 1], ["Geheim", 99], ["b", 2]]:
        ws.append(row)
    ws.row_dimensions[3].hidden = True
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    ws.add_chart(chart, "D2")
    for title, state in [("Gehälter", "hidden"), ("Intern", "veryHidden")]:
        hidden = wb.create_sheet(title)
        hidden.append(["Gehalt"])
        hidden.append([5000])
        hidden.sheet_state = state
    wb.save(path)
    text, notes = beautify.describe(path, "corporate")
    assert list(spec.parse_spec(text).datasets) == ["sichtbar"]
    assert "Sheet 'Gehälter' is hidden – not carried over" in notes
    assert "Sheet 'Intern' is hidden – not carried over" in notes
    assert "Charts in the source are not carried over" in notes
    assert any("hidden rows or columns" in n for n in notes)
    assert "Sheet 'Sichtbar': Header in row 1" in notes


@needs_lo
def test_check_notices_changed_data_without_formulas(granted, tmp_path):
    """A styled file of plain text has no formulas – changed data is still noticed."""
    path = tmp_path / "text.xlsx"
    wb = Workbook()
    wb.active.append(["Name", "Ort"])
    wb.active.append(["Meier", "Bonn"])
    wb.save(path)
    target, _, text = beautified(path, tmp_path)
    parsed = spec.parse_spec(text)
    assert report.check(parsed, target, [])["ok"]
    wb.active["B2"] = "Köln"
    wb.save(path)
    result = report.check(parsed, target, [])
    assert not result["ok"] and result["errors"] == ["Sheet: 1 rows differ"]
    with pytest.raises(ToolError, match="rebuild with build_report first"):
        report.export_pdf(parsed, target, [])


@needs_lo
def test_negative_red_and_formats(granted, tmp_path):
    path = tmp_path / "zahlen.xlsx"
    wb = Workbook()
    wb.active.append(["Konto", "A", "B", "C", "D", "E", "Saldo"])
    for i, saldo in enumerate([-1234.5, 99.25, 10.125]):
        wb.active.append([f"K{i}", 1, 2, 3, 4, 5, saldo])
    wb.save(path)
    text, _ = beautify.describe(path, "corporate")
    text = text.replace("    total: true", "    total: true\n    highlight: {Saldo: negative_red}")
    target = access.output(str(tmp_path / "Ausgabe" / "z.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    ws = load_workbook(target)["Sheet"]
    rules = [(rule.type, rule.operator, rule.formula) for cf in ws.conditional_formatting for rule in cf.rules]
    assert rules == [("cellIs", "lessThan", ["0"])]
    assert ws["G2"].number_format == "#,##0.00" and ws.page_setup.orientation == "landscape"  # 7 columns: landscape
    assert ws.sheet_properties.pageSetUpPr.fitToPage and ws.page_setup.fitToHeight == 0  # one page wide


@needs_lo
def test_control_characters_and_cancellation(granted, tmp_path):
    """Control characters in the header broke the table XML; 1e16 + 1.5 − 1e16 requires an exact sum."""
    path = tmp_path / "roh.csv"
    path.write_text("Na\x01me;Betrag\na;1e16\nb;1,5\nc;-1e16\nd;0,25\n", encoding="utf-8")
    target, result, _ = beautified(path, tmp_path)
    wb = load_workbook(target)  # not just read_only: the table XML is read too
    ws = wb["roh"]
    assert [c.value for c in ws[1]] == ["Name", "Betrag"] and result["check"]["ok"]


def test_more_than_30_sheets_and_too_long_descriptions(granted, tmp_path, monkeypatch):
    path = tmp_path / "viele.xlsx"
    wb = Workbook()
    for i in range(32):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = f"S{i}"
        ws.append(["Wert"])
        ws.append([i])
    wb.save(path)
    text, notes = beautify.describe(path, "corporate")
    assert len(spec.parse_spec(text).datasets) == 30
    assert "more than 30 sheets – sheet 'S30' and all after it not carried over" in notes
    monkeypatch.setattr(beautify, "MAX_TEXT", 500)
    with pytest.raises(ToolError, match="too many or too long column headers"):
        beautify.describe(path, "corporate")


def test_preview_build_hides_rows_beyond_50(granted, tmp_path):
    """In the preview build: data sheets and tables show at most 50 rows, the total rows stay visible."""
    text = (f"title: x\nlocale: en\nsources: {{crm: {{path: {granted['crm']}}}}}\ndatasets:\n"
            "  ist:\n    sql: SELECT auftragsdatum, umsatz_netto FROM crm\n    total: true\n"
            "sheets: [{name: S, rows: [[{table: {by: auftragsdatum, values: [{label: n, data: ist, agg: count}]}}]]}]")
    parsed = spec.parse_spec(text)
    with report._fresh(parsed, [], 50) as (path, writer):
        wb = load_workbook(path)
        data, sheet = wb["Data ist"], wb["S"]
        days = len({r[0] for r in writer.rows["ist"]})
        assert [data.row_dimensions[r].hidden for r in (51, 52, 156, 157)] == [False, True, True, False]
        assert data["A157"].value == "Total"  # total row in English, visible
        assert [sheet.row_dimensions[r].hidden for r in (54, 55, 4 + days, 5 + days)] == [False, True, True, False]
        assert f"Table by 'auftragsdatum': only the first 50 of {days} rows" in writer.notes


def test_size_limits_before_the_file_is_opened(granted, monkeypatch):
    """Attack: a small xlsx that unpacks to gigabytes – the limits apply before calamine or zip parsing for notes."""
    opened = []
    monkeypatch.setattr("excel_mcp.reader.MAX_UNPACKED", 1_000)
    monkeypatch.setattr(beautify, "_hidden_sheets", lambda p: opened.append("hidden") or set())
    monkeypatch.setattr(beautify, "_lost", lambda p: opened.append("lost") or [])
    with pytest.raises(ToolError, match="larger than"):
        beautify.describe(granted["crm"], "corporate")
    assert opened == []


def changed_sheet(path, old: bytes, new: bytes) -> None:
    """Workbook with one row, old replaced by new in the XML of its sheet."""
    source = path.with_name("source.xlsx")
    workbook(["K"]).save(source)
    with zipfile.ZipFile(source) as z, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as changed:
        for name in z.namelist():
            data = z.read(name)
            changed.writestr(name, data.replace(b' spans="1:1"', b"").replace(old, new) if "worksheets/" in name else data)


def test_search_for_hidden_rows_is_fast(tmp_path):
    """A comment full of "<row " took minutes."""
    path = tmp_path / "a.xlsx"
    changed_sheet(path, b"<sheetData>", b"<!--" + b"<row " * 200_000 + b"--><sheetData>")
    start = time.thread_time()
    assert beautify._lost(path) == [] and time.thread_time() - start < 1


@pytest.mark.parametrize("written,hidden", [(b'hidden="1"', True), (b"hidden='1'", True), (b'hidden = "true"', True),
                                            (b'hidden="0"', False), (b"spans='1:1'", False)])
def test_hidden_rows_however_they_are_written(tmp_path, written, hidden):
    path = tmp_path / "a.xlsx"
    changed_sheet(path, b"<row ", b"<row " + written + b" ")
    assert any("hidden rows" in note for note in beautify._lost(path)) == hidden
