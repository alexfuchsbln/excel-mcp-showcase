"""The sample data really have the quirks they are meant to show."""
import csv

from openpyxl import load_workbook

from .samples import MONTHS, build_samples


def test_deterministic(tmp_path):
    (tmp_path / "a").mkdir()
    (tmp_path / "b").mkdir()
    a, b = build_samples(tmp_path / "a"), build_samples(tmp_path / "b")
    for key in ("crm", "plan", "kst"):
        values = [list(load_workbook(x[key]).active.values) for x in (a, b)]
        assert values[0] == values[1], key
    assert a["erp"].read_bytes() == b["erp"].read_bytes()


def test_erp_csv_is_windows_1252_with_semicolon(samples):
    raw = samples["erp"].read_bytes()
    assert "Löhne".encode("cp1252") in raw and "Löhne".encode() not in raw
    rows = list(csv.reader(raw.decode("cp1252").splitlines(), delimiter=";"))
    assert rows[0] == ["Buchungsdatum", "Kostenstelle", "Kostenart", "Betrag EUR"]
    assert "," in rows[1][3] and len(rows) == 121


def test_plan_has_merged_header_and_total(samples):
    ws = load_workbook(samples["plan"])["Plan"]
    assert [str(r) for r in ws.merged_cells.ranges] == ["B2:M2"]
    assert [c.value for c in ws[3]] == ["Region", *MONTHS]
    assert ws["A8"].value == "Summe" and ws["B8"].value == sum(ws.cell(r, 2).value for r in range(4, 8))


def test_budget_has_subtotals(samples):
    ws = load_workbook(samples["kst"])["Budget"]
    labels = [ws.cell(r, 2).value for r in range(1, ws.max_row + 1)]
    assert labels[-1] == "Gesamt" and sum(1 for v in labels if str(v).startswith("Zwischensumme")) == 2
    assert ws.cell(ws.max_row, 3).value == sum(ws.cell(r, 3).value for r in range(2, ws.max_row)
                                               if not str(ws.cell(r, 2).value).startswith("Zwischensumme"))


def test_crm_has_text_numbers_and_title_rows(samples):
    ws = load_workbook(samples["crm"])["Export"]
    assert ws["A1"].value.startswith("CRM-Export") and ws["A4"].value == "Auftragsdatum"
    assert isinstance(ws["F5"].value, str) and "," in ws["F5"].value
