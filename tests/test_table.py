import time
from datetime import datetime

import pandas as pd
import pytest

from excel_mcp.reader import read
from excel_mcp.table import build
from excel_mcp.util import ToolError


def test_crm_export(samples):
    df, header_row, log = build(read(samples["crm"])["Export"])
    assert header_row == 4 and len(df) == 155 and "Header in row 4" in log
    assert isinstance(df["Auftragsdatum"][0], datetime)
    assert pd.api.types.is_numeric_dtype(df["Umsatz netto"]) and str(df["Menge"].dtype) == "Int64"


def test_plan_wide_format_with_total(samples):
    df, header_row, log = build(read(samples["plan"])["Plan"])
    assert header_row == 3 and df["Region"].tolist() == ["Nord", "Süd", "West", "Ost"]
    assert "1 total rows removed (row 8)" in log


def test_budget_subtotals_removed(samples):
    df, _, log = build(read(samples["kst"])["Budget"])
    assert len(df) == 6 and "3 total rows removed (row 6, 9, 10)" in log


def test_erp_csv(samples):
    df, header_row, _ = build(read(samples["erp"])["erp_buchungen"])
    assert header_row == 1 and len(df) == 120
    assert (df["Betrag EUR"] < 0).all() and str(df["Kostenstelle"].dtype) == "Int64"


@pytest.mark.parametrize("label,is_total", [
    ("Summe", True), ("Summe Nord", True), ("Zwischensumme Vertrieb", True), ("Gesamt", True), ("Gesamtergebnis", True),
    ("Total:", True), ("Gesamtumsatz", False), ("Total Energies", False), ("Ergebnis", False), ("Summenformel", False),
])
def test_total_rows(label, is_total):
    df, _, _ = build([["Kategorie", "Wert"], ["Daten", 1], [label, 5]])
    assert (label not in df["Kategorie"].tolist()) == is_total


def test_headers_are_tidied_before_made_unique():
    df, _, _ = build([["Umsatz  netto", "Umsatz netto"], [1, 2]])
    assert list(df.columns) == ["Umsatz netto", "Umsatz netto 2"]


def test_header_row_is_always_reported():
    _, header_row, log = build([["Region", "Umsatz"], ["Nord", 1]])
    assert header_row == 1 and log[0] == "Header in row 1"


def test_whole_numbers_stay_integers(samples):
    df, _, _ = build(read(samples["kst"])["Stammdaten"])
    assert str(df["Kostenstelle"].dtype) == "Int64"


def test_header_only_sheet_is_a_tool_error():
    with pytest.raises(ToolError, match="no data"):
        build([["Name", "Wert"]])


def test_header_row_override_and_errors():
    rows = [["Titel", None], ["A", "B"], [1, 2]]
    assert list(build(rows, header_row=2)[0].columns) == ["A", "B"]
    with pytest.raises(ToolError, match="does not exist"):
        build(rows, header_row=9)
    with pytest.raises(ToolError, match="empty"):
        build([[None, None]])


@pytest.mark.parametrize("first", ["Totals", "Sub-total", "Sub Total", "Grand Totals:", "TOTAL"])
def test_english_total_rows(first):
    df, _, _ = build([["Region", "Sales"], ["North", 1], [first, 1]])
    assert df["Region"].tolist() == ["North"]


@pytest.mark.parametrize("first", ["North Total", "Total North", "Nord Ergebnis"])
def test_possible_total_rows_are_kept_but_reported(first):
    """Counted twice without a word – but "Total Energies" may just as well be a customer."""
    df, _, log = build([["Region", "Sales"], ["North", 1], [first, 1]])
    assert len(df) == 2 and any("look like totals" in line and "(row 3)" in line for line in log)


def test_total_pattern_is_fast():
    start = time.perf_counter()
    build([["a", "b"], ["North", 1], ["summe" + " " * 32_000 + "\n x", 1]])
    assert time.perf_counter() - start < 1  # took seconds per cell


def test_empty_headers_follow_the_language():
    rows = [["Region", None], ["North", 1]]
    assert list(build(rows, 1, "en-US")[0].columns) == ["Region", "Column 2"]
    assert list(build(rows, 1)[0].columns) == ["Region", "Spalte 2"]


def test_error_cells_are_reported_with_their_place():
    """A sum over a column with #DIV/0! silently came out too small."""
    rows = [["Region", "Umsatz"], ["Nord", 10], ["Süd", "#DIV/0!"], ["West", "#NV"], ["Summe", "#DIV/0!"]]
    df, _, log = build(rows)
    assert df["Umsatz"].tolist()[0] == 10 and df["Umsatz"].isna().sum() == 2
    assert any(line.startswith("2 error cells (like #DIV/0!) read as empty ('Umsatz': row 3, 4)") for line in log)
    assert rows[2][1] == "#DIV/0!"  # the rows are used again for a second source


@pytest.mark.parametrize("first,doubtful", [
    ("Summe Consulting GmbH", True), ("Summe", False), ("Zwischensumme Nord", False), ("Summe Nord AG", False),  # Nord AG: above
])
def test_removed_row_that_may_be_a_name_is_reported(first, doubtful):
    _, _, log = build([["Kunde", "Umsatz"], ["Nord AG", 1], [first, 5]])
    assert any("may be names" in line and f"'{first}' (row 3)" in line for line in log) == doubtful
