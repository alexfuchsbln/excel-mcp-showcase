import time
import tracemalloc
from datetime import datetime, timedelta

import pandas as pd
import pytest

from excel_mcp.doubts import Doubt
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
    start = time.thread_time()
    build([["a", "b"], ["North", 1], ["summe" + " " * 32_000 + "\n x", 1]])
    assert time.thread_time() - start < 1  # took seconds per cell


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


@pytest.mark.parametrize("label", ["Insgesamt", "Endsumme", "Teilsumme:", "Monatssumme", "Quartalssumme", "Jahressumme",
                                   "Gesamtbetrag", "Sum"])
def test_more_total_rows(label):
    """Less certain than "Summe": never without a word to the readers of the report."""
    df, _, log = build([["Region", "Umsatz"], ["Nord", 1], ["Süd", 2], [label, 3]])
    assert df["Umsatz"].sum() == 3 and "1 total rows removed (row 4)" in log
    [doubt] = [line for line in log if isinstance(line, Doubt)]
    assert f"'{label}' (row 4)" in doubt and f"'{label}' (Zeile 4)" in doubt.readers["de"]


@pytest.mark.parametrize("label", ["Versicherungssumme", "Nord Summe", "Insgesamt Nord",
                                   "Jahressumme Miete", "Jahressumme 2026", "Gesamtsumme Nord", "Monatssumme Januar"])
def test_unclear_total_words_are_kept_but_reported(label):
    df, _, log = build([["Region", "Umsatz"], ["Nord", 1], [label, 3]])
    assert len(df) == 2 and any("look like totals" in line and "(row 3)" in line for line in log)


@pytest.mark.parametrize("before,total", [
    ([2026, "Nord"], [2026, "Summe"]), (["2026", "Nord"], ["2026", "Summe"]), (["Nord", "A"], ["Nord", "Gesamt:"]),
    ([datetime(2026, 1, 1), "Nord"], [datetime(2026, 1, 31), "Insgesamt"]),
])
@pytest.mark.parametrize("amounts", [(1, 1), ("1,00 €", "1,00 €"), ("CHF 1.00", "CHF 1.00")])
def test_total_after_a_year_or_group(before, total, amounts):
    """Counted twice without a word, as only the first cell was looked at."""
    header = ["Jahr", "Region", "Produkt"][:len(before)] + ["Umsatz"]
    df, _, log = build([header, [*before, amounts[0]], [*total, amounts[1]]], header_row=1)
    assert df["Umsatz"].tolist() == [1] and "1 total rows removed (row 3)" in log
    [doubt] = [line for line in log if isinstance(line, Doubt)]
    assert f"'{total[-1]}' (row 3)" in doubt and "Zeile 3" in doubt.readers["de"]


def test_total_with_a_name_after_a_year_is_kept_but_reported():
    df, _, log = build([["Jahr", "Region", "Umsatz"], [2026, "Nord", 1], [2026, "Summe Nord", 1]])
    assert len(df) == 2 and any("look like totals" in line and "(row 3)" in line for line in log)


def test_total_words_without_a_number_after_them_are_data():
    rows = [["Feld", "Bedeutung"], ["betrag", "Gesamtbetrag"], ["umsatz", "Summe"], ["datum", "Total"]]
    assert len(build(rows)[0]) == 3
    df, _, log = build([["Region", "Umsatz", "Kommentar"], ["Nord", 1, "Summe"], ["Süd", 2, "gutes Ergebnis"]])
    assert len(df) == 2 and not any(isinstance(line, Doubt) for line in log)


def test_percent_without_evidence_is_reported():
    """0.5 below 'Fehlerquote %' may be 50 % or 0.5 %: shown a hundred times too large without a word."""
    rows = [["Werk", "Fehlerquote %"], ["A", 0.5], ["B", 1.2]]
    [doubt] = [line for line in build(rows)[2] if isinstance(line, Doubt)]
    assert doubt.startswith("'Fehlerquote %': ") and "divide by 100" in doubt and "50 %" in doubt.readers["de"]
    for clear in ([["Werk", "Quote"], ["A", "50 %"], ["B", "120 %"]], [["Werk", "Quote"], ["A", 0.5], ["B", 40]],
                  [["Werk", "Quote"], ["A", 0]], [["Werk", "Menge"], ["A", 0.5]]):
        assert not any(isinstance(line, Doubt) for line in build(clear)[2])


def test_total_word_in_every_row_is_no_total():
    """A file with nothing but totals counts nothing twice – and would be empty without them."""
    df, _, log = build([["Jahr", "Segment", "Umsatz"], [2025, "Gesamt", 1], [2026, "Gesamt", 2], [None, None, None],
                        ["Summe", None, 3]])
    assert df["Umsatz"].tolist() == [1, 2] and "1 total rows removed (row 5)" in log
    assert not any(isinstance(line, Doubt) for line in log)


@pytest.mark.parametrize("cell", ["sum", "total 1x"])
def test_many_total_words_are_fast(cell):
    """Attack: every total word looked at the rest of its row again – 85 KB took 15 seconds."""
    rows = [[f"c{i}" for i in range(1000)], *(["x"] + [cell] * 999 for _ in range(20))]
    start = time.thread_time()
    build(rows, header_row=1)
    assert time.thread_time() - start < 3


def test_total_word_in_every_row_above_a_footnote():
    df, _, _ = build([["Jahr", "Segment", "Umsatz"], [2025, "Gesamt", 1], [2026, "Gesamt", 2], ["Stand: 2026", None, None]])
    assert df["Umsatz"].dropna().tolist() == [1, 2]


@pytest.mark.parametrize("row", [["Nord", 10, None, "Summe", 60], ["Nord", "10,00 €", None, "Summe", 60],
                                 ["Nord", 4711, "A", "Total", 60], [4711, None, None, "Summe", 60]])
def test_total_word_after_another_number_is_kept_but_reported(row):
    """The word may belong to a block beside the table: the row lost its own number."""
    df, _, log = build([["Region", "Umsatz", "Art", "Neben", "Wert"], row, ["Süd", 50, "B", None, None]], header_row=1)
    assert len(df) == 2 and any("look like totals" in line and "(row 2)" in line for line in log)


def test_new_total_word_in_every_first_cell_is_no_total():
    df, _, _ = build([["Segment", "Umsatz"], ["Insgesamt", 1], ["Insgesamt", 2]])
    assert df["Umsatz"].tolist() == [1, 2]


@pytest.mark.parametrize("rows,umsatz,reported", [
    ([["Nord", "Gesamt", 1], ["Süd", "Gesamt", 2], ["Insgesamt", None, 3]], [1, 2], True),
    ([[2025, "Gesamt", 1], [2026, "Gesamt", 2], [2027, "Gesamt", None]], [1, 2], False),  # 2027: not yet known
    ([[2025, "Gesamt", 1], [2026, "Gesamt", 2], ["Quelle", None, 2026]], [1, 2, 2026], False),
    ([[2025, "Gesamt", 1], [2026, "Gesamt", 2], ["Summe", 2, 3]], [1, 2], False),  # the total row says nothing about its column
    ([["Insgesamt", "A", 1], ["Insgesamt", "B", 2], ["Quelle: X", None, None]], [1, 2], False),  # nor does a footnote
    ([["Nord", "Gesamt", 1], ["Süd", "Gesamt", 2], ["alle", "Summe", 3]], [1, 2, 3], True),  # no category, but two words
    ([["Nord", "A", timedelta(hours=1)], ["alle", "Summe", timedelta(hours=1)]], [timedelta(hours=1)], True),
])
def test_total_word_counts_only_beside_other_values_of_its_column(rows, umsatz, reported):
    df, _, log = build([["Region", "Segment", "Umsatz"], *rows], header_row=1)
    assert df["Umsatz"].dropna().tolist() == umsatz and any(isinstance(line, Doubt) for line in log) == reported


def test_many_cells_without_a_result_take_no_time():
    rows = [[f"h{i}" for i in range(1000)], *[["#NO_RESULT!"] * 1000 for _ in range(1000)], [1] * 1000]
    start = time.thread_time()
    _, _, log = build(rows)
    assert time.thread_time() - start < 2 and any("1000000 formula cells" in line for line in log)


def test_rows_with_only_spaces_are_no_records():
    df, _, log = build([["Region", "Umsatz", "Notiz"], ["N", 1, " "], [" ", None, "\u00a0"], ["S", 3, None]])
    assert df["Region"].tolist() == ["N", "S"] and "1 empty rows removed" in log
    with pytest.raises(ToolError, match="no data rows"):
        build([["Region", "Umsatz"], [" ", None]])


def test_a_column_with_only_spaces_stays():
    """Saved descriptions name it in their SQL."""
    assert list(build([["Region", "Notiz"], ["N", " "], ["S", " "]])[0].columns) == ["Region", "Notiz"]


def test_row_numbers_of_a_csv_count_blank_lines(tmp_path):
    """Notes name the rows as Excel shows them. header_row counts without blank lines, as saved descriptions do."""
    path = tmp_path / "a.csv"
    path.write_text("Titel\n\nStand\nRegion;Umsatz\nN;10\n\nS;#DIV/0!\nGesamt;10\n", encoding="utf-8")
    for chosen in (None, 3):
        df, header_row, log = build(read(path)["a"], chosen)
        assert header_row == 3 and df["Region"].tolist() == ["N", "S"]
        assert log[0] == "Header in row 4 (header_row: 3, blank lines do not count there)"
        assert "'Umsatz': row 7" in " ".join(log) and "1 total rows removed (row 8)" in log
    with pytest.raises(ToolError, match=r"Header row 8 does not exist \(sheet has 6 rows without blank lines\)"):
        build(read(path)["a"], 8)


def test_blank_lines_before_the_header_take_no_memory(tmp_path):
    """Attack: a row number for every blank line, 50 MB of them over 4 GB."""
    (tmp_path / "a.csv").write_text("Titel\n" + "\n" * 1_000_000 + "K;Wert\nA;1\n", encoding="utf-8")
    rows = read(tmp_path / "a.csv")["a"]
    tracemalloc.start()
    try:
        _, _, log = build(rows)
        assert tracemalloc.get_traced_memory()[1] < 5_000_000 and log[0].startswith("Header in row 1000002 ")
    finally:
        tracemalloc.stop()
