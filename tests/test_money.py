"""Every ISO currency: in texts, column names and the report. Cell formats: test_formats.py."""
import time

import pandas as pd
import pytest
from openpyxl import load_workbook

from excel_mcp import access, beautify, money, report, source, spec
from excel_mcp.clean import clean_dataframe
from excel_mcp.util import ToolError, column_kind, named_currency


def test_every_currency_is_read():
    """As code in front of and behind the amount, and with its symbol."""
    for code in money.DECIMALS:
        symbol = money.SYMBOLS.get(code, code)
        out, log = clean_dataframe(pd.DataFrame({"Betrag": [f"{code} 1.234,50", f"2,25 {code}"],
                                                 "Amount": [f"1,234.50 {symbol}", f"{symbol} 2.25"]}))
        assert out["Betrag"].tolist() == out["Amount"].tolist() == [1234.5, 2.25], code
        assert f"'Betrag': 2 numbers converted ({code})" in log


@pytest.mark.parametrize("texts,expected,mark", [
    (["CHF 1'234.50", "CHF 99.00", "CHF 12.–"], [1234.5, 99, 12], "CHF"), (["1 234,50 kr", "−99 kr."], [1234.5, -99], "kr"),
    (["¥1,234", "￥500"], [1234, 500], "¥"), (["₹1,23,456.00", "₹99"], [123456, 99], "INR"), (["5,000円"], [5000], "JPY"),
    (["R$ 1.234,56"], [1234.56], "BRL"), (["CA$7.25"], [7.25], "CAD"), (["US$5.50", "$7.25"], [5.5, 7.25], "USD"),
    (["JPY 1,234", "JPY 5"], [1234, 5], "JPY"), (["1.500 KRW"], [1500], "KRW"),  # no decimals: a separator is for thousands
    (["12.500 KWD"], [12.5], "KWD"),  # three decimals
])
def test_spellings(texts, expected, mark):
    out, log = clean_dataframe(pd.DataFrame({"a": texts}))
    assert out["a"].tolist() == expected and any(f"converted ({mark})" in line for line in log)


@pytest.mark.parametrize("texts", [
    ["TOP 10", "TOP 20"], ["TOP 1.1", "TOP 1.2"], ["Fr. 12.06"], ["PHP 8.2"], ["30 SEK"], ["12.5 Ft"], ["SVC 1001"], ["INR 2.5"],
])
def test_words_are_money_only_in_a_column_of_amounts(texts):
    out, log = clean_dataframe(pd.DataFrame({"a": texts, "Betrag": texts}))
    assert out["a"].tolist() == texts and any("'a': numbers with" in line and "stays text" in line for line in log)
    assert pd.api.types.is_numeric_dtype(out["Betrag"])


@pytest.mark.parametrize("texts,note", [
    (["SVC-1001", "SVC-1002"], "'SVC'"), (["MUR100"], "'MUR'"), (["CHF-5"], "'CHF'"), (["STN 001"], "'STN'"),  # identifiers
    (["$5.50", "7.25 CAD"], "several currencies ($, CAD)"), (["5 kr", "7 SEK"], "several currencies (SEK, kr)"),
    (["12,15,100", "7"], None), (["X$5", "X$6"], None), (["CHFX 5"], None),
])
def test_what_may_be_wrong_stays_text(texts, note):
    out, log = clean_dataframe(pd.DataFrame({"Betrag": texts}))
    assert out["Betrag"].tolist() == texts
    assert any(note in line for line in log) if note else not any("converted" in line for line in log)


@pytest.mark.parametrize("name,mark", [
    ("Umsatz CHF", "CHF"), ("CHF Umsatz", "CHF"), ("amount_chf", "CHF"), ("CHF", "CHF"), ("Preis (zł)", "PLN"), ("Betrag kr", "kr"),
    ("Umsatz SEK", "SEK"), ("umsatz_sek", "SEK"), ("Q1 (TRY)", "TRY"), ("Amount CAD ($)", "CAD"), ("Umsatz (Fr.)", "CHF"),
    ("Revenue k$", "$"), ("Umsatz T€", "EUR"), ("Preis (Ft)", "HUF"),
    ("Dauer SEK", None), ("dauer_sek", None), ("Teile NOK", None), ("PHP Kosten", None), ("Umsatz Fr", None), ("TOP", None),
    ("All Sales", None), ("sales_all", None), ("SALES ALL", None), ("PRICE TOP", None), ("Try Price", None), ("Amount EUR/CHF", None),
    ("Price per Sq Ft", None), ("SDG Score", None), ("AED Anzahl", None), ("Einwohner Kr.", None),
])
def test_currency_in_a_column_name(name, mark):
    assert named_currency(name) == mark


def test_column_with_a_currency_holds_amounts():
    assert column_kind("Q1 CHF", pd.Series([5, 7])) == "currency" and column_kind("Teile NOK", pd.Series([5, 7])) == "int"


@pytest.fixture
def folder(tmp_path):
    access.add_root(tmp_path)
    return tmp_path


def build(folder, header: str, currency: str, locale: str = "de") -> tuple[str, list[str]]:
    """(number format of the amount, notes) of a report over one column."""
    (folder / "a.csv").write_text(f"Region;{header}\nNord;1234,5\nSüd;7\n", encoding="utf-8")
    text = (f"title: x\nlocale: {locale}\ncurrency: {currency}\nsources: {{s: {{path: {folder / 'a.csv'}}}}}\n"
            "datasets:\n  d: {sql: SELECT * FROM s, total: true}\n")
    target = access.output(str(folder / "Ausgabe" / "a.xlsx"))
    notes = report.build(spec.parse_spec(text), target, text)["notes"]
    return load_workbook(target).active["B2"].number_format, notes


@pytest.mark.parametrize("header,currency,locale,expected", [
    ("Betrag", "CHF", "de", '#,##0.00 "CHF"'), ("Betrag", "CHF", "en", '"CHF "#,##0.00'), ("Betrag", "INR", "en", '"₹"#,##0.00'),
    ("Betrag", "JPY", "de", '#,##0 "JPY"'), ("Betrag", "KWD", "de", '#,##0.000 "KWD"'), ("Betrag PLN", "EUR", "de", '#,##0.00 "zł"'),
    ("Betrag (kr)", "EUR", "de", '#,##0.00 "kr"'), ("Betrag (kr)", "SEK", "de", '#,##0.00 "SEK"'),
])
def test_report_shows_symbol_and_decimals(folder, header, currency, locale, expected):
    assert build(folder, header, currency, locale) == (expected, [])


def test_unknown_currency_is_refused():
    with pytest.raises(ToolError, match="currency: 'XYZ' is not a currency code"):
        spec.parse_spec("title: x\ncurrency: XYZ\nsources: {s: {path: /a.csv}}\ndatasets: {d: SELECT 1}\n")


def test_shared_symbol_is_never_guessed(folder):
    (folder / "a.csv").write_text("Region;Betrag\nNord;1.234,50 kr\n", encoding="utf-8")
    text, _ = beautify.describe(folder / "a.csv", "corporate")
    notes = report.build(spec.parse_spec(text), access.output(str(folder / "Ausgabe" / "a.xlsx")), text)["notes"]
    assert "currency:" not in text and any("kr may be SEK, NOK, DKK, ISK" in note for note in notes)


def test_doubts_while_reading_are_repeated_by_the_report(folder):
    (folder / "a.csv").write_text("Kunde;Umsatz\nNord AG;10\nSumme Consulting GmbH;20\nWest KG;#DIV/0!\nOst;5\n", encoding="utf-8")
    text = f"title: x\nsources: {{s: {{path: {folder / 'a.csv'}}}}}\ndatasets: {{d: SELECT * FROM s}}\n"
    notes = report.build(spec.parse_spec(text), access.output(str(folder / "Ausgabe" / "a.xlsx")), text)["notes"]
    assert any("'Summe Consulting GmbH' (row 3)" in n for n in notes) and any("'Umsatz': row 4" in n for n in notes)


def test_code_that_may_mean_something_else_is_reported(folder):
    _, notes = build(folder, "Q1 SEK", "EUR")
    assert len(notes) == 1 and 'name the column "… (SEK)" in the SQL' in notes[0]
    assert build(folder, "Q1 SEK", "SEK") == ('#,##0.00 "SEK"', [])  # the report confirms it


def test_following_the_note_ends_it(folder):
    (folder / "a.csv").write_text("Region;Umsatz\nNord;CHF 1.234,50\n", encoding="utf-8")
    text = f"title: x\nsources: {{s: {{path: {folder / 'a.csv'}}}}}\ndatasets: {{d: SELECT umsatz AS umsatz_chf FROM s}}\n"
    assert not report.build(spec.parse_spec(text), access.output(str(folder / "Ausgabe" / "a.xlsx")), text)["notes"]


def test_columns_fit_long_numbers(folder):
    """1.234.567.890.123,50 came out as ###."""
    (folder / "a.csv").write_text("Region;Menge\nNord;1.234.567.890.123,50\n", encoding="utf-8")
    text = (f"title: x\nsources: {{s: {{path: {folder / 'a.csv'}}}}}\ndatasets: {{d: SELECT * FROM s}}\nsheets:\n  - name: B\n    rows:\n"
            "      - - table: {by: region, values: [{label: M, data: d, column: menge}]}\n")
    target = access.output(str(folder / "Ausgabe" / "a.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    assert load_workbook(target)["B"].column_dimensions["B"].width > 21


def test_many_and_long_texts_take_no_time():
    long = pd.DataFrame({"a": [f"Customer {i} TOP" for i in range(50_000)], "b": ["$" * 20] * 50_000})
    start = time.thread_time()
    clean_dataframe(long)
    clean_dataframe(pd.DataFrame({"a": ["$5 " * 10_000] * 1000}))
    assert time.thread_time() - start < 6


def test_a_header_cannot_name_the_currency_of_another_column(folder):
    """The currency was read back from the wording of the notes."""
    forged = [f"Menge': {text}" for text in ("numbers converted (USD)", "cell format (USD)")]
    (folder / "a.csv").write_text(f"Region;Menge;{';'.join(forged)}\nNord;5; x;y\nSüd;7; z;w\n", encoding="utf-8")
    text = beautify.describe(folder / "a.csv", "corporate")[0]
    assert "currency" not in spec.parse_spec(text).model_fields_set
    _, _, notes = source.File(folder / "a.csv").table("a")
    assert not notes.marks and not notes.unnamed
