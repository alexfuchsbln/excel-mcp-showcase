from datetime import date, datetime, time

import pandas as pd
import pytest

from excel_mcp.clean import AMBIGUOUS, clean_dataframe, decimal_marks, parse_date, parse_number


@pytest.mark.parametrize("raw,decimal,expected", [
    ("1.234,56", ",", 1234.56), ("1234,5", ",", 1234.5), ("-12,00 €", ",", -12.0), ("1,234.56", ".", 1234.56),
    ("42", ",", 42.0), ("0", ".", 0.0), ("12,5%", ",", 0.125), ("1.234.567", ",", 1234567.0), ("1.234", ".", 1.234),
    ("1,234.56", ",", None), ("abc", ",", None), ("", ",", None),
    ("$1,234.50", ".", 1234.5), ("-£99", ".", -99.0), ("1,234.50 USD", ".", 1234.5), ("($1,234.50)", ".", -1234.5),
    ("(-5)", ".", None), ("(5", ".", None), ("1.234,50-", ",", -1234.5), ("$ -", ".", 0.0), ("-", ".", None), (".50", ".", 0.5),
    ("1 234 567", ",", 1234567.0), ("555 123 4567", ",", None), ("0.30000000000000004", ".", 0.30000000000000004),
    ("1234567890123456", ",", None),  # no Excel number holds more than 15 digits: identifier, stays text
])
def test_parse_number(raw, decimal, expected):
    assert parse_number(raw, decimal) == expected


@pytest.mark.parametrize("texts,expected", [
    (["1.5", "1.25", "1.125"], {"."}), (["1,234", "12,345.67", "1,000"], {"."}), (["1.234", "1,5"], {","}),
    (["1.234.567"], {","}), (["0.125", "0.250"], {"."}), ([".50"], {"."}),  # cannot be thousands
    (["1234.567"], set()),  # or an identifier
    (["1.234", "2.000"], set()),  # ambiguous
    (["1,5", "1.25"], {",", "."}),  # contradictory
])
def test_decimal_marks_are_decided_per_column(texts, expected):
    assert decimal_marks(texts) == expected


def test_english_numbers_are_not_off_by_a_factor_of_1000():
    """Decided per value, 1.125 next to 1.5 became 1125 and 1,000 next to 12,345.67 became 1.0."""
    out, _ = clean_dataframe(pd.DataFrame({"a": ["1.5", "1.25", "1.125"], "b": ["1,234", "12,345.67", "1,000"]}))
    assert out["a"].tolist() == [1.5, 1.25, 1.125] and out["b"].tolist() == [1234, 12345.67, 1000]


def test_contradicting_decimal_marks_stay_text():
    out, log = clean_dataframe(pd.DataFrame({"Betrag": ["1,5", "1.25"]}))
    assert out["Betrag"].tolist() == ["1,5", "1.25"] and any("decimal mark" in line for line in log)


def test_long_digit_strings_stay_text():
    """18-digit identifiers collapsed as floats – GROUP BY and JOIN merged different documents."""
    ids = ["123456789012345678", "123456789012345679", "123456789012345680"]
    out, _ = clean_dataframe(pd.DataFrame({"Beleg": ids}))
    assert out["Beleg"].tolist() == ids


def test_text_among_numbers_keeps_the_original_texts():
    out, log = clean_dataframe(pd.DataFrame({"Wert": ["1", "3,5", "05.01.2026", "n/a", "2"]}))
    assert out["Wert"].tolist() == ["1", "3,5", "05.01.2026", "n/a", "2"]
    assert not any("converted" in line for line in log)


@pytest.mark.parametrize("values,texts", [
    ([date(2026, 1, 5), 46030.0], ["2026-01-05", "46030"]),
    ([True, 3], ["True", "3"]),
    ([time(12, 30), 0.5], ["12:30:00", "0.5"]),
])
def test_mixed_value_kinds_become_text(values, texts):
    """A date column with one number made the whole file unreadable (DuckDB: DOUBLE → DATE)."""
    out, log = clean_dataframe(pd.DataFrame({"Spalte": pd.Series(values, dtype=object)}))
    assert out["Spalte"].tolist() == texts and any("mixed" in line for line in log)


def test_dates_and_timestamps_are_one_kind():
    out, log = clean_dataframe(pd.DataFrame({"Datum": pd.Series([date(2026, 1, 5), datetime(2026, 1, 6, 12)],
                                                                 dtype=object)}))
    assert out["Datum"].tolist() == [date(2026, 1, 5), datetime(2026, 1, 6, 12)] and not log


@pytest.mark.parametrize("raw,expected", [
    ("31.12.2026", datetime(2026, 12, 31)), ("2026-01-05", datetime(2026, 1, 5)), ("05/02/2026", datetime(2026, 2, 5)),
    ("15 Jan 2026", datetime(2026, 1, 15)), ("15 January 2026", datetime(2026, 1, 15)),
    ("Jan 15, 2026", datetime(2026, 1, 15)), ("15 Sept 2026", datetime(2026, 9, 15)),
    ("2026-01-05T14:30:10", datetime(2026, 1, 5, 14, 30, 10)), ("May 5, 2026", datetime(2026, 5, 5)), ("15-Jan-26", datetime(2026, 1, 15)),
    ("2026-01-05 14:30:10", datetime(2026, 1, 5, 14, 30, 10)), ("05.01.2026 14:30", datetime(2026, 1, 5, 14, 30)),
    ("15/01/2026 2:30 PM", datetime(2026, 1, 15, 14, 30)), ("12/31/2026", None), ("31.02.2026", None), ("kein datum", None),
])
def test_parse_date(raw, expected):
    assert parse_date(raw) == expected


@pytest.mark.parametrize("raw,expected", [
    ("01/02/2026", datetime(2026, 1, 2)), ("12/31/26", datetime(2026, 12, 31)), ("31/12/2026", None),
    ("1/15/2026 2:30:05 pm", datetime(2026, 1, 15, 14, 30, 5)), ("31.12.2026", datetime(2026, 12, 31)),
])
def test_parse_date_month_first(raw, expected):
    assert parse_date(raw, month_first=True) == expected


@pytest.mark.parametrize("texts,locale,expected", [
    (["1,234", "5,678"], "en-US", [1234, 5678]), (["1,234", "5,678"], "en-GB", [1234, 5678]),
    (["1,234", "5,678"], "de", [1.234, 5.678]), (["1.234"], "en-US", [1.234]), (["1.234"], "de", [1234]),
    (["01/02/2026"], "en-US", [datetime(2026, 1, 2)]), (["01/02/2026"], "en-GB", [datetime(2026, 2, 1)]),
    (["1.234,50"], "en-US", [1234.5]), (["31/12/2026"], "en-US", [datetime(2026, 12, 31)]),  # the values prove it
])
def test_locale_decides_only_what_the_values_leave_open(texts, locale, expected):
    out, log = clean_dataframe(pd.DataFrame({"a": texts}), locale)
    assert out["a"].tolist() == expected and not any(AMBIGUOUS in line for line in log)


@pytest.mark.parametrize("texts,ambiguous", [
    (["1,234", "5,678"], True), (["1.234"], True), (["01/02/2026"], True),
    (["1,234", "5.50"], False), (["1234"], False), (["01/02/2026", "12/31/2026"], False), (["05/05/2026"], False),
    (["01.02.2026"], False), (["2026-01-02"], False),
])
def test_ambiguous_columns_are_reported(texts, ambiguous):
    """1,234 silently became 1.234 and 01/02/2026 from the USA February 1."""
    _, log = clean_dataframe(pd.DataFrame({"a": texts}))
    assert any(AMBIGUOUS in line for line in log) == ambiguous


def test_mixed_date_orders_stay_text():
    out, _ = clean_dataframe(pd.DataFrame({"a": ["12/31/2026", "31/12/2026"]}))
    assert out["a"].tolist() == ["12/31/2026", "31/12/2026"]


def test_currency_is_reported_and_never_mixed():
    """Adding up dollars and euros would be a wrong number."""
    out, log = clean_dataframe(pd.DataFrame({"a": ["$5.50", "7.25 USD"], "b": ["$5.50", "€7.25"]}))
    assert out["a"].tolist() == [5.5, 7.25] and any("(USD)" in line for line in log)
    assert out["b"].tolist() == ["$5.50", "€7.25"] and any("several currencies ($, EUR)" in line for line in log)


def test_whole_numbers_in_parentheses_may_be_a_numbering():
    out, log = clean_dataframe(pd.DataFrame({"a": ["(5.50)", "7"], "b": ["(1)", "2"], "c": ["($5)", "(1,200.00)"]}), "en-US")
    assert out["a"].tolist() == [-5.5, 7] and out["c"].tolist() == [-5, -1200]
    assert out["b"].tolist() == ["(1)", "2"] and any("parentheses" in line for line in log)


def test_converts_trims_and_keeps_duplicates():
    df = pd.DataFrame({"Region": ["Nord ", "Süd", "Süd", None], "Umsatz": ["1.000,50", "0", "0", None]})
    out, log = clean_dataframe(df)
    assert out["Region"].tolist() == ["Nord", "Süd", "Süd"]  # duplicates can be genuine
    assert out["Umsatz"].tolist() == [1000.5, 0.0, 0.0]
    assert pd.api.types.is_float_dtype(out["Umsatz"])
    assert "1 empty rows removed" in log


def test_whole_numbers_become_integers():
    out, _ = clean_dataframe(pd.DataFrame({"ID": ["10023", "10024"], "Menge": [1.0, 2.0], "Preis": [1.5, None]}))
    assert out["ID"].tolist() == [10023, 10024] and str(out["ID"].dtype) == "Int64"
    assert str(out["Menge"].dtype) == "Int64" and pd.api.types.is_float_dtype(out["Preis"])


def test_leading_zeros_stay_text():
    out, _ = clean_dataframe(pd.DataFrame({"PLZ": ["01067", "10115", "80331"]}))
    assert out["PLZ"].tolist() == ["01067", "10115", "80331"]


def test_duplicate_headers_do_not_crash():
    df = pd.DataFrame([["1,5", "x", "2,5"]], columns=["Betrag", "Text", "Betrag"])
    out, _ = clean_dataframe(df)
    assert out.iloc[0].tolist() == [1.5, "x", 2.5]


def test_empty_columns_are_logged():
    out, log = clean_dataframe(pd.DataFrame({"A": [1, 2], "Leer": [None, None]}))
    assert list(out.columns) == ["A"] and "1 empty columns removed" in log


@pytest.mark.parametrize("texts", [
    ["2026.001", "2026.010", "2026.100"],  # became 2026.01 – joins failed
    ["0228 1234", "0221 9876"], ["020 7946 0958", "555 123 4567"],  # phone numbers lost their zero
])
def test_identifiers_stay_text(texts):
    out, _ = clean_dataframe(pd.DataFrame({"a": texts}))
    assert out["a"].tolist() == texts


def test_dates_swapped_by_excel_stay_text():
    """A US file opened in a German Excel: 01/02/2026 became a real February 1, 01/13/2026 stayed text."""
    mixed = pd.Series([date(2026, 2, 1), "01/13/2026"], dtype=object)
    out, log = clean_dataframe(pd.DataFrame({"a": mixed}), "en-US")
    assert out["a"].tolist() == ["2026-02-01", "01/13/2026"] and any("swapped" in line for line in log)
    out, _ = clean_dataframe(pd.DataFrame({"a": pd.Series([date(2026, 2, 1), "13.01.2026"], dtype=object)}))
    assert out["a"].tolist() == [date(2026, 2, 1), datetime(2026, 1, 13)]  # with dots there is only one order


@pytest.mark.parametrize("texts,locale,expected", [
    (["$1,234", "$5,678"], None, [1234, 5678]), (["£1,234"], None, [1234]), (["1.234 $"], None, [1234]),
    (["€ 1.234"], None, [1234]), (["$1,234"], "de", [1.234]),
    (["500", "$1,234"], None, [500, 1234]), (["USD 1.234"], None, [1234]),
])
def test_currency_in_front_means_english(texts, locale, expected):
    out, log = clean_dataframe(pd.DataFrame({"a": texts}), locale)
    assert out["a"].tolist() == expected and any(AMBIGUOUS in line for line in log) == (locale is None)


@pytest.mark.parametrize("texts,note", [
    (["1,200.00", "980.50", "n/a"], "mostly numbers"), (["15.03.55", "01.02.20"], "read as 20xx"),
])
def test_doubtful_columns_are_reported(texts, note):
    _, log = clean_dataframe(pd.DataFrame({"a": texts}))
    assert any(note in line for line in log)


def test_huge_whole_numbers():
    out, _ = clean_dataframe(pd.DataFrame({"a": [1e19, 2.0]}))  # larger than a 64-bit integer: was an internal error
    assert out["a"].tolist() == [1e19, 2.0]


@pytest.mark.parametrize("values,expected", [
    (["12,5 %", "8"], None), (["12,5 %", 8.0], None),  # became 0.125 and 8: an average of 406 %
    (["12,5 %", "8 %"], [0.125, 0.08]), (["12,5 %", "0"], [0.125, 0]), (["12,5 %", 0.08], [0.125, 0.08]),  # 0.08: cell in % format
])
def test_percentages_next_to_plain_numbers_stay_text(values, expected):
    out, log = clean_dataframe(pd.DataFrame({"a": pd.Series(values, dtype=object)}))
    assert out["a"].tolist() == (expected or ["12,5 %", "8"])
    assert any("percentages and plain numbers" in line for line in log) == (expected is None)
