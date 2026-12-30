from datetime import date, datetime, time, timedelta
from decimal import Decimal

import pandas as pd
import pytest
from openpyxl import load_workbook

from excel_mcp.util import column_kind, detect_header_row, is_rate, maybe_rate, to_excel, unique_headers


def test_unique_headers():
    assert unique_headers(["Betrag", None, "betrag", "Betrag", "  Umsatz\n netto "]) == [
        "Betrag", "Spalte 2", "betrag 2", "Betrag 3", "Umsatz netto"]


@pytest.mark.parametrize("rows,expected", [
    ((["Umsatzübersicht"], ["Region", 2024, 2025, 2026], ["Nord", 1, 2, 3]), 2),  # years in the header
    ((["Titel"], [], ["Filter: alle"], ["A", "B", "C"], [1, 2, 3]), 4),
    ((["A", "B"], [1, 2]), 1),
    ((["Mandant", 1000], ["Zeitraum", "01.2026"], ["Region", "Produkt", "Menge", "Betrag"], ["Nord", "A", 1, 2]), 3),
])
def test_detect_header_row(rows, expected):
    assert detect_header_row(rows) == expected


@pytest.mark.parametrize("key,header_row", [("crm", 4), ("plan", 3)])
def test_detect_header_row_in_samples(samples, key, header_row):
    assert detect_header_row(load_workbook(samples[key]).active.values) == header_row


@pytest.mark.parametrize("name,values,kind", [
    ("Kostenstelle", [4100, 4200], "id"),
    ("Reisekosten", [12.5, 99.0], "currency"),
    ("Jahresumsatz", [1200.5, 99.0], "currency"),
    ("Stückpreis", [12.99, 5.0], "currency"),
    ("Ist", [100, 200], "currency"),
    ("Liste", [1, 2], "int"),
    ("Distanz km", [12.5, 3.0], "number"),
    ("Kreditrate", [450.5, 300.0], "number"),
    ("Quote", [0.25, 0.5], "percent"),
    ("Quote", [25, 50], "int"),  # values above 150 % are not shares
    ("Jahr", [2025, 2026], "id"),
    ("Menge", [1, 2, "=SUM(B2:B3)"], "int"),  # formula in the total row does not count
    ("Datum", [date(2026, 1, 1)], "date"),
    ("Region", ["Nord", 1], "text"),
    ("Leer", [None], "text"),
])
def test_column_kind(name, values, kind):
    assert column_kind(name, pd.Series(values, dtype=object)) == kind


def test_headers_are_safe_for_excel_tables():
    """Control characters break the table XML, Excel reads _xHHHH_ as a character, headers over 255 characters fail."""
    assert unique_headers(["a\x01b\x7f", "_x0041_", "x" * 300, "\x02"]) == ["ab", "-x0041_", "x" * 251, "Spalte 4"]


@pytest.mark.parametrize("name,values,kind", [
    ("Kundennr", [1001, 1002], "id"), ("Rechnungsnr.", [5, 6], "id"), ("Postleitzahl", [53111, 50667], "id"),
    ("Geschäftsjahr", [2025, 2026], "id"), ("Monat", [1, 12], "id"), ("Kunden Nr.", [10023, 10024], "id"),
    ("Vorjahr", [1250000, 980000], "int"), ("Last year", [1250000, 980000], "int"), ("Konto Saldo", [5000, 7000], "int"),
    ("Umsatz", [Decimal("10.50"), Decimal("3.25")], "currency"), ("Menge", [Decimal("2"), Decimal("3")], "int"),
])
def test_ids_and_decimals(name, values, kind):
    assert column_kind(name, pd.Series(values, dtype=object)) == kind


def test_times_and_durations_as_excel_stores_them():
    assert to_excel(time(12, 0)) == 0.5 and to_excel(time(6, 0, 0, 500000)) == pytest.approx(0.25 + 0.5 / 86400)
    assert to_excel(timedelta(hours=30)) == 1.25
    days = [date(1900, 1, 1), date(1900, 2, 28), date(1900, 3, 1)]
    assert [to_excel(d) for d in days] == [1, 59, 61]  # Excel has a 29.02.1900
    assert [to_excel(datetime(d.year, d.month, d.day, 12)) for d in days] == [1.5, 59.5, 61.5]


@pytest.mark.parametrize("name,values,kind", [
    ("Net Sales", [1200, 99], "currency"), ("Costs", [12.5, 3.0], "currency"), ("Salary", [4100, 5200], "currency"),
    ("Amount $", [5, 7], "currency"), ("Profit", [100, 200], "currency"), ("Cost Center Budget", [100, 200], "currency"),
    ("Cost Center", [4100, 4200], "id"), ("Sales Order No", [10023, 10024], "id"), ("Invoice #", [5, 6], "id"),
    ("Order Number", [5, 6], "id"), ("Zip Code", [10115, 80331], "id"), ("Account", [4400, 8400], "id"),
    ("Number of orders", [5, 6], "int"), ("Sales Qty", [5, 6], "int"), ("Units", [5, 6], "int"),
    ("Growth", [0.12, 0.3], "percent"), ("Cost Center", [4100.5, 12.25], "currency"),
    ("Umsatz Monat", [125000, 98000], "currency"), ("Monat", [1, 12], "id"),
    ("Umsatz je Konto", [1200, 800], "currency"), ("Budget Kostenstelle", [1000, 3000], "currency"),
    ("Cost per Center", [5, 6], "currency"), ("Revenue by Account", [5, 6], "currency"),
    ("Sales Year", [2025, 2026], "id"), ("Sales Month", [1, 2], "id"), ("Number of Sales", [5, 6], "int"),
    ("Sales Orders", [5, 6], "int"), ("Actual Hours", [5, 6], "int"), ("Net Weight", [5.5, 6.0], "number"),
    ("Gross Profit %", [25.5, 30.1], "number"), ("Profit Growth", [1.8, 0.2], "number"),
    ("Exchange Rate", [1.08, 1.1], "number"), ("Share Price", [120.5, 3.0], "currency"), ("Sales Tax", [5.5, 1.0], "number"),
    ("Exchange Rate EUR/USD", [1.08, 1.1], "number"), ("Number", [5, 6], "int"), ("Umsatz Code", [5, 6], "currency"),
    ("CustomerID", [10023, 10024], "id"), ("ZipCode", [10115, 80331], "id"), ("NetSales", [5, 6], "currency"),
])
def test_english_column_names(name, values, kind):
    assert column_kind(name, pd.Series(values, dtype=object)) == kind


@pytest.mark.parametrize("name,values,rate,maybe", [
    ("Marge %", [12.5, 30], True, True), ("Wachstum in Prozent", [120, 30], True, False), ("Abweichung 2025 %", [12.5, 30], True, True),
    ("Exchange Rate", [1.08, 1.1], True, True), ("Wechselkurs", [1.08, 1.1], True, False), ("Anteil über 50 %", [12, 30], False, True),
    ("Growth", [12, 30], False, True), ("Rate", [95, 80], False, True), ("Marge", [1200, 3000], False, False),
    ("Exchange Qty", [5, 7], False, False), ("Exchange Fees", [3, 4], False, False), ("Umsatz", [12.5, 30], False, False),
    ("Umsatz inkl. 19 % MwSt", [11, 23], False, False), ("MwSt 19%", [19, 38], False, False),
    ("Auftragswert 100 %", [50, 60], False, False), ("Menge", [1, 2], False, False)])
def test_what_a_total_may_add_up(name, values, rate, maybe):
    assert (is_rate(name), maybe_rate(name, values)) == (rate, maybe)
