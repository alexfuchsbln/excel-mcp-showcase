"""Synthetic test data: four deliberately differently structured files that belong together in content.

crm_export.xlsx     orders: title rows, numbers/dates as text, whitespace, duplicates, blank rows
planung_2026.xlsx   plan per region in wide format: two-row header (merged), months as columns, total row
erp_buchungen.csv   costs: delimiter ';', Windows-1252, German decimal numbers
kostenstellen.xlsx  master data (cost center → region) and budget with subtotals

Totals are stored as values, as in real exports (calamine later reads only values, no formulas).
"""
from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

REGIONS = ["Nord", "Süd", "West", "Ost"]
MONTHS = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]
COST_CENTERS = {  # cost center: (name, region, area)
    4100: ("Vertrieb Nord", "Nord", "Vertrieb"), 4200: ("Vertrieb Süd", "Süd", "Vertrieb"),
    4300: ("Vertrieb West", "West", "Vertrieb"), 4400: ("Vertrieb Ost", "Ost", "Vertrieb"),
    5100: ("IT", "Nord", "Verwaltung"), 5200: ("Personal", "Süd", "Verwaltung"),
}


def _de(n: float) -> str:
    return f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def crm_export(path: Path, rnd: random.Random) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Export"
    ws.append(["CRM-Export Aufträge – Stand 30.11.2026"])
    ws.append([])
    ws.append(["Filter: alle Regionen"])
    ws.append(["Auftragsdatum", " Region", "Kunde ", "Produkt", "Menge", "Umsatz netto"])
    prices = {"Basic": 49.0, "Pro": 129.0, "Enterprise": 899.0}
    rows = []
    for _ in range(150):
        product = rnd.choice(list(prices))
        qty = rnd.randint(1, 20)
        rows.append([
            (date(2026, 1, 1) + timedelta(days=rnd.randint(0, 330))).strftime("%d.%m.%Y"),
            rnd.choice(REGIONS) + (" " if rnd.random() < 0.2 else ""),
            f"Kunde {rnd.randint(1, 40):02d}",
            product,
            str(qty) if rnd.random() < 0.3 else qty,
            _de(qty * prices[product]),
        ])
    rows += rnd.sample(rows, 5)  # duplicates
    for i, row in enumerate(rows):
        ws.append(row)
        if i % 50 == 49:
            ws.append([])
    wb.save(path)


def planning(path: Path, rnd: random.Random) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    ws.append(["Umsatzplanung 2026"])
    ws.append([None, "Plan 2026"])
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=13)
    ws.append(["Region", *MONTHS])
    plan = [[rnd.randint(20, 60) * 500 for _ in MONTHS] for _ in REGIONS]
    for region, values in zip(REGIONS, plan, strict=True):
        ws.append([region, *values])
    ws.append(["Summe", *(sum(column) for column in zip(*plan, strict=True))])
    wb.save(path)


def erp_postings(path: Path, rnd: random.Random) -> None:
    with path.open("w", encoding="cp1252", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Buchungsdatum", "Kostenstelle", "Kostenart", "Betrag EUR"])
        for _ in range(120):
            w.writerow([
                (date(2026, 1, 1) + timedelta(days=rnd.randint(0, 330))).strftime("%d.%m.%Y"),
                rnd.choice(list(COST_CENTERS)),
                rnd.choice(["Reisekosten", "Software", "Löhne", "Marketing"]),
                _de(-rnd.uniform(100, 5000)),
            ])


def cost_centers(path: Path, rnd: random.Random) -> None:
    wb = Workbook()
    master = wb.active
    master.title = "Stammdaten"
    master.append(["Kostenstelle", "Bezeichnung", "Region", "Bereich"])
    for cc, (name, region, area) in COST_CENTERS.items():
        master.append([cc, name, region, area])
    budget = wb.create_sheet("Budget")
    budget.append(["Kostenstelle", "Bezeichnung", "Budget 2026"])
    total = 0
    for area in ("Vertrieb", "Verwaltung"):
        rows = [[cc, name, rnd.randint(40, 120) * 1000] for cc, (name, _, a) in COST_CENTERS.items() if a == area]
        subtotal = sum(row[2] for row in rows)
        for row in rows:
            budget.append(row)
        budget.append([None, f"Zwischensumme {area}", subtotal])
        total += subtotal
    budget.append([None, "Gesamt", total])
    wb.save(path)


SAMPLES = {"crm": ("crm_export.xlsx", crm_export), "plan": ("planung_2026.xlsx", planning),
           "erp": ("erp_buchungen.csv", erp_postings), "kst": ("kostenstellen.xlsx", cost_centers)}


def build_samples(target: Path, seed: int = 42) -> dict[str, Path]:
    """Creates all sample files in target (deterministically) and returns key → path."""
    rnd = random.Random(seed)
    out = {}
    for key, (name, build) in SAMPLES.items():
        out[key] = target / name
        build(out[key], rnd)
    return out
