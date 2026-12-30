"""Raw rows of a sheet → cleaned table: find the header row, remove total rows, empty error cells, clean values."""
from __future__ import annotations

import re
from itertools import islice

import pandas as pd

from . import money
from .clean import Locale, Notes, clean_dataframe, is_english, is_number
from .doubts import Doubt
from .formats import PERCENT, UNNAMED
from .reader import NO_RESULT, Swallowed, row_numbers
from .util import ToolError, column_kind, detect_header_row, is_percent, named_currency, unique_headers

# First non-empty cell of a total row: "Summe", "Summe Nord", "Zwischensumme Vertrieb", "Gesamt", "Total:", "Sub-total" –
# but not "Gesamtumsatz" or a category "Ergebnis"
TOTAL = re.compile(r"((zwischen)?summe( .*)?|gesamt|gesamtsumme|gesamtergebnis|(grand |sub[- ]?)?totals?) ?:?", re.I)
# Alone in a cell, also in a later one: a total row too, but reported – it may be a category or an item
TOTAL_WORD = re.compile(r"((zwischen|end|teil|monats|quartals|jahres|gesamt)?summe|sum|gesamt|insgesamt|gesamtergebnis|gesamtbetrag|"
                        r"(grand |sub[- ]?)?totals?) ?:?", re.I)
# "North Total" or "Jahressumme 2026" may be one, "Total Energies" or "Jahressumme Miete" not: kept and reported
MAYBE_TOTAL = re.compile(r"(total|gesamt|insgesamt) .*|.* (total|gesamt|insgesamt|ergebnis|summe)|\w*summe( .*)?", re.I)
_YEAR = re.compile(r"(19|20)\d\d(\.0)?")
_HINT = re.compile(r"sum|total|gesamt|ergebnis", re.I)  # in all of the above: saves looking closer at every text
MAYBE_NAME = re.compile(r"summe (.*[^: ]) ?:?", re.I)  # the company "Summe Consulting GmbH", but "Summe Nord" below rows with "Nord"
ERROR = re.compile(r"#(ERROR!|DIV/0!|N/A|NV|VALUE!|WERT!|REF!|BEZUG!|NAME\?|NUM!|ZAHL!|NULL!|SPILL!|ÜBERLAUF!|CALC!|KALK!)")


def _labels(row: list) -> tuple[str, dict[int, str], dict[int, str]]:
    """What may name a total, with single spaces (the patterns take ages on thousands of them): the first non-empty cell, if
    it is text; column → text of that cell and of the later ones with a number after them (2026 | Summe | 30); and those that
    also have a number before them, other than a year in front (Nord | 10 | Summe | 60 – perhaps a block beside the table)."""
    texts = {j: " ".join(v.split()) for j, v in enumerate(row) if isinstance(v, str) and _HINT.search(v)}
    if not texts:
        return "", {}, {}
    first = next(j for j, v in enumerate(row) if v is not None)
    label = {first: texts.pop(first)} if first in texts else {}
    if not texts:
        return label[first], label, {}
    start = first + bool(_YEAR.fullmatch(str(row[first]).strip()))
    low = next((j for j in range(start, len(row)) if is_number(row[j])), len(row))
    high = next((j for j in range(len(row) - 1, -1, -1) if is_number(row[j])), 0)
    return (label.get(first, ""), label | {j: text for j, text in texts.items() if j < min(low, high)},
            {j: text for j, text in texts.items() if low < j < high})


def _total_words(rows: list[list], labels: list[tuple]) -> tuple[set[int], set[int]]:
    """Columns in which a total word names a total, as rows of data also hold other values there – where every cell says
    "Gesamt", nothing counts twice. And columns that hold nothing but several of these words: may be totals."""
    words: dict[int, set[str]] = {}
    for _, texts, _ in labels:
        for j, text in texts.items():
            if TOTAL_WORD.fullmatch(text):
                words.setdefault(j, set()).add(text.casefold())

    def other(v) -> bool:
        return not TOTAL_WORD.fullmatch(" ".join(v.split()) or "Summe") if isinstance(v, str) else v is not None
    numbers: dict[int, list[int]] = {}  # row → its first two columns with a number

    def data(i: int, j: int) -> bool:
        """Has the row a number beside column j – no footnote – and is it no total row?"""
        if i not in numbers:
            numbers[i] = list(islice((c for c, v in enumerate(rows[i]) if is_number(v)), 2))
        return any(c != j for c in numbers[i]) and not TOTAL.fullmatch(labels[i][0])
    sure = {j for j in words if any(other(row[j]) and data(i, j) for i, row in enumerate(rows))}
    return sure, {j for j, found in words.items() if j not in sure and len(found) > 1}


def _first_ten(items: list, separator: str = ", ") -> str:
    return separator.join(map(str, items[:10])) + (" …" if len(items) > 10 else "")


def _places(cells: dict[int, list[int]], headers: list[str], removed: set[int]) -> tuple[int, str, str]:
    """Cells (column → rows) outside of the removed rows: how many, and where in English and German: 'Umsatz': row 3, 7."""
    kept = {headers[c]: left for c, rows in sorted(cells.items()) if (left := [r for r in rows if r not in removed])}
    en, de = (_first_ten([f"'{header}': {row} {_first_ten(rows)}" for header, rows in kept.items()], "; ") for row in ("row", "Zeile"))
    return sum(map(len, kept.values())), en, de


def _error_cells(count: int, en: str, de: str, example: str) -> Doubt:
    return Doubt(
        f"{count} error cells (like {example}) read as empty ({en}) – sums and averages leave them out",
        de=f"Fehlerzellen wie {example} als leer gelesen: {count} ({de}) – in Summen und Durchschnitten fehlen sie",
        en=f"error cells like {example} read as empty: {count} ({en}) – sums and averages leave them out")


def _no_result(count: int, en: str, de: str) -> Doubt:
    return Doubt(
        f"{count} formula cells without a stored result read as empty ({en}) – unless they are meant to be empty, sums and "
        "averages leave them out; open the file in Excel and save it once",
        de=f"Formeln ohne gespeichertes Ergebnis als leer gelesen: {count} ({de}) – sollen sie nicht leer sein, fehlen sie in Summen "
           "und Durchschnitten; die Datei einmal in Excel öffnen und speichern",
        en=f"formulas without a stored result read as empty: {count} ({en}) – unless they are meant to be empty, sums and "
           "averages leave them out; open the file in Excel and save it once")


def _swallowed(en: str, de: str) -> Doubt:
    return Doubt(
        f"a quote is closed too late, the cell probably holds more rows: {en} – their numbers are missing; correct the quotes in "
        "the source",
        de=f"ein Anführungszeichen wird zu spät geschlossen, die Zelle enthält vermutlich weitere Zeilen: {de} – deren Zahlen fehlen",
        en=f"a quote is closed too late, the cell probably holds more rows: {en} – their numbers are missing")


def _maybe_names(names: dict[int, str], data: list[list]) -> Doubt | None:
    """Removed total rows (row → what follows "Summe") whose name does not appear in the rows, as that of a subtotal does."""
    known = {" ".join(v.split()).casefold() for row in data for v in row if isinstance(v, str)} if names else set()
    unknown = {n: name[:60] for n, name in names.items() if name.casefold() not in known}
    if not unknown:
        return None

    def listed(row: str) -> str:
        return _first_ten([f"'Summe {name}' ({row} {n})" for n, name in unknown.items()])
    return Doubt(
        f"removed as totals, but may be names: {listed('row')} – if one is a name, its numbers are missing: it has to be "
        "renamed in the source",
        de=f"als Summenzeilen weggelassen, können aber Namen sein: {listed('Zeile')} – dann fehlen ihre Zahlen",
        en=f"left out as total rows, but may be names: {listed('row')} – if so, their numbers are missing")


def _maybe_items(found: dict[int, str]) -> Doubt:
    """Rows (row → word) removed because of a TOTAL_WORD that may also be a category or an item."""
    def listed(row: str) -> str:
        return _first_ten([f"'{word}' ({row} {n})" for n, word in found.items()])
    return Doubt(
        f"removed as totals because of the total word: {listed('row')} – if it is a category or an item, its numbers are "
        "missing: it has to be renamed in the source",
        de=f"wegen des Summenworts weggelassen: {listed('Zeile')} – ist es eine Kategorie oder ein Posten, fehlen "
           "die Zahlen",
        en=f"left out because of the total word: {listed('row')} – if it is a category or an item, its numbers are missing")


def _fractions(header: str, cells: list, values: pd.Series) -> Doubt | None:
    """A column that is shown in percent only because of its name: 0.5 may be meant as 0.5 %."""
    if (not is_percent(header) or any(isinstance(v, str) and v.rstrip().endswith("%") for v in cells)
            or not values.any() or column_kind(header, values) != "percent"):
        return None
    return Doubt(
        f"'{header}': read as fractions (0.5 = 50 %) because of the name, no percent format found (xls and ods do not tell) – "
        "if the values are percentages already, divide by 100 in the SQL",
        de=f"'{header}': als Anteile gelesen (0,5 = 50 %), ein Prozentformat ist in der Quelle nicht erkennbar – sind es schon "
           "Prozentwerte, erscheinen sie hundertmal zu groß",
        en=f"'{header}': read as fractions (0.5 = 50 %), no percent format can be recognised in the source – if they are percentages "
           "already, they appear a hundred times too large")


def build(rows: list[list], header_row: int | None = None, locale: Locale | None = None,
          currencies: dict[int, dict[str, int]] | None = None) -> tuple[pd.DataFrame, int, Notes]:
    """(cleaned table, header row 1-based, log). header_row overrides the detection and, unlike the notes, does not count blank
    lines of a CSV file, as in saved descriptions. locale: see clean_dataframe,
    currencies: those and percent signs in the cell formats of the sheet (formats.py)."""
    errors: dict[int, list[int]] = {}  # column → rows
    no_result: dict[int, list[int]] = {}
    swallowed: dict[int, list[int]] = {}
    example, numbers, rows = "", row_numbers(rows), list(rows)
    for i, row in enumerate(rows):
        if found := {j for j, v in enumerate(row) if isinstance(v, str) and v.startswith("#") and (
                v == NO_RESULT or ERROR.fullmatch(v))}:
            example = example or next((row[j] for j in sorted(found) if row[j] not in ("#ERROR!", NO_RESULT)), "")
            rows[i] = [None if j in found else v for j, v in enumerate(row)]
            for j in found:
                (no_result if row[j] == NO_RESULT else errors).setdefault(j, []).append(numbers[i])
        for j in (j for j, v in enumerate(row) if isinstance(v, Swallowed)):
            swallowed.setdefault(j, []).append(numbers[i])
    if not any(v is not None for row in rows for v in row):
        raise ToolError("Sheet is empty")
    header_row = header_row or detect_header_row(rows)
    if not 1 <= header_row <= len(rows):
        counted = " without blank lines" if numbers[-1] != len(rows) else ""
        raise ToolError(f"Header row {header_row} does not exist (sheet has {len(rows)} rows{counted})")
    width = max(len(row) for row in rows)
    rows = [list(row) + [None] * (width - len(row)) for row in rows]
    data, totals, names, items, maybe = [], [], {}, {}, []
    labels = [_labels(row) for row in rows[header_row:]]
    sure, unsure = _total_words(rows[header_row:], labels)
    for number, (row, (first, texts, beside)) in zip(numbers[header_row:], zip(rows[header_row:], labels, strict=True), strict=True):
        if TOTAL.fullmatch(first):
            totals.append(number)
            if name := MAYBE_NAME.fullmatch(first):
                names[number] = name[1]
            continue
        words = {j: text for j, text in texts.items() if TOTAL_WORD.fullmatch(text)}
        if word := next((text for j, text in words.items() if j in sure), None):
            items[number] = word
            continue
        data.append(row)
        if (unsure & words.keys() or any(map(TOTAL_WORD.fullmatch, beside.values()))
                or any(MAYBE_TOTAL.fullmatch(text) for j, text in (texts | beside).items() if j not in words)):
            maybe.append(number)
    totals = sorted([*totals, *items])
    empty = "Column" if is_english(locale) else "Spalte"
    headers = unique_headers(rows[header_row - 1], empty)
    df, log = clean_dataframe(pd.DataFrame(data, columns=headers), locale)
    if df.empty:
        raise ToolError("Sheet has no data rows")
    shown = numbers[header_row - 1]
    log.insert(0, f"Header in row {shown}"
               + (f" (header_row: {header_row}, blank lines do not count there)" if shown != header_row else ""))
    if totals:
        log.append(f"{len(totals)} total rows removed (row {', '.join(map(str, totals))})")
    if doubt := _maybe_names(names, data):
        log.append(doubt)
    if items:
        log.append(_maybe_items(items))
    removed = {*numbers[:header_row], *totals}
    count, *places = _places(errors, headers, removed)
    if count:
        log.append(_error_cells(count, *places, example or "#DIV/0!"))
    count, *places = _places(no_result, headers, removed)
    if count:
        log.append(_no_result(count, *places))
    count, *places = _places(swallowed, headers, set())
    if count:
        log.append(_swallowed(*places))
    for column, header in enumerate(headers):
        if header not in df.columns or not pd.api.types.is_numeric_dtype(df[header]):
            continue
        marks = {mark for mark, last_row in (currencies or {}).get(column, {}).items() if last_row > header_row}
        if PERCENT not in marks and (doubt := _fractions(header, [row[column] for row in data], df[header])):
            log.append(doubt)
        unnamed = UNNAMED in marks and not named_currency(header)
        if marks := money.merged(marks - {PERCENT, UNNAMED}):
            log.append(f"'{header}': cell format ({', '.join(sorted(marks))})")
            log.marks[header] = money.merged(marks | log.marks.get(header, set()))
        elif unnamed:
            log.append(f"'{header}': cell format of an amount that names no currency, Excel shows that of the computer")
            if not log.marks.get(header):
                log.unnamed.add(header)
    if maybe:
        rows_kept = _first_ten(maybe)
        log.append(Doubt(
            f"{len(maybe)} rows look like totals and were kept (row {rows_kept}) – if they are, leave them out in the SQL, "
            "otherwise they count twice",
            de=f"mitgelesen, sehen aber wie Summenzeilen aus: {len(maybe)} (Zeile {rows_kept}) – ihre Zahlen können doppelt zählen",
            en=f"kept, but look like total rows: {len(maybe)} (row {rows_kept}) – their numbers may count twice"))
    return df, header_row, log
