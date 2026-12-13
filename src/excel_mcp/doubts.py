"""What may have changed numbers silently: a note for the AI at every build, and the last sheet of the workbook
("Hinweise"/"Notes") for people who only get the finished file – only if there is something to say."""
from __future__ import annotations

from typing import TYPE_CHECKING

from .util import numbered

if TYPE_CHECKING:
    from .writer import Writer

TEXTS = {
    "de": {"sheet": "Hinweise", "intro": "Das kann Zahlen in diesem Report betreffen.", "about": "Betrifft", "note": "Hinweis"},
    "en": {"sheet": "Notes", "intro": "This may affect numbers in this report.", "about": "Concerns", "note": "Note"},
}


class Doubt(str):
    """Note for the AI (English, with what to do in the spec) that also carries its wording for readers of the report."""
    readers: dict[str, str]  # locale of the report → text

    def __new__(cls, note: str, de: str, en: str) -> Doubt:
        self = super().__new__(cls, note)
        self.readers = {"de": de, "en": en}
        return self

    def at(self, place: str) -> Doubt:
        """The same doubt, every wording with place in front, e.g. 'Umsatz': …"""
        return Doubt(place + self, **{locale: place + text for locale, text in self.readers.items()})


NOT_RECALCULATED = Doubt(
    "formulas not recalculated (LibreOffice missing)",
    de="Die Formeln wurden beim Erstellen nicht nachgerechnet (LibreOffice fehlte), geprüft ist nur ihr Aufbau.",
    en="The formulas were not recalculated when the report was made (LibreOffice was missing); only their structure is checked.")


def write(w: Writer) -> None:
    """The notes sheet after all others, named so that it never collides. The texts quote source files: cells with text only."""
    texts, taken = TEXTS[w.spec.locale], {name.casefold() for name in w.sheet_names}
    name = numbered(texts["sheet"], lambda n: n.casefold() in taken)
    ws = w.wb.add_worksheet(name)
    w.sheet_names.append(name)
    w.page(ws, landscape=True)
    ws.hide_gridlines(2)
    ws.set_tab_color("#C00000")
    ws.set_column(0, 0, 32)
    ws.set_column(1, 1, 100)
    w.write_value(ws, 0, 0, texts["sheet"], bold=True, font_size=18, font_color=w.theme["title_fg"])
    w.write_value(ws, 1, 0, texts["intro"], italic=True, font_color="666666")
    for col, head in enumerate((texts["about"], texts["note"])):
        w.write_value(ws, 3, col, head, bold=True, bg_color=w.theme["header_bg"], font_color=w.theme["header_fg"])
    for row, (about, doubt) in enumerate(dict.fromkeys(w.doubts), 4):  # a file read twice says it once
        for col, text in enumerate((about, doubt.readers[w.spec.locale])):
            w.write_value(ws, row, col, text, text_wrap=True, valign="top", bottom=1, bottom_color=w.theme["border"])
