"""How large will a file be? Determined before calamine opens it – calamine allocates the whole area up to the last cell,
so a single cell far down and to the right in a 1.5 KB file took over 3 GB, and it copies a shared text for every cell.

The file's XML is read as a stream with Python's own parser (expat): xlsx/xlsm via the addresses on rows and cells (r="B7",
otherwise sequential as in calamine), ods via repeated rows and cells – there only filled ones count, because empty
repetitions up to the edge are in every file. Before that: the unpacked size of all parts (zip bomb).

Two programs may understand one crafted file differently. So calamine never gets the file itself but a copy with only the
checked parts under plain names (checked), and damaged or ambiguous XML is refused. xls is copied as it is and limited by its format to
65,536 × 256 cells per sheet; reader.py checks CSV while reading.
"""
from __future__ import annotations

import posixpath
import re
import shutil
import zipfile
import zlib
from array import array
from collections.abc import Iterator
from contextlib import contextmanager
from functools import lru_cache
from pathlib import Path
from typing import NamedTuple
from xml.parsers import expat
from xml.sax.saxutils import quoteattr

from .util import ToolError, by_computer, temporary_folder

_ADDRESS = re.compile(r"([A-Za-z]{1,7})([0-9]{1,10})")
_NUMBER = re.compile(r"[0-9]{1,10}")
_INDEX = re.compile(r"[0-9]{1,9}")
ROW = 1 << 15  # reported cells as row * ROW + column: a file can hold 20 million of them
NO_RESULT = 1 << 14  # added for a formula without a stored value; columns end far below
ZIPPED = (".xlsx", ".xlsm", ".ods")
CHUNK = 1 << 18
MAX_DEPTH = 200  # of nested tags
MAX_TAG = 1 << 20  # bytes of one tag with its attributes
MAX_NAMES = 20_000  # different tags and attributes
MAX_TEXT_BLOCK = 1 << 22  # characters between two tags; a cell in Excel holds 32,767
MAX_ELEMENTS = 1_000_000  # in the styles or the list of sheets; Excel allows 64,000 cell formats
MAX_TAGS = 60_000_000  # starts, ends and pieces of text in one file; 6 million cells with formula and value have 48 million
MAX_SHEETS = 5_000
AMPERSAND = ord("&")
_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_CELLS = ("table:table-cell", "table:covered-table-cell")


class Damaged(Exception):
    """The file breaks the rules of its format, or says two things at once."""


UNREADABLE = (Damaged, expat.ExpatError, zipfile.BadZipFile, zlib.error, KeyError, OSError, EOFError,
              RuntimeError)  # RuntimeError: encrypted, or an unknown kind of compression


class Package(zipfile.ZipFile):
    """An xlsx/xlsm/ods file, with the number of tags and pieces of text read so far (elements)."""
    tags = 0


class Limits(NamedTuple):
    cells: int  # per sheet
    columns: int
    total: int  # cells of all sheets
    text: int  # characters in all cells
    unpacked: int  # bytes


class Size:
    """Adds up one file while it is read, and refuses it as soon as a limit is exceeded."""

    def __init__(self, path: Path, limits: Limits) -> None:
        self.path, self.limits = path, limits
        self.rows = self.columns = self.before = self.chars = self.sheets = 0  # before: cells of the sheets before this one

    def sheet(self) -> None:
        """A new sheet begins."""
        self.before += self.rows * self.columns
        self.rows = self.columns = 0
        self.sheets += 1
        if self.sheets > MAX_SHEETS:
            raise ToolError(f"File too large: {self.path.name} has more than {MAX_SHEETS:,} sheets – split it first")

    def reach(self, row: int, column: int) -> None:
        """The sheet goes at least as far as this cell (1-based)."""
        self.rows, self.columns = max(self.rows, row), max(self.columns, column)
        check_size(self.path, self.rows, self.columns, self.limits.cells, self.limits.columns)
        if self.before + self.rows * self.columns > self.limits.total:
            raise ToolError(f"File too large: {self.path.name} has more than {self.limits.total:,} cells in all sheets together, "
                            "empty ones up to the last filled one included – split it first")

    def text(self, chars: int) -> None:
        self.chars += chars
        if self.chars > self.limits.text:
            raise ToolError(f"File too large: {self.path.name} has more than {self.limits.text:,} characters of text in its cells, "
                            "repeated text included – shorten it first")


@contextmanager
def checked(path: Path, limits: Limits) -> Iterator[tuple[Path, dict[str, array] | None]]:
    """A copy that calamine may open, only within the with block, and what check returns (None for xls)."""
    with temporary_folder() as folder:
        copy = folder / f"copy{path.suffix.lower()}"  # calamine goes by the ending, but only in lower case
        if copy.suffix in ZIPPED:
            yield copy, check(path, limits, copy)
        elif not _is_ole(path):
            raise ToolError(f"File not readable: {path.name} is no .xls file – give it the ending of its real type")
        else:
            shutil.copyfile(path, copy)
            yield copy, None


def _is_ole(path: Path) -> bool:
    """Container of xls files and of encrypted xlsx files."""
    with path.open("rb") as f:
        return f.read(len(_OLE)) == _OLE


def check(path: Path, limits: Limits, copy: Path | None = None) -> dict[str, array]:
    """Rejects an xlsx/xlsm/ods file that is larger than allowed or damaged, and otherwise writes the copy for calamine.
    Returns the error cells (#DIV/0! …) and, of xlsx/xlsm, formulas without a stored value (+ NO_RESULT) found on the way:
    sheet → row * ROW + column, 1-based – calamine delivers them as empty."""
    size = Size(path, limits)
    ods = path.suffix.lower() == ".ods"
    try:
        if _is_ole(path):
            raise ToolError(f"File is password-protected: {path.name} – or it is an old .xls file with a wrong name")
        with Package(path) as z:
            if sum(i.file_size for i in z.infolist()) > limits.unpacked:
                raise ToolError(f"File larger than {limits.unpacked // 1024 // 1024} MB unpacked: {path.name}")
            if any(i.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED) for i in z.infolist()):
                raise Damaged("unusual compression")  # others unpack whole blocks, whatever size is declared
            found = _ods(z, size) if ods else _xlsx(z, size)
            if copy:
                (_copy_ods if ods else _copy_xlsx)(z, copy)
            return found
    except UNREADABLE as e:
        if by_computer(e):
            raise
        raise ToolError(f"File not readable: {path.name} is damaged ({e}) – open and save it again") from e


def _copy_xlsx(z: zipfile.ZipFile, copy: Path) -> None:
    book = workbook(z)
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    names = {sheet.part: f"xl/worksheets/sheet{i}.xml" for i, sheet in enumerate(book.sheets.values(), 1)}
    _write(z, copy, {
        "_rels/.rels": f'<Relationships><Relationship Id="r" Type="{office}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/_rels/workbook.xml.rels": "<Relationships>" + "".join(
            f"<Relationship Id={quoteattr(s.reference)} Type={quoteattr(s.kind)} Target={quoteattr('/' + names[s.part])}/>"
            for s in book.sheets.values()) + "</Relationships>",
    }, {book.part: "xl/workbook.xml", book.styles: "xl/styles.xml", book.texts: "xl/sharedStrings.xml", **names})


def _copy_ods(z: zipfile.ZipFile, copy: Path) -> None:
    _write(z, copy, {"mimetype": "application/vnd.oasis.opendocument.spreadsheet", "META-INF/manifest.xml": "<manifest/>"},
           {"content.xml": "content.xml"})


def _write(z: zipfile.ZipFile, copy: Path, texts: dict[str, str], parts: dict[str | None, str]) -> None:
    """texts: name → content; parts: part of z → name in the copy, None: there is no such part."""
    with zipfile.ZipFile(copy, "w") as new:
        for name, text in texts.items():
            new.writestr(name, text)
        for part, name in parts.items():
            if part is not None:
                with z.open(part) as source, new.open(name, "w") as target:
                    shutil.copyfileobj(source, target, 1 << 20)


def check_size(path: Path, rows: int, columns: int, max_cells: int, max_columns: int) -> None:
    """Rejects a sheet with more columns or cells than allowed (also used by reader.py while reading)."""
    if columns > max_columns or rows * columns > max_cells:
        raise ToolError(f"Sheet too large in {path.name}: {rows} rows × {columns} columns "
                        f"(at most {max_columns} columns and {max_cells:,} cells)")


def elements(z: Package, part: str) -> Iterator[tuple[str, dict[str, str] | None, str]]:
    """(tag, attributes, text before it) for every start and end of an element in a zip part; at the end the attributes are
    None. Read in chunks – the part never sits in memory as a whole. Comments, CDATA and entities (&#48;) leave a null character
    in the text: calamine reads some values only up to there."""
    found: list[tuple[str, dict[str, str] | None, str]] = []
    text: list[str] = []
    depth = 0

    def start(name: str, attributes: dict[str, str]) -> None:
        nonlocal depth
        depth += 1
        if depth > MAX_DEPTH:
            raise Damaged("too deeply nested")
        tag(name, attributes)

    def end(name: str) -> None:
        nonlocal depth
        depth -= 1
        tag(name, None)

    def tag(name: str, attributes: dict[str, str] | None) -> None:
        if text:
            found.append((name, attributes, "".join(text)))
            text.clear()
        else:
            found.append((name, attributes, ""))

    def data(piece: str) -> None:  # called for every line and entity
        z.tags += 1
        at = parser.CurrentByteIndex - before
        if not 0 <= at < len(window):
            raise Damaged("position in the text unknown")
        if window[at] == AMPERSAND:
            mark()
        text.append(piece)

    def refuse(*_) -> None:
        raise Damaged("it defines its own XML rules")

    def mark(*_) -> None:
        text.append("\0")
    parser = expat.ParserCreate("utf-8")  # whatever the file declares: calamine reads UTF-8 only
    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.CharacterDataHandler = data
    parser.CommentHandler = parser.StartCdataSectionHandler = parser.ProcessingInstructionHandler = mark
    parser.StartDoctypeDeclHandler = refuse
    window = b""  # what the parser may still refer to
    before = 0  # bytes before it
    with z.open(part) as f:
        while chunk := f.read(CHUNK):
            window += chunk
            parser.Parse(chunk)
            z.tags += len(found)
            if z.tags > MAX_TAGS:
                raise Damaged("too many tags or lines")
            yield from found
            found.clear()
            done = max(parser.CurrentByteIndex, before)  # -1 within a tag that is longer than what was read so far
            window, before = window[done - before:], done
            text[:] = ["".join(text)] if text else []
            if len(window) > MAX_TAG or len(parser.intern) > MAX_NAMES or text and len(text[0]) > MAX_TEXT_BLOCK:  # stay in memory
                raise Damaged("a tag or text is too long, or there are too many different tags")
        parser.Parse(b"", True)
        yield from found


def _few(z: Package, part: str) -> Iterator[tuple[str, dict[str, str]]]:
    """(tag without prefix, attributes) of a part that describes the others."""
    count = 0
    for tag, attributes, _ in elements(z, part):
        if attributes is not None:
            count += 1
            if count > MAX_ELEMENTS:
                raise Damaged("too many styles, sheets or names")
            yield local(tag), attributes


def local(tag: str) -> str:
    """Name without the prefix: programs may choose it."""
    return tag.partition(":")[2] or tag


def _count(text: str | None, default: int) -> int:
    if text is None:
        return default
    if not _NUMBER.fullmatch(text) or int(text) < 1:
        raise Damaged(f"wrong number {text[:20]!r}")
    return int(text)


@lru_cache(maxsize=2000)
def _column(letters: str) -> int:
    column = 0
    for letter in letters.upper():
        column = column * 26 + ord(letter) - 64
    return column


def _position(address: str) -> tuple[int, int]:
    """B7 → (7, 2)."""
    if not (found := _ADDRESS.fullmatch(address)) or not (row := int(found[2])):
        raise Damaged(f"wrong cell address {address[:20]!r}")
    return row, _column(found[1])


class Cell(NamedTuple):
    row: int  # 1-based
    column: int
    attributes: dict[str, str]
    formula: bool
    value: str  # as in the file: for shared text its number
    filled: bool  # not just a format


def cells(z: Package, part: str) -> Iterator[Cell]:
    """Every cell of an xlsx/xlsm sheet."""
    row = column = 0
    at = None  # position of the open cell
    attributes, formula, value, filled = {}, False, "", False  # of this cell, as in Cell
    for tag, new, text in elements(z, part):
        if ":" in tag:
            tag = local(tag)
        if at:
            if tag == "c" and new is None:
                yield Cell(*at, attributes, formula, value, filled)
                at = None
            elif new is None:
                if tag == "v":
                    value += text
            elif tag in ("c", "row") or text.strip(" \t\r\n\0"):
                raise Damaged("wrong content in a cell")
            else:
                formula, filled = formula or tag == "f", True
                if tag == "v" and value:
                    value += "\0"  # a second value: which one counts?
        elif new is not None and tag == "row":
            row, column = _count(new.get("r"), row + 1), 0
        elif new is not None and tag == "c":
            at = _position(new["r"]) if "r" in new else (row, column + 1)
            column = at[1]
            attributes, formula, value, filled = new, False, "", False


def _xlsx(z: Package, size: Size) -> dict[str, array]:
    book = workbook(z)
    texts = _shared_texts(z, book.texts, size.limits.total) if book.texts else array("Q")
    longest = max(texts, default=0)
    if book.styles:  # also because damaged ones would silently lose currencies (formats.py)
        longest_code = formats = 0
        for tag, new in _few(z, book.styles):
            formats += tag == "xf"
            longest_code = max(longest_code, *map(len, new.values()), 0)
        size.text(formats * longest_code)  # calamine copies them for every format
    found: dict[str, array] = {}
    for sheet, (part, *_) in book.sheets.items():
        size.sheet()
        marked = found[sheet] = array("Q")
        for row, column, attributes, formula, value, _ in cells(z, part):
            if row > size.rows or column > size.columns:
                size.reach(row, column)
            kind = attributes.get("t")
            if "\0" in value and kind not in ("str", "inlineStr"):
                raise Damaged("a number in pieces")
            if kind == "s":
                index = int(value) if _INDEX.fullmatch(value) else -1  # calamine makes something else of " 1 "
                size.text(texts[index] if 0 <= index < len(texts) else longest)
            elif kind == "e":
                marked.append(row * ROW + column)
            elif formula and not value.strip() and kind not in ("str", "inlineStr"):  # the result of a formula may be ""
                marked.append(row * ROW + column + NO_RESULT)
    return found


def _names(z: Package) -> dict[str, str]:
    """Lower case → name of the parts: programs ignore case and the direction of the slashes."""
    stored = [name for name in z.namelist() if not name.endswith("/")]
    names = {name.replace("\\", "/").lower(): name for name in stored}
    if len(names) < len(stored):
        raise Damaged("it contains a part twice")
    return names


def _shared_texts(z: Package, part: str, most: int) -> array:
    """Length of every shared text of an xlsx/xlsm file."""
    lengths = array("Q")
    level = 0
    inside = False  # a shared text
    for tag, new, text in elements(z, part):
        if inside:
            lengths[-1] += len(text)
        if new is None:
            level -= 1
            inside = inside and level > 1
            continue
        level += 1
        tag = local(tag)
        if (tag == "sst") != (level == 1) or tag == "si" and level != 2:
            raise Damaged("wrong content in the shared texts")
        if level == 1 and int((re.sub(r"[^0-9]", "", new.get("uniqueCount", "")).lstrip("0") or "0")[:20]) > most:
            raise Damaged("wrong number of shared texts")  # calamine reserves memory for that many
        if tag == "si":
            inside = True
            lengths.append(0)
            if len(lengths) > most:
                raise Damaged("too many shared texts")
    return lengths


class Sheet(NamedTuple):
    part: str
    reference: str  # its id in the workbook
    kind: str


class Workbook(NamedTuple):
    part: str
    sheets: dict[str, Sheet]
    styles: str | None
    texts: str | None  # shared by the cells


def workbook(z: Package) -> Workbook:
    """Where the parts of an xlsx/xlsm file are; the order in the workbook says nothing about the part numbers."""
    names = _names(z)
    main = [r.get("Target", "") for r in _references(z, names["_rels/.rels"]) if r.get("Type", "").endswith("/officeDocument")]
    if len(main) != 1:
        raise Damaged("it is not clear where the workbook is stored")
    path = _path("/", main[0])
    folder, name = posixpath.split(path)
    references: dict[str | None, dict[str, str]] = {}
    for reference in _references(z, names[f"{folder}/_rels/{name}.rels".lstrip("/")]):
        if references.setdefault(reference.get("Id"), reference) is not reference:
            raise Damaged("two references with the same id")
    sheets: dict[str, Sheet] = {}
    used: set[str] = set()
    for tag, new in _few(z, names[path]):
        if tag == "sheet":
            ids = [v for k, v in new.items() if local(k) == "id"]
            reference = references.get(ids[0]) if len(ids) == 1 else None
            part = names.get(_path(folder, reference.get("Target", ""))) if reference else None
            if part is None or part in used or new.get("name", "") in sheets:
                raise Damaged("it is not clear where a sheet is stored")
            used.add(part)
            sheets[new.get("name", "")] = Sheet(part, ids[0], reference.get("Type", ""))
    return Workbook(names[path], sheets, *(names.get(f"{folder}/{other}".lstrip("/")) for other in ("styles.xml", "sharedstrings.xml")))


def _references(z: Package, part: str) -> list[dict[str, str]]:
    return [new for tag, new in _few(z, part) if tag == "Relationship"]


def _path(folder: str, target: str) -> str:
    """Name of a part as in _names: a target counts from the folder, with / at its start from the top."""
    return posixpath.normpath(posixpath.join("/", folder, target)).lstrip("/").lower()


def _ods(z: Package, size: Size) -> dict[str, array]:
    """Rows up to the last filled one, columns up to the last filled cell. Returns the error cells like _xlsx: whether calamine
    delivers their text, 0 or nothing depends on its version and on the program that wrote the file."""
    with z.open("META-INF/manifest.xml") as manifest:
        if b"encryption-data" in manifest.read(CHUNK):
            raise ToolError(f"File is password-protected: {size.path.name}")
    height = repeat = width = filled_width = row_chars = 0  # of the table and its open row
    chars = times = 0  # of the open cell
    in_table = in_row = in_cell = filled = False
    found: dict[str, array] = {}
    marked, errors = array("Q"), []  # of the table; columns in the open row
    for tag, new, text in elements(z, "content.xml"):
        if in_cell:
            chars += len(text)
            if new is None and tag in _CELLS:
                width += times
                if filled:
                    filled_width = width
                row_chars += chars * times
                in_cell = False
            elif new is not None:
                if tag in ("table:table", "table:table-row", *_CELLS):
                    raise Damaged("a table within a cell")
                filled = True
                chars += 1  # a tab, a line break or a paragraph
                if tag == "text:s":  # that many spaces
                    chars += _repeated(new, "text:c")
        elif tag == "table:table-row":
            if new is None:  # filled rows count with their repetition
                height += repeat
                if filled_width:
                    size.reach(height, filled_width)
                marked.extend(row * ROW + column for column in errors for row in range(height - repeat + 1, height + 1))
                size.text(row_chars * repeat)
            elif in_row:
                raise Damaged("a row within a row")
            else:
                repeat, width, filled_width, row_chars = _repeated(new, "table:number-rows-repeated"), 0, 0, 0
                errors = []
            in_row = new is not None
        elif tag == "table:table":
            if new is not None and in_table:
                raise Damaged("a table within a table")
            in_table = new is not None
            if in_table:
                size.sheet()
                height = 0
                name = new.get("table:name", "")
                if name in found:
                    raise Damaged("two sheets with the same name")
                marked = found[name] = array("Q")
        elif new is not None and tag in _CELLS:
            in_cell, times = True, _repeated(new, "table:number-columns-repeated")
            values = [v for k, v in new.items() if k.startswith("office:") or k == "table:formula"]
            filled, chars = bool(values), sum(map(len, values))  # calamine fills and copies it from the attributes alone
            if filled and new.get("calcext:value-type") == "error":
                if width + times > size.limits.columns:
                    size.reach(1, width + times)
                errors += range(width + 1, width + times + 1)
    return found


def _repeated(attributes: dict[str, str], name: str) -> int:
    return _count(attributes.get(name, "1").removeprefix("+"), 1)
