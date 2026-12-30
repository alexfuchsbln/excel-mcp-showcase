"""Check: every formula yields the expected value (from SQL), and there are no other formulas. LibreOffice
recalculates the results (headless, separate process, macOS/Linux only), or they come from the stored values.

LibreOffice only gets workbooks that excel-mcp has just written itself (temporary files) – never an existing file:
its marker proves nothing, it survives when someone changes the workbook in Excel. In addition, the profile disables
macros, link updates and links from foreign documents (second layer)."""
from __future__ import annotations

import os
import shutil
import subprocess
import zipfile
from collections import Counter
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import date, time, timedelta
from pathlib import Path

from openpyxl import load_workbook

from .util import RUNNING, STARTING, ToolError, cell_text, kill_group, temporary_folder, to_excel

TIMEOUT = 90  # seconds per LibreOffice run
MAX_CELLS = 20_000_000  # per sheet when reading a workbook: data sheets with 2 million cells and room for formulas
ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")
# Profile: always recalculate on load (otherwise the stored values apply); never update links
# (Calc: 0 always, 1 never, 2 ask); no macros; no links from documents outside trusted locations;
# fixed locale: the same result on every machine (text read as a number or date, separators in the PDF)
_PROFILE = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>{locale}</value></prop></item>
<item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>1</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Security/Scripting">
  <prop oor:name="DisableMacrosExecution" oor:op="fuse"><value>true</value></prop>
  <prop oor:name="BlockUntrustedRefererLinks" oor:op="fuse"><value>true</value></prop></item>
</oor:items>
"""


def soffice() -> str | None:
    return shutil.which("soffice") or shutil.which("libreoffice")


@contextmanager
def converted(path: Path, target: str, locale: str = "de-DE") -> Iterator[Path]:
    """Converts a copy of path (target e.g. "xlsx:…") and yields the result file. path: only a workbook that
    excel-mcp has just written itself. locale: how numbers look in a PDF.
    Copy, profile and result live in a temporary folder that is always deleted afterwards."""
    exe = soffice()
    if not exe:
        raise ToolError("LibreOffice (soffice) is not installed")
    with temporary_folder() as tmp:
        (tmp / "profile/user").mkdir(parents=True)
        (tmp / "profile/user/registrymodifications.xcu").write_text(_PROFILE.format(locale=locale), encoding="utf-8")
        src = tmp / "src" / path.name  # copy: otherwise LibreOffice puts a lock file next to the source
        src.parent.mkdir()
        shutil.copyfile(path, src)
        with STARTING:
            proc = subprocess.Popen(
                [exe, f"-env:UserInstallation={(tmp / 'profile').as_uri()}", "--headless", "--norestore",
                 "--convert-to", target, "--outdir", str(tmp / "out"), str(src)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, start_new_session=True, env={**os.environ, "HOME": str(tmp)})
            RUNNING.add(proc.pid)
        try:
            _, err = proc.communicate(timeout=TIMEOUT)
        except subprocess.TimeoutExpired as e:
            raise ToolError(f"LibreOffice did not respond within {TIMEOUT} s") from e
        finally:  # also end processes that LibreOffice started itself
            kill_group(proc.pid)
            RUNNING.discard(proc.pid)
            proc.wait()
        out = tmp / "out" / f"{src.stem}.{target.split(':')[0]}"
        if proc.returncode or not out.exists():
            raise ToolError(f"LibreOffice could not convert '{path.name}': {err.decode(errors='replace')[-300:]}")
        yield out


def formula_cells(path: Path) -> set[tuple[str, str]]:
    """(sheet, cell) of every formula – by the real cell type: a text like '=WEBSERVICE(…)' is not a formula."""
    try:
        wb = load_workbook(path, read_only=True)
    except (OSError, KeyError, zipfile.BadZipFile) as e:
        raise ToolError(f"Workbook not readable: {path.name}") from e
    try:
        for ws in wb.worksheets:  # the size is stated in the workbook; forged, it kept the iteration busy for a quarter of an hour
            if (ws.max_row or 0) * (ws.max_column or 0) > MAX_CELLS:
                raise ToolError(f"Workbook too large: {path.name}")
        return {(ws.title, c.coordinate) for ws in wb.worksheets for row in ws.iter_rows() for c in row
                if c.data_type == "f"}
    finally:
        wb.close()


def _values(path: Path, cells: set[tuple[str, str]]) -> dict[tuple[str, str], object]:
    """(sheet, cell) → stored value, for the given cells."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = {sheet for sheet, _ in cells}
        return {(ws.title, c.coordinate): c.value for ws in wb.worksheets if ws.title in sheets
                for row in ws.iter_rows() for c in row if (ws.title, getattr(c, "coordinate", None)) in cells}
    finally:
        wb.close()


def computed_values(path: Path, cells: set[tuple[str, str]]) -> dict[tuple[str, str], object]:
    """(sheet, cell) → value recalculated by LibreOffice, for the given formula cells (stored values do not count)."""
    if not cells:
        return {}
    with converted(path, "xlsx:Calc MS Excel 2007 XML") as recalculated:
        return _values(recalculated, cells)


def compare(path: Path, expected: dict[tuple[str, str], object], stored: bool = False,
            slack: dict[tuple[str, str], float] | None = None) -> dict:
    """Check: the formula cells must be exactly the expected ones (checked even without LibreOffice), and each must
    yield its expected value – recalculated by LibreOffice (only for own, freshly written workbooks; skipped without
    LibreOffice) or, with stored=True, the values stored in the file (for existing reports).
    slack: what a cell may be off by, because its numbers are rounded in the workbook. Empty text and an empty cell count
    as equal."""
    found = formula_cells(path)
    errors = [f"{s}!{c}: formula without expected value" for s, c in sorted(found - expected.keys())]
    errors += [f"{s}!{c}: expected formula missing" for s, c in sorted(expected.keys() - found)]
    result = {"formulas": len(found), "recalculated": False, "mismatches": [], "errors": errors}
    if stored or soffice():
        values = _values(path, found) if stored else computed_values(path, found)
        for sheet, coord in sorted(found & expected.keys()):
            if (sheet, coord) not in values:
                errors.append(f"{sheet}!{coord}: no result")
                continue
            got, want = values[(sheet, coord)], expected[(sheet, coord)]
            if isinstance(got, str) and got.startswith(ERRORS):
                errors.append(f"{sheet}!{coord}: {got}")
            elif not _same(to_excel(got), to_excel(want), (slack or {}).get((sheet, coord), 0)):
                result["mismatches"].append(f"{sheet}!{coord}: formula {got!r}, expected {want!r}")
        result["recalculated"] = not stored
    result["ok"] = not result["mismatches"] and not errors
    return result


def data_differences(path: Path, tables: dict[str, tuple[list[str], list[tuple], bool]]) -> list[str]:
    """Stored values of the data sheets against the expected ones: sheet → (columns, rows, with total row?). This also
    catches changed data without a formula on it. Order does not matter (without ORDER BY it changes, and the
    formulas do not depend on it); duplicates count."""
    wb = load_workbook(path, read_only=True, data_only=True)
    found = []
    try:
        for sheet, (columns, rows, total) in tables.items():
            if sheet not in wb.sheetnames:
                found.append(f"{sheet}: data sheet missing")
                continue
            stored = [_row(r, len(columns)) for r in wb[sheet].iter_rows(values_only=True)]
            if not stored or stored[0] != _row(columns, len(columns)):
                found.append(f"{sheet}: column headers differ")
                continue
            data, rest = stored[1:len(rows) + 1], stored[len(rows) + 1:]
            if differing := sum((Counter(_row(r, len(columns)) for r in rows) - Counter(data)).values()):
                found.append(f"{sheet}: {differing} rows differ")
            elif sum(any(v is not None for v in r) for r in rest) != total:
                found.append(f"{sheet}: number of rows differs")
    finally:
        wb.close()
    return found


def _row(values, width: int) -> tuple:
    """Comparable row: values as the workbook stores them, empty = None, padded to width."""
    return tuple(_stored(v) for v in [*values[:width], *[None] * (width - len(values))])


def _stored(value):
    """Value as it comes back after saving: times to milliseconds (openpyxl rounds like that), numbers to 15 digits
    (Excel holds no more), everything else as text without control characters and truncated (lists as in the report)."""
    temporal = isinstance(value, (date, time, timedelta))
    value = to_excel(value)
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        value = float(f"{round(value * 86_400_000) / 86_400_000 if temporal else value:.16g}")  # as XlsxWriter writes it
        return float(f"{value:.15g}")
    return cell_text(str(value)) or None


def _same(a, b, slack: float = 0) -> bool:
    if a in (None, "") and b in (None, ""):
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b)) + slack
    return a == b
