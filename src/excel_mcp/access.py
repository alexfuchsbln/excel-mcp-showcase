"""Approvals: reads only from approved folders, writes only directly into their subfolder Ausgabe/.

Approvals are changed only by cli.py in the terminal, never by an MCP tool. Configuration in ~/.config/excel-mcp/
(folder 0700). This boundary is hard only via MCP: any process of the user – including the shell of an AI CLI – could
edit the file itself. Only a hurdle helps against that (.claude/settings.json), not a check here.
"""
from __future__ import annotations

import json
import os
import tempfile
import zipfile
from contextlib import contextmanager
from fnmatch import fnmatch
from pathlib import Path

from . import extent, reader
from .util import ToolError

HOME = Path.home() / ".config" / "excel-mcp"
OUTPUT_DIR = "Ausgabe"
SOURCE_SUFFIXES = (".xlsx", ".xlsm", ".xls", ".ods", ".csv")
MAX_BYTES = 50 * 1024 * 1024
MAX_LISTED = 200  # entries per list_sources
MARKER = "excel-mcp"  # marks own reports: document properties (docProps/custom.xml), in the PDF as keyword
# First line of every report description; the German one was written before 08.12.2026 and is still recognised.
YAML_MARKERS = ("# excel-mcp: report description – rebuild with: excel-mcp build <this file>",
                "# excel-mcp: Report-Beschreibung – neu bauen mit: excel-mcp build <diese Datei>")
YAML_MARKER = YAML_MARKERS[0]


def ensure_home() -> Path:
    HOME.mkdir(mode=0o700, parents=True, exist_ok=True)
    os.chmod(HOME, 0o700)
    return HOME


def write_private(path: Path, text: str, append: bool = False) -> None:
    """Writes a file only the user may read (0600)."""
    flags = os.O_WRONLY | os.O_CREAT | (os.O_APPEND if append else os.O_TRUNC)
    with os.fdopen(os.open(path, flags, 0o600), "w", encoding="utf-8") as f:
        f.write(text)


def roots() -> list[Path]:
    config = HOME / "config.json"
    if not config.exists():
        return []
    try:
        data = json.loads(config.read_text(encoding="utf-8"))
        return [Path(r) for r in data["roots"]]
    except (ValueError, KeyError, TypeError) as e:
        raise ToolError(f"configuration broken ({config}): check in the terminal with 'excel-mcp approvals'") from e


def _save(folders: list[Path]) -> None:
    ensure_home()
    tmp = HOME / "config.json.tmp"
    write_private(tmp, json.dumps({"roots": [str(f) for f in folders]}, indent=1, ensure_ascii=False))
    tmp.replace(HOME / "config.json")


def add_root(folder: Path) -> Path:
    real = folder.expanduser().resolve()
    if not real.is_dir():
        raise ToolError(f"not a folder: {folder}")
    if real == Path.home().resolve() or HOME.resolve().is_relative_to(real):
        raise ToolError(f"too broad: {real} – please approve a specific data folder")
    current = roots()
    if nested := [r for r in current if r != real and (r.is_relative_to(real) or real.is_relative_to(r))]:
        # otherwise <inner>/Ausgabe would be a source via the outer approved folder
        raise ToolError(f"nested with the approved folder {nested[0]} – revoke it first or choose another folder")
    if real not in current:
        _save([*current, real])
    return real


def remove_root(folder: Path) -> Path:
    real, current = folder.expanduser().resolve(), roots()
    if real not in current:
        raise ToolError(f"not approved: {real}")
    _save([r for r in current if r != real])
    return real


def _absolute(path: str) -> Path:
    p = Path(path).expanduser()
    if not p.is_absolute():
        raise ToolError(f"absolute path required: {path}")
    return p


def _granted() -> list[Path]:
    granted = roots()
    if not granted:
        raise ToolError("No approved folders. A human approves folders in the terminal: excel-mcp approve <folder>")
    return granted


def _excluded(relative: Path) -> bool:
    """Not sources: Ausgabe/ (own reports), hidden files and folders, Office lock files (~$…)."""
    first = relative.parts[0].casefold() if relative.parts else ""  # macOS: "ausgabe" is the same folder
    return first == OUTPUT_DIR.casefold() or any(part.startswith((".", "~$")) for part in relative.parts)


def list_sources(pattern: str = "*") -> tuple[list[Path], bool]:
    """Readable files in all approved folders (sorted, at most MAX_LISTED) and whether the list was truncated.
    Without excluded files and without links; the pattern applies to the file name, case-insensitive."""
    found = []
    for root in _granted():
        for folder, dirs, files in os.walk(root):  # does not follow links to folders
            dirs[:] = [d for d in dirs if not _excluded(Path(folder, d).relative_to(root))]
            found += [Path(folder, f) for f in files
                      if not _excluded(Path(folder, f).relative_to(root)) and f.lower().endswith(SOURCE_SUFFIXES)
                      and fnmatch(f.lower(), pattern.lower()) and not Path(folder, f).is_symlink()]
    return sorted(found)[:MAX_LISTED], len(found) > MAX_LISTED


def source(path: str) -> Path:
    """Checked, resolved path of a source file (links and .. resolved, then: inside an approved folder?)."""
    p = _absolute(path)
    try:
        real = p.resolve()
    except (ValueError, OSError) as e:  # e.g. a NUL byte in the path
        raise ToolError(f"invalid path: {path!r}") from e
    granted = _granted()
    root = next((r for r in granted if real.is_relative_to(r)), None)
    if root is None:
        raise ToolError(f"not approved: {p}. Approved folders: {', '.join(map(str, granted))}")
    if _excluded(real.relative_to(root)):
        raise ToolError(f"excluded (Ausgabe/, hidden or lock file): {p}")
    if not real.exists():
        raise ToolError(f"file not found: {p}")
    if not real.is_file():
        raise ToolError(f"not a file: {p}")
    if real.suffix.lower() not in SOURCE_SUFFIXES:
        raise ToolError(f"file type not allowed: {p.name} (allowed: {', '.join(SOURCE_SUFFIXES)})")
    if real.stat().st_size > MAX_BYTES:
        raise ToolError(f"file larger than {MAX_BYTES // 1024 // 1024} MB: {p.name}")
    return real


def without_marker(text: str) -> str:
    """Report description without its marker line (current or older)."""
    for marker in YAML_MARKERS:
        text = text.removeprefix(marker)
    return text.strip()


def is_own(path: Path) -> bool:
    """Was the file created by excel-mcp? Report: marker in the document properties; PDF: marker as keyword;
    spec: first line."""
    suffix = path.suffix.lower()
    try:
        if suffix == ".xlsx":
            with zipfile.ZipFile(path) as z:
                if z.getinfo("docProps/custom.xml").file_size > 65_536:  # own ones: a few hundred bytes
                    return False
                return f'name="{MARKER}"' in z.read("docProps/custom.xml").decode("utf-8")
        if suffix == ".pdf":
            return _pdf_is_own(path)
        with path.open(encoding="utf-8") as f:  # only the first line
            return f.readline(200).rstrip("\n") in YAML_MARKERS
    except (OSError, KeyError, UnicodeDecodeError, zipfile.BadZipFile):
        return False


def _pdf_is_own(path: Path) -> bool:
    import pypdfium2 as pdfium  # imported here: the approval commands do not need the PDF library
    try:
        doc = pdfium.PdfDocument(path)
    except pdfium.PdfiumError:
        return False
    try:
        return doc.get_metadata_dict().get("Keywords") == MARKER
    finally:
        doc.close()


def _in_output(path: str) -> Path:
    """<approved folder>/Ausgabe/<name>.xlsx as resolved path; an Ausgabe folder that is a link fails."""
    p = _absolute(path)
    if p.suffix.lower() != ".xlsx":
        raise ToolError(f"file type not allowed: {p.name} (report: .xlsx)")
    try:
        folder = p.parent.resolve()
    except (ValueError, OSError) as e:
        raise ToolError(f"invalid path: {path!r}") from e
    if not any(folder == r / OUTPUT_DIR for r in _granted()):
        raise ToolError(f"reports go only directly into <approved folder>/{OUTPUT_DIR}/, not: {p}")
    return folder / p.name


def output(path: str) -> Path:
    """Checked path for a report directly in <approved folder>/Ausgabe/ (.xlsx, the spec goes next to it as .yaml).
    Existing files are replaced only if they were created by excel-mcp – foreign files never, links never."""
    target = _in_output(path)
    try:
        target.parent.mkdir(exist_ok=True)
    except OSError as e:  # e.g. a file named Ausgabe
        raise ToolError(f"cannot create folder {target.parent}") from e
    for f in (target, target.with_suffix(".yaml")):
        replaceable(f)
    return target


def replaceable(path: Path) -> None:
    """Refuses a target where something not created by excel-mcp already exists (including links and folders)."""
    if path.is_symlink() or (path.exists() and (not path.is_file() or not is_own(path))):
        raise ToolError(f"'{path.name}' exists and was not created by excel-mcp – will not be overwritten")


def report(path: str) -> tuple[Path, Path]:
    """Existing excel-mcp report in <approved folder>/Ausgabe/ and its spec next to it (<name>.yaml) – for preview,
    check and PDF. The report is only read (stored values), never passed to LibreOffice."""
    target = _in_output(path)
    if target.is_symlink() or not target.is_file() or not is_own(target):
        raise ToolError(f"not an excel-mcp report: {target}")
    if target.stat().st_size > MAX_BYTES:
        raise ToolError(f"report larger than {MAX_BYTES // 1024 // 1024} MB: {target.name}")
    extent.check(target, reader.MAX_CELLS, reader.MAX_COLUMNS, reader.MAX_UNPACKED)  # the marker can be forged
    described = target.with_suffix(".yaml")
    if described.is_symlink() or not described.is_file() or not is_own(described):
        raise ToolError(f"'{described.name}' is missing or was not created by excel-mcp – the spec is required")
    return target, described


# umask can only be read by setting it: once at import, because tools run in parallel threads
UMASK = os.umask(0)
os.umask(UMASK)


@contextmanager
def replacing(target: Path):
    """Writes to a hidden temporary file in the same folder and swaps it in only at the end – after checking once
    more that no foreign file is at the target. Permissions as for a normally created file."""
    fd, tmp = tempfile.mkstemp(dir=target.parent, prefix=".excel-mcp-", suffix=target.suffix)
    os.close(fd)
    try:
        yield Path(tmp)
        replaceable(target)
        os.chmod(tmp, 0o666 & ~UMASK)
        os.replace(tmp, target)
    except BaseException:
        Path(tmp).unlink(missing_ok=True)
        raise
