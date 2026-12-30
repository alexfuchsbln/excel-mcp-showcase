"""Approvals: reads only from approved folders, writes only directly into their subfolder Ausgabe/.

Approvals are changed only by cli.py in the terminal, never by an MCP tool. Configuration in ~/.config/excel-mcp/
(folder 0700). This boundary is hard only via MCP: any process of the user – including the shell of an AI CLI – could
edit the file itself. Only a hurdle helps against that (.claude/settings.json), not a check here.
"""
from __future__ import annotations

import fcntl
import json
import os
import shutil
import tempfile
import zipfile
from collections.abc import Sequence
from contextlib import contextmanager, suppress
from fnmatch import fnmatch
from pathlib import Path
from threading import Lock

from . import extent, reader
from .util import STARTING, UNFINISHED, ToolError, by_computer

FOLDER = Path(".config") / "excel-mcp"  # in the home folder
HOME = Path.home() / FOLDER
CONFIG = "config.json"
OUTPUT_DIR = "Ausgabe"
SOURCE_SUFFIXES = (".xlsx", ".xlsm", ".xls", ".ods", ".csv")
MAX_BYTES = 50 * 1024 * 1024
MAX_LISTED = 200  # entries per list_sources
PDFIUM = Lock()  # the PDF library is not thread-safe and tools run in parallel threads: hold it while using the library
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
    config = HOME / CONFIG
    if not config.exists():
        return []
    try:
        data = json.loads(config.read_text(encoding="utf-8"))
        return [Path(r) for r in data["roots"]]
    except (ValueError, KeyError, TypeError) as e:
        raise ToolError(f"configuration broken ({config}): a person has to repair or delete this file; "
                        "after deleting it, approve the folders again in the terminal: excel-mcp approve <folder>") from e


def _save(folders: list[Path]) -> None:
    ensure_home()
    tmp = HOME / f"{CONFIG}.tmp"
    write_private(tmp, json.dumps({"roots": [str(f) for f in folders]}, indent=1, ensure_ascii=False))
    tmp.replace(HOME / CONFIG)


def _same(a: Path, b: Path) -> bool:
    """The same folder? macOS ignores case, so /volumes/data is /Volumes/Data."""
    try:
        return a == b or a.samefile(b)
    except OSError:  # e.g. deleted
        return False


def _inside(folder: Path, outer: Path) -> bool:
    return any(_same(f, outer) for f in (folder, *folder.parents))


def add_root(folder: Path) -> Path:
    real = folder.expanduser().resolve()
    if not real.is_dir():
        raise ToolError(f"not a folder: {folder}")
    if _same(real, Path.home()) or _inside(HOME.resolve(), real):
        raise ToolError(f"too broad: {real} – please approve a specific data folder")
    current = roots()
    if nested := [r for r in current if not _same(r, real) and (_inside(r, real) or _inside(real, r))]:
        # otherwise <inner>/Ausgabe would be a source via the outer approved folder
        raise ToolError(f"nested with the approved folder {nested[0]} – revoke it first or choose another folder")
    if real not in current:  # replaces another spelling of the same folder: paths are compared as text
        _save([*(r for r in current if not _same(r, real)), real])
    return real


def remove_root(folder: Path) -> Path:
    real, current = folder.expanduser().resolve(), roots()
    kept = [r for r in current if not _same(r, real)]
    if kept == current:
        raise ToolError(f"not approved: {real}")
    _save(kept)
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


def list_sources(pattern: str = "*", unreadable: list[Path] | None = None) -> tuple[list[Path], bool]:
    """Readable files in all approved folders (sorted, at most MAX_LISTED) and whether the list was truncated.
    unreadable collects the folders that could not be read (missing, no permission).
    Without excluded files and without links; the pattern applies to the file name, case-insensitive."""
    found = []
    for root in _granted():
        def failed(error: OSError, root=root) -> None:
            if unreadable is not None:
                unreadable.append(Path(error.filename or root))
        for folder, dirs, files in os.walk(root, onerror=failed):  # does not follow links to folders
            dirs[:] = [d for d in dirs if not _excluded(Path(folder, d).relative_to(root))]
            found += [Path(folder, f) for f in files
                      if not _excluded(Path(folder, f).relative_to(root)) and f.lower().endswith(SOURCE_SUFFIXES)
                      and fnmatch(f.lower(), pattern.lower()) and not os.path.islink(Path(folder, f))]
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
        path.open("rb").close()  # the PDF library does not say why it cannot read a file
        if suffix == ".xlsx":
            with zipfile.ZipFile(path) as z:
                if z.getinfo("docProps/custom.xml").file_size > 65_536:  # own ones: a few hundred bytes
                    return False
                return f'name="{MARKER}"' in z.read("docProps/custom.xml").decode("utf-8")
        if suffix == ".pdf":
            return _pdf_is_own(path)
        with path.open(encoding="utf-8") as f:  # only the first line
            return f.readline(200).rstrip("\n") in YAML_MARKERS
    except (OSError, KeyError, UnicodeDecodeError, zipfile.BadZipFile) as e:
        if by_computer(e):
            raise
        return False


def _pdf_is_own(path: Path) -> bool:
    import pypdfium2 as pdfium  # imported here: the approval commands do not need the PDF library
    with PDFIUM:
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
        raise ToolError(f"cannot create folder {target.parent} ({e.strerror}) – check the folder and its permissions") from e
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
    extent.check(target, reader.limits())  # the marker can be forged
    described = target.with_suffix(".yaml")
    if described.is_symlink() or not described.is_file() or not is_own(described):
        raise ToolError(f"'{described.name}' is missing or was not created by excel-mcp – the spec is required")
    return target, described


# umask can only be read by setting it: once at import, because tools run in parallel threads
UMASK = os.umask(0)
os.umask(UMASK)


@contextmanager
def replacing(*targets: Path):
    """One hidden temporary file per target, in the same folder. All are written before the first one is swapped in, after
    checking once more that no foreign file is at a target; if one cannot be swapped, all stay as they were.
    Permissions as for a normally created file."""
    temporary: list[Path] = []

    def hidden(target: Path) -> Path:
        with STARTING:
            fd, tmp = tempfile.mkstemp(dir=target.parent, prefix=".excel-mcp-", suffix=target.suffix)
            temporary.append(Path(tmp))
            UNFINISHED.add(Path(tmp))
        os.close(fd)
        os.chmod(tmp, 0o666 & ~UMASK)
        return Path(tmp)
    try:
        new = [hidden(target) for target in targets]
        yield new
        for target in targets:
            replaceable(target)
        with _alone(targets[0].parent):
            old = [Path(shutil.copy(t, hidden(t))) if t.exists() else None for t in targets[:-1]]
            with STARTING:  # a signal waits until all are swapped
                _swap(targets, new, old)
    finally:
        for tmp in temporary:
            tmp.unlink(missing_ok=True)
        UNFINISHED.difference_update(temporary)


def _swap(targets: Sequence[Path], new: list[Path], old: list[Path | None]) -> None:
    for done, (target, tmp) in enumerate(zip(targets, new, strict=True)):
        try:
            os.replace(tmp, target)
        except BaseException:  # Ctrl-C too
            for swapped, before in zip(targets[:done], old[:done], strict=True):
                os.replace(before, swapped) if before else swapped.unlink()
            raise


@contextmanager
def _alone(folder: Path):
    """No other thread and no other server swaps files in this folder meanwhile."""
    fd = os.open(folder, os.O_RDONLY)
    try:
        with suppress(OSError):  # some network drives have no locks
            fcntl.flock(fd, fcntl.LOCK_EX)
        yield
    finally:
        os.close(fd)
