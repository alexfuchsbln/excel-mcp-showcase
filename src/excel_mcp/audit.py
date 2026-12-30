"""Audit log: one JSON line per call in ~/.config/excel-mcp/excel-mcp.log – never cell contents or query results."""
from __future__ import annotations

import fcntl
import json
import sys
from collections.abc import Iterable
from contextlib import suppress
from datetime import datetime
from pathlib import Path

from . import access
from .util import ToolError

NAME = "excel-mcp.log"
MAX_BYTES = 1_000_000  # beyond this, excel-mcp.log becomes excel-mcp.log.1 (one generation)


def record(tool: str, files: Iterable[Path] = (), ok: bool = True, note: str = "") -> bool:
    """Was the line written? A log that cannot be written must not hide what the call returned or why it failed."""
    try:
        _write(tool, files, ok, note)
    except OSError as e:
        with suppress(OSError):
            print(f"excel-mcp: log not written ({type(e).__name__}): {access.HOME}", file=sys.stderr)
        return False
    return True


def _write(tool: str, files: Iterable[Path], ok: bool, note: str) -> None:
    log = access.ensure_home() / NAME
    if _full(log):
        with log.with_name(log.name + ".lock").open("w") as lock:  # other threads and servers have the same log
            fcntl.flock(lock, fcntl.LOCK_EX)
            if _full(log):  # otherwise one of them was faster
                log.replace(log.with_name(log.name + ".1"))
    entry = {"time": datetime.now().isoformat(timespec="seconds"), "tool": tool,
             "files": list(dict.fromkeys(map(str, files))), "ok": ok, "note": note}  # each file once
    line = json.dumps(entry, ensure_ascii=False) + "\n"
    line = line.encode(errors="backslashreplace").decode()  # on Linux a file name need not be UTF-8
    access.write_private(log, line, append=True)


def _full(log: Path) -> bool:
    try:
        return log.stat().st_size > MAX_BYTES
    except FileNotFoundError:
        return False


def kind(error: Exception) -> str:
    """Kind of error for the log: text before the first colon and before the first ' – names, categories and cell
    values are in '…' (otherwise DuckDB names cell values, the AI its own names; an apostrophe as in O'Brien must not
    let anything through). Unexpected errors only with their type."""
    if not isinstance(error, ToolError):
        return type(error).__name__
    text = str(error).split(":")[0]
    return (text.split("'")[0] + "'…'" if "'" in text else text)[:100]
