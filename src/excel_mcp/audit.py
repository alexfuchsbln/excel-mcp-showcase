"""Audit log: one JSON line per call in ~/.config/excel-mcp/excel-mcp.log – never cell contents or query results."""
from __future__ import annotations

import json
from collections.abc import Iterable
from datetime import datetime
from pathlib import Path

from . import access
from .util import ToolError

MAX_BYTES = 1_000_000  # beyond this, excel-mcp.log becomes excel-mcp.log.1 (one generation)


def record(tool: str, files: Iterable[Path] = (), ok: bool = True, note: str = "") -> None:
    log = access.ensure_home() / "excel-mcp.log"
    if log.exists() and log.stat().st_size > MAX_BYTES:
        log.replace(log.with_name(log.name + ".1"))
    entry = {"time": datetime.now().isoformat(timespec="seconds"), "tool": tool,
             "files": list(dict.fromkeys(map(str, files))), "ok": ok, "note": note}  # each file once
    access.write_private(log, json.dumps(entry, ensure_ascii=False) + "\n", append=True)


def kind(error: Exception) -> str:
    """Kind of error for the log: text before the first colon and before the first ' – names, categories and cell
    values are in '…' (otherwise DuckDB names cell values, the AI its own names; an apostrophe as in O'Brien must not
    let anything through). Unexpected errors only with their type."""
    if not isinstance(error, ToolError):
        return type(error).__name__
    text = str(error).split(":")[0]
    return (text.split("'")[0] + "'…'" if "'" in text else text)[:100]
