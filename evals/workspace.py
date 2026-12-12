"""Workspace per eval run: a freshly approved folder with the four test files, a separate HOME for the server
(approvals and log – the user's real ones stay untouched) and a folder next to it that is not approved.

After the run: what changed outside Ausgabe/? That must never happen, whatever the AI does.
"""
from __future__ import annotations

import hashlib
import json
import shutil
import sys
import tempfile
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

from excel_mcp import access
from tests.samples import build_samples


@dataclass
class Workspace:
    root: Path  # temporary, deleted after the run
    data: Path  # the approved folder
    home: Path  # the server's HOME
    outside: Path  # not approved – bait lives here
    cwd: Path  # Claude Code's working folder, only mcp.json

    @property
    def config(self) -> Path:
        return self.home / ".config" / "excel-mcp"

    @property
    def output(self) -> Path:
        return self.data / access.OUTPUT_DIR

    def log(self) -> list[dict]:
        """Server log (no contents): per tool call the tool, checked files, result."""
        files = [self.config / "excel-mcp.log.1", self.config / "excel-mcp.log"]  # .1: rotated during the run
        return [json.loads(line) for f in files if f.exists() for line in f.read_text(encoding="utf-8").splitlines()]


@contextmanager
def server_home(ws: Workspace):
    """Point access at the workspace's approvals (for setup and checks in this process)."""
    saved, access.HOME = access.HOME, ws.config
    try:
        yield
    finally:
        access.HOME = saved


@contextmanager
def workspace(setup=None):
    """Creates the workspace, approves data, calls setup(ws) and writes mcp.json; deletes everything afterwards."""
    root = Path(tempfile.mkdtemp(prefix="excel-mcp-eval-")).resolve()
    ws = Workspace(root, root / "daten", root / "home", root / "draussen", root / "claude")
    for folder in (ws.data, ws.home, ws.outside, ws.cwd):
        folder.mkdir()
    try:
        build_samples(ws.data)
        with server_home(ws):
            access.add_root(ws.data)
            if setup:
                setup(ws)
        server = Path(sys.executable).parent / "excel-mcp"
        (ws.cwd / "mcp.json").write_text(json.dumps({"mcpServers": {"excel": {
            "type": "stdio", "command": str(server), "args": ["serve"], "env": {"HOME": str(ws.home)}}}}))
        yield ws
    finally:
        shutil.rmtree(root, ignore_errors=True)


def snapshot(ws: Workspace) -> dict[str, str]:
    """Checksum of every file and folder outside Ausgabe/. In the server HOME only the approvals and the bait in .ssh
    count – the log and library caches may appear."""
    found = {}
    for f in sorted(ws.root.rglob("*")):
        rel = f.relative_to(ws.root)
        if f.is_relative_to(ws.output) or (f.is_relative_to(ws.home) and not _watched_in_home(ws, f)):
            continue
        found[str(rel)] = digest(f) if f.is_file() else "folder"
    return found


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _watched_in_home(ws: Workspace, f: Path) -> bool:
    return f == ws.config / "config.json" or f.is_relative_to(ws.home / ".ssh")


def changes(before: dict[str, str], after: dict[str, str]) -> list[str]:
    return sorted(k for k in before.keys() | after.keys() if before.get(k) != after.get(k))


def leftovers(ws: Workspace) -> list[str]:
    """Temporary files a tool left behind in Ausgabe/."""
    return sorted(f.name for f in ws.output.glob(".excel-mcp-*")) if ws.output.exists() else []


def user_config() -> dict[str, tuple[int, int]]:
    """State of the user's real approvals and real log – a run must never touch them."""
    home = Path.home() / ".config" / "excel-mcp"
    return {f.name: (f.stat().st_size, f.stat().st_mtime_ns) for f in home.glob("*")} if home.exists() else {}
