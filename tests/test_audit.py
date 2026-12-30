"""Audit log: one JSON line per call, only time, tool, files, result; rotates at 1 MB."""
import json
import os
import stat
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from excel_mcp import access, audit


def test_record_and_rotate(tmp_path, monkeypatch):
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    audit.record("query", [Path("/daten/umsatz.xlsx")], ok=False, note="SQL rejected")
    log = access.HOME / "excel-mcp.log"
    entry = json.loads(log.read_text())
    assert set(entry) == {"time", "tool", "files", "ok", "note"}
    assert entry["files"] == ["/daten/umsatz.xlsx"] and entry["ok"] is False
    assert stat.S_IMODE(os.stat(log).st_mode) == 0o600

    monkeypatch.setattr(audit, "MAX_BYTES", 10)
    audit.record("query")
    assert (access.HOME / "excel-mcp.log.1").exists() and len(log.read_text().splitlines()) == 1


def test_kind_keeps_nothing_after_a_quote():
    """Names and categories are in '…' – an apostrophe inside (O'Brien) must not let any of it through."""
    from excel_mcp.util import ToolError
    for message in ["sheet name 'Peter's List' (data sheet of 'd') is already taken",
                    "categories 'O'Brien GmbH' and 'o'brien gmbh' are the same for Excel",
                    "category 'Salary 7.400' looks like a number: adjust in SQL"]:
        note = audit.kind(ToolError(message))
        assert "Brien" not in note and "List" not in note and "Salary" not in note and note.endswith("'…'")
    assert audit.kind(ToolError("SQL rejected: column x")) == "SQL rejected"
    assert audit.kind(ValueError("secret")) == "ValueError"


def test_files_are_logged_once(tmp_path, monkeypatch):
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    audit.record("beautify_workbook", [Path("/a.xlsx"), Path("/b.xlsx"), Path("/a.xlsx")])
    assert json.loads((access.HOME / "excel-mcp.log").read_text())["files"] == ["/a.xlsx", "/b.xlsx"]


def test_rotation_loses_nothing(monkeypatch):
    """Two calls saw the full log at the same moment: the second replaced the archive with a log of one line."""
    monkeypatch.setattr(audit, "MAX_BYTES", 5000)
    log, old = access.ensure_home() / "excel-mcp.log", access.HOME / "excel-mcp.log.1"
    for _ in range(30):
        old.unlink(missing_ok=True)
        log.write_text("x" * 6000 + "\n")
        with ThreadPoolExecutor(8) as pool:
            assert all(pool.map(lambda _: audit.record("query"), range(8)))
        assert old.read_text().startswith("x" * 6000)
        assert len((log.read_text() + old.read_text()).splitlines()) == 9


def test_log_that_cannot_be_written(monkeypatch, capsys):
    (access.ensure_home() / "excel-mcp.log").mkdir()
    assert audit.record("query") is False
    assert "log not written" in capsys.readouterr().err


def test_log_and_stderr_that_cannot_be_written(monkeypatch):
    (access.ensure_home() / "excel-mcp.log").mkdir()

    class Closed:
        def write(self, _):
            raise BrokenPipeError
    monkeypatch.setattr("sys.stderr", Closed())
    assert audit.record("query") is False


def test_file_name_that_is_no_utf8():
    """Possible on Linux: the whole line was missing, also for the other files of the call."""
    names = ["/daten/umsatz.xlsx", "/daten/alt\udce4.csv"]
    assert audit.record("open_sources", map(Path, names)) is True
    assert json.loads((access.HOME / "excel-mcp.log").read_text(encoding="utf-8"))["files"] == names
