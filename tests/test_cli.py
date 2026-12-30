"""Only a human in the terminal who types "yes" changes approved folders."""
import errno
import fnmatch
import json
import os
import subprocess
import sys
import threading
from pathlib import Path

import pytest

from excel_mcp import access, cli


@pytest.fixture
def folder(tmp_path, monkeypatch):
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    (tmp_path / "daten").mkdir()
    return tmp_path / "daten"


def terminal(monkeypatch, answer: str | None):
    """answer=None: no terminal (e.g. a tool of the AI); otherwise the typed answer."""
    monkeypatch.setattr(sys.stdin, "isatty", lambda: answer is not None)
    monkeypatch.setattr("builtins.input", lambda _prompt: answer)


def test_grant_needs_terminal(folder, monkeypatch, capsys):
    terminal(monkeypatch, None)
    assert cli.main(["approve", str(folder)]) == 1
    assert access.roots() == [] and "terminal" in capsys.readouterr().err


def test_grant_needs_yes(folder, monkeypatch):
    terminal(monkeypatch, "y")
    assert cli.main(["approve", str(folder)]) == 1
    assert access.roots() == []


@pytest.mark.parametrize("stop", [EOFError, KeyboardInterrupt])
def test_aborted_input_is_no(folder, monkeypatch, stop):
    """Ctrl-D or Ctrl-C at the prompt: no approval and no traceback."""
    monkeypatch.setattr(sys.stdin, "isatty", lambda: True)
    monkeypatch.setattr("builtins.input", lambda _prompt: (_ for _ in ()).throw(stop))
    assert cli.main(["approve", str(folder)]) == 1
    assert access.roots() == []


def test_grant_list_revoke(folder, monkeypatch, capsys):
    terminal(monkeypatch, "yes")
    assert cli.main(["approve", str(folder)]) == 0
    assert cli.main(["approvals"]) == 0
    assert str(folder.resolve()) in capsys.readouterr().out
    assert cli.main(["revoke", str(folder)]) == 0
    assert access.roots() == []
    log = [json.loads(line) for line in (access.HOME / "excel-mcp.log").read_text().splitlines()]
    assert [entry["tool"] for entry in log] == ["approve", "revoke"]


def test_another_spelling_replaces_the_approval(folder, monkeypatch, capsys):
    if not folder.with_name("DATEN").exists():
        pytest.skip("file system tells case apart")
    terminal(monkeypatch, "yes")
    assert cli.main(["approve", str(folder)]) == 0 and "\nreplaces" not in capsys.readouterr().out
    assert cli.main(["approve", str(folder.with_name("DATEN"))]) == 0
    assert f"\nreplaces {folder.resolve()}: paths written like that are no longer approved" in capsys.readouterr().out


def test_errors_are_reported(folder, monkeypatch, capsys):
    terminal(monkeypatch, "yes")
    assert cli.main(["approve", str(folder / "fehlt")]) == 1
    assert "not a folder" in capsys.readouterr().err


def test_build_rebuilds_without_ai(tmp_path, capsys):
    """excel-mcp build <name>.yaml rebuilds the report from its spec – same values, without AI."""
    from openpyxl import load_workbook

    from excel_mcp import report, spec

    from .samples import build_samples
    from .test_report import SPEC
    data = tmp_path / "daten"
    data.mkdir()
    samples = build_samples(data)
    access.add_root(data)
    text = SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"])
    target = access.output(str(data / "Ausgabe" / "plan_ist.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    old = target.with_suffix(".yaml").read_text().replace(access.YAML_MARKER, access.YAML_MARKERS[1])
    target.with_suffix(".yaml").write_text(old)  # written before 08.12.2026: German marker

    def cells():  # without the date of the build: around midnight it differs
        return [c.value for row in load_workbook(target)["Übersicht"].iter_rows() for c in row if not str(c.value).startswith("Stand ")]
    before = cells()

    assert cli.main(["build", str(target.with_suffix(".yaml"))]) == 0
    assert before == cells() and "plan_ist.xlsx" in capsys.readouterr().out
    rebuilt = target.with_suffix(".yaml").read_text()
    assert rebuilt.count(access.YAML_MARKER) == 1 and access.YAML_MARKERS[1] not in rebuilt  # one, current marker


def test_build_prints_the_notes(tmp_path, capsys):
    """The same notes as build_report, one line each – text from a source file cannot steer the terminal."""
    from excel_mcp import report, spec
    data = tmp_path / "daten"
    data.mkdir()
    access.add_root(data)
    (data / "a.csv").write_text("Kunde;Umsatz\nNord AG;10\nSüd AG;#DIV/0!\nSumme \x1b[2JConsulting\x9b GmbH;5\n", encoding="utf-8")
    text = f"title: x\nsources: {{s: {{path: {data / 'a.csv'}}}}}\ndatasets: {{d: {{sql: SELECT * FROM s}}}}\n"
    target = access.output(str(data / "Ausgabe" / "x.xlsx"))
    expected = report.build(spec.parse_spec(text), target, text)["notes"]
    target.with_suffix(".pdf").write_bytes(b"old")

    assert cli.main(["build", str(target.with_suffix(".yaml"))]) == 0
    _result, *notes = capsys.readouterr().out.splitlines()
    assert len(notes) == len(expected) + 1 and all(n.startswith("Note: ") and n.isprintable() for n in notes)
    assert any("Consulting" in n for n in notes) and any("1 error cells" in n for n in notes)
    assert "x.pdf still shows the old state" in notes[-1]


def test_build_refuses_foreign_spec(tmp_path, capsys):
    """A spec without marker (not created by excel-mcp) is not replaced – and the failure is logged."""
    from .samples import build_samples
    from .test_report import SPEC
    (tmp_path / "daten" / "Ausgabe").mkdir(parents=True)
    samples = build_samples(tmp_path / "daten")
    access.add_root(tmp_path / "daten")
    foreign = tmp_path / "daten" / "Ausgabe" / "fremd.yaml"
    foreign.write_text(SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"]))
    assert cli.main(["build", str(foreign)]) == 1
    assert "not created by excel-mcp" in capsys.readouterr().err
    log = [json.loads(line) for line in (access.HOME / "excel-mcp.log").read_text().splitlines()]
    assert log[-1]["tool"] == "build" and not log[-1]["ok"]


# ------------------------------------------------------------------ .claude/settings.json
SETTINGS = json.loads((Path(__file__).parent.parent / ".claude" / "settings.json").read_text(encoding="utf-8"))["permissions"]


def denied(command: str) -> bool:
    """Would Claude Code refuse the shell command? * stands for any text, as in its Bash rules."""
    rules = [r.removeprefix("Bash(").removesuffix(")") for r in SETTINGS["deny"] if r.startswith("Bash(")]
    return any(fnmatch.fnmatchcase(command, rule) for rule in rules)


@pytest.mark.parametrize("command", [
    "excel-mcp approve ~/x", ".venv/bin/excel-mcp revoke ~/x", "python -m excel_mcp.cli approve ~/x",
    "script -q /dev/null excel-mcp approve ~/x",  # faked terminal
    "python -c 'from excel_mcp.access import add_root; add_root(p)'", "python -c 'from excel_mcp import access; access.remove_root(p)'",
    "python -c 'from excel_mcp import access; access._save([p])'",
    "cat ~/.config/excel-mcp/config.json", "cd ~/.config && rm excel-mcp/config.json",
])
def test_claude_code_must_not_change_approvals(command):
    assert denied(command)


@pytest.mark.parametrize("command", ["excel-mcp approvals", "excel-mcp build x.yaml", "pytest -q", "grep -rn on_save src"])
def test_everyday_commands_stay_possible(command):
    assert not denied(command)


def test_config_folder_and_bypass_mode_are_closed():
    assert {"Read(~/.config/excel-mcp/**)", "Edit(~/.config/excel-mcp/**)"} <= set(SETTINGS["deny"])
    assert SETTINGS["disableBypassPermissionsMode"] == "disable"
    assert "allow" not in SETTINGS


@pytest.fixture
def described(folder):
    """An approved folder with a report; returns its description."""
    from excel_mcp import report, spec
    access.add_root(folder)
    (folder / "a.csv").write_text("Kunde;Umsatz\nNord;10\n", encoding="utf-8")
    text = f"title: x\nsources: {{s: {{path: {folder / 'a.csv'}}}}}\ndatasets: {{d: {{sql: SELECT * FROM s}}}}\n"
    target = access.output(str(folder / "Ausgabe" / "x.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    return target.with_suffix(".yaml")


def test_errors_cannot_steer_the_terminal(described, folder, capsys):
    (folder / "a.csv").write_text("Kunde;Umsatz\n\x1b[31mNord;1\n\x1b[31mNORD;2\n", encoding="utf-8")
    described.write_text(described.read_text() + """sheets:
  - {name: B, rows: [[{table: {by: kunde, values: [{label: U, data: d, column: umsatz}]}}]]}
""")
    assert cli.main(["build", str(described)]) == 1
    err = capsys.readouterr().err
    assert "[31mNORD" in err and err.replace("\n", "").isprintable()


@pytest.mark.parametrize("full", [True, False])
def test_a_full_or_locked_disk_is_not_the_fault_of_the_input(described, monkeypatch, capsys, full):
    """Over MCP it was "internal error – simplify the input", at the terminal a traceback and no line in the log."""
    from excel_mcp import server

    def no_space(*_args, **_kwargs):
        raise OSError(errno.ENOSPC, "No space left on device")
    before = described.with_suffix(".xlsx").read_bytes()
    if full:
        monkeypatch.setattr("xlsxwriter.workbook.ZipFile", no_space)
    else:
        described.parent.chmod(0o500)
    try:
        with pytest.raises(server.ToolError, match="not caused by the input.*free disk space") as error:
            server.build_report(spec=described.read_text(), output=str(described.with_suffix(".xlsx")))
        assert cli.main(["build", str(described)]) == 1
    finally:
        described.parent.chmod(0o700)
    reason = "No space left on device" if full else "Permission denied"
    assert reason in str(error.value) and reason in capsys.readouterr().err
    log = [json.loads(line) for line in (access.HOME / "excel-mcp.log").read_text().splitlines()]
    assert [(e["tool"], e["ok"], e["note"]) for e in log[-2:]] == [
        (tool, False, "OSError" if full else "PermissionError") for tool in ("build_report", "build")]
    assert described.with_suffix(".xlsx").read_bytes() == before


def test_without_a_description_the_old_report_stays(described, monkeypatch, capsys):
    """Otherwise the next build would silently bring back the old one."""
    before, write = described.with_suffix(".xlsx").read_bytes(), Path.write_text

    def no_space(path, *args, **kwargs):
        if path.suffix == ".yaml":
            raise OSError(errno.ENOSPC, "No space left on device")
        return write(path, *args, **kwargs)
    monkeypatch.setattr(Path, "write_text", no_space)
    assert cli.main(["build", str(described)]) == 1
    assert described.with_suffix(".xlsx").read_bytes() == before
    assert not [p for p in described.parent.iterdir() if p.name.startswith(".excel-mcp-")]


@pytest.mark.parametrize("suffix", [".yaml", ".xlsx"])
@pytest.mark.parametrize("first", [True, False])
def test_a_failed_swap_changes_nothing(described, folder, monkeypatch, suffix, first):
    """E.g. one of the two files is locked in the Finder; first: neither exists yet."""
    swap = access.os.replace

    def locked(source, target):
        if str(target).endswith(suffix):
            raise PermissionError(errno.EPERM, "Operation not permitted", str(source), None, str(target))
        swap(source, target)
    monkeypatch.setattr(access.os, "replace", locked)
    if first:
        described = described.rename(folder / "neu.yaml")
        described.with_name("Ausgabe").joinpath("x.xlsx").unlink()

    def files():
        return {p.name: p.read_bytes() for p in (folder / "Ausgabe").iterdir()}
    before = files()
    (folder / "a.csv").write_text("Kunde;Umsatz\nNord;20\n", encoding="utf-8")
    from excel_mcp import server
    with pytest.raises(server.ToolError, match=rf"Ausgabe/x{suffix} \(Operation not permitted\)"):
        server.build_report(spec=described.read_text(), output=str(folder / "Ausgabe" / "x.xlsx"))
    assert files() == before and len(before) == (0 if first else 2)


def test_a_long_name_is_the_fault_of_the_input(described):
    from excel_mcp import server
    with pytest.raises(server.ToolError, match="name too long – choose a shorter one"):
        server.build_report(spec=described.read_text(), output=str(described.with_name("x" * 300 + ".xlsx")))


@pytest.mark.parametrize("suffix", [".xlsx", ".ods", ".xls", ".csv"])
def test_a_source_that_cannot_be_read_is_not_damaged(folder, suffix):
    from excel_mcp import server
    access.add_root(folder)
    path = folder / f"a{suffix}"
    path.write_bytes(b"PK")
    path.chmod(0)
    with pytest.raises(server.ToolError, match="Permission denied.*not caused by the input") as error:
        server.open_sources(paths=[str(path)])
    assert path.name in str(error.value)


@pytest.mark.parametrize("suffix", [".xlsx", ".xls"])
def test_no_space_for_the_copy_is_not_damage(folder, monkeypatch, suffix):
    from excel_mcp import server

    from .conftest import workbook
    access.add_root(folder)
    path = folder / f"a{suffix}"
    if suffix == ".xls":
        path.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1"))
    else:
        workbook(["K"], ["A"]).save(path)

    def no_space(*_args):
        raise OSError(errno.ENOSPC, "No space left on device")
    monkeypatch.setattr("excel_mcp.extent._copy_xlsx", no_space)
    monkeypatch.setattr("excel_mcp.extent.shutil.copyfile", no_space)
    with pytest.raises(server.ToolError, match="No space left on device.*not caused by the input"):
        server.open_sources(paths=[str(path)])


def test_serve_opens_no_port(monkeypatch, capsys):
    from excel_mcp import server
    started = []
    monkeypatch.setattr(server.mcp, "run", lambda *args, **kwargs: started.append((args, kwargs)))
    monkeypatch.setattr(server, "clean_up_when_ended", lambda: None)
    assert cli.main(["serve"]) == 0 and started == [(("stdio",), {})] and capsys.readouterr().out == ""


def test_serve_speaks_only_mcp_on_stdout(tmp_path):
    """Anything else printed there would break the protocol."""
    hello = {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
        "protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "test", "version": "1"}}}
    server = subprocess.Popen([sys.executable, "-m", "excel_mcp.cli", "serve"], text=True, stdin=subprocess.PIPE,
                              stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, env={**os.environ, "HOME": str(tmp_path)})
    stop = threading.Timer(30, server.kill)
    stop.start()
    try:
        server.stdin.write(json.dumps(hello) + "\n")
        server.stdin.flush()
        answer = json.loads(server.stdout.readline())
        assert answer["id"] == 1 and answer["result"]["serverInfo"]["name"] == "excel-mcp"
        assert server.communicate()[0] == "" and server.returncode == 0  # ends with its client
    finally:
        stop.cancel()
        server.kill()
