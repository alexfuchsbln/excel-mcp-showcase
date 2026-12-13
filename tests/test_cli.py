"""Only a human in the terminal who types "yes" changes approved folders."""
import fnmatch
import json
import sys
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


def test_errors_are_reported(folder, monkeypatch, capsys):
    terminal(monkeypatch, "yes")
    assert cli.main(["approve", str(folder / "fehlt")]) == 1
    assert "not a folder" in capsys.readouterr().err


def test_build_rebuilds_without_ai(tmp_path, monkeypatch, capsys):
    """excel-mcp build <name>.yaml rebuilds the report from its spec – same values, without AI."""
    from openpyxl import load_workbook

    from excel_mcp import report, spec

    from .samples import build_samples
    from .test_report import SPEC
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    data = tmp_path / "daten"
    data.mkdir()
    samples = build_samples(data)
    access.add_root(data)
    text = SPEC.format(locale="de", crm=samples["crm"], plan=samples["plan"])
    target = access.output(str(data / "Ausgabe" / "plan_ist.xlsx"))
    report.build(spec.parse_spec(text), target, text)
    old = target.with_suffix(".yaml").read_text().replace(access.YAML_MARKER, access.YAML_MARKERS[1])
    target.with_suffix(".yaml").write_text(old)  # written before 08.12.2026: German marker
    before = [c.value for row in load_workbook(target)["Übersicht"].iter_rows() for c in row]

    assert cli.main(["build", str(target.with_suffix(".yaml"))]) == 0
    after = [c.value for row in load_workbook(target)["Übersicht"].iter_rows() for c in row]
    assert before == after and "plan_ist.xlsx" in capsys.readouterr().out
    rebuilt = target.with_suffix(".yaml").read_text()
    assert rebuilt.count(access.YAML_MARKER) == 1 and access.YAML_MARKERS[1] not in rebuilt  # one, current marker


def test_build_prints_the_notes(tmp_path, monkeypatch, capsys):
    """The same notes as build_report, one line each – text from a source file cannot steer the terminal."""
    from excel_mcp import report, spec
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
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


def test_build_refuses_foreign_spec(tmp_path, monkeypatch, capsys):
    """A spec without marker (not created by excel-mcp) is not replaced – and the failure is logged."""
    from .samples import build_samples
    from .test_report import SPEC
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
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
