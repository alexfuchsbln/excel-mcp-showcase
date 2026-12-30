"""Approved folders: reading only from approved folders, writing only into their Ausgabe/ – attacks are refused."""
import os
import stat
import threading
import time

import pytest

from excel_mcp import access
from excel_mcp.util import ToolError


@pytest.fixture
def root(tmp_path, monkeypatch):
    """Configuration in tmp_path/home, one approved folder tmp_path/daten with one source."""
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    data = tmp_path / "daten"
    data.mkdir()
    (data / "umsatz.xlsx").write_bytes(b"PK")
    (data / "notiz.txt").write_text("x")
    (tmp_path / "fremd.xlsx").write_bytes(b"PK")
    for hidden in ("Ausgabe/alt.xlsx", ".versteckt/x.xlsx", "~$umsatz.xlsx"):
        (data / hidden).parent.mkdir(exist_ok=True)
        (data / hidden).write_bytes(b"PK")
    access.add_root(data)
    return data


def test_source_inside_root(root):
    assert access.source(str(root / "umsatz.xlsx")) == (root / "umsatz.xlsx").resolve()


@pytest.mark.parametrize("make_path,message", [
    (lambda root: root.parent / "fremd.xlsx", "not approved"),
    (lambda root: root / ".." / "fremd.xlsx", "not approved"),
    (lambda root: "umsatz.xlsx", "absolute path"),
    (lambda root: root / "notiz.txt", "file type"),
    (lambda root: root / "fehlt.xlsx", "not found"),
    (lambda root: root, "not a file"),
    (lambda root: str(root / "a") + "\0.xlsx", "invalid path"),
    (lambda root: root / "Ausgabe" / "alt.xlsx", "excluded"),
    (lambda root: root / ".versteckt" / "x.xlsx", "excluded"),
    (lambda root: root / "~$umsatz.xlsx", "excluded"),
])
def test_source_attacks(root, make_path, message):
    with pytest.raises(ToolError, match=message):
        access.source(str(make_path(root)))


def test_symlink_out_of_root_is_refused(root):
    secret = root.parent / "geheim.csv"
    secret.write_text("a;b")
    (root / "link.csv").symlink_to(secret)
    with pytest.raises(ToolError, match="not approved"):
        access.source(str(root / "link.csv"))


def test_size_limit(root):
    big = root / "gross.csv"
    with big.open("wb") as f:
        f.truncate(access.MAX_BYTES + 1)
    with pytest.raises(ToolError, match="50 MB"):
        access.source(str(big))


def test_config_permissions(root):
    assert stat.S_IMODE(os.stat(access.HOME).st_mode) == 0o700
    assert stat.S_IMODE(os.stat(access.HOME / "config.json").st_mode) == 0o600


def test_no_roots_and_broken_config(tmp_path, monkeypatch):
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    with pytest.raises(ToolError, match="excel-mcp approve"):
        access.source(str(tmp_path / "x.xlsx"))
    access.HOME.mkdir()
    (access.HOME / "config.json").write_text("{kaputt")
    with pytest.raises(ToolError, match="broken"):
        access.roots()


@pytest.mark.parametrize("make_path,message", [
    (lambda tmp: tmp / "fehlt", "not a folder"),
    (lambda tmp: tmp / "datei.xlsx", "not a folder"),
    (lambda tmp: tmp.anchor, "too broad"),
    (lambda tmp: access.Path.home(), "too broad"),
])
def test_add_root_refuses(tmp_path, monkeypatch, make_path, message):
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    (tmp_path / "datei.xlsx").write_bytes(b"PK")
    with pytest.raises(ToolError, match=message):
        access.add_root(access.Path(make_path(tmp_path)))


def test_remove_root(root):
    access.remove_root(root)
    assert access.roots() == []
    with pytest.raises(ToolError, match="not approved"):
        access.remove_root(root)


def test_list_sources_shows_only_readable_files(root, tmp_path):
    """Ausgabe/, hidden files, Office lock files (~$) and links are left out – the fixture creates them."""
    (root / "Unterordner").mkdir()
    (root / "Unterordner" / "plan.csv").write_text("a;b")
    (root / "link.xlsx").symlink_to(tmp_path / "fremd.xlsx")
    files, truncated = access.list_sources()
    assert [f.relative_to(root).as_posix() for f in files] == ["Unterordner/plan.csv", "umsatz.xlsx"] and not truncated


def test_list_sources_pattern_and_limit(root, monkeypatch):
    for i in range(5):
        (root / f"monat_{i}.xlsx").write_bytes(b"PK")
    assert len(access.list_sources("MONAT_*")[0]) == 5  # case-insensitive
    monkeypatch.setattr(access, "MAX_LISTED", 3)
    files, truncated = access.list_sources()
    assert len(files) == 3 and truncated


def test_list_sources_needs_roots(tmp_path, monkeypatch):
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    with pytest.raises(ToolError, match="excel-mcp approve"):
        access.list_sources()


def own_report(path):
    """Small xlsx with the excel-mcp marker in the document properties."""
    import xlsxwriter
    wb = xlsxwriter.Workbook(path)
    wb.set_custom_property(access.MARKER, "report")
    wb.add_worksheet()
    wb.close()


def test_output_goes_to_ausgabe(root):
    out = access.output(str(root / "Ausgabe" / "report.xlsx"))
    assert out == (root / "Ausgabe" / "report.xlsx").resolve() and out.parent.is_dir()


@pytest.mark.parametrize("make_path,message", [
    (lambda root: root / "report.xlsx", "Ausgabe"),
    (lambda root: root / "umsatz.xlsx", "Ausgabe"),
    (lambda root: root.parent / "Ausgabe" / "report.xlsx", "Ausgabe"),
    (lambda root: root / "Ausgabe" / "unter" / "report.xlsx", "Ausgabe"),
    (lambda root: root / "Ausgabe" / "skript.sh", "file type"),
    (lambda root: "Ausgabe/report.xlsx", "absolute path"),
])
def test_output_attacks(root, make_path, message):
    with pytest.raises(ToolError, match=message):
        access.output(str(make_path(root)))


@pytest.mark.parametrize("foreign", ["report.xlsx", "report.yaml"])
def test_output_never_replaces_foreign_files(root, foreign):
    (root / "Ausgabe" / foreign).write_bytes(b"PK fremd")
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        access.output(str(root / "Ausgabe" / "report.xlsx"))


@pytest.mark.parametrize("marker", access.YAML_MARKERS)  # also the German marker written before 08.12.2026
def test_output_replaces_own_report(root, marker):
    own_report(root / "Ausgabe" / "report.xlsx")
    (root / "Ausgabe" / "report.yaml").write_text(marker + "\ntitle: alt\n")
    assert access.output(str(root / "Ausgabe" / "report.xlsx")).name == "report.xlsx"


def test_marker_must_be_the_whole_first_line(root):
    (root / "Ausgabe" / "report.yaml").write_text(access.YAML_MARKER + " and more\ntitle: x\n")
    assert not access.is_own(root / "Ausgabe" / "report.yaml")


def test_output_folder_as_symlink_is_refused(root, tmp_path):
    import shutil
    shutil.rmtree(root / "Ausgabe")
    (tmp_path / "woanders").mkdir()
    (root / "Ausgabe").symlink_to(tmp_path / "woanders")
    with pytest.raises(ToolError, match="Ausgabe"):
        access.output(str(root / "Ausgabe" / "report.xlsx"))


def test_output_file_as_symlink_is_refused(root, tmp_path):
    (root / "Ausgabe" / "report.xlsx").symlink_to(tmp_path / "fremd.xlsx")
    with pytest.raises(ToolError, match="not created by excel-mcp"):
        access.output(str(root / "Ausgabe" / "report.xlsx"))


def test_upper_case_suffix_is_recognised_as_own(root):
    own_report(root / "Ausgabe" / "UP.XLSX")
    assert access.output(str(root / "Ausgabe" / "UP.XLSX")).name == "UP.XLSX"


def test_output_folder_blocked_by_a_file(root):
    import shutil
    shutil.rmtree(root / "Ausgabe")
    (root / "Ausgabe").write_text("keine Ordner")
    with pytest.raises(ToolError, match="cannot create"):
        access.output(str(root / "Ausgabe" / "report.xlsx"))


def test_report_accepts_only_own_reports_with_description(root, tmp_path, monkeypatch):
    out = root / "Ausgabe"
    own_report(out / "report.xlsx")
    (out / "report.yaml").write_text(access.YAML_MARKER + "\ntitle: x\n")
    assert access.report(str(out / "report.xlsx")) == ((out / "report.xlsx").resolve(), (out / "report.yaml").resolve())
    (out / "link.xlsx").symlink_to(out / "report.xlsx")
    own_report(out / "ohne.xlsx")  # spec missing
    own_report(out / "fremd_yaml.xlsx")
    (out / "fremd_yaml.yaml").write_text("title: x\n")
    own_report(tmp_path / "draussen.xlsx")
    for path, message in [(out / "alt.xlsx", "not an excel-mcp report"),  # foreign
                          (out / "fehlt.xlsx", "not an excel-mcp report"),
                          (out / "link.xlsx", "not an excel-mcp report"),
                          (out / "ohne.xlsx", "'ohne.yaml' is missing"),
                          (out / "fremd_yaml.xlsx", "'fremd_yaml.yaml' is missing or was not created"),
                          (root / "umsatz.xlsx", "Ausgabe"),  # source
                          (tmp_path / "draussen.xlsx", "Ausgabe"),
                          (out / "report.pdf", "file type"),
                          ("/x\0y/Ausgabe/r.xlsx", "invalid"), (out / "a\0b.xlsx", "not an excel-mcp report")]:
        with pytest.raises(ToolError, match=message):
            access.report(str(path))
    monkeypatch.setattr(access, "MAX_BYTES", 10)
    with pytest.raises(ToolError, match="larger"):
        access.report(str(out / "report.xlsx"))


def test_output_folder_in_other_case_is_no_source(root):
    """macOS is case-insensitive: "ausgabe" is the same folder as "Ausgabe"."""
    with pytest.raises(ToolError, match="excluded"):
        access.source(str(root / "AUSGABE" / "alt.xlsx"))


def test_replaceable_refuses_folders_links_and_foreign_files(root):
    out = root / "Ausgabe"
    (out / "ordner.pdf").mkdir()
    (out / "link.pdf").symlink_to(root / "umsatz.xlsx")
    (out / "fremd.pdf").write_bytes(b"%PDF-1.7")
    for name in ("ordner.pdf", "link.pdf", "fremd.pdf"):
        with pytest.raises(ToolError, match="not created by excel-mcp"):
            access.replaceable(out / name)
    access.replaceable(out / "neu.pdf")  # free


def test_pdf_without_marker_is_foreign(root):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument.new()
    doc.new_page(100, 100)
    doc.save(root / "fremd.pdf")
    doc.close()
    (root / "kaputt.pdf").write_bytes(b"%PDF-1.7 kaputt")
    assert not access.is_own(root / "fremd.pdf") and not access.is_own(root / "kaputt.pdf")


def test_nested_roots_are_refused(root, tmp_path):
    """If /x and /x/A were approved, /x/A/Ausgabe would be a source via /x – hence no nested approved folders."""
    (root / "unter").mkdir()
    with pytest.raises(ToolError, match="nested"):
        access.add_root(root / "unter")  # inside an approved folder
    (tmp_path / "aussen" / "innen").mkdir(parents=True)
    access.add_root(tmp_path / "aussen" / "innen")
    with pytest.raises(ToolError, match="nested"):
        access.add_root(tmp_path / "aussen")  # encloses an approved folder


def test_is_own_reads_little(root, monkeypatch):
    """A foreign file in Ausgabe/ with a huge custom.xml was fully decompressed (1 MB → 3 GB)."""
    import zipfile
    with zipfile.ZipFile(root / "Ausgabe" / "gross.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("docProps/custom.xml", " " * 200_000 + f'name="{access.MARKER}"')
    assert not access.is_own(root / "Ausgabe" / "gross.xlsx")
    (root / "Ausgabe" / "lang.yaml").write_text(access.YAML_MARKER + "\n" + "x" * 1_000_000)
    monkeypatch.setattr("pathlib.Path.read_text", lambda *a, **k: pytest.fail("read the whole file"))
    assert access.is_own(root / "Ausgabe" / "lang.yaml")


def test_refusals_keep_file_names_out_of_the_log(root):
    """The AI chooses output names – they ended up in the audit log via the error message."""
    from excel_mcp import audit
    (root / "Ausgabe" / "Gehalt Chefin 987654.xlsx").write_bytes(b"PK")
    with pytest.raises(ToolError) as caught:
        access.output(str(root / "Ausgabe" / "Gehalt Chefin 987654.xlsx"))
    assert "987654" not in audit.kind(caught.value)


def test_report_checks_the_unpacked_size_before_it_is_read(root, monkeypatch):
    """Attack: a forged marker on a small xlsx that unpacks to gigabytes – refused before openpyxl reads it."""
    out = root / "Ausgabe"
    own_report(out / "report.xlsx")
    (out / "report.yaml").write_text(access.YAML_MARKER + "\ntitle: x\n")
    monkeypatch.setattr("excel_mcp.reader.MAX_UNPACKED", 100)
    with pytest.raises(ToolError, match="unpacked"):
        access.report(str(out / "report.xlsx"))


def test_unreadable_folders_are_reported(root):
    """They looked like empty ones: an analysis of "all files" was silently incomplete."""
    locked = root / "gesperrt"
    locked.mkdir()
    (locked / "plan.csv").write_text("a;b")
    locked.chmod(0)
    unreadable = []
    try:
        files, _ = access.list_sources("*", unreadable)
    finally:
        locked.chmod(0o700)
    assert [f.name for f in files] == ["umsatz.xlsx"] and unreadable == [locked]


def test_missing_root_is_reported(root):
    root.rename(root.with_name("umbenannt"))
    unreadable = []
    assert access.list_sources("*", unreadable) == ([], False) and unreadable == [root]


def test_another_case_is_the_same_folder(tmp_path, monkeypatch):
    """macOS: /volumes/data is /Volumes/Data – only as text it is another folder."""
    (tmp_path / "Data" / "sub").mkdir(parents=True)
    if not (tmp_path / "DATA").exists():
        pytest.skip("file system tells case apart")
    monkeypatch.setattr(access, "HOME", tmp_path / "Person" / ".config")
    monkeypatch.setattr(access.Path, "home", lambda: tmp_path / "Person")
    access.HOME.mkdir(parents=True)
    for folder in (tmp_path / "PERSON", tmp_path / "PERSON" / ".CONFIG", tmp_path.with_name(tmp_path.name.upper())):
        with pytest.raises(ToolError, match="too broad"):
            access.add_root(folder)
    access.add_root(tmp_path / "Data")
    with pytest.raises(ToolError, match="nested"):
        access.add_root(tmp_path / "DATA" / "sub")
    access.add_root(tmp_path / "DATA")  # now this is how paths in it are written
    (tmp_path / "Data" / "a.csv").write_text("a")
    assert len(access.roots()) == 1 and access.source(str(tmp_path / "DATA" / "a.csv"))
    access.remove_root(tmp_path / "Data")
    assert access.roots() == []


def test_broken_config_says_how_to_go_on(tmp_path, monkeypatch):
    """'excel-mcp approvals' ends with the same message."""
    monkeypatch.setattr(access, "HOME", tmp_path / "home")
    access.HOME.mkdir()
    (access.HOME / "config.json").write_text("{}")
    with pytest.raises(ToolError, match=r"repair or delete.*excel-mcp approve <folder>") as error:
        access.roots()
    assert "approvals" not in str(error.value)


def test_files_that_belong_together_are_swapped_together(tmp_path, monkeypatch):
    """Two builds of the same report at once: workbook and description must come from the same one."""
    targets, swap = (tmp_path / "a.yaml", tmp_path / "a.pdf"), os.replace
    monkeypatch.setattr(access, "replaceable", lambda _path: None)

    def slowly(*args):
        swap(*args)
        time.sleep(0.02)
    monkeypatch.setattr(access.os, "replace", slowly)
    both = threading.Barrier(2)

    def write(content: str) -> None:
        with access.replacing(*targets) as temporary:
            for tmp in temporary:
                tmp.write_text(content)
            both.wait()
    for _ in range(10):
        threads = [threading.Thread(target=write, args=(content,)) for content in "AB"]
        [t.start() for t in threads]
        [t.join() for t in threads]
        assert targets[0].read_text() == targets[1].read_text()
    assert sorted(p.name for p in tmp_path.iterdir() if p.name.startswith(".excel-mcp-")) == []


@pytest.mark.parametrize("suffix", [".xlsx", ".yaml", ".pdf"])
def test_no_permission_is_not_a_foreign_file(tmp_path, suffix):
    path = tmp_path / f"a{suffix}"
    path.write_text("x")
    path.chmod(0)
    with pytest.raises(PermissionError):
        access.replaceable(path)


@pytest.mark.parametrize("stop", [PermissionError, KeyboardInterrupt])
def test_a_stopped_swap_brings_back_the_old_file(tmp_path, monkeypatch, stop):
    """Also after Ctrl-C at the terminal, and still only readable for those who could read it before."""
    targets, swap = (tmp_path / "a.yaml", tmp_path / "b.yaml"), os.replace
    for target in targets:
        target.write_text(access.YAML_MARKER)
        target.chmod(0o600)

    def stopped(source, target):
        if target == targets[1]:
            raise stop
        swap(source, target)
    monkeypatch.setattr(access.os, "replace", stopped)
    with pytest.raises(stop), access.replacing(*targets) as temporary:
        for tmp in temporary:
            tmp.write_text("new")
    assert [(t.read_text(), stat.S_IMODE(t.stat().st_mode)) for t in targets] == [(access.YAML_MARKER, 0o600)] * 2
    assert sorted(tmp_path.iterdir()) == sorted(targets)
