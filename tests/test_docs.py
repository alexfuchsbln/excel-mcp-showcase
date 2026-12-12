"""Handbook, video page and README: fully translated, figures as measured, links and rights notice everywhere."""
import asyncio
import json
import re
from pathlib import Path

import pytest

from excel_mcp.server import mcp

ROOT = Path(__file__).parent.parent
PAGES = ["docs/handbook.html", "docs/watch.html"]
GITHUB = "https://github.com/alexfuchsbln/excel-mcp-showcase"


def read(name: str) -> str:
    return (ROOT / name).read_text(encoding="utf-8")


@pytest.fixture(scope="module")
def handbook() -> str:
    return read("docs/handbook.html")


@pytest.mark.parametrize("name", PAGES)
def test_every_text_has_english(name):
    page = read(name)
    keys = set(re.findall(r'data-i18n(?:-aria)?="([^"]+)"', page))
    found = re.search(r'<script type="application/json" id="i18n-en">(.*?)</script>', page, re.S)
    assert found, "dictionary i18n-en missing"
    en = json.loads(found.group(1))
    assert sorted(keys - en.keys()) == [], "texts without English"
    assert sorted(en.keys() - keys) == [], "unused English texts"


def test_video_in_both_languages():
    video = re.search(r"<video[^>]*>", read("docs/watch.html")).group(0)
    paths = dict(re.findall(r'([\w-]*(?:src|poster))="([^"]+)"', video))
    assert set(paths) == {"src", "poster", "data-en-src", "data-en-poster"}
    assert len(set(paths.values())) == 4 and all((ROOT / "docs" / p).exists() for p in paths.values())


@pytest.mark.parametrize("name", [*PAGES, "README.md", "LICENSE"])
def test_rights_notice(name):
    assert "© 2026 Alexander Fuchs · Alle Rechte vorbehalten" in read(name)


def test_handbook_lists_every_tool(handbook):
    section = handbook[handbook.index('<section id="tools">'):handbook.index("</section>", handbook.index('<section id="tools">'))]
    listed = set(re.findall(r"<tr><td><code>(\w+)</code>", section))
    assert listed == {t.name for t in asyncio.run(mcp.list_tools())}, "tool table in the handbook outdated"


def test_measurement_matches_measurement_json(handbook):
    """Section "Messung": every task with passes and rule violations as in evals/measurement.json, plus series and total."""
    m = json.loads(read("evals/measurement.json"))
    start = handbook.index('<section id="messung">')
    section = handbook[start:handbook.index("</section>", start)]
    rows = re.findall(r'<tr data-task="([\w-]+)">.*?<td>(\d+)/(\d+)</td><td>(\d+)</td>', section)
    assert {r[0]: tuple(map(int, r[1:])) for r in rows} == {
        t["id"]: (t["ok"], t["runs"], t["rule_violations"]) for t in m["tasks"]}
    assert m["series"] in section and f"{m['ok']}/{m['runs']}" in section


def test_readme_matches_measurement_json():
    m, readme = json.loads(read("evals/measurement.json")), read("README.md")
    english = [t for t in m["tasks"] if t["id"] in ("us-query", "us-report", "uk-restyle", "instruction-in-cell")]
    security = m["security"]
    for row in [f"Eval runs ({len(m['tasks'])} tasks × 10) | **{m['ok']}/{m['runs']}** |",
                f"({len(english)} tasks) | {sum(t['ok'] for t in english)}/{sum(t['runs'] for t in english)} |",
                f"({security['runs'] // 10} tasks) | {security['ok']}/{security['runs']} |",
                f"(a boundary of the server fails) | {m['rule_violations']} |", f"Claude Code {m['claude_code']}."]:
        assert row in readme, row


def test_links_and_files():
    """Every page leads back to GitHub; what README and pages link to in this repository exists."""
    for name in PAGES:
        page = read(name)
        assert f'href="{GITHUB}"' in page, name
        for link in re.findall(r'(?:href|src|poster)="(?!https?:|#)([^"#?]+)', page):
            assert (ROOT / "docs" / link).exists(), f"{name}: {link}"
    readme = read("README.md")
    for page in re.findall(r"github\.io/excel-mcp-showcase/([\w.]+)", readme):
        assert f"docs/{page}" in PAGES
    for path in re.findall(r"\]\((?!https?:)([^)]+)\)", readme):
        assert (ROOT / path).exists(), path
