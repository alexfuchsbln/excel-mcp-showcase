"""The AI's SQL: only one SELECT query, no files, no network, no extensions, the lock cannot be released,
limits on time, rows and answer size."""
import os

import pandas as pd
import pytest

from excel_mcp import catalog
from excel_mcp.catalog import Catalog
from excel_mcp.util import ToolError


@pytest.fixture
def cat():
    c = Catalog()
    c.add_table("umsatz", pd.DataFrame({"region": ["Nord", "Süd"], "betrag": [1.5, 2.5]}))
    return c


def test_query_returns_text_cells(cat):
    assert cat.query("SELECT region, betrag * 2 AS doppelt FROM umsatz ORDER BY region") == (
        ["region", "doppelt"], [("Nord", "3.0"), ("Süd", "5.0")], False)


def test_query_with_duplicate_column_names(cat):
    """The outer query bound every column named v to the first one – query reported ok with wrong values."""
    cat.add_table("a", pd.DataFrame({"k": [1, 2], "v": [1, 2]}))
    cat.add_table("b", pd.DataFrame({"k": [1, 2], "v": [10, 20]}))
    columns, rows, _ = cat.query("SELECT * FROM a JOIN b ON a.k = b.k ORDER BY a.k")
    assert columns == ["k", "v", "k", "v"] and rows == [("1", "1", "1", "10"), ("2", "2", "2", "20")]


@pytest.mark.parametrize("sql", [
    "SELECT * FROM read_csv('/etc/passwd')",
    "SELECT * FROM read_text('/etc/hosts')",
    "SELECT * FROM glob('/*')",
    "SELECT * FROM '/etc/passwd'",
    "SELECT * FROM 'https://example.com/daten.csv'",
    "SELECT * FROM read_text(':memory:')",  # DuckDB 2.0 allows this path when the lock comes via connect(config=)
    "COPY (SELECT 'leak') TO ':memory:' (FORMAT csv)",
    "COPY umsatz TO '/tmp/excel-mcp-angriff.csv'",
    "INSTALL httpfs",
    "LOAD httpfs",
    "ATTACH '/tmp/excel-mcp-angriff.db' AS fremd",
    "SET enable_external_access = true",
    "SET lock_configuration = false",
    "SET search_path = 'system'",
    "DETACH memory",
    "PRAGMA memory_limit = '100GB'",
    "CREATE SECRET s (TYPE s3, KEY_ID 'a', SECRET 'b')",
    "DROP TABLE umsatz",
    "SELECT 1; DROP TABLE umsatz",
])
def test_attacks_are_refused(cat, sql, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    with pytest.raises(ToolError, match="SQL rejected"):
        cat.query(sql)
    assert os.listdir(tmp_path) == []  # nothing created in the working folder
    assert cat.query("SELECT count(*) FROM umsatz")[1] == [("2",)]  # catalog intact


def test_lock_settings(cat):
    rows = cat.fetch("SELECT current_setting('allowed_paths'), current_setting('enable_external_access'), "
                     "current_setting('temp_directory'), current_setting('lock_configuration'), "
                     "current_setting('memory_limit')")
    assert rows == [([], False, "", True, "1.8 GiB")]  # 2GB in DuckDB's notation


def test_python_variables_are_unreachable(cat):
    geheim = pd.DataFrame({"x": [1]})  # noqa: F841 – DuckDB would otherwise find local DataFrames by name
    with pytest.raises(ToolError, match="SQL rejected"):
        cat.fetch("SELECT * FROM geheim")


def test_row_limit(cat):
    _, rows, truncated = cat.query("SELECT * FROM range(1000)")
    assert len(rows) == catalog.MAX_ROWS == 50 and truncated


def test_cell_limit(cat):
    _, rows, _ = cat.query("SELECT repeat('x', 20000000) AS lang, string_agg(region, ',') AS alle FROM umsatz")
    assert len(rows[0][0]) == catalog.MAX_CELL == 500 and rows[0][1] == "Nord,Süd"


def test_timeout(cat, monkeypatch):
    monkeypatch.setattr(catalog, "TIMEOUT", 0.5)
    with pytest.raises(ToolError, match="cancelled"):
        cat.query("SELECT sum(a.range * b.range) FROM range(100000000) a, range(1000) b")
    assert cat.query("SELECT 1")[1] == [("1",)]  # still usable afterwards


@pytest.mark.parametrize("name", ["1abc", "a b", 'x"; DROP TABLE umsatz; --', ""])
def test_table_names_are_checked(cat, name):
    with pytest.raises(ToolError, match="table name"):
        cat.add_table(name, pd.DataFrame({"a": [1]}))


def test_add_table_over_view_is_a_tool_error(cat):
    cat.define("sicht", "SELECT 1 AS x")
    with pytest.raises(ToolError, match="Table"):
        cat.add_table("sicht", pd.DataFrame({"a": [1]}))


@pytest.mark.parametrize("text,expected", [
    ("Umsatz netto", "umsatz_netto"), ("Mär", "maer"), ("Größe (cm)", "groesse_cm"), ("2026", "_2026"),
    ("order", "order_"), ("€", "spalte"), ("Betrag EUR", "betrag_eur"),
])
def test_sql_name(cat, text, expected):
    assert cat.sql_name(text) == expected


def test_unique_table_names(cat):
    assert cat.free_name("umsatz") == "umsatz_2"
    assert cat.free_name("neu") == "neu"


def test_add_table_returns_original_headers(cat):
    columns = cat.add_table("plan", pd.DataFrame([[1, 2, 3]], columns=["Region", "region", "Plan 2026"]))
    assert columns == {"region": "Region", "region_2": "region", "plan_2026": "Plan 2026"}
    assert cat.fetch("SELECT plan_2026 FROM plan") == [(3,)]


def test_define_and_describe_without_row_limit(cat):
    wide = pd.DataFrame([list(range(80))], columns=[f"s{i}" for i in range(80)])
    cat.add_table("breit", wide)
    assert len(cat.define("alles", "SELECT * FROM breit")) == 80
    assert len(cat.describe("breit")) == 80
    info = {c["column"]: c for c in cat.describe("umsatz")}
    assert info["betrag"]["min"] == "1.5" and info["betrag"]["max"] == "2.5" and info["region"]["null_pct"] == 0.0


@pytest.mark.parametrize("sql", ["SELECT 1; SELECT 2", "CREATE TABLE x AS SELECT 1", "DROP TABLE umsatz"])
def test_define_needs_one_select(cat, sql):
    with pytest.raises(ToolError, match="SELECT"):
        cat.define("v", sql)
    with pytest.raises(ToolError, match="table name"):
        cat.define("x; DROP", "SELECT 1")


def test_settings_reveal_no_home_path(cat):
    """duckdb_settings() showed secret_directory with the user name."""
    _, rows, _ = cat.query("SELECT name, value FROM duckdb_settings()")
    assert not [r for r in rows if os.path.expanduser("~") in (r[1] or "")]


def test_describe_cuts_long_values(cat):
    cat.add_table("t", pd.DataFrame({"text": ["x" * 5000, "y"]}))
    described = cat.describe("t")[0]
    assert len(described["min"]) <= catalog.MAX_CELL and len(described["max"]) <= catalog.MAX_CELL
