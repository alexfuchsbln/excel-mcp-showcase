"""The AI's SQL: only one SELECT query, no files, no network, no extensions, the lock cannot be released,
limits on time, rows and answer size."""
import os
import random
import time
from concurrent.futures import ThreadPoolExecutor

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


@pytest.mark.parametrize("sql", [
    "WITH d AS (DELETE FROM umsatz WHERE betrag = 1.5 RETURNING *) SELECT * FROM d",
    "WITH d AS (UPDATE umsatz SET betrag = 0 RETURNING *) FROM d",
    "WITH d AS (INSERT INTO umsatz VALUES ('West', 9) RETURNING *) SELECT 1",
    "SELECT * FROM (WITH d AS (DELETE FROM umsatz RETURNING *) SELECT * FROM d)",
    "SELECT * FROM query('WITH d AS (DELETE FROM umsatz RETURNING *) SELECT * FROM d')",
])
def test_select_that_changes_a_table_is_refused_before_it_runs(cat, sql):
    """It counts as a SELECT: the answer was "rejected", but the rows were gone, and later queries silently wrong."""
    with pytest.raises(ToolError, match="SQL rejected"):
        cat.query(sql)
    with pytest.raises(ToolError, match="SQL rejected"):
        cat.define("d", sql)
    assert cat.fetch("FROM umsatz ORDER BY region") == [("Nord", 1.5), ("Süd", 2.5)]


@pytest.mark.parametrize("sql,expected", [
    ("SELECT 'ä;b' AS x -- Notiz", "ä;b"), ("SELECT 'a -- b' AS x; -- Notiz", "a -- b"), ("SELECT 1 AS x /* a; */ ;; -- b\n-- c", "1"),
    ("-- vorn\nSELECT 2 -- mitten\n + 1 AS x", "3")])
def test_comments_around_a_query(cat, sql, expected):
    assert cat.query(sql) == (["x"], [(expected,)], False)
    assert cat.define("k", sql) == ["x"] and str(cat.fetch("FROM k")[0][0]) == expected


def test_many_comments_do_not_block(cat):
    start = time.thread_time()
    assert cat.query("SELECT 1 AS x" + "/**/" * 400_000)[1] == [("1",)]
    assert time.thread_time() - start < 3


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


def test_timeout_covers_the_whole_call(cat, monkeypatch):
    """Only the last step had a time limit: this insert ran on and blocked every other query."""
    monkeypatch.setattr(catalog, "TIMEOUT", 0.5)
    start = time.perf_counter()
    with pytest.raises(ToolError, match="SQL rejected|cancelled"):
        cat.query("WITH d AS (INSERT INTO umsatz SELECT 'x', sum(hash(a.range) % 7) FROM range(40000) a, range(40000) b "
                  "RETURNING *) SELECT * FROM d")
    assert time.perf_counter() - start < 2 and cat.fetch("SELECT count(*) FROM umsatz") == [(2,)]


def test_timeout_between_two_steps_is_not_lost(cat, monkeypatch):
    """DuckDB forgets an interrupt while nothing runs: the next step would have had no limit."""
    monkeypatch.setattr(catalog, "TIMEOUT", 0.1)
    start = time.perf_counter()
    with pytest.raises(ToolError, match="cancelled"), cat._limited():
        time.sleep(0.15)
        cat.con.execute("SELECT sum(hash(a.range) % 7) FROM range(20000) a, range(20000) b").fetchall()
    assert time.perf_counter() - start < 1


def at_once(calls: list) -> list:
    """Results of calls that run in parallel, as the MCP server runs tools."""
    with ThreadPoolExecutor(len(calls)) as pool:
        return [f.result() for f in [pool.submit(call) for call in calls]]


def test_parallel_queries_get_their_own_answer(cat):
    """They share one connection: without the lock, one got the rows of another, or none."""
    calls = [lambda n=n: [cat.fetch(f"SELECT {n}, count(*) FROM range(20000)") for _ in range(30)] for n in range(8)]
    assert at_once(calls) == [[[(n, 20000)]] * 30 for n in range(8)]
    calls = [lambda n=n: [cat.query(f"SELECT {n} AS s{n} FROM range(3)") for _ in range(30)] for n in range(8)]
    assert at_once(calls) == [[([f"s{n}"], [(str(n),)] * 3, False)] * 30 for n in range(8)]


def test_tables_loaded_in_parallel_never_share_a_name(cat):
    def load(n: int) -> str:
        table, _ = cat.load((f"{n}/umsatz.csv", "S"), pd.DataFrame({"n": [n]}), "umsatz")
        return table
    names = at_once([lambda n=n: load(n) for n in range(8)])
    assert len(set(names)) == 8 and "umsatz" not in names  # taken already
    assert [cat.fetch(f"SELECT n FROM {name}") for name in names] == [[(n,)] for n in range(8)]
    assert load(3) == names[3]  # the same source again replaces its table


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


@pytest.mark.parametrize("sql,expected", [
    ("SELECT * FROM A JOIN (WITH q AS (FROM b) SELECT * FROM q) USING (x)", {"a", "b", "q"}),
    ("SELECT x FROM a UNION ALL SELECT x FROM query_table('b')", None),  # the name is only text
    ("SELECT 1 AS x", None)])
def test_sources_of_a_query(sql, expected):
    catalog = Catalog()
    for name in "ab":
        catalog.add_table(name, pd.DataFrame({"x": [1]}))
    assert catalog.sources(sql) == expected


def test_untouched_source_is_never_named():
    """DuckDB adds up in parallel, in any order: the last digits of a sum differ from run to run."""
    catalog = Catalog()
    values = [round(random.Random(i).uniform(1, 9999), 2) for i in range(200_000)]
    catalog.add_table("a", pd.DataFrame({"x": [*values, *(-v for v in values), 12.34]}))
    catalog.add_table("b", pd.DataFrame({"x": [1]}))
    catalog.define("d", "SELECT sum(x) AS x FROM a WHERE (SELECT count(*) FROM b) = 1")
    assert not any(catalog.depends("d", {"x": "x"}, "b") for _ in range(20))
    assert catalog.depends("d", {"x": "x"}, "a") == ["x"]
