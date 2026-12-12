"""In-memory DuckDB for the AI's SQL queries – locked down: no files, no network, no extensions.

The lock is set via SET right after opening and is fixed from then on (lock_configuration). Not via
duckdb.connect(config=…): DuckDB 2.0 then allows paths like <working folder>/:memory:. Only exactly one SELECT
query from the AI gets through; excel-mcp loads tables itself from Python (add_table).
Column and table names are chosen so that the AI can write them without quotes.
"""
from __future__ import annotations

import re
import threading

import duckdb
import pandas as pd

from .util import ToolError, numbered

TIMEOUT = 30  # seconds per query
MAX_ROWS = 50  # rows per answer to the AI
MAX_CELL = 500  # characters per cell in an answer to the AI
LOCK = (  # order matters: temp_directory cannot be set once file access is locked
    "SET memory_limit = '2GB'",
    "SET temp_directory = ''",  # never spill to disk
    "SET secret_directory = ''",  # would otherwise show the home path with the user name (duckdb_settings)
    "SET extension_directory = ''",
    "SET home_directory = ''",
    "SET autoinstall_known_extensions = false",
    "SET autoload_known_extensions = false",
    "SET enable_external_access = false",
    "SET lock_configuration = true",
)
_NAME = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")
_UMLAUTS = str.maketrans({"ä": "ae", "ö": "oe", "ü": "ue", "ß": "ss"})


def _checked(name: str) -> str:
    if not _NAME.fullmatch(name or ""):
        raise ToolError(f"Invalid table name '{name}': only letters, digits, _ (no digit first)")
    return name


def _single_select(sql: str) -> str:
    try:
        statements = duckdb.extract_statements(sql)
    except duckdb.Error as e:
        raise ToolError(f"SQL rejected: {e}") from e
    if len(statements) != 1 or statements[0].type != duckdb.StatementType.SELECT:
        raise ToolError("SQL rejected: exactly one SELECT query is allowed (also WITH, FROM, UNPIVOT, DESCRIBE)")
    return sql.strip().rstrip(";")


class Catalog:
    def __init__(self) -> None:
        self.con = duckdb.connect()
        for statement in LOCK:
            self.con.execute(statement)
        self._lock = threading.RLock()  # MCP calls tools in parallel, a connection handles only one query at a time
        self.reserved = {k for (k,) in self.fetch(
            "SELECT keyword_name FROM duckdb_keywords() WHERE keyword_category = 'reserved'")}
        self.originals: dict[str, dict[str, str]] = {}  # table → SQL column → header in the source
        self.loaded: dict[tuple, str] = {}  # (file, sheet) → table: the same source replaces its table

    def fetch(self, sql: str) -> list[tuple]:
        """Internal: full results with real types, with a time limit. Never call directly with SQL from the AI."""
        with self._lock:
            timer = threading.Timer(TIMEOUT, self.con.interrupt)
            timer.start()
            try:
                return self.con.execute(sql).fetchall()
            except duckdb.InterruptException as e:
                raise ToolError(f"Query cancelled after {TIMEOUT} s") from e
            except duckdb.Error as e:
                raise ToolError(f"SQL rejected: {e}") from e
            finally:
                timer.cancel()

    def query(self, sql: str) -> tuple[list[str], list[tuple[str, ...]], bool]:
        """For the AI: exactly one SELECT query → (columns, at most MAX_ROWS rows as text with at most MAX_CELL
        characters per cell, truncated?). Truncation already happens in DuckDB, not only in Python."""
        sql = _single_select(sql)
        with self._lock:
            try:
                columns = self.con.sql(sql).columns  # only bound, not executed yet
            except duckdb.Error as e:
                raise ToolError(f"SQL rejected: {e}") from e
            # renamed by position: with duplicate names (SELECT * over a JOIN) "v" would otherwise always bind the first
            cells = ", ".join(f"left(CAST(c{i} AS VARCHAR), {MAX_CELL})" for i in range(len(columns)))
            names = ", ".join(f"c{i}" for i in range(len(columns)))
            rows = self.fetch(f"SELECT {cells} FROM ({sql}) AS _q({names}) LIMIT {MAX_ROWS + 1}")
        return columns, rows[:MAX_ROWS], len(rows) > MAX_ROWS

    def sql_name(self, text: str, taken: set[str] = frozenset()) -> str:
        """'Umsatz netto' → umsatz_netto, '2026' → _2026, 'order' → order_; unique against taken."""
        name = str(text).lower().translate(_UMLAUTS)
        name = re.sub(r"[^a-z0-9]+", "_", name).strip("_") or "spalte"
        if name[0].isdigit():
            name = "_" + name
        if name in self.reserved:
            name += "_"
        return numbered(name, taken.__contains__, "_")

    def names(self) -> set[str]:
        """Names of all tables and datasets, lower case (DuckDB does not distinguish case)."""
        return {name.lower() for (name,) in self.fetch("SELECT table_name FROM duckdb_tables() UNION SELECT view_name "
                                                       "FROM duckdb_views() WHERE NOT internal")}

    def free_name(self, text: str) -> str:
        """SQL name for a new table that replaces no existing table or dataset."""
        return self.sql_name(text, self.names())

    def sql_columns(self, headers) -> dict[str, str]:
        """SQL column name → header in the source, as add_table assigns them."""
        columns: dict[str, str] = {}
        for header in headers:
            columns[self.sql_name(header, set(columns))] = header
        return columns

    def add_table(self, name: str, df: pd.DataFrame) -> dict[str, str]:
        """Creates the table (replacing one of the same name) and returns SQL column → header in the source."""
        _checked(name)
        columns = self.sql_columns(df.columns)
        with self._lock:
            self.con.register("_incoming", df.set_axis(list(columns), axis=1))
            try:
                self.con.execute(f'CREATE OR REPLACE TABLE "{name}" AS SELECT * FROM _incoming')
            except duckdb.Error as e:
                raise ToolError(f"Table '{name}' not created: {e}") from e
            finally:
                self.con.unregister("_incoming")
        self.originals[name] = columns
        return columns

    def define(self, name: str, sql: str) -> list[str]:
        """Named dataset (view) from exactly one SELECT query; returns its columns."""
        _checked(name)
        self.fetch(f'CREATE OR REPLACE VIEW "{name}" AS {_single_select(sql)}')
        return [row[0] for row in self.fetch(f'DESCRIBE "{name}"')]

    def describe(self, name: str) -> list[dict]:
        """Per column: type, header in the source, smallest/largest value, approximate distinct values, share empty."""
        rows = self.fetch("SELECT column_name, column_type, min, max, approx_unique, null_percentage "
                          f'FROM (SUMMARIZE "{_checked(name)}")')
        originals = self.originals.get(name, {})
        return [{"column": c, "original": originals.get(c), "type": t, "min": _cut(lo), "max": _cut(hi), "distinct": d,
                 "null_pct": float(n)} for c, t, lo, hi, d, n in rows]


def _cut(value):
    """As in query: at most MAX_CELL characters per value to the AI."""
    return value[:MAX_CELL] if isinstance(value, str) else value
