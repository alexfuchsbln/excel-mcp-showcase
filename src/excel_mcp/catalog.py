"""In-memory DuckDB for the AI's SQL queries – locked down: no files, no network, no extensions.

The lock is set via SET right after opening and is fixed from then on (lock_configuration). Not via
duckdb.connect(config=…): DuckDB 2.0 then allows paths like <working folder>/:memory:. Only exactly one SELECT
query from the AI gets through; excel-mcp loads tables itself from Python (add_table).
Column and table names are chosen so that the AI can write them without quotes.
"""
from __future__ import annotations

import json
import math
import re
import threading
from contextlib import contextmanager

import duckdb
import pandas as pd

from .formulas import quote
from .kinds import family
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


class NameTaken(ToolError):
    """The chosen table name belongs to another table or dataset."""


def _checked(name: str) -> str:
    if not _NAME.fullmatch(name or ""):
        raise ToolError(f"Invalid table name '{name}': only letters, digits, _ (no digit first)")
    return name


def _single_select(sql: str) -> str:
    """The query without semicolons and comments at its end, so that it fits into brackets."""
    try:
        statements = duckdb.extract_statements(sql)
    except duckdb.Error as e:
        raise ToolError(f"SQL rejected: {e}") from e
    if len(statements) != 1 or statements[0].type != duckdb.StatementType.SELECT:
        raise ToolError("SQL rejected: exactly one SELECT query is allowed (also WITH, FROM, UNPIVOT, DESCRIBE)")
    text = sql.encode()  # tokenize counts in bytes
    end = len(text)
    for start, kind in reversed(duckdb.tokenize(sql)):
        if kind != duckdb.token_type.comment and text[start:start + 1] != b";":
            break
        end = start
    return text[:end].decode().strip()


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
        self.older: dict[tuple, list[str]] = {}  # tables a source had before it was read under another name

    @contextmanager
    def _limited(self):
        """The connection for one call only, with one time limit for everything it does; errors become a ToolError."""
        done = threading.Event()

        def watch() -> None:
            late = not done.wait(TIMEOUT)
            while late:  # again and again: DuckDB forgets an interrupt that comes between two statements
                self.con.interrupt()
                late = not done.wait(0.1)
        with self._lock:
            watcher = threading.Thread(target=watch, daemon=True)
            watcher.start()
            try:
                yield
            except duckdb.InterruptException as e:
                raise ToolError(f"Query cancelled after {TIMEOUT} s") from e
            except duckdb.Error as e:
                raise ToolError(f"SQL rejected: {e}") from e
            finally:
                done.set()
                watcher.join()  # no late interrupt for the next call

    def fetch(self, sql: str) -> list[tuple]:
        """Internal: full results with real types, with a time limit. Never call directly with SQL from the AI."""
        with self._limited():
            return self.con.execute(sql).fetchall()

    def query(self, sql: str) -> tuple[list[str], list[tuple[str, ...]], bool]:
        """For the AI: exactly one SELECT query → (columns, at most MAX_ROWS rows as text with at most MAX_CELL
        characters per cell, truncated?). Truncation already happens in DuckDB, not only in Python."""
        sql = _single_select(sql)
        with self._limited():
            # DuckDB counts WITH … AS (DELETE …) SELECT as a SELECT, and con.sql would run it at once. In brackets it is refused,
            # and DESCRIBE only binds.
            self.con.execute(f"DESCRIBE SELECT * FROM ({sql})")
            columns = self.con.sql(sql).columns  # only bound, not executed yet
            # renamed by position: with duplicate names (SELECT * over a JOIN) "v" would otherwise always bind the first
            cells = ", ".join(f"left(CAST(c{i} AS VARCHAR), {MAX_CELL})" for i in range(len(columns)))
            names = ", ".join(f"c{i}" for i in range(len(columns)))
            rows = self.con.execute(f"SELECT {cells} FROM ({sql}) AS _q({names}) LIMIT {MAX_ROWS + 1}").fetchall()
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

    def load(self, source: tuple, df: pd.DataFrame, title: str, name: str | None = None) -> tuple[str, dict[str, str]]:
        """Table for one sheet of a source, called name or else after title → (table, columns as in add_table). The same source
        replaces its table. Finding the name and creating the table is one step: tools run in parallel."""
        with self._lock:
            known = self.loaded.get(source)
            if name and name != known and name.lower() in self.names():
                raise NameTaken(f"table name '{name}' is already taken – choose another name")
            table = name or known or self.free_name(title)
            columns = self.add_table(table, df)
            if known and known != table:
                self.older.setdefault(source, []).append(known)
            self.loaded[source] = table
        return table, columns

    def define(self, name: str, sql: str) -> list[str]:
        """Named dataset (view) from exactly one SELECT query; returns its columns."""
        _checked(name)
        self.fetch(f'CREATE OR REPLACE VIEW "{name}" AS {_single_select(sql)}')
        return [row[0] for row in self.fetch(f'DESCRIBE "{name}"')]

    def sources(self, sql: str) -> set[str] | None:
        """Names (lower case) of the tables and datasets a query reads; None if DuckDB cannot tell: for PIVOT, or a
        function like query_table that gets the name as text."""
        found: set[str] = set()

        def visit(node: dict) -> None:
            if node.get("type") == "TABLE_FUNCTION":
                found.add("")
            if node.get("type") == "BASE_TABLE":
                found.add(node["table_name"].lower())
        with self._lock:
            tree = self.con.execute("SELECT json_serialize_sql(?::VARCHAR)", [_single_select(sql)]).fetchone()[0]
        try:
            json.loads(tree, object_hook=visit)
        except RecursionError:
            return None
        return found if found and "" not in found else None

    def depends(self, name: str, columns: dict[str, str], source: str) -> list[str]:
        """Which columns of a dataset hold numbers from this table (column → its column there)? Tried out: which ones change if the
        table holds other numbers? All of them if the SQL cannot cope with that."""
        types = {r[0]: r[1] for r in self.fetch(f"DESCRIBE {quote(source)}")}
        changed = ", ".join(  # different factors: a quotient of two columns changes as well
            f"{quote(c)} = " + (f"{2 + i % 7} * {quote(c)}" if family(types[c]) == "number" else "NULL")
            for i, c in enumerate(dict.fromkeys(columns.values())))

        def numbers() -> list[list]:
            rows = self.fetch(f"SELECT {', '.join(map(quote, columns))} FROM {quote(name)}")
            return [sorted(float(v) for v in column if v is not None) for column in zip(*rows, strict=True)]

        def same(a: list, b: list) -> bool:
            """Within a tolerance: DuckDB adds up in parallel, so the last digits of a sum change from run to run."""
            return len(a) == len(b) and all(math.isclose(x, y, abs_tol=1e-3) for x, y in zip(a, b, strict=True))
        with self._lock:
            before = numbers()
            self.con.execute("BEGIN")
            try:
                self.con.execute(f"UPDATE {quote(source)} SET {changed}")
                after = numbers()
            except (ToolError, duckdb.Error):
                return list(columns)
            finally:
                self.con.execute("ROLLBACK")
        return [c for c, a, b in zip(columns, before, after or [[]] * len(columns), strict=True) if not same(a, b)]

    def holds(self, name: str, column: str, sources: list[str]) -> bool:
        """Are all values of a dataset's column values of the same column in one of these tables?"""
        others = " ".join(f"AND {quote(column)} NOT IN (SELECT {quote(column)} FROM {quote(s)} WHERE {quote(column)} IS NOT NULL)"
                          for s in sources)
        try:
            return not self.fetch(f"SELECT count(*) FROM {quote(name)} WHERE {quote(column)} IS NOT NULL {others}")[0][0]
        except ToolError:  # types that do not compare
            return False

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
