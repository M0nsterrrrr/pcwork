"""Hardened DuckDB + sqlglot read-only SELECT AST whitelist query engine (Day 3).

Implements the 2-week MVP pruning decision:
- DuckDB initialized with enable_external_access=false, autoinstall/autoload disabled,
  memory_limit capped, and lock_configuration=true (verified by startup self-check).
- Instead of building a fragile custom JSON SQL compiler, validates SQL using sqlglot
  AST whitelisting:
    * Exactly one statement; root must be read-only query (Select / Union / Intersect / Except)
    * Supports CTEs (WITH), FULL OUTER JOIN, LEFT JOIN, COALESCE, CASE, aggregations, date math
      so C06 (mixed-unit granular sums), G02 (two-version procurement diff), and G04 (contract
      expiry comparison) all execute cleanly!
    * Rejects ALL write/DDL/admin statements, external table functions (read_csv/read_parquet/
      read_json/glob/httpfs), DuckDB system introspection functions, and unregistered tables.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal
from typing import Any

import duckdb
import sqlglot
from sqlglot import exp

from cua_agent.core.contracts import ErrorCode


_FORBIDDEN_EXPRESSION_TYPES: tuple[type[exp.Expression], ...] = (
    exp.Insert,
    exp.Update,
    exp.Delete,
    exp.Drop,
    exp.Create,
    exp.Alter,
    exp.Copy,
    exp.Command,
    exp.Pragma,
    exp.Set,
    exp.Attach,
    exp.Detach,
    exp.Transaction,
    exp.Commit,
    exp.Rollback,
    exp.Grant,
    exp.Revoke,
    exp.LoadData,
    exp.Merge,
    exp.TruncateTable,
)

_ALLOWED_ROOT_TYPES: tuple[type[exp.Expression], ...] = (
    exp.Select,
    exp.Union,
    exp.Intersect,
    exp.Except,
)

_FORBIDDEN_FUNCTIONS: frozenset[str] = frozenset(
    {
        "read_csv",
        "read_csv_auto",
        "read_parquet",
        "read_json",
        "read_json_auto",
        "read_ndjson",
        "read_ndjson_auto",
        "read_text",
        "read_blob",
        "parquet_scan",
        "csv_scan",
        "json_scan",
        "glob",
        "sniff_csv",
        "sqlite_scan",
        "sqlite_attach",
        "postgres_scan",
        "mysql_scan",
        "iceberg_scan",
        "delta_scan",
        "duckdb_settings",
        "duckdb_tables",
        "duckdb_databases",
        "duckdb_extensions",
        "duckdb_functions",
        "duckdb_secrets",
        "duckdb_temporary_files",
        "current_setting",
        "getenv",
        "pragma_database_list",
        "pragma_table_info",
        "pragma_version",
        "install",
        "load",
    }
)

_VALID_IDENT_RE = re.compile(r"^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]*$")


class QueryRejectedError(Exception):
    """Raised when SQL violates AST whitelist or runtime safety limits."""

    def __init__(self, message: str, *, code: ErrorCode = ErrorCode.QUERY_REJECTED) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


def validate_readonly_sql(sql: str, allowed_tables: set[str]) -> exp.Expression:
    """Validate SQL strictly via sqlglot AST whitelist against allowed_tables."""
    if not sql or not sql.strip():
        raise QueryRejectedError("SQL query must be non-empty.")

    try:
        statements = sqlglot.parse(sql, read="duckdb")
    except sqlglot.errors.ParseError as exc:
        raise QueryRejectedError(f"SQL parse error: {exc}") from exc

    statements = [s for s in statements if s is not None]
    if len(statements) != 1:
        raise QueryRejectedError(
            f"Exactly one SQL statement is allowed, got {len(statements)}."
        )

    root = statements[0]
    if not isinstance(root, _ALLOWED_ROOT_TYPES):
        raise QueryRejectedError(
            f"Only read-only SELECT/set queries are allowed; rejected {type(root).__name__}."
        )

    # Collect CTE names defined inside this query so they are allowed as table refs
    cte_names: set[str] = set()
    for cte in root.find_all(exp.CTE):
        alias = cte.alias
        if alias:
            cte_names.add(alias.lower())

    allowed_lower = {t.lower() for t in allowed_tables} | cte_names

    for node in root.walk():
        if isinstance(node, _FORBIDDEN_EXPRESSION_TYPES):
            raise QueryRejectedError(
                f"Disallowed SQL construct: {type(node).__name__}."
            )

        if isinstance(node, exp.Anonymous):
            fn_name = (node.name or "").lower()
            if fn_name in _FORBIDDEN_FUNCTIONS or fn_name.startswith(("read_", "duckdb_", "pragma_")):
                raise QueryRejectedError(f"Disallowed function call: {fn_name!r}.")

        if isinstance(node, exp.Func):
            sql_name = node.sql_name().lower()
            if sql_name in _FORBIDDEN_FUNCTIONS or sql_name.startswith(("read_", "duckdb_", "pragma_")):
                raise QueryRejectedError(f"Disallowed function call: {sql_name!r}.")

        if isinstance(node, exp.Table):
            # Reject file-path literal tables (e.g. SELECT * FROM 'foo.csv')
            if isinstance(node.this, exp.Literal):
                raise QueryRejectedError("Direct file path table scans are forbidden.")
            # Reject catalog or schema prefixes (e.g. system.*, temp.*, main.*)
            if node.catalog or node.db:
                raise QueryRejectedError(
                    f"Schema/catalog-qualified tables are forbidden: {node.sql(dialect='duckdb')}"
                )
            tname = (node.name or "").lower()
            if not tname or tname not in allowed_lower:
                raise QueryRejectedError(
                    f"Table {tname!r} is not in registered allowed tables: {sorted(allowed_tables)}."
                )

    return root


def _infer_duckdb_type(values: list[Any]) -> str:
    non_null = [v for v in values if v is not None]
    if not non_null:
        return "VARCHAR"
    if all(isinstance(v, bool) for v in non_null):
        return "BOOLEAN"
    if all(isinstance(v, int) and not isinstance(v, bool) for v in non_null):
        return "BIGINT"
    if all(isinstance(v, (int, float, Decimal)) and not isinstance(v, bool) for v in non_null):
        return "DECIMAL(18, 2)" if any(isinstance(v, Decimal) for v in non_null) else "DOUBLE"
    return "VARCHAR"


@dataclass(frozen=True)
class QueryResult:
    columns: list[str]
    rows: list[dict[str, Any]]
    row_count: int
    preview: list[dict[str, Any]]
    preview_truncated: bool
    result_complete: bool


class ControlledQueryEngine:
    """In-memory hardened DuckDB engine with sqlglot AST whitelist & row/memory limits."""

    def __init__(
        self,
        *,
        memory_limit_mib: int = 512,
        max_output_rows: int = 100000,
        max_preview_rows: int = 5,
    ) -> None:
        self.memory_limit_mib = memory_limit_mib
        self.max_output_rows = max_output_rows
        self.max_preview_rows = max_preview_rows
        self._registered_tables: dict[str, list[str]] = {}
        self._conn = duckdb.connect(":memory:")
        self._harden_connection()

    def _harden_connection(self) -> None:
        # Disable Python replacement scans and external access BEFORE locking configuration
        self._conn.execute("SET enable_external_access = false;")
        self._conn.execute("SET autoinstall_known_extensions = false;")
        self._conn.execute("SET autoload_known_extensions = false;")
        self._conn.execute(f"SET memory_limit = '{self.memory_limit_mib}MB';")
        self._conn.execute("SET threads = 2;")
        try:
            self._conn.execute("SET python_enable_replacements = false;")
        except duckdb.Error:
            pass
        # Lock configuration so no subsequent SQL can relax security settings
        self._conn.execute("SET lock_configuration = true;")

    def self_check(self) -> dict[str, Any]:
        """Verify security hardening actually took effect and cannot be undone."""
        ext_access = self._conn.execute(
            "SELECT value FROM duckdb_settings() WHERE name = 'enable_external_access';"
        ).fetchone()
        lock_cfg = self._conn.execute(
            "SELECT value FROM duckdb_settings() WHERE name = 'lock_configuration';"
        ).fetchone()
        unlock_blocked = False
        try:
            self._conn.execute("SET enable_external_access = true;")
        except duckdb.Error:
            unlock_blocked = True

        ext_val = str(ext_access[0]).lower() if ext_access else "unknown"
        lock_val = str(lock_cfg[0]).lower() if lock_cfg else "unknown"
        ok = ext_val == "false" and lock_val == "true" and unlock_blocked
        return {
            "ok": ok,
            "enable_external_access": ext_val,
            "lock_configuration": lock_val,
            "unlock_blocked": unlock_blocked,
        }

    def register_table(
        self,
        table_name: str,
        rows: list[dict[str, Any]],
        *,
        column_types: dict[str, str] | None = None,
    ) -> list[str]:
        """Explicitly materialize trusted Python records into an internal DuckDB table."""
        if not _VALID_IDENT_RE.match(table_name):
            raise QueryRejectedError(f"Invalid internal table name: {table_name!r}")

        if not rows and not column_types:
            raise QueryRejectedError(f"Cannot register empty table {table_name!r} without column_types.")

        columns = list(column_types.keys()) if column_types else list(rows[0].keys())
        _VALID_DUCKDB_TYPE_RE = re.compile(
            r"^(?:VARCHAR|TEXT|BIGINT|INTEGER|INT|DOUBLE|FLOAT|BOOLEAN|BOOL|DATE|TIMESTAMP|DECIMAL\(\d{1,2}\s*,\s*\d{1,2}\))$",
            re.IGNORECASE,
        )
        col_defs: list[str] = []
        for col in columns:
            if not _VALID_IDENT_RE.match(col):
                raise QueryRejectedError(f"Invalid column identifier: {col!r}")
            dtype = (
                column_types[col]
                if column_types and col in column_types
                else _infer_duckdb_type([r.get(col) for r in rows])
            )
            if not _VALID_DUCKDB_TYPE_RE.match(str(dtype).strip()):
                raise QueryRejectedError(f"Disallowed DuckDB column type: {dtype!r}")
            col_defs.append(f'"{col}" {str(dtype).strip()}')

        self._conn.execute(f'DROP TABLE IF EXISTS "{table_name}";')
        self._conn.execute(f'CREATE TABLE "{table_name}" ({", ".join(col_defs)});')

        if rows:
            placeholders = ", ".join("?" for _ in columns)
            insert_sql = f'INSERT INTO "{table_name}" VALUES ({placeholders});'
            values_batch = [tuple(r.get(col) for col in columns) for r in rows]
            self._conn.executemany(insert_sql, values_batch)

        self._registered_tables[table_name] = columns
        return columns

    @property
    def registered_tables(self) -> list[str]:
        return sorted(self._registered_tables.keys())

    def execute_readonly(self, sql: str) -> QueryResult:
        """Validate SQL via sqlglot AST whitelist and execute with bounded row fetch."""
        validate_readonly_sql(sql, set(self._registered_tables.keys()))

        try:
            cur = self._conn.execute(sql)
            col_names = [desc[0] for desc in cur.description or []]
            # Fetch max_output_rows + 1 to detect truncation accurately
            raw_rows = cur.fetchmany(self.max_output_rows + 1)
        except duckdb.Error as exc:
            raise QueryRejectedError(f"DuckDB execution error: {exc}") from exc

        result_complete = len(raw_rows) <= self.max_output_rows
        if not result_complete:
            raw_rows = raw_rows[: self.max_output_rows]

        rows_dicts: list[dict[str, Any]] = []
        for tup in raw_rows:
            rec: dict[str, Any] = {}
            for col, val in zip(col_names, tup):
                if isinstance(val, Decimal):
                    rec[col] = str(val)
                else:
                    rec[col] = val
            rows_dicts.append(rec)

        preview = rows_dicts[: self.max_preview_rows]
        return QueryResult(
            columns=col_names,
            rows=rows_dicts,
            row_count=len(rows_dicts),
            preview=preview,
            preview_truncated=len(rows_dicts) > self.max_preview_rows,
            result_complete=result_complete,
        )

    def close(self) -> None:
        self._conn.close()
