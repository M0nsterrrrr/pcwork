"""Pruned 7-table SQLite persistence layer for the Cloud PC Office Agent MVP.

Core tables (strictly matching the 2-week MVP pruning baseline):
1. tasks
2. revisions
3. plans
4. step_runs
5. artifacts
6. dependencies
7. effects

Retains V3.0's highest-value consistency mechanisms:
- SQLite WAL mode + foreign keys + synchronous=FULL verified at startup
- execution_epoch conditional fencing updates (rejects late/stale writes)
- Actual data lineage in dependencies (FILE / DIRECTORY / ARTIFACT / CONSTRAINT / RULE)
- Write-before-side-effect effects state machine & crash reconciliation queries
"""

from __future__ import annotations

import json
import re
import sqlite3
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterator

from cua_agent.core.contracts import EffectState, ErrorCode, StepState, TaskState


CORE_TABLES: tuple[str, ...] = (
    "tasks",
    "revisions",
    "plans",
    "step_runs",
    "artifacts",
    "dependencies",
    "effects",
)

_ALLOWED_EFFECT_TRANSITIONS: dict[EffectState, set[EffectState]] = {
    EffectState.PREPARED: {EffectState.IN_FLIGHT, EffectState.ABORTED},
    EffectState.IN_FLIGHT: {
        EffectState.VERIFIED,
        EffectState.UNKNOWN,
        EffectState.RECONCILING,
        EffectState.NOT_APPLIED,
        EffectState.CONFLICT,
    },
    EffectState.UNKNOWN: {EffectState.RECONCILING, EffectState.CONFLICT},
    EffectState.RECONCILING: {
        EffectState.VERIFIED,
        EffectState.NOT_APPLIED,
        EffectState.CONFLICT,
        EffectState.UNKNOWN,
    },
    EffectState.NOT_APPLIED: {EffectState.PREPARED, EffectState.ABORTED},
    EffectState.VERIFIED: set(),
    EffectState.CONFLICT: set(),
    EffectState.ABORTED: set(),
}

_SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS tasks (
    task_id TEXT PRIMARY KEY,
    source_root TEXT NOT NULL,
    output_root TEXT NOT NULL,
    active_revision INTEGER NOT NULL CHECK(active_revision >= 1),
    execution_epoch INTEGER NOT NULL DEFAULT 1 CHECK(execution_epoch >= 1),
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS revisions (
    task_id TEXT NOT NULL REFERENCES tasks(task_id),
    revision INTEGER NOT NULL CHECK(revision >= 1),
    parent_revision INTEGER,
    state TEXT NOT NULL,
    user_text TEXT NOT NULL,
    constraints_json TEXT NOT NULL,
    plan_version INTEGER NOT NULL DEFAULT 0,
    snapshot_id TEXT,
    snapshot_manifest_digest TEXT,
    budget_json TEXT NOT NULL,
    pending_question_json TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    PRIMARY KEY(task_id, revision),
    FOREIGN KEY(task_id, parent_revision) REFERENCES revisions(task_id, revision)
);

CREATE TABLE IF NOT EXISTS plans (
    task_id TEXT NOT NULL,
    revision INTEGER NOT NULL,
    plan_version INTEGER NOT NULL CHECK(plan_version >= 1),
    plan_json TEXT NOT NULL,
    change_summary TEXT,
    created_at TEXT NOT NULL,
    PRIMARY KEY(task_id, revision, plan_version),
    FOREIGN KEY(task_id, revision) REFERENCES revisions(task_id, revision)
);

CREATE TABLE IF NOT EXISTS step_runs (
    run_id TEXT PRIMARY KEY,
    task_id TEXT NOT NULL,
    revision INTEGER NOT NULL,
    plan_version INTEGER NOT NULL,
    step_id TEXT NOT NULL,
    attempt INTEGER NOT NULL CHECK(attempt >= 1),
    epoch INTEGER NOT NULL,
    state TEXT NOT NULL,
    tool_name TEXT,
    tool_version TEXT,
    operation_key TEXT,
    result_ref TEXT,
    error_code TEXT,
    metrics_json TEXT NOT NULL DEFAULT '{}',
    started_at TEXT NOT NULL,
    ended_at TEXT,
    UNIQUE(task_id, revision, plan_version, step_id, attempt),
    FOREIGN KEY(task_id, revision, plan_version)
        REFERENCES plans(task_id, revision, plan_version)
);

CREATE TABLE IF NOT EXISTS artifacts (
    artifact_id TEXT PRIMARY KEY,
    task_id TEXT NOT NULL,
    revision INTEGER NOT NULL,
    producer_run TEXT REFERENCES step_runs(run_id),
    kind TEXT NOT NULL,
    location_ref TEXT NOT NULL,
    digest TEXT NOT NULL,
    visibility TEXT NOT NULL CHECK(visibility IN ('PRIVATE', 'STAGED', 'RELEASED')),
    meta_json TEXT NOT NULL DEFAULT '{}',
    created_at TEXT NOT NULL,
    FOREIGN KEY(task_id, revision) REFERENCES revisions(task_id, revision)
);

CREATE TABLE IF NOT EXISTS dependencies (
    run_id TEXT NOT NULL REFERENCES step_runs(run_id),
    input_kind TEXT NOT NULL CHECK(
        input_kind IN ('FILE', 'DIRECTORY', 'ARTIFACT', 'CONSTRAINT', 'RULE', 'TOOL', 'PROMPT')
    ),
    input_ref TEXT NOT NULL,
    input_digest TEXT NOT NULL,
    PRIMARY KEY(run_id, input_kind, input_ref)
);

CREATE TABLE IF NOT EXISTS effects (
    effect_key TEXT PRIMARY KEY,
    task_id TEXT NOT NULL,
    revision INTEGER NOT NULL,
    purpose TEXT NOT NULL,
    payload_digest TEXT NOT NULL,
    target_ref TEXT NOT NULL,
    stage_ref TEXT NOT NULL,
    expected_manifest_digest TEXT NOT NULL,
    verification_ref TEXT NOT NULL,
    state TEXT NOT NULL,
    attempt_count INTEGER NOT NULL DEFAULT 0,
    last_epoch INTEGER NOT NULL,
    receipt_json TEXT,
    updated_at TEXT NOT NULL,
    UNIQUE(task_id, revision, purpose),
    FOREIGN KEY(task_id, revision) REFERENCES revisions(task_id, revision)
);

CREATE INDEX IF NOT EXISTS idx_runs_cache ON step_runs(task_id, operation_key, state);
CREATE INDEX IF NOT EXISTS idx_dependencies_lookup ON dependencies(input_kind, input_ref);
CREATE INDEX IF NOT EXISTS idx_effects_recovery ON effects(state, updated_at);
CREATE INDEX IF NOT EXISTS idx_revisions_state ON revisions(state, created_at);
"""


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


class RepositoryError(Exception):
    """Base repository exception mapped to a V3.0 ErrorCode."""

    def __init__(self, code: ErrorCode, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


class StaleEpochError(RepositoryError):
    """Raised when a stale worker/model tries to write using an outdated revision or epoch."""

    def __init__(self, message: str) -> None:
        super().__init__(ErrorCode.STALE_REVISION, message)


class EffectConflictError(RepositoryError):
    """Raised on illegal effect transitions, uncertain pending effects, or payload conflicts."""

    def __init__(self, message: str) -> None:
        super().__init__(ErrorCode.EFFECT_UNKNOWN, message)


@dataclass(frozen=True)
class DependencyInput:
    input_kind: str  # FILE | DIRECTORY | ARTIFACT | CONSTRAINT | RULE | TOOL | PROMPT
    input_ref: str
    input_digest: str


class TaskRepository:
    """Single-process SQLite repository implementing the 7-table MVP schema."""

    def __init__(self, db_path: Path) -> None:
        self.db_path = db_path
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=5.0, isolation_level=None)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON;")
        conn.execute("PRAGMA busy_timeout = 3000;")
        conn.execute("PRAGMA synchronous = FULL;")
        return conn

    @contextmanager
    def _transaction(self) -> Iterator[sqlite3.Connection]:
        conn = self._connect()
        try:
            conn.execute("BEGIN IMMEDIATE;")
            yield conn
            conn.execute("COMMIT;")
        except Exception:
            if conn.in_transaction:
                conn.execute("ROLLBACK;")
            raise
        finally:
            conn.close()

    def _init_db(self) -> None:
        conn = self._connect()
        try:
            mode = conn.execute("PRAGMA journal_mode = WAL;").fetchone()[0]
            if str(mode).lower() != "wal":
                raise RuntimeError(f"Expected SQLite WAL mode, got {mode!r}")
            conn.executescript(_SCHEMA_SQL)
        finally:
            conn.close()

    def self_check(self) -> dict[str, Any]:
        """Verify WAL mode, foreign keys, integrity_check, and exact 7 core tables."""
        conn = self._connect()
        try:
            journal_mode = str(conn.execute("PRAGMA journal_mode;").fetchone()[0]).lower()
            fk_enabled = int(conn.execute("PRAGMA foreign_keys;").fetchone()[0])
            integrity = str(conn.execute("PRAGMA integrity_check;").fetchone()[0])
            tables = sorted(
                row[0]
                for row in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%';"
                ).fetchall()
            )
            ok = (
                journal_mode == "wal"
                and fk_enabled == 1
                and integrity == "ok"
                and tables == sorted(CORE_TABLES)
            )
            return {
                "ok": ok,
                "journal_mode": journal_mode,
                "foreign_keys": fk_enabled,
                "integrity": integrity,
                "tables": tables,
            }
        finally:
            conn.close()

    # --- Internal fencing guard ---

    def _assert_epoch_current(
        self, conn: sqlite3.Connection, task_id: str, revision: int, epoch: int
    ) -> None:
        now = _utc_now()
        cur = conn.execute(
            """
            UPDATE tasks
            SET updated_at = ?
            WHERE task_id = ?
              AND active_revision = ?
              AND execution_epoch = ?;
            """,
            (now, task_id, revision, epoch),
        )
        if cur.rowcount != 1:
            row = conn.execute(
                "SELECT active_revision, execution_epoch FROM tasks WHERE task_id = ?;",
                (task_id,),
            ).fetchone()
            if row is None:
                raise StaleEpochError(f"Task {task_id} does not exist.")
            raise StaleEpochError(
                f"Stale control epoch for {task_id}: attempted (rev={revision}, epoch={epoch}), "
                f"current is (rev={row['active_revision']}, epoch={row['execution_epoch']})."
            )

    # --- Tasks & Revisions ---

    def create_task(
        self,
        *,
        task_id: str,
        source_root: str,
        output_root: str,
        user_text: str,
        constraints: dict[str, Any],
        budget: dict[str, Any],
    ) -> dict[str, Any]:
        if not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", str(task_id or "")):
            raise ValueError(f"非法 task_id（仅允许字母、数字、下划线和连字符）：{task_id!r}")
        now = _utc_now()
        with self._transaction() as conn:
            conn.execute(
                """
                INSERT INTO tasks (task_id, source_root, output_root, active_revision, execution_epoch, created_at, updated_at)
                VALUES (?, ?, ?, 1, 1, ?, ?);
                """,
                (task_id, source_root, output_root, now, now),
            )
            conn.execute(
                """
                INSERT INTO revisions (
                    task_id, revision, parent_revision, state, user_text,
                    constraints_json, plan_version, budget_json, created_at, updated_at
                )
                VALUES (?, 1, NULL, ?, ?, ?, 0, ?, ?, ?);
                """,
                (
                    task_id,
                    TaskState.QUEUED.value,
                    user_text,
                    json.dumps(constraints, ensure_ascii=False),
                    json.dumps(budget, ensure_ascii=False),
                    now,
                    now,
                ),
            )
        return self.get_task(task_id)

    def get_task(self, task_id: str) -> dict[str, Any]:
        conn = self._connect()
        try:
            task = conn.execute("SELECT * FROM tasks WHERE task_id = ?;", (task_id,)).fetchone()
            if task is None:
                raise KeyError(f"Task not found: {task_id}")
            rev = conn.execute(
                "SELECT * FROM revisions WHERE task_id = ? AND revision = ?;",
                (task_id, task["active_revision"]),
            ).fetchone()
            assert rev is not None
            return {
                "task_id": task["task_id"],
                "source_root": task["source_root"],
                "output_root": task["output_root"],
                "active_revision": task["active_revision"],
                "execution_epoch": task["execution_epoch"],
                "state": rev["state"],
                "user_text": rev["user_text"],
                "constraints": json.loads(rev["constraints_json"]),
                "plan_version": rev["plan_version"],
                "snapshot_id": rev["snapshot_id"],
                "snapshot_manifest_digest": rev["snapshot_manifest_digest"],
                "budget": json.loads(rev["budget_json"]),
                "pending_question": json.loads(rev["pending_question_json"])
                if rev["pending_question_json"]
                else None,
            }
        finally:
            conn.close()

    def list_tasks(self) -> list[dict[str, Any]]:
        """List all tasks ordered by most recently updated."""
        conn = self._connect()
        try:
            rows = conn.execute(
                """
                SELECT t.task_id, t.source_root, t.output_root, t.active_revision,
                       t.execution_epoch, t.created_at, t.updated_at,
                       r.state, r.user_text, r.pending_question_json
                FROM tasks t
                JOIN revisions r
                  ON r.task_id = t.task_id AND r.revision = t.active_revision
                ORDER BY t.updated_at DESC;
                """
            ).fetchall()
            out: list[dict[str, Any]] = []
            for row in rows:
                out.append(
                    {
                        "task_id": row["task_id"],
                        "source_root": row["source_root"],
                        "output_root": row["output_root"],
                        "active_revision": int(row["active_revision"]),
                        "execution_epoch": int(row["execution_epoch"]),
                        "state": row["state"],
                        "user_text": row["user_text"],
                        "has_pending_question": bool(row["pending_question_json"]),
                        "created_at": row["created_at"],
                        "updated_at": row["updated_at"],
                    }
                )
            return out
        finally:
            conn.close()

    def get_task_history(self, task_id: str) -> dict[str, Any]:
        """Return full task metadata, all revisions, step_runs, and effects for UI rendering."""
        task = self.get_task(task_id)
        conn = self._connect()
        try:
            rev_rows = conn.execute(
                "SELECT * FROM revisions WHERE task_id = ? ORDER BY revision ASC;",
                (task_id,),
            ).fetchall()
            step_rows = conn.execute(
                "SELECT * FROM step_runs WHERE task_id = ? ORDER BY revision ASC, started_at ASC;",
                (task_id,),
            ).fetchall()
            effect_rows = conn.execute(
                "SELECT * FROM effects WHERE task_id = ? ORDER BY revision ASC;",
                (task_id,),
            ).fetchall()
        finally:
            conn.close()

        steps_by_rev: dict[int, list[dict[str, Any]]] = {}
        for sr in step_rows:
            r_num = int(sr["revision"])
            steps_by_rev.setdefault(r_num, []).append(
                {
                    "run_id": sr["run_id"],
                    "step_id": sr["step_id"],
                    "state": sr["state"],
                    "tool_name": sr["tool_name"],
                    "operation_key": sr["operation_key"],
                    "error_code": sr["error_code"],
                    "started_at": sr["started_at"],
                    "ended_at": sr["ended_at"],
                }
            )

        effects_by_rev: dict[int, dict[str, Any]] = {}
        for ef in effect_rows:
            effects_by_rev[int(ef["revision"])] = {
                "effect_key": ef["effect_key"],
                "state": ef["state"],
                "target_ref": ef["target_ref"],
                "expected_manifest_digest": ef["expected_manifest_digest"],
                "attempt_count": int(ef["attempt_count"]),
                "receipt": json.loads(ef["receipt_json"]) if ef["receipt_json"] else None,
                "updated_at": ef["updated_at"],
            }

        revisions: list[dict[str, Any]] = []
        for rv in rev_rows:
            r_num = int(rv["revision"])
            revisions.append(
                {
                    "revision": r_num,
                    "parent_revision": rv["parent_revision"],
                    "state": rv["state"],
                    "user_text": rv["user_text"],
                    "constraints": json.loads(rv["constraints_json"]),
                    "plan_version": int(rv["plan_version"]),
                    "snapshot_id": rv["snapshot_id"],
                    "snapshot_manifest_digest": rv["snapshot_manifest_digest"],
                    "pending_question": json.loads(rv["pending_question_json"])
                    if rv["pending_question_json"]
                    else None,
                    "created_at": rv["created_at"],
                    "updated_at": rv["updated_at"],
                    "steps": steps_by_rev.get(r_num, []),
                    "effect": effects_by_rev.get(r_num),
                }
            )

        return {
            "task": task,
            "revisions": revisions,
            "uncertain_effects": self.list_uncertain_effects(task_id),
        }

    def bump_epoch(self, task_id: str) -> int:
        """Increment execution_epoch (e.g. on pause/resume/cancel) to fence off in-flight stale writers."""
        now = _utc_now()
        with self._transaction() as conn:
            cur = conn.execute(
                "UPDATE tasks SET execution_epoch = execution_epoch + 1, updated_at = ? WHERE task_id = ?;",
                (now, task_id),
            )
            if cur.rowcount != 1:
                raise KeyError(f"Task not found: {task_id}")
            row = conn.execute(
                "SELECT execution_epoch FROM tasks WHERE task_id = ?;", (task_id,)
            ).fetchone()
            assert row is not None
            return int(row["execution_epoch"])

    def create_revision(
        self,
        *,
        task_id: str,
        base_revision: int,
        user_text: str,
        constraints: dict[str, Any],
        budget: dict[str, Any],
    ) -> dict[str, Any]:
        """Create next revision, supersede unfinished parent revision, and increment execution_epoch."""
        now = _utc_now()
        with self._transaction() as conn:
            task = conn.execute("SELECT * FROM tasks WHERE task_id = ?;", (task_id,)).fetchone()
            if task is None:
                raise KeyError(f"Task not found: {task_id}")
            if int(task["active_revision"]) != base_revision:
                raise StaleEpochError(
                    f"Cannot branch revision from {base_revision}; active revision is {task['active_revision']}."
                )

            # Block switching revision while an effect on base_revision is IN_FLIGHT / UNKNOWN / RECONCILING
            uncertain = conn.execute(
                """
                SELECT effect_key, state FROM effects
                WHERE task_id = ? AND revision = ? AND state IN ('IN_FLIGHT', 'UNKNOWN', 'RECONCILING');
                """,
                (task_id, base_revision),
            ).fetchone()
            if uncertain is not None:
                raise EffectConflictError(
                    f"Cannot create new revision while effect {uncertain['effect_key']} is {uncertain['state']}."
                )

            parent_row = conn.execute(
                "SELECT state, snapshot_id, snapshot_manifest_digest FROM revisions WHERE task_id = ? AND revision = ?;",
                (task_id, base_revision),
            ).fetchone()
            assert parent_row is not None

            terminal_states = {
                TaskState.SUCCEEDED.value,
                TaskState.PARTIAL.value,
                TaskState.FAILED.value,
                TaskState.CANCELLED.value,
                TaskState.SUPERSEDED.value,
            }
            if parent_row["state"] not in terminal_states:
                conn.execute(
                    "UPDATE revisions SET state = ?, updated_at = ? WHERE task_id = ? AND revision = ?;",
                    (TaskState.SUPERSEDED.value, now, task_id, base_revision),
                )

            new_rev = base_revision + 1
            conn.execute(
                """
                INSERT INTO revisions (
                    task_id, revision, parent_revision, state, user_text,
                    constraints_json, plan_version, snapshot_id, snapshot_manifest_digest,
                    budget_json, created_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, 0, ?, ?, ?, ?, ?);
                """,
                (
                    task_id,
                    new_rev,
                    base_revision,
                    TaskState.QUEUED.value,
                    user_text,
                    json.dumps(constraints, ensure_ascii=False),
                    parent_row["snapshot_id"],
                    parent_row["snapshot_manifest_digest"],
                    json.dumps(budget, ensure_ascii=False),
                    now,
                    now,
                ),
            )
            conn.execute(
                """
                UPDATE tasks
                SET active_revision = ?, execution_epoch = execution_epoch + 1, updated_at = ?
                WHERE task_id = ?;
                """,
                (new_rev, now, task_id),
            )
        return self.get_task(task_id)

    def update_revision_state(
        self,
        *,
        task_id: str,
        revision: int,
        epoch: int,
        state: TaskState,
        pending_question: dict[str, Any] | None = None,
        constraints: dict[str, Any] | None = None,
    ) -> None:
        now = _utc_now()
        with self._transaction() as conn:
            self._assert_epoch_current(conn, task_id, revision, epoch)
            fields = ["state = ?", "updated_at = ?"]
            params: list[Any] = [state.value, now]
            if pending_question is not None or state != TaskState.WAITING_INPUT:
                fields.append("pending_question_json = ?")
                params.append(
                    json.dumps(pending_question, ensure_ascii=False)
                    if pending_question is not None
                    else None
                )
            if constraints is not None:
                fields.append("constraints_json = ?")
                params.append(json.dumps(constraints, ensure_ascii=False))
            params.extend([task_id, revision])
            conn.execute(
                f"UPDATE revisions SET {', '.join(fields)} WHERE task_id = ? AND revision = ?;",
                params,
            )

    def bind_snapshot(
        self,
        *,
        task_id: str,
        revision: int,
        epoch: int,
        snapshot_id: str,
        snapshot_manifest_digest: str,
    ) -> None:
        now = _utc_now()
        with self._transaction() as conn:
            self._assert_epoch_current(conn, task_id, revision, epoch)
            conn.execute(
                """
                UPDATE revisions
                SET snapshot_id = ?, snapshot_manifest_digest = ?, updated_at = ?
                WHERE task_id = ? AND revision = ?;
                """,
                (snapshot_id, snapshot_manifest_digest, now, task_id, revision),
            )

    # --- Plans ---

    def save_plan(
        self,
        *,
        task_id: str,
        revision: int,
        epoch: int,
        plan: dict[str, Any],
        change_summary: str | None = None,
    ) -> int:
        now = _utc_now()
        with self._transaction() as conn:
            self._assert_epoch_current(conn, task_id, revision, epoch)
            row = conn.execute(
                "SELECT plan_version FROM revisions WHERE task_id = ? AND revision = ?;",
                (task_id, revision),
            ).fetchone()
            assert row is not None
            next_pv = int(row["plan_version"]) + 1
            conn.execute(
                """
                INSERT INTO plans (task_id, revision, plan_version, plan_json, change_summary, created_at)
                VALUES (?, ?, ?, ?, ?, ?);
                """,
                (
                    task_id,
                    revision,
                    next_pv,
                    json.dumps(plan, ensure_ascii=False),
                    change_summary,
                    now,
                ),
            )
            conn.execute(
                "UPDATE revisions SET plan_version = ?, updated_at = ? WHERE task_id = ? AND revision = ?;",
                (next_pv, now, task_id, revision),
            )
            return next_pv

    # --- Step Runs, Artifacts, Dependencies & Lineage Reuse ---

    def record_step_run(
        self,
        *,
        run_id: str,
        task_id: str,
        revision: int,
        plan_version: int,
        step_id: str,
        attempt: int,
        epoch: int,
        state: StepState,
        tool_name: str | None = None,
        tool_version: str | None = None,
        operation_key: str | None = None,
        result_ref: str | None = None,
        error_code: ErrorCode | None = None,
        metrics: dict[str, Any] | None = None,
        dependencies: list[DependencyInput] | None = None,
    ) -> None:
        now = _utc_now()
        ended_at = now if state in {StepState.DONE, StepState.REUSED, StepState.FAILED} else None
        with self._transaction() as conn:
            self._assert_epoch_current(conn, task_id, revision, epoch)
            conn.execute(
                """
                INSERT INTO step_runs (
                    run_id, task_id, revision, plan_version, step_id, attempt, epoch,
                    state, tool_name, tool_version, operation_key, result_ref,
                    error_code, metrics_json, started_at, ended_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
                """,
                (
                    run_id,
                    task_id,
                    revision,
                    plan_version,
                    step_id,
                    attempt,
                    epoch,
                    state.value,
                    tool_name,
                    tool_version,
                    operation_key,
                    result_ref,
                    error_code.value if error_code else None,
                    json.dumps(metrics or {}, ensure_ascii=False),
                    now,
                    ended_at,
                ),
            )
            if dependencies:
                conn.executemany(
                    """
                    INSERT INTO dependencies (run_id, input_kind, input_ref, input_digest)
                    VALUES (?, ?, ?, ?);
                    """,
                    [(run_id, d.input_kind, d.input_ref, d.input_digest) for d in dependencies],
                )

    def register_artifact(
        self,
        *,
        artifact_id: str,
        task_id: str,
        revision: int,
        epoch: int,
        producer_run: str | None,
        kind: str,
        location_ref: str,
        digest: str,
        visibility: str = "PRIVATE",
        meta: dict[str, Any] | None = None,
    ) -> None:
        now = _utc_now()
        with self._transaction() as conn:
            self._assert_epoch_current(conn, task_id, revision, epoch)
            conn.execute(
                """
                INSERT INTO artifacts (
                    artifact_id, task_id, revision, producer_run, kind,
                    location_ref, digest, visibility, meta_json, created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?);
                """,
                (
                    artifact_id,
                    task_id,
                    revision,
                    producer_run,
                    kind,
                    location_ref,
                    digest,
                    visibility,
                    json.dumps(meta or {}, ensure_ascii=False),
                    now,
                ),
            )

    def find_reusable_run(self, *, task_id: str, operation_key: str) -> dict[str, Any] | None:
        """Look up a completed step run within the SAME task matching operation_key."""
        conn = self._connect()
        try:
            row = conn.execute(
                """
                SELECT * FROM step_runs
                WHERE task_id = ?
                  AND operation_key = ?
                  AND state IN ('DONE', 'REUSED')
                  AND result_ref IS NOT NULL
                ORDER BY started_at DESC, rowid DESC
                LIMIT 1;
                """,
                (task_id, operation_key),
            ).fetchone()
            return dict(row) if row is not None else None
        finally:
            conn.close()

    def find_runs_depending_on(
        self, *, task_id: str, input_kind: str, input_ref: str, current_digest: str
    ) -> list[dict[str, Any]]:
        """Find runs in this task whose recorded dependency digest no longer matches current_digest.

        Directly supports V3.0 Section 10.2 ('缺失也有依赖'): when input_kind='DIRECTORY'
        and the directory manifest digest changes, all prior listing/matching runs are flagged.
        """
        conn = self._connect()
        try:
            rows = conn.execute(
                """
                SELECT sr.run_id, sr.revision, sr.plan_version, sr.step_id, sr.result_ref,
                       d.input_kind, d.input_ref, d.input_digest
                FROM dependencies d
                JOIN step_runs sr ON sr.run_id = d.run_id
                WHERE sr.task_id = ?
                  AND d.input_kind = ?
                  AND d.input_ref = ?
                  AND d.input_digest != ?;
                """,
                (task_id, input_kind, input_ref, current_digest),
            ).fetchall()
            return [dict(r) for r in rows]
        finally:
            conn.close()

    # --- Effects & Crash Reconciliation State Machine (V3.0 Section 12.2-12.3) ---

    def prepare_effect(
        self,
        *,
        effect_key: str,
        task_id: str,
        revision: int,
        epoch: int,
        purpose: str,
        payload_digest: str,
        target_ref: str,
        stage_ref: str,
        expected_manifest_digest: str,
        verification_ref: str,
    ) -> dict[str, Any]:
        """Persist PREPARED intent before any side effect occurs."""
        now = _utc_now()
        with self._transaction() as conn:
            self._assert_epoch_current(conn, task_id, revision, epoch)
            existing = conn.execute(
                "SELECT * FROM effects WHERE effect_key = ?;", (effect_key,)
            ).fetchone()
            if existing is not None:
                if existing["payload_digest"] != payload_digest:
                    raise EffectConflictError(
                        f"Effect {effect_key} already exists with a different payload digest."
                    )
                if existing["state"] == EffectState.VERIFIED.value:
                    return dict(existing)
                if existing["state"] not in {
                    EffectState.NOT_APPLIED.value,
                    EffectState.PREPARED.value,
                }:
                    raise EffectConflictError(
                        f"Effect {effect_key} is {existing['state']}; cannot transition to PREPARED."
                    )
                # NOT_APPLIED -> PREPARED retry with same effect_key & payload
                conn.execute(
                    """
                    UPDATE effects
                    SET state = ?, stage_ref = ?, last_epoch = ?, updated_at = ?
                    WHERE effect_key = ?;
                    """,
                    (EffectState.PREPARED.value, stage_ref, epoch, now, effect_key),
                )
            else:
                try:
                    conn.execute(
                        """
                        INSERT INTO effects (
                            effect_key, task_id, revision, purpose, payload_digest,
                            target_ref, stage_ref, expected_manifest_digest,
                            verification_ref, state, attempt_count, last_epoch, updated_at
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?);
                        """,
                        (
                            effect_key,
                            task_id,
                            revision,
                            purpose,
                            payload_digest,
                            target_ref,
                            stage_ref,
                            expected_manifest_digest,
                            verification_ref,
                            EffectState.PREPARED.value,
                            epoch,
                            now,
                        ),
                    )
                except sqlite3.IntegrityError as exc:
                    raise EffectConflictError(
                        f"Duplicate publish effect for ({task_id}, r{revision}, {purpose})."
                    ) from exc

            row = conn.execute(
                "SELECT * FROM effects WHERE effect_key = ?;", (effect_key,)
            ).fetchone()
            assert row is not None
            return dict(row)

    def transition_effect(
        self,
        *,
        effect_key: str,
        to_state: EffectState,
        epoch: int | None = None,
        receipt: dict[str, Any] | None = None,
        require_epoch_check: bool = True,
    ) -> dict[str, Any]:
        """Atomically transition an effect state following the strict reconciliation state machine."""
        now = _utc_now()
        with self._transaction() as conn:
            row = conn.execute(
                "SELECT * FROM effects WHERE effect_key = ?;", (effect_key,)
            ).fetchone()
            if row is None:
                raise KeyError(f"Effect not found: {effect_key}")

            if require_epoch_check:
                if epoch is None:
                    raise StaleEpochError("epoch is required when require_epoch_check=True.")
                self._assert_epoch_current(conn, row["task_id"], int(row["revision"]), epoch)

            current_state = EffectState(row["state"])
            if to_state not in _ALLOWED_EFFECT_TRANSITIONS[current_state]:
                raise EffectConflictError(
                    f"Illegal effect transition for {effect_key}: {current_state.value} -> {to_state.value}"
                )

            attempt_inc = 1 if to_state == EffectState.IN_FLIGHT else 0
            conn.execute(
                """
                UPDATE effects
                SET state = ?,
                    attempt_count = attempt_count + ?,
                    last_epoch = COALESCE(?, last_epoch),
                    receipt_json = COALESCE(?, receipt_json),
                    updated_at = ?
                WHERE effect_key = ?;
                """,
                (
                    to_state.value,
                    attempt_inc,
                    epoch,
                    json.dumps(receipt, ensure_ascii=False) if receipt is not None else None,
                    now,
                    effect_key,
                ),
            )
            updated = conn.execute(
                "SELECT * FROM effects WHERE effect_key = ?;", (effect_key,)
            ).fetchone()
            assert updated is not None
            return dict(updated)

    def list_uncertain_effects(self, task_id: str | None = None) -> list[dict[str, Any]]:
        """List effects in IN_FLIGHT / UNKNOWN / RECONCILING state for startup crash recovery."""
        conn = self._connect()
        try:
            if task_id is None:
                rows = conn.execute(
                    """
                    SELECT * FROM effects
                    WHERE state IN ('IN_FLIGHT', 'UNKNOWN', 'RECONCILING')
                    ORDER BY updated_at ASC;
                    """
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT * FROM effects
                    WHERE task_id = ? AND state IN ('IN_FLIGHT', 'UNKNOWN', 'RECONCILING')
                    ORDER BY updated_at ASC;
                    """,
                    (task_id,),
                ).fetchall()
            return [dict(r) for r in rows]
        finally:
            conn.close()
