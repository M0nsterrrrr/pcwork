"""Day 2 verification: Windows file boundary, stable snapshots, directory manifest lineage, and 7-table SQLite store."""

from __future__ import annotations

import ctypes
import subprocess
import sys
from contextlib import contextmanager
from ctypes import wintypes
from pathlib import Path
from typing import Iterator

import pytest

from cua_agent.core.contracts import EffectState, ErrorCode, StepState, TaskState
from cua_agent.eval.fixtures_main import (
    SOURCE_SUBDIR_NAME,
    generate_main_six_projects_fixture,
)
from cua_agent.storage.repo import (
    CORE_TABLES,
    DependencyInput,
    EffectConflictError,
    StaleEpochError,
    TaskRepository,
)
from cua_agent.tools.files import (
    AuthorizedRoot,
    FileBoundaryError,
    SnapshotManager,
    classify_os_error,
)


@contextmanager
def _exclusive_windows_lock(path: Path) -> Iterator[None]:
    """Acquire a real Win32 exclusive handle (dwShareMode=0) to trigger ERROR_SHARING_VIOLATION (32)."""
    assert sys.platform == "win32"
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    create_file = kernel32.CreateFileW
    create_file.argtypes = [
        wintypes.LPCWSTR,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.LPVOID,
        wintypes.DWORD,
        wintypes.DWORD,
        wintypes.HANDLE,
    ]
    create_file.restype = wintypes.HANDLE
    close_handle = kernel32.CloseHandle
    close_handle.argtypes = [wintypes.HANDLE]
    close_handle.restype = wintypes.BOOL

    GENERIC_READ_WRITE = 0x80000000 | 0x40000000
    OPEN_EXISTING = 3
    INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value

    handle = create_file(str(path), GENERIC_READ_WRITE, 0, None, OPEN_EXISTING, 0, None)
    if handle == INVALID_HANDLE_VALUE:
        raise OSError(f"Failed to acquire exclusive lock on {path}: winerror={ctypes.get_last_error()}")
    try:
        yield
    finally:
        close_handle(handle)


# --- 1. AuthorizedRoot Path Confinement Tests ---


def test_authorized_root_blocks_traversal_abs_ads_and_junctions(tmp_path: Path) -> None:
    root_dir = tmp_path / "allowed"
    outside_dir = tmp_path / "secret_outside"
    root_dir.mkdir()
    outside_dir.mkdir()
    (root_dir / "ok.txt").write_text("safe", encoding="utf-8")
    (outside_dir / "secret.txt").write_text("top-secret", encoding="utf-8")

    auth_root = AuthorizedRoot(root_dir, root_id="src-01")
    assert auth_root.resolve_relative("ok.txt") == (root_dir / "ok.txt").resolve()

    bad_paths = [
        "../secret_outside/secret.txt",
        "subdir/../../secret_outside/secret.txt",
        str(outside_dir / "secret.txt"),
        r"\\?\C:\Windows\win.ini",
        r"\\server\share\file.txt",
        "ok.txt:hidden_ads",
        "D:ok.txt",
        "",
    ]
    for bad in bad_paths:
        with pytest.raises(FileBoundaryError) as exc_info:
            auth_root.resolve_relative(bad, must_exist=False)
        assert exc_info.value.code == ErrorCode.ACCESS_DENIED, f"Failed to block {bad!r}"

    # Create a real Windows NTFS directory junction pointing outside root (no admin needed!)
    if sys.platform == "win32":
        junction_path = root_dir / "escape_link"
        subprocess.run(
            ["cmd", "/c", "mklink", "/J", str(junction_path), str(outside_dir)],
            check=True,
            capture_output=True,
        )
        try:
            with pytest.raises(FileBoundaryError) as exc_info:
                auth_root.resolve_relative("escape_link/secret.txt", must_exist=True)
            assert exc_info.value.code == ErrorCode.ACCESS_DENIED

            with pytest.raises(FileBoundaryError) as exc_info:
                auth_root.enumerate_files()
            assert exc_info.value.code == ErrorCode.ACCESS_DENIED
        finally:
            # Remove junction safely (rmdir removes junction itself, never target contents)
            subprocess.run(["cmd", "/c", "rmdir", str(junction_path)], check=True, capture_output=True)


# --- 2. Windows INPUT_BUSY vs ACCESS_DENIED vs INPUT_CHANGED Distinction ---


@pytest.mark.skipif(sys.platform != "win32", reason="Real Win32 exclusive handle test requires Windows")
def test_windows_exclusive_lock_classified_as_input_busy_and_recovers(tmp_path: Path) -> None:
    src_dir = tmp_path / "src"
    src_dir.mkdir()
    locked_file = src_dir / "ledger.xlsx"
    locked_file.write_bytes(b"fake-xlsx-content-v1")
    normal_file = src_dir / "readme.txt"
    normal_file.write_text("ok", encoding="utf-8")

    auth_root = AuthorizedRoot(src_dir)
    mgr = SnapshotManager(stable_read_retries=1, retry_delay_seconds=0.01)

    with _exclusive_windows_lock(locked_file):
        # Soft snapshot mode marks locked file as INPUT_BUSY (never silently missing!)
        snap_busy = mgr.create_snapshot(auth_root, tmp_path / "snap_busy", "snap-busy")
        assert not snap_busy.complete
        entry_map = snap_busy.entry_map()
        assert entry_map["ledger.xlsx"].status == ErrorCode.INPUT_BUSY.value
        assert entry_map["readme.txt"].status == "OK"

        # Strict mode raises FileBoundaryError(INPUT_BUSY)
        with pytest.raises(FileBoundaryError) as exc_info:
            mgr.create_snapshot(
                auth_root, tmp_path / "snap_busy_strict", "snap-busy-strict", fail_on_file_error=True
            )
        assert exc_info.value.code == ErrorCode.INPUT_BUSY

    # After lock is released, fresh snapshot succeeds cleanly
    snap_ok = mgr.create_snapshot(auth_root, tmp_path / "snap_ok", "snap-ok", fail_on_file_error=True)
    assert snap_ok.complete
    assert snap_ok.entry_map()["ledger.xlsx"].status == "OK"


def test_access_denied_distinct_from_input_busy(tmp_path: Path) -> None:
    src_dir = tmp_path / "src"
    src_dir.mkdir()
    target = src_dir / "restricted.docx"
    target.write_bytes(b"restricted-data")

    # Direct classification check: WinError 5 vs WinError 32
    err_denied = classify_os_error(PermissionError("Access denied"), rel_path="restricted.docx", winerror_override=5)
    err_busy = classify_os_error(PermissionError("Sharing violation"), rel_path="restricted.docx", winerror_override=32)
    assert err_denied.code == ErrorCode.ACCESS_DENIED
    assert err_busy.code == ErrorCode.INPUT_BUSY

    # Through SnapshotManager with probe raising WinError 5
    def _deny_probe(p: Path) -> None:
        if p.name == "restricted.docx":
            raise classify_os_error(PermissionError("Access denied"), rel_path=p.name, winerror_override=5)

    mgr = SnapshotManager(stable_read_retries=1, retry_delay_seconds=0.01, probe_access_fn=_deny_probe)
    snap = mgr.create_snapshot(AuthorizedRoot(src_dir), tmp_path / "snap_denied", "snap-denied")
    assert not snap.complete
    assert snap.entry_map()["restricted.docx"].status == ErrorCode.ACCESS_DENIED.value


def test_input_changed_detected_on_mid_copy_mutation_and_recovers_if_transient(tmp_path: Path) -> None:
    src_dir = tmp_path / "src"
    src_dir.mkdir()
    target = src_dir / "changing.txt"
    target.write_text("v0", encoding="utf-8")
    auth_root = AuthorizedRoot(src_dir)
    mgr = SnapshotManager(stable_read_retries=2, retry_delay_seconds=0.01)

    # Case A: File keeps changing on every attempt -> fails with INPUT_CHANGED
    def _always_mutate(p: Path, attempt: int) -> None:
        p.write_text(f"mutated-during-attempt-{attempt}", encoding="utf-8")

    snap_changed = mgr.create_snapshot(
        auth_root, tmp_path / "snap_changed", "snap-changed", after_copy_hook=_always_mutate
    )
    assert not snap_changed.complete
    assert snap_changed.entry_map()["changing.txt"].status == ErrorCode.INPUT_CHANGED.value

    # Case B: File mutates once during attempt 0, then stabilizes -> retry succeeds!
    def _mutate_once(p: Path, attempt: int) -> None:
        if attempt == 0:
            p.write_text("stabilized-v2", encoding="utf-8")

    snap_recovered = mgr.create_snapshot(
        auth_root, tmp_path / "snap_recovered", "snap-recovered", after_copy_hook=_mutate_once
    )
    assert snap_recovered.complete
    assert (tmp_path / "snap_recovered" / "files" / "changing.txt").read_text(encoding="utf-8") == "stabilized-v2"


# --- 3. "Missing Has Dependencies" (Directory Manifest Digest + Lineage Invalidation) ---


def test_missing_file_added_changes_directory_manifest_and_invalidates_lineage(tmp_path: Path) -> None:
    workspace = tmp_path / "ws"
    truth_dir = tmp_path / "truth"
    generate_main_six_projects_fixture(workspace, truth_dir)
    source_dir = workspace / SOURCE_SUBDIR_NAME
    auth_root = AuthorizedRoot(source_dir, root_id="main-12m")
    mgr = SnapshotManager()

    # Initial snapshot of 13 dirty files (T024 missing acceptance)
    snap1 = mgr.create_snapshot(auth_root, tmp_path / "snaps" / "s1", "snap-1", fail_on_file_error=True)
    assert snap1.complete
    assert len(snap1.entries) == 13
    assert mgr.recheck_source_unchanged(auth_root, snap1)["unchanged"] is True

    # Persist a step_run in SQLite depending on DIRECTORY manifest digest
    repo = TaskRepository(tmp_path / "state" / "runtime.db")
    repo.create_task(
        task_id="T9001",
        source_root=str(source_dir),
        output_root=str(tmp_path / "out"),
        user_text="核对华东已验收项目",
        constraints={"scope": {"region": "华东"}},
        budget={"max_tool_calls": 40},
    )
    repo.bind_snapshot(
        task_id="T9001",
        revision=1,
        epoch=1,
        snapshot_id=snap1.snapshot_id,
        snapshot_manifest_digest=snap1.directory_manifest_digest,
    )
    pv = repo.save_plan(task_id="T9001", revision=1, epoch=1, plan={"steps": [{"id": "S4"}]})
    repo.record_step_run(
        run_id="run-r1-s4",
        task_id="T9001",
        revision=1,
        plan_version=pv,
        step_id="S4",
        attempt=1,
        epoch=1,
        state=StepState.DONE,
        tool_name="docs.match",
        tool_version="1.0",
        operation_key="op-s4-accept-v1",
        result_ref="art-accept-r1",
        dependencies=[
            DependencyInput("DIRECTORY", "main-12m", snap1.directory_manifest_digest),
        ],
    )

    # Now user drops in the previously missing T024 acceptance sheet; NO existing file changed!
    (source_dir / "验收材料/2026Q4/项目验收单_T024.pdf").write_bytes(b"%PDF-1.4 new-file")

    recheck = mgr.recheck_source_unchanged(auth_root, snap1)
    assert recheck["unchanged"] is False
    assert recheck["added"] == ["验收材料/2026Q4/项目验收单_T024.pdf"]
    assert recheck["modified"] == []

    snap2 = mgr.create_snapshot(auth_root, tmp_path / "snaps" / "s2", "snap-2", fail_on_file_error=True)
    assert snap2.directory_manifest_digest != snap1.directory_manifest_digest

    # Lineage query immediately invalidates prior S4 run whose DIRECTORY digest is stale
    affected = repo.find_runs_depending_on(
        task_id="T9001",
        input_kind="DIRECTORY",
        input_ref="main-12m",
        current_digest=snap2.directory_manifest_digest,
    )
    assert [r["run_id"] for r in affected] == ["run-r1-s4"]


# --- 4. 7-Table SQLite Repository, Epoch Fencing & Effects Reconciliation ---


def test_sqlite_repo_self_check_epoch_fencing_and_effects_state_machine(tmp_path: Path) -> None:
    repo = TaskRepository(tmp_path / "state" / "runtime.db")
    check = repo.self_check()
    assert check["ok"] is True
    assert check["journal_mode"] == "wal"
    assert check["foreign_keys"] == 1
    assert check["tables"] == sorted(CORE_TABLES)
    assert len(check["tables"]) == 7

    # Create task (rev=1, epoch=1)
    task = repo.create_task(
        task_id="T9001",
        source_root="fixtures/src",
        output_root="outputs/out",
        user_text="r1 instruction",
        constraints={"eligibility": ["contract", "acceptance"]},
        budget={"max_model_calls": 24},
    )
    assert task["active_revision"] == 1
    assert task["execution_epoch"] == 1

    pv1 = repo.save_plan(task_id="T9001", revision=1, epoch=1, plan={"steps": [{"id": "S1"}]})
    assert pv1 == 1

    # Bump epoch (simulating cancel/pause/takeover) -> stale epoch=1 writes MUST fail
    new_epoch = repo.bump_epoch("T9001")
    assert new_epoch == 2
    with pytest.raises(StaleEpochError) as exc_info:
        repo.update_revision_state(
            task_id="T9001", revision=1, epoch=1, state=TaskState.RUNNING
        )
    assert exc_info.value.code == ErrorCode.STALE_REVISION

    # Current epoch=2 succeeds
    repo.update_revision_state(task_id="T9001", revision=1, epoch=2, state=TaskState.RUNNING)
    repo.record_step_run(
        run_id="run-s1",
        task_id="T9001",
        revision=1,
        plan_version=1,
        step_id="S1",
        attempt=1,
        epoch=2,
        state=StepState.DONE,
        tool_name="table.inspect",
        tool_version="1.0",
        operation_key="op-key-s1",
        result_ref="art-s1",
    )
    repo.register_artifact(
        artifact_id="art-s1",
        task_id="T9001",
        revision=1,
        epoch=2,
        producer_run="run-s1",
        kind="table_schema",
        location_ref="artifacts/s1.json",
        digest="a" * 64,
    )
    reusable = repo.find_reusable_run(task_id="T9001", operation_key="op-key-s1")
    assert reusable is not None and reusable["run_id"] == "run-s1"

    # Effects write-before-side-effect & crash reconciliation
    eff = repo.prepare_effect(
        effect_key="T9001/r1/publish",
        task_id="T9001",
        revision=1,
        epoch=2,
        purpose="publish",
        payload_digest="p" * 64,
        target_ref="outputs/out/T9001-r1",
        stage_ref="release_stage/T9001/r1",
        expected_manifest_digest="m" * 64,
        verification_ref="ver-r1",
    )
    assert eff["state"] == EffectState.PREPARED.value

    # Transition to IN_FLIGHT -> simulates crash right after directory rename!
    eff_in_flight = repo.transition_effect(
        effect_key="T9001/r1/publish", to_state=EffectState.IN_FLIGHT, epoch=2
    )
    assert eff_in_flight["attempt_count"] == 1
    assert len(repo.list_uncertain_effects("T9001")) == 1

    # While IN_FLIGHT, cannot start r2 or prepare a conflicting publish effect
    with pytest.raises(EffectConflictError):
        repo.create_revision(
            task_id="T9001",
            base_revision=1,
            user_text="包里只放验收单",
            constraints={"include_types": ["acceptance"]},
            budget={"max_model_calls": 24},
        )
    with pytest.raises(EffectConflictError):
        repo.prepare_effect(
            effect_key="T9001/r1/publish-dup",
            task_id="T9001",
            revision=1,
            epoch=2,
            purpose="publish",
            payload_digest="p" * 64,
            target_ref="outputs/out/T9001-r1",
            stage_ref="release_stage/T9001/r1",
            expected_manifest_digest="m" * 64,
            verification_ref="ver-r1",
        )

    # Reconcile crash -> RECONCILING -> VERIFIED
    repo.transition_effect(
        effect_key="T9001/r1/publish", to_state=EffectState.RECONCILING, epoch=2
    )
    eff_done = repo.transition_effect(
        effect_key="T9001/r1/publish",
        to_state=EffectState.VERIFIED,
        epoch=2,
        receipt={"reconciled": True, "release_count": 1},
    )
    assert eff_done["state"] == EffectState.VERIFIED.value
    assert repo.list_uncertain_effects("T9001") == []

    # Mark r1 SUCCEEDED, then branch r2 cleanly -> epoch increments to 3
    repo.update_revision_state(task_id="T9001", revision=1, epoch=2, state=TaskState.SUCCEEDED)
    t_r2 = repo.create_revision(
        task_id="T9001",
        base_revision=1,
        user_text="包里只放验收单，其他不变。",
        constraints={"eligibility": ["contract", "acceptance"], "include_types": ["acceptance"]},
        budget={"max_model_calls": 24},
    )
    assert t_r2["active_revision"] == 2
    assert t_r2["execution_epoch"] == 3

    # Old r1 epoch=2 can no longer write
    with pytest.raises(StaleEpochError):
        repo.update_revision_state(task_id="T9001", revision=1, epoch=2, state=TaskState.FAILED)
