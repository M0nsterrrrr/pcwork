"""Windows same-volume non-overwriting publisher & crash reconciler (V3.0 Section 12.2-12.3).

Core guarantees:
1. Write-before-side-effect: PREPARED -> IN_FLIGHT persisted BEFORE calling MoveFileExW.
2. Windows MoveFileExW with dwFlags=0 (NO MOVEFILE_REPLACE_EXISTING, NO MOVEFILE_COPY_ALLOWED):
   - Atomic same-volume directory rename
   - Never overwrites an existing target directory
   - Rejects cross-volume publishing cleanly
3. Readback verification of the published directory & manifest SHA-256 before committing VERIFIED.
4. Startup crash reconciliation (`reconcile_effect`):
   - If crash happened AFTER MoveFileExW and BEFORE DB VERIFIED commit, reconciler inspects
     the final target directory, verifies manifest + all files + ZIP CRC, and commits VERIFIED
     with release_count=1 (ZERO duplicate publish!).
   - If target exists with mismatched content -> marks CONFLICT (MANUAL_REVIEW, never overwrites).
"""

from __future__ import annotations

import ctypes
import hashlib
import json
import os
import re
import sys
import zipfile
from ctypes import wintypes

from pydantic import ValidationError
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

from cua_agent.core.contracts import (
    ARCHIVE_FILENAME,
    MANIFEST_FILENAME,
    REQUIRED_DELIVERABLE_FILES,
    DeliveryManifest,
    EffectState,
    ErrorCode,
    VerificationReport,
)
from cua_agent.storage.repo import TaskRepository
from cua_agent.tools.files import AuthorizedRoot, SnapshotManager, SnapshotManifest


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class PublishError(Exception):
    def __init__(self, code: ErrorCode, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


def same_volume(path_a: Path, path_b: Path) -> bool:
    """Verify two paths live on the exact same filesystem volume (required for atomic MoveFileExW)."""
    a = path_a.resolve()
    b = path_b.resolve()
    if sys.platform == "win32":
        if a.drive.lower() != b.drive.lower():
            return False
    return os.stat(a).st_dev == os.stat(b).st_dev


def move_dir_no_overwrite(src_dir: Path, dst_dir: Path) -> None:
    """Atomically move src_dir to dst_dir on the same volume, refusing overwrite.

    On Windows, calls Win32 MoveFileExW(src, dst, 0) with neither
    MOVEFILE_REPLACE_EXISTING (0x1) nor MOVEFILE_COPY_ALLOWED (0x2).
    """
    if dst_dir.exists():
        raise PublishError(
            ErrorCode.EFFECT_UNKNOWN,
            f"Publish target already exists (overwrite strictly forbidden): {dst_dir}",
        )
    if not same_volume(src_dir, dst_dir.parent):
        raise PublishError(
            ErrorCode.POLICY_DENIED,
            f"Stage directory {src_dir} and output directory {dst_dir.parent} must be on the same local volume.",
        )

    if sys.platform == "win32":
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        move_file_ex = kernel32.MoveFileExW
        move_file_ex.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
        move_file_ex.restype = wintypes.BOOL

        # dwFlags = 0 -> same volume ONLY, forbid replacing existing target!
        ok = move_file_ex(str(src_dir), str(dst_dir), 0)
        if not ok:
            err = ctypes.get_last_error()
            raise PublishError(
                ErrorCode.EFFECT_UNKNOWN,
                f"Win32 MoveFileExW failed with error code {err}: {src_dir} -> {dst_dir}",
            )
    else:
        os.rename(src_dir, dst_dir)


def readback_verify_directory(target_dir: Path, expected_manifest_digest: str) -> tuple[bool, dict[str, Any]]:
    """Independently read back target_dir on disk and verify manifest SHA-256 + all listed files + ZIP CRC."""
    if not target_dir.exists() or not target_dir.is_dir():
        return False, {"reason": "TARGET_MISSING"}

    manifest_path = target_dir / MANIFEST_FILENAME
    if not manifest_path.exists():
        return False, {"reason": "MANIFEST_MISSING"}

    actual_manifest_digest = _sha256_file(manifest_path)
    if actual_manifest_digest != expected_manifest_digest:
        return False, {
            "reason": "MANIFEST_DIGEST_MISMATCH",
            "expected": expected_manifest_digest,
            "actual": actual_manifest_digest,
        }

    try:
        manifest = DeliveryManifest.model_validate(json.loads(manifest_path.read_text(encoding="utf-8")))
    except (OSError, json.JSONDecodeError, ValidationError) as exc:
        return False, {"reason": "MANIFEST_INVALID", "error": str(exc)}

    expected_names = {entry.name for entry in manifest.files} | {MANIFEST_FILENAME}
    present = {p.name for p in target_dir.iterdir() if p.is_file()}
    if present != expected_names:
        return False, {"reason": "FILES_MISMATCH", "present": sorted(present), "expected": sorted(expected_names)}

    for entry in manifest.files:
        fpath = target_dir / entry.name
        if not fpath.exists() or _sha256_file(fpath) != entry.digest:
            return False, {"reason": "DELIVERABLE_DIGEST_MISMATCH", "file": entry.name}

    zip_path = target_dir / ARCHIVE_FILENAME
    if zip_path.exists():
        try:
            with zipfile.ZipFile(zip_path, mode="r") as zf:
                if zf.testzip() is not None:
                    return False, {"reason": "ZIP_CRC_ERROR"}
                actual_members = {i.filename for i in zf.infolist() if not i.is_dir()}
                expected_members = {m.name for m in manifest.archive_members}
                if actual_members != expected_members:
                    return False, {
                        "reason": "ZIP_MEMBERS_MISMATCH",
                        "actual": sorted(actual_members),
                        "expected": sorted(expected_members),
                    }
                for member in manifest.archive_members:
                    actual_member_digest = hashlib.sha256(zf.read(member.name)).hexdigest()
                    if actual_member_digest != member.digest:
                        return False, {"reason": "ZIP_MEMBER_DIGEST_MISMATCH", "member": member.name}
        except (OSError, zipfile.BadZipFile, KeyError) as exc:
            return False, {"reason": "ZIP_READBACK_ERROR", "error": str(exc)}

    return True, {"manifest_digest": actual_manifest_digest, "file_count": len(present)}


@dataclass(frozen=True)
class PublishReceipt:
    effect_key: str
    state: EffectState
    target_dir: Path
    manifest_digest: str
    reconciled: bool = False
    attempt_count: int = 1


class SafePublisher:
    """Executes write-before-side-effect publish & crash recovery reconciliation."""

    def __init__(
        self,
        repo: TaskRepository,
        snapshot_manager: SnapshotManager | None = None,
    ) -> None:
        self.repo = repo
        self.snapshot_manager = snapshot_manager or SnapshotManager()

    def publish_staged(
        self,
        *,
        task_id: str,
        revision: int,
        epoch: int,
        stage_dir: Path,
        output_root: Path,
        source_root: AuthorizedRoot,
        snapshot: SnapshotManifest,
        verification: VerificationReport,
        after_rename_hook: Callable[[Path], None] | None = None,
        targeted_source_check: bool = False,
    ) -> PublishReceipt:
        if not verification.publish_allowed or verification.status != "PASS":
            raise PublishError(
                ErrorCode.VERIFICATION_FAILED,
                f"Cannot publish without passing VerificationReport (status={verification.status}).",
            )

        # Re-check source tree has not changed since snapshot before committing side effect
        recheck = self.snapshot_manager.recheck_source_unchanged(
            source_root, snapshot, targeted_only=targeted_source_check
        )
        if not recheck["unchanged"]:
            raise PublishError(
                ErrorCode.INPUT_CHANGED,
                f"Source directory changed before publish: {recheck}",
            )

        if not re.fullmatch(r"[A-Za-z0-9_-]{1,64}", str(task_id or "")):
            raise PublishError(ErrorCode.ACCESS_DENIED, f"Unsafe task_id for publish: {task_id!r}")

        output_root.mkdir(parents=True, exist_ok=True)
        target_dir = (output_root / f"{task_id}-r{revision}").resolve()
        if target_dir.parent != output_root.resolve():
            raise PublishError(ErrorCode.ACCESS_DENIED, f"Publish target escapes output_root: {target_dir}")
        expected_manifest_digest = _sha256_file(stage_dir / MANIFEST_FILENAME)
        effect_key = f"{task_id}/r{revision}/publish"
        payload_digest = expected_manifest_digest

        # 1. Persist PREPARED before any OS side effect
        prepared = self.repo.prepare_effect(
            effect_key=effect_key,
            task_id=task_id,
            revision=revision,
            epoch=epoch,
            purpose="publish",
            payload_digest=payload_digest,
            target_ref=str(target_dir),
            stage_ref=str(stage_dir),
            expected_manifest_digest=expected_manifest_digest,
            verification_ref=verification.requirement,
        )
        if prepared["state"] == EffectState.VERIFIED.value:
            return PublishReceipt(
                effect_key=effect_key,
                state=EffectState.VERIFIED,
                target_dir=target_dir,
                manifest_digest=expected_manifest_digest,
                reconciled=False,
                attempt_count=int(prepared["attempt_count"]),
            )

        # 2. Mark IN_FLIGHT inside DB transaction (short transaction committed BEFORE MoveFileExW!)
        self.repo.transition_effect(
            effect_key=effect_key,
            to_state=EffectState.IN_FLIGHT,
            epoch=epoch,
        )

        # 3. Same-volume, non-overwriting atomic directory move
        try:
            move_dir_no_overwrite(stage_dir, target_dir)
        except PublishError:
            # Target may already exist or move failed -> leave for explicit reconciliation!
            self.repo.transition_effect(
                effect_key=effect_key,
                to_state=EffectState.UNKNOWN,
                epoch=epoch,
                require_epoch_check=False,
            )
            raise

        # Optional fault injection hook (e.g. simulate process crash right after MoveFileExW!)
        if after_rename_hook is not None:
            after_rename_hook(target_dir)

        # 4. Readback verification of published target on disk
        ok, details = readback_verify_directory(target_dir, expected_manifest_digest)
        if not ok:
            self.repo.transition_effect(
                effect_key=effect_key,
                to_state=EffectState.UNKNOWN,
                epoch=epoch,
                receipt={"readback_error": details},
                require_epoch_check=False,
            )
            raise PublishError(
                ErrorCode.EFFECT_UNKNOWN,
                f"Post-publish readback verification failed: {details}",
            )

        # 5. Commit VERIFIED in SQLite
        eff_final = self.repo.transition_effect(
            effect_key=effect_key,
            to_state=EffectState.VERIFIED,
            epoch=epoch,
            receipt={"verified": True, "reconciled": False, **details},
        )
        return PublishReceipt(
            effect_key=effect_key,
            state=EffectState.VERIFIED,
            target_dir=target_dir,
            manifest_digest=expected_manifest_digest,
            reconciled=False,
            attempt_count=int(eff_final["attempt_count"]),
        )

    def reconcile_effect(self, effect_key: str) -> PublishReceipt:
        """Reconcile an uncertain (IN_FLIGHT / UNKNOWN) effect on startup recovery (V3.0 Section 12.3)."""
        uncertain = [e for e in self.repo.list_uncertain_effects() if e["effect_key"] == effect_key]
        if not uncertain:
            raise KeyError(f"No uncertain effect found for {effect_key}")
        eff = uncertain[0]
        target_dir = Path(eff["target_ref"])
        stage_dir = Path(eff["stage_ref"])
        expected_digest = eff["expected_manifest_digest"]

        if eff["state"] != EffectState.RECONCILING.value:
            self.repo.transition_effect(
                effect_key=effect_key,
                to_state=EffectState.RECONCILING,
                require_epoch_check=False,
            )

        # Case 1: Target directory exists -> verify exact match vs conflict!
        if target_dir.exists():
            ok, details = readback_verify_directory(target_dir, expected_digest)
            if ok:
                updated = self.repo.transition_effect(
                    effect_key=effect_key,
                    to_state=EffectState.VERIFIED,
                    receipt={"verified": True, "reconciled": True, **details},
                    require_epoch_check=False,
                )
                return PublishReceipt(
                    effect_key=effect_key,
                    state=EffectState.VERIFIED,
                    target_dir=target_dir,
                    manifest_digest=expected_digest,
                    reconciled=True,
                    attempt_count=int(updated["attempt_count"]),
                )
            updated = self.repo.transition_effect(
                effect_key=effect_key,
                to_state=EffectState.CONFLICT,
                receipt={"conflict": True, **details},
                require_epoch_check=False,
            )
            return PublishReceipt(
                effect_key=effect_key,
                state=EffectState.CONFLICT,
                target_dir=target_dir,
                manifest_digest=expected_digest,
                reconciled=False,
                attempt_count=int(updated["attempt_count"]),
            )

        # Case 2: Target does NOT exist, but stage_dir is still completely intact -> proved NOT_APPLIED
        if stage_dir.exists():
            stage_ok, details = readback_verify_directory(stage_dir, expected_digest)
            if stage_ok:
                updated = self.repo.transition_effect(
                    effect_key=effect_key,
                    to_state=EffectState.NOT_APPLIED,
                    receipt={"not_applied": True, "stage_intact": True},
                    require_epoch_check=False,
                )
                return PublishReceipt(
                    effect_key=effect_key,
                    state=EffectState.NOT_APPLIED,
                    target_dir=target_dir,
                    manifest_digest=expected_digest,
                    reconciled=False,
                    attempt_count=int(updated["attempt_count"]),
                )

        # Case 3: Neither target nor intact stage exists -> remain UNKNOWN (MANUAL_REVIEW)
        updated = self.repo.transition_effect(
            effect_key=effect_key,
            to_state=EffectState.UNKNOWN,
            receipt={"reason": "NEITHER_TARGET_NOR_STAGE_INTACT"},
            require_epoch_check=False,
        )
        return PublishReceipt(
            effect_key=effect_key,
            state=EffectState.UNKNOWN,
            target_dir=target_dir,
            manifest_digest=expected_digest,
            reconciled=False,
            attempt_count=int(updated["attempt_count"]),
        )
