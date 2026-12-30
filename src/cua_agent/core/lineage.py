"""Deterministic operation_key computation and data-lineage cache verification (V3.0 Section 10.2-10.3)."""

from __future__ import annotations

import hashlib
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from cua_agent.storage.repo import TaskRepository


def canonical_digest(payload: Any) -> str:
    """Stable SHA-256 over canonical JSON (sorted keys, exact decimal strings, preserved list order)."""
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode(
        "utf-8"
    )
    return hashlib.sha256(raw).hexdigest()


def compute_operation_key(
    *,
    tool_name: str,
    tool_version: str,
    normalized_arguments: dict[str, Any],
    ordered_input_digests: list[str],
    directory_manifest_digest: str | None = None,
    relevant_constraints: dict[str, Any] | None = None,
    ruleset_version: str | None = None,
    template_version: str | None = None,
) -> str:
    """Compute a revision-agnostic operation_key so unchanged steps reuse cleanly across r1 -> r2 -> r3.

    Notice that `revision` and `step_id` are deliberately EXCLUDED per V3.0 Section 10.3.
    """
    material = {
        "tool_name": tool_name,
        "tool_version": tool_version,
        "normalized_arguments": normalized_arguments,
        "ordered_input_digests": ordered_input_digests,
        "directory_manifest_digest": directory_manifest_digest,
        "relevant_constraints": relevant_constraints or {},
        "ruleset_version": ruleset_version,
        "template_version": template_version,
    }
    return canonical_digest(material)


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


@dataclass(frozen=True)
class CacheLookupResult:
    hit: bool
    reason: str
    source_run_id: str | None = None
    source_revision: int | None = None
    artifact_ref: str | None = None
    payload: Any = None


def lookup_verified_cache(
    repo: TaskRepository,
    *,
    task_id: str,
    operation_key: str,
    artifact_store_dir: Path,
    enable_cache: bool = True,
) -> CacheLookupResult:
    """Prove whether a prior step result can safely be reused.

    Per V3.0 Section 10.3 & 15.7:
    - Never returns a hit if enable_cache=False (Group B-full ablation).
    - Never trusts DB alone: verifies the artifact file still exists on disk and its SHA-256
      matches the recorded digest; if missing/corrupted, forces recompute!
    """
    if not enable_cache:
        return CacheLookupResult(hit=False, reason="CACHE_DISABLED_B_FULL")

    run = repo.find_reusable_run(task_id=task_id, operation_key=operation_key)
    if run is None or not run.get("result_ref"):
        return CacheLookupResult(hit=False, reason="OPERATION_KEY_MISS")

    artifact_id = str(run["result_ref"])
    conn = repo._connect()
    try:
        art = conn.execute(
            "SELECT * FROM artifacts WHERE artifact_id = ? AND task_id = ?;",
            (artifact_id, task_id),
        ).fetchone()
    finally:
        conn.close()

    if art is None:
        return CacheLookupResult(hit=False, reason="ARTIFACT_RECORD_MISSING")

    art_path = artifact_store_dir / art["location_ref"]
    if not art_path.exists():
        # V3.0 Section 15.7: cache file deleted on disk -> MUST recompute, never fake a hit!
        return CacheLookupResult(hit=False, reason="ARTIFACT_FILE_MISSING_ON_DISK")

    actual_digest = _sha256_file(art_path)
    if actual_digest != art["digest"]:
        return CacheLookupResult(hit=False, reason="ARTIFACT_DIGEST_MISMATCH")

    payload = json.loads(art_path.read_text(encoding="utf-8"))
    return CacheLookupResult(
        hit=True,
        reason="INPUTS_AND_CONSTRAINTS_UNCHANGED",
        source_run_id=str(run["run_id"]),
        source_revision=int(run["revision"]),
        artifact_ref=artifact_id,
        payload=payload,
    )
