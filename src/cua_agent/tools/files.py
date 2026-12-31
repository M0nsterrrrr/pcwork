"""Authorized local file boundary, directory manifest digest, and Windows stable snapshot copy.

Implements V3.0 Sections 10.2 & 11.2 (pruned for MVP):
- Strict path confinement under an authorized root (blocks traversal, absolute paths,
  UNC/device paths, NTFS Alternate Data Streams, symlinks, and directory junctions).
- True Windows Win32 error classification distinguishing:
    * INPUT_BUSY      (ERROR_SHARING_VIOLATION=32 / ERROR_LOCK_VIOLATION=33)
    * ACCESS_DENIED   (ERROR_ACCESS_DENIED=5)
    * INPUT_CHANGED   (file modified concurrently during snapshot copy or after preview)
- Deterministic directory manifest digest so that "missing" conclusions depend on the
  complete directory listing (adding a previously missing file invalidates prior results).
"""

from __future__ import annotations

import ctypes
import hashlib
import json
import os
import stat
import sys
import time
from ctypes import wintypes
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

from cua_agent.core.contracts import ErrorCode

# Windows Win32 constants
_WIN_ERROR_ACCESS_DENIED = 5
_WIN_ERROR_SHARING_VIOLATION = 32
_WIN_ERROR_LOCK_VIOLATION = 33
_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400

_GENERIC_READ = 0x80000000
_FILE_SHARE_READ = 0x00000001
_FILE_SHARE_WRITE = 0x00000002
_FILE_SHARE_DELETE = 0x00000004
_OPEN_EXISTING = 3
_FILE_FLAG_OPEN_REPARSE_POINT = 0x00200000
_INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value


class FileBoundaryError(Exception):
    """Structured file boundary / snapshot error mapped to a V3.0 ErrorCode."""

    def __init__(
        self,
        code: ErrorCode,
        message: str,
        *,
        rel_path: str | None = None,
        winerror: int | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.rel_path = rel_path
        self.winerror = winerror
        self.details = details or {}


@dataclass(frozen=True)
class SnapshotFileEntry:
    rel_path: str
    status: str  # "OK" | ErrorCode value
    size_bytes: int | None = None
    sha256: str | None = None
    mtime_ns: int | None = None
    snapshot_rel_path: str | None = None
    error_message: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "rel_path": self.rel_path,
            "status": self.status,
            "size_bytes": self.size_bytes,
            "sha256": self.sha256,
            "mtime_ns": self.mtime_ns,
            "snapshot_rel_path": self.snapshot_rel_path,
            "error_message": self.error_message,
        }


@dataclass(frozen=True)
class SnapshotManifest:
    snapshot_id: str
    source_root_id: str
    snapshot_dir: Path
    created_at_utc: str
    complete: bool
    directory_manifest_digest: str
    entries: list[SnapshotFileEntry] = field(default_factory=list)

    @property
    def ok_entries(self) -> list[SnapshotFileEntry]:
        return [e for e in self.entries if e.status == "OK"]

    @property
    def error_entries(self) -> list[SnapshotFileEntry]:
        return [e for e in self.entries if e.status != "OK"]

    def entry_map(self) -> dict[str, SnapshotFileEntry]:
        return {e.rel_path: e for e in self.entries}

    def to_dict(self) -> dict[str, Any]:
        return {
            "snapshot_id": self.snapshot_id,
            "source_root_id": self.source_root_id,
            "created_at_utc": self.created_at_utc,
            "complete": self.complete,
            "directory_manifest_digest": self.directory_manifest_digest,
            "file_count": len(self.entries),
            "ok_count": len(self.ok_entries),
            "error_count": len(self.error_entries),
            "entries": [e.to_dict() for e in self.entries],
        }


def _canonical_json_bytes(obj: Any) -> bytes:
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode(
        "utf-8"
    )


def compute_directory_manifest_digest(entries: list[SnapshotFileEntry]) -> str:
    """Compute stable SHA-256 over the full sorted directory listing + file digests.

    Because every present file (and its status/digest) is included in canonical order,
    any addition, deletion, or content change alters this digest and invalidates prior
    'missing file' conclusions.
    """
    canonical_rows = [
        {
            "rel_path": e.rel_path,
            "status": e.status,
            "size_bytes": e.size_bytes,
            "sha256": e.sha256,
        }
        for e in sorted(entries, key=lambda x: x.rel_path)
    ]
    return hashlib.sha256(_canonical_json_bytes(canonical_rows)).hexdigest()


def _is_reparse_point(path: Path) -> bool:
    """Detect symlinks, NTFS directory junctions, and mount points without following them."""
    try:
        st = os.lstat(path)
    except OSError:
        return False
    if stat.S_ISLNK(st.st_mode):
        return True
    file_attrs = getattr(st, "st_file_attributes", 0)
    if file_attrs & _FILE_ATTRIBUTE_REPARSE_POINT:
        return True
    return False


def _probe_windows_read_access(path: Path) -> None:
    """Probe compatible read-only access via Win32 CreateFileW to distinguish busy vs access denied.

    Uses FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE so we never break or
    preempt another app's compatible handle, while accurately capturing:
    - ERROR_SHARING_VIOLATION (32) / ERROR_LOCK_VIOLATION (33) -> INPUT_BUSY
    - ERROR_ACCESS_DENIED (5) -> ACCESS_DENIED
    """
    if sys.platform != "win32":
        return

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

    handle = create_file(
        str(path),
        _GENERIC_READ,
        _FILE_SHARE_READ | _FILE_SHARE_WRITE | _FILE_SHARE_DELETE,
        None,
        _OPEN_EXISTING,
        _FILE_FLAG_OPEN_REPARSE_POINT,
        None,
    )
    if handle == _INVALID_HANDLE_VALUE:
        err = ctypes.get_last_error()
        raise classify_os_error(OSError(None, os.strerror(err) if err < 100 else "", str(path), err), rel_path=path.name, winerror_override=err)

    close_handle(handle)


def classify_os_error(
    exc: OSError,
    *,
    rel_path: str | None = None,
    winerror_override: int | None = None,
) -> FileBoundaryError:
    """Map OS / Win32 errors cleanly into V3.0 ErrorCodes."""
    winerr = winerror_override if winerror_override is not None else getattr(exc, "winerror", None)
    if winerr in (_WIN_ERROR_SHARING_VIOLATION, _WIN_ERROR_LOCK_VIOLATION):
        return FileBoundaryError(
            ErrorCode.INPUT_BUSY,
            f"文件正在被独占使用，请保存并关闭后重试：{rel_path or ''}",
            rel_path=rel_path,
            winerror=winerr,
        )
    if winerr == _WIN_ERROR_ACCESS_DENIED or isinstance(exc, PermissionError):
        return FileBoundaryError(
            ErrorCode.ACCESS_DENIED,
            f"当前账户没有读取该文件的权限：{rel_path or ''}",
            rel_path=rel_path,
            winerror=winerr,
        )
    return FileBoundaryError(
        ErrorCode.ACCESS_DENIED,
        f"无法读取文件（{exc}）：{rel_path or ''}",
        rel_path=rel_path,
        winerror=winerr,
    )


_IGNORED_DIR_NAMES: frozenset[str] = frozenset(
    {
        ".venv",
        "venv",
        ".git",
        "__pycache__",
        "node_modules",
        ".pytest_cache",
        ".mypy_cache",
        ".ruff_cache",
    }
)


def _should_skip_dir(name: str) -> bool:
    return name in _IGNORED_DIR_NAMES or name.startswith(".cua_")


class AuthorizedRoot:
    """Enforces read-only or output-root path containment and rejects unsafe path tricks."""

    def __init__(self, root_path: Path, root_id: str = "source") -> None:
        resolved = root_path.resolve(strict=True)
        if not resolved.is_dir():
            raise FileBoundaryError(
                ErrorCode.ACCESS_DENIED,
                f"Authorized root is not a directory: {root_path}",
            )
        if _is_reparse_point(root_path):
            raise FileBoundaryError(
                ErrorCode.ACCESS_DENIED,
                f"Authorized root cannot be a symlink or reparse point: {root_path}",
            )
        self.root_id = root_id
        self.root_path = resolved

    def resolve_relative(self, rel_path: str, *, must_exist: bool = True) -> Path:
        """Validate a relative path string and return a safe path strictly inside root."""
        if not rel_path or not isinstance(rel_path, str):
            raise FileBoundaryError(
                ErrorCode.ACCESS_DENIED,
                "Relative path must be a non-empty string.",
                rel_path=str(rel_path),
            )

        # Reject absolute, UNC, device paths, drive letters, and NTFS Alternate Data Streams
        if (
            rel_path.startswith(("/", "\\"))
            or ":" in rel_path
            or "\x00" in rel_path
        ):
            raise FileBoundaryError(
                ErrorCode.ACCESS_DENIED,
                f"Disallowed path syntax (absolute/drive/UNC/ADS): {rel_path!r}",
                rel_path=rel_path,
            )

        normalized = rel_path.replace("\\", "/")
        parts = [p for p in normalized.split("/") if p != ""]
        _WIN_RESERVED = {
            "CON", "PRN", "AUX", "NUL",
            *(f"COM{i}" for i in range(1, 10)),
            *(f"LPT{i}" for i in range(1, 10)),
        }
        if (
            not parts
            or any(p in (".", "..") for p in parts)
            or any(p.split(".", 1)[0].upper() in _WIN_RESERVED for p in parts)
        ):
            raise FileBoundaryError(
                ErrorCode.ACCESS_DENIED,
                f"Path traversal, reserved device name, or empty segment rejected: {rel_path!r}",
                rel_path=rel_path,
            )

        # Walk component by component to reject any intermediate symlink / NTFS junction
        current = self.root_path
        for part in parts:
            current = current / part
            if current.exists() or os.path.lexists(current):
                if _is_reparse_point(current):
                    raise FileBoundaryError(
                        ErrorCode.ACCESS_DENIED,
                        f"Symlink or reparse point rejected inside authorized root: {rel_path}",
                        rel_path=rel_path,
                    )

        resolved = current.resolve(strict=must_exist)
        try:
            resolved.relative_to(self.root_path)
        except ValueError as exc:
            raise FileBoundaryError(
                ErrorCode.ACCESS_DENIED,
                f"Resolved path escapes authorized root: {rel_path}",
                rel_path=rel_path,
            ) from exc

        return resolved

    def enumerate_files(self, *, max_files: int = 500) -> list[str]:
        """Deterministically enumerate all regular non-reparse files under root as POSIX rel paths."""
        rel_paths: list[str] = []

        def _walk(directory: Path) -> None:
            try:
                with os.scandir(directory) as it:
                    entries = sorted(it, key=lambda e: e.name)
            except OSError as exc:
                rel = directory.relative_to(self.root_path).as_posix() if directory != self.root_path else "."
                raise classify_os_error(exc, rel_path=rel) from exc

            for entry in entries:
                p = Path(entry.path)
                if entry.is_dir(follow_symlinks=False) and _should_skip_dir(entry.name):
                    continue
                if _is_reparse_point(p):
                    # Refuse to follow links/junctions silently; treat as boundary violation
                    rel = p.relative_to(self.root_path).as_posix()
                    raise FileBoundaryError(
                        ErrorCode.ACCESS_DENIED,
                        f"Reparse point / symlink rejected in source directory: {rel}",
                        rel_path=rel,
                    )
                if entry.is_dir(follow_symlinks=False):
                    _walk(p)
                elif entry.is_file(follow_symlinks=False):
                    rel_paths.append(p.relative_to(self.root_path).as_posix())
                    if len(rel_paths) > max_files:
                        raise FileBoundaryError(
                            ErrorCode.POLICY_DENIED,
                            f"Input file count exceeds configured limit ({max_files}).",
                        )

        _walk(self.root_path)
        return sorted(rel_paths)


def _file_identity(st: os.stat_result) -> tuple[int, int, int, int]:
    return (st.st_dev, st.st_ino, st.st_size, st.st_mtime_ns)


def _copy_single_file_stable(
    src_path: Path,
    dst_path: Path,
    *,
    rel_path: str,
    max_single_file_bytes: int,
    retries: int = 2,
    retry_delay_seconds: float = 0.05,
    probe_access_fn: Callable[[Path], None] = _probe_windows_read_access,
    after_copy_hook: Callable[[Path, int], None] | None = None,
) -> tuple[str, int, int]:
    """Copy a file to private temp location and verify stability before/after copy.

    Returns:
        (sha256_hex, size_bytes, mtime_ns)
    """
    dst_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_dst = dst_path.with_name(dst_path.name + ".part")

    for attempt in range(retries + 1):
        try:
            probe_access_fn(src_path)
            st_before = os.stat(src_path)
            if st_before.st_size > max_single_file_bytes:
                raise FileBoundaryError(
                    ErrorCode.POLICY_DENIED,
                    f"File exceeds max single file size limit: {rel_path}",
                    rel_path=rel_path,
                )

            h = hashlib.sha256()
            copied_bytes = 0
            with src_path.open("rb") as fin, tmp_dst.open("wb") as fout:
                while True:
                    chunk = fin.read(65536)
                    if not chunk:
                        break
                    h.update(chunk)
                    fout.write(chunk)
                    copied_bytes += len(chunk)

            if after_copy_hook is not None:
                after_copy_hook(src_path, attempt)

            # Re-stat and verify content stability after copy
            st_after = os.stat(src_path)
            same_meta = (
                _file_identity(st_before) == _file_identity(st_after)
                and copied_bytes == st_after.st_size
            )

            # Also do a quick confirmation digest pass to catch same-size in-place edits
            confirm_h = hashlib.sha256()
            with src_path.open("rb") as fcheck:
                while True:
                    chunk = fcheck.read(65536)
                    if not chunk:
                        break
                    confirm_h.update(chunk)

            if same_meta and confirm_h.hexdigest() == h.hexdigest():
                os.replace(tmp_dst, dst_path)
                return h.hexdigest(), copied_bytes, st_after.st_mtime_ns

            # File mutated during copy: discard partial copy and retry if budget remains
            if tmp_dst.exists():
                tmp_dst.unlink()
            if attempt < retries:
                time.sleep(retry_delay_seconds)
                continue
            raise FileBoundaryError(
                ErrorCode.INPUT_CHANGED,
                f"文件正在更新，请保存完成后重试：{rel_path}",
                rel_path=rel_path,
            )

        except FileBoundaryError:
            if tmp_dst.exists():
                tmp_dst.unlink()
            raise
        except OSError as exc:
            if tmp_dst.exists():
                tmp_dst.unlink()
            classified = classify_os_error(exc, rel_path=rel_path)
            if classified.code == ErrorCode.INPUT_BUSY and attempt < retries:
                time.sleep(retry_delay_seconds)
                continue
            raise classified from exc

    raise FileBoundaryError(
        ErrorCode.INPUT_CHANGED,
        f"文件未达到稳定状态：{rel_path}",
        rel_path=rel_path,
    )


class SnapshotManager:
    """Creates immutable read-only input snapshots and re-checks source freshness."""

    def __init__(
        self,
        *,
        max_input_files: int = 500,
        max_single_file_mib: int = 50,
        max_total_input_mib: int = 500,
        stable_read_retries: int = 2,
        retry_delay_seconds: float = 0.05,
        probe_access_fn: Callable[[Path], None] = _probe_windows_read_access,
    ) -> None:
        self.max_input_files = max_input_files
        self.max_single_file_bytes = max_single_file_mib * 1024 * 1024
        self.max_total_input_bytes = max_total_input_mib * 1024 * 1024
        self.stable_read_retries = stable_read_retries
        self.retry_delay_seconds = retry_delay_seconds
        self.probe_access_fn = probe_access_fn

    def create_snapshot(
        self,
        source_root: AuthorizedRoot,
        snapshot_dir: Path,
        snapshot_id: str,
        *,
        fail_on_file_error: bool = False,
        after_copy_hook: Callable[[Path, int], None] | None = None,
        include_rel_paths: list[str] | None = None,
    ) -> SnapshotManifest:
        """Enumerate source_root (or explicit include_rel_paths) and copy files into private snapshot_dir."""
        if snapshot_dir.exists():
            raise FileBoundaryError(
                ErrorCode.POLICY_DENIED,
                f"Snapshot directory already exists (overwrite forbidden): {snapshot_dir}",
            )
        files_root = snapshot_dir / "files"
        files_root.mkdir(parents=True, exist_ok=False)

        if include_rel_paths is not None:
            rel_paths_before = sorted(dict.fromkeys(include_rel_paths))
        else:
            rel_paths_before = source_root.enumerate_files(max_files=self.max_input_files)
        entries: list[SnapshotFileEntry] = []
        total_bytes = 0
        complete = True

        for rel_path in rel_paths_before:
            src_path = source_root.resolve_relative(rel_path, must_exist=True)
            dst_path = files_root / Path(*rel_path.split("/"))
            try:
                digest, size_bytes, mtime_ns = _copy_single_file_stable(
                    src_path,
                    dst_path,
                    rel_path=rel_path,
                    max_single_file_bytes=self.max_single_file_bytes,
                    retries=self.stable_read_retries,
                    retry_delay_seconds=self.retry_delay_seconds,
                    probe_access_fn=self.probe_access_fn,
                    after_copy_hook=after_copy_hook,
                )
                total_bytes += size_bytes
                if total_bytes > self.max_total_input_bytes:
                    raise FileBoundaryError(
                        ErrorCode.POLICY_DENIED,
                        "Total input size exceeds configured limit.",
                        rel_path=rel_path,
                    )
                entries.append(
                    SnapshotFileEntry(
                        rel_path=rel_path,
                        status="OK",
                        size_bytes=size_bytes,
                        sha256=digest,
                        mtime_ns=mtime_ns,
                        snapshot_rel_path=f"files/{rel_path}",
                    )
                )
            except FileBoundaryError as exc:
                if fail_on_file_error:
                    raise
                complete = False
                entries.append(
                    SnapshotFileEntry(
                        rel_path=rel_path,
                        status=exc.code.value,
                        error_message=exc.message,
                    )
                )

        # Collection-level consistency check: ensure directory membership didn't change mid-snapshot
        if include_rel_paths is None:
            rel_paths_after = source_root.enumerate_files(max_files=self.max_input_files)
            if rel_paths_after != rel_paths_before:
                raise FileBoundaryError(
                    ErrorCode.INPUT_CHANGED,
                    "源目录成员在快照采集期间发生变化，请重新采集快照。",
                    details={
                        "added": sorted(set(rel_paths_after) - set(rel_paths_before)),
                        "removed": sorted(set(rel_paths_before) - set(rel_paths_after)),
                    },
                )

        manifest_digest = compute_directory_manifest_digest(entries)
        manifest = SnapshotManifest(
            snapshot_id=snapshot_id,
            source_root_id=source_root.root_id,
            snapshot_dir=snapshot_dir,
            created_at_utc=datetime.now(timezone.utc).isoformat(),
            complete=complete,
            directory_manifest_digest=manifest_digest,
            entries=entries,
        )
        (snapshot_dir / "snapshot_manifest.json").write_text(
            json.dumps(manifest.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return manifest

    def recheck_source_unchanged(
        self,
        source_root: AuthorizedRoot,
        snapshot: SnapshotManifest,
        *,
        targeted_only: bool = False,
    ) -> dict[str, Any]:
        """Re-check directory membership and file digests before publishing or reusing cache.

        Detects added files (invalidating prior 'missing' conclusions), removed files,
        and content modifications even when file length stays identical.
        """
        expected_map = snapshot.entry_map()
        expected_paths = sorted(expected_map.keys())
        if targeted_only:
            current_rel_paths = [
                rel for rel in expected_paths if (source_root.root_path / Path(*rel.split("/"))).exists()
            ]
        else:
            current_rel_paths = source_root.enumerate_files(max_files=self.max_input_files)

        added = sorted(set(current_rel_paths) - set(expected_paths))
        removed = sorted(set(expected_paths) - set(current_rel_paths))
        modified: list[str] = []

        for rel_path in sorted(set(current_rel_paths) & set(expected_paths)):
            entry = expected_map[rel_path]
            if entry.status != "OK":
                continue
            src_path = source_root.resolve_relative(rel_path, must_exist=True)
            self.probe_access_fn(src_path)
            h = hashlib.sha256()
            try:
                with src_path.open("rb") as f:
                    for chunk in iter(lambda: f.read(65536), b""):
                        h.update(chunk)
            except OSError as exc:
                raise classify_os_error(exc, rel_path=rel_path) from exc
            if h.hexdigest() != entry.sha256:
                modified.append(rel_path)

        changed = bool(added or removed or modified)
        return {
            "unchanged": not changed,
            "added": added,
            "removed": removed,
            "modified": modified,
        }
