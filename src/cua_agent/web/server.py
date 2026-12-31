"""Loopback-only HTTP server powering the NuwaWork Cloud PC Office Agent Workbench.

Security invariants (V3.0 Section 5.1 & 11.3):
- Binds strictly to 127.0.0.1 (local PC loopback only).
- Generates a per-launch session token injected into index.html; all mutating POST
  endpoints require matching X-CUA-Session-Token and forbid cross-origin requests.
- File downloads and local Windows Explorer/Excel opening are strictly restricted to
  verified published release directories recorded in SQLite (never arbitrary paths).
"""

from __future__ import annotations

import json
import os
import re
import secrets
import string
import subprocess
import sys
import threading
import uuid
import zipfile
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, unquote, urlparse

import openpyxl

from cua_agent.adapters.model import ModelConfig, OpenAICompatibleAdapter
from cua_agent.adapters.providers import ModelProfileStore
from cua_agent.core.autonomous import AutonomousWorkspaceAgent, restore_backup
from cua_agent.core.contracts import (
    ARCHIVE_FILENAME,
    CHECKLIST_FILENAME,
    MANIFEST_FILENAME,
    REQUIRED_DELIVERABLE_FILES,
    SUMMARY_FILENAME,
)
from cua_agent.core.memory import UserMemoryStore
from cua_agent.core.runtime import AgentRuntime
from cua_agent.core.skills import SkillRegistry
from cua_agent.tools.mcp_client import MCPRegistry
from cua_agent.tools.office_edit import detect_external_office_clis, pptx_read
from cua_agent.tools.query import ControlledQueryEngine


_STATIC_DIR = Path(__file__).parent / "static"
_TASK_ID_RE = re.compile(r"^[A-Za-z0-9_-]{1,64}$")


def _validate_task_id(task_id: str) -> str:
    tid = str(task_id or "").strip()
    if not _TASK_ID_RE.match(tid):
        raise ValueError(f"非法 task_id（仅允许 1-64 位字母、数字、下划线或连字符）：{task_id!r}")
    return tid


def _pick_folder_windows(initial_dir: str | None = None, title: str = "选择本地文件夹") -> str | None:
    """Open a native Windows folder picker dialog via PowerShell System.Windows.Forms."""
    if sys.platform != "win32":
        return None
    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$d = New-Object System.Windows.Forms.FolderBrowserDialog; "
        "$d.Description = $env:CUA_PICKER_TITLE; "
        "$d.UseDescriptionForTitle = $true; "
        "if ($env:CUA_PICKER_INIT -and (Test-Path -LiteralPath $env:CUA_PICKER_INIT)) { "
        "$d.SelectedPath = $env:CUA_PICKER_INIT }; "
        "$res = $d.ShowDialog(); "
        "if ($res -eq [System.Windows.Forms.DialogResult]::OK) { Write-Output $d.SelectedPath }"
    )
    proc_env = dict(os.environ)
    proc_env["CUA_PICKER_TITLE"] = str(title or "选择本地文件夹")
    proc_env["CUA_PICKER_INIT"] = str(initial_dir or "")
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=120,
            env=proc_env,
        )
        chosen = (proc.stdout or "").strip()
        return chosen if chosen else None
    except Exception:
        return None


def _list_local_directories(path_str: str | None) -> dict[str, Any]:
    """List local drives or subdirectories for the in-app folder picker modal."""
    if not path_str:
        if sys.platform == "win32":
            drives = [f"{d}:\\" for d in string.ascii_uppercase if Path(f"{d}:\\").exists()]
            return {"current": "", "parent": None, "dirs": [{"name": d, "path": d} for d in drives]}
        path_str = "/"

    target = Path(path_str).resolve()
    if not target.exists() or not target.is_dir():
        raise FileNotFoundError(f"Directory does not exist: {path_str}")

    dirs: list[dict[str, str]] = []
    file_count = 0
    try:
        with os.scandir(target) as it:
            for entry in sorted(it, key=lambda e: e.name.lower()):
                try:
                    if entry.is_dir(follow_symlinks=False):
                        if entry.name.startswith("."):
                            continue
                        dirs.append({"name": entry.name, "path": str(Path(entry.path))})
                    elif entry.is_file(follow_symlinks=False):
                        file_count += 1
                except OSError:
                    continue
    except OSError as exc:
        raise PermissionError(str(exc)) from exc

    parent = str(target.parent) if target.parent != target else ""
    return {
        "current": str(target),
        "parent": parent,
        "file_count": file_count,
        "dirs": dirs[:200],
    }


def _read_published_artifacts(release_dir: Path) -> dict[str, Any]:
    """Read all 4 deliverables from a published release directory for inline Workbench inspection."""
    if not release_dir.exists() or not release_dir.is_dir():
        return {"exists": False, "release_dir": str(release_dir)}

    summary_md = ""
    summary_path = release_dir / SUMMARY_FILENAME
    if summary_path.exists():
        summary_md = summary_path.read_text(encoding="utf-8")

    manifest_obj: dict[str, Any] | None = None
    manifest_path = release_dir / MANIFEST_FILENAME
    if manifest_path.exists():
        manifest_obj = json.loads(manifest_path.read_text(encoding="utf-8"))

    checklist_sheets: dict[str, dict[str, Any]] = {}
    xlsx_candidates = [release_dir / CHECKLIST_FILENAME]
    for p in sorted(release_dir.glob("*.xlsx")):
        if p not in xlsx_candidates:
            xlsx_candidates.append(p)
    for xlsx_path in xlsx_candidates:
        if xlsx_path.exists():
            try:
                wb = openpyxl.load_workbook(xlsx_path, data_only=True)
                prefix = "" if xlsx_path.name == CHECKLIST_FILENAME else f"{xlsx_path.stem}:"
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    rows = [
                        ["" if cell is None else str(cell) for cell in row]
                        for row in ws.iter_rows(values_only=True)
                    ]
                    headers = rows[0] if rows else []
                    data_rows = [r for r in rows[1:] if any(v.strip() for v in r)]
                    checklist_sheets[f"{prefix}{sname}"] = {"headers": headers, "rows": data_rows[:200]}
                wb.close()
            except Exception:
                pass

    zip_members: list[dict[str, Any]] = []
    zip_path = release_dir / ARCHIVE_FILENAME
    if zip_path.exists():
        with zipfile.ZipFile(zip_path, mode="r") as zf:
            for info in zf.infolist():
                if not info.is_dir():
                    zip_members.append(
                        {
                            "name": info.filename,
                            "size_bytes": info.file_size,
                            "compressed_bytes": info.compress_size,
                        }
                    )

    all_files: list[dict[str, Any]] = []
    if manifest_obj and isinstance(manifest_obj.get("files"), list):
        for entry in manifest_obj["files"]:
            fname = entry["name"]
            fpath = release_dir / fname
            all_files.append(
                {
                    "name": fname,
                    "exists": fpath.exists(),
                    "size_bytes": fpath.stat().st_size if fpath.exists() else 0,
                    "ext": fpath.suffix.lower(),
                }
            )
        all_files.append(
            {
                "name": MANIFEST_FILENAME,
                "exists": manifest_path.exists(),
                "size_bytes": manifest_path.stat().st_size if manifest_path.exists() else 0,
                "ext": ".json",
            }
        )
    else:
        for fname in REQUIRED_DELIVERABLE_FILES:
            fpath = release_dir / fname
            if fpath.exists():
                all_files.append(
                    {
                        "name": fname,
                        "exists": True,
                        "size_bytes": fpath.stat().st_size,
                        "ext": fpath.suffix.lower(),
                    }
                )

    docx_files = [f["name"] for f in all_files if f["ext"] == ".docx" and f["exists"]]
    pptx_files = [f["name"] for f in all_files if f["ext"] == ".pptx" and f["exists"]]

    # Rich inline previews for generated .docx / .pptx / text / config artifacts
    rich_previews: dict[str, dict[str, Any]] = {}
    text_preview_exts = {".md", ".txt", ".cfg", ".vcfg", ".ini", ".conf", ".yaml", ".yml", ".toml", ".json", ".py", ".sh", ".ps1", ".sql", ".csv"}
    for f in all_files:
        if not f["exists"]:
            continue
        fname = f["name"]
        if fname in (SUMMARY_FILENAME, MANIFEST_FILENAME):
            continue
        fpath = release_dir / fname
        ext = f["ext"]
        try:
            if ext == ".docx":
                import docx as _docx

                d = _docx.Document(str(fpath))
                lines = [p.text.strip() for p in d.paragraphs if p.text.strip()][:80]
                for ti, tbl in enumerate(d.tables[:4]):
                    lines.append(f"\n[表格 {ti + 1} · {len(tbl.rows)}x{len(tbl.columns)}]")
                    for row in tbl.rows[:12]:
                        lines.append(" | ".join(c.text.strip().replace("\n", " ")[:40] for c in row.cells))
                rich_previews[fname] = {"kind": "docx", "text": "\n".join(lines)[:12000]}
            elif ext == ".pptx":
                pr = pptx_read(fpath, max_slides=30)
                blocks = []
                for sl in pr.get("slides", []):
                    blocks.append(f"### 第 {sl['slide_number']} 页：{sl['title'] or '（无标题）'}")
                    for t in sl.get("texts", []):
                        blocks.append(t)
                    if sl.get("notes"):
                        blocks.append(f"> 备注：{sl['notes']}")
                rich_previews[fname] = {"kind": "pptx", "text": "\n\n".join(blocks)[:12000]}
            elif ext in text_preview_exts and f["size_bytes"] <= 262144:
                rich_previews[fname] = {
                    "kind": "markdown" if ext == ".md" else "code",
                    "text": fpath.read_text(encoding="utf-8", errors="ignore")[:12000],
                }
        except Exception:
            continue

    return {
        "exists": True,
        "release_dir": str(release_dir),
        "summary_md": summary_md,
        "manifest": manifest_obj,
        "checklist_sheets": checklist_sheets,
        "zip_members": zip_members,
        "docx_files": docx_files,
        "pptx_files": pptx_files,
        "rich_previews": rich_previews,
        "files": all_files,
    }


def _paths_overlap(a: Path, b: Path) -> bool:
    ar = a.resolve()
    br = b.resolve()
    return ar == br or ar in br.parents or br in ar.parents


def compute_safe_output_root(workspace_dir: Path, fallback_work_dir: Path) -> Path:
    """Compute a clean, same-volume, non-overlapping delivery root for a NuwaWork workspace.

    Example: workspace 'D:\\简历稿' -> 'D:\\CUA_交付结果\\简历稿' (same volume D:, never nested inside workspace).
    """
    ws = workspace_dir.resolve()
    slug = ws.name or "workspace"
    if sys.platform == "win32" and ws.drive:
        cand = Path(f"{ws.drive}\\CUA_交付结果") / slug
        if not _paths_overlap(ws, cand):
            return cand
        alt = Path(f"{ws.drive}\\CUA_交付结果_隔离") / slug
        if not _paths_overlap(ws, alt):
            return alt
    return (fallback_work_dir / "deliveries" / slug).resolve()


def _list_source_files_preview(source_dir: Path) -> list[dict[str, Any]]:
    if not source_dir.exists() or not source_dir.is_dir():
        return []
    ignored = {".venv", "venv", ".git", "__pycache__", "node_modules", ".pytest_cache"}
    items: list[dict[str, Any]] = []

    def _scan(cur: Path, depth: int) -> None:
        if len(items) >= 200 or depth > 3:
            return
        try:
            with os.scandir(cur) as it:
                entries = sorted(it, key=lambda e: (not e.is_file(follow_symlinks=False), e.name.lower()))
        except OSError:
            return
        for entry in entries:
            if len(items) >= 200:
                return
            if entry.is_dir(follow_symlinks=False):
                if entry.name in ignored or entry.name.startswith(".cua_") or entry.name == "CUA":
                    continue
                _scan(Path(entry.path), depth + 1)
            elif entry.is_file(follow_symlinks=False):
                p = Path(entry.path)
                try:
                    sz = p.stat().st_size
                except OSError:
                    sz = 0
                items.append(
                    {
                        "rel_path": p.relative_to(source_dir).as_posix(),
                        "name": p.name,
                        "size_bytes": sz,
                        "ext": p.suffix.lower(),
                    }
                )

    _scan(source_dir, 0)
    return items


class TaskEventBus:
    """Thread-safe per-task SSE event log with cursor replay and disk persistence."""

    def __init__(self, trace_dir: Path) -> None:
        self.trace_dir = trace_dir
        self.trace_dir.mkdir(parents=True, exist_ok=True)
        self._lock = threading.Lock()
        self._conds: dict[str, threading.Condition] = {}
        self._events: dict[str, list[dict[str, Any]]] = {}
        self._active_runs: set[str] = set()

    def _cond_for(self, task_id: str) -> threading.Condition:
        with self._lock:
            c = self._conds.get(task_id)
            if c is None:
                c = threading.Condition(self._lock)
                self._conds[task_id] = c
            return c

    def _trace_file(self, task_id: str) -> Path:
        safe_tid = _validate_task_id(task_id)
        return self.trace_dir / f"{safe_tid}.jsonl"

    def _ensure_loaded_locked(self, task_id: str) -> list[dict[str, Any]]:
        """Must be called with `self._lock` held."""
        if task_id in self._events:
            return self._events[task_id]
        tf = self._trace_file(task_id)
        loaded: list[dict[str, Any]] = []
        if tf.exists():
            for line in tf.read_text(encoding="utf-8").splitlines():
                if line.strip():
                    try:
                        loaded.append(json.loads(line))
                    except json.JSONDecodeError:
                        continue
        self._events[task_id] = loaded
        return loaded

    def load_events(self, task_id: str) -> list[dict[str, Any]]:
        with self._lock:
            return list(self._ensure_loaded_locked(task_id))

    def mark_running(self, task_id: str, running: bool) -> None:
        cond = self._cond_for(task_id)
        with cond:
            if running:
                self._active_runs.add(task_id)
            else:
                self._active_runs.discard(task_id)
            cond.notify_all()

    def is_running(self, task_id: str) -> bool:
        with self._lock:
            return task_id in self._active_runs

    def publish(self, task_id: str, event_type: str, data: dict[str, Any]) -> None:
        cond = self._cond_for(task_id)
        with cond:
            buf = self._ensure_loaded_locked(task_id)
            seq = len(buf)
            ev = {"seq": seq, "type": event_type, "data": data}
            buf.append(ev)
            # Persist non-delta (or consolidated) events to disk trace so history replays cleanly
            if event_type not in ("THINKING_DELTA", "ASSISTANT_DELTA"):
                with self._trace_file(task_id).open("a", encoding="utf-8") as f:
                    f.write(json.dumps(ev, ensure_ascii=False) + "\n")
            cond.notify_all()

    def wait_next(self, task_id: str, after_idx: int, timeout: float = 15.0) -> tuple[list[dict[str, Any]], bool]:
        cond = self._cond_for(task_id)
        start_idx = max(0, int(after_idx))
        with cond:
            buf = self._ensure_loaded_locked(task_id)
            if start_idx < len(buf):
                return list(buf[start_idx:]), task_id in self._active_runs
            if task_id not in self._active_runs:
                return [], False
            cond.wait(timeout=timeout)
            buf = self._ensure_loaded_locked(task_id)
            return list(buf[start_idx:]), task_id in self._active_runs


class WorkbenchState:
    """Shared state for the local loopback Workbench server."""

    def __init__(self, *, work_dir: Path, project_root: Path) -> None:
        self.work_dir = work_dir.resolve()
        self.project_root = project_root.resolve()
        self.session_token = secrets.token_urlsafe(24)
        self.runtime_lock = threading.Lock()
        self._base_runtime = AgentRuntime(work_dir=self.work_dir, model=None, enable_cache=True)
        self._run_metrics_cache: dict[tuple[str, int], dict[str, Any]] = {}
        self.events = TaskEventBus(self.work_dir / "traces")
        self.model_profiles = ModelProfileStore(work_dir=self.work_dir, project_root=self.project_root)
        self.skills = SkillRegistry(
            builtin_dir=self.project_root / "skills",
            user_dir=self.work_dir / "skills",
        )
        self.memory = UserMemoryStore(work_dir=self.work_dir)
        self.mcp = MCPRegistry(work_dir=self.work_dir)
        self._confirm_lock = threading.Lock()
        self._confirm_gates: dict[str, tuple[str, threading.Event, dict[str, Any]]] = {}
        self._turbo_tasks: set[str] = set()
        self._task_run_lock = threading.Lock()
        self._in_flight_tasks: set[str] = set()

    def try_begin_task_run(self, task_id: str) -> bool:
        with self._task_run_lock:
            if task_id in self._in_flight_tasks:
                return False
            self._in_flight_tasks.add(task_id)
            return True

    def end_task_run(self, task_id: str) -> None:
        with self._task_run_lock:
            self._in_flight_tasks.discard(task_id)

    def enable_task_turbo(self, task_id: str) -> None:
        with self._confirm_lock:
            self._turbo_tasks.add(task_id)

    def is_task_turbo(self, task_id: str) -> bool:
        with self._confirm_lock:
            return task_id in self._turbo_tasks

    def request_user_confirmation(self, task_id: str, req: dict[str, Any], timeout: float = 300.0) -> bool:
        """Pause background worker thread until user approves or denies a sensitive action in UI."""
        cid = str(req["confirm_id"])
        ev = threading.Event()
        holder: dict[str, Any] = {"approved": False, "cancelled": False}
        with self._confirm_lock:
            self._confirm_gates[cid] = (task_id, ev, holder)
        self.events.publish(task_id, "CONFIRM_ACTION_REQUIRED", req)
        signaled = ev.wait(timeout=timeout)
        with self._confirm_lock:
            self._confirm_gates.pop(cid, None)
        approved = bool(signaled and holder.get("approved"))
        self.events.publish(
            task_id,
            "CONFIRM_ACTION_RESOLVED",
            {
                "confirm_id": cid,
                "approved": approved,
                "timed_out": not signaled,
                "cancelled": bool(holder.get("cancelled")),
                "turbo_enabled": self.is_task_turbo(task_id),
            },
        )
        return approved

    def resolve_user_confirmation(self, confirm_id: str, approved: bool, *, task_id: str | None = None) -> bool:
        with self._confirm_lock:
            item = self._confirm_gates.get(confirm_id)
            if item is None:
                return False
            gate_tid, ev, holder = item
            if task_id is not None and gate_tid != task_id:
                return False
            holder["approved"] = approved
            ev.set()
            return True

    def cancel_pending_confirmations(self, task_id: str) -> int:
        """Immediately wake & deny any confirmation gates belonging to `task_id`."""
        woken = 0
        with self._confirm_lock:
            for cid, (gate_tid, ev, holder) in list(self._confirm_gates.items()):
                if gate_tid == task_id:
                    holder["approved"] = False
                    holder["cancelled"] = True
                    ev.set()
                    woken += 1
        return woken

    def get_runtime(self, *, use_llm: bool, enable_cache: bool) -> AgentRuntime:
        model = None
        if use_llm:
            cfg = self.model_profiles.get_active_config()
            model = OpenAICompatibleAdapter(cfg)
        rt = AgentRuntime(work_dir=self.work_dir, model=model, enable_cache=enable_cache)
        rt._snapshots = self._base_runtime._snapshots
        return rt

    def record_run_metrics(self, task_id: str, revision: int, result_dict: dict[str, Any]) -> None:
        self._run_metrics_cache[(task_id, revision)] = result_dict

    def get_run_metrics(self, task_id: str, revision: int) -> dict[str, Any] | None:
        return self._run_metrics_cache.get((task_id, revision))

    def health(self) -> dict[str, Any]:
        db_check = self._base_runtime.repo.self_check()
        q = ControlledQueryEngine()
        try:
            duck_check = q.self_check()
        finally:
            q.close()
        cfg = self.model_profiles.get_active_config()
        demo_src = self.project_root / "fixtures" / "dev_main_six_projects" / "12月交付材料"
        demo_out = self.project_root / "outputs" / "workbench_runs"
        return {
            "ok": db_check["ok"] and duck_check["ok"],
            "sqlite": db_check,
            "duckdb": duck_check,
            "model": {
                "provider_id": self.model_profiles.get_public_view()["active_provider"],
                "name": cfg.model,
                "base_url": cfg.base_url,
                "api_key_configured": bool(cfg.api_key),
                "max_context_tokens": cfg.max_context_tokens,
                "max_output_tokens": cfg.max_output_tokens,
            },
            "defaults": {
                "demo_source_dir": str(demo_src) if demo_src.exists() else "",
                "demo_output_root": str(demo_out),
            },
            "skills_enabled_count": len(self.skills.list_skills(only_enabled=True)),
            "memory_count": len(self.memory.list_items()),
            "mcp_enabled_count": len([s for s in self.mcp.list_public_servers() if s["enabled"]]),
            "external_office_clis": detect_external_office_clis(),
        }


def _make_handler(state: WorkbenchState) -> type[BaseHTTPRequestHandler]:
    class WorkbenchHandler(BaseHTTPRequestHandler):
        def log_message(self, format: str, *args: Any) -> None:
            # Keep terminal output quiet and clean
            return

        def _send_json(self, status: int, payload: Any) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def _send_bytes(
            self,
            status: int,
            data: bytes,
            content_type: str,
            *,
            download_name: str | None = None,
        ) -> None:
            self.send_response(status)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-store")
            if download_name:
                from urllib.parse import quote

                self.send_header(
                    "Content-Disposition",
                    f"attachment; filename*=UTF-8''{quote(download_name)}",
                )
            self.end_headers()
            self.wfile.write(data)

        def _check_host_header(self) -> bool:
            host_hdr = (self.headers.get("Host") or "").strip().lower()
            if not host_hdr:
                return True
            hostname = host_hdr.split(":")[0]
            if hostname not in ("127.0.0.1", "localhost", "[::1]"):
                self._send_json(HTTPStatus.FORBIDDEN, {"error": f"Disallowed Host header: {host_hdr}"})
                return False
            return True

        def _check_session_token(self) -> bool:
            if not self._check_host_header():
                return False
            token = self.headers.get("X-CUA-Session-Token", "")
            origin = self.headers.get("Origin", "")
            if origin and not (
                origin.startswith("http://127.0.0.1:") or origin.startswith("http://localhost:")
            ):
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "Cross-origin request forbidden."})
                return False
            if token != state.session_token:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "Missing or invalid session token."})
                return False
            return True

        def _read_json_body(self) -> dict[str, Any]:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length) if length > 0 else b"{}"
            parsed = json.loads(raw.decode("utf-8"))
            if not isinstance(parsed, dict):
                raise ValueError("JSON body must be an object.")
            return parsed

        def _resolve_verified_release_dir(self, task_id: str, rev: int) -> Path | None:
            history = state._base_runtime.repo.get_task_history(task_id)
            for r in history["revisions"]:
                if r["revision"] == rev and r.get("effect") and r["effect"].get("target_ref"):
                    return Path(r["effect"]["target_ref"]).resolve()
            # Fallback to output_root / f"{task_id}-r{rev}" if exists
            out_root = Path(history["task"]["output_root"]).resolve()
            cand = (out_root / f"{task_id}-r{rev}").resolve()
            if cand.exists() and cand.is_dir():
                return cand
            return None

        def _allowed_release_filenames(self, rel_dir: Path) -> set[str]:
            allowed = set(REQUIRED_DELIVERABLE_FILES)
            manifest_path = rel_dir / MANIFEST_FILENAME
            if manifest_path.exists():
                try:
                    m = json.loads(manifest_path.read_text(encoding="utf-8"))
                    for entry in m.get("files", []):
                        name = str(entry.get("name") or "")
                        if name and "/" not in name and "\\" not in name and ".." not in name:
                            allowed.add(name)
                except Exception:
                    pass
            return allowed

        def do_GET(self) -> None:
            if not self._check_host_header():
                return
            parsed = urlparse(self.path)
            path = parsed.path
            qs = parse_qs(parsed.query)

            try:
                if path == "/" or path == "/index.html":
                    html_path = _STATIC_DIR / "index.html"
                    html = html_path.read_text(encoding="utf-8").replace(
                        "__CUA_SESSION_TOKEN__", state.session_token
                    )
                    self._send_bytes(HTTPStatus.OK, html.encode("utf-8"), "text/html; charset=utf-8")
                    return

                if path == "/api/health":
                    self._send_json(HTTPStatus.OK, state.health())
                    return

                if path == "/api/model-config":
                    self._send_json(HTTPStatus.OK, state.model_profiles.get_public_view())
                    return

                if path == "/api/skills":
                    self._send_json(
                        HTTPStatus.OK,
                        {"skills": [s.public_view() for s in state.skills.list_skills(only_enabled=False)]},
                    )
                    return

                if path == "/api/memory":
                    self._send_json(HTTPStatus.OK, {"items": state.memory.list_items()})
                    return

                if path == "/api/mcp":
                    self._send_json(HTTPStatus.OK, {"servers": state.mcp.list_public_servers()})
                    return

                if path == "/api/browse-dirs":
                    target = qs.get("path", [""])[0] or None
                    self._send_json(HTTPStatus.OK, _list_local_directories(target))
                    return

                if path == "/api/workspace-files":
                    ws_raw = qs.get("path", [""])[0]
                    if not ws_raw:
                        self._send_json(HTTPStatus.OK, {"files": [], "auto_output_root": ""})
                        return
                    ws_path = Path(ws_raw).expanduser().resolve()
                    if not ws_path.exists() or not ws_path.is_dir():
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": f"目录不存在：{ws_raw}"})
                        return
                    auto_out = compute_safe_output_root(ws_path, state.work_dir)
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "workspace_dir": str(ws_path),
                            "auto_output_root": str(auto_out),
                            "files": _list_source_files_preview(ws_path),
                        },
                    )
                    return

                if path == "/api/eval-report":
                    rep_path = state.project_root / "outputs" / "eval_real_llm_qwen4max.json"
                    if not rep_path.exists():
                        alt_path = state.project_root / "outputs" / "eval_report.json"
                        rep_path = alt_path if alt_path.exists() else rep_path
                    if not rep_path.exists():
                        self._send_json(HTTPStatus.OK, {"exists": False})
                        return
                    self._send_json(
                        HTTPStatus.OK,
                        {"exists": True, "report": json.loads(rep_path.read_text(encoding="utf-8"))},
                    )
                    return

                if path == "/api/tasks":
                    tasks = state._base_runtime.repo.list_tasks()
                    for t in tasks:
                        t["is_running"] = state.events.is_running(t["task_id"])
                    self._send_json(HTTPStatus.OK, {"tasks": tasks})
                    return

                parts = [unquote(p) for p in path.strip("/").split("/") if p]

                # GET /api/tasks/{task_id}/stream?after=0 (Server-Sent Events live stream!)
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "stream":
                    task_id = _validate_task_id(parts[2])
                    after = max(0, int(qs.get("after", ["0"])[0] or "0"))
                    self.send_response(HTTPStatus.OK)
                    self.send_header("Content-Type", "text/event-stream; charset=utf-8")
                    self.send_header("Cache-Control", "no-cache")
                    self.send_header("Connection", "keep-alive")
                    self.end_headers()
                    cursor = after
                    while True:
                        batch, still_running = state.events.wait_next(task_id, cursor, timeout=12.0)
                        try:
                            if batch:
                                for offset, ev in enumerate(batch):
                                    payload = json.dumps(ev, ensure_ascii=False)
                                    self.wfile.write(f"id: {cursor + offset}\ndata: {payload}\n\n".encode("utf-8"))
                                cursor += len(batch)
                                self.wfile.flush()
                            elif still_running:
                                self.wfile.write(b": heartbeat\n\n")
                                self.wfile.flush()
                            else:
                                self.wfile.write(b"event: end\ndata: {}\n\n")
                                self.wfile.flush()
                                break
                        except (BrokenPipeError, ConnectionResetError, OSError):
                            break
                    return

                # GET /api/tasks/{task_id}/trace (persisted thinking & tool-call timeline)
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "trace":
                    task_id = _validate_task_id(parts[2])
                    evs = state.events.load_events(task_id)
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "task_id": task_id,
                            "is_running": state.events.is_running(task_id),
                            "events": evs,
                            "next_cursor": len(evs),
                        },
                    )
                    return

                # GET /api/tasks/{task_id}
                if len(parts) == 3 and parts[0] == "api" and parts[1] == "tasks":
                    task_id = _validate_task_id(parts[2])
                    history = state._base_runtime.repo.get_task_history(task_id)
                    for r in history["revisions"]:
                        m = state.get_run_metrics(task_id, r["revision"])
                        if m:
                            r["last_run_metrics"] = m
                    history["source_files"] = _list_source_files_preview(
                        Path(history["task"]["source_root"])
                    )
                    self._send_json(HTTPStatus.OK, history)
                    return

                # GET /api/tasks/{task_id}/revisions/{rev}/artifacts
                if (
                    len(parts) == 6
                    and parts[0] == "api"
                    and parts[1] == "tasks"
                    and parts[3] == "revisions"
                    and parts[5] == "artifacts"
                ):
                    task_id = _validate_task_id(parts[2])
                    rev = int(parts[4])
                    rel_dir = self._resolve_verified_release_dir(task_id, rev)
                    if rel_dir is None:
                        self._send_json(HTTPStatus.OK, {"exists": False})
                        return
                    self._send_json(HTTPStatus.OK, _read_published_artifacts(rel_dir))
                    return

                # GET /api/tasks/{task_id}/revisions/{rev}/download/{filename}
                if (
                    len(parts) == 7
                    and parts[0] == "api"
                    and parts[1] == "tasks"
                    and parts[3] == "revisions"
                    and parts[5] == "download"
                ):
                    task_id = _validate_task_id(parts[2])
                    rev = int(parts[4])
                    filename = parts[6]
                    rel_dir = self._resolve_verified_release_dir(task_id, rev)
                    if rel_dir is None:
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Release directory not found."})
                        return
                    allowed = self._allowed_release_filenames(rel_dir)
                    if filename not in allowed or "/" in filename or "\\" in filename or ".." in filename:
                        self._send_json(
                            HTTPStatus.FORBIDDEN,
                            {"error": f"Disallowed download filename: {filename}"},
                        )
                        return
                    if not (rel_dir / filename).exists():
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Artifact not found."})
                        return
                    data = (rel_dir / filename).read_bytes()
                    ctype = (
                        "application/zip"
                        if filename.endswith(".zip")
                        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        if filename.endswith(".xlsx")
                        else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        if filename.endswith(".docx")
                        else "application/vnd.openxmlformats-officedocument.presentationml.presentation"
                        if filename.endswith(".pptx")
                        else "application/json; charset=utf-8"
                        if filename.endswith(".json")
                        else "text/markdown; charset=utf-8"
                        if filename.endswith(".md")
                        else "text/plain; charset=utf-8"
                    )
                    self._send_bytes(HTTPStatus.OK, data, ctype, download_name=filename)
                    return

                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"Unknown endpoint: {path}"})
            except KeyError as exc:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": str(exc)})
            except FileNotFoundError as exc:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": str(exc)})
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            except PermissionError as exc:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": str(exc)})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

        def do_POST(self) -> None:
            if not self._check_session_token():
                return

            parsed = urlparse(self.path)
            path = parsed.path
            parts = [unquote(p) for p in path.strip("/").split("/") if p]

            try:
                body = self._read_json_body()

                # POST /api/model-config (save & switch active provider/model/context length)
                if path == "/api/model-config":
                    cfg = state.model_profiles.update_provider(
                        provider_id=str(body["provider_id"]),
                        base_url=str(body["base_url"]),
                        model=str(body["model"]),
                        api_key=body.get("api_key"),
                        max_context_tokens=int(body.get("max_context_tokens") or 128000),
                        max_output_tokens=int(body.get("max_output_tokens") or 8192),
                        timeout_seconds=float(body.get("timeout_seconds") or 90.0),
                        set_active=bool(body.get("set_active", True)),
                    )
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "saved": True,
                            "active_model": cfg.model,
                            "config": state.model_profiles.get_public_view(),
                        },
                    )
                    return

                # POST /api/model-config/test (connectivity probe)
                if path == "/api/model-config/test":
                    pid = str(body.get("provider_id") or state.model_profiles.get_public_view()["active_provider"])
                    saved = state.model_profiles._data["profiles"].get(pid, {})
                    raw_key = str(body.get("api_key") or "").strip()
                    key = saved.get("api_key", "") if (not raw_key or "****" in raw_key) else raw_key
                    test_cfg = ModelConfig(
                        base_url=str(body.get("base_url") or saved.get("base_url") or ""),
                        api_key=key,
                        model=str(body.get("model") or saved.get("model") or ""),
                        timeout_seconds=30.0,
                        max_context_tokens=int(body.get("max_context_tokens") or 128000),
                        max_output_tokens=64,
                    )
                    adapter = OpenAICompatibleAdapter(test_cfg)
                    r = adapter.chat([{"role": "user", "content": "只回复OK"}])
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "ok": True,
                            "model": test_cfg.model,
                            "reply": r.text[:80],
                            "latency_ms": round(r.latency_ms, 1),
                            "tokens": r.usage.total_tokens,
                        },
                    )
                    return

                # POST /api/skills/import-github (import SKILL.md or scan skill repo from GitHub)
                if path == "/api/skills/import-github":
                    url = str(body.get("url") or "").strip()
                    if not url:
                        self._send_json(HTTPStatus.BAD_REQUEST, {"error": "请粘贴 GitHub 链接。"})
                        return
                    res = state.skills.import_from_github(
                        url,
                        custom_name=body.get("custom_name"),
                        import_all=bool(body.get("import_all", False)),
                    )
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "ok": True,
                            **res,
                            "skills": [s.public_view() for s in state.skills.list_skills(only_enabled=False)],
                        },
                    )
                    return

                # POST /api/mcp (upsert / toggle / set_confirm / delete / import_json / discover)
                if path == "/api/mcp":
                    action = str(body.get("action") or "upsert")
                    if action == "toggle":
                        state.mcp.toggle_server(str(body["server_id"]), bool(body.get("enabled", True)))
                    elif action == "set_confirm":
                        state.mcp.set_require_confirm(str(body["server_id"]), bool(body.get("require_confirm", True)))
                    elif action == "delete":
                        state.mcp.delete_server(str(body["server_id"]))
                    elif action == "discover":
                        disc = state.mcp.discover_tools(str(body["server_id"]))
                        self._send_json(
                            HTTPStatus.OK,
                            {**disc, "servers": state.mcp.list_public_servers()},
                        )
                        return
                    elif action == "import_json":
                        imported = state.mcp.import_standard_json(
                            str(body.get("raw_json") or ""),
                            require_confirm=bool(body.get("require_confirm", True)),
                        )
                        self._send_json(
                            HTTPStatus.OK,
                            {
                                "ok": True,
                                "imported_count": len(imported),
                                "servers": state.mcp.list_public_servers(),
                            },
                        )
                        return
                    else:
                        raw_args = body.get("args") or []
                        if isinstance(raw_args, str):
                            import shlex

                            raw_args = shlex.split(raw_args, posix=(sys.platform != "win32")) if raw_args.strip() else []
                        raw_headers = body.get("headers") or {}
                        if isinstance(raw_headers, str) and raw_headers.strip():
                            raw_headers = json.loads(raw_headers)
                        raw_env = body.get("env") or {}
                        if isinstance(raw_env, str) and raw_env.strip():
                            raw_env = json.loads(raw_env)
                        state.mcp.upsert_server(
                            server_id=str(body.get("server_id") or body.get("name") or ""),
                            name=str(body.get("name") or body.get("server_id") or ""),
                            transport=str(body.get("transport") or "stdio"),
                            command=str(body.get("command") or ""),
                            args=raw_args,
                            env=raw_env if isinstance(raw_env, dict) else {},
                            url=str(body.get("url") or ""),
                            headers=raw_headers if isinstance(raw_headers, dict) else {},
                            enabled=bool(body.get("enabled", True)),
                            require_confirm=bool(body.get("require_confirm", True)),
                        )
                    self._send_json(HTTPStatus.OK, {"ok": True, "servers": state.mcp.list_public_servers()})
                    return

                # POST /api/skills (toggle / save / delete SKILL.md)
                if path == "/api/skills":
                    action = str(body.get("action") or "save")
                    if action == "toggle":
                        state.skills.set_enabled(str(body["name"]), bool(body.get("enabled", True)))
                    elif action == "delete":
                        deleted = state.skills.delete_user_skill(str(body["name"]))
                        if not deleted:
                            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "仅支持删除自定义用户技能（内置技能可禁用）。"})
                            return
                    else:
                        trigs = body.get("triggers") or []
                        if isinstance(trigs, str):
                            trigs = [x.strip() for x in trigs.replace("，", ",").split(",") if x.strip()]
                        state.skills.save_user_skill(
                            name=str(body["name"]),
                            description=str(body.get("description") or ""),
                            triggers=trigs,
                            body=str(body.get("body") or ""),
                        )
                    self._send_json(
                        HTTPStatus.OK,
                        {"ok": True, "skills": [s.public_view() for s in state.skills.list_skills(only_enabled=False)]},
                    )
                    return

                # POST /api/memory (upsert / delete / clear long-term user memory)
                if path == "/api/memory":
                    action = str(body.get("action") or "upsert")
                    if action == "delete":
                        state.memory.delete(str(body["id"]))
                    elif action == "clear":
                        state.memory.clear()
                    else:
                        state.memory.upsert(
                            key=str(body["key"]),
                            value=str(body["value"]),
                            category=str(body.get("category") or "fact"),
                            source="user",
                        )
                    self._send_json(HTTPStatus.OK, {"ok": True, "items": state.memory.list_items()})
                    return

                # POST /api/backups/restore (1-click rollback of pre-write backup)
                if path == "/api/backups/restore":
                    bid = str(body.get("backup_id") or "").strip()
                    res = restore_backup(state.work_dir / "backups", bid)
                    self._send_json(HTTPStatus.OK, res)
                    return

                # POST /api/tasks/{task_id}/confirm-action (approve/deny sensitive local action, or switch task to Turbo)
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "confirm-action":
                    task_id = _validate_task_id(parts[2])
                    cid = str(body["confirm_id"])
                    approved = bool(body.get("approved", False))
                    enable_turbo = bool(body.get("enable_turbo", False))
                    if approved and enable_turbo:
                        state.enable_task_turbo(task_id)
                    found = state.resolve_user_confirmation(cid, approved, task_id=task_id)
                    if not found:
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": "确认请求已过期或不存在。"})
                        return
                    self._send_json(
                        HTTPStatus.OK,
                        {"confirm_id": cid, "approved": approved, "turbo_enabled": enable_turbo and approved},
                    )
                    return

                # POST /api/pick-folder (native Windows FolderBrowserDialog)
                if path == "/api/pick-folder":
                    chosen = _pick_folder_windows(
                        initial_dir=body.get("initial_dir"),
                        title=str(body.get("title") or "选择本地文件夹"),
                    )
                    self._send_json(HTTPStatus.OK, {"path": chosen})
                    return

                # POST /api/tasks (create & run r1 — NuwaWork Single-Workspace friendly!)
                if path == "/api/tasks":
                    raw_source = str(body.get("workspace_dir") or body.get("source_dir") or "").strip()
                    if not raw_source:
                        self._send_json(HTTPStatus.BAD_REQUEST, {"error": "请先选择一个本地工作空间文件夹。"})
                        return
                    source_dir = Path(raw_source).expanduser().resolve()
                    user_text = str(body["text"]).strip()
                    use_llm = bool(body.get("use_llm", False))
                    enable_cache = bool(body.get("enable_cache", True))
                    task_id = _validate_task_id(str(body.get("task_id") or f"T{uuid.uuid4().hex[:4].upper()}"))
                    strict_output_check = bool(body.get("strict_output_check", False))

                    if not source_dir.exists() or not source_dir.is_dir():
                        self._send_json(
                            HTTPStatus.BAD_REQUEST,
                            {"error": f"工作空间不存在或不是文件夹：{source_dir}"},
                        )
                        return
                    if not user_text:
                        self._send_json(HTTPStatus.BAD_REQUEST, {"error": "任务指令不能为空。"})
                        return

                    raw_out = str(body.get("output_root") or "").strip()
                    auto_adjusted_output = False
                    if not raw_out:
                        output_root = compute_safe_output_root(source_dir, state.work_dir)
                        auto_adjusted_output = True
                    else:
                        output_root = Path(raw_out).expanduser().resolve()
                        if _paths_overlap(source_dir, output_root):
                            if strict_output_check:
                                self._send_json(
                                    HTTPStatus.BAD_REQUEST,
                                    {"error": "安全边界拦截：输出目录不能与只读源目录重合或嵌套！"},
                                )
                                return
                            # NuwaWork UX: transparently isolate output to a same-volume sibling delivery dir!
                            output_root = compute_safe_output_root(source_dir, state.work_dir)
                            auto_adjusted_output = True

                    stream_mode = bool(body.get("stream", False))
                    execution_mode = str(body.get("execution_mode") or ("autonomous" if use_llm else "pipeline"))
                    access_mode = str(body.get("access_mode") or "full_with_confirm")
                    pinned_skills = [str(s) for s in (body.get("pinned_skills") or []) if str(s).strip()]
                    pinned_files = [str(f) for f in (body.get("pinned_files") or []) if str(f).strip()]

                    if stream_mode:
                        if not state.try_begin_task_run(task_id):
                            self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中，请勿重复提交。"})
                            return
                        state.events.mark_running(task_id, True)
                        state.events.publish(
                            task_id,
                            "USER_MESSAGE",
                            {
                                "revision": 1,
                                "text": user_text,
                                "workspace": str(source_dir),
                                "pinned_skills": pinned_skills,
                                "pinned_files": pinned_files,
                            },
                        )

                        def _bg_run() -> None:
                            emitted_error = False

                            def _emit(et: str, d: dict[str, Any]) -> None:
                                nonlocal emitted_error
                                if et == "TASK_ERROR":
                                    emitted_error = True
                                state.events.publish(task_id, et, d)

                            try:
                                if execution_mode == "autonomous" and use_llm:
                                    cfg = state.model_profiles.get_active_config()
                                    model = OpenAICompatibleAdapter(cfg)
                                    agent = AutonomousWorkspaceAgent(
                                        work_dir=state.work_dir,
                                        model=model,
                                        access_mode=access_mode,
                                        confirm_callback=lambda req: state.request_user_confirmation(task_id, req),
                                        turbo_check=lambda tid=task_id: state.is_task_turbo(tid),
                                        skill_registry=state.skills,
                                        memory_store=state.memory,
                                        mcp_registry=state.mcp,
                                        project_root=state.project_root,
                                    )
                                    res_dict = agent.run_task(
                                        task_id=task_id,
                                        source_dir=source_dir,
                                        output_root=output_root,
                                        user_text=user_text,
                                        emit=_emit,
                                        is_revision=False,
                                        pinned_skills=pinned_skills,
                                        pinned_files=pinned_files,
                                    )
                                    state.record_run_metrics(task_id, int(res_dict["revision"]), res_dict)
                                else:
                                    _emit(
                                        "STATUS",
                                        {"phase": "PIPELINE", "message": "正在以结构化 DAG + 血缘缓存模式执行任务…"},
                                    )
                                    rt = state.get_runtime(use_llm=use_llm, enable_cache=enable_cache)
                                    res = rt.create_and_run(
                                        task_id=task_id,
                                        source_dir=source_dir,
                                        output_root=output_root,
                                        user_text=user_text,
                                    )
                                    res_dict = res.to_dict()
                                    state.record_run_metrics(task_id, res.revision, res_dict)
                                    if res.state.value == "WAITING_INPUT" and res.pending_question:
                                        _emit("ASK_USER", {"question": res.pending_question})
                                    elif res.state.value in ("SUCCEEDED", "PARTIAL"):
                                        _emit("VERIFIED_PUBLISHED", res_dict)
                                    else:
                                        _emit("TASK_ERROR", {"error": res.error or f"任务结束状态：{res.state.value}"})
                            except Exception as exc:
                                if not emitted_error:
                                    state.events.publish(task_id, "TASK_ERROR", {"error": str(exc)})
                            finally:
                                state.events.mark_running(task_id, False)
                                state.end_task_run(task_id)

                        threading.Thread(target=_bg_run, daemon=True).start()
                        self._send_json(
                            HTTPStatus.ACCEPTED,
                            {
                                "task_id": task_id,
                                "stream_url": f"/api/tasks/{task_id}/stream?after=0",
                                "resolved_output_root": str(output_root),
                            },
                        )
                        return

                    if not state.try_begin_task_run(task_id):
                        self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中。"})
                        return
                    try:
                        rt = state.get_runtime(use_llm=use_llm, enable_cache=enable_cache)
                        res = rt.create_and_run(
                            task_id=task_id,
                            source_dir=source_dir,
                            output_root=output_root,
                            user_text=user_text,
                        )
                        res_dict = res.to_dict()
                        res_dict["resolved_output_root"] = str(output_root)
                        res_dict["auto_isolated_output"] = auto_adjusted_output
                        state.record_run_metrics(task_id, res.revision, res_dict)
                    finally:
                        state.end_task_run(task_id)
                    self._send_json(HTTPStatus.OK, res_dict)
                    return

                # POST /api/tasks/{task_id}/revise
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "revise":
                    task_id = _validate_task_id(parts[2])
                    new_text = str(body["text"]).strip()
                    use_llm = bool(body.get("use_llm", False))
                    enable_cache = bool(body.get("enable_cache", True))
                    refresh = bool(body.get("force_refresh_snapshot", False))
                    stream_mode = bool(body.get("stream", False))
                    execution_mode = str(body.get("execution_mode") or ("autonomous" if use_llm else "pipeline"))
                    access_mode = str(body.get("access_mode") or "full_with_confirm")
                    pinned_skills = [str(s) for s in (body.get("pinned_skills") or []) if str(s).strip()]
                    pinned_files = [str(f) for f in (body.get("pinned_files") or []) if str(f).strip()]

                    if stream_mode:
                        task_meta = state._base_runtime.repo.get_task(task_id)
                        if not state.try_begin_task_run(task_id):
                            self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中，请等待当前轮次完成或先取消。"})
                            return
                        next_rev = int(task_meta["active_revision"]) + 1
                        after_cursor = len(state.events.load_events(task_id))
                        state.events.mark_running(task_id, True)
                        state.events.publish(
                            task_id,
                            "USER_MESSAGE",
                            {
                                "revision": next_rev,
                                "text": new_text,
                                "workspace": task_meta["source_root"],
                                "pinned_skills": pinned_skills,
                                "pinned_files": pinned_files,
                            },
                        )

                        def _bg_revise() -> None:
                            emitted_error = False

                            def _emit(et: str, d: dict[str, Any]) -> None:
                                nonlocal emitted_error
                                if et == "TASK_ERROR":
                                    emitted_error = True
                                state.events.publish(task_id, et, d)

                            try:
                                intent = (task_meta.get("constraints") or {}).get("intent", "")
                                if execution_mode == "autonomous" and use_llm and intent != "delivery_review":
                                    cfg = state.model_profiles.get_active_config()
                                    model = OpenAICompatibleAdapter(cfg)
                                    agent = AutonomousWorkspaceAgent(
                                        work_dir=state.work_dir,
                                        model=model,
                                        access_mode=access_mode,
                                        confirm_callback=lambda req: state.request_user_confirmation(task_id, req),
                                        turbo_check=lambda tid=task_id: state.is_task_turbo(tid),
                                        skill_registry=state.skills,
                                        memory_store=state.memory,
                                        mcp_registry=state.mcp,
                                        project_root=state.project_root,
                                    )
                                    res_dict = agent.run_task(
                                        task_id=task_id,
                                        source_dir=Path(task_meta["source_root"]),
                                        output_root=Path(task_meta["output_root"]),
                                        user_text=new_text,
                                        emit=_emit,
                                        is_revision=True,
                                        prior_context=f"上一轮用户指令：{task_meta['user_text']}",
                                        pinned_skills=pinned_skills or list((task_meta.get("constraints") or {}).get("pinned_skills") or []),
                                        pinned_files=pinned_files,
                                    )
                                    state.record_run_metrics(task_id, int(res_dict["revision"]), res_dict)
                                else:
                                    _emit(
                                        "STATUS",
                                        {"phase": "PIPELINE", "message": "正在执行增量约束补丁与血缘复用…"},
                                    )
                                    rt = state.get_runtime(use_llm=use_llm, enable_cache=enable_cache)
                                    res = rt.revise_and_run(
                                        task_id=task_id,
                                        new_instruction=new_text,
                                        force_refresh_snapshot=refresh,
                                    )
                                    res_dict = res.to_dict()
                                    state.record_run_metrics(task_id, res.revision, res_dict)
                                    if res.state.value == "WAITING_INPUT" and res.pending_question:
                                        _emit("ASK_USER", {"question": res.pending_question})
                                    elif res.state.value in ("SUCCEEDED", "PARTIAL"):
                                        _emit("VERIFIED_PUBLISHED", res_dict)
                                    else:
                                        _emit("TASK_ERROR", {"error": res.error or f"任务结束状态：{res.state.value}"})
                            except Exception as exc:
                                if not emitted_error:
                                    state.events.publish(task_id, "TASK_ERROR", {"error": str(exc)})
                            finally:
                                state.events.mark_running(task_id, False)
                                state.end_task_run(task_id)

                        threading.Thread(target=_bg_revise, daemon=True).start()
                        self._send_json(
                            HTTPStatus.ACCEPTED,
                            {
                                "task_id": task_id,
                                "stream_url": f"/api/tasks/{task_id}/stream?after={after_cursor}",
                            },
                        )
                        return

                    if not state.try_begin_task_run(task_id):
                        self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中。"})
                        return
                    try:
                        rt = state.get_runtime(use_llm=use_llm, enable_cache=enable_cache)
                        res = rt.revise_and_run(
                            task_id=task_id,
                            new_instruction=new_text,
                            force_refresh_snapshot=refresh,
                        )
                        res_dict = res.to_dict()
                        state.record_run_metrics(task_id, res.revision, res_dict)
                    finally:
                        state.end_task_run(task_id)
                    self._send_json(HTTPStatus.OK, res_dict)
                    return

                # POST /api/tasks/{task_id}/answer
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "answer":
                    task_id = _validate_task_id(parts[2])
                    q_id = str(body["question_id"])
                    choice = str(body["choice"]).strip()
                    note = str(body.get("note") or "").strip()
                    use_llm = bool(body.get("use_llm", True))
                    access_mode = str(body.get("access_mode") or "full_with_confirm")

                    task_meta = state._base_runtime.repo.get_task(task_id)
                    intent = (task_meta.get("constraints") or {}).get("intent", "")
                    pending_q = task_meta.get("pending_question") or {}

                    # Autonomous ask_user clarification -> resume streaming AutonomousWorkspaceAgent!
                    if intent == "autonomous_workspace" or "project_id" not in pending_q:
                        if not state.try_begin_task_run(task_id):
                            self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中。"})
                            return
                        answer_text = f"【用户已确认裁决】{choice}" + (f"\n补充说明：{note}" if note else "")
                        next_rev = int(task_meta["active_revision"]) + 1
                        after_cursor = len(state.events.load_events(task_id))
                        state.events.mark_running(task_id, True)
                        state.events.publish(
                            task_id,
                            "CLARIFICATION_ANSWERED",
                            {"question_id": q_id, "choice": choice, "note": note},
                        )
                        state.events.publish(
                            task_id,
                            "USER_MESSAGE",
                            {"revision": next_rev, "text": answer_text, "workspace": task_meta["source_root"]},
                        )

                        prior_ctx = (
                            f"上一轮用户原始指令：{task_meta.get('user_text', '')}\n"
                            f"上一轮模型向用户提出的业务裁决问题：{pending_q.get('text', '')}\n"
                            f"用户已做出的明确选择：{choice}"
                            + (f"\n用户补充说明：{note}" if note else "")
                        )
                        saved_pinned_skills = list((task_meta.get("constraints") or {}).get("pinned_skills") or [])

                        def _bg_resume_answer() -> None:
                            emitted_error = False

                            def _emit(et: str, d: dict[str, Any]) -> None:
                                nonlocal emitted_error
                                if et == "TASK_ERROR":
                                    emitted_error = True
                                state.events.publish(task_id, et, d)

                            try:
                                cfg = state.model_profiles.get_active_config()
                                model = OpenAICompatibleAdapter(cfg)
                                agent = AutonomousWorkspaceAgent(
                                    work_dir=state.work_dir,
                                    model=model,
                                    access_mode=access_mode,
                                    confirm_callback=lambda req: state.request_user_confirmation(task_id, req),
                                    turbo_check=lambda tid=task_id: state.is_task_turbo(tid),
                                    skill_registry=state.skills,
                                    memory_store=state.memory,
                                    mcp_registry=state.mcp,
                                    project_root=state.project_root,
                                )
                                res_dict = agent.run_task(
                                    task_id=task_id,
                                    source_dir=Path(task_meta["source_root"]),
                                    output_root=Path(task_meta["output_root"]),
                                    user_text=answer_text,
                                    emit=_emit,
                                    is_revision=True,
                                    prior_context=prior_ctx,
                                    pinned_skills=saved_pinned_skills,
                                )
                                state.record_run_metrics(task_id, int(res_dict["revision"]), res_dict)
                            except Exception as exc:
                                if not emitted_error:
                                    state.events.publish(task_id, "TASK_ERROR", {"error": str(exc)})
                            finally:
                                state.events.mark_running(task_id, False)
                                state.end_task_run(task_id)

                        threading.Thread(target=_bg_resume_answer, daemon=True).start()
                        self._send_json(
                            HTTPStatus.ACCEPTED,
                            {
                                "task_id": task_id,
                                "stream": True,
                                "stream_url": f"/api/tasks/{task_id}/stream?after={after_cursor}",
                            },
                        )
                        return

                    # Legacy delivery_review pipeline clarification (e.g. T017 contract version disambiguation)
                    if not state.try_begin_task_run(task_id):
                        self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中。"})
                        return
                    try:
                        rt = state.get_runtime(use_llm=use_llm, enable_cache=True)
                        res = rt.answer_question_and_resume(
                            task_id=task_id,
                            question_id=q_id,
                            selected_option=choice,
                        )
                        res_dict = res.to_dict()
                        state.record_run_metrics(task_id, res.revision, res_dict)
                    finally:
                        state.end_task_run(task_id)
                    self._send_json(HTTPStatus.OK, res_dict)
                    return

                # POST /api/tasks/{task_id}/recover
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "recover":
                    task_id = _validate_task_id(parts[2])
                    if not state.try_begin_task_run(task_id):
                        self._send_json(HTTPStatus.CONFLICT, {"error": f"任务 {task_id} 正在执行中，暂不可并发对账。"})
                        return
                    try:
                        rt = state.get_runtime(use_llm=False, enable_cache=True)
                        receipts = rt.recover_task(task_id)
                    finally:
                        state.end_task_run(task_id)
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "task_id": task_id,
                            "reconciled": [
                                {
                                    "effect_key": r.effect_key,
                                    "state": r.state.value,
                                    "reconciled": r.reconciled,
                                    "attempt_count": r.attempt_count,
                                }
                                for r in receipts
                            ],
                        },
                    )
                    return

                # POST /api/tasks/{task_id}/cancel (non-blocking: immediately bumps epoch + wakes pending approvals!)
                if len(parts) == 4 and parts[0] == "api" and parts[1] == "tasks" and parts[3] == "cancel":
                    task_id = _validate_task_id(parts[2])
                    woken = state.cancel_pending_confirmations(task_id)
                    rt = state.get_runtime(use_llm=False, enable_cache=True)
                    new_epoch = rt.cancel_task(task_id)
                    self._send_json(
                        HTTPStatus.OK,
                        {
                            "task_id": task_id,
                            "state": "CANCELLED",
                            "execution_epoch": new_epoch,
                            "cancelled_confirmations": woken,
                        },
                    )
                    return

                # POST /api/tasks/{task_id}/revisions/{rev}/open-local
                if (
                    len(parts) == 6
                    and parts[0] == "api"
                    and parts[1] == "tasks"
                    and parts[3] == "revisions"
                    and parts[5] == "open-local"
                ):
                    task_id = _validate_task_id(parts[2])
                    rev = int(parts[4])
                    target_kind = str(body.get("target") or "folder")
                    rel_dir = self._resolve_verified_release_dir(task_id, rev)
                    if rel_dir is None or not rel_dir.exists():
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Published directory not found."})
                        return
                    allowed = self._allowed_release_filenames(rel_dir)
                    if target_kind == "folder":
                        open_path = rel_dir
                    elif target_kind in allowed:
                        open_path = rel_dir / target_kind
                    else:
                        self._send_json(HTTPStatus.FORBIDDEN, {"error": "Disallowed local open target."})
                        return
                    if sys.platform == "win32":
                        os.startfile(str(open_path))  # type: ignore[attr-defined]
                    self._send_json(HTTPStatus.OK, {"opened": str(open_path)})
                    return

                # POST /api/tasks/{task_id}/revisions/{rev}/export-to-workspace (non-overwriting copy!)
                if (
                    len(parts) == 6
                    and parts[0] == "api"
                    and parts[1] == "tasks"
                    and parts[3] == "revisions"
                    and parts[5] == "export-to-workspace"
                ):
                    import shutil

                    task_id = _validate_task_id(parts[2])
                    rev = int(parts[4])
                    filename = str(body.get("filename") or "")
                    rel_dir = self._resolve_verified_release_dir(task_id, rev)
                    if rel_dir is None or not rel_dir.exists():
                        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Published directory not found."})
                        return
                    allowed = self._allowed_release_filenames(rel_dir)
                    if filename not in allowed or not (rel_dir / filename).exists():
                        self._send_json(HTTPStatus.FORBIDDEN, {"error": "Disallowed export filename."})
                        return
                    task_meta = state._base_runtime.repo.get_task(task_id)
                    ws_dir = Path(task_meta["source_root"]).resolve()
                    src_file = rel_dir / filename
                    dst_file = ws_dir / filename
                    # Strictly non-overwriting: append _v2, _v3 if filename already exists!
                    counter = 2
                    while dst_file.exists():
                        dst_file = ws_dir / f"{src_file.stem}_v{counter}{src_file.suffix}"
                        counter += 1
                    shutil.copy2(src_file, dst_file)
                    self._send_json(HTTPStatus.OK, {"exported_path": str(dst_file), "filename": dst_file.name})
                    return

                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"Unknown endpoint: {path}"})
            except KeyError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"Missing field or unknown task: {exc}"})
            except (ValueError, json.JSONDecodeError) as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            except FileNotFoundError as exc:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": str(exc)})
            except PermissionError as exc:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": str(exc)})
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

    return WorkbenchHandler


def create_server(
    *,
    work_dir: Path,
    project_root: Path | None = None,
    host: str = "127.0.0.1",
    port: int = 8765,
) -> tuple[ThreadingHTTPServer, WorkbenchState]:
    if host not in ("127.0.0.1", "localhost"):
        raise ValueError("For Cloud PC security, Workbench server must bind strictly to 127.0.0.1.")
    root = (project_root or Path.cwd()).resolve()
    state = WorkbenchState(work_dir=work_dir, project_root=root)
    server = ThreadingHTTPServer((host, port), _make_handler(state))
    return server, state


def serve_workbench(
    *,
    work_dir: Path,
    project_root: Path | None = None,
    host: str = "127.0.0.1",
    port: int = 8765,
) -> None:
    server, _ = create_server(work_dir=work_dir, project_root=project_root, host=host, port=port)
    actual_port = server.server_address[1]
    print(f"Cloud PC Office Agent Workbench listening on http://{host}:{actual_port}", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
