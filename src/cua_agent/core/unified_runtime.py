"""Unified Task Runtime with adaptive route dispatch (Architecture Convergence).

Eliminates the dual-engine split by exposing ONE shared runtime owning:
- One SQLite `TaskRepository` (7 core tables + `execution_epoch` fencing)
- One `SnapshotManager` (Windows stable snapshot & lock classification)
- One `IndependentVerifier` (delivery review + generic deliverable verification)
- One `SafePublisher` (Windows MoveFileExW non-overwriting publish & crash reconciliation)
- One `SkillRegistry`, `UserMemoryStore`, and `MCPRegistry`

Routing policy (`route_execution_mode`):
- High-determinism / structured multi-turn ledger-review workflows -> `"dag_lineage"` (`AgentRuntime`)
- Open-ended workspace, office editing, web research, scripting, MCP -> `"autonomous_react"` (`AutonomousWorkspaceAgent`)
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Callable, Literal

from cua_agent.adapters.model import ModelAdapter
from cua_agent.core.autonomous import AutonomousWorkspaceAgent, ConfirmCallback, EventCallback
from cua_agent.core.memory import UserMemoryStore
from cua_agent.core.runtime import AgentRuntime
from cua_agent.core.skills import SkillRegistry
from cua_agent.delivery.publish import PublishReceipt, SafePublisher
from cua_agent.delivery.verify import IndependentVerifier
from cua_agent.storage.repo import TaskRepository
from cua_agent.tools.files import SnapshotManager
from cua_agent.tools.mcp_client import MCPRegistry

ExecutionRoute = Literal["dag_lineage", "autonomous_react"]

_DELIVERY_REVIEW_HINT_RE = re.compile(
    r"(齐套|验收单|缺件|交付包|台账|核对清单|合同.*验收|只放验收单|已验收)",
    re.IGNORECASE,
)


def route_execution_mode(
    *,
    user_text: str,
    source_dir: Path,
    requested_mode: str = "auto",
    has_llm: bool = True,
    existing_intent: str | None = None,
) -> ExecutionRoute:
    """Route a task cleanly between deterministic DAG+Lineage and Autonomous ReAct."""
    mode = str(requested_mode or "auto").strip().lower()
    if mode in ("pipeline", "dag", "dag_lineage"):
        return "dag_lineage"
    if mode in ("autonomous", "autonomous_react", "react"):
        return "autonomous_react" if has_llm else "dag_lineage"

    # Auto-routing based on existing task intent or structured delivery-review signals
    if existing_intent == "delivery_review":
        return "dag_lineage"
    if not has_llm:
        return "dag_lineage"

    has_xlsx = False
    try:
        if source_dir.exists() and source_dir.is_dir():
            has_xlsx = any(source_dir.glob("*.xlsx"))
    except OSError:
        has_xlsx = False

    if has_xlsx and _DELIVERY_REVIEW_HINT_RE.search(user_text or ""):
        return "dag_lineage"
    return "autonomous_react"


class UnifiedTaskRuntime:
    """Single converged runtime sharing SQLite state, verifier, publisher, and policies."""

    def __init__(
        self,
        *,
        work_dir: Path,
        project_root: Path | None = None,
        skill_registry: SkillRegistry | None = None,
        memory_store: UserMemoryStore | None = None,
        mcp_registry: MCPRegistry | None = None,
    ) -> None:
        self.work_dir = work_dir.resolve()
        self.project_root = (project_root or Path(__file__).resolve().parents[3]).resolve()
        self.repo = TaskRepository(self.work_dir / "state" / "runtime.db")
        self.snapshot_mgr = SnapshotManager()
        self.verifier = IndependentVerifier(self.snapshot_mgr)
        self.publisher = SafePublisher(self.repo, self.snapshot_mgr)
        self.skills = skill_registry or SkillRegistry(
            builtin_dir=self.project_root / "skills",
            user_dir=self.work_dir / "skills",
        )
        self.memory = memory_store or UserMemoryStore(work_dir=self.work_dir)
        self.mcp = mcp_registry or MCPRegistry(work_dir=self.work_dir)
        self._shared_snapshots: dict[str, Any] = {}

    def build_dag_runtime(
        self,
        *,
        model: ModelAdapter | None,
        enable_cache: bool = True,
    ) -> AgentRuntime:
        rt = AgentRuntime(work_dir=self.work_dir, model=model, enable_cache=enable_cache)
        # Share the exact same repository, snapshot manager, verifier, publisher, and snapshot cache
        rt.repo = self.repo
        rt.snapshot_mgr = self.snapshot_mgr
        rt.verifier = self.verifier
        rt.publisher = self.publisher
        rt._snapshots = self._shared_snapshots
        return rt

    def build_autonomous_agent(
        self,
        *,
        model: ModelAdapter,
        access_mode: str = "full_with_confirm",
        confirm_callback: ConfirmCallback | None = None,
        turbo_check: Callable[[], bool] | None = None,
        max_turns: int = 32,
        enable_context_compression: bool = True,
    ) -> AutonomousWorkspaceAgent:
        return AutonomousWorkspaceAgent(
            work_dir=self.work_dir,
            model=model,
            max_turns=max_turns,
            access_mode=access_mode,
            confirm_callback=confirm_callback,
            turbo_check=turbo_check,
            skill_registry=self.skills,
            memory_store=self.memory,
            mcp_registry=self.mcp,
            project_root=self.project_root,
            repo=self.repo,
            snapshot_mgr=self.snapshot_mgr,
            publisher=self.publisher,
            verifier=self.verifier,
            enable_context_compression=enable_context_compression,
        )

    def run_task(
        self,
        *,
        task_id: str,
        source_dir: Path,
        output_root: Path,
        user_text: str,
        model: ModelAdapter | None,
        requested_mode: str = "auto",
        enable_cache: bool = True,
        access_mode: str = "full_with_confirm",
        emit: EventCallback | None = None,
        confirm_callback: ConfirmCallback | None = None,
        turbo_check: Callable[[], bool] | None = None,
        pinned_skills: list[str] | None = None,
        pinned_files: list[str] | None = None,
        enable_context_compression: bool = True,
    ) -> dict[str, Any]:
        route = route_execution_mode(
            user_text=user_text,
            source_dir=source_dir,
            requested_mode=requested_mode,
            has_llm=model is not None,
        )
        cb = emit or (lambda _et, _d: None)
        if route == "autonomous_react" and model is not None:
            agent = self.build_autonomous_agent(
                model=model,
                access_mode=access_mode,
                confirm_callback=confirm_callback,
                turbo_check=turbo_check,
                enable_context_compression=enable_context_compression,
            )
            res = agent.run_task(
                task_id=task_id,
                source_dir=source_dir,
                output_root=output_root,
                user_text=user_text,
                emit=cb,
                is_revision=False,
                pinned_skills=pinned_skills,
                pinned_files=pinned_files,
            )
            res["route"] = "autonomous_react"
            return res

        cb("STATUS", {"phase": "PIPELINE", "message": "统一运行时已路由至【DAG 血缘增量引擎】执行…"})
        rt = self.build_dag_runtime(model=model, enable_cache=enable_cache)
        run_res = rt.create_and_run(
            task_id=task_id,
            source_dir=source_dir,
            output_root=output_root,
            user_text=user_text,
        )
        res_dict = run_res.to_dict()
        res_dict["route"] = "dag_lineage"
        if run_res.state.value == "WAITING_INPUT" and run_res.pending_question:
            cb("ASK_USER", {"question": run_res.pending_question})
        elif run_res.state.value in ("SUCCEEDED", "PARTIAL"):
            cb("VERIFIED_PUBLISHED", res_dict)
        else:
            cb("TASK_ERROR", {"error": run_res.message or f"任务结束状态：{run_res.state.value}"})
        return res_dict

    def revise_task(
        self,
        *,
        task_id: str,
        new_instruction: str,
        model: ModelAdapter | None,
        requested_mode: str = "auto",
        enable_cache: bool = True,
        force_refresh_snapshot: bool = False,
        access_mode: str = "full_with_confirm",
        emit: EventCallback | None = None,
        confirm_callback: ConfirmCallback | None = None,
        turbo_check: Callable[[], bool] | None = None,
        pinned_skills: list[str] | None = None,
        pinned_files: list[str] | None = None,
        prior_context: str | None = None,
        enable_context_compression: bool = True,
    ) -> dict[str, Any]:
        task_meta = self.repo.get_task(task_id)
        existing_intent = (task_meta.get("constraints") or {}).get("intent", "")
        route = route_execution_mode(
            user_text=new_instruction,
            source_dir=Path(task_meta["source_root"]),
            requested_mode="dag_lineage" if existing_intent == "delivery_review" else requested_mode,
            has_llm=model is not None,
            existing_intent=existing_intent,
        )
        cb = emit or (lambda _et, _d: None)
        if route == "autonomous_react" and model is not None:
            agent = self.build_autonomous_agent(
                model=model,
                access_mode=access_mode,
                confirm_callback=confirm_callback,
                turbo_check=turbo_check,
                enable_context_compression=enable_context_compression,
            )
            saved_skills = list((task_meta.get("constraints") or {}).get("pinned_skills") or [])
            res = agent.run_task(
                task_id=task_id,
                source_dir=Path(task_meta["source_root"]),
                output_root=Path(task_meta["output_root"]),
                user_text=new_instruction,
                emit=cb,
                is_revision=True,
                prior_context=prior_context or f"上一轮用户指令：{task_meta['user_text']}",
                pinned_skills=pinned_skills or saved_skills,
                pinned_files=pinned_files,
            )
            res["route"] = "autonomous_react"
            return res

        cb("STATUS", {"phase": "PIPELINE", "message": "统一运行时已路由至【DAG 增量约束补丁与血缘复用】…"})
        rt = self.build_dag_runtime(model=model, enable_cache=enable_cache)
        run_res = rt.revise_and_run(
            task_id=task_id,
            new_instruction=new_instruction,
            force_refresh_snapshot=force_refresh_snapshot,
        )
        res_dict = run_res.to_dict()
        res_dict["route"] = "dag_lineage"
        if run_res.state.value == "WAITING_INPUT" and run_res.pending_question:
            cb("ASK_USER", {"question": run_res.pending_question})
        elif run_res.state.value in ("SUCCEEDED", "PARTIAL"):
            cb("VERIFIED_PUBLISHED", res_dict)
        else:
            cb("TASK_ERROR", {"error": run_res.message or f"任务结束状态：{run_res.state.value}"})
        return res_dict

    def recover_task(self, task_id: str) -> list[PublishReceipt]:
        rt = self.build_dag_runtime(model=None, enable_cache=True)
        return rt.recover_task(task_id)

    def cancel_task(self, task_id: str) -> int:
        rt = self.build_dag_runtime(model=None, enable_cache=True)
        return rt.cancel_task(task_id)
