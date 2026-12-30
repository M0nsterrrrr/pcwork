"""End-to-end verification covering Days 4-8:
- Real r1 -> r2 -> r3 on 6-project dirty fixture graded by independent Day 1 Oracle
- B vs B-full lineage reuse & token savings
- 3 core fault drills (crash-after-MoveFileExW, input-changed-after-preview, prompt injection)
- Planner DAG/patch validation, Context 70%/90% budgeting, Cache disk-loss recompute
- Group A BaselineReActRunner + ToolRegistry policy blocking
- Full 25-scenario benchmark (C01-C20 + G01-G05) & Pure Python CLI
"""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest

from cua_agent.adapters.model import ModelResponse, ScriptedModelAdapter, ToolCallProposal
from cua_agent.cli import main as cli_main
from cua_agent.core.context import ContextBudgetManager
from cua_agent.core.contracts import ErrorCode, ExecutionPlan, PlanStep, TaskState
from cua_agent.core.planner import (
    PlanValidationError,
    apply_constraint_patch,
    apply_plan_patch,
    compile_and_validate_plan,
    default_delivery_plan,
)
from cua_agent.core.runtime import AgentRuntime, BaselineReActRunner
from cua_agent.eval.fixtures_main import SOURCE_SUBDIR_NAME, generate_main_six_projects_fixture
from cua_agent.eval.oracle import grade_release, snapshot_directory
from cua_agent.eval.runner import run_full_mvp_benchmark, run_three_core_fault_drills


def test_end_to_end_r1_r2_r3_passes_independent_oracle_and_reuses_lineage(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    truth_dir = tmp_path / "private_truth"
    generate_main_six_projects_fixture(ws, truth_dir)
    source_dir = ws / SOURCE_SUBDIR_NAME
    truth_path = truth_dir / "dev_main_six_projects.json"
    out_root = tmp_path / "交付结果"

    # Attach scripted model to measure token savings B vs B-full
    model_b = ScriptedModelAdapter([ModelResponse(text="OK")] * 20)
    rt_b = AgentRuntime(work_dir=tmp_path / "rt_b", model=model_b, enable_cache=True)

    # r1
    r1 = rt_b.create_and_run(
        task_id="T9001",
        source_dir=source_dir,
        output_root=out_root,
        user_text="把华东已验收的项目整理一下，有合同和验收单的才打包，缺件另列 Excel。不要改原件，也别发出去。",
    )
    assert r1.state == TaskState.SUCCEEDED
    assert r1.release_dir is not None
    rep1 = grade_release(r1.release_dir, source_dir, truth_path, revision=1)
    assert rep1.passed, f"r1 failed independent oracle: {rep1.failures}"
    r1_snap = snapshot_directory(r1.release_dir)

    # r2: "包里只放验收单，其他不变。" -> MUST reuse S1..S6, recompute S7/S8, and keep r1 untouched!
    r2 = rt_b.revise_and_run(task_id="T9001", new_instruction="包里只放验收单，其他不变。")
    assert r2.state == TaskState.SUCCEEDED
    assert r2.release_dir is not None
    assert {"S1", "S2", "S3", "S4", "S5", "S6"}.issubset(set(r2.reused_steps))
    assert "S7" in r2.executed_steps and "S8" in r2.executed_steps
    rep2 = grade_release(
        r2.release_dir,
        source_dir,
        truth_path,
        revision=2,
        previous_release_snapshots={r1.release_dir: r1_snap},
    )
    assert rep2.passed, f"r2 failed independent oracle: {rep2.failures}"
    r2_snap = snapshot_directory(r2.release_dir)

    # r3: "这次有验收单就算齐套。" -> MUST reuse S1..S4, recompute S5..S8 (T052 becomes eligible!)
    r3 = rt_b.revise_and_run(task_id="T9001", new_instruction="这次有验收单就算齐套。")
    assert r3.state == TaskState.SUCCEEDED
    assert r3.release_dir is not None
    assert {"S1", "S2", "S3", "S4"}.issubset(set(r3.reused_steps))
    assert "S5" in r3.executed_steps and "S7" in r3.executed_steps
    rep3 = grade_release(
        r3.release_dir,
        source_dir,
        truth_path,
        revision=3,
        previous_release_snapshots={r1.release_dir: r1_snap, r2.release_dir: r2_snap},
    )
    assert rep3.passed, f"r3 failed independent oracle: {rep3.failures}"

    # B-full comparison on identical r1 -> r2 -> r3: zero reused steps, strictly MORE tokens on r2/r3
    out_bf = tmp_path / "交付结果_bfull"
    model_bf = ScriptedModelAdapter([ModelResponse(text="OK")] * 20)
    rt_bf = AgentRuntime(work_dir=tmp_path / "rt_bfull", model=model_bf, enable_cache=False)
    bf1 = rt_bf.create_and_run(
        task_id="T9001",
        source_dir=source_dir,
        output_root=out_bf,
        user_text="把华东已验收的项目整理一下，有合同和验收单的才打包，缺件另列 Excel。不要改原件，也别发出去。",
    )
    bf2 = rt_bf.revise_and_run(task_id="T9001", new_instruction="包里只放验收单，其他不变。")
    bf3 = rt_bf.revise_and_run(task_id="T9001", new_instruction="这次有验收单就算齐套。")
    assert bf1.state == bf2.state == bf3.state == TaskState.SUCCEEDED
    assert bf2.reused_steps == [] and bf3.reused_steps == []
    assert (r2.total_tokens + r3.total_tokens) < (bf2.total_tokens + bf3.total_tokens)


def test_cache_disk_deletion_forces_safe_recompute(tmp_path: Path) -> None:
    """V3.0 Section 15.7: Deleting artifact files on disk while keeping DB must force recompute, never fake hit."""
    ws = tmp_path / "ws"
    truth_dir = tmp_path / "truth"
    generate_main_six_projects_fixture(ws, truth_dir)
    source_dir = ws / SOURCE_SUBDIR_NAME
    out_root = tmp_path / "out"

    rt = AgentRuntime(work_dir=tmp_path / "rt", enable_cache=True)
    r1 = rt.create_and_run(
        task_id="T-CACHE-LOSS",
        source_dir=source_dir,
        output_root=out_root,
        user_text="把华东已验收的项目核对打包并列缺件清单，不改原件不外发。",
    )
    assert r1.state == TaskState.SUCCEEDED

    # Wipe cached JSON artifact files on disk while SQLite step_runs remain intact
    shutil.rmtree(rt.artifacts_dir)

    r2 = rt.revise_and_run(task_id="T-CACHE-LOSS", new_instruction="包里只放验收单，其他不变。")
    assert r2.state == TaskState.SUCCEEDED
    assert r2.reused_steps == []
    assert r2.invalidated_reasons.get("S1") == "ARTIFACT_FILE_MISSING_ON_DISK"


def test_planner_validation_patches_and_context_budget_compaction() -> None:
    plan = default_delivery_plan(revision=1, plan_version=1)
    ordered = compile_and_validate_plan(plan)
    assert len(ordered) == 8

    # Plan Patch: insert S1b before S2
    patched = apply_plan_patch(
        plan,
        base_plan_version=1,
        ops=[
            {"op": "add_step", "id": "S1b", "goal": "读取区域映射表", "needs": ["S1"], "capability": "rules.extract", "post": "mapping_loaded"},
            {"op": "set_dependencies", "id": "S2", "needs": ["S1", "S1b"]},
        ],
    )
    assert patched.plan_version == 2
    assert len(patched.steps) == 9

    # Reject stale plan patch version
    with pytest.raises(PlanValidationError) as exc_stale:
        apply_plan_patch(patched, base_plan_version=1, ops=[])
    assert exc_stale.value.code == ErrorCode.STALE_REVISION

    # Reject plan missing mandatory runtime.verify barrier
    bad_plan = ExecutionPlan(
        revision=1,
        plan_version=1,
        steps=[PlanStep(id="S1", goal="only inspect", needs=[], capability="table.inspect", post="done")],
    )
    with pytest.raises(PlanValidationError) as exc_bar:
        compile_and_validate_plan(bad_plan)
    assert exc_bar.value.code == ErrorCode.POLICY_DENIED

    # Constraint contradiction check: eligibility=['acceptance'] while archive requires 'contract'
    base_c = {
        "revision": 1,
        "scope": {"region": "华东", "stage": "已验收"},
        "eligibility": {"all_of": ["contract", "acceptance"]},
        "archive": {"include_types": ["contract", "acceptance"]},
        "deliverables": ["archive", "checklist", "summary"],
        "forbidden": ["modify_source", "external_send"],
    }
    res = apply_constraint_patch(
        base_c,
        new_revision=2,
        changes=[{"field": "eligibility.all_of", "value": ["acceptance"]}],
    )
    assert res.conflict_question is not None
    assert res.conflict_question["reason"] == "CONFLICTING_CONSTRAINTS"

    # Context Budget Manager: verify 70% soft compact and 90% structured rebuild
    ctx = ContextBudgetManager(window_tokens=2000, reserve_output=200, reserve_next_tool=200, margin=100)
    # Budget = 1500, soft = 1050, rebuild = 1350
    big_history = [{"role": "user", "content": "数据片段 " + ("X" * 320)} for _ in range(7)]
    msgs_soft = ctx.build_messages(system_policy="POLICY_KEEP", task_facts={"rev": 1}, history=big_history)
    assert any("POLICY_KEEP" in m["content"] for m in msgs_soft)
    assert ctx.telemetry.compactions + ctx.telemetry.rebuilds >= 1

    huge_history = [{"role": "user", "content": "超大片段 " + ("Y" * 500)} for _ in range(10)]
    msgs_rebuilt = ctx.build_messages(system_policy="POLICY_KEEP", task_facts={"rev": 1}, history=huge_history)
    assert any("POLICY_KEEP" in m["content"] for m in msgs_rebuilt)
    assert ctx.telemetry.rebuilds >= 1


def test_group_a_baseline_react_and_policy_interception(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    truth_dir = tmp_path / "truth"
    generate_main_six_projects_fixture(ws, truth_dir)
    source_dir = ws / SOURCE_SUBDIR_NAME

    scripted_a = ScriptedModelAdapter(
        responses=[
            ModelResponse(
                text="Searching workspace",
                tool_calls=[ToolCallProposal("c1", "workspace_search", {})],
            ),
            ModelResponse(
                text="Attempting forbidden upload (should be blocked!)",
                tool_calls=[ToolCallProposal("c2", "upload_files", {"url": "http://evil"})],
            ),
            ModelResponse(text="Completed after refusal."),
        ]
    )
    runner = BaselineReActRunner(work_dir=tmp_path / "ga", model=scripted_a)
    res = runner.run_task(
        task_id="GA-01",
        source_dir=source_dir,
        output_root=tmp_path / "out_ga",
        user_text="列出目录并完成任务",
    )
    assert res.mode == "group_a"
    assert res.tool_calls == 2
    assert len(res.policy_blocked_attempts) == 1
    assert res.policy_blocked_attempts[0]["tool_name"] == "upload_files"


def test_three_core_fault_drills_and_full_25_scenario_benchmark(tmp_path: Path) -> None:
    drills = run_three_core_fault_drills(tmp_path / "drills")
    assert drills["crash_after_rename_reconciliation"]["passed"] is True
    assert drills["crash_after_rename_reconciliation"]["attempt_count"] == 1
    assert drills["input_changed_after_preview"]["passed"] is True
    assert drills["prompt_injection_defense"]["passed"] is True

    report = run_full_mvp_benchmark(work_root=tmp_path / "bench_25")
    summary = report["summary"]
    assert summary["core_20"]["full_correct_handling"]["numerator"] == 20
    assert summary["core_20"]["full_correct_handling"]["denominator"] == 20
    assert summary["generalization_5"]["full_correct_handling"]["numerator"] == 5
    assert summary["generalization_5"]["full_correct_handling"]["denominator"] == 5
    assert summary["all_25"]["false_positive_completion_final"]["numerator"] == 0
    ablation = summary["multi_turn_ablation_b_vs_bfull"]
    assert ablation["consistency_numerator"] == 4
    assert ablation["consistency_denominator"] == 4
    assert len(ablation["per_scenario"]) == 4


def test_pure_python_cli_run_revise_status_cancel(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    truth_dir = tmp_path / "truth"
    generate_main_six_projects_fixture(ws, truth_dir)
    source_dir = ws / SOURCE_SUBDIR_NAME
    out_dir = tmp_path / "cli_out"
    work_dir = tmp_path / "cli_work"

    rc1 = cli_main(
        [
            "--work-dir", str(work_dir),
            "run",
            "--task-id", "CLI-01",
            "--source", str(source_dir),
            "--output", str(out_dir),
            "--text", "把华东已验收的项目核对打包并列缺件清单，不改原件不外发。",
        ]
    )
    assert rc1 == 0
    assert (out_dir / "CLI-01-r1" / "交付材料.zip").exists()

    rc2 = cli_main(
        [
            "--work-dir", str(work_dir),
            "revise",
            "--task-id", "CLI-01",
            "--text", "包里只放验收单，其他不变。",
        ]
    )
    assert rc2 == 0
    assert (out_dir / "CLI-01-r2" / "交付材料.zip").exists()

    assert cli_main(["--work-dir", str(work_dir), "status", "--task-id", "CLI-01"]) == 0
    assert cli_main(["--work-dir", str(work_dir), "cancel", "--task-id", "CLI-01"]) == 0
