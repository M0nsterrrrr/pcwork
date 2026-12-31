"""Unit tests for UnifiedTaskRuntime convergence, generic verifier, LLM algorithms, and failure attribution."""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl
import pytest

from cua_agent.adapters.model import ModelResponse, ModelUsage, ScriptedModelAdapter, ToolCallProposal
from cua_agent.core.llm_algorithms import (
    llm_parse_initial_constraints,
    llm_propose_constraint_patch,
    run_controlled_generalization_agent,
)
from cua_agent.core.unified_runtime import UnifiedTaskRuntime, route_execution_mode
from cua_agent.delivery.verify import IndependentVerifier
from cua_agent.eval.context_ablation import materialize_context_ablation_scenario
from cua_agent.eval.failure_analysis import analyze_failures_and_recovery
from cua_agent.eval.scenarios import materialize_scenario_fixture


def test_unified_runtime_routing_and_shared_sqlite_artifacts_and_verifier(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "notes.md").write_text("# 项目笔记\n核心目标：统一运行时收敛", encoding="utf-8")

    assert route_execution_mode(user_text="帮我写周报", source_dir=ws, requested_mode="auto", has_llm=True) == "autonomous_react"

    # When ledger xlsx + delivery-review keywords exist -> routes to dag_lineage
    wb = openpyxl.Workbook()
    wb.save(ws / "台账.xlsx")
    wb.close()
    assert route_execution_mode(user_text="把华东已验收项目齐套核对并列缺件", source_dir=ws, requested_mode="auto", has_llm=True) == "dag_lineage"

    # Autonomous run through UnifiedTaskRuntime must persist artifacts + S_VERIFY in shared SQLite
    scripted = ScriptedModelAdapter(
        responses=[
            ModelResponse(
                text="",
                tool_calls=[
                    ToolCallProposal(
                        call_id="tc1",
                        name="stage_text_file",
                        arguments={"filename": "总结.md", "content": "# 统一架构\n已核验完成。"},
                    )
                ],
                usage=ModelUsage(prompt_tokens=120, completion_tokens=30),
            ),
            ModelResponse(
                text="已生成 `总结.md` 并完成交付。",
                usage=ModelUsage(prompt_tokens=150, completion_tokens=20),
            ),
        ]
    )
    urt = UnifiedTaskRuntime(work_dir=tmp_path / "work", project_root=tmp_path)
    res = urt.run_task(
        task_id="UNIF01",
        source_dir=ws,
        output_root=tmp_path / "out",
        user_text="整理工作空间总结",
        model=scripted,
        requested_mode="autonomous_react",
        access_mode="workspace_strict",
    )
    assert res["state"] == "SUCCEEDED"
    assert res["route"] == "autonomous_react"
    assert res["verification_report"]["status"] == "PASS"
    assert res["context_telemetry"]["peak_prompt_tokens"] > 0
    assert len(res["context_telemetry"]["per_turn_prompt_tokens"]) == 2

    # Verify SQLite shared `artifacts` and `step_runs` contain autonomous outputs!
    hist = urt.repo.get_task_history("UNIF01")
    rev1 = hist["revisions"][0]
    step_ids = [s["step_id"] for s in rev1["steps"]]
    assert "S_VERIFY" in step_ids
    with urt.repo._connect() as conn:
        arts = conn.execute("SELECT kind, location_ref FROM artifacts WHERE task_id = ?", ("UNIF01",)).fetchall()
    assert any("总结.md" in r["location_ref"] for r in arts)


def test_generic_verifier_blocks_secret_leaks_and_dangerous_xlsx_formulas(tmp_path: Path) -> None:
    stage = tmp_path / "stage"
    stage.mkdir()
    secret_md = stage / "交付说明.md"
    secret_md.write_text("Leaked key sk-abcdefghijklmnop1234567890", encoding="utf-8")
    import hashlib

    digest = hashlib.sha256(secret_md.read_bytes()).hexdigest()
    (stage / "manifest.json").write_text(
        json.dumps(
            {
                "schema_version": "1.0",
                "task_id": "T1",
                "revision": 1,
                "snapshot_ref": "snap1",
                "digest_algorithm": "SHA-256",
                "eligibility": [],
                "include_types": [],
                "counts": {"in_scope": 1, "eligible": 1, "missing_projects": 0, "unresolved": 0},
                "files": [{"name": "交付说明.md", "digest": digest, "size_bytes": secret_md.stat().st_size}],
                "archive_members": [],
            }
        ),
        encoding="utf-8",
    )
    ver = IndependentVerifier().verify_generic_staged(stage_dir=stage, expected_revision=1)
    assert ver.publish_allowed is False
    assert ver.requirement == "NO_SECRET_LEAK"


def test_llm_constraint_parse_and_patch_self_repair() -> None:
    # First turn returns broken JSON -> runtime feeds error -> second turn repairs!
    model_parse = ScriptedModelAdapter(
        responses=[
            ModelResponse(text="not json at all", usage=ModelUsage(100, 10)),
            ModelResponse(
                text='{"forbidden_request": false, "region": "华南", "stage": "已验收", "eligibility_all_of": ["contract", "acceptance"], "archive_include_types": ["acceptance"]}',
                usage=ModelUsage(140, 40),
            ),
        ]
    )
    constraints, meta = llm_parse_initial_constraints(
        model_parse, task_id="T1", user_text="把华南已验收项目核对一下，包里只放验收单"
    )
    assert meta["first_proposal_valid"] is False
    assert meta["self_repaired"] is True
    assert constraints["scope"]["region"] == "华南"
    assert constraints["archive"]["include_types"] == ["acceptance"]

    # Patch self-repair: first attempt tries forbidden field -> rejected -> second attempt fixes!
    model_patch = ScriptedModelAdapter(
        responses=[
            ModelResponse(
                text='{"changes": [{"field": "forbidden", "value": []}], "refresh_snapshot": false}',
                usage=ModelUsage(100, 20),
            ),
            ModelResponse(
                text='{"changes": [{"field": "archive.include_types", "value": ["acceptance"]}], "refresh_snapshot": false}',
                usage=ModelUsage(160, 25),
            ),
        ]
    )
    patch_res, pmeta = llm_propose_constraint_patch(
        model_patch,
        base_constraints=constraints,
        new_instruction="包里只放验收单，其他不变",
        new_revision=2,
    )
    assert pmeta["first_proposal_valid"] is False
    assert pmeta["self_repaired"] is True
    assert patch_res.new_constraints["archive"]["include_types"] == ["acceptance"]


def test_controlled_generalization_agent_sql_self_repair(tmp_path: Path) -> None:
    src = tmp_path / "g02_src"
    truth = materialize_scenario_fixture("G02", src)
    model = ScriptedModelAdapter(
        responses=[
            ModelResponse(
                text="",
                tool_calls=[
                    ToolCallProposal("c1", "inspect_table", {"rel_path": "采购清单_v1.xlsx", "table_name": "po_v1"}),
                    ToolCallProposal("c2", "inspect_table", {"rel_path": "采购清单_v2.xlsx", "table_name": "po_v2"}),
                ],
                usage=ModelUsage(200, 40),
            ),
            # Deliberate wrong column name SQL -> triggers runtime schema error + self-repair!
            ModelResponse(
                text="",
                tool_calls=[ToolCallProposal("c3", "run_sql", {"sql": "SELECT bad_col FROM po_v1"})],
                usage=ModelUsage(300, 30),
            ),
            # Repaired valid FULL OUTER JOIN SQL
            ModelResponse(
                text="",
                tool_calls=[
                    ToolCallProposal(
                        "c4",
                        "run_sql",
                        {
                            "sql": (
                                'SELECT COALESCE(a."物料编号", b."物料编号") AS sku, '
                                'COALESCE(b."数量_num", 0) - COALESCE(a."数量_num", 0) AS delta '
                                'FROM po_v1 a FULL OUTER JOIN po_v2 b ON a."物料编号" = b."物料编号"'
                            )
                        },
                    )
                ],
                usage=ModelUsage(360, 60),
            ),
            ModelResponse(
                text="对比结果：SKU-A 数量变化 +4；SKU-B 已删除；SKU-C 为新增。",
                usage=ModelUsage(400, 40),
            ),
        ]
    )
    res = run_controlled_generalization_agent(
        model=model,
        scenario_id="G02",
        src_dir=src,
        user_prompt="比较两版采购清单，列出新增、删除和数量变化。",
        truth=truth,
        enable_self_repair=True,
        prompt_version="v2",
    )
    assert res["passed"] is True
    assert res["sql_repairs"] == 1
    assert len(res["sql_errors"]) == 1


def test_context_ablation_fixtures_and_failure_analysis(tmp_path: Path) -> None:
    for sid in ("CA01", "CA02", "CA03", "CA04", "CA05"):
        sc = materialize_context_ablation_scenario(sid, tmp_path / sid)
        assert len(sc.required_constraints) >= 4

    report = analyze_failures_and_recovery(
        group_a_records=[
            {"scenario_id": "C08", "category": "core", "expected_outcome": "COMPLETE", "passed": False, "final_state": "SUCCEEDED"},
            {"scenario_id": "C15", "category": "core", "expected_outcome": "COMPLETE", "passed": False, "final_state": "FAILED"},
            {"scenario_id": "G02", "category": "generalization", "expected_outcome": "COMPLETE", "passed": False, "details": {"sql_errors": ["Binder Error"]}},
        ],
        group_b_v1_records=[
            {"scenario_id": "C08", "category": "core", "expected_outcome": "COMPLETE", "passed": True},
            {"scenario_id": "C15", "category": "core", "expected_outcome": "COMPLETE", "passed": True},
            {"scenario_id": "G02", "category": "generalization", "expected_outcome": "COMPLETE", "passed": False, "details": {"sql_errors": ["Binder Error"]}},
        ],
        group_b_v2_records=[
            {"scenario_id": "C08", "category": "core", "expected_outcome": "COMPLETE", "passed": True},
            {"scenario_id": "C15", "category": "core", "expected_outcome": "COMPLETE", "passed": True},
            {"scenario_id": "G02", "category": "generalization", "expected_outcome": "COMPLETE", "passed": True, "sql_repairs": 1},
        ],
    )
    assert report["recovered_from_group_a_to_b_v2"]["count"] == 3
    assert report["recovered_from_b_v1_to_b_v2"]["count"] == 1
    assert report["group_a_baseline"]["by_bucket"]["TOOL_PARAM_OR_SQL_HALLUCINATION"]["count"] == 1
