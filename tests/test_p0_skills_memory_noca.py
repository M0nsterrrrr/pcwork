"""P0 tests: Progressive SKILL.md engine, Long-Term UserMemoryStore, NOCA Diff/Backup/Rollback & Evidence Gate."""

from __future__ import annotations

import json
import threading
import urllib.request
from pathlib import Path
from typing import Any

import pytest

from cua_agent.adapters.model import ModelAdapter, ModelResponse, ModelUsage, ToolCallProposal
from cua_agent.core.autonomous import (
    AutonomousToolbox,
    AutonomousWorkspaceAgent,
    restore_backup,
)
from cua_agent.core.contracts import TaskState
from cua_agent.core.memory import UserMemoryStore
from cua_agent.core.skills import SkillRegistry
from cua_agent.tools.files import AuthorizedRoot
from cua_agent.web.server import create_server

PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_progressive_skill_registry_layers_toggle_and_custom_override(tmp_path: Path) -> None:
    reg = SkillRegistry(builtin_dir=PROJECT_ROOT / "skills", user_dir=tmp_path / "user_skills")
    catalog = reg.get_catalog()
    names = {c["name"] for c in catalog}
    assert {"resume-formatter", "office-audit", "config-tuner", "web-researcher"}.issubset(names)
    # Layer 1 catalog MUST NOT carry full body text
    for item in catalog:
        assert "body" not in item

    # Layer 2 on-demand load returns full SOP
    cfg_skill = reg.load_skill("config-tuner")
    assert cfg_skill is not None
    assert "workspace_find" in cfg_skill.body

    # Disable hides from active catalog & load_skill
    reg.set_enabled("config-tuner", False)
    assert reg.load_skill("config-tuner") is None
    assert "config-tuner" not in {c["name"] for c in reg.get_catalog()}
    reg.set_enabled("config-tuner", True)
    assert reg.load_skill("config-tuner") is not None

    # Save custom user skill & delete it
    created = reg.save_user_skill(
        name="weekly-report",
        description="周报汇总 SOP",
        triggers=["周报", "汇报"],
        body="# 周报规范\n1. 先列成果\n2. 再列风险",
    )
    assert created.source == "user"
    assert reg.load_skill("weekly-report") is not None
    assert reg.delete_user_skill("weekly-report") is True
    assert reg.load_skill("weekly-report") is None


def test_user_memory_store_persistence_secret_guard_and_auto_anchors(tmp_path: Path) -> None:
    mem = UserMemoryStore(work_dir=tmp_path / "work")
    it1 = mem.upsert(key="env:steam_dir", value=r"G:\Steam", category="environment")
    assert it1["category"] == "environment"
    # Upsert same key updates in place without duplicating
    it2 = mem.upsert(key="env:steam_dir", value=r"G:\Steam\steamapps", category="environment")
    assert len(mem.list_items()) == 1
    assert it2["value"] == r"G:\Steam\steamapps"

    # Secret guard must block API keys
    with pytest.raises(ValueError, match="密钥"):
        mem.upsert(key="api", value="sk-1234567890abcdef123456")

    # Persistence across fresh instance
    mem2 = UserMemoryStore(work_dir=tmp_path / "work")
    assert len(mem2.to_prompt_summary()) == 1

    # Auto environment anchor extraction skips temp dirs & keeps real dirs
    anchors = mem2.auto_record_environment_anchors(
        {r"G:\GameCfg\csgo\autoexec.cfg", r"C:\Users\Admin\AppData\Local\Temp\foo.txt"}
    )
    assert len(anchors) == 1
    assert "GameCfg" in anchors[0]["value"]

    assert mem2.delete(it1["id"]) is True
    assert mem2.clear() == 1
    assert mem2.list_items() == []


def test_noca_diff_approval_prewrite_backup_and_one_click_rollback(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    target = tmp_path / "external" / "autoexec.cfg"
    target.parent.mkdir(parents=True)
    original_content = 'bind "v" "noclip"\necho "old_version"\n'
    target.write_text(original_content, encoding="utf-8")

    captured_reqs: list[dict[str, Any]] = []
    emitted: list[tuple[str, dict[str, Any]]] = []
    backup_dir = tmp_path / "backups"

    def _approve(req: dict[str, Any]) -> bool:
        captured_reqs.append(req)
        return True

    tb = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws"),
        stage_dir=tmp_path / "stage",
        snapshot_dir=tmp_path / "snap",
        backup_dir=backup_dir,
        task_id="TNOCA",
        revision=1,
        emit=lambda et, d: emitted.append((et, d)),
        access_mode="full_with_confirm",
        confirm_callback=_approve,
    )
    try:
        new_content = 'bind "v" "noclip"\necho "new_version_v2"\n'
        res = tb.execute(
            "w1",
            "local_write_file",
            {"target_path": str(target), "content": new_content, "overwrite": True},
        )
        assert res["status"] == "OK"
        assert target.read_text(encoding="utf-8") == new_content
        assert res["backup_id"] is not None

        # Verify NOCA Exact-Call Approval payload had args_sha256, Unified Diff, and pre-write SHA-256
        assert len(captured_reqs) == 1
        req = captured_reqs[0]
        assert len(req["args_sha256"]) == 16
        assert req["target_sha256_before"] is not None
        assert req["backup_will_be_created"] is True
        assert '-echo "old_version"' in req["diff_preview"]
        assert '+echo "new_version_v2"' in req["diff_preview"]

        # Verify ACTION_BACKUP_READY event emitted
        assert any(et == "ACTION_BACKUP_READY" and d["backup_id"] == res["backup_id"] for et, d in emitted)

        # 1-Click Rollback must restore exact original file content & SHA-256
        restored = restore_backup(backup_dir, res["backup_id"])
        assert restored["restored"] is True
        assert restored["sha256_verified"] is True
        assert target.read_text(encoding="utf-8") == original_content
    finally:
        tb.close()


class _PhantomClaimSelfRepairModel(ModelAdapter):
    """Turn 1 hallucinates file creation; after Evidence Gate rejection, Turn 2 actually writes it, Turn 3 finishes."""

    def __init__(self) -> None:
        self.turn = 0

    @property
    def mode(self) -> str:
        return "mock"

    @property
    def model_name(self) -> str:
        return "stub-evidence-model"

    @property
    def max_context_tokens(self) -> int:
        return 64000

    def chat(
        self,
        messages: list[dict[str, Any]],
        *,
        tools: list[dict[str, Any]] | None = None,
        temperature: float = 0.0,
        max_tokens: int = 2048,
    ) -> ModelResponse:
        self.turn += 1
        if self.turn == 1:
            # Verify progressive skill catalog is injected in trusted task_facts
            sys_blob = "\n".join(m["content"] for m in messages if m["role"] == "system")
            assert "available_skills" in sys_blob
            assert "config-tuner" in sys_blob
            # Hallucinate claiming report.md was created without calling stage_text_file!
            return ModelResponse(
                text="已完成分析，我已生成 `report.md` 供您查阅。",
                reasoning="尝试口头宣称完成",
                tool_calls=[],
                usage=ModelUsage(prompt_tokens=200, completion_tokens=30, total_tokens=230),
            )
        if self.turn == 2:
            # Evidence gate must have injected rejection notice
            assert any("证据门禁拦截" in str(m.get("content", "")) for m in messages)
            return ModelResponse(
                text="",
                reasoning="收到证据门禁拦截，立即调用 stage_text_file 实际落盘",
                tool_calls=[
                    ToolCallProposal(
                        call_id="fix1",
                        name="stage_text_file",
                        arguments={"filename": "report.md", "content": "# 核验报告\n实际已落盘。"},
                    )
                ],
                usage=ModelUsage(prompt_tokens=250, completion_tokens=40, total_tokens=290),
            )
        return ModelResponse(
            text="已生成 `report.md`，内容已真实写入暂存区并通过核验。",
            reasoning="完成交付",
            tool_calls=[],
            usage=ModelUsage(prompt_tokens=260, completion_tokens=30, total_tokens=290),
        )


def test_noca_evidence_gate_catches_phantom_claim_and_triggers_self_repair(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "a.txt").write_text("hello", encoding="utf-8")
    out_root = tmp_path / "out"
    out_root.mkdir()

    model = _PhantomClaimSelfRepairModel()
    agent = AutonomousWorkspaceAgent(
        work_dir=tmp_path / "work",
        model=model,
        max_turns=6,
        access_mode="full_with_confirm",
        project_root=PROJECT_ROOT,
    )
    events: list[tuple[str, dict[str, Any]]] = []
    res = agent.run_task(
        task_id="TEVID",
        source_dir=ws,
        output_root=out_root,
        user_text="生成一份 report.md",
        emit=lambda et, d: events.append((et, d)),
    )

    assert res["state"] == TaskState.SUCCEEDED.value
    assert res["evidence_repairs"] == 1
    assert res["evidence_gate"]["passed"] is True
    assert "report.md" in res["staged_files"]
    assert (Path(res["release_dir"]) / "report.md").exists()
    assert any(et == "STATUS" and d.get("phase") == "EVIDENCE_GATE" for et, d in events)


def test_web_api_skills_and_memory_endpoints(tmp_path: Path) -> None:
    srv, state = create_server(work_dir=tmp_path / "wb", project_root=PROJECT_ROOT, host="127.0.0.1", port=0)
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    port = srv.server_address[1]
    base = f"http://127.0.0.1:{port}"
    headers = {"Content-Type": "application/json", "X-CUA-Session-Token": state.session_token}
    try:
        with urllib.request.urlopen(f"{base}/api/skills") as r:
            sk = json.loads(r.read().decode("utf-8"))
        assert len(sk["skills"]) >= 4

        req_mem = urllib.request.Request(
            f"{base}/api/memory",
            data=json.dumps({"action": "upsert", "key": "pref:lang", "value": "简洁中文", "category": "preference"}).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        with urllib.request.urlopen(req_mem) as r:
            mem_res = json.loads(r.read().decode("utf-8"))
        assert mem_res["ok"] is True
        assert any(i["key"] == "pref:lang" for i in mem_res["items"])
    finally:
        srv.shutdown()
        srv.server_close()
