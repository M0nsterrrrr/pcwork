"""Tests for 3-tier Context Engineering, Harness circuit breaker, .cfg reading, workspace_find, and web tools."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from cua_agent.adapters.model import ModelAdapter, ModelResponse, ModelUsage, ToolCallProposal
from cua_agent.core.autonomous import AutonomousToolbox, AutonomousWorkspaceAgent
from cua_agent.core.context import (
    AgentWorkingMemory,
    ContextBudgetManager,
    compact_tool_history,
    estimate_messages_tokens,
)
from cua_agent.core.contracts import TaskState
from cua_agent.tools.files import AuthorizedRoot, SnapshotManager
from cua_agent.tools.office import read_document
from cua_agent.tools.web_search import _is_safe_public_url, _strip_html_to_text, web_fetch


def test_read_document_supports_cfg_vcfg_and_blocks_binary(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "autoexec.cfg").write_text('alias "+jt" "+jump"\nbind "v" "noclip"\n', encoding="utf-8")
    (ws / "cs2_user_keys.vcfg").write_text('"config"\n{\n  "bindings"\n  {\n    "SPACE" "+jump"\n  }\n}\n', encoding="utf-8")
    (ws / "binary.dat").write_bytes(b"\x00\x01\x02\x03BINARY_BLOB\x00")

    root = AuthorizedRoot(ws, root_id="t1")
    snap = SnapshotManager().create_snapshot(root, tmp_path / "snap", "s1")

    r_cfg = read_document(snap, "autoexec.cfg")
    assert r_cfg["status"] == "OK"
    assert 'bind "v" "noclip"' in r_cfg["text"]

    r_vcfg = read_document(snap, "cs2_user_keys.vcfg")
    assert r_vcfg["status"] == "OK"
    assert '"SPACE" "+jump"' in r_vcfg["text"]

    r_bin = read_document(snap, "binary.dat")
    assert r_bin["status"] == "UNSUPPORTED_FORMAT"


def test_tier1_context_compaction_clears_failures_masks_large_obs_and_recalls(tmp_path: Path) -> None:
    wm = AgentWorkingMemory()
    scratch = tmp_path / "obs_scratch"

    big_files = [{"path": f"C:\\dir\\file_{i}.txt", "name": f"file_{i}.txt", "size_bytes": 1000} for i in range(150)]
    big_list_json = json.dumps({"status": "OK", "directory": "C:\\Program Files", "file_count": 150, "files": big_files}, ensure_ascii=False)
    assert len(big_list_json) > 5000

    history: list[dict[str, Any]] = [
        {"role": "user", "content": "找 Steam 里的 autoexec.cfg"},
        # Turn 1 (old): failed path probe + bulky directory dump
        {
            "role": "assistant",
            "content": "",
            "tool_calls": [
                {"id": "c1", "type": "function", "function": {"name": "workspace_list", "arguments": '{"path": "E:\\\\Steam"}'}},
                {"id": "c2", "type": "function", "function": {"name": "workspace_list", "arguments": '{"path": "C:\\\\Program Files"}'}},
            ],
        },
        {"role": "tool", "tool_call_id": "c1", "content": json.dumps({"status": "ERROR", "message": "[WinError 3] 系统找不到指定的路径: E:\\Steam"}, ensure_ascii=False)},
        {"role": "tool", "tool_call_id": "c2", "content": big_list_json},
        # Turns 2, 3, 4 (recent 3 turns -> must be preserved verbatim)
        {"role": "assistant", "content": "", "tool_calls": [{"id": "c3", "type": "function", "function": {"name": "workspace_find", "arguments": '{"pattern": "autoexec.cfg"}'}}]},
        {"role": "tool", "tool_call_id": "c3", "content": json.dumps({"status": "OK", "matches": [{"path": "G:\\Steam\\autoexec.cfg"}]}, ensure_ascii=False)},
        {"role": "assistant", "content": "", "tool_calls": [{"id": "c4", "type": "function", "function": {"name": "document_read", "arguments": '{"path": "G:\\\\Steam\\\\autoexec.cfg"}'}}]},
        {"role": "tool", "tool_call_id": "c4", "content": json.dumps({"status": "OK", "text": "sv_cheats 1"}, ensure_ascii=False)},
        {"role": "assistant", "content": "", "tool_calls": [{"id": "c5", "type": "function", "function": {"name": "web_search", "arguments": '{"query": "cs2 config"}'}}]},
        {"role": "tool", "tool_call_id": "c5", "content": json.dumps({"status": "OK", "results": []}, ensure_ascii=False)},
    ]

    before_toks = estimate_messages_tokens(history)
    compacted, stats = compact_tool_history(
        history,
        working_memory=wm,
        scratch_dir=scratch,
        keep_recent_assistant_turns=3,
        mask_char_threshold=1500,
    )

    assert stats["cleared_failures"] == 1
    assert stats["masked_observations"] == 1
    assert stats["tokens_saved"] > 2000
    assert stats["tokens_after"] < before_toks

    # Old failed call compressed & recorded in working memory
    c1_out = json.loads(compacted[2]["content"])
    assert c1_out["compressed"] is True
    assert any("E:\\Steam" in k for k in wm.failed_attempts)

    # Old large dump masked & written to disk
    c2_out = json.loads(compacted[3]["content"])
    assert c2_out["masked"] is True
    obs_id = c2_out["obs_id"]
    assert (scratch / f"{obs_id}.json").exists()
    assert obs_id in wm.offloaded_observations

    # Recent turn 2/3/4 tool outputs untouched
    assert json.loads(compacted[7]["content"])["text"] == "sv_cheats 1"

    # Verify rebuild preserves tool-call pairing (no orphan role=tool at head)
    cbm = ContextBudgetManager(window_tokens=2000, reserve_output=200, reserve_next_tool=200, margin=100)
    built = cbm.build_messages(
        system_policy="policy",
        task_facts={"wm": wm.to_task_facts_fragment()},
        history=history,
    )
    non_sys = [m for m in built if m["role"] != "system"]
    assert non_sys[0]["role"] != "tool"


class _StubLoopingModel(ModelAdapter):
    """Simulates a model stuck retrying failing calls, then answering cleanly when tools=None."""

    def __init__(self) -> None:
        self.calls: list[dict[str, Any]] = []

    @property
    def mode(self) -> str:
        return "mock"

    @property
    def model_name(self) -> str:
        return "stub-loop-model"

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
        self.calls.append({"messages": messages, "tools": tools})
        if tools is None:
            # Forced final synthesis turn
            return ModelResponse(
                text="## 阶段性总结\n- 已定位部分路径，但在读取不存在目录时受阻。\n- 建议提供准确路径后继续。",
                reasoning="收束总结中",
                tool_calls=[],
                usage=ModelUsage(prompt_tokens=300, completion_tokens=80, total_tokens=380),
            )
        idx = len(self.calls)
        return ModelResponse(
            text="",
            reasoning=f"尝试第 {idx} 次",
            tool_calls=[
                ToolCallProposal(
                    call_id=f"loop_{idx}",
                    name="workspace_list",
                    arguments={"path": "Z:\\NonExistentFolder_99999"},
                )
            ],
            usage=ModelUsage(prompt_tokens=400, completion_tokens=40, total_tokens=440),
        )


def test_harness_circuit_breaker_and_max_turns_partial_synthesis(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "notes.md").write_text("# Notes\nhello", encoding="utf-8")
    out_root = tmp_path / "out"
    out_root.mkdir()
    work_dir = tmp_path / "work"

    model = _StubLoopingModel()
    agent = AutonomousWorkspaceAgent(
        work_dir=work_dir,
        model=model,
        max_turns=5,
        access_mode="full_with_confirm",
    )
    events: list[tuple[str, dict[str, Any]]] = []
    res = agent.run_task(
        task_id="T_LOOP_TEST",
        source_dir=ws,
        output_root=out_root,
        user_text="查找不存在的目录",
        emit=lambda et, data: events.append((et, data)),
    )

    # 1. Must end in honest PARTIAL state, NEVER fake SUCCEEDED
    assert res["state"] == TaskState.PARTIAL.value
    assert res["partial"] is True
    assert "阶段性总结" in res["final_answer"]

    # 2. Must have invoked 5 tool turns + 1 forced tool-free synthesis turn (tools=None)
    assert len(model.calls) == 6
    assert model.calls[-1]["tools"] is None

    # 3. Circuit breaker must have triggered on exact duplicate failed retry
    assert res["memory_compaction"]["circuit_breaker_triggers"] >= 1
    assert any(et == "STATUS" and data.get("phase") == "HARNESS_GUARD" for et, data in events)

    # 4. Tier-1 memory compaction should have cleared the earliest failed tool call on turn 5
    assert res["memory_compaction"]["cleared_failures"] >= 1
    assert any(et == "MEMORY_COMPACTED" for et, _ in events)


def test_workspace_find_and_stage_cfg_and_obs_read(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    (ws / "game" / "csgo" / "cfg").mkdir(parents=True)
    cfg_file = ws / "game" / "csgo" / "cfg" / "autoexec.cfg"
    cfg_file.write_text('echo "loaded"\n', encoding="utf-8")

    stage = tmp_path / "stage"
    snap_dir = tmp_path / "snap"
    obs_dir = tmp_path / "obs"
    obs_dir.mkdir()
    (obs_dir / "obs_test1.json").write_text('{"raw": "full_details_here"}', encoding="utf-8")

    tb = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws-find"),
        stage_dir=stage,
        snapshot_dir=snap_dir,
        obs_scratch_dir=obs_dir,
        task_id="TFIND",
        revision=1,
        emit=lambda _et, _d: None,
        access_mode="workspace_strict",
    )
    try:
        found = tb.execute("f1", "workspace_find", {"pattern": "*.cfg"})
        assert found["status"] == "OK"
        assert found["match_count"] == 1
        assert found["matches"][0]["name"] == "autoexec.cfg"

        staged = tb.execute("f2", "stage_text_file", {"filename": "practice.cfg", "content": "sv_cheats 1\n"})
        assert staged["status"] == "OK"
        assert (stage / "practice.cfg").exists()

        recalled = tb.execute("f3", "obs_read", {"obs_id": "obs_test1"})
        assert recalled["status"] == "OK"
        assert "full_details_here" in recalled["content"]
    finally:
        tb.close()


def test_web_fetch_ssrf_protection_and_html_extraction() -> None:
    for bad in (
        "http://127.0.0.1:8765/api/health",
        "http://localhost/secret",
        "http://169.254.169.254/latest/meta-data/",
        "file:///C:/Windows/win.ini",
    ):
        safe, _ = _is_safe_public_url(bad)
        assert safe is False
        res = web_fetch(bad)
        assert res["status"] == "ERROR"
        assert res.get("code") == "POLICY_DENIED"

    sample_html = """
    <html><head><title>CS2 跑图配置</title><style>body{color:red}</style></head>
    <body>
      <h1>跑图指令</h1>
      <p>sv_cheats 1 &amp; mp_warmup_end</p>
      <a href="/xmwblogs/p/12345.html">详细跑图 CFG 教程</a>
      <script>alert('xss')</script>
    </body></html>
    """
    title, text, links = _strip_html_to_text(sample_html)
    assert title == "CS2 跑图配置"
    assert "sv_cheats 1 & mp_warmup_end" in text
    assert "alert" not in text
    assert links and links[0]["url"] == "/xmwblogs/p/12345.html"
