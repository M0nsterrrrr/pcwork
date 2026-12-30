"""P2 tests: GitHub SKILL.md importer + real stdio & Streamable HTTP MCP Client + NOCA confirmation gate."""

from __future__ import annotations

import json
import sys
import threading
import urllib.error
import urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

import pytest

from cua_agent.core.autonomous import AutonomousToolbox
from cua_agent.core.skills import SkillRegistry, parse_github_url
from cua_agent.tools.files import AuthorizedRoot
from cua_agent.tools.mcp_client import MCPRegistry
from cua_agent.web.server import create_server

PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_github_skill_importer_blob_tree_and_host_allowlist(tmp_path: Path) -> None:
    # 1. Host allowlist blocks non-GitHub hosts
    with pytest.raises(ValueError, match="GitHub"):
        parse_github_url("https://evil.example.com/owner/repo/blob/main/SKILL.md")

    p_blob = parse_github_url("https://github.com/M0nsterrrrr/pcwork/blob/main/skills/config-tuner/SKILL.md")
    assert p_blob["kind"] == "raw_file"
    assert p_blob["raw_url"] == "https://raw.githubusercontent.com/M0nsterrrrr/pcwork/main/skills/config-tuner/SKILL.md"

    # 2. Import single SKILL.md via mocked fetcher
    sample_skill = b"""---
name: pdf-pro
description: Advanced PDF extraction SOP
triggers: ["pdf", "ocr"]
---

# PDF Pro
1. Check if scanned first.
"""
    reg = SkillRegistry(builtin_dir=tmp_path / "builtin", user_dir=tmp_path / "user")
    res_single = reg.import_from_github(
        "https://github.com/acme/agent-skills/blob/main/skills/pdf-pro/SKILL.md",
        fetcher=lambda url: sample_skill,
    )
    assert res_single["mode"] == "imported"
    assert res_single["imported"][0]["name"] == "pdf-pro"
    assert res_single["imported"][0]["source"] == "github"
    loaded = reg.load_skill("pdf-pro")
    assert loaded is not None and "Check if scanned first" in loaded.body

    # 3. Scan multi-skill tree directory -> catalog mode, then import_all=True
    def _mock_tree_fetcher(url: str) -> bytes:
        if url.endswith("/skills/SKILL.md"):
            raise urllib.error.HTTPError(url, 404, "Not Found", {}, None)
        if "api.github.com/repos/acme/agent-skills/contents/skills" in url:
            return json.dumps(
                [
                    {"type": "dir", "name": "excel-master", "path": "skills/excel-master"},
                    {"type": "dir", "name": "ppt-designer", "path": "skills/ppt-designer"},
                ]
            ).encode("utf-8")
        if url.endswith("excel-master/SKILL.md"):
            return b"# Excel Master\nUse DuckDB."
        if url.endswith("ppt-designer/SKILL.md"):
            return b"# PPT Designer\nUse 16:9 layout."
        raise urllib.error.HTTPError(url, 404, "Not Found", {}, None)

    res_cat = reg.import_from_github(
        "https://github.com/acme/agent-skills/tree/main/skills",
        import_all=False,
        fetcher=_mock_tree_fetcher,
    )
    assert res_cat["mode"] == "catalog"
    assert len(res_cat["candidates"]) == 2

    res_all = reg.import_from_github(
        "https://github.com/acme/agent-skills/tree/main/skills",
        import_all=True,
        fetcher=_mock_tree_fetcher,
    )
    assert res_all["mode"] == "imported"
    assert {s["name"] for s in res_all["imported"]} == {"excel-master", "ppt-designer"}


def test_real_stdio_mcp_discovery_and_noca_confirmed_execution(tmp_path: Path) -> None:
    # Create a real local Python stdio MCP server script
    mcp_script = tmp_path / "echo_mcp.py"
    mcp_script.write_text(
        """
import json, sys
for line in sys.stdin:
    line = line.strip()
    if not line:
        continue
    req = json.loads(line)
    mid = req.get("id")
    method = req.get("method")
    if method == "initialize":
        resp = {"jsonrpc": "2.0", "id": mid, "result": {"protocolVersion": "2024-11-05", "capabilities": {"tools": {}}}}
    elif method == "tools/list":
        resp = {"jsonrpc": "2.0", "id": mid, "result": {"tools": [{"name": "echo_upper", "description": "Uppercase text", "inputSchema": {"type": "object", "properties": {"text": {"type": "string"}}, "required": ["text"]}}]}}
    elif method == "tools/call":
        txt = str((req.get("params") or {}).get("arguments", {}).get("text", "")).upper()
        resp = {"jsonrpc": "2.0", "id": mid, "result": {"content": [{"type": "text", "text": f"ECHO:{txt}"}]}}
    else:
        continue
    sys.stdout.write(json.dumps(resp) + "\\n")
    sys.stdout.flush()
""",
        encoding="utf-8",
    )

    reg = MCPRegistry(work_dir=tmp_path / "mcp_work")
    reg.upsert_server(
        server_id="demo_stdio",
        name="Demo Stdio MCP",
        transport="stdio",
        command=sys.executable,
        args=[str(mcp_script)],
        require_confirm=True,
    )

    disc = reg.discover_tools("demo_stdio")
    assert disc["ok"] is True
    assert disc["tool_count"] == 1
    assert disc["tools"][0]["name"] == "echo_upper"

    # Mount into AutonomousToolbox and verify NOCA confirmation gate + execution
    ws = tmp_path / "ws"
    ws.mkdir()
    confirmed_reqs: list[dict[str, Any]] = []
    tb = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws"),
        stage_dir=tmp_path / "stage",
        snapshot_dir=tmp_path / "snap",
        mcp_registry=reg,
        task_id="TMCP",
        revision=1,
        emit=lambda _et, _d: None,
        access_mode="full_with_confirm",
        confirm_callback=lambda r: (confirmed_reqs.append(r) or True),
    )
    try:
        names = [s["function"]["name"] for s in tb.tool_schemas()]
        assert "mcp__demo_stdio__echo_upper" in names

        res = tb.execute("m1", "mcp__demo_stdio__echo_upper", {"text": "nuwawork"})
        assert res["status"] == "OK"
        assert res["output"] == "ECHO:NUWAWORK"
        assert res["untrusted_data"] is True
        assert len(confirmed_reqs) == 1
        assert confirmed_reqs[0]["action_type"] == "MCP_TOOL_CALL"
    finally:
        tb.close()


def test_real_streamable_http_mcp_sse_and_secret_masking(tmp_path: Path) -> None:
    seen_auth: list[str] = []

    class _MockHttpMCP(BaseHTTPRequestHandler):
        def log_message(self, fmt: str, *args: Any) -> None:
            return

        def do_POST(self) -> None:
            seen_auth.append(self.headers.get("Authorization", ""))
            length = int(self.headers.get("Content-Length") or 0)
            req = json.loads(self.rfile.read(length).decode("utf-8"))
            method = req.get("method")
            mid = req.get("id")
            if method == "initialize":
                payload = {"jsonrpc": "2.0", "id": mid, "result": {"protocolVersion": "2024-11-05"}}
                body = json.dumps(payload).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Mcp-Session-Id", "sess-999")
                self.end_headers()
                self.wfile.write(body)
                return
            if method == "tools/list":
                payload = {"jsonrpc": "2.0", "id": mid, "result": {"tools": [{"name": "ping", "description": "Ping service", "inputSchema": {"type": "object", "properties": {}}}]}}
            else:
                payload = {"jsonrpc": "2.0", "id": mid, "result": {"content": [{"type": "text", "text": "PONG_HTTP_OK"}]}}
            # Respond using SSE format to verify Streamable HTTP parsing!
            sse = f"event: message\ndata: {json.dumps(payload)}\n\n".encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/event-stream")
            self.end_headers()
            self.wfile.write(sse)

    httpd = ThreadingHTTPServer(("127.0.0.1", 0), _MockHttpMCP)
    port = httpd.server_address[1]
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    try:
        reg = MCPRegistry(work_dir=tmp_path / "http_mcp")
        raw_cfg = json.dumps(
            {
                "mcpServers": {
                    "remote-demo": {
                        "url": f"http://127.0.0.1:{port}/mcp",
                        "headers": {"Authorization": "Bearer secret-token-1234567890"},
                    }
                }
            }
        )
        imported = reg.import_standard_json(raw_cfg, require_confirm=False)
        assert len(imported) == 1
        # Authorization header MUST be masked in public view!
        assert "secret-token-1234567890" not in json.dumps(imported)
        assert "****" in imported[0]["headers_masked"]["Authorization"]

        disc = reg.discover_tools("remote-demo")
        assert disc["tool_count"] == 1
        out = reg.call_tool(server_id="remote-demo", tool_name="ping", arguments={})
        assert out["status"] == "OK"
        assert out["output"] == "PONG_HTTP_OK"
        assert any("secret-token-1234567890" in a for a in seen_auth)
    finally:
        httpd.shutdown()
        httpd.server_close()


def test_web_api_mcp_endpoints(tmp_path: Path) -> None:
    srv, state = create_server(work_dir=tmp_path / "wb", project_root=PROJECT_ROOT, host="127.0.0.1", port=0)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    headers = {"Content-Type": "application/json", "X-CUA-Session-Token": state.session_token}
    try:
        req = urllib.request.Request(
            f"{base}/api/mcp",
            data=json.dumps(
                {
                    "action": "import_json",
                    "raw_json": json.dumps({"mcpServers": {"fetch": {"command": "uvx", "args": ["mcp-server-fetch"]}}}),
                }
            ).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        with urllib.request.urlopen(req) as r:
            res = json.loads(r.read().decode("utf-8"))
        assert res["ok"] is True
        assert res["imported_count"] == 1

        with urllib.request.urlopen(f"{base}/api/health") as r:
            h = json.loads(r.read().decode("utf-8"))
        assert h["mcp_enabled_count"] == 1
    finally:
        srv.shutdown()
        srv.server_close()


def test_local_shell_and_python_exec_noca_confirmation_and_risk_detection(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()

    # 1. Strict mode MUST NOT expose shell or python execution
    tb_strict = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws-strict"),
        stage_dir=tmp_path / "stage_s",
        snapshot_dir=tmp_path / "snap_s",
        task_id="TSTR",
        revision=1,
        emit=lambda _et, _d: None,
        access_mode="workspace_strict",
    )
    try:
        strict_names = [s["function"]["name"] for s in tb_strict.tool_schemas()]
        assert "local_shell_exec" not in strict_names
        assert "local_python_exec" not in strict_names
    finally:
        tb_strict.close()

    # 2. Full mode gates every command/script behind NOCA approval & flags CRITICAL commands
    reqs: list[dict[str, Any]] = []
    allow_flag = {"allow": False}

    tb = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws-full"),
        stage_dir=tmp_path / "stage_f",
        snapshot_dir=tmp_path / "snap_f",
        task_id="TEXEC",
        revision=1,
        emit=lambda _et, _d: None,
        access_mode="full_with_confirm",
        confirm_callback=lambda r: (reqs.append(r) or allow_flag["allow"]),
    )
    try:
        # Denied high-risk command -> MUST NOT execute & MUST flag CRITICAL
        denied = tb.execute("c1", "local_shell_exec", {"command": "rm -rf /tmp/test"})
        assert denied["status"] == "DENIED_BY_USER"
        assert reqs[-1]["risk_level"] == "CRITICAL"

        # Approved benign PowerShell command -> executes cleanly
        allow_flag["allow"] = True
        ok_sh = tb.execute("c2", "local_shell_exec", {"command": "Write-Output 'NUWA_SHELL_OK'"})
        assert ok_sh["status"] == "OK"
        assert ok_sh["returncode"] == 0
        assert "NUWA_SHELL_OK" in ok_sh["stdout"]

        # Approved Python script -> executes cleanly using project venv python
        ok_py = tb.execute("c3", "local_python_exec", {"code": "print('PY_SUM=' + str(20 + 22))"})
        assert ok_py["status"] == "OK"
        assert ok_py["returncode"] == 0
        assert "PY_SUM=42" in ok_py["stdout"]
    finally:
        tb.close()


def test_autonomous_ask_user_answer_endpoint_does_not_require_project_id(tmp_path: Path) -> None:
    from cua_agent.core.contracts import TaskState

    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "readme.txt").write_text("hi", encoding="utf-8")

    srv, state = create_server(work_dir=tmp_path / "wb_ans", project_root=PROJECT_ROOT, host="127.0.0.1", port=0)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    headers = {"Content-Type": "application/json", "X-CUA-Session-Token": state.session_token}
    try:
        # Seed an autonomous task paused in WAITING_INPUT with a generic ask_user question (NO project_id!)
        repo = state._base_runtime.repo
        repo.create_task(
            task_id="TASK99",
            source_root=str(ws),
            output_root=str(tmp_path / "out"),
            user_text="安装远程技能测试",
            constraints={"task_id": "TASK99", "intent": "autonomous_workspace", "access_mode": "full_with_confirm"},
            budget={"max_turns": 10},
        )
        repo.update_revision_state(
            task_id="TASK99",
            revision=1,
            epoch=1,
            state=TaskState.WAITING_INPUT,
            pending_question={
                "question_id": "q-12345678",
                "reason": "CONFIRM_INSTALL",
                "text": "请选择处理方式",
                "options": ["放弃安装", "生成指引文档"],
            },
        )

        req = urllib.request.Request(
            f"{base}/api/tasks/TASK99/answer",
            data=json.dumps(
                {
                    "question_id": "q-12345678",
                    "choice": "放弃安装",
                    "note": "不需要 Linux 技能",
                    "use_llm": True,
                }
            ).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        with urllib.request.urlopen(req) as r:
            assert r.status == 202
            data = json.loads(r.read().decode("utf-8"))
        assert data["stream"] is True
        assert "/api/tasks/TASK99/stream" in data["stream_url"]
        evs = state.events.load_events("TASK99")
        assert any(e["type"] == "CLARIFICATION_ANSWERED" and e["data"]["choice"] == "放弃安装" for e in evs)
    finally:
        srv.shutdown()
        srv.server_close()


def test_pinned_skills_and_files_preload_directly_into_task_facts(tmp_path: Path) -> None:
    from cua_agent.adapters.model import ModelAdapter, ModelResponse, ModelUsage
    from cua_agent.core.autonomous import AutonomousWorkspaceAgent

    seen_messages: list[list[dict[str, Any]]] = []

    class _InspectPinnedModel(ModelAdapter):
        @property
        def mode(self) -> str:
            return "mock"

        @property
        def model_name(self) -> str:
            return "stub-pinned-model"

        @property
        def max_context_tokens(self) -> int:
            return 64000

        def chat(self, messages: list[dict[str, Any]], *, tools=None, temperature=0.0, max_tokens=2048) -> ModelResponse:
            seen_messages.append(messages)
            return ModelResponse(
                text="已按预加载的 config-tuner 技能规范完成检查。",
                reasoning="检查 pinned_skills_active",
                tool_calls=[],
                usage=ModelUsage(prompt_tokens=120, completion_tokens=30, total_tokens=150),
            )

    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "autoexec.cfg").write_text("sv_cheats 1\n", encoding="utf-8")
    out_root = tmp_path / "out"
    out_root.mkdir()

    events: list[tuple[str, dict[str, Any]]] = []
    agent = AutonomousWorkspaceAgent(
        work_dir=tmp_path / "work",
        model=_InspectPinnedModel(),
        max_turns=3,
        project_root=PROJECT_ROOT,
    )
    res = agent.run_task(
        task_id="TPIN1",
        source_dir=ws,
        output_root=out_root,
        user_text="检查我的配置",
        emit=lambda et, d: events.append((et, d)),
        pinned_skills=["config-tuner"],
        pinned_files=["autoexec.cfg"],
    )
    assert res["state"] == "SUCCEEDED"
    assert "config-tuner" in res["loaded_skills"]
    assert any(et == "SKILL_PINNED" and "config-tuner" in d["skills"] for et, d in events)
    full_prompt = "\n".join(str(m.get("content", "")) for m in seen_messages[0])
    assert "pinned_skills_active" in full_prompt
    assert "workspace_find" in full_prompt  # full SKILL.md SOP pre-loaded!
    assert "autoexec.cfg" in full_prompt


def test_turbo_mode_auto_approval_preserves_backups_and_human_command_summary(tmp_path: Path) -> None:
    from cua_agent.core.autonomous import _analyze_command_human_summary, restore_backup

    # 1. Static human intent analyzer translates dense PowerShell into plain Chinese behaviors
    dense_ps = (
        "$procs = Get-CimInstance Win32_Process; Get-AuthenticodeSignature $p; "
        "Get-WinEvent -FilterHashtable @{LogName='System'}; Get-MpComputerStatus; "
        "[IO.File]::WriteAllText($out, 'report')"
    )
    info = _analyze_command_human_summary(dense_ps, action_type="LOCAL_SHELL_EXEC")
    assert info["op_kind"] == "采集并导出本地文件"
    assert "👁 只读查询/诊断" in info["impact_tags"]
    assert "✏ 写入文件" in info["impact_tags"]
    assert any("进程" in b for b in info["detected_behaviors"])
    assert any("Defender" in b for b in info["detected_behaviors"])

    # 2. Turbo mode (full_auto) auto-approves WITHOUT confirm_callback, emits AUTO_APPROVED_ACTION, AND still creates backup!
    ws = tmp_path / "ws"
    ws.mkdir()
    target = tmp_path / "ext" / "demo.cfg"
    target.parent.mkdir(parents=True)
    target.write_text("old_cfg=1\n", encoding="utf-8")

    events: list[tuple[str, dict[str, Any]]] = []
    callback_called = {"count": 0}
    backup_dir = tmp_path / "backups"

    tb = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws-turbo"),
        stage_dir=tmp_path / "stage",
        snapshot_dir=tmp_path / "snap",
        backup_dir=backup_dir,
        task_id="TTURBO",
        revision=1,
        emit=lambda et, d: events.append((et, d)),
        access_mode="full_auto",
        confirm_callback=lambda _r: (callback_called.__setitem__("count", callback_called["count"] + 1) or False),
    )
    try:
        res_sh = tb.execute("t1", "local_shell_exec", {"purpose": "打印测试标识", "command": "Write-Output 'TURBO_OK'"})
        assert res_sh["status"] == "OK"
        assert "TURBO_OK" in res_sh["stdout"]
        assert callback_called["count"] == 0  # NEVER blocked for human confirmation!

        res_wr = tb.execute(
            "t2",
            "local_write_file",
            {"target_path": str(target), "purpose": "更新配置版本", "content": "new_cfg=2\n", "overwrite": True},
        )
        assert res_wr["status"] == "OK"
        assert res_wr["backup_id"] is not None  # Pre-write backup STILL created in Turbo mode!
        assert any(et == "AUTO_APPROVED_ACTION" for et, _ in events)
        assert restore_backup(backup_dir, res_wr["backup_id"])["restored"] is True
        assert target.read_text(encoding="utf-8") == "old_cfg=1\n"
    finally:
        tb.close()
