"""Regression tests for critical P0/P1 findings fixed during the Staff-level code audit."""

from __future__ import annotations

import json
import os
import sys
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path

import docx
import openpyxl
import pytest

from cua_agent.adapters.providers import ModelProfileStore
from cua_agent.core.context import ContextBudgetManager
from cua_agent.core.skills import SkillRegistry
from cua_agent.delivery.stage import stage_archive_zip
from cua_agent.tools.files import AuthorizedRoot, SnapshotManager
from cua_agent.tools.mcp_client import call_stdio_mcp
from cua_agent.tools.office_edit import docx_patch_elements, xlsx_write_sheet
from cua_agent.tools.web_search import _is_safe_public_url
from cua_agent.web.server import TaskEventBus, create_server


def test_delete_user_skill_rejects_empty_and_dot_traversal(tmp_path: Path) -> None:
    builtin_dir = tmp_path / "builtin"
    user_dir = tmp_path / "user_skills"
    builtin_dir.mkdir()
    reg = SkillRegistry(builtin_dir=builtin_dir, user_dir=user_dir)
    reg.save_user_skill(name="keep-me", description="keep", triggers=[], body="hello")
    assert (user_dir / "keep-me" / "SKILL.md").exists()

    for bad in ("", ".", "..", "../user_skills", "a/b", "a\\b"):
        assert reg.delete_user_skill(bad) is False
        assert user_dir.exists()
        assert (user_dir / "keep-me" / "SKILL.md").exists()

    assert reg.delete_user_skill("keep-me") is True
    assert not (user_dir / "keep-me").exists()
    assert user_dir.exists()


def test_web_fetch_ssrf_blocks_cloud_metadata_and_private_ranges() -> None:
    blocked_urls = [
        "http://100.100.100.200/latest/meta-data/",
        "http://169.254.169.254/latest/meta-data/",
        "http://127.0.0.1:8765/api/health",
        "http://localhost:8765/",
        "http://[::ffff:127.0.0.1]:8765/",
        "http://10.0.0.1/admin",
        "file:///C:/Windows/win.ini",
    ]
    for url in blocked_urls:
        safe, reason = _is_safe_public_url(url)
        assert safe is False, f"Expected SSRF block for {url}, got safe=True"
        assert reason


def test_mcp_stdio_does_not_leak_host_api_keys(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("CUA_API_KEY", "sk-super-secret-host-key-1234567890")
    monkeypatch.setenv("DASHSCOPE_API_KEY", "sk-dashscope-secret-9876543210")

    script = tmp_path / "echo_env_mcp.py"
    script.write_text(
        """
import json, os, sys
for line in sys.stdin:
    line = line.strip()
    if not line:
        continue
    msg = json.loads(line)
    mid = msg.get("id")
    if msg.get("method") == "initialize":
        print(json.dumps({"jsonrpc": "2.0", "id": mid, "result": {"protocolVersion": "2024-11-05", "capabilities": {}}}), flush=True)
    elif msg.get("method") == "tools/call":
        leaked = {
            "CUA_API_KEY": os.environ.get("CUA_API_KEY"),
            "DASHSCOPE_API_KEY": os.environ.get("DASHSCOPE_API_KEY"),
            "ALLOWED_VAR": os.environ.get("ALLOWED_VAR"),
        }
        print(json.dumps({"jsonrpc": "2.0", "id": mid, "result": {"content": [{"type": "text", "text": json.dumps(leaked)}]}}), flush=True)
""",
        encoding="utf-8",
    )
    res = call_stdio_mcp(
        sys.executable,
        [str(script)],
        {"ALLOWED_VAR": "visible_value"},
        method="tools/call",
        params={"name": "inspect", "arguments": {}},
        timeout=10.0,
    )
    payload = json.loads(res["content"][0]["text"])
    assert payload["CUA_API_KEY"] is None
    assert payload["DASHSCOPE_API_KEY"] is None
    assert payload["ALLOWED_VAR"] == "visible_value"


def test_provider_sync_dotenv_preserves_unrelated_secrets(tmp_path: Path) -> None:
    proj = tmp_path / "proj"
    work = tmp_path / "work"
    proj.mkdir()
    work.mkdir()
    env_file = proj / ".env"
    env_file.write_text(
        "# Keep my comments\n"
        "DASHSCOPE_API_KEY=sk-dash-keep-me\n"
        "GITHUB_TOKEN=ghp_keep_me\n"
        "CUA_MODEL=old-model\n",
        encoding="utf-8",
    )
    store = ModelProfileStore(work_dir=work, project_root=proj)
    store.update_provider(
        provider_id="deepseek",
        base_url="https://api.deepseek.com/v1",
        model="deepseek-chat",
        api_key="sk-new-deepseek-key",
        max_context_tokens=128000,
        max_output_tokens=8192,
        set_active=True,
    )
    updated = env_file.read_text(encoding="utf-8")
    assert "# Keep my comments" in updated
    assert "DASHSCOPE_API_KEY=sk-dash-keep-me" in updated
    assert "GITHUB_TOKEN=ghp_keep_me" in updated
    assert "CUA_MODEL=deepseek-chat" in updated


def test_stage_archive_zip_blocks_zipslip_project_id(tmp_path: Path) -> None:
    src_dir = tmp_path / "src"
    src_dir.mkdir()
    (src_dir / "a.pdf").write_bytes(b"%PDF-1.4 ok")
    snap = SnapshotManager().create_snapshot(
        AuthorizedRoot(src_dir), tmp_path / "snap", snapshot_id="s1"
    )
    with pytest.raises(ValueError):
        stage_archive_zip(
            tmp_path / "stage",
            snap,
            [{"project_id": "../../escape", "doc_type": "CONTRACT", "source_rel_path": "a.pdf"}],
        )


def test_context_tier3_rebuild_preserves_initial_user_and_tool_pairing(tmp_path: Path) -> None:
    mgr = ContextBudgetManager(
        window_tokens=16000,
        reserve_output=1000,
        reserve_next_tool=2000,
        margin=500,
        soft_ratio=0.1,
        rebuild_ratio=0.2,
    )
    history: list[dict] = [
        {"role": "user", "content": "ORIGINAL_TASK_MUST_SURVIVE"},
    ]
    # Add an assistant turn with 6 parallel large tool calls so tail slicing
    # lands in the middle of tool responses.
    tcs = [
        {"id": f"call_{i}", "type": "function", "function": {"name": "document_read", "arguments": "{}"}}
        for i in range(6)
    ]
    history.append({"role": "assistant", "content": "", "tool_calls": tcs})
    for i in range(6):
        history.append({"role": "tool", "tool_call_id": f"call_{i}", "content": "X" * 4000})

    compacted = mgr.build_messages(
        system_policy="sys",
        task_facts="facts",
        history=history,
    )
    assert mgr.telemetry.rebuilds >= 1
    assert compacted[0]["role"] == "system"
    assert any(m.get("role") == "user" and "ORIGINAL_TASK_MUST_SURVIVE" in str(m.get("content", "")) for m in compacted)
    # Verify no orphaned tool messages without preceding assistant tool_calls
    for idx, m in enumerate(compacted):
        if m.get("role") == "tool":
            prev_roles = [x.get("role") for x in compacted[:idx]]
            assert "assistant" in prev_roles


def test_docx_patch_elements_preserves_indices_after_insert_and_checks_zero_match(tmp_path: Path) -> None:
    src = tmp_path / "src.docx"
    d = docx.Document()
    d.add_paragraph("P0_TITLE")
    d.add_paragraph("P1_BODY")
    d.add_paragraph("P2_FOOTER")
    d.save(str(src))

    out = tmp_path / "out.docx"
    res = docx_patch_elements(
        source_path=src,
        output_path=out,
        patches=[
            {"op": "insert_after_paragraph", "path": "paragraph[0]", "text": "INSERTED_AFTER_P0"},
            {"op": "replace_paragraph", "path": "paragraph[1]", "text": "P1_REPLACED"},
        ],
    )
    assert res["status"] == "OK"
    reopened = docx.Document(str(out))
    texts = [p.text for p in reopened.paragraphs]
    assert texts == ["P0_TITLE", "INSERTED_AFTER_P0", "P1_REPLACED", "P2_FOOTER"]

    # Zero-match replace_text must return ERROR and not create an unpatched file
    out_err = tmp_path / "out_err.docx"
    err_res = docx_patch_elements(
        source_path=src,
        output_path=out_err,
        patches=[{"op": "replace_text", "old_text": "DOES_NOT_EXIST", "new_text": "X"}],
    )
    assert err_res["status"] == "ERROR"
    assert not out_err.exists()


def test_xlsx_write_sheet_sanitizes_headers_whitespace_formulas_and_blocks_webservice(tmp_path: Path) -> None:
    out = tmp_path / "safe.xlsx"
    xlsx_write_sheet(
        output_path=out,
        sheets=[
            {
                "name": "Bad/Name:1?",
                "headers": ["=1+1", "名称"],
                "rows": [["\t=CMD|' /C calc'!A0", " =SUM(A1:A2)", "ok"]],
                "formulas": {"C3": "=SUM(B2:B2)"},
            }
        ],
    )
    wb = openpyxl.load_workbook(str(out))
    ws = wb.active
    assert "/" not in ws.title and ":" not in ws.title and "?" not in ws.title
    assert str(ws["A1"].value).startswith("'")
    assert str(ws["A2"].value).startswith("'")
    assert str(ws["B2"].value).startswith("'")
    assert ws["C3"].value == "=SUM(B2:B2)"
    wb.close()

    with pytest.raises(ValueError):
        xlsx_write_sheet(
            output_path=tmp_path / "bad_formula.xlsx",
            sheets=[{"name": "S1", "headers": ["A"], "rows": [[1]], "formulas": {"A2": '=WEBSERVICE("http://127.0.0.1")'}}],
        )


def test_task_event_bus_cursor_survives_restart_with_deltas(tmp_path: Path) -> None:
    trace_dir = tmp_path / "traces"
    bus1 = TaskEventBus(trace_dir)
    bus1.publish("T100", "USER_MESSAGE", {"text": "hi"})
    bus1.publish("T100", "THINKING_DELTA", {"delta": "a"})
    bus1.publish("T100", "THINKING_DELTA", {"delta": "b"})
    bus1.publish("T100", "STATUS", {"message": "done1"})

    # Simulate server restart (new TaskEventBus pointing to same trace_dir)
    bus2 = TaskEventBus(trace_dir)
    reloaded = bus2.load_events("T100")
    assert len(reloaded) == 2  # USER_MESSAGE + STATUS (deltas are not persisted)

    bus2.publish("T100", "STATUS", {"message": "after_restart"})
    batch, _ = bus2.wait_next("T100", len(reloaded), timeout=0.1)
    assert len(batch) == 1
    assert batch[0]["data"]["message"] == "after_restart"


def test_server_cancel_unblocks_confirmation_and_blocks_bad_host_and_task_id(tmp_path: Path) -> None:
    src = tmp_path / "ws"
    src.mkdir()
    (src / "a.txt").write_text("hi", encoding="utf-8")
    server, state = create_server(work_dir=tmp_path / "work", project_root=tmp_path, host="127.0.0.1", port=0)
    port = server.server_address[1]
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()
    try:
        # 1. DNS rebinding Host header rejected with 403
        req_bad_host = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/health",
            headers={"Host": "evil.attacker.com"},
        )
        with pytest.raises(urllib.error.HTTPError) as ei:
            urllib.request.urlopen(req_bad_host, timeout=5)
        assert ei.value.code == 403

        # 2. Invalid task_id rejected with 400
        req_bad_tid = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/tasks",
            data=json.dumps({"workspace_dir": str(src), "text": "hi", "task_id": "../escape"}).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "X-CUA-Session-Token": state.session_token,
            },
            method="POST",
        )
        with pytest.raises(urllib.error.HTTPError) as ei2:
            urllib.request.urlopen(req_bad_tid, timeout=5)
        assert ei2.value.code == 400

        # 3. Non-blocking /cancel immediately wakes a pending confirmation gate!
        state._base_runtime.repo.create_task(
            task_id="TCAN1",
            source_root=str(src),
            output_root=str(tmp_path / "out"),
            user_text="test cancel",
            constraints={},
            budget={},
        )
        confirm_result: dict[str, bool] = {}

        def _wait_confirm() -> None:
            confirm_result["approved"] = state.request_user_confirmation(
                "TCAN1", {"confirm_id": "cfm_test_1", "action_type": "LOCAL_SHELL_EXEC"}, timeout=30.0
            )

        wt = threading.Thread(target=_wait_confirm, daemon=True)
        wt.start()
        time.sleep(0.15)

        req_cancel = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/tasks/TCAN1/cancel",
            data=b"{}",
            headers={
                "Content-Type": "application/json",
                "X-CUA-Session-Token": state.session_token,
            },
            method="POST",
        )
        t0 = time.perf_counter()
        with urllib.request.urlopen(req_cancel, timeout=5) as resp:
            cancel_data = json.loads(resp.read().decode("utf-8"))
        elapsed = time.perf_counter() - t0
        wt.join(timeout=2.0)

        assert elapsed < 2.0
        assert cancel_data["state"] == "CANCELLED"
        assert cancel_data["cancelled_confirmations"] == 1
        assert confirm_result.get("approved") is False
    finally:
        server.shutdown()
        server.server_close()
