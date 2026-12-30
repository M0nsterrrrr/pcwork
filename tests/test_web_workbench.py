"""Automated tests for the NuwaWork local loopback Web Workbench server."""

from __future__ import annotations

import json
import threading
import urllib.error
import urllib.request
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Any

import pytest

from cua_agent.eval.fixtures_main import SOURCE_SUBDIR_NAME, generate_main_six_projects_fixture
from cua_agent.web.server import create_server


def _http_json(
    url: str,
    *,
    method: str = "GET",
    body: dict[str, Any] | None = None,
    headers: dict[str, str] | None = None,
) -> tuple[int, dict[str, Any]]:
    data = json.dumps(body).encode("utf-8") if body is not None else None
    req = urllib.request.Request(url, data=data, method=method, headers=headers or {})
    if data is not None:
        req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        return exc.code, json.loads(exc.read().decode("utf-8"))


def test_workbench_server_security_r1_r2_r3_artifacts_and_download(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    truth_dir = tmp_path / "truth"
    generate_main_six_projects_fixture(ws, truth_dir)
    source_dir = ws / SOURCE_SUBDIR_NAME
    out_root = tmp_path / "out_wb"

    server, state = create_server(
        work_dir=tmp_path / "wb_work",
        project_root=tmp_path,
        host="127.0.0.1",
        port=0,
    )
    port = server.server_address[1]
    base = f"http://127.0.0.1:{port}"
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()

    try:
        # 1. GET / serves NuwaWork UI HTML with injected session token
        with urllib.request.urlopen(f"{base}/", timeout=5) as resp:
            html = resp.read().decode("utf-8")
            assert resp.status == 200
            assert "NuwaWork" in html
            assert "WorkBuddy" not in html
            assert "renderMarkdown" in html
            assert state.session_token in html

        # 2. Health check verifies SQLite WAL + DuckDB locked
        code, health = _http_json(f"{base}/api/health")
        assert code == 200
        assert health["ok"] is True
        assert health["sqlite"]["journal_mode"] == "wal"
        assert health["duckdb"]["lock_configuration"] == "true"

        # 3. Missing session token on POST MUST be rejected with 403
        code_unauth, _ = _http_json(
            f"{base}/api/tasks",
            method="POST",
            body={"source_dir": str(source_dir), "output_root": str(out_root), "text": "test"},
        )
        assert code_unauth == 403

        auth_headers = {"X-CUA-Session-Token": state.session_token}

        # 4. Strict overlap check rejects overlapping source_dir & output_root; default NuwaWork mode auto-isolates!
        code_overlap, err_overlap = _http_json(
            f"{base}/api/tasks",
            method="POST",
            headers=auth_headers,
            body={
                "source_dir": str(source_dir),
                "output_root": str(source_dir / "nested"),
                "text": "test",
                "strict_output_check": True,
            },
        )
        assert code_overlap == 400
        assert "安全边界" in err_overlap["error"]

        # NuwaWork single-workspace files preview API
        code_wsf, wsf = _http_json(f"{base}/api/workspace-files?path={urllib.request.quote(str(source_dir))}")
        assert code_wsf == 200
        assert len(wsf["files"]) == 13
        assert wsf["auto_output_root"]

        # 5. Browse local directory API works
        code_b, browse = _http_json(f"{base}/api/browse-dirs?path={urllib.request.quote(str(ws))}")
        assert code_b == 200
        assert any(d["name"] == SOURCE_SUBDIR_NAME for d in browse["dirs"])

        # 6. Create & run r1 -> revise r2 -> revise r3
        code_r1, r1 = _http_json(
            f"{base}/api/tasks",
            method="POST",
            headers=auth_headers,
            body={
                "task_id": "WB01",
                "source_dir": str(source_dir),
                "output_root": str(out_root),
                "text": "把华东已验收的项目整理一下，有合同和验收单的才打包，缺件另列 Excel。不要改原件，也别发出去。",
                "use_llm": False,
            },
        )
        assert code_r1 == 200
        assert r1["state"] == "SUCCEEDED"

        code_r2, r2 = _http_json(
            f"{base}/api/tasks/WB01/revise",
            method="POST",
            headers=auth_headers,
            body={"text": "包里只放验收单，其他不变。", "use_llm": False},
        )
        assert code_r2 == 200
        assert {"S1", "S2", "S3", "S4", "S5", "S6"}.issubset(set(r2["reused_steps"]))

        code_r3, r3 = _http_json(
            f"{base}/api/tasks/WB01/revise",
            method="POST",
            headers=auth_headers,
            body={"text": "这次有验收单就算齐套。", "use_llm": False},
        )
        assert code_r3 == 200
        assert r3["revision"] == 3

        # 7. Task history & inline artifacts inspection
        code_h, hist = _http_json(f"{base}/api/tasks/WB01")
        assert code_h == 200
        assert len(hist["revisions"]) == 3

        code_a2, art2 = _http_json(f"{base}/api/tasks/WB01/revisions/2/artifacts")
        assert code_a2 == 200
        assert art2["exists"] is True
        assert len(art2["zip_members"]) == 2
        assert len(art2["checklist_sheets"]["项目明细"]["rows"]) == 6
        assert len(art2["checklist_sheets"]["缺件"]["rows"]) == 2

        code_a3, art3 = _http_json(f"{base}/api/tasks/WB01/revisions/3/artifacts")
        assert code_a3 == 200
        assert len(art3["zip_members"]) == 3
        assert len(art3["checklist_sheets"]["缺件"]["rows"]) == 1

        # 8. Download ZIP succeeds & disallowed file download is blocked (403)
        zip_url = f"{base}/api/tasks/WB01/revisions/2/download/{urllib.request.quote('交付材料.zip')}"
        with urllib.request.urlopen(zip_url, timeout=5) as resp:
            zbytes = resp.read()
            assert resp.status == 200
            with zipfile.ZipFile(BytesIO(zbytes)) as zf:
                assert len(zf.namelist()) == 2

        code_bad_dl, _ = _http_json(f"{base}/api/tasks/WB01/revisions/2/download/..%2Fsecret.txt")
        assert code_bad_dl == 403

        # 9. Model provider config API (all 12 providers + masking + context expansion)
        code_mc, mc = _http_json(f"{base}/api/model-config")
        assert code_mc == 200
        provider_ids = {p["id"] for p in mc["presets"]}
        assert {
            "openai", "gemini", "claude", "kimi", "minimax", "deepseek",
            "zai", "qwen", "volcengine_agent_plan", "aliyun_token_plan",
            "openrouter", "custom_openai",
        }.issubset(provider_ids)

        code_save, saved = _http_json(
            f"{base}/api/model-config",
            method="POST",
            headers=auth_headers,
            body={
                "provider_id": "deepseek",
                "base_url": "https://api.deepseek.com/v1",
                "api_key": "sk-test-secret-key-9999",
                "model": "deepseek-reasoner",
                "max_context_tokens": 256000,
                "max_output_tokens": 16384,
                "set_active": True,
            },
        )
        assert code_save == 200
        assert saved["active_model"] == "deepseek-reasoner"
        # API key MUST be masked in public response
        ds_prof = saved["config"]["profiles"]["deepseek"]
        assert ds_prof["api_key_set"] is True
        assert "sk-test-secret-key-9999" not in json.dumps(saved)
        assert ds_prof["max_context_tokens"] == 256000
    finally:
        server.shutdown()
        server.server_close()


def test_full_local_access_and_sensitive_confirmation_gate(tmp_path: Path) -> None:
    from cua_agent.core.autonomous import AutonomousToolbox
    from cua_agent.tools.files import AuthorizedRoot

    ws = tmp_path / "workspace_a"
    ext = tmp_path / "other_folder_b"
    ws.mkdir()
    ext.mkdir()
    (ext / "external_note.md").write_text("来自外部文件夹的重要资料", encoding="utf-8")

    # 1. full_with_confirm mode CAN read external folder, and gates local_write_file via confirm_callback
    decisions: list[bool] = [False, True]
    seen_prompts: list[dict[str, Any]] = []

    def _mock_confirm(req: dict[str, Any]) -> bool:
        seen_prompts.append(req)
        return decisions.pop(0)

    tb_full = AutonomousToolbox(
        source_root=AuthorizedRoot(ws),
        stage_dir=tmp_path / "stage",
        snapshot_dir=tmp_path / "snaps",
        task_id="CFM01",
        revision=1,
        emit=lambda _et, _d: None,
        access_mode="full_with_confirm",
        confirm_callback=_mock_confirm,
    )
    try:
        # Cross-folder listing & reading succeeds!
        ls_res = tb_full.execute("c1", "workspace_list", {"path": str(ext)})
        assert ls_res["status"] == "OK"
        assert any(f["name"] == "external_note.md" for f in ls_res["files"])

        rd_res = tb_full.execute("c2", "document_read", {"path": str(ext / "external_note.md")})
        assert rd_res["status"] == "OK"
        assert "外部文件夹" in rd_res["text"]

        target_file = ext / "written_by_agent.txt"
        # First attempt: user DENIES -> file must NOT be created!
        w_deny = tb_full.execute("c3", "local_write_file", {"target_path": str(target_file), "content": "hello"})
        assert w_deny["status"] == "DENIED_BY_USER"
        assert not target_file.exists()

        # Second attempt: user APPROVES -> file IS created!
        w_ok = tb_full.execute("c4", "local_write_file", {"target_path": str(target_file), "content": "hello"})
        assert w_ok["status"] == "OK"
        assert w_ok["approved_by_user"] is True
        assert target_file.read_text(encoding="utf-8") == "hello"
        assert len(seen_prompts) == 2
    finally:
        tb_full.close()

    # 2. workspace_strict mode blocks reading external folder!
    tb_strict = AutonomousToolbox(
        source_root=AuthorizedRoot(ws),
        stage_dir=tmp_path / "stage2",
        snapshot_dir=tmp_path / "snaps2",
        task_id="CFM02",
        revision=1,
        emit=lambda _et, _d: None,
        access_mode="workspace_strict",
    )
    try:
        blocked = tb_strict.execute("c5", "document_read", {"path": str(ext / "external_note.md")})
        assert blocked["status"] == "ERROR"
        assert blocked["code"] == "ACCESS_DENIED"
    finally:
        tb_strict.close()
