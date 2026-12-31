"""Lightweight zero-dependency MCP Client & Registry (inspired by OpenWork).

Supports both standard Model Context Protocol (MCP) transports over JSON-RPC 2.0:
- `stdio`: spawns local MCP servers (e.g., `npx`, `uvx`, `python -m ...`) with clean handshake & timeout
- `http`: Streamable HTTP / JSON-RPC MCP servers (supports plain JSON and SSE `data:` responses)

All external MCP tools are dynamically namespaced as `mcp__<server_id>__<tool_name>`,
audited in NuwaWork's step log, marked `untrusted_data: True`, and optionally gated by
NuwaWork's NOCA Exact-Call Confirmation UI (`require_confirm: True` by default).
"""

from __future__ import annotations

import hashlib
import json
import os
import queue
import re
import shutil
import subprocess
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

_SENSITIVE_KEY_RE = re.compile(r"(key|token|secret|auth|password|cookie)", re.IGNORECASE)
_MCP_PROTOCOL_VERSION = "2024-11-05"
_SAFE_STDIO_ENV_KEYS = (
    "PATH", "PATHEXT", "SYSTEMROOT", "COMSPEC", "WINDIR",
    "TEMP", "TMP", "USERPROFILE", "HOME", "HOMEDRIVE", "HOMEPATH",
    "APPDATA", "LOCALAPPDATA", "PROGRAMDATA", "LANG", "LC_ALL", "PYTHONUTF8",
)


def _mask_secret(val: str) -> str:
    s = str(val or "")
    if len(s) <= 8:
        return "****" if s else ""
    return f"{s[:4]}****{s[-4:]}"


def _mask_dict(d: dict[str, str]) -> dict[str, str]:
    out: dict[str, str] = {}
    for k, v in (d or {}).items():
        out[k] = _mask_secret(v) if _SENSITIVE_KEY_RE.search(k) else v
    return out


def _sanitize_id(raw: str) -> str:
    clean = re.sub(r"[^a-zA-Z0-9_-]", "_", str(raw or "").strip()).strip("_").lower()
    return clean[:32] or "mcp"


def _parse_jsonrpc_http_body(raw_text: str, *, expected_id: int | None = None) -> dict[str, Any]:
    """Parse either a plain JSON-RPC response or an SSE `data: {...}` stream matching expected_id."""
    txt = raw_text.strip()
    if not txt:
        raise RuntimeError("MCP HTTP 服务端返回空响应体。")
    if txt.startswith("{"):
        return json.loads(txt)
    matched: dict[str, Any] | None = None
    fallback: dict[str, Any] | None = None
    for line in txt.splitlines():
        ln = line.strip()
        if ln.startswith("data:"):
            payload = ln[5:].strip()
            if payload and payload != "[DONE]":
                try:
                    obj = json.loads(payload)
                    if isinstance(obj, dict):
                        if expected_id is not None and obj.get("id") == expected_id:
                            matched = obj
                        elif "result" in obj or "error" in obj:
                            fallback = obj
                except json.JSONDecodeError:
                    continue
    if matched is not None:
        return matched
    if fallback is not None:
        return fallback
    raise RuntimeError(f"MCP HTTP 返回非 JSON-RPC 内容：{txt[:160]}")


def call_http_mcp(
    url: str,
    headers: dict[str, str],
    *,
    method: str,
    params: dict[str, Any] | None = None,
    timeout: float = 15.0,
) -> dict[str, Any]:
    """Execute an MCP JSON-RPC 2.0 call against a Streamable HTTP MCP server."""
    base_headers = {
        "Content-Type": "application/json",
        "Accept": "application/json, text/event-stream",
        **(headers or {}),
    }

    def _post(payload: dict[str, Any], extra_headers: dict[str, str] | None = None) -> tuple[dict[str, Any], str]:
        hdrs = dict(base_headers)
        if extra_headers:
            hdrs.update(extra_headers)
        req = urllib.request.Request(
            url,
            data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            headers=hdrs,
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            sid = resp.headers.get("Mcp-Session-Id") or resp.headers.get("mcp-session-id") or ""
            raw = resp.read(500_000).decode("utf-8", errors="replace")
            if payload.get("id") is None:
                return {}, sid
            return _parse_jsonrpc_http_body(raw, expected_id=payload.get("id")), sid

    session_headers: dict[str, str] = {}
    # Attempt standard initialize + notifications/initialized handshake (non-fatal if server is stateless)
    try:
        _, sid = _post(
            {
                "jsonrpc": "2.0",
                "id": 1,
                "method": "initialize",
                "params": {
                    "protocolVersion": _MCP_PROTOCOL_VERSION,
                    "capabilities": {},
                    "clientInfo": {"name": "NuwaWork", "version": "0.1.0"},
                },
            }
        )
        if sid:
            session_headers["Mcp-Session-Id"] = sid
        try:
            _post({"jsonrpc": "2.0", "method": "notifications/initialized"}, extra_headers=session_headers)
        except Exception:
            pass
    except Exception:
        pass

    resp_obj, _ = _post(
        {
            "jsonrpc": "2.0",
            "id": 2,
            "method": method,
            "params": params or {},
        },
        extra_headers=session_headers,
    )
    if "error" in resp_obj and resp_obj["error"]:
        err = resp_obj["error"]
        msg = err.get("message", str(err)) if isinstance(err, dict) else str(err)
        raise RuntimeError(f"MCP HTTP 错误：{msg}")
    return dict(resp_obj.get("result") or {})


def call_stdio_mcp(
    command: str,
    args: list[str],
    env: dict[str, str] | None,
    *,
    method: str,
    params: dict[str, Any] | None = None,
    timeout: float = 15.0,
) -> dict[str, Any]:
    """Spawn a local stdio MCP server, run initialize + target JSON-RPC method, and cleanly reap."""
    cmd_str = str(command or "").strip()
    if not cmd_str:
        raise ValueError("stdio MCP 服务器缺少启动命令 command。")
    resolved_cmd = shutil.which(cmd_str) or cmd_str

    # Isolate host LLM secrets (CUA_API_KEY / DASHSCOPE_API_KEY): pass ONLY safe OS runtime vars + explicit server env!
    proc_env: dict[str, str] = {}
    for k in _SAFE_STDIO_ENV_KEYS:
        if k in os.environ:
            proc_env[k] = os.environ[k]
    for k, v in (env or {}).items():
        proc_env[str(k)] = str(v)

    proc = subprocess.Popen(
        [resolved_cmd, *[str(a) for a in (args or [])]],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=proc_env,
    )
    assert proc.stdin is not None and proc.stdout is not None

    out_q: queue.Queue[str | None] = queue.Queue()
    stderr_chunks: list[str] = []

    def _reader() -> None:
        try:
            assert proc.stdout is not None
            for line in proc.stdout:
                out_q.put(line)
        finally:
            out_q.put(None)

    def _stderr_drainer() -> None:
        try:
            assert proc.stderr is not None
            for line in proc.stderr:
                if len(stderr_chunks) < 40:
                    stderr_chunks.append(line[:200])
        except Exception:
            pass

    threading.Thread(target=_reader, daemon=True).start()
    threading.Thread(target=_stderr_drainer, daemon=True).start()

    def _send(obj: dict[str, Any]) -> None:
        assert proc.stdin is not None
        proc.stdin.write(json.dumps(obj, ensure_ascii=False) + "\n")
        proc.stdin.flush()

    def _wait_for_id(expected_id: int, deadline: float) -> dict[str, Any]:
        while True:
            rem = deadline - time.monotonic()
            if rem <= 0:
                raise TimeoutError(f"等待 stdio MCP 响应超时（id={expected_id}）")
            try:
                line = out_q.get(timeout=min(rem, 0.5))
            except queue.Empty:
                continue
            if line is None:
                err_txt = "".join(stderr_chunks)[:400]
                raise RuntimeError(f"stdio MCP 进程提前退出：{err_txt}")
            ln = line.strip()
            if not ln or not ln.startswith("{"):
                continue
            try:
                obj = json.loads(ln)
            except json.JSONDecodeError:
                continue
            if isinstance(obj, dict) and obj.get("id") == expected_id:
                return obj

    try:
        deadline = time.monotonic() + timeout
        _send(
            {
                "jsonrpc": "2.0",
                "id": 1,
                "method": "initialize",
                "params": {
                    "protocolVersion": _MCP_PROTOCOL_VERSION,
                    "capabilities": {},
                    "clientInfo": {"name": "NuwaWork", "version": "0.1.0"},
                },
            }
        )
        init_resp = _wait_for_id(1, deadline)
        if init_resp.get("error"):
            raise RuntimeError(f"MCP initialize 失败：{init_resp['error']}")

        _send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        _send({"jsonrpc": "2.0", "id": 2, "method": method, "params": params or {}})
        res_resp = _wait_for_id(2, deadline)
        if res_resp.get("error"):
            err = res_resp["error"]
            msg = err.get("message", str(err)) if isinstance(err, dict) else str(err)
            raise RuntimeError(f"MCP {method} 失败：{msg}")
        return dict(res_resp.get("result") or {})
    finally:
        for stream in (proc.stdin, proc.stdout, proc.stderr):
            try:
                if stream is not None:
                    stream.close()
            except Exception:
                pass
        try:
            if os.name == "nt" and proc.poll() is None:
                subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True, timeout=5)
            elif proc.poll() is None:
                proc.terminate()
            proc.wait(timeout=3)
        except Exception:
            try:
                proc.kill()
                proc.wait(timeout=2)
            except Exception:
                pass


class MCPRegistry:
    """Persists MCP server configurations, discovers tools dynamically, and routes tool calls safely."""

    def __init__(self, *, work_dir: Path) -> None:
        self.work_dir = work_dir
        self.work_dir.mkdir(parents=True, exist_ok=True)
        self.path = self.work_dir / "mcp_servers.json"
        self._lock = threading.Lock()
        self._tool_cache: dict[str, list[dict[str, Any]]] = {}

    def _load_unlocked(self) -> dict[str, dict[str, Any]]:
        if not self.path.exists():
            return {}
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            srvs = data.get("servers") if isinstance(data, dict) else {}
            return {k: v for k, v in srvs.items() if isinstance(v, dict)}
        except Exception:
            return {}

    def _save_unlocked(self, servers: dict[str, dict[str, Any]]) -> None:
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(
            json.dumps({"schema_version": "1.0", "servers": servers}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(tmp, self.path)

    def list_public_servers(self) -> list[dict[str, Any]]:
        with self._lock:
            servers = self._load_unlocked()
            out: list[dict[str, Any]] = []
            for sid, cfg in sorted(servers.items()):
                out.append(
                    {
                        "id": sid,
                        "name": cfg.get("name") or sid,
                        "transport": cfg.get("transport") or "stdio",
                        "command": cfg.get("command") or "",
                        "args": list(cfg.get("args") or []),
                        "env_masked": _mask_dict(cfg.get("env") or {}),
                        "url": cfg.get("url") or "",
                        "headers_masked": _mask_dict(cfg.get("headers") or {}),
                        "enabled": bool(cfg.get("enabled", True)),
                        "require_confirm": bool(cfg.get("require_confirm", True)),
                        "cached_tools": self._tool_cache.get(sid, []),
                    }
                )
            return out

    def upsert_server(
        self,
        *,
        server_id: str,
        name: str = "",
        transport: str = "stdio",
        command: str = "",
        args: list[str] | None = None,
        env: dict[str, str] | None = None,
        url: str = "",
        headers: dict[str, str] | None = None,
        enabled: bool = True,
        require_confirm: bool = True,
    ) -> dict[str, Any]:
        sid = _sanitize_id(server_id or name)
        tr = "http" if str(transport).lower() in ("http", "sse", "streamable-http") else "stdio"
        if tr == "stdio" and not str(command).strip():
            raise ValueError("stdio 类型 MCP 必须填写启动命令（command）。")
        if tr == "http" and not str(url).strip().startswith(("http://", "https://")):
            raise ValueError("http 类型 MCP 必须填写合法的 http/https URL。")

        with self._lock:
            servers = self._load_unlocked()
            prev = servers.get(sid, {})
            # Preserve existing secret values if caller sends masked '****' placeholders
            merged_headers = dict(prev.get("headers") or {})
            for k, v in (headers or {}).items():
                if v and "****" not in str(v):
                    merged_headers[k] = str(v)
            merged_env = dict(prev.get("env") or {})
            for k, v in (env or {}).items():
                if v and "****" not in str(v):
                    merged_env[k] = str(v)

            servers[sid] = {
                "id": sid,
                "name": str(name or sid).strip(),
                "transport": tr,
                "command": str(command or "").strip(),
                "args": [str(a) for a in (args or [])],
                "env": merged_env,
                "url": str(url or "").strip(),
                "headers": merged_headers,
                "enabled": bool(enabled),
                "require_confirm": bool(require_confirm),
            }
            self._save_unlocked(servers)
            self._tool_cache.pop(sid, None)
        return next(s for s in self.list_public_servers() if s["id"] == sid)

    def import_standard_json(self, raw_json: str, *, require_confirm: bool = True) -> list[dict[str, Any]]:
        """Import standard Claude Desktop / Cursor / OpenWork `{"mcpServers": {...}}` JSON config."""
        obj = json.loads(raw_json)
        if not isinstance(obj, dict):
            raise ValueError("JSON 顶层必须是对象。")
        mapping = obj.get("mcpServers") if isinstance(obj.get("mcpServers"), dict) else obj
        imported: list[dict[str, Any]] = []
        for raw_name, cfg in mapping.items():
            if not isinstance(cfg, dict):
                continue
            if cfg.get("url"):
                entry = self.upsert_server(
                    server_id=raw_name,
                    name=raw_name,
                    transport="http",
                    url=str(cfg["url"]),
                    headers=cfg.get("headers") or {},
                    enabled=not bool(cfg.get("disabled", False)),
                    require_confirm=require_confirm,
                )
            elif cfg.get("command"):
                entry = self.upsert_server(
                    server_id=raw_name,
                    name=raw_name,
                    transport="stdio",
                    command=str(cfg["command"]),
                    args=list(cfg.get("args") or []),
                    env=cfg.get("env") or {},
                    enabled=not bool(cfg.get("disabled", False)),
                    require_confirm=require_confirm,
                )
            else:
                continue
            imported.append(entry)
        if not imported:
            raise ValueError("未在 JSON 中找到有效的 MCP 服务器配置（需包含 command 或 url）。")
        return imported

    def toggle_server(self, server_id: str, enabled: bool) -> bool:
        with self._lock:
            servers = self._load_unlocked()
            if server_id not in servers:
                return False
            servers[server_id]["enabled"] = bool(enabled)
            self._save_unlocked(servers)
            return True

    def set_require_confirm(self, server_id: str, require_confirm: bool) -> bool:
        with self._lock:
            servers = self._load_unlocked()
            if server_id not in servers:
                return False
            servers[server_id]["require_confirm"] = bool(require_confirm)
            self._save_unlocked(servers)
            return True

    def delete_server(self, server_id: str) -> bool:
        with self._lock:
            servers = self._load_unlocked()
            if server_id not in servers:
                return False
            del servers[server_id]
            self._save_unlocked(servers)
            self._tool_cache.pop(server_id, None)
            return True

    def _get_raw_server(self, server_id: str) -> dict[str, Any] | None:
        with self._lock:
            return self._load_unlocked().get(server_id)

    def discover_tools(self, server_id: str, *, timeout: float = 12.0) -> dict[str, Any]:
        cfg = self._get_raw_server(server_id)
        if cfg is None:
            raise KeyError(f"未找到 MCP 服务器：{server_id}")
        t0 = time.monotonic()
        if cfg.get("transport") == "http":
            res = call_http_mcp(cfg["url"], cfg.get("headers") or {}, method="tools/list", timeout=timeout)
        else:
            res = call_stdio_mcp(
                cfg["command"],
                cfg.get("args") or [],
                cfg.get("env") or {},
                method="tools/list",
                timeout=timeout,
            )
        tools_raw = list(res.get("tools") or [])
        normalized: list[dict[str, Any]] = []
        for t in tools_raw:
            if not isinstance(t, dict) or not t.get("name"):
                continue
            normalized.append(
                {
                    "name": str(t["name"]),
                    "description": str(t.get("description") or f"MCP 工具 {t['name']}")[:240],
                    "inputSchema": t.get("inputSchema") if isinstance(t.get("inputSchema"), dict) else {"type": "object", "properties": {}},
                }
            )
        with self._lock:
            self._tool_cache[server_id] = normalized
        return {
            "ok": True,
            "server_id": server_id,
            "tool_count": len(normalized),
            "tools": normalized,
            "latency_ms": round((time.monotonic() - t0) * 1000.0, 1),
        }

    def collect_enabled_openai_tools(self, *, timeout_per_server: float = 6.0) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
        """Discover tools from all enabled MCP servers -> (openai_schemas, routing_map)."""
        schemas: list[dict[str, Any]] = []
        routing: dict[str, dict[str, Any]] = {}
        with self._lock:
            enabled_ids = [sid for sid, c in self._load_unlocked().items() if c.get("enabled", True)]

        for sid in enabled_ids:
            cfg = self._get_raw_server(sid)
            if not cfg:
                continue
            tools = self._tool_cache.get(sid)
            if tools is None:
                try:
                    disc = self.discover_tools(sid, timeout=timeout_per_server)
                    tools = disc["tools"]
                except Exception:
                    continue
            req_cfm = bool(cfg.get("require_confirm", True))
            for t in tools:
                tname = str(t["name"])
                safe_tname = re.sub(r"[^a-zA-Z0-9_-]", "_", tname)
                raw_ns = f"mcp__{sid}__{safe_tname}"
                if len(raw_ns) > 64 or raw_ns in routing:
                    h = hashlib.sha256(f"{sid}:{tname}".encode("utf-8")).hexdigest()[:6]
                    ns_name = f"{raw_ns[:57]}_{h}"
                else:
                    ns_name = raw_ns
                routing[ns_name] = {
                    "server_id": sid,
                    "server_name": cfg.get("name") or sid,
                    "tool_name": tname,
                    "require_confirm": req_cfm,
                }
                desc_prefix = "[MCP·需确认] " if req_cfm else "[MCP] "
                schemas.append(
                    {
                        "type": "function",
                        "function": {
                            "name": ns_name,
                            "description": f"{desc_prefix}({cfg.get('name') or sid}) {t['description']}",
                            "parameters": t["inputSchema"],
                        },
                    }
                )
        return schemas, routing

    def call_tool(
        self,
        *,
        server_id: str,
        tool_name: str,
        arguments: dict[str, Any],
        timeout: float = 30.0,
    ) -> dict[str, Any]:
        cfg = self._get_raw_server(server_id)
        if cfg is None:
            return {"status": "ERROR", "message": f"未找到 MCP 服务器：{server_id}"}
        if not cfg.get("enabled", True):
            return {"status": "ERROR", "message": f"MCP 服务器 {server_id} 已被禁用。"}

        try:
            if cfg.get("transport") == "http":
                res = call_http_mcp(
                    cfg["url"],
                    cfg.get("headers") or {},
                    method="tools/call",
                    params={"name": tool_name, "arguments": arguments or {}},
                    timeout=timeout,
                )
            else:
                res = call_stdio_mcp(
                    cfg["command"],
                    cfg.get("args") or [],
                    cfg.get("env") or {},
                    method="tools/call",
                    params={"name": tool_name, "arguments": arguments or {}},
                    timeout=timeout,
                )
            content_blocks = res.get("content") or []
            texts: list[str] = []
            for blk in content_blocks:
                if isinstance(blk, dict):
                    if blk.get("type") == "text" and blk.get("text") is not None:
                        texts.append(str(blk["text"]))
                    else:
                        texts.append(json.dumps(blk, ensure_ascii=False))
                else:
                    texts.append(str(blk))
            is_err = bool(res.get("isError", False))
            return {
                "status": "ERROR" if is_err else "OK",
                "mcp_server": server_id,
                "mcp_tool": tool_name,
                "output": "\n".join(texts)[:20000] if texts else json.dumps(res, ensure_ascii=False)[:20000],
                "untrusted_data": True,
            }
        except Exception as exc:
            return {"status": "ERROR", "mcp_server": server_id, "mcp_tool": tool_name, "message": str(exc)}
