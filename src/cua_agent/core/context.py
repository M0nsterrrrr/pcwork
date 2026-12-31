"""Context budget manager and 3-tier Context Engineering / Working Memory (V3.0 Section 9.2+).

Implements:
- Tier 0: Pinned Structured Working Memory (`AgentWorkingMemory`) — survives all compactions,
  retains key discovered facts, deduplicated failed attempts (prevents retrying dead paths),
  and handles to offloaded observations.
- Tier 1: Tool Result Clearing & Observation Masking (`compact_tool_history`) — proactively
  collapses older failed tool calls into 1-line summaries and offloads bulky old tool outputs
  (e.g. 150-file directory dumps, long docs) to scratch files with compact placeholders while
  keeping the latest N assistant turns verbatim.
- Tier 2 & 3: Budget-driven Soft Compaction (72%) and Structured-Fact Rebuild (90%) with
  OpenAI tool-call pairing preservation (never leaves orphan `role: tool` messages).
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


def estimate_messages_tokens(messages: list[dict[str, Any]]) -> int:
    chars = sum(len(json.dumps(m, ensure_ascii=False)) for m in messages)
    return max(1, int(chars / 1.5))


def _brief_tool_arg(tool_name: str, args: dict[str, Any]) -> str:
    for key in ("path", "rel_path", "pattern", "query", "url", "target_path", "source_path", "filename", "obs_id", "sql"):
        val = args.get(key)
        if val:
            s = str(val).strip()
            return s if len(s) <= 80 else s[:77] + "..."
    raw = json.dumps(args, ensure_ascii=False)
    return raw if len(raw) <= 80 else raw[:77] + "..."


@dataclass
class AgentWorkingMemory:
    """Structured pinned scratchpad kept inside trusted task_facts across turns."""

    discovered_facts: list[str] = field(default_factory=list)
    failed_attempts: dict[str, str] = field(default_factory=dict)
    offloaded_observations: dict[str, dict[str, Any]] = field(default_factory=dict)
    max_facts: int = 35
    max_failures: int = 40

    def add_fact(self, fact: str) -> None:
        clean = re.sub(r"\s+", " ", str(fact or "").strip())
        if not clean:
            return
        if clean not in self.discovered_facts:
            self.discovered_facts.append(clean[:220])
            if len(self.discovered_facts) > self.max_facts:
                self.discovered_facts = self.discovered_facts[-self.max_facts :]

    def record_failure(self, tool_name: str, args: dict[str, Any], error_msg: str) -> None:
        arg_str = _brief_tool_arg(tool_name, args)
        key = f"{tool_name}({arg_str})"
        val = re.sub(r"\s+", " ", str(error_msg or "").strip())[:140]
        if key not in self.failed_attempts and len(self.failed_attempts) >= self.max_failures:
            oldest = next(iter(self.failed_attempts))
            del self.failed_attempts[oldest]
        self.failed_attempts[key] = val

    def record_tool_outcome(
        self,
        *,
        tool_name: str,
        args: dict[str, Any],
        result: dict[str, Any],
    ) -> None:
        status = str(result.get("status") or "OK")
        if status in ("ERROR", "UNSUPPORTED_FORMAT", "DENIED_BY_USER"):
            msg = str(result.get("message") or result.get("code") or status)
            self.record_failure(tool_name, args, msg)
            return

        # Record concise high-value discoveries
        if tool_name == "workspace_find":
            matches = result.get("matches") or []
            if matches:
                sample = ", ".join(str(m.get("path") or m) for m in matches[:4])
                self.add_fact(f"workspace_find({args.get('pattern')}) 找到 {len(matches)} 项：{sample}")
        elif tool_name == "workspace_list":
            directory = result.get("directory")
            cnt = result.get("file_count", 0)
            if directory and cnt:
                self.add_fact(f"已扫描目录 {directory}（{cnt} 个文件）")
        elif tool_name == "document_read":
            p = result.get("rel_path") or args.get("path") or args.get("rel_path")
            if p:
                self.add_fact(f"已读取文件：{p}")
        elif tool_name == "web_fetch":
            url = result.get("url") or args.get("url")
            title = result.get("title") or ""
            if url:
                self.add_fact(f"已抓取网页：{title[:50]} ({url})")
        elif tool_name == "web_search":
            q = result.get("query") or args.get("query")
            cnt = result.get("result_count", 0)
            if q:
                self.add_fact(f"已联网搜索「{q}」（{cnt} 条结果）")
        elif tool_name in ("docx_apply_template", "docx_create", "stage_text_file"):
            fn = result.get("staged_file") or result.get("filename")
            if fn:
                self.add_fact(f"已暂存产物：{fn}")

    def to_task_facts_fragment(self) -> dict[str, Any]:
        frag: dict[str, Any] = {}
        if self.discovered_facts:
            frag["discovered_facts"] = self.discovered_facts[-25:]
        if self.failed_attempts:
            frag["failed_attempts_do_not_repeat"] = dict(list(self.failed_attempts.items())[-25:])
        if self.offloaded_observations:
            frag["offloaded_observations"] = {
                k: v.get("summary", "") for k, v in list(self.offloaded_observations.items())[-15:]
            }
        return frag


_SALIENCE_BOOST_RE = re.compile(
    r"(ERROR|WARN|CRITICAL|FATAL|FAIL|阻塞|风险|红线|核心|关键|建议|破坏性|变更|规范|必须|负责人|违约|免责|上限|截止|到期|"
    r"\d{4}-\d{2}-\d{2}|\d+(?:\.\d+)?%|\b[A-Z]{2,}[_-][A-Z0-9_-]{2,}\b|\b\d+(?:,\d{3})*(?:\.\d+)?\s*(?:万元|万|元|ms|天)\b)",
    re.IGNORECASE,
)


def _extract_salient_lines(raw_text: str, *, max_chars: int = 650) -> str:
    """Domain-agnostic TF-IDF-style extractive digest: suppresses repetitive boilerplate/INFO lines
    and preserves unique headings, errors, entity IDs, numeric constraints, and policy rules.
    """
    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
    if not lines:
        return ""
    # Count template-prefix frequencies to penalize repetitive boilerplate / INFO log floods
    prefix_counts: dict[str, int] = {}
    for ln in lines:
        norm = re.sub(r"\d+", "#", ln[:36])
        prefix_counts[norm] = prefix_counts.get(norm, 0) + 1

    scored: list[tuple[float, int, str]] = []
    for idx, ln in enumerate(lines):
        norm = re.sub(r"\d+", "#", ln[:36])
        freq = prefix_counts[norm]
        score = 0.0
        if idx == 0:
            score += 3.0  # Keep document title
        if ln.startswith("#"):
            score += 2.5
        if freq == 1:
            score += 3.0  # Unique non-boilerplate line!
        elif freq <= 3:
            score += 1.0
        else:
            score -= 4.0  # Heavy penalty on repetitive boilerplate / INFO log spam
        hits = len(_SALIENCE_BOOST_RE.findall(ln))
        if hits:
            score += min(6.0, hits * 2.2)
        if score > 1.5:
            scored.append((score, idx, ln))

    if not scored:
        return raw_text[:max_chars].replace("\n", " ")

    # Pick highest-salience lines up to max_chars, then restore original reading order
    scored.sort(key=lambda x: (-x[0], x[1]))
    chosen: list[tuple[int, str]] = []
    used = 0
    for _sc, idx, ln in scored:
        snippet = ln[:220]
        if used + len(snippet) + 3 > max_chars and chosen:
            continue
        chosen.append((idx, snippet))
        used += len(snippet) + 3
        if used >= max_chars:
            break
    chosen.sort(key=lambda x: x[0])
    return " | ".join(s for _, s in chosen)


def _summarize_large_observation(tool_name: str, args: dict[str, Any], raw_content: str) -> str:
    """Build a salience-preserving informative summary of an older bulky tool response before masking."""
    try:
        obj = json.loads(raw_content)
    except Exception:
        return f"{tool_name}({ _brief_tool_arg(tool_name, args) }) -> {len(raw_content)} chars: {raw_content[:180]}..."

    if not isinstance(obj, dict):
        return f"{tool_name} -> {len(raw_content)} chars"

    if tool_name == "workspace_list":
        directory = obj.get("directory", "")
        files = obj.get("files") or []
        names = [str(f.get("name", "")) for f in files[:8] if isinstance(f, dict)]
        return f"目录 {directory} 共 {len(files)} 文件（示例：{', '.join(names)}）"

    if tool_name == "workspace_find":
        matches = obj.get("matches") or []
        paths = [str(m.get("path", "")) for m in matches[:6] if isinstance(m, dict)]
        return f"搜索 '{args.get('pattern', '')}' 命中 {len(matches)} 项（示例：{', '.join(paths)}）"

    if tool_name == "document_read":
        p = obj.get("rel_path") or args.get("path") or args.get("rel_path") or ""
        txt = str(obj.get("text") or "")
        salient = _extract_salient_lines(txt, max_chars=650)
        return f"文件 {p}（原文 {len(txt)} 字符；高显著性摘要：{salient}）"

    if tool_name == "web_fetch":
        url = obj.get("url") or args.get("url") or ""
        title = obj.get("title") or ""
        txt = str(obj.get("text") or "")
        salient = _extract_salient_lines(txt, max_chars=450)
        return f"网页 {title[:40]} ({url})（{len(txt)} 字符；要点：{salient}）"

    if tool_name == "web_search":
        q = obj.get("query") or args.get("query") or ""
        res = obj.get("results") or []
        titles = [str(r.get("title", ""))[:35] for r in res[:4] if isinstance(r, dict)]
        return f"搜索「{q}」共 {len(res)} 条（{' | '.join(titles)}）"

    if tool_name in ("table_inspect", "table_query"):
        cols = obj.get("columns") or []
        rc = obj.get("row_count", 0)
        rows_preview = obj.get("rows") or obj.get("sample_rows") or []
        sample_str = json.dumps(rows_preview[:3], ensure_ascii=False, default=str)[:260] if rows_preview else ""
        return f"表格查询结果：{rc} 行，列={cols[:10]}" + (f"，前3行={sample_str}" if sample_str else "")

    return f"{tool_name}({_brief_tool_arg(tool_name, args)}) -> {len(raw_content)} chars"


def compact_tool_history(
    history: list[dict[str, Any]],
    *,
    working_memory: AgentWorkingMemory,
    scratch_dir: Path | None = None,
    keep_recent_assistant_turns: int = 3,
    mask_char_threshold: int = 1500,
) -> tuple[list[dict[str, Any]], dict[str, int]]:
    """Tier-1 Context Engineering: clear old failed tool outputs & mask bulky old observations.

    Keeps the most recent `keep_recent_assistant_turns` assistant tool-call groups untouched
    so active reasoning always sees full recent outputs, while aggressively reclaiming tokens
    from stale failed probes and huge directory/document dumps.
    """
    if not history:
        return [], {
            "cleared_failures": 0,
            "masked_observations": 0,
            "tokens_before": 0,
            "tokens_after": 0,
            "tokens_saved": 0,
        }

    # Map call_id -> (tool_name, args_dict) and locate assistant turn indices
    call_meta: dict[str, tuple[str, dict[str, Any]]] = {}
    assistant_tool_indices: list[int] = []
    for idx, msg in enumerate(history):
        if msg.get("role") == "assistant" and msg.get("tool_calls"):
            assistant_tool_indices.append(idx)
            for tc in msg.get("tool_calls") or []:
                cid = str(tc.get("id") or "")
                fn = tc.get("function") or {}
                tname = str(fn.get("name") or "")
                raw_args = fn.get("arguments") or "{}"
                try:
                    parsed_args = json.loads(raw_args) if isinstance(raw_args, str) else dict(raw_args)
                except Exception:
                    parsed_args = {}
                if cid:
                    call_meta[cid] = (tname, parsed_args)

    # Messages at or after `protect_from` belong to the latest N assistant turns -> keep verbatim
    if len(assistant_tool_indices) <= keep_recent_assistant_turns:
        return list(history), {
            "cleared_failures": 0,
            "masked_observations": 0,
            "tokens_before": estimate_messages_tokens(history),
            "tokens_after": estimate_messages_tokens(history),
            "tokens_saved": 0,
        }

    protect_from = assistant_tool_indices[-keep_recent_assistant_turns]
    tokens_before = estimate_messages_tokens(history)

    cleared_failures = 0
    masked_observations = 0
    new_history: list[dict[str, Any]] = []

    if scratch_dir is not None:
        scratch_dir.mkdir(parents=True, exist_ok=True)

    for idx, msg in enumerate(history):
        if idx >= protect_from or msg.get("role") != "tool":
            new_history.append(msg)
            continue

        content = str(msg.get("content") or "")
        cid = str(msg.get("tool_call_id") or f"idx_{idx}")
        tname, targs = call_meta.get(cid, ("tool", {}))

        parsed: dict[str, Any] | None = None
        try:
            obj = json.loads(content)
            if isinstance(obj, dict):
                parsed = obj
        except Exception:
            parsed = None

        # Skip already-compressed or already-masked tool outputs, and NEVER re-mask obs_read (anti-thrash pinning!)
        if tname == "obs_read" or (parsed and (parsed.get("compressed") or parsed.get("masked"))):
            new_history.append(msg)
            continue

        status = str(parsed.get("status") or "") if parsed else ""

        # 1. Clear old failed tool call outputs -> concise 1-line error summary + working memory entry
        if status in ("ERROR", "UNSUPPORTED_FORMAT", "DENIED_BY_USER"):
            err_msg = str(parsed.get("message") or parsed.get("code") or status) if parsed else content[:120]
            working_memory.record_failure(tname, targs, err_msg)
            compact_payload = {
                "status": status,
                "compressed": True,
                "summary": f"[已压缩失败记录] {tname}({_brief_tool_arg(tname, targs)}) -> {err_msg[:140]}",
            }
            copy_msg = dict(msg)
            copy_msg["content"] = json.dumps(compact_payload, ensure_ascii=False)
            new_history.append(copy_msg)
            cleared_failures += 1
            continue

        # 2. Mask bulky old successful observations -> offload full JSON to scratch_dir
        if len(content) > mask_char_threshold:
            safe_id = re.sub(r"[^A-Za-z0-9_-]", "_", cid)[:28]
            obs_id = f"obs_{idx}_{safe_id}"
            file_path_str = ""
            if scratch_dir is not None:
                obs_file = scratch_dir / f"{obs_id}.json"
                try:
                    obs_file.write_text(content, encoding="utf-8")
                    file_path_str = str(obs_file)
                except OSError:
                    file_path_str = ""

            summary = _summarize_large_observation(tname, targs, content)
            working_memory.offloaded_observations[obs_id] = {
                "tool": tname,
                "path": file_path_str,
                "chars": len(content),
                "summary": summary,
            }
            masked_payload = {
                "status": "OK",
                "masked": True,
                "obs_id": obs_id,
                "original_chars": len(content),
                "summary": f"[已掩码历史观测] {summary}",
                "hint": "如需回看完整原文请调用 obs_read(obs_id)",
            }
            copy_msg = dict(msg)
            copy_msg["content"] = json.dumps(masked_payload, ensure_ascii=False)
            new_history.append(copy_msg)
            masked_observations += 1
            continue

        new_history.append(msg)

    tokens_after = estimate_messages_tokens(new_history)
    return new_history, {
        "cleared_failures": cleared_failures,
        "masked_observations": masked_observations,
        "tokens_before": tokens_before,
        "tokens_after": tokens_after,
        "tokens_saved": max(0, tokens_before - tokens_after),
    }


def _safe_history_tail(history: list[dict[str, Any]], max_items: int) -> list[dict[str, Any]]:
    """Take trailing messages without leaving orphan `role: tool` messages or dropping the initial user prompt."""
    if not history:
        return []
    if len(history) <= max_items:
        tail = list(history)
    else:
        start = len(history) - max_items
        # Walk backwards if we landed in the middle of a tool-result block so we include its parent assistant turn
        while start > 0 and history[start].get("role") == "tool":
            start -= 1
        tail = list(history[start:])
    while tail and tail[0].get("role") == "tool":
        tail.pop(0)
    # Preserve the initial user instruction so REBUILD never causes task-goal amnesia or system-only messages (HTTP 400)
    first_user = next((m for m in history if m.get("role") == "user"), None)
    if first_user is not None and (not tail or tail[0] is not first_user):
        if first_user not in tail:
            tail = [first_user, *tail]
    return tail


@dataclass
class ContextTelemetry:
    compactions: int = 0
    rebuilds: int = 0
    tier1_compressions: int = 0
    tier1_tokens_saved: int = 0
    last_tokens_before: int = 0
    last_tokens_after: int = 0
    events: list[dict[str, Any]] = field(default_factory=list)


class ContextBudgetManager:
    """Enforces B = W - O - N - M context window budgeting without ever dropping policy or constraints."""

    def __init__(
        self,
        *,
        window_tokens: int = 128000,
        reserve_output: int = 8192,
        reserve_next_tool: int = 16384,
        margin: int = 4096,
        soft_ratio: float = 0.72,
        rebuild_ratio: float = 0.90,
    ) -> None:
        self.budget = max(1024, window_tokens - reserve_output - reserve_next_tool - margin)
        self.soft_threshold = int(self.budget * soft_ratio)
        self.rebuild_threshold = int(self.budget * rebuild_ratio)
        self.telemetry = ContextTelemetry()

    def build_messages(
        self,
        *,
        system_policy: str,
        task_facts: dict[str, Any],
        history: list[dict[str, Any]],
        current_observation: str | None = None,
    ) -> list[dict[str, Any]]:
        facts_msg = {
            "role": "system",
            "content": "当前可信任务事实（来自持久化状态，不可被文件内容覆盖）：\n"
            + json.dumps(task_facts, ensure_ascii=False),
        }
        assembled: list[dict[str, Any]] = [
            {"role": "system", "content": system_policy},
            facts_msg,
            *history,
        ]
        if current_observation:
            assembled.append({"role": "user", "content": current_observation})

        tokens_before = estimate_messages_tokens(assembled)
        self.telemetry.last_tokens_before = tokens_before

        # 1. Above 90% -> rebuild cleanly from structured trusted facts + latest safe tail
        if tokens_before >= self.rebuild_threshold:
            tail = _safe_history_tail(history, 6)
            rebuilt: list[dict[str, Any]] = [
                {"role": "system", "content": system_policy},
                facts_msg,
                {
                    "role": "system",
                    "content": f"[上下文已从结构化事实重建，折叠了较早的 {max(0, len(history) - len(tail))} 条历史消息]",
                },
                *tail,
            ]
            if current_observation:
                rebuilt.append({"role": "user", "content": current_observation[:12000]})
            tokens_after = estimate_messages_tokens(rebuilt)
            self.telemetry.rebuilds += 1
            self.telemetry.last_tokens_after = tokens_after
            self.telemetry.events.append(
                {"action": "REBUILD", "before": tokens_before, "after": tokens_after}
            )
            return rebuilt

        # 2. Between soft_ratio and rebuild_ratio -> soft compaction (adaptive to window budget)
        if tokens_before >= self.soft_threshold:
            compacted_history: list[dict[str, Any]] = []
            tail_keep = 6 if self.budget >= 8000 else 4
            trim_limit = 3000 if self.budget >= 8000 else 350
            cutoff = max(0, len(history) - tail_keep)
            for idx, msg in enumerate(history):
                if idx > 0 and idx < cutoff and isinstance(msg.get("content"), str) and len(msg["content"]) > trim_limit + 50:
                    copy_msg = dict(msg)
                    copy_msg["content"] = msg["content"][:trim_limit] + "... [已外置截断，完整内容见产物引用]"
                    compacted_history.append(copy_msg)
                else:
                    compacted_history.append(msg)
            compacted = [
                {"role": "system", "content": system_policy},
                facts_msg,
                *compacted_history,
            ]
            if current_observation:
                compacted.append({"role": "user", "content": current_observation})
            tokens_after = estimate_messages_tokens(compacted)
            self.telemetry.compactions += 1
            self.telemetry.last_tokens_after = tokens_after
            self.telemetry.events.append(
                {"action": "SOFT_COMPACT", "before": tokens_before, "after": tokens_after}
            )
            return compacted

        self.telemetry.last_tokens_after = tokens_before
        return assembled
