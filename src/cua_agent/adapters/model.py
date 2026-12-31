"""Unified LLM adapter supporting OpenAI-compatible endpoints (.env) and scripted CI replay (Day 4)."""

from __future__ import annotations

import json
import os
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol

from openai import OpenAI

from cua_agent.core.contracts import ErrorCode


def load_dotenv_file(env_path: Path | None = None) -> dict[str, str]:
    """Lightweight .env loader (does not overwrite existing os.environ keys)."""
    candidates = [env_path] if env_path is not None else [Path.cwd() / ".env"]
    loaded: dict[str, str] = {}
    for p in candidates:
        if p is None or not p.exists():
            continue
        for raw_line in p.read_text(encoding="utf-8-sig").splitlines():
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in ('"', "'"):
                val = val[1:-1]
            loaded[key] = val
            if key not in os.environ or os.environ[key] == "":
                os.environ[key] = val
    return loaded


@dataclass(frozen=True)
class ModelConfig:
    base_url: str
    api_key: str
    model: str = "qwen-plus"
    timeout_seconds: float = 90.0
    max_context_tokens: int = 128000
    max_output_tokens: int = 8192
    temperature: float = 0.0

    @classmethod
    def from_env(cls, env_path: Path | None = None) -> "ModelConfig":
        load_dotenv_file(env_path)
        return cls(
            base_url=os.environ.get(
                "CUA_API_BASE_URL",
                "https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1",
            ),
            api_key=os.environ.get("CUA_API_KEY", ""),
            model=os.environ.get("CUA_MODEL", "qwen-plus"),
            timeout_seconds=float(os.environ.get("CUA_TIMEOUT_SECONDS") or "90"),
            max_context_tokens=int(os.environ.get("CUA_MAX_CONTEXT_TOKENS") or "128000"),
            max_output_tokens=int(os.environ.get("CUA_MAX_OUTPUT_TOKENS") or "8192"),
        )


@dataclass(frozen=True)
class ModelUsage:
    prompt_tokens: int = 0
    completion_tokens: int = 0
    total_tokens: int = 0
    estimated: bool = False


@dataclass(frozen=True)
class ToolCallProposal:
    call_id: str
    name: str
    arguments: dict[str, Any]
    parse_error: str | None = None


@dataclass(frozen=True)
class ModelResponse:
    text: str
    tool_calls: list[ToolCallProposal] = field(default_factory=list)
    usage: ModelUsage = field(default_factory=ModelUsage)
    latency_ms: float = 0.0
    finish_reason: str = "stop"
    mode: str = "real_llm"  # "real_llm" | "scripted"
    reasoning: str = ""


class ModelAdapterError(Exception):
    def __init__(self, code: ErrorCode, message: str) -> None:
        super().__init__(message)
        self.code = code
        self.message = message


class ModelAdapter(Protocol):
    mode: str
    model_name: str
    max_context_tokens: int

    def chat(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        response_format: dict[str, Any] | None = None,
    ) -> ModelResponse: ...


def _estimate_tokens(messages: list[dict[str, Any]], text: str = "") -> int:
    """Conservative token estimator (~1.5 chars per token for mixed Chinese/English)."""
    total_chars = len(text)
    for m in messages:
        total_chars += len(json.dumps(m, ensure_ascii=False))
    return max(1, int(total_chars / 1.5))


class OpenAICompatibleAdapter:
    """Real LLM adapter for Aliyun MaaS / OpenAI-compatible tool-calling endpoints."""

    def __init__(self, config: ModelConfig) -> None:
        if not config.api_key:
            raise ModelAdapterError(
                ErrorCode.ACCESS_DENIED,
                "CUA_API_KEY is empty. Please set your API key in .env before invoking a real model.",
            )
        self.config = config
        self.mode = "real_llm"
        self.model_name = config.model
        self.max_context_tokens = config.max_context_tokens
        self._client = OpenAI(
            base_url=config.base_url,
            api_key=config.api_key,
            timeout=config.timeout_seconds,
        )

    def chat(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        response_format: dict[str, Any] | None = None,
    ) -> ModelResponse:
        t0 = time.monotonic()
        kwargs: dict[str, Any] = {
            "model": self.config.model,
            "messages": messages,
            "temperature": self.config.temperature,
            "max_tokens": self.config.max_output_tokens,
        }
        if tools:
            kwargs["tools"] = tools
            kwargs["tool_choice"] = "auto"
        if response_format is not None:
            kwargs["response_format"] = response_format

        resp = self._client.chat.completions.create(**kwargs)
        latency_ms = (time.monotonic() - t0) * 1000.0

        choice = resp.choices[0]
        msg = choice.message
        text = msg.content or ""
        reasoning = getattr(msg, "reasoning_content", None) or ""
        if not reasoning and getattr(msg, "model_extra", None):
            reasoning = str(msg.model_extra.get("reasoning_content") or "")

        parsed_calls: list[ToolCallProposal] = []
        if msg.tool_calls:
            for tc in msg.tool_calls:
                raw_args = tc.function.arguments or "{}"
                try:
                    args_dict = json.loads(raw_args)
                    if not isinstance(args_dict, dict):
                        raise ValueError("Tool arguments must decode to a JSON object.")
                    parsed_calls.append(
                        ToolCallProposal(
                            call_id=tc.id,
                            name=tc.function.name,
                            arguments=args_dict,
                        )
                    )
                except (json.JSONDecodeError, ValueError) as exc:
                    parsed_calls.append(
                        ToolCallProposal(
                            call_id=tc.id,
                            name=tc.function.name,
                            arguments={},
                            parse_error=f"Malformed tool JSON arguments: {exc}",
                        )
                    )

        if resp.usage is not None:
            usage = ModelUsage(
                prompt_tokens=int(resp.usage.prompt_tokens or 0),
                completion_tokens=int(resp.usage.completion_tokens or 0),
                total_tokens=int(resp.usage.total_tokens or 0),
                estimated=False,
            )
        else:
            p_est = _estimate_tokens(messages)
            c_est = _estimate_tokens([], text)
            usage = ModelUsage(
                prompt_tokens=p_est,
                completion_tokens=c_est,
                total_tokens=p_est + c_est,
                estimated=True,
            )

        return ModelResponse(
            text=text,
            tool_calls=parsed_calls,
            usage=usage,
            latency_ms=latency_ms,
            finish_reason=str(choice.finish_reason or "stop"),
            mode="real_llm",
            reasoning=reasoning,
        )

    def chat_stream(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        on_reasoning_delta: Any = None,
        on_content_delta: Any = None,
        max_tokens: int | None = None,
    ) -> ModelResponse:
        """Stream reasoning_content & content deltas live while assembling complete tool calls safely."""
        t0 = time.monotonic()
        kwargs: dict[str, Any] = {
            "model": self.config.model,
            "messages": messages,
            "temperature": self.config.temperature,
            "max_tokens": max_tokens or self.config.max_output_tokens,
            "stream": True,
            "stream_options": {"include_usage": True},
        }
        if tools:
            kwargs["tools"] = tools
            kwargs["tool_choice"] = "auto"

        reasoning_chunks: list[str] = []
        content_chunks: list[str] = []
        tc_acc: dict[int, dict[str, str]] = {}
        finish_reason = "stop"
        usage_obj: Any = None

        with self._client.chat.completions.create(**kwargs) as stream:
            for chunk in stream:
                if getattr(chunk, "usage", None) is not None:
                    usage_obj = chunk.usage
                if not getattr(chunk, "choices", None):
                    continue
                ch = chunk.choices[0]
                if ch.finish_reason:
                    finish_reason = str(ch.finish_reason)
                delta = ch.delta
                if delta is None:
                    continue

                r_delta = getattr(delta, "reasoning_content", None)
                if not r_delta and getattr(delta, "model_extra", None):
                    r_delta = delta.model_extra.get("reasoning_content")
                if r_delta:
                    reasoning_chunks.append(r_delta)
                    if on_reasoning_delta is not None:
                        on_reasoning_delta(r_delta)

                c_delta = getattr(delta, "content", None)
                if c_delta:
                    content_chunks.append(c_delta)
                    if on_content_delta is not None:
                        on_content_delta(c_delta)

                if getattr(delta, "tool_calls", None):
                    for tc in delta.tool_calls:
                        raw_idx = getattr(tc, "index", None)
                        idx = int(raw_idx) if raw_idx is not None else len(tc_acc)
                        if idx in tc_acc and tc.id and tc_acc[idx]["id"] and tc.id != tc_acc[idx]["id"]:
                            idx = max(tc_acc.keys(), default=-1) + 1
                        entry = tc_acc.setdefault(idx, {"id": "", "name": "", "arguments": ""})
                        if tc.id:
                            entry["id"] = tc.id
                        if tc.function and tc.function.name:
                            if entry["name"] != tc.function.name:
                                entry["name"] += tc.function.name
                        if tc.function and tc.function.arguments:
                            entry["arguments"] += tc.function.arguments

        latency_ms = (time.monotonic() - t0) * 1000.0
        text = "".join(content_chunks)
        reasoning = "".join(reasoning_chunks)

        parsed_calls: list[ToolCallProposal] = []
        for idx in sorted(tc_acc.keys()):
            item = tc_acc[idx]
            raw_args = item["arguments"] or "{}"
            call_id = item["id"] or f"call_{idx}"
            try:
                args_dict = json.loads(raw_args)
                if not isinstance(args_dict, dict):
                    raise ValueError("Tool arguments must decode to a JSON object.")
                parsed_calls.append(
                    ToolCallProposal(call_id=call_id, name=item["name"], arguments=args_dict)
                )
            except (json.JSONDecodeError, ValueError) as exc:
                parsed_calls.append(
                    ToolCallProposal(
                        call_id=call_id,
                        name=item["name"],
                        arguments={},
                        parse_error=f"Malformed tool JSON arguments: {exc}",
                    )
                )

        if usage_obj is not None:
            usage = ModelUsage(
                prompt_tokens=int(getattr(usage_obj, "prompt_tokens", 0) or 0),
                completion_tokens=int(getattr(usage_obj, "completion_tokens", 0) or 0),
                total_tokens=int(getattr(usage_obj, "total_tokens", 0) or 0),
                estimated=False,
            )
        else:
            p_est = _estimate_tokens(messages)
            c_est = _estimate_tokens([], text + reasoning)
            usage = ModelUsage(
                prompt_tokens=p_est,
                completion_tokens=c_est,
                total_tokens=p_est + c_est,
                estimated=True,
            )

        return ModelResponse(
            text=text,
            tool_calls=parsed_calls,
            usage=usage,
            latency_ms=latency_ms,
            finish_reason=finish_reason,
            mode="real_llm",
            reasoning=reasoning,
        )


class ScriptedModelAdapter:
    """Deterministic scripted adapter for CI, unit tests, and fault drills (mode='scripted')."""

    def __init__(
        self,
        responses: list[ModelResponse],
        *,
        model_name: str = "scripted-replay",
        max_context_tokens: int = 32768,
    ) -> None:
        self.mode = "scripted"
        self.model_name = model_name
        self.max_context_tokens = max_context_tokens
        self._responses = list(responses)
        self._cursor = 0
        self.recorded_messages: list[list[dict[str, Any]]] = []

    def chat(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        response_format: dict[str, Any] | None = None,
    ) -> ModelResponse:
        self.recorded_messages.append(messages)
        if self._cursor >= len(self._responses):
            return ModelResponse(
                text="Scripted responses exhausted.",
                usage=ModelUsage(prompt_tokens=_estimate_tokens(messages), completion_tokens=8, total_tokens=_estimate_tokens(messages) + 8, estimated=True),
                latency_ms=1.0,
                finish_reason="stop",
                mode="scripted",
            )
        resp = self._responses[self._cursor]
        self._cursor += 1
        if resp.usage.total_tokens == 0:
            p_tok = _estimate_tokens(messages)
            c_tok = max(16, _estimate_tokens([], resp.text))
            return ModelResponse(
                text=resp.text,
                tool_calls=resp.tool_calls,
                usage=ModelUsage(
                    prompt_tokens=p_tok,
                    completion_tokens=c_tok,
                    total_tokens=p_tok + c_tok,
                    estimated=True,
                ),
                latency_ms=resp.latency_ms or 2.0,
                finish_reason=resp.finish_reason,
                mode="scripted",
            )
        return resp
