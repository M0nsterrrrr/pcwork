"""Model provider presets (12 providers) and local profile persistence for the NuwaWork UI."""

from __future__ import annotations

import json
import os
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from cua_agent.adapters.model import ModelConfig, load_dotenv_file


@dataclass(frozen=True)
class ProviderPreset:
    id: str
    name: str
    base_url: str
    default_model: str
    suggested_models: tuple[str, ...]
    default_context_tokens: int = 128000
    default_output_tokens: int = 8192
    notes: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "name": self.name,
            "base_url": self.base_url,
            "default_model": self.default_model,
            "suggested_models": list(self.suggested_models),
            "default_context_tokens": self.default_context_tokens,
            "default_output_tokens": self.default_output_tokens,
            "notes": self.notes,
        }


PROVIDER_PRESETS: tuple[ProviderPreset, ...] = (
    ProviderPreset(
        id="aliyun_token_plan",
        name="阿里 Token Plan",
        base_url="https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1",
        default_model="qwen4-max",
        suggested_models=("qwen4-max", "qwen3.5-plus", "qwen3-coder-plus", "kimi-k2.5", "glm-5", "MiniMax-M2.5"),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="阿里云 MaaS Token Plan OpenAI 兼容端点",
    ),
    ProviderPreset(
        id="volcengine_agent_plan",
        name="火山 Agent Plan（豆包/方舟）",
        base_url="https://ark.cn-beijing.volces.com/api/coding/v3",
        default_model="doubao-seed-2.0-pro",
        suggested_models=("doubao-seed-2.0-pro", "doubao-1-5-pro-256k", "deepseek-v3-250324", "kimi-k2"),
        default_context_tokens=256000,
        default_output_tokens=8192,
        notes="火山引擎方舟 Agent / Coding Plan（也可改用 /api/v3 与推理接入点 ID）",
    ),
    ProviderPreset(
        id="qwen",
        name="Qwen（通义千问 DashScope）",
        base_url="https://dashscope.aliyuncs.com/compatible-mode/v1",
        default_model="qwen-max",
        suggested_models=("qwen-max", "qwen-plus", "qwen3-235b-a22b", "qwen-long"),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="阿里云百炼 DashScope 官方 OpenAI 兼容端点",
    ),
    ProviderPreset(
        id="deepseek",
        name="DeepSeek",
        base_url="https://api.deepseek.com/v1",
        default_model="deepseek-reasoner",
        suggested_models=("deepseek-reasoner", "deepseek-chat"),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="DeepSeek 官方 API（deepseek-reasoner 原生输出思考链）",
    ),
    ProviderPreset(
        id="openai",
        name="OpenAI",
        base_url="https://api.openai.com/v1",
        default_model="gpt-4.1",
        suggested_models=("gpt-5", "gpt-4.1", "gpt-4o", "o3", "o4-mini"),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="OpenAI 官方 API",
    ),
    ProviderPreset(
        id="gemini",
        name="Gemini（Google）",
        base_url="https://generativelanguage.googleapis.com/v1beta/openai/",
        default_model="gemini-2.5-pro",
        suggested_models=("gemini-2.5-pro", "gemini-2.5-flash", "gemini-2.0-flash"),
        default_context_tokens=256000,
        default_output_tokens=8192,
        notes="Google AI Studio OpenAI 兼容接口",
    ),
    ProviderPreset(
        id="claude",
        name="Claude（Anthropic）",
        base_url="https://api.anthropic.com/v1/",
        default_model="claude-sonnet-4-5",
        suggested_models=("claude-sonnet-4-5", "claude-opus-4-1", "claude-3-7-sonnet-latest"),
        default_context_tokens=200000,
        default_output_tokens=8192,
        notes="Anthropic 官方 OpenAI 兼容层或第三方反代地址",
    ),
    ProviderPreset(
        id="kimi",
        name="Kimi（Moonshot）",
        base_url="https://api.moonshot.cn/v1",
        default_model="kimi-k2.5",
        suggested_models=("kimi-k2.5", "kimi-k2-0711-preview", "moonshot-v1-128k"),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="月之暗面 Moonshot 官方 API",
    ),
    ProviderPreset(
        id="minimax",
        name="MiniMax",
        base_url="https://api.minimaxi.com/v1",
        default_model="MiniMax-M2.5",
        suggested_models=("MiniMax-M2.5", "MiniMax-Text-01", "abab6.5s-chat"),
        default_context_tokens=200000,
        default_output_tokens=8192,
        notes="MiniMax 官方 OpenAI 兼容端点",
    ),
    ProviderPreset(
        id="zai",
        name="Z.ai（智谱 GLM）",
        base_url="https://open.bigmodel.cn/api/paas/v4",
        default_model="glm-5",
        suggested_models=("glm-5", "glm-4.7", "glm-4-plus", "glm-4-long"),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="智谱 Z.ai / BigModel 开放平台（国际站可改 https://api.z.ai/api/paas/v4）",
    ),
    ProviderPreset(
        id="openrouter",
        name="OpenRouter",
        base_url="https://openrouter.ai/api/v1",
        default_model="anthropic/claude-sonnet-4",
        suggested_models=(
            "anthropic/claude-sonnet-4",
            "openai/gpt-4.1",
            "google/gemini-2.5-pro",
            "deepseek/deepseek-r1",
            "qwen/qwen3-235b-a22b",
        ),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="OpenRouter 统一聚合网关",
    ),
    ProviderPreset(
        id="custom_openai",
        name="自定义 OpenAI 兼容接口",
        base_url="http://127.0.0.1:8000/v1",
        default_model="custom-model",
        suggested_models=("custom-model",),
        default_context_tokens=128000,
        default_output_tokens=8192,
        notes="支持任意 vLLM / Ollama / OneAPI / NewAPI 等第三方 OpenAI 兼容接口",
    ),
)

PRESET_BY_ID: dict[str, ProviderPreset] = {p.id: p for p in PROVIDER_PRESETS}


def mask_api_key(key: str) -> str:
    if not key:
        return ""
    if len(key) <= 8:
        return "*" * len(key)
    return f"{key[:4]}****{key[-4:]}"


def _guess_provider_id(base_url: str) -> str:
    low = (base_url or "").lower()
    if "token-plan" in low:
        return "aliyun_token_plan"
    if "volces.com" in low:
        return "volcengine_agent_plan"
    if "dashscope" in low:
        return "qwen"
    if "deepseek" in low:
        return "deepseek"
    if "generativelanguage.googleapis" in low:
        return "gemini"
    if "anthropic" in low:
        return "claude"
    if "moonshot" in low:
        return "kimi"
    if "minimax" in low:
        return "minimax"
    if "bigmodel" in low or "api.z.ai" in low:
        return "zai"
    if "openrouter" in low:
        return "openrouter"
    if "api.openai.com" in low:
        return "openai"
    return "custom_openai"


class ModelProfileStore:
    """Manages per-provider API configs locally (work_dir/model_profiles.json) synced with .env."""

    def __init__(self, *, work_dir: Path, project_root: Path) -> None:
        self.work_dir = work_dir
        self.project_root = project_root
        self.store_path = work_dir / "model_profiles.json"
        self.work_dir.mkdir(parents=True, exist_ok=True)
        self._lock = threading.Lock()
        self._data = self._load_or_bootstrap()

    def _load_or_bootstrap(self) -> dict[str, Any]:
        env_path = self.project_root / ".env"
        load_dotenv_file(env_path)
        env_cfg = ModelConfig.from_env(env_path)

        if self.store_path.exists():
            try:
                data = json.loads(self.store_path.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "active_provider" in data and "profiles" in data:
                    return data
            except Exception:
                pass

        guessed_id = _guess_provider_id(env_cfg.base_url)
        profiles: dict[str, dict[str, Any]] = {}
        for p in PROVIDER_PRESETS:
            profiles[p.id] = {
                "base_url": p.base_url,
                "api_key": "",
                "model": p.default_model,
                "max_context_tokens": p.default_context_tokens,
                "max_output_tokens": p.default_output_tokens,
                "timeout_seconds": 90.0,
            }
        # Seed active provider with whatever user already put in .env
        profiles[guessed_id] = {
            "base_url": env_cfg.base_url,
            "api_key": env_cfg.api_key,
            "model": env_cfg.model,
            "max_context_tokens": max(env_cfg.max_context_tokens, 128000),
            "max_output_tokens": max(env_cfg.max_output_tokens, 8192),
            "timeout_seconds": max(env_cfg.timeout_seconds, 90.0),
        }
        data = {"active_provider": guessed_id, "profiles": profiles}
        self._persist(data)
        return data

    def _persist(self, data: dict[str, Any]) -> None:
        tmp = self.store_path.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, self.store_path)

    def _sync_dotenv(self, cfg: ModelConfig) -> None:
        """Patch only CUA_* keys in project .env while preserving all unrelated secrets/comments."""
        env_path = self.project_root / ".env"
        updates = {
            "CUA_API_BASE_URL": cfg.base_url,
            "CUA_API_KEY": cfg.api_key,
            "CUA_MODEL": cfg.model,
            "CUA_TIMEOUT_SECONDS": str(int(cfg.timeout_seconds)),
            "CUA_MAX_CONTEXT_TOKENS": str(cfg.max_context_tokens),
            "CUA_MAX_OUTPUT_TOKENS": str(cfg.max_output_tokens),
        }
        try:
            existing_lines = (
                env_path.read_text(encoding="utf-8-sig").splitlines()
                if env_path.exists()
                else ["# Cloud PC Office Agent (MVP) LLM Configuration (auto-synced by NuwaWork UI)"]
            )
            seen: set[str] = set()
            out_lines: list[str] = []
            for ln in existing_lines:
                stripped = ln.strip()
                if stripped and not stripped.startswith("#") and "=" in stripped:
                    k = stripped.split("=", 1)[0].strip()
                    if k in updates:
                        out_lines.append(f"{k}={updates[k]}")
                        seen.add(k)
                        continue
                out_lines.append(ln)
            for k, v in updates.items():
                if k not in seen:
                    out_lines.append(f"{k}={v}")
            tmp = env_path.with_suffix(".env.tmp")
            tmp.write_text("\n".join(out_lines) + "\n", encoding="utf-8")
            os.replace(tmp, env_path)
            for k, v in updates.items():
                os.environ[k] = v
        except OSError:
            pass

    def get_active_config(self) -> ModelConfig:
        pid = self._data["active_provider"]
        prof = self._data["profiles"].get(pid) or next(iter(self._data["profiles"].values()))
        return ModelConfig(
            base_url=str(prof["base_url"]),
            api_key=str(prof.get("api_key") or ""),
            model=str(prof["model"]),
            timeout_seconds=float(prof.get("timeout_seconds") or 90.0),
            max_context_tokens=int(prof.get("max_context_tokens") or 128000),
            max_output_tokens=int(prof.get("max_output_tokens") or 8192),
        )

    def get_public_view(self) -> dict[str, Any]:
        """Return presets + all saved profiles with API keys masked (never leaks plaintext keys)."""
        masked_profiles: dict[str, dict[str, Any]] = {}
        for p in PROVIDER_PRESETS:
            prof = self._data["profiles"].get(p.id, {})
            key = str(prof.get("api_key") or "")
            masked_profiles[p.id] = {
                "base_url": prof.get("base_url") or p.base_url,
                "model": prof.get("model") or p.default_model,
                "api_key_set": bool(key),
                "api_key_masked": mask_api_key(key),
                "max_context_tokens": int(prof.get("max_context_tokens") or p.default_context_tokens),
                "max_output_tokens": int(prof.get("max_output_tokens") or p.default_output_tokens),
                "timeout_seconds": float(prof.get("timeout_seconds") or 90.0),
            }
        return {
            "active_provider": self._data["active_provider"],
            "presets": [p.to_dict() for p in PROVIDER_PRESETS],
            "profiles": masked_profiles,
        }

    def update_provider(
        self,
        *,
        provider_id: str,
        base_url: str,
        model: str,
        api_key: str | None = None,
        max_context_tokens: int = 128000,
        max_output_tokens: int = 8192,
        timeout_seconds: float = 90.0,
        set_active: bool = True,
    ) -> ModelConfig:
        if provider_id not in PRESET_BY_ID:
            raise ValueError(f"Unknown provider_id: {provider_id}")
        clean_url = str(base_url or "").strip()
        clean_model = str(model or "").strip()
        if any(c in clean_url or c in clean_model for c in ("\r", "\n")):
            raise ValueError("base_url 和 model 不能包含换行符。")
        if not clean_url.startswith(("http://", "https://")):
            raise ValueError("base_url 必须以 http:// 或 https:// 开头。")
        if api_key is not None and any(c in api_key for c in ("\r", "\n")):
            raise ValueError("api_key 不能包含换行符。")

        with self._lock:
            existing = self._data["profiles"].get(provider_id, {})
            final_key = existing.get("api_key", "")
            if api_key is not None:
                stripped_k = api_key.strip()
                is_masked = bool(stripped_k) and ("****" in stripped_k or set(stripped_k) == {"*"})
                if stripped_k and not is_masked:
                    final_key = stripped_k

            self._data["profiles"][provider_id] = {
                "base_url": clean_url,
                "api_key": final_key,
                "model": clean_model,
                "max_context_tokens": max(16384, int(max_context_tokens)),
                "max_output_tokens": max(1024, int(max_output_tokens)),
                "timeout_seconds": max(15.0, float(timeout_seconds)),
            }
            if set_active:
                self._data["active_provider"] = provider_id
            self._persist(self._data)
            active_cfg = self.get_active_config()
            if set_active:
                self._sync_dotenv(active_cfg)
            return active_cfg
