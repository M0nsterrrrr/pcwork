"""Cross-task persistent Long-Term User Memory Store (inspired by ByteDance DeerFlow).

Stores reusable local environment anchors (e.g. Steam/CS2 cfg paths, frequent project roots),
user formatting preferences, and verified durable facts in `<work_dir>/memory/user_memory.json`.
Never stores secrets or API keys.
"""

from __future__ import annotations

import json
import os
import re
import threading
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

_VALID_CATEGORIES = ("environment", "preference", "fact")
_SECRET_PATTERNS = re.compile(r"(sk-[A-Za-z0-9_-]{12,}|api[_-]?key\s*[:=]\s*\S+|bearer\s+\S{16,})", re.IGNORECASE)


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


class UserMemoryStore:
    """Thread-safe local JSON store for cross-session durable user & environment memory."""

    def __init__(self, *, work_dir: Path, max_entries: int = 80) -> None:
        self.work_dir = work_dir
        self.memory_dir = work_dir / "memory"
        self.memory_dir.mkdir(parents=True, exist_ok=True)
        self.path = self.memory_dir / "user_memory.json"
        self.max_entries = max_entries
        self._lock = threading.Lock()

    def _read_items_unlocked(self) -> list[dict[str, Any]]:
        if not self.path.exists():
            return []
        try:
            data = json.loads(self.path.read_text(encoding="utf-8"))
            items = data.get("items") if isinstance(data, dict) else []
            return [x for x in items if isinstance(x, dict)]
        except Exception:
            return []

    def _write_items_unlocked(self, items: list[dict[str, Any]]) -> None:
        payload = {"schema_version": "1.0", "updated_at": _utc_now(), "items": items[-self.max_entries :]}
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, self.path)

    def list_items(self) -> list[dict[str, Any]]:
        with self._lock:
            return list(self._read_items_unlocked())

    def upsert(
        self,
        *,
        key: str,
        value: str,
        category: str = "fact",
        source: str = "agent",
    ) -> dict[str, Any]:
        clean_key = re.sub(r"\s+", "_", str(key or "").strip())[:80]
        clean_val = re.sub(r"\s+", " ", str(value or "").strip())[:260]
        if not clean_key or not clean_val:
            raise ValueError("记忆的 key 和 value 均不能为空。")
        if _SECRET_PATTERNS.search(clean_val) or _SECRET_PATTERNS.search(clean_key):
            raise ValueError("安全策略禁止在长期记忆中存储密钥或 API Token。")
        cat = category if category in _VALID_CATEGORIES else "fact"

        with self._lock:
            items = self._read_items_unlocked()
            now = _utc_now()
            for i, item in enumerate(items):
                if str(item.get("key", "")).lower() == clean_key.lower():
                    item["key"] = clean_key
                    item["value"] = clean_val
                    item["category"] = cat
                    item["source"] = source
                    item["updated_at"] = now
                    # Bump to recency tail so updated memories are never prematurely evicted
                    items.append(items.pop(i))
                    self._write_items_unlocked(items)
                    return dict(item)

            new_item = {
                "id": f"mem-{uuid.uuid4().hex[:8]}",
                "key": clean_key,
                "value": clean_val,
                "category": cat,
                "source": source,
                "updated_at": now,
            }
            items.append(new_item)
            self._write_items_unlocked(items)
            return dict(new_item)

    def delete(self, mem_id: str) -> bool:
        with self._lock:
            items = self._read_items_unlocked()
            kept = [x for x in items if x.get("id") != mem_id]
            if len(kept) == len(items):
                return False
            self._write_items_unlocked(kept)
            return True

    def clear(self) -> int:
        with self._lock:
            items = self._read_items_unlocked()
            cnt = len(items)
            self._write_items_unlocked([])
            return cnt

    def to_prompt_summary(self, *, max_items: int = 20) -> list[dict[str, str]]:
        items = self.list_items()[-max_items:]
        return [
            {
                "category": str(it.get("category") or "fact"),
                "key": str(it.get("key") or ""),
                "value": str(it.get("value") or ""),
            }
            for it in items
        ]

    def auto_record_environment_anchors(self, external_paths: set[str]) -> list[dict[str, Any]]:
        """Deterministic zero-token extraction of durable local directory anchors accessed during a task."""
        saved: list[dict[str, Any]] = []
        seen_dirs: set[str] = set()
        for raw_p in sorted(external_paths):
            try:
                p = Path(raw_p)
                parent = p if p.is_dir() else p.parent
                parent_str = str(parent)
                low = parent_str.lower()
                if low in seen_dirs:
                    continue
                # Skip volatile temp/cache directories
                if any(tok in low for tok in ("\\temp\\", "\\tmp\\", "\\appdata\\local\\temp", "pytest")):
                    continue
                seen_dirs.add(low)
                # Build a clean readable key from the last two path segments
                tail_parts = [seg for seg in parent.parts[-2:] if seg not in ("\\", "/")]
                slug = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff_-]+", "_", "_".join(tail_parts)).strip("_")[:48]
                if not slug:
                    continue
                item = self.upsert(
                    key=f"dir:{slug}",
                    value=f"已验证本机目录：{parent_str}（示例文件：{p.name}）",
                    category="environment",
                    source="auto_extract",
                )
                saved.append(item)
                if len(saved) >= 5:
                    break
            except Exception:
                continue
        return saved
