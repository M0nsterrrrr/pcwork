"""Progressive SKILL.md engine (inspired by LangChain Deep Agents & ByteDance DeerFlow).

Two-layer progressive disclosure:
- Layer 1 (Startup catalog): exposes ONLY lightweight metadata (`name`, `description`, `triggers`)
  into `task_facts["available_skills"]` (~30 tokens per skill) to avoid system-prompt bloat.
- Layer 2 (On-demand load): when a task matches a skill, the model calls `skill_load(name)` to
  retrieve the full domain SOP, checklists, and quality gates.

Supports layered roots: built-in `project_root/skills/` overridden by user `work_dir/skills/`,
plus enable/disable state persisted in `work_dir/skills/_state.json`.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any


@dataclass
class SkillEntry:
    name: str
    description: str
    body: str
    source: str  # "builtin" | "user"
    path: str
    triggers: list[str] = field(default_factory=list)
    tags: list[str] = field(default_factory=list)
    enabled: bool = True

    def catalog_summary(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "description": self.description,
            "triggers": self.triggers,
        }

    def public_view(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "description": self.description,
            "triggers": self.triggers,
            "tags": self.tags,
            "source": self.source,
            "enabled": self.enabled,
            "body_preview": self.body[:400],
            "body": self.body,
        }


def _parse_frontmatter(raw: str) -> tuple[dict[str, Any], str]:
    """Parse minimal YAML frontmatter (--- ... ---) with zero extra dependencies."""
    text = raw.replace("\r\n", "\n")
    m = re.match(r"^---\n([\s\S]*?)\n---\n?([\s\S]*)$", text)
    if not m:
        return {}, text.strip()
    fm_raw, body = m.group(1), m.group(2).strip()
    meta: dict[str, Any] = {}
    for line in fm_raw.splitlines():
        ln = line.strip()
        if not ln or ln.startswith("#") or ":" not in ln:
            continue
        k, v = ln.split(":", 1)
        k = k.strip()
        v = v.strip()
        if v.startswith("[") and v.endswith("]"):
            items = [x.strip().strip('"').strip("'") for x in v[1:-1].split(",") if x.strip()]
            meta[k] = items
        elif v.lower() in ("true", "false"):
            meta[k] = v.lower() == "true"
        else:
            meta[k] = v.strip('"').strip("'")
    return meta, body


def _format_skill_md(*, name: str, description: str, triggers: list[str], tags: list[str], body: str) -> str:
    trig_str = "[" + ", ".join(f'"{t}"' for t in triggers) + "]"
    tag_str = "[" + ", ".join(f'"{t}"' for t in tags) + "]"
    return (
        f"---\n"
        f"name: {name}\n"
        f"description: {description}\n"
        f"triggers: {trig_str}\n"
        f"tags: {tag_str}\n"
        f"---\n\n"
        f"{body.strip()}\n"
    )


class SkillRegistry:
    """Discovers, layers, toggles, and persists progressive SKILL.md modules."""

    def __init__(self, *, builtin_dir: Path, user_dir: Path) -> None:
        self.builtin_dir = builtin_dir
        self.user_dir = user_dir
        self.user_dir.mkdir(parents=True, exist_ok=True)
        self._state_path = self.user_dir / "_state.json"

    def _load_disabled_set(self) -> set[str]:
        if not self._state_path.exists():
            return set()
        try:
            data = json.loads(self._state_path.read_text(encoding="utf-8"))
            return set(data.get("disabled") or [])
        except Exception:
            return set()

    def _save_disabled_set(self, disabled: set[str]) -> None:
        self._state_path.write_text(
            json.dumps({"disabled": sorted(disabled)}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def _scan_dir(self, root: Path, source: str, disabled: set[str]) -> dict[str, SkillEntry]:
        found: dict[str, SkillEntry] = {}
        if not root.exists() or not root.is_dir():
            return found
        for child in sorted(root.iterdir(), key=lambda p: p.name.lower()):
            if not child.is_dir() or child.name.startswith("_"):
                continue
            skill_file = child / "SKILL.md"
            if not skill_file.exists():
                continue
            try:
                raw = skill_file.read_text(encoding="utf-8")
            except OSError:
                continue
            meta, body = _parse_frontmatter(raw)
            name = str(meta.get("name") or child.name).strip()
            desc = str(meta.get("description") or "").strip() or f"{name} 专家技能"
            triggers = [str(x) for x in (meta.get("triggers") or [])] if isinstance(meta.get("triggers"), list) else []
            tags = [str(x) for x in (meta.get("tags") or [])] if isinstance(meta.get("tags"), list) else []
            found[name] = SkillEntry(
                name=name,
                description=desc,
                body=body,
                source=source,
                path=str(skill_file.resolve()),
                triggers=triggers,
                tags=tags,
                enabled=(name not in disabled),
            )
        return found

    def list_skills(self, *, only_enabled: bool = False) -> list[SkillEntry]:
        disabled = self._load_disabled_set()
        merged = self._scan_dir(self.builtin_dir, "builtin", disabled)
        merged.update(self._scan_dir(self.user_dir, "user", disabled))
        entries = sorted(merged.values(), key=lambda e: e.name.lower())
        if only_enabled:
            entries = [e for e in entries if e.enabled]
        return entries

    def get_catalog(self) -> list[dict[str, Any]]:
        """Layer 1 progressive disclosure: minimal name + description + triggers only."""
        return [s.catalog_summary() for s in self.list_skills(only_enabled=True)]

    def load_skill(self, name: str) -> SkillEntry | None:
        """Layer 2 progressive disclosure: load full SKILL.md SOP body on demand."""
        key = str(name or "").strip().lower()
        for entry in self.list_skills(only_enabled=True):
            if entry.name.lower() == key:
                return entry
        return None

    def set_enabled(self, name: str, enabled: bool) -> bool:
        disabled = self._load_disabled_set()
        if enabled:
            disabled.discard(name)
        else:
            disabled.add(name)
        self._save_disabled_set(disabled)
        return True

    def save_user_skill(
        self,
        *,
        name: str,
        description: str,
        body: str,
        triggers: list[str] | None = None,
        tags: list[str] | None = None,
    ) -> SkillEntry:
        clean_name = re.sub(r"[^a-zA-Z0-9_-]", "-", str(name or "").strip()).strip("-").lower()
        if not clean_name:
            raise ValueError("技能名称必须包含字母或数字（如 my-report-skill）。")
        target_dir = self.user_dir / clean_name
        target_dir.mkdir(parents=True, exist_ok=True)
        skill_file = target_dir / "SKILL.md"
        content = _format_skill_md(
            name=clean_name,
            description=str(description or "").strip() or f"{clean_name} 自定义技能",
            triggers=list(triggers or []),
            tags=list(tags or ["custom"]),
            body=str(body or "").strip(),
        )
        skill_file.write_text(content, encoding="utf-8")
        # Ensure newly created skill is enabled
        self.set_enabled(clean_name, True)
        loaded = self.load_skill(clean_name)
        assert loaded is not None
        return loaded

    def delete_user_skill(self, name: str) -> bool:
        clean_name = Path(str(name or "")).name
        target_dir = self.user_dir / clean_name
        if not target_dir.exists() or not target_dir.is_dir():
            return False
        for f in target_dir.rglob("*"):
            if f.is_file():
                f.unlink(missing_ok=True)
        target_dir.rmdir()
        disabled = self._load_disabled_set()
        disabled.discard(clean_name)
        self._save_disabled_set(disabled)
        return True
