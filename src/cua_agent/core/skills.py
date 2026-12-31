"""Progressive SKILL.md engine with GitHub Skill Importer (Deep Agents & DeerFlow inspired).

Two-layer progressive disclosure:
- Layer 1 (Startup catalog): exposes ONLY lightweight metadata (`name`, `description`, `triggers`)
  into `task_facts["available_skills"]` (~30 tokens per skill) to avoid system-prompt bloat.
- Layer 2 (On-demand load): when a task matches a skill, the model calls `skill_load(name)` to
  retrieve the full domain SOP, checklists, and quality gates.

Supports:
- Layered roots: built-in `project_root/skills/` overridden by user `work_dir/skills/`
- Importing community `SKILL.md` files or skill collections directly from GitHub URLs
  (blob, raw, tree directory, or repo root) with strict GitHub host allowlist & system proxy support.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sys
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

_ALLOWED_GITHUB_HOSTS = {"github.com", "www.github.com", "raw.githubusercontent.com", "api.github.com"}
_USER_AGENT = "NuwaWork-SkillImporter/1.0"
_MAX_SKILL_BYTES = 200_000


@dataclass
class SkillEntry:
    name: str
    description: str
    body: str
    source: str  # "builtin" | "user" | "github"
    path: str
    triggers: list[str] = field(default_factory=list)
    tags: list[str] = field(default_factory=list)
    enabled: bool = True
    origin_url: str = ""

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
            "origin_url": self.origin_url,
            "body_preview": self.body[:400],
            "body": self.body,
        }


def _parse_frontmatter(raw: str) -> tuple[dict[str, Any], str]:
    """Parse minimal YAML frontmatter (--- ... ---) with zero extra dependencies."""
    text = raw.replace("\r\n", "\n").lstrip("\ufeff")
    m = re.match(r"^---\n([\s\S]*?)\n---\n?([\s\S]*)$", text)
    if not m:
        return {}, text.strip()
    fm_raw, body = m.group(1), m.group(2).strip()
    meta: dict[str, Any] = {}
    current_list_key: str | None = None
    for line in fm_raw.splitlines():
        raw_ln = line.rstrip()
        ln = raw_ln.strip()
        if not ln or ln.startswith("#"):
            continue
        # YAML block list item (e.g. "  - item")
        if current_list_key and re.match(r"^\s*-\s+(.+)$", raw_ln):
            val = re.match(r"^\s*-\s+(.+)$", raw_ln).group(1).strip().strip('"').strip("'")
            if val:
                meta.setdefault(current_list_key, []).append(val)
            continue
        if ":" not in ln:
            current_list_key = None
            continue
        k, v = ln.split(":", 1)
        k = k.strip()
        v = v.strip()
        if not v:
            meta[k] = []
            current_list_key = k
        elif v.startswith("[") and v.endswith("]"):
            items = [x.strip().strip('"').strip("'") for x in v[1:-1].split(",") if x.strip()]
            meta[k] = items
            current_list_key = None
        elif v.lower() in ("true", "false"):
            meta[k] = v.lower() == "true"
            current_list_key = None
        else:
            meta[k] = v.strip('"').strip("'")
            current_list_key = None
    return meta, body


def _format_skill_md(
    *,
    name: str,
    description: str,
    triggers: list[str],
    tags: list[str],
    body: str,
    origin_url: str = "",
) -> str:
    clean_desc = re.sub(r"[\r\n]+", " ", str(description or "")).strip().replace('"', "'")
    trig_str = "[" + ", ".join(f'"{re.sub(r"[\\r\\n,\"]+", " ", t).strip()}"' for t in triggers if str(t).strip()) + "]"
    tag_str = "[" + ", ".join(f'"{re.sub(r"[\\r\\n,\"]+", " ", t).strip()}"' for t in tags if str(t).strip()) + "]"
    lines = [
        "---",
        f"name: {name}",
        f'description: "{clean_desc}"',
        f"triggers: {trig_str}",
        f"tags: {tag_str}",
    ]
    if origin_url:
        lines.append(f"origin_url: {re.sub(r'[\\r\\n]+', '', origin_url).strip()}")
    lines.append("---")
    return "\n".join(lines) + f"\n\n{body.strip()}\n"


def _detect_system_proxy() -> str | None:
    """Detect HTTPS_PROXY env var or Windows Internet Settings system proxy (for GitHub access)."""
    for k in ("HTTPS_PROXY", "https_proxy", "HTTP_PROXY", "http_proxy"):
        v = os.environ.get(k, "").strip()
        if v:
            return v if "://" in v else f"http://{v}"
    if sys.platform == "win32":
        try:
            import winreg

            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Internet Settings",
            ) as key:
                enabled, _ = winreg.QueryValueEx(key, "ProxyEnable")
                if int(enabled) == 1:
                    server, _ = winreg.QueryValueEx(key, "ProxyServer")
                    s = str(server or "").strip()
                    if s:
                        if "=" in s:
                            # Format like "http=127.0.0.1:7890;https=127.0.0.1:7890"
                            parts = dict(p.split("=", 1) for p in s.split(";") if "=" in p)
                            s = parts.get("https") or parts.get("http") or ""
                        if s:
                            return s if "://" in s else f"http://{s}"
        except Exception:
            pass
    return None


def _github_get_bytes(url: str, *, timeout: float = 15.0) -> bytes:
    parsed = urllib.parse.urlparse(url.strip())
    host = (parsed.hostname or "").lower()
    if parsed.scheme != "https" or host not in _ALLOWED_GITHUB_HOSTS:
        raise ValueError(f"安全策略仅允许从 GitHub 官方域名导入技能，已拒绝：{url}")

    headers = {"User-Agent": _USER_AGENT}
    if host == "api.github.com":
        headers["Accept"] = "application/vnd.github+json"
    token = os.environ.get("GITHUB_TOKEN", "").strip()
    if token:
        headers["Authorization"] = f"Bearer {token}"

    proxy = _detect_system_proxy()
    handlers: list[Any] = [urllib.request.ProxyHandler({"http": proxy, "https": proxy})] if proxy else []
    opener = urllib.request.build_opener(*handlers)
    req = urllib.request.Request(url, headers=headers)
    with opener.open(req, timeout=timeout) as resp:
        return resp.read(_MAX_SKILL_BYTES)


def parse_github_url(url: str) -> dict[str, Any]:
    """Normalize a GitHub blob/raw/tree/repo URL into structured components."""
    raw = str(url or "").strip()
    if raw and "://" not in raw:
        raw = "https://" + raw
    parsed = urllib.parse.urlparse(raw)
    host = (parsed.hostname or "").lower()
    if parsed.scheme != "https" or host not in _ALLOWED_GITHUB_HOSTS:
        raise ValueError("请输入合法的 GitHub 链接（如 https://github.com/owner/repo/... 或 raw.githubusercontent.com/...）。")

    parts = [urllib.parse.unquote(p) for p in parsed.path.strip("/").split("/") if p]

    if host == "raw.githubusercontent.com":
        if len(parts) < 4:
            raise ValueError("GitHub Raw 链接格式不完整。")
        owner, repo, branch = parts[0], parts[1], parts[2]
        subpath = "/".join(parts[3:])
        return {"kind": "raw_file", "owner": owner, "repo": repo, "branch": branch, "path": subpath, "raw_url": raw}

    if len(parts) < 2:
        raise ValueError("GitHub 仓库链接格式不完整（至少需要 owner/repo）。")
    owner, repo = parts[0], parts[1].removesuffix(".git")

    if len(parts) >= 5 and parts[2] == "blob":
        branch = parts[3]
        subpath = "/".join(parts[4:])
        q_branch = urllib.parse.quote(branch, safe="")
        q_path = urllib.parse.quote(subpath, safe="/")
        raw_url = f"https://raw.githubusercontent.com/{owner}/{repo}/{q_branch}/{q_path}"
        return {"kind": "raw_file", "owner": owner, "repo": repo, "branch": branch, "path": subpath, "raw_url": raw_url}

    if len(parts) >= 4 and parts[2] == "tree":
        branch = parts[3]
        subpath = "/".join(parts[4:])
        return {"kind": "tree", "owner": owner, "repo": repo, "branch": branch, "path": subpath}

    return {"kind": "repo", "owner": owner, "repo": repo, "branch": "", "path": ""}


def _infer_skill_name(meta: dict[str, Any], path_hint: str, fallback: str) -> str:
    candidate = str(meta.get("name") or "").strip()
    if not candidate and path_hint:
        p = Path(path_hint)
        candidate = p.parent.name if p.name.lower() == "skill.md" and p.parent.name else p.stem
    candidate = candidate or fallback
    clean = re.sub(r"[^a-zA-Z0-9_-]", "-", candidate).strip("-").lower()
    return clean or "github-skill"


class SkillRegistry:
    """Discovers, layers, toggles, imports from GitHub, and persists progressive SKILL.md modules."""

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

    def _scan_dir(self, root: Path, default_source: str, disabled: set[str]) -> dict[str, SkillEntry]:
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
            origin_url = str(meta.get("origin_url") or "").strip()
            src = "github" if (default_source == "user" and origin_url) else default_source
            found[name] = SkillEntry(
                name=name,
                description=desc,
                body=body,
                source=src,
                path=str(skill_file.resolve()),
                triggers=triggers,
                tags=tags,
                enabled=(name not in disabled),
                origin_url=origin_url,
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
        origin_url: str = "",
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
            tags=list(tags or (["github"] if origin_url else ["custom"])),
            body=str(body or "").strip(),
            origin_url=origin_url,
        )
        skill_file.write_text(content, encoding="utf-8")
        self.set_enabled(clean_name, True)
        loaded = self.load_skill(clean_name)
        assert loaded is not None
        return loaded

    def delete_user_skill(self, name: str) -> bool:
        raw_name = str(name or "").strip()
        if not re.fullmatch(r"[a-zA-Z0-9_-]{1,80}", raw_name):
            return False
        target_dir = (self.user_dir / raw_name).resolve()
        user_root = self.user_dir.resolve()
        if target_dir.parent != user_root or not target_dir.exists() or not target_dir.is_dir():
            return False
        shutil.rmtree(target_dir)
        disabled = self._load_disabled_set()
        disabled.discard(raw_name)
        self._save_disabled_set(disabled)
        return True

    def _install_raw_skill_text(
        self,
        raw_text: str,
        *,
        origin_url: str,
        path_hint: str,
        fallback_name: str,
        custom_name: str | None = None,
    ) -> SkillEntry:
        meta, body = _parse_frontmatter(raw_text)
        if not body:
            raise ValueError("抓取到的 SKILL.md 正文为空。")
        name = (
            re.sub(r"[^a-zA-Z0-9_-]", "-", custom_name.strip()).strip("-").lower()
            if custom_name and custom_name.strip()
            else _infer_skill_name(meta, path_hint, fallback_name)
        )
        desc = str(meta.get("description") or "").strip()
        if not desc:
            first_h = re.search(r"^#+\s+(.+)$", body, re.MULTILINE)
            desc = (first_h.group(1).strip() if first_h else f"从 GitHub 导入的 {name} 技能")[:140]
        triggers = [str(x) for x in (meta.get("triggers") or [])] if isinstance(meta.get("triggers"), list) else []
        tags = [str(x) for x in (meta.get("tags") or [])] if isinstance(meta.get("tags"), list) else ["github"]
        if "github" not in tags:
            tags.append("github")
        return self.save_user_skill(
            name=name,
            description=desc,
            body=body,
            triggers=triggers,
            tags=tags,
            origin_url=origin_url,
        )

    def import_from_github(
        self,
        url: str,
        *,
        custom_name: str | None = None,
        import_all: bool = False,
        fetcher: Any = None,
    ) -> dict[str, Any]:
        """Import a single SKILL.md or discover/import skills from a GitHub folder or repository."""
        get_bytes = fetcher or _github_get_bytes
        info = parse_github_url(url)
        owner = info["owner"]
        repo = info["repo"]

        # Case 1: Direct file URL (raw or blob)
        if info["kind"] == "raw_file":
            raw_text = get_bytes(info["raw_url"]).decode("utf-8", errors="replace")
            entry = self._install_raw_skill_text(
                raw_text,
                origin_url=url.strip(),
                path_hint=info["path"],
                fallback_name=repo,
                custom_name=custom_name,
            )
            return {"mode": "imported", "imported": [entry.public_view()], "candidates": []}

        # Determine branch for tree / repo URLs
        branch = info.get("branch") or ""
        if not branch:
            try:
                repo_meta = json.loads(get_bytes(f"https://api.github.com/repos/{owner}/{repo}").decode("utf-8"))
                branch = str(repo_meta.get("default_branch") or "main")
            except Exception:
                branch = "main"

        subpath = info.get("path", "").strip("/")

        # Case 2: Try direct SKILL.md inside target directory first
        direct_candidates = [f"{subpath}/SKILL.md".strip("/"), f"{subpath}/skill.md".strip("/")]
        if not subpath:
            direct_candidates.extend(["SKILL.md", "skill.md"])
        q_branch = urllib.parse.quote(branch, safe="")
        for cand_path in dict.fromkeys(direct_candidates):
            q_cand = urllib.parse.quote(cand_path, safe="/")
            raw_url = f"https://raw.githubusercontent.com/{owner}/{repo}/{q_branch}/{q_cand}"
            try:
                raw_text = get_bytes(raw_url).decode("utf-8", errors="replace")
                if raw_text.strip():
                    blob_url = f"https://github.com/{owner}/{repo}/blob/{q_branch}/{q_cand}"
                    entry = self._install_raw_skill_text(
                        raw_text,
                        origin_url=blob_url,
                        path_hint=cand_path,
                        fallback_name=Path(subpath).name or repo,
                        custom_name=custom_name,
                    )
                    return {"mode": "imported", "imported": [entry.public_view()], "candidates": []}
            except urllib.error.HTTPError as exc:
                if exc.code != 404:
                    raise
            except ValueError:
                raise
            except Exception:
                continue

        # Case 3: Scan directory (or repo's `skills/` directory) via GitHub Contents API for multiple skills
        scan_paths = [subpath] if subpath else ["skills", ""]
        discovered: list[dict[str, str]] = []
        for sp in scan_paths:
            api_url = (
                f"https://api.github.com/repos/{owner}/{repo}/contents/{urllib.parse.quote(sp, safe='/')}?ref={q_branch}"
                if sp
                else f"https://api.github.com/repos/{owner}/{repo}/contents?ref={q_branch}"
            )
            try:
                items = json.loads(get_bytes(api_url).decode("utf-8"))
            except Exception:
                continue
            if not isinstance(items, list):
                continue
            for it in items:
                if not isinstance(it, dict):
                    continue
                if it.get("type") == "dir":
                    dname = str(it.get("name") or "")
                    if dname.startswith("."):
                        continue
                    dpath = str(it.get("path") or "").strip("/")
                    q_dpath = urllib.parse.quote(f"{dpath}/SKILL.md", safe="/")
                    discovered.append(
                        {
                            "name": dname,
                            "path": f"{dpath}/SKILL.md",
                            "url": f"https://github.com/{owner}/{repo}/blob/{q_branch}/{q_dpath}",
                            "raw_url": f"https://raw.githubusercontent.com/{owner}/{repo}/{q_branch}/{q_dpath}",
                        }
                    )
                elif it.get("type") == "file" and str(it.get("name") or "").lower().endswith(".md") and str(it.get("name") or "").lower() != "readme.md":
                    fpath = str(it.get("path") or "").strip("/")
                    q_fpath = urllib.parse.quote(fpath, safe="/")
                    discovered.append(
                        {
                            "name": Path(fpath).stem,
                            "path": fpath,
                            "url": f"https://github.com/{owner}/{repo}/blob/{q_branch}/{q_fpath}",
                            "raw_url": f"https://raw.githubusercontent.com/{owner}/{repo}/{q_branch}/{q_fpath}",
                        }
                    )
            if discovered:
                break

        if not discovered:
            raise ValueError(f"在 {url} 中未找到 SKILL.md 或技能子目录，请直接粘贴到具体 SKILL.md 文件或 skills/ 目录链接。")

        if not import_all:
            return {"mode": "catalog", "imported": [], "candidates": discovered[:30]}

        imported_entries: list[dict[str, Any]] = []
        for cand in discovered[:15]:
            try:
                raw_text = get_bytes(cand["raw_url"]).decode("utf-8", errors="replace")
                entry = self._install_raw_skill_text(
                    raw_text,
                    origin_url=cand["url"],
                    path_hint=cand["path"],
                    fallback_name=cand["name"],
                )
                imported_entries.append(entry.public_view())
            except Exception:
                continue
        if not imported_entries:
            raise ValueError("扫描到的目录中均未包含可读取的 SKILL.md 文件。")
        return {"mode": "imported", "imported": imported_entries, "candidates": discovered[:30]}
