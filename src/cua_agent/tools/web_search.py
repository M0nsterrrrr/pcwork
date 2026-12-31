"""Real-time web_search and web_fetch tools for NuwaWork.

Supports:
1. Bailian CLI (`bl search web`) / DashScope WebSearch MCP when available & authorized
2. Built-in zero-key Bing search (`cn.bing.com/search`) so web search works reliably
   with Token Plan keys and ALL 12 model providers out of the box.
3. Safe `web_fetch(url)` with SSRF protection (blocks localhost/private/metadata IPs),
   clean HTML-to-text extraction, and link discovery so the agent can navigate blogs/docs.
"""

from __future__ import annotations

import html as html_lib
import ipaddress
import json
import os
import re
import shutil
import socket
import subprocess
import urllib.error
import urllib.parse
import urllib.request
from typing import Any

_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
)


def _is_safe_public_url(url: str) -> tuple[bool, str]:
    """Reject non-http(s) schemes and SSRF attempts (loopback, private, CGNAT/Alibaba metadata, link-local, DNS failure)."""
    parsed = urllib.parse.urlparse(url.strip())
    if parsed.scheme not in ("http", "https"):
        return False, f"仅允许 http/https 协议，已拒绝：{parsed.scheme!r}"
    host = (parsed.hostname or "").strip().lower()
    if not host or host in ("localhost", "localhost.localdomain"):
        return False, "禁止抓取本机 loopback 地址。"
    try:
        infos = socket.getaddrinfo(host, None)
    except OSError:
        return False, f"域名解析失败或不可达：{host}"
    if not infos:
        return False, f"域名未解析到有效公网地址：{host}"
    for info in infos:
        ip_str = info[4][0]
        try:
            ip_obj = ipaddress.ip_address(ip_str)
            ip_obj = getattr(ip_obj, "ipv4_mapped", None) or ip_obj
        except ValueError:
            return False, f"无效 IP 地址：{ip_str}"
        if (
            not ip_obj.is_global
            or ip_obj.is_loopback
            or ip_obj.is_private
            or ip_obj.is_link_local
            or ip_obj.is_reserved
            or ip_obj.is_multicast
            or ip_obj.is_unspecified
        ):
            return False, f"禁止抓取内网/云元数据/非公网 IP 地址：{host} ({ip_str})"
    return True, ""


class _SafeRedirectHandler(urllib.request.HTTPRedirectHandler):
    """Re-validates every HTTP 3xx redirect target against SSRF rules (max 5 hops)."""

    max_redirections = 5

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        resolved = urllib.parse.urljoin(req.full_url, newurl)
        safe, err = _is_safe_public_url(resolved)
        if not safe:
            raise urllib.error.URLError(f"POLICY_DENIED: 重定向目标被 SSRF 防护拦截：{err}")
        return super().redirect_request(req, fp, code, msg, headers, resolved)


def _strip_html_to_text(raw_html: str) -> tuple[str, str, list[dict[str, str]]]:
    """Extract (page_title, clean_text, top_links) from HTML with zero external dependencies."""
    title_m = re.search(r"<title[^>]*>([\s\S]*?)</title>", raw_html, re.IGNORECASE)
    title = html_lib.unescape(re.sub(r"\s+", " ", title_m.group(1))).strip() if title_m else ""

    # Extract meaningful hyperlinks before stripping tags
    links: list[dict[str, str]] = []
    seen_hrefs: set[str] = set()
    for m in re.finditer(r'<a\s+[^>]*href=["\']([^"\']+)["\'][^>]*>([\s\S]*?)</a>', raw_html, re.IGNORECASE):
        href = html_lib.unescape(m.group(1)).strip()
        label = html_lib.unescape(re.sub(r"<[^>]+>", " ", m.group(2)))
        label = re.sub(r"\s+", " ", label).strip()
        if not href or href.startswith(("#", "javascript:", "mailto:")) or not label or len(label) < 2:
            continue
        if href in seen_hrefs:
            continue
        seen_hrefs.add(href)
        links.append({"text": label[:100], "url": href})
        if len(links) >= 40:
            break

    # Remove non-content blocks
    cleaned = re.sub(r"<!--[\s\S]*?-->", " ", raw_html)
    cleaned = re.sub(r"<(?:script|style|noscript|svg|iframe|header|footer|nav)[^>]*>[\s\S]*?</(?:script|style|noscript|svg|iframe|header|footer|nav)>", "\n", cleaned, flags=re.IGNORECASE)
    # Preserve line breaks for block tags
    cleaned = re.sub(r"</?(?:p|div|br|li|tr|h[1-6]|pre|code|blockquote|section|article)[^>]*>", "\n", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"<[^>]+>", " ", cleaned)
    cleaned = html_lib.unescape(cleaned)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in cleaned.splitlines()]
    lines = [ln for ln in lines if ln]
    text = "\n".join(lines)
    return title, text, links


def _try_bailian_cli_search(query: str, count: int) -> dict[str, Any] | None:
    """Use official Aliyun Bailian CLI (`bl search web`) if installed in PATH."""
    bl_bin = shutil.which("bl")
    if not bl_bin:
        return None
    try:
        proc = subprocess.run(
            [bl_bin, "search", "web", "--query", query],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=20,
        )
        if proc.returncode == 0 and proc.stdout.strip():
            return {
                "status": "OK",
                "backend": "bailian_cli",
                "query": query,
                "answer": proc.stdout.strip()[:12000],
                "results": [],
                "untrusted_data": True,
            }
    except Exception:
        pass
    return None


def _try_dashscope_mcp_search(query: str, count: int) -> dict[str, Any] | None:
    """Try DashScope WebSearch MCP if user has a standard DASHSCOPE_API_KEY (non sk-sp Token Plan)."""
    key = os.environ.get("DASHSCOPE_API_KEY", "").strip()
    if not key or key.startswith("sk-sp-"):
        return None
    url = "https://dashscope.aliyuncs.com/api/v1/mcps/WebSearch/mcp"
    payload = json.dumps(
        {
            "jsonrpc": "2.0",
            "id": 1,
            "method": "tools/call",
            "params": {"name": "bailian_web_search", "arguments": {"query": query, "count": count}},
        }
    ).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=payload,
        headers={
            "Authorization": f"Bearer {key}",
            "Content-Type": "application/json",
            "Accept": "application/json, text/event-stream",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=12) as resp:
            raw = resp.read(30000).decode("utf-8", "ignore")
            if not raw.strip() or '"error"' in raw[:400]:
                return None
            return {
                "status": "OK",
                "backend": "dashscope_websearch_mcp",
                "query": query,
                "raw": raw[:12000],
                "untrusted_data": True,
            }
    except Exception:
        return None


def _bing_web_search(query: str, count: int = 8) -> dict[str, Any]:
    """Zero-key real-time Bing web search returning structured titles, URLs, and snippets."""
    encoded = urllib.parse.quote(query)
    url = f"https://cn.bing.com/search?q={encoded}&count={min(max(count, 3), 15)}"
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": _USER_AGENT,
            "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        },
    )
    with urllib.request.urlopen(req, timeout=15) as resp:
        raw_html = resp.read(160000).decode("utf-8", "ignore")

    results: list[dict[str, Any]] = []
    # Parse <li class="b_algo"> blocks
    blocks = re.findall(r'<li[^>]*class="[^"]*b_algo[^"]*"[^>]*>([\s\S]*?)</li>', raw_html, re.IGNORECASE)
    for blk in blocks:
        link_m = re.search(r'<h2[^>]*>[\s\S]*?<a[^>]*href="(https?://[^"]+)"[^>]*>([\s\S]*?)</a>', blk, re.IGNORECASE)
        if not link_m:
            continue
        href = html_lib.unescape(link_m.group(1)).strip()
        title = html_lib.unescape(re.sub(r"<[^>]+>", "", link_m.group(2))).strip()
        snip_m = re.search(r'<p[^>]*>([\s\S]*?)</p>', blk, re.IGNORECASE)
        snippet = ""
        if snip_m:
            snippet = html_lib.unescape(re.sub(r"<[^>]+>", " ", snip_m.group(1)))
            snippet = re.sub(r"\s+", " ", snippet).strip()
        results.append(
            {
                "rank": len(results) + 1,
                "title": title,
                "url": href,
                "snippet": snippet[:320],
            }
        )
        if len(results) >= count:
            break

    # Fallback regex if Bing layout differs slightly
    if not results:
        for href, raw_t in re.findall(r'<h2[^>]*><a[^>]*href="(https?://[^"]+)"[^>]*>([\s\S]*?)</a></h2>', raw_html, re.IGNORECASE):
            title = html_lib.unescape(re.sub(r"<[^>]+>", "", raw_t)).strip()
            results.append({"rank": len(results) + 1, "title": title, "url": html_lib.unescape(href), "snippet": ""})
            if len(results) >= count:
                break

    return {
        "status": "OK",
        "backend": "bing_realtime",
        "query": query,
        "result_count": len(results),
        "results": results,
        "untrusted_data": True,
    }


def web_search(query: str, *, count: int = 8) -> dict[str, Any]:
    """Run real-time internet search (Bailian MCP/CLI if configured, else built-in Bing search)."""
    q = str(query or "").strip()
    if not q:
        return {"status": "ERROR", "message": "搜索关键词不能为空。"}

    res = _try_dashscope_mcp_search(q, count)
    if res is not None:
        return res

    res = _try_bailian_cli_search(q, count)
    if res is not None:
        return res

    try:
        return _bing_web_search(q, count=count)
    except Exception as exc:
        return {"status": "ERROR", "message": f"联网搜索失败：{exc}"}


def web_fetch(url: str, *, max_chars: int = 25000) -> dict[str, Any]:
    """Fetch a public web page and return clean extracted text + discovered links."""
    raw_url = str(url or "").strip()
    if raw_url and "://" not in raw_url and not re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*:", raw_url):
        raw_url = "https://" + raw_url

    safe, err = _is_safe_public_url(raw_url)
    if not safe:
        return {"status": "ERROR", "code": "POLICY_DENIED", "message": err}

    req = urllib.request.Request(
        raw_url,
        headers={
            "User-Agent": _USER_AGENT,
            "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        },
    )
    opener = urllib.request.build_opener(_SafeRedirectHandler())
    try:
        with opener.open(req, timeout=15) as resp:
            final_url = resp.geturl()
            safe_final, err_final = _is_safe_public_url(final_url)
            if not safe_final:
                return {"status": "ERROR", "code": "POLICY_DENIED", "message": err_final}
            ctype = resp.headers.get("Content-Type", "")
            raw_bytes = resp.read(350000)
    except urllib.error.HTTPError as exc:
        return {"status": "ERROR", "message": f"HTTP {exc.code} 访问失败：{raw_url}"}
    except Exception as exc:
        msg = str(exc)
        if "POLICY_DENIED" in msg:
            return {"status": "ERROR", "code": "POLICY_DENIED", "message": msg}
        return {"status": "ERROR", "message": f"抓取网页失败：{msg}"}

    decoded = None
    for enc in ("utf-8", "gb18030", "latin-1"):
        try:
            decoded = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    decoded = decoded or ""

    if "html" in ctype.lower() or "<html" in decoded[:1000].lower():
        title, text, links = _strip_html_to_text(decoded)
        # Resolve relative links against final_url
        resolved_links = [
            {"text": lk["text"], "url": urllib.parse.urljoin(final_url, lk["url"])}
            for lk in links
        ]
    else:
        title = final_url
        text = decoded
        resolved_links = []

    truncated = len(text) > max_chars
    return {
        "status": "OK",
        "url": final_url,
        "title": title,
        "text": text[:max_chars],
        "truncated": truncated,
        "links": resolved_links[:30],
        "untrusted_data": True,
    }
