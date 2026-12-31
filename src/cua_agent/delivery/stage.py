"""Private staging builders for V3.0 deliverables (.xlsx, .zip, .md, manifest.json)."""

from __future__ import annotations

import hashlib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import openpyxl

from cua_agent.core.contracts import (
    ARCHIVE_FILENAME,
    CHECKLIST_FILENAME,
    CHECKLIST_SHEETS,
    MANIFEST_FILENAME,
    SHEET_DETAIL,
    SHEET_EXCEPTION,
    SHEET_MISSING,
    SUMMARY_FILENAME,
    DeliveryManifest,
    DocType,
    ManifestArchiveMember,
    ManifestCounts,
    ManifestFileEntry,
)
from cua_agent.tools.files import SnapshotManifest

_FORMULA_PREFIXES = ("=", "+", "-", "@")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _sanitize_excel_text(value: Any) -> str:
    s = "" if value is None else str(value)
    if s and (s[0] in ("\t", "\r", "\n") or s.lstrip(" \t\r\n").startswith(_FORMULA_PREFIXES)):
        return f"'{s}"
    return s


def stage_checklist_xlsx(
    stage_dir: Path,
    detail_rows: list[dict[str, Any]],
    missing_rows: list[dict[str, Any]],
    exception_rows: list[dict[str, Any]],
) -> Path:
    """Build 核对清单.xlsx with exact 3 sheets, explicit text types, and zero formula injection."""
    stage_dir.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    ws_detail = wb.active
    assert ws_detail is not None
    ws_detail.title = SHEET_DETAIL
    ws_detail.append(list(CHECKLIST_SHEETS[SHEET_DETAIL]))
    for row in detail_rows:
        vals = [
            _sanitize_excel_text(row.get("project_id", "")),
            _sanitize_excel_text(row.get("raw_region", "")),
            _sanitize_excel_text(row.get("normalized_region", "")),
            _sanitize_excel_text(row.get("raw_stage", "")),
            _sanitize_excel_text(row.get("scope_status", "")),
            _sanitize_excel_text(row.get("eligibility_status", "")),
            _sanitize_excel_text(row.get("contract_ref", "")),
            _sanitize_excel_text(row.get("acceptance_ref", "")),
            _sanitize_excel_text(row.get("rule_ref", "")),
        ]
        ws_detail.append(vals)
        cell = ws_detail.cell(row=ws_detail.max_row, column=1)
        cell.number_format = "@"

    ws_missing = wb.create_sheet(SHEET_MISSING)
    ws_missing.append(list(CHECKLIST_SHEETS[SHEET_MISSING]))
    for row in missing_rows:
        ws_missing.append(
            [
                _sanitize_excel_text(row.get("project_id", "")),
                _sanitize_excel_text(row.get("doc_type", "")),
                _sanitize_excel_text(row.get("reason", "")),
                _sanitize_excel_text(row.get("evidence", "")),
            ]
        )
        ws_missing.cell(row=ws_missing.max_row, column=1).number_format = "@"

    ws_exc = wb.create_sheet(SHEET_EXCEPTION)
    ws_exc.append(list(CHECKLIST_SHEETS[SHEET_EXCEPTION]))
    for row in exception_rows:
        ws_exc.append(
            [
                _sanitize_excel_text(row.get("object_ref", "")),
                _sanitize_excel_text(row.get("issue_type", "")),
                _sanitize_excel_text(row.get("impact", "")),
                _sanitize_excel_text(row.get("decision", "")),
                _sanitize_excel_text(row.get("decision_source", "")),
            ]
        )

    out_path = stage_dir / CHECKLIST_FILENAME
    wb.save(out_path)
    return out_path


def stage_archive_zip(
    stage_dir: Path,
    snapshot: SnapshotManifest,
    approved_members: list[dict[str, Any]],
) -> tuple[Path, list[ManifestArchiveMember]]:
    """Build 交付材料.zip from approved snapshot entries only (no drafts, no raw ledger, no duplicates)."""
    stage_dir.mkdir(parents=True, exist_ok=True)
    zip_path = stage_dir / ARCHIVE_FILENAME
    entry_map = snapshot.entry_map()
    seen_arcnames: set[str] = set()
    manifest_members: list[ManifestArchiveMember] = []

    with zipfile.ZipFile(zip_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for item in sorted(approved_members, key=lambda x: (x["project_id"], x["doc_type"], x["source_rel_path"])):
            src_rel = item["source_rel_path"]
            snap_entry = entry_map.get(src_rel)
            if snap_entry is None or snap_entry.status != "OK" or not snap_entry.snapshot_rel_path:
                raise ValueError(f"Approved member not available in snapshot: {src_rel}")
            src_file = snapshot.snapshot_dir / snap_entry.snapshot_rel_path
            ext = src_file.suffix
            doc_type = DocType(item["doc_type"])
            label = "合同" if doc_type == DocType.CONTRACT else "验收单"
            pid = str(item["project_id"]).strip()
            if not re.fullmatch(r"[A-Za-z0-9_\-\u4e00-\u9fff]{1,64}", pid) or ".." in pid:
                raise ValueError(f"Unsafe project_id for ZIP archive member: {pid!r}")
            arcname = f"{pid}/{label}{ext}"
            if arcname in seen_arcnames:
                stem_suffix = len(seen_arcnames) + 1
                arcname = f"{pid}/{label}_{stem_suffix}{ext}"
            seen_arcnames.add(arcname)
            zf.write(src_file, arcname=arcname)
            manifest_members.append(
                ManifestArchiveMember(
                    name=arcname,
                    project_id=item["project_id"],
                    doc_type=doc_type,
                    source_ref=src_rel,
                    digest=snap_entry.sha256 or sha256_file(src_file),
                )
            )

    return zip_path, manifest_members


def stage_summary_md(
    stage_dir: Path,
    *,
    task_id: str,
    revision: int,
    eligibility: list[DocType],
    include_types: list[DocType],
    eligible_ids: list[str],
    missing_rows: list[dict[str, Any]],
    exception_rows: list[dict[str, Any]],
    in_scope_count: int,
    archive_member_count: int,
    change_note: str | None = None,
    reused_steps: list[str] | None = None,
) -> Path:
    """Build factual, privacy-safe 交付说明.md aligned strictly with computed business results."""
    stage_dir.mkdir(parents=True, exist_ok=True)
    elig_label = "、".join("合同" if d == DocType.CONTRACT else "验收单" for d in eligibility)
    inc_label = "、".join("合同" if d == DocType.CONTRACT else "验收单" for d in include_types)
    eligible_str = "、".join(eligible_ids) if eligible_ids else "无"
    missing_str = (
        "；".join(f"{m['project_id']} 缺 {m['doc_type']}" for m in missing_rows)
        if missing_rows
        else "无"
    )

    lines = [
        f"# 交付说明（任务 {task_id} · 第 {revision} 版 / r{revision}）",
        "",
        f"- **处理范围**：共命中 {in_scope_count} 个范围内项目",
        f"- **齐套口径**：需具备 {elig_label}",
        f"- **交付包成员类型**：仅打包 {inc_label}（共 {archive_member_count} 份）",
        f"- **齐套项目（{len(eligible_ids)} 个）**：{eligible_str}",
        f"- **缺件记录（{len(missing_rows)} 项）**：{missing_str}",
        f"- **未决/例外（{len(exception_rows)} 项）**：{'无' if not exception_rows else str(len(exception_rows)) + ' 项待处理'}",
    ]
    if change_note:
        lines.append(f"- **本版变更**：{change_note}")
    if reused_steps:
        lines.append(f"- **增量复用步骤**：{', '.join(reused_steps)}")
    if revision > 1:
        lines.append(f"- **版本保护**：原始资料未改动，历史版本（r1–r{revision - 1}）已完整保留，未外发。")
    else:
        lines.append("- **版本保护**：原始资料未改动，未外发。")

    out_path = stage_dir / SUMMARY_FILENAME
    out_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out_path


def stage_manifest_json(
    stage_dir: Path,
    *,
    task_id: str,
    revision: int,
    snapshot_id: str,
    eligibility: list[DocType],
    include_types: list[DocType],
    counts: ManifestCounts,
    archive_members: list[ManifestArchiveMember],
) -> tuple[Path, DeliveryManifest, str]:
    """Compute SHA-256 of the 3 staged deliverables and write validated manifest.json."""
    file_entries: list[ManifestFileEntry] = []
    for fname in (CHECKLIST_FILENAME, SUMMARY_FILENAME, ARCHIVE_FILENAME):
        fpath = stage_dir / fname
        file_entries.append(
            ManifestFileEntry(
                name=fname,
                digest=sha256_file(fpath),
                size_bytes=fpath.stat().st_size,
            )
        )

    manifest = DeliveryManifest(
        schema_version="1.0",
        task_id=task_id,
        revision=revision,
        snapshot_ref=snapshot_id,
        digest_algorithm="SHA-256",
        eligibility=eligibility,
        include_types=include_types,
        counts=counts,
        files=file_entries,
        archive_members=archive_members,
    )
    out_path = stage_dir / MANIFEST_FILENAME
    out_path.write_text(
        json.dumps(manifest.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    manifest_digest = sha256_file(out_path)
    return out_path, manifest, manifest_digest
