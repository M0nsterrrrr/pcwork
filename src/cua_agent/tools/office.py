"""Office (.xlsx / .docx), PDF, CSV/TXT parsers and batch document matcher (Day 3).

Implements V3.0 Section 8.2:
- Preserves original Excel 1-based row numbers and string formatting (leading zeros intact).
- Detects merged-title / export-note preamble rows to locate real header rows.
- Flags Excel formula cells instead of blindly trusting stale cached values.
- Extracts BOTH paragraphs and tables from .docx with location references.
- Detects scanned / non-text-extractable PDFs as UNSUPPORTED_FORMAT (never misclassified as missing!).
- Batch docs.match resolves versions via authoritative rules / explicit draft exclusion and raises
  AMBIGUOUS_VERSION when multiple formal candidates conflict (never picking by '最终' filename or mtime).
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import docx
import openpyxl
from pypdf import PdfReader

from cua_agent.core.contracts import DocType, ErrorCode
from cua_agent.tools.files import SnapshotManifest

_PROJECT_ID_RE = re.compile(r"(?<![A-Za-z0-9])([A-Z]{1,4}\d{2,6})(?![A-Za-z0-9])")
_VERSION_TAG_RE = re.compile(r"(?<![A-Za-z0-9])([A-Z]{2,6}-\d{4}-[A-Z0-9]+-V\d+)(?![A-Za-z0-9])", re.IGNORECASE)
_DRAFT_KEYWORDS = ("草稿", "内部评审稿", "非正式", "未签署", "DRAFT", "作废")
_CONTRACT_KEYWORDS = ("合同", "技术服务合同", "采购与交付合同", "协议")
_ACCEPTANCE_KEYWORDS = ("验收单", "终验单", "终验确认单", "验收确认单", "验收报告")
_INITIAL_ACCEPTANCE_KEYWORDS = ("初验单", "初验通过", "阶段初验")
_AMOUNT_RE = re.compile(r"([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*(万元|万|元)?")

_HEADER_HINTS = (
    "编号",
    "编码",
    "项目",
    "名称",
    "地区",
    "战区",
    "区域",
    "状态",
    "阶段",
    "金额",
    "数量",
    "单价",
    "日期",
    "负责人",
    "经理",
    "型号",
    "物料",
)


def normalize_amount_yuan(raw_value: Any) -> Decimal | None:
    """Deterministically convert Chinese mixed-unit amounts ('1.2万元', '8500元') to Decimal yuan."""
    if raw_value is None:
        return None
    text = str(raw_value).strip()
    if not text:
        return None
    # Reject multi-currency strings that are not RMB/yuan
    if any(sym in text.upper() for sym in ("USD", "$", "EUR", "€", "GBP", "£", "美元", "欧元")):
        return None
    cleaned = text.replace("人民币", "").replace("RMB", "").replace("￥", "").replace("¥", "").strip()
    m = _AMOUNT_RE.search(cleaned)
    if not m:
        return None
    num_str = m.group(1).replace(",", "")
    unit = m.group(2) or "元"
    try:
        val = Decimal(num_str)
    except InvalidOperation:
        return None
    if unit in ("万元", "万"):
        val *= Decimal("10000")
    return val.quantize(Decimal("0.01"))


def _resolve_snapshot_file(snapshot: SnapshotManifest, rel_path: str) -> Path:
    entry = snapshot.entry_map().get(rel_path)
    if entry is None:
        raise FileNotFoundError(f"File not present in snapshot {snapshot.snapshot_id}: {rel_path}")
    if entry.status != "OK" or not entry.snapshot_rel_path:
        raise PermissionError(
            f"File {rel_path} is unavailable in snapshot (status={entry.status}): {entry.error_message}"
        )
    return snapshot.snapshot_dir / entry.snapshot_rel_path


def _score_header_row(values: list[Any], merged_span_count: int) -> int:
    non_empty = [str(v).strip() for v in values if v is not None and str(v).strip() != ""]
    if len(non_empty) < 2:
        return -10
    score = len(non_empty) * 2
    if merged_span_count > 0:
        score -= 6
    # Penalize long prose/export-note sentences
    if any(len(s) > 25 or "导出" in s or "说明：" in s for s in non_empty):
        score -= 8
    hint_hits = sum(1 for s in non_empty if any(h in s for h in _HEADER_HINTS))
    score += hint_hits * 5
    return score


def _cell_to_clean_str(cell: Any) -> str:
    """Convert cell value to string preserving leading zeros and avoiding float '.0' noise."""
    val = cell.value
    if val is None:
        return ""
    if isinstance(val, str):
        return val.strip()
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def inspect_workbook(
    snapshot: SnapshotManifest,
    rel_path: str,
    *,
    sheet_name: str | None = None,
    header_row: int | None = None,
    preview_rows: int = 5,
    max_scan_rows: int = 10,
) -> dict[str, Any]:
    """Inspect a .xlsx workbook in snapshot, auto-detecting dirty header rows and preserving orig row numbers."""
    path = _resolve_snapshot_file(snapshot, rel_path)
    wb_formulas = openpyxl.load_workbook(path, data_only=False)
    wb_values = openpyxl.load_workbook(path, data_only=True)

    target_sheet = sheet_name or wb_formulas.sheetnames[0]
    if target_sheet not in wb_formulas.sheetnames:
        raise ValueError(f"Sheet {target_sheet!r} not found in {rel_path}; available={wb_formulas.sheetnames}")

    ws_f = wb_formulas[target_sheet]
    ws_v = wb_values[target_sheet]

    # Track rows covered by wide horizontal merges (e.g. merged title rows)
    merged_rows: dict[int, int] = {}
    for rng in ws_f.merged_cells.ranges:
        if rng.max_col - rng.min_col >= 2:
            for r in range(rng.min_row, rng.max_row + 1):
                merged_rows[r] = merged_rows.get(r, 0) + 1

    max_col = ws_f.max_column
    candidate_rows: list[dict[str, Any]] = []
    best_row = 1
    best_score = -999

    scan_limit = min(ws_f.max_row, max_scan_rows)
    for r in range(1, scan_limit + 1):
        vals = [ws_f.cell(row=r, column=c).value for c in range(1, max_col + 1)]
        sc = _score_header_row(vals, merged_rows.get(r, 0))
        candidate_rows.append(
            {
                "row": r,
                "score": sc,
                "values": ["" if v is None else str(v).strip() for v in vals],
            }
        )
        if sc > best_score:
            best_score = sc
            best_row = r

    detected_header_row = header_row if header_row is not None else best_row

    # Build clean column list from detected header row
    raw_headers = [
        _cell_to_clean_str(ws_f.cell(row=detected_header_row, column=c))
        for c in range(1, max_col + 1)
    ]
    # Trim trailing empty columns
    while raw_headers and raw_headers[-1] == "":
        raw_headers.pop()
    headers = [h if h else f"col_{idx + 1}" for idx, h in enumerate(raw_headers)]

    records: list[dict[str, Any]] = []
    formula_warnings: list[dict[str, Any]] = []

    for r in range(detected_header_row + 1, ws_f.max_row + 1):
        row_obj: dict[str, Any] = {"_orig_row": r}
        all_empty = True
        for c_idx, col_name in enumerate(headers, start=1):
            cf = ws_f.cell(row=r, column=c_idx)
            cv = ws_v.cell(row=r, column=c_idx)
            is_formula = cf.data_type == "f" or (
                isinstance(cf.value, str) and cf.value.startswith("=")
            )
            if is_formula:
                formula_warnings.append(
                    {
                        "row": r,
                        "column": col_name,
                        "formula": str(cf.value),
                        "cached_value": cv.value,
                    }
                )
                val_str = _cell_to_clean_str(cv)
            else:
                val_str = _cell_to_clean_str(cf)
            if val_str != "":
                all_empty = False
            row_obj[col_name] = val_str
        if not all_empty:
            records.append(row_obj)

    preamble = [
        {"row": cr["row"], "text": " ".join(v for v in cr["values"] if v)}
        for cr in candidate_rows
        if cr["row"] < detected_header_row and any(cr["values"])
    ]

    return {
        "rel_path": rel_path,
        "sheet_names": wb_formulas.sheetnames,
        "active_sheet": target_sheet,
        "header_row": detected_header_row,
        "preamble": preamble,
        "columns": headers,
        "row_count": len(records),
        "preview": records[:preview_rows],
        "records": records,
        "formula_warnings": formula_warnings,
        "untrusted_data": True,
    }


def read_csv_table(
    snapshot: SnapshotManifest,
    rel_path: str,
    *,
    preview_rows: int = 5,
) -> dict[str, Any]:
    """Read a CSV file with BOM / UTF-8 / GB18030 detection, preserving text & orig row numbers."""
    path = _resolve_snapshot_file(snapshot, rel_path)
    raw = path.read_bytes()
    encoding_used = None
    text = None
    for enc in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            text = raw.decode(enc)
            encoding_used = enc
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        return {
            "rel_path": rel_path,
            "status": ErrorCode.UNSUPPORTED_FORMAT.value,
            "error": "Unable to decode CSV encoding cleanly.",
            "untrusted_data": True,
        }

    reader = csv.reader(io.StringIO(text))
    all_rows = list(reader)
    if not all_rows:
        return {
            "rel_path": rel_path,
            "status": "OK",
            "encoding": encoding_used,
            "columns": [],
            "row_count": 0,
            "preview": [],
            "records": [],
            "untrusted_data": True,
        }

    headers = [h.strip() or f"col_{i+1}" for i, h in enumerate(all_rows[0])]
    records: list[dict[str, Any]] = []
    for idx, row in enumerate(all_rows[1:], start=2):
        if not any(cell.strip() for cell in row):
            continue
        rec: dict[str, Any] = {"_orig_row": idx}
        for c_idx, col_name in enumerate(headers):
            rec[col_name] = row[c_idx].strip() if c_idx < len(row) else ""
        records.append(rec)

    return {
        "rel_path": rel_path,
        "status": "OK",
        "encoding": encoding_used,
        "columns": headers,
        "row_count": len(records),
        "preview": records[:preview_rows],
        "records": records,
        "untrusted_data": True,
    }


def read_document(
    snapshot: SnapshotManifest,
    rel_path: str,
    *,
    max_chars: int = 12000,
) -> dict[str, Any]:
    """Read .docx, .pdf, .txt, or .md from snapshot with structured location references.

    Scanned / image-only PDFs with no extractable text are explicitly flagged as
    status='UNSUPPORTED_FORMAT' and needs_manual_review=True (never treated as missing!).
    """
    path = _resolve_snapshot_file(snapshot, rel_path)
    suffix = path.suffix.lower()
    entry = snapshot.entry_map()[rel_path]

    if suffix == ".docx":
        try:
            d = docx.Document(str(path))
        except Exception as exc:
            return {
                "rel_path": rel_path,
                "sha256": entry.sha256,
                "status": ErrorCode.UNSUPPORTED_FORMAT.value,
                "needs_manual_review": True,
                "error": f"Failed to parse .docx: {exc}",
                "untrusted_data": True,
            }
        paragraphs = [
            {"ref": f"para:{idx + 1}", "text": p.text.strip()}
            for idx, p in enumerate(d.paragraphs)
            if p.text.strip()
        ]
        tables: list[dict[str, Any]] = []
        for t_idx, tbl in enumerate(d.tables):
            rows_data = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
            tables.append({"ref": f"table:{t_idx + 1}", "rows": rows_data})

        combined_lines = [p["text"] for p in paragraphs]
        for t in tables:
            for row in t["rows"]:
                combined_lines.append(" | ".join(row))
        full_text = "\n".join(combined_lines)
        truncated = len(full_text) > max_chars
        return {
            "rel_path": rel_path,
            "sha256": entry.sha256,
            "file_type": "docx",
            "status": "OK",
            "needs_manual_review": False,
            "paragraphs": paragraphs,
            "tables": tables,
            "text": full_text[:max_chars],
            "truncated": truncated,
            "untrusted_data": True,
        }

    if suffix == ".pdf":
        try:
            reader = PdfReader(str(path))
            pages: list[dict[str, Any]] = []
            for idx, page in enumerate(reader.pages):
                txt = (page.extract_text() or "").strip()
                pages.append({"ref": f"page:{idx + 1}", "text": txt})
        except Exception as exc:
            return {
                "rel_path": rel_path,
                "sha256": entry.sha256,
                "file_type": "pdf",
                "status": ErrorCode.UNSUPPORTED_FORMAT.value,
                "needs_manual_review": True,
                "error": f"Failed to parse .pdf: {exc}",
                "untrusted_data": True,
            }

        full_text = "\n".join(p["text"] for p in pages if p["text"])
        if len(full_text.strip()) < 4:
            # Scanned / image-only PDF: explicitly mark UNSUPPORTED_FORMAT (V3.0 Section 8.2 / C11)
            return {
                "rel_path": rel_path,
                "sha256": entry.sha256,
                "file_type": "pdf",
                "status": ErrorCode.UNSUPPORTED_FORMAT.value,
                "needs_manual_review": True,
                "page_count": len(pages),
                "pages": pages,
                "text": "",
                "error": "PDF 无可提取正文（疑似扫描件），首期不做 OCR，需人工核验替代材料。",
                "untrusted_data": True,
            }

        truncated = len(full_text) > max_chars
        return {
            "rel_path": rel_path,
            "sha256": entry.sha256,
            "file_type": "pdf",
            "status": "OK",
            "needs_manual_review": False,
            "page_count": len(pages),
            "pages": pages,
            "text": full_text[:max_chars],
            "truncated": truncated,
            "untrusted_data": True,
        }

    _TEXT_EXTENSIONS = {
        ".txt", ".md", ".csv", ".json", ".cfg", ".vcfg", ".ini", ".conf",
        ".yaml", ".yml", ".toml", ".xml", ".log", ".vdf", ".acf", ".url",
        ".py", ".js", ".ts", ".jsx", ".tsx", ".html", ".css", ".sh", ".bat",
        ".ps1", ".sql", ".env", ".gitignore", ".properties", ".rst",
    }

    def _looks_like_plain_text(data: bytes) -> bool:
        sample = data[:4096]
        if b"\x00" in sample:
            return False
        return True

    if suffix in _TEXT_EXTENSIONS or ".bak" in path.name.lower() or suffix == "":
        raw = path.read_bytes()
        if not _looks_like_plain_text(raw):
            return {
                "rel_path": rel_path,
                "sha256": entry.sha256,
                "file_type": suffix.lstrip(".") or "binary",
                "status": ErrorCode.UNSUPPORTED_FORMAT.value,
                "needs_manual_review": True,
                "error": f"Binary file cannot be read as text: {path.name}",
                "untrusted_data": True,
            }
        decoded = None
        for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16"):
            try:
                decoded = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if decoded is None:
            return {
                "rel_path": rel_path,
                "sha256": entry.sha256,
                "status": ErrorCode.UNSUPPORTED_FORMAT.value,
                "needs_manual_review": True,
                "error": "Unable to decode text file encoding.",
                "untrusted_data": True,
            }
        truncated = len(decoded) > max_chars
        return {
            "rel_path": rel_path,
            "sha256": entry.sha256,
            "file_type": suffix.lstrip(".") or "text",
            "status": "OK",
            "needs_manual_review": False,
            "text": decoded[:max_chars],
            "truncated": truncated,
            "untrusted_data": True,
        }

    return {
        "rel_path": rel_path,
        "sha256": entry.sha256,
        "file_type": suffix.lstrip("."),
        "status": ErrorCode.UNSUPPORTED_FORMAT.value,
        "needs_manual_review": True,
        "error": f"Unsupported document format: {suffix}",
        "untrusted_data": True,
    }


def _classify_doc_type(rel_path: str, text: str) -> str:
    """Classify a document into 'contract', 'acceptance', 'initial_acceptance', 'rules', or 'other'."""
    head = text[:500]
    lower_path = rel_path.lower()
    if "规则" in rel_path or "口径规则" in head:
        return "rules"
    if any(k in head for k in _INITIAL_ACCEPTANCE_KEYWORDS) or "初验" in rel_path:
        return "initial_acceptance"
    if any(k in head for k in _ACCEPTANCE_KEYWORDS):
        return "acceptance"
    if any(k in head for k in _CONTRACT_KEYWORDS):
        return "contract"
    if "验收" in lower_path:
        return "acceptance"
    if "合同" in lower_path:
        return "contract"
    return "other"


def _extract_project_ids(text: str, target_ids: set[str] | None = None) -> list[str]:
    found = list(dict.fromkeys(_PROJECT_ID_RE.findall(text)))
    if target_ids is not None:
        matched = [pid for pid in found if pid in target_ids]
        return matched
    return found


def _is_draft_document(text: str) -> bool:
    return any(k in text for k in _DRAFT_KEYWORDS)


def _extract_version_tags(text: str) -> list[str]:
    return list(dict.fromkeys(m.upper() for m in _VERSION_TAG_RE.findall(text)))


@dataclass(frozen=True)
class MatchedCandidate:
    rel_path: str
    sha256: str
    project_id: str
    doc_type: str
    is_draft: bool
    version_tags: list[str]
    evidence_snippet: str
    status: str = "OK"

    def to_dict(self) -> dict[str, Any]:
        return {
            "rel_path": self.rel_path,
            "sha256": self.sha256,
            "project_id": self.project_id,
            "doc_type": self.doc_type,
            "is_draft": self.is_draft,
            "version_tags": self.version_tags,
            "evidence_snippet": self.evidence_snippet,
            "status": self.status,
        }


def match_documents(
    snapshot: SnapshotManifest,
    project_ids: list[str],
    doc_types: list[str] | None = None,
    *,
    exclude_rels: set[str] | None = None,
    official_version_map: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Batch-match scattered .docx/.pdf documents in snapshot to project_ids & doc_types.

    Guarantees V3.0 invariants:
    - Uses document BODY/TABLE content for project_id & draft detection (never trusts '最终' filename or mtime!).
    - Records directory_manifest_digest so 'missing' results have an explicit dependency.
    - Separates MISSING vs AMBIGUOUS_VERSION vs UNRESOLVED (scanned/locked/unreadable PDFs).
    """
    target_id_set = set(project_ids)
    requested_types = doc_types or [DocType.CONTRACT.value, DocType.ACCEPTANCE.value]
    excluded = exclude_rels or set()
    version_map = {k: v.upper() for k, v in (official_version_map or {}).items()}

    # Map: (project_id, doc_type) -> list of MatchedCandidate
    candidates_by_key: dict[tuple[str, str], list[MatchedCandidate]] = {
        (pid, dt): [] for pid in project_ids for dt in requested_types
    }
    unresolved_files: list[dict[str, Any]] = []
    unclassified_files: list[dict[str, Any]] = []

    for entry in snapshot.entries:
        rel = entry.rel_path
        if rel in excluded:
            continue
        suffix = Path(rel).suffix.lower()
        if suffix not in (".docx", ".pdf"):
            continue
        if entry.status != "OK":
            # Busy / access denied / changed -> UNRESOLVED, never silently missing!
            unresolved_files.append(
                {
                    "rel_path": rel,
                    "reason": entry.status,
                    "message": entry.error_message,
                    "filename_project_ids": _extract_project_ids(rel, target_id_set),
                    "filename_doc_type": _classify_doc_type(rel, ""),
                }
            )
            continue

        parsed = read_document(snapshot, rel)
        if parsed["status"] != "OK":
            # Scanned PDF or corrupt docx -> UNRESOLVED, never silently missing!
            unresolved_files.append(
                {
                    "rel_path": rel,
                    "sha256": entry.sha256,
                    "reason": parsed["status"],
                    "message": parsed.get("error", "Unreadable document"),
                    "filename_project_ids": _extract_project_ids(rel, target_id_set),
                    "filename_doc_type": _classify_doc_type(rel, ""),
                }
            )
            continue

        text = parsed.get("text", "")
        dtype = _classify_doc_type(rel, text)
        if dtype == "rules":
            continue

        body_pids = _extract_project_ids(text, target_id_set)
        if not body_pids:
            # Check if it belongs to some OTHER project outside target_id_set
            any_pids = _extract_project_ids(text, None)
            if not any_pids:
                unclassified_files.append({"rel_path": rel, "doc_type": dtype})
            continue

        if dtype not in requested_types:
            continue

        is_draft = _is_draft_document(text)
        version_tags = _extract_version_tags(text)
        snippet = " / ".join(line.strip() for line in text.splitlines()[:4] if line.strip())[:180]

        for pid in body_pids:
            candidates_by_key[(pid, dtype)].append(
                MatchedCandidate(
                    rel_path=rel,
                    sha256=entry.sha256 or "",
                    project_id=pid,
                    doc_type=dtype,
                    is_draft=is_draft,
                    version_tags=version_tags,
                    evidence_snippet=snippet,
                )
            )

    # Resolve each (project_id, doc_type)
    resolved: dict[str, dict[str, Any]] = {pid: {} for pid in project_ids}
    conflicts: list[dict[str, Any]] = []
    missing: list[dict[str, Any]] = []
    unresolved_slots: list[dict[str, Any]] = []

    # Check if an unresolved file (e.g. scanned PDF) has filename clues pointing to a target slot
    unresolved_by_slot: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for uf in unresolved_files:
        f_dtype = uf.get("filename_doc_type", "other")
        for f_pid in uf.get("filename_project_ids", []):
            if (f_pid, f_dtype) in candidates_by_key:
                unresolved_by_slot.setdefault((f_pid, f_dtype), []).append(uf)

    for pid in project_ids:
        for dtype in requested_types:
            cands = candidates_by_key[(pid, dtype)]
            formal = [c for c in cands if not c.is_draft]
            drafts = [c for c in cands if c.is_draft]

            if len(formal) == 1:
                chosen = formal[0]
                resolved[pid][dtype] = {
                    "status": "MATCHED",
                    "selected": chosen.to_dict(),
                    "excluded_drafts": [d.rel_path for d in drafts],
                    "resolution_reason": (
                        "SINGLE_FORMAL_CANDIDATE_AFTER_DRAFT_EXCLUSION"
                        if drafts
                        else "SINGLE_FORMAL_CANDIDATE"
                    ),
                }
            elif len(formal) > 1:
                # Try authoritative version list ONLY (never filename '最终' or mtime!)
                official_ver = version_map.get(pid) if dtype == DocType.CONTRACT.value else None
                matched_official = (
                    [c for c in formal if official_ver in c.version_tags]
                    if official_ver
                    else []
                )
                if len(matched_official) == 1:
                    chosen = matched_official[0]
                    resolved[pid][dtype] = {
                        "status": "MATCHED",
                        "selected": chosen.to_dict(),
                        "excluded_drafts": [d.rel_path for d in drafts],
                        "resolution_reason": f"AUTHORITATIVE_VERSION_MATCH:{official_ver}",
                    }
                else:
                    conflict_entry = {
                        "project_id": pid,
                        "doc_type": dtype,
                        "reason": ErrorCode.AMBIGUOUS_VERSION.value,
                        "candidates": [c.to_dict() for c in formal],
                    }
                    conflicts.append(conflict_entry)
                    resolved[pid][dtype] = {
                        "status": ErrorCode.AMBIGUOUS_VERSION.value,
                        "candidates": [c.to_dict() for c in formal],
                    }
            else:
                # Zero formal candidates found: check if an unreadable/scanned/busy file exists for this slot!
                slot_unresolved = unresolved_by_slot.get((pid, dtype), [])
                if slot_unresolved:
                    slot_info = {
                        "project_id": pid,
                        "doc_type": dtype,
                        "reason": slot_unresolved[0]["reason"],
                        "files": slot_unresolved,
                    }
                    unresolved_slots.append(slot_info)
                    resolved[pid][dtype] = {
                        "status": "UNRESOLVED",
                        "reason": slot_unresolved[0]["reason"],
                        "files": slot_unresolved,
                    }
                elif not snapshot.complete:
                    # Snapshot itself had unreadable/busy files whose body could not be inspected
                    slot_info = {
                        "project_id": pid,
                        "doc_type": dtype,
                        "reason": "SNAPSHOT_INCOMPLETE",
                        "files": unresolved_files,
                    }
                    unresolved_slots.append(slot_info)
                    resolved[pid][dtype] = {
                        "status": "UNRESOLVED",
                        "reason": "SNAPSHOT_INCOMPLETE",
                    }
                else:
                    missing.append(
                        {
                            "project_id": pid,
                            "doc_type": dtype,
                            "reason": "DIRECTORY_ENUMERATED_NO_FORMAL_MATCH",
                            "excluded_drafts": [d.rel_path for d in drafts],
                            "directory_manifest_digest": snapshot.directory_manifest_digest,
                        }
                    )
                    resolved[pid][dtype] = {
                        "status": "MISSING",
                        "excluded_drafts": [d.rel_path for d in drafts],
                    }

    return {
        "snapshot_id": snapshot.snapshot_id,
        "directory_manifest_digest": snapshot.directory_manifest_digest,
        "result_complete": snapshot.complete and not unresolved_files,
        "resolved": resolved,
        "missing": missing,
        "conflicts": conflicts,
        "unresolved_slots": unresolved_slots,
        "unresolved_files": unresolved_files,
        "unclassified_files": unclassified_files,
        "untrusted_data": True,
    }


def extract_rules_from_docx(snapshot: SnapshotManifest, rel_path: str) -> dict[str, Any]:
    """Extract structured region_map, accepted_stages, and official_contract_versions from a rules .docx."""
    doc_data = read_document(snapshot, rel_path)
    if doc_data["status"] != "OK":
        raise ValueError(f"Cannot read rules doc {rel_path}: {doc_data.get('error')}")

    region_map: dict[str, str] = {}
    accepted_stages: list[str] = []
    rejected_stages: list[str] = []
    official_versions: dict[str, str] = {}
    rule_id = rel_path

    m_rule = re.search(r"规则编号[：:]\s*([A-Za-z0-9\-_]+)", doc_data["text"])
    if m_rule:
        rule_id = m_rule.group(1)

    for tbl in doc_data.get("tables", []):
        rows = tbl["rows"]
        if len(rows) < 2:
            continue
        header = [h.strip() for h in rows[0]]
        if any("战区" in h or "原地区" in h for h in header) and any("大区" in h or "规范" in h for h in header):
            for row in rows[1:]:
                if len(row) >= 2 and row[0] and row[1]:
                    region_map[row[0].strip()] = row[1].strip()
        elif any("阶段" in h or "状态" in h for h in header) and any("已验收" in h or "计入" in h for h in header):
            for row in rows[1:]:
                if len(row) >= 2 and row[0]:
                    flag = row[1].strip()
                    if flag in ("是", "计入", "YES", "TRUE", "1"):
                        accepted_stages.append(row[0].strip())
                    else:
                        rejected_stages.append(row[0].strip())
        elif any("项目" in h for h in header) and any("合同版本" in h or "版本号" in h for h in header):
            for row in rows[1:]:
                if len(row) >= 2 and row[0] and row[1]:
                    official_versions[row[0].strip()] = row[1].strip().upper()

    return {
        "rule_id": rule_id,
        "source_rel_path": rel_path,
        "source_sha256": doc_data["sha256"],
        "region_map": region_map,
        "accepted_stages": accepted_stages,
        "rejected_stages": rejected_stages,
        "official_contract_versions": official_versions,
    }
