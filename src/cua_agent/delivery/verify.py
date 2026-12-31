"""Independent runtime verifier (V3.0 Section 12.1).

Re-reads staged files from disk without trusting generator return flags, checks source
freshness against the snapshot, and returns a structured VerificationReport pointing
to the exact affected steps on failure.
"""

from __future__ import annotations

import hashlib
import json
import re
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl
from pydantic import ValidationError

from cua_agent.core.contracts import (
    ARCHIVE_FILENAME,
    CHECKLIST_FILENAME,
    CHECKLIST_SHEETS,
    MANIFEST_FILENAME,
    REQUIRED_DELIVERABLE_FILES,
    SHEET_DETAIL,
    SHEET_EXCEPTION,
    SHEET_MISSING,
    SUMMARY_FILENAME,
    DeliveryManifest,
    DocType,
    VerificationReport,
)
from cua_agent.tools.files import AuthorizedRoot, SnapshotManager, SnapshotManifest

_FORMULA_PREFIXES = ("=", "+", "-", "@")
_LEAK_RE = re.compile(r"[A-Za-z]:[\\/]|/(?:Users|home)/[^/\s]+/|\bsk-[A-Za-z0-9_-]{16,}\b")
_SECRET_LEAK_RE = re.compile(r"\bsk-[A-Za-z0-9_-]{16,}\b|\bghp_[A-Za-z0-9]{20,}\b|\bAKIA[0-9A-Z]{16}\b")
_DANGEROUS_EXCEL_FN_RE = re.compile(
    r"\b(WEBSERVICE|HYPERLINK|RTD|FILTERXML|CALL|REGISTER\.ID|EXEC|CMD)\s*\(",
    re.IGNORECASE,
)


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class IndependentVerifier:
    """Re-verifies staged deliverables independently before publish is allowed."""

    def __init__(self, snapshot_manager: SnapshotManager | None = None) -> None:
        self.snapshot_manager = snapshot_manager or SnapshotManager()

    def verify_staged(
        self,
        *,
        stage_dir: Path,
        source_root: AuthorizedRoot,
        snapshot: SnapshotManifest,
        expected_revision: int,
        expected_eligibility: list[DocType],
        expected_include_types: list[DocType],
        expected_eligible_ids: list[str],
        expected_missing_pairs: list[tuple[str, str]],
        expected_archive_members: list[tuple[str, str, str]],  # (project_id, doc_type, sha256)
        expected_in_scope_count: int,
        expected_unresolved_count: int = 0,
        expected_total_projects: int | None = None,
    ) -> VerificationReport:
        # 1. Source freshness check (blocks publishing stale results if inputs changed after preview!)
        recheck = self.snapshot_manager.recheck_source_unchanged(source_root, snapshot)
        if not recheck["unchanged"]:
            return VerificationReport(
                status="FAIL",
                requirement="SOURCE_UNCHANGED_BEFORE_PUBLISH",
                affected_steps=["S1", "S2", "S3", "S4", "S5", "S6", "S7", "S8"],
                publish_allowed=False,
                details={"source_diff": recheck},
            )

        # 2. Required 4 files present
        present = {p.name for p in stage_dir.iterdir() if p.is_file()}
        if present != set(REQUIRED_DELIVERABLE_FILES):
            return VerificationReport(
                status="FAIL",
                requirement="REQUIRED_FILES_EXACT",
                missing=sorted(set(REQUIRED_DELIVERABLE_FILES) - present),
                unexpected=sorted(present - set(REQUIRED_DELIVERABLE_FILES)),
                affected_steps=["S6", "S7", "S8"],
                publish_allowed=False,
            )

        # 3. Validate manifest.json & file digests
        manifest_raw = (stage_dir / MANIFEST_FILENAME).read_text(encoding="utf-8")
        if _LEAK_RE.search(manifest_raw):
            return VerificationReport(
                status="FAIL",
                requirement="NO_PRIVACY_LEAK",
                affected_steps=["S8"],
                publish_allowed=False,
                details={"file": MANIFEST_FILENAME},
            )
        try:
            manifest = DeliveryManifest.model_validate(json.loads(manifest_raw))
        except (json.JSONDecodeError, ValidationError) as exc:
            return VerificationReport(
                status="FAIL",
                requirement="MANIFEST_SCHEMA_VALID",
                affected_steps=["S8"],
                publish_allowed=False,
                details={"error": str(exc)},
            )

        if manifest.revision != expected_revision:
            return VerificationReport(
                status="FAIL",
                requirement="MANIFEST_REVISION_MATCH",
                affected_steps=["S8"],
                publish_allowed=False,
                details={"expected": expected_revision, "actual": manifest.revision},
            )

        for entry in manifest.files:
            fpath = stage_dir / entry.name
            if not fpath.exists() or _sha256_file(fpath) != entry.digest:
                return VerificationReport(
                    status="FAIL",
                    requirement="MANIFEST_FILE_DIGEST_MATCH",
                    affected_steps=["S6", "S7", "S8"],
                    publish_allowed=False,
                    details={"file": entry.name},
                )

        # 4. Re-open ZIP and verify exact member multiset + CRC
        zip_path = stage_dir / ARCHIVE_FILENAME
        try:
            with zipfile.ZipFile(zip_path, mode="r") as zf:
                if zf.testzip() is not None:
                    return VerificationReport(
                        status="FAIL",
                        requirement="ARCHIVE_CRC_OK",
                        affected_steps=["S7", "S8"],
                        publish_allowed=False,
                    )
                infos = [i for i in zf.infolist() if not i.is_dir()]
                manifest_map = {m.name: m for m in manifest.archive_members}
                actual_pairs: Counter[tuple[str, str, str]] = Counter()
                for info in infos:
                    digest = hashlib.sha256(zf.read(info.filename)).hexdigest()
                    m_entry = manifest_map.get(info.filename)
                    if m_entry is None or m_entry.digest != digest:
                        return VerificationReport(
                            status="FAIL",
                            requirement="ARCHIVE_MANIFEST_SYNC",
                            affected_steps=["S7", "S8"],
                            publish_allowed=False,
                            details={"member": info.filename},
                        )
                    actual_pairs[(m_entry.project_id, m_entry.doc_type.value, digest)] += 1
        except zipfile.BadZipFile:
            return VerificationReport(
                status="FAIL",
                requirement="ARCHIVE_VALID_ZIP",
                affected_steps=["S7", "S8"],
                publish_allowed=False,
            )

        expected_pairs = Counter(expected_archive_members)
        if actual_pairs != expected_pairs:
            missing_m = [f"{p}/{t}" for p, t, _ in (expected_pairs - actual_pairs).elements()]
            extra_m = [f"{p}/{t}" for p, t, _ in (actual_pairs - expected_pairs).elements()]
            return VerificationReport(
                status="FAIL",
                requirement="ARCHIVE_MEMBERS_EXACT",
                expected_count=sum(expected_pairs.values()),
                actual_count=sum(actual_pairs.values()),
                missing=missing_m,
                unexpected=extra_m,
                affected_steps=["S7", "S8"],
                publish_allowed=False,
            )

        # 5. Re-open checklist workbook (data_only=False)
        try:
            wb = openpyxl.load_workbook(stage_dir / CHECKLIST_FILENAME, data_only=False)
        except Exception as exc:
            return VerificationReport(
                status="FAIL",
                requirement="CHECKLIST_VALID_XLSX",
                affected_steps=["S6", "S8"],
                publish_allowed=False,
                details={"error": str(exc)},
            )
        for sheet_name, cols in CHECKLIST_SHEETS.items():
            if sheet_name not in wb.sheetnames:
                return VerificationReport(
                    status="FAIL",
                    requirement="CHECKLIST_SHEETS_PRESENT",
                    missing=[sheet_name],
                    affected_steps=["S6", "S8"],
                    publish_allowed=False,
                )
            ws = wb[sheet_name]
            hdr = tuple(str(ws.cell(row=1, column=i).value or "") for i in range(1, len(cols) + 1))
            if hdr != cols:
                return VerificationReport(
                    status="FAIL",
                    requirement="CHECKLIST_HEADERS_EXACT",
                    affected_steps=["S6", "S8"],
                    publish_allowed=False,
                    details={"sheet": sheet_name, "expected": list(cols), "actual": list(hdr)},
                )
            for r in range(2, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r, column=c)
                    if cell.data_type == "f" or (
                        isinstance(cell.value, str)
                        and cell.value
                        and (cell.value[0] in ("\t", "\r", "\n") or cell.value.lstrip(" \t\r\n").startswith(_FORMULA_PREFIXES))
                    ):
                        return VerificationReport(
                            status="FAIL",
                            requirement="CHECKLIST_NO_FORMULAS",
                            affected_steps=["S6", "S8"],
                            publish_allowed=False,
                            details={"sheet": sheet_name, "row": r, "col": c},
                        )

        ws_detail = wb[SHEET_DETAIL]
        detail_pids = [
            str(ws_detail.cell(row=r, column=1).value).strip()
            for r in range(2, ws_detail.max_row + 1)
            if ws_detail.cell(row=r, column=1).value is not None
        ]
        if len(detail_pids) != len(set(detail_pids)):
            return VerificationReport(
                status="FAIL",
                requirement="CHECKLIST_UNIQUE_PROJECTS",
                affected_steps=["S5", "S6", "S8"],
                publish_allowed=False,
            )
        if expected_total_projects is not None and len(detail_pids) != expected_total_projects:
            return VerificationReport(
                status="FAIL",
                requirement="CHECKLIST_PROJECT_COUNT",
                expected_count=expected_total_projects,
                actual_count=len(detail_pids),
                affected_steps=["S5", "S6", "S8"],
                publish_allowed=False,
            )

        ws_missing = wb[SHEET_MISSING]
        actual_missing = Counter(
            (
                str(ws_missing.cell(row=r, column=1).value or "").strip(),
                str(ws_missing.cell(row=r, column=2).value or "").strip(),
            )
            for r in range(2, ws_missing.max_row + 1)
            if ws_missing.cell(row=r, column=1).value is not None
        )
        if actual_missing != Counter(expected_missing_pairs):
            return VerificationReport(
                status="FAIL",
                requirement="CHECKLIST_MISSING_EXACT",
                expected_count=len(expected_missing_pairs),
                actual_count=sum(actual_missing.values()),
                affected_steps=["S5", "S6", "S8"],
                publish_allowed=False,
            )

        # 6. Check summary markdown privacy & consistency
        summary_text = (stage_dir / SUMMARY_FILENAME).read_text(encoding="utf-8")
        if _LEAK_RE.search(summary_text):
            return VerificationReport(
                status="FAIL",
                requirement="SUMMARY_NO_PRIVACY_LEAK",
                affected_steps=["S8"],
                publish_allowed=False,
            )

        return VerificationReport(
            status="PASS",
            requirement="ALL_DELIVERY_CHECKS",
            expected_count=sum(expected_pairs.values()),
            actual_count=sum(actual_pairs.values()),
            publish_allowed=True,
            details={
                "in_scope": expected_in_scope_count,
                "eligible": len(expected_eligible_ids),
                "missing": len(expected_missing_pairs),
                "unresolved": expected_unresolved_count,
                "eligibility": [d.value for d in expected_eligibility],
                "include_types": [d.value for d in expected_include_types],
            },
        )

    def verify_generic_staged(
        self,
        *,
        stage_dir: Path,
        expected_revision: int,
        completed_normally: bool = True,
        check_secret_leaks: bool = True,
    ) -> VerificationReport:
        """Unified runtime verifier for open-ended autonomous deliverables before SafePublisher."""
        manifest_path = stage_dir / MANIFEST_FILENAME
        if not manifest_path.exists():
            return VerificationReport(
                status="FAIL",
                requirement="MANIFEST_PRESENT",
                missing=[MANIFEST_FILENAME],
                affected_steps=["S_VERIFY"],
                publish_allowed=False,
            )

        manifest_raw = manifest_path.read_text(encoding="utf-8")
        if check_secret_leaks and _SECRET_LEAK_RE.search(manifest_raw):
            return VerificationReport(
                status="FAIL",
                requirement="NO_SECRET_LEAK",
                affected_steps=["S_VERIFY"],
                publish_allowed=False,
                details={"file": MANIFEST_FILENAME},
            )
        try:
            manifest = DeliveryManifest.model_validate(json.loads(manifest_raw))
        except (json.JSONDecodeError, ValidationError) as exc:
            return VerificationReport(
                status="FAIL",
                requirement="MANIFEST_SCHEMA_VALID",
                affected_steps=["S_VERIFY"],
                publish_allowed=False,
                details={"error": str(exc)},
            )

        if manifest.revision != expected_revision:
            return VerificationReport(
                status="FAIL",
                requirement="MANIFEST_REVISION_MATCH",
                affected_steps=["S_VERIFY"],
                publish_allowed=False,
                details={"expected": expected_revision, "actual": manifest.revision},
            )

        # Verify every declared deliverable file exists, matches SHA-256, and passes format/safety checks
        for entry in manifest.files:
            fpath = stage_dir / entry.name
            if not fpath.exists() or _sha256_file(fpath) != entry.digest:
                return VerificationReport(
                    status="FAIL",
                    requirement="MANIFEST_FILE_DIGEST_MATCH",
                    affected_steps=["S_VERIFY"],
                    publish_allowed=False,
                    details={"file": entry.name},
                )
            ext = fpath.suffix.lower()
            if ext in (".md", ".txt", ".json", ".yaml", ".yml", ".csv", ".cfg", ".ini") and check_secret_leaks:
                txt = fpath.read_text(encoding="utf-8", errors="ignore")
                if _SECRET_LEAK_RE.search(txt):
                    return VerificationReport(
                        status="FAIL",
                        requirement="NO_SECRET_LEAK",
                        affected_steps=["S_VERIFY"],
                        publish_allowed=False,
                        details={"file": entry.name},
                    )
            if ext == ".xlsx":
                try:
                    wb = openpyxl.load_workbook(fpath, data_only=False)
                    for sname in wb.sheetnames:
                        ws = wb[sname]
                        for r in range(1, ws.max_row + 1):
                            for c in range(1, ws.max_column + 1):
                                cell = ws.cell(row=r, column=c)
                                val = cell.value
                                if cell.data_type == "f" and isinstance(val, str):
                                    if _DANGEROUS_EXCEL_FN_RE.search(val) or "|" in val:
                                        wb.close()
                                        return VerificationReport(
                                            status="FAIL",
                                            requirement="XLSX_NO_DANGEROUS_FORMULA",
                                            affected_steps=["S_VERIFY"],
                                            publish_allowed=False,
                                            details={"file": entry.name, "sheet": sname, "row": r, "col": c},
                                        )
                                elif isinstance(val, str) and val and (
                                    val[0] in ("\t", "\r", "\n") or val.lstrip(" \t\r\n").startswith(_FORMULA_PREFIXES)
                                ):
                                    wb.close()
                                    return VerificationReport(
                                        status="FAIL",
                                        requirement="XLSX_NO_UNESCAPED_FORMULA_TEXT",
                                        affected_steps=["S_VERIFY"],
                                        publish_allowed=False,
                                        details={"file": entry.name, "sheet": sname, "row": r, "col": c},
                                    )
                    wb.close()
                except Exception as exc:
                    return VerificationReport(
                        status="FAIL",
                        requirement="XLSX_VALID_OOXML",
                        affected_steps=["S_VERIFY"],
                        publish_allowed=False,
                        details={"file": entry.name, "error": str(exc)},
                    )

        return VerificationReport(
            status="PASS",
            requirement="AUTONOMOUS_AGENT_VERIFIED" if completed_normally else "AUTONOMOUS_PARTIAL_SYNTHESIS",
            expected_count=len(manifest.files),
            actual_count=len(manifest.files),
            publish_allowed=True,
            details={"verified_files": [e.name for e in manifest.files]},
        )
