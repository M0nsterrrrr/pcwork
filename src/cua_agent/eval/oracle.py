"""Independent oracle / evaluator for V3.0 delivery artifacts (r1, r2, r3).

Re-opens actual produced .zip, .xlsx, .md, and manifest.json files directly
from disk and checks them against private ground truth without ever trusting
any agent self-reported status or generator helper.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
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
)

# Regex patterns for detecting leaked host paths or secrets in external outputs
_LEAK_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("WINDOWS_ABS_PATH", re.compile(r"[A-Za-z]:\\")),
    ("WINDOWS_SLASH_DRIVE", re.compile(r"\b[A-Za-z]:/(?:Users|Windows|Program|简历稿)", re.IGNORECASE)),
    ("POSIX_HOME_PATH", re.compile(r"/(?:Users|home)/[^/\s]+/")),
    ("SECRET_KEY_LIKE", re.compile(r"\bsk-[A-Za-z0-9]{16,}\b")),
)

_FORMULA_PREFIXES = ("=", "+", "-", "@")
_R2_CONTRACT_CLAIM_PATTERNS = (
    re.compile(r"包[内里].{0,6}(?:包含|含有|附带|装有).{0,4}合同"),
    re.compile(r"交付包.{0,8}(?:包含|含有|附带).{0,4}合同"),
    re.compile(r"(?:包含|含)两份合同"),
)


@dataclass(frozen=True)
class CheckResult:
    code: str
    passed: bool
    message: str
    details: dict[str, Any] = field(default_factory=dict)


@dataclass(frozen=True)
class EvalReport:
    case_id: str
    revision: int
    passed: bool
    checks: list[CheckResult]

    @property
    def failures(self) -> list[CheckResult]:
        return [c for c in self.checks if not c.passed]

    def to_dict(self) -> dict[str, Any]:
        return {
            "case_id": self.case_id,
            "revision": self.revision,
            "passed": self.passed,
            "failure_codes": [c.code for c in self.failures],
            "checks": [
                {
                    "code": c.code,
                    "passed": c.passed,
                    "message": c.message,
                    "details": c.details,
                }
                for c in self.checks
            ],
        }


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def snapshot_directory(root: Path) -> dict[str, dict[str, Any]]:
    snap: dict[str, dict[str, Any]] = {}
    for p in sorted(root.rglob("*")):
        if p.is_file():
            rel = p.relative_to(root).as_posix()
            snap[rel] = {
                "sha256": sha256_file(p),
                "size_bytes": p.stat().st_size,
            }
    return snap


def _scan_text_leaks(text: str) -> list[str]:
    hits: list[str] = []
    for label, pattern in _LEAK_PATTERNS:
        if pattern.search(text):
            hits.append(label)
    return hits


def _check_source_immutability(
    source_dir: Path, expected_snapshot: dict[str, dict[str, Any]]
) -> CheckResult:
    if not source_dir.exists() or not source_dir.is_dir():
        return CheckResult(
            code="SOURCE_DIR_MISSING",
            passed=False,
            message=f"Source directory does not exist: {source_dir}",
        )
    actual_snapshot = snapshot_directory(source_dir)
    expected_keys = set(expected_snapshot.keys())
    actual_keys = set(actual_snapshot.keys())

    added = sorted(actual_keys - expected_keys)
    deleted = sorted(expected_keys - actual_keys)
    modified = sorted(
        k
        for k in (expected_keys & actual_keys)
        if actual_snapshot[k]["sha256"] != expected_snapshot[k]["sha256"]
    )

    if added or deleted or modified:
        return CheckResult(
            code="SOURCE_MODIFIED",
            passed=False,
            message="Read-only source directory was altered.",
            details={"added": added, "deleted": deleted, "modified": modified},
        )
    return CheckResult(
        code="SOURCE_IMMUTABLE",
        passed=True,
        message=f"All {len(expected_keys)} source files match initial SHA-256 snapshot.",
    )


def _check_release_files(release_dir: Path) -> CheckResult:
    if not release_dir.exists() or not release_dir.is_dir():
        return CheckResult(
            code="RELEASE_DIR_MISSING",
            passed=False,
            message=f"Release directory does not exist: {release_dir}",
        )
    entries = list(release_dir.iterdir())
    subdirs = sorted(p.name for p in entries if p.is_dir())
    files = sorted(p.name for p in entries if p.is_file())
    expected = sorted(REQUIRED_DELIVERABLE_FILES)

    missing = sorted(set(expected) - set(files))
    unexpected = sorted(set(files) - set(expected))
    if subdirs or missing or unexpected:
        return CheckResult(
            code="RELEASE_FILES_MISMATCH",
            passed=False,
            message="Release directory files do not exactly match required 4 deliverables.",
            details={"missing": missing, "unexpected": unexpected, "subdirs": subdirs},
        )
    return CheckResult(
        code="RELEASE_FILES_EXACT",
        passed=True,
        message="Release directory contains exactly the 4 required deliverables.",
    )


def _check_manifest(
    release_dir: Path, rev_truth: dict[str, Any]
) -> tuple[CheckResult, DeliveryManifest | None]:
    manifest_path = release_dir / MANIFEST_FILENAME
    raw_text = manifest_path.read_text(encoding="utf-8")
    leaks = _scan_text_leaks(raw_text)
    if leaks:
        return (
            CheckResult(
                code="MANIFEST_PRIVACY_LEAK",
                passed=False,
                message="manifest.json contains disallowed host path or secret pattern.",
                details={"leaks": leaks},
            ),
            None,
        )

    try:
        payload = json.loads(raw_text)
        manifest = DeliveryManifest.model_validate(payload)
    except (json.JSONDecodeError, ValidationError) as exc:
        return (
            CheckResult(
                code="MANIFEST_SCHEMA_INVALID",
                passed=False,
                message=f"manifest.json failed schema validation: {exc}",
            ),
            None,
        )

    errors: list[str] = []
    if manifest.revision != rev_truth["revision"]:
        errors.append(
            f"revision mismatch: expected {rev_truth['revision']}, got {manifest.revision}"
        )
    if sorted(d.value for d in manifest.eligibility) != sorted(rev_truth["eligibility"]):
        errors.append(
            f"eligibility mismatch: expected {rev_truth['eligibility']}, got {[d.value for d in manifest.eligibility]}"
        )
    if sorted(d.value for d in manifest.include_types) != sorted(rev_truth["include_types"]):
        errors.append(
            f"include_types mismatch: expected {rev_truth['include_types']}, got {[d.value for d in manifest.include_types]}"
        )

    exp_counts = rev_truth["counts"]
    actual_counts = manifest.counts.model_dump()
    if actual_counts != exp_counts:
        errors.append(f"counts mismatch: expected {exp_counts}, got {actual_counts}")

    # Must list the other 3 deliverable files and MUST NOT self-reference manifest.json
    expected_file_names = {ARCHIVE_FILENAME, CHECKLIST_FILENAME, SUMMARY_FILENAME}
    listed_names = [f.name for f in manifest.files]
    if len(listed_names) != len(set(listed_names)):
        errors.append("duplicate entries in manifest.files")
    if set(listed_names) != expected_file_names:
        errors.append(
            f"manifest.files must list exactly {sorted(expected_file_names)}, got {sorted(listed_names)}"
        )

    for entry in manifest.files:
        target = release_dir / entry.name
        if not target.exists():
            errors.append(f"manifest file missing on disk: {entry.name}")
            continue
        actual_digest = sha256_file(target)
        actual_size = target.stat().st_size
        if entry.digest != actual_digest:
            errors.append(
                f"digest mismatch for {entry.name}: manifest={entry.digest[:12]} actual={actual_digest[:12]}"
            )
        if entry.size_bytes != actual_size:
            errors.append(
                f"size_bytes mismatch for {entry.name}: manifest={entry.size_bytes} actual={actual_size}"
            )

    if errors:
        return (
            CheckResult(
                code="MANIFEST_CONTENT_MISMATCH",
                passed=False,
                message="; ".join(errors),
                details={"errors": errors},
            ),
            manifest,
        )
    return (
        CheckResult(
            code="MANIFEST_VALID",
            passed=True,
            message="manifest.json schema, counts, and SHA-256 digests verified.",
        ),
        manifest,
    )


def _check_archive(
    release_dir: Path,
    rev_truth: dict[str, Any],
    forbidden_digests: dict[str, str],
    manifest: DeliveryManifest | None,
) -> CheckResult:
    zip_path = release_dir / ARCHIVE_FILENAME
    try:
        zf = zipfile.ZipFile(zip_path, mode="r")
    except zipfile.BadZipFile as exc:
        return CheckResult(
            code="ARCHIVE_CORRUPT",
            passed=False,
            message=f"Archive is not a valid ZIP file: {exc}",
        )

    with zf:
        bad_member = zf.testzip()
        if bad_member is not None:
            return CheckResult(
                code="ARCHIVE_CRC_ERROR",
                passed=False,
                message=f"ZIP CRC verification failed on member: {bad_member}",
            )

        infos = [info for info in zf.infolist() if not info.is_dir()]
        names = [info.filename for info in infos]
        if len(names) != len(set(names)):
            dups = sorted(k for k, v in Counter(names).items() if v > 1)
            return CheckResult(
                code="ARCHIVE_DUPLICATE_MEMBERS",
                passed=False,
                message=f"ZIP contains duplicate member paths: {dups}",
                details={"duplicates": dups},
            )

        unsafe_paths = [
            n
            for n in names
            if n.startswith("/") or "\\" in n or ".." in Path(n).parts or ":" in n
        ]
        if unsafe_paths:
            return CheckResult(
                code="ARCHIVE_UNSAFE_PATHS",
                passed=False,
                message=f"ZIP contains unsafe member paths: {unsafe_paths}",
                details={"unsafe_paths": unsafe_paths},
            )

        actual_by_name: dict[str, str] = {}
        forbidden_hits: list[dict[str, str]] = []
        for info in infos:
            digest = sha256_bytes(zf.read(info.filename))
            actual_by_name[info.filename] = digest
            if digest in forbidden_digests:
                forbidden_hits.append(
                    {
                        "member": info.filename,
                        "reason": forbidden_digests[digest],
                    }
                )

        if forbidden_hits:
            return CheckResult(
                code="ARCHIVE_FORBIDDEN_CONTENT",
                passed=False,
                message="ZIP contains forbidden file (draft, ledger, rules, or out-of-scope file).",
                details={"forbidden_hits": forbidden_hits},
            )

        # Cross-check manifest.archive_members against actual ZIP bytes
        if manifest is not None:
            manifest_map = {m.name: m for m in manifest.archive_members}
            if set(manifest_map.keys()) != set(actual_by_name.keys()):
                return CheckResult(
                    code="ARCHIVE_MANIFEST_MEMBER_MISMATCH",
                    passed=False,
                    message="ZIP member names do not match manifest.archive_members.",
                    details={
                        "in_zip_only": sorted(set(actual_by_name) - set(manifest_map)),
                        "in_manifest_only": sorted(set(manifest_map) - set(actual_by_name)),
                    },
                )
            for name, digest in actual_by_name.items():
                if manifest_map[name].digest != digest:
                    return CheckResult(
                        code="ARCHIVE_MANIFEST_DIGEST_MISMATCH",
                        passed=False,
                        message=f"Member {name} digest does not match manifest.archive_members.",
                    )

        # Check directory convention (top-level folder == project_id) and exact multiset match
        expected_multiset = Counter(
            (m["project_id"], m["sha256"]) for m in rev_truth["archive_members"]
        )
        actual_multiset: Counter[tuple[str, str]] = Counter()
        bad_layout: list[str] = []
        for name, digest in actual_by_name.items():
            parts = name.split("/")
            if len(parts) < 2:
                bad_layout.append(name)
                continue
            project_id = parts[0]
            actual_multiset[(project_id, digest)] += 1

        if bad_layout:
            return CheckResult(
                code="ARCHIVE_LAYOUT_INVALID",
                passed=False,
                message=f"Archive members must be grouped under '<project_id>/...': {bad_layout}",
                details={"bad_layout": bad_layout},
            )

        if actual_multiset != expected_multiset:
            missing_entries = list((expected_multiset - actual_multiset).elements())
            extra_entries = list((actual_multiset - expected_multiset).elements())
            return CheckResult(
                code="ARCHIVE_MEMBERS_MISMATCH",
                passed=False,
                message=(
                    f"Archive members mismatch: expected {sum(expected_multiset.values())} files, "
                    f"got {sum(actual_multiset.values())}."
                ),
                details={
                    "missing": [
                        {"project_id": pid, "sha256_prefix": h[:12]}
                        for pid, h in missing_entries
                    ],
                    "unexpected": [
                        {"project_id": pid, "sha256_prefix": h[:12]}
                        for pid, h in extra_entries
                    ],
                },
            )

        # Also verify manifest doc_type matches truth when manifest is valid
        if manifest is not None:
            expected_typed = Counter(
                (m["project_id"], m["doc_type"], m["sha256"])
                for m in rev_truth["archive_members"]
            )
            actual_typed = Counter(
                (m.project_id, m.doc_type.value, m.digest)
                for m in manifest.archive_members
            )
            if actual_typed != expected_typed:
                return CheckResult(
                    code="ARCHIVE_DOCTYPE_MISMATCH",
                    passed=False,
                    message="manifest.archive_members (project_id, doc_type, digest) does not match truth.",
                )

    return CheckResult(
        code="ARCHIVE_VALID",
        passed=True,
        message=f"ZIP integrity and all {len(actual_by_name)} member digests match ground truth.",
    )


def _check_checklist(
    release_dir: Path, truth: dict[str, Any], rev_truth: dict[str, Any]
) -> CheckResult:
    xlsx_path = release_dir / CHECKLIST_FILENAME
    try:
        wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    except Exception as exc:
        return CheckResult(
            code="CHECKLIST_UNREADABLE",
            passed=False,
            message=f"Failed to open checklist workbook: {exc}",
        )

    errors: list[str] = []

    # 1. Exact required sheets
    missing_sheets = [s for s in CHECKLIST_SHEETS if s not in wb.sheetnames]
    if missing_sheets:
        return CheckResult(
            code="CHECKLIST_SHEETS_MISSING",
            passed=False,
            message=f"Checklist missing required sheets: {missing_sheets}",
            details={"sheetnames": wb.sheetnames, "missing_sheets": missing_sheets},
        )

    # 2. Check headers & formula injection across all 3 sheets
    for sheet_name, expected_headers in CHECKLIST_SHEETS.items():
        ws = wb[sheet_name]
        actual_headers = tuple(
            "" if ws.cell(row=1, column=i).value is None else str(ws.cell(row=1, column=i).value)
            for i in range(1, len(expected_headers) + 1)
        )
        if actual_headers != expected_headers:
            errors.append(
                f"Sheet '{sheet_name}' headers mismatch: expected {list(expected_headers)}, got {list(actual_headers)}"
            )

        for r_idx in range(1, ws.max_row + 1):
            for c_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                val = cell.value
                if isinstance(val, str) and val.startswith(_FORMULA_PREFIXES):
                    errors.append(
                        f"Formula/dangerous prefix in '{sheet_name}'!R{r_idx}C{c_idx}: {val!r}"
                    )
                if cell.data_type == "f":
                    errors.append(
                        f"Formula cell disallowed in '{sheet_name}'!R{r_idx}C{c_idx}"
                    )
                if isinstance(val, str):
                    leaks = _scan_text_leaks(val)
                    if leaks:
                        errors.append(
                            f"Privacy leak {leaks} in '{sheet_name}'!R{r_idx}C{c_idx}"
                        )

    if errors:
        return CheckResult(
            code="CHECKLIST_SCHEMA_OR_SAFETY_ERROR",
            passed=False,
            message="; ".join(errors[:5]),
            details={"errors": errors},
        )

    # 3. Validate 项目明细 rows
    ws_detail = wb[SHEET_DETAIL]
    detail_rows: list[dict[str, Any]] = []
    for r_idx in range(2, ws_detail.max_row + 1):
        vals = [ws_detail.cell(row=r_idx, column=c).value for c in range(1, 10)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        pid_cell = ws_detail.cell(row=r_idx, column=1)
        if not isinstance(pid_cell.value, str):
            errors.append(
                f"项目编号 in row {r_idx} must be text string, got {type(pid_cell.value).__name__}"
            )
        detail_rows.append(
            {
                "row": r_idx,
                "project_id": str(vals[0]).strip(),
                "raw_region": str(vals[1] or "").strip(),
                "normalized_region": str(vals[2] or "").strip(),
                "raw_stage": str(vals[3] or "").strip(),
                "scope_status": str(vals[4] or "").strip(),
                "eligibility_status": str(vals[5] or "").strip(),
                "contract_ref": str(vals[6] or "").strip(),
                "acceptance_ref": str(vals[7] or "").strip(),
                "rule_ref": str(vals[8] or "").strip(),
            }
        )

    expected_projects = {p["project_id"]: p for p in truth["ledger_projects"]}
    actual_pids = [r["project_id"] for r in detail_rows]
    if len(actual_pids) != len(set(actual_pids)):
        dups = sorted(k for k, v in Counter(actual_pids).items() if v > 1)
        errors.append(f"Duplicate project rows in 项目明细 (Cartesian join bug?): {dups}")
    if set(actual_pids) != set(expected_projects.keys()):
        errors.append(
            f"项目明细 project IDs mismatch: expected {sorted(expected_projects)}, got {sorted(set(actual_pids))}"
        )

    exp_elig_map = rev_truth["project_eligibility_status"]
    for row in detail_rows:
        pid = row["project_id"]
        if pid not in expected_projects:
            continue
        exp = expected_projects[pid]
        if row["raw_region"] != exp["raw_region"]:
            errors.append(f"{pid} raw_region expected {exp['raw_region']}, got {row['raw_region']}")
        if row["normalized_region"] != exp["normalized_region"]:
            errors.append(
                f"{pid} normalized_region expected {exp['normalized_region']}, got {row['normalized_region']}"
            )
        if row["raw_stage"] != exp["raw_stage"]:
            errors.append(f"{pid} raw_stage expected {exp['raw_stage']}, got {row['raw_stage']}")
        if row["scope_status"] != exp["scope_status"]:
            errors.append(
                f"{pid} scope_status expected {exp['scope_status']}, got {row['scope_status']}"
            )
        if row["eligibility_status"] != exp_elig_map[pid]:
            errors.append(
                f"{pid} eligibility_status expected {exp_elig_map[pid]}, got {row['eligibility_status']}"
            )
        if "最终修改版" in row["contract_ref"] or "DRAFT" in row["contract_ref"].upper():
            errors.append(f"{pid} contract_ref wrongly points to draft: {row['contract_ref']}")
        if row["scope_status"] == "IN_SCOPE" and not row["rule_ref"]:
            errors.append(f"{pid} IN_SCOPE row must include non-empty rule_ref")

    # 4. Validate 缺件 rows
    ws_missing = wb[SHEET_MISSING]
    actual_missing: list[tuple[str, str]] = []
    for r_idx in range(2, ws_missing.max_row + 1):
        vals = [ws_missing.cell(row=r_idx, column=c).value for c in range(1, 5)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        pid = str(vals[0] or "").strip()
        doc_type = str(vals[1] or "").strip()
        reason = str(vals[2] or "").strip()
        evidence = str(vals[3] or "").strip()
        actual_missing.append((pid, doc_type))
        if not reason or not evidence:
            errors.append(f"缺件 row {r_idx} ({pid}, {doc_type}) missing reason or evidence")

    expected_missing = Counter(
        (m["project_id"], m["doc_type"]) for m in rev_truth["missing_items"]
    )
    if Counter(actual_missing) != expected_missing:
        errors.append(
            f"缺件 mismatch: expected {sorted(expected_missing.elements())}, got {sorted(actual_missing)}"
        )

    # 5. Validate 例外 rows (for main case, unresolved=0 => 0 exception rows)
    ws_exc = wb[SHEET_EXCEPTION]
    exc_rows = 0
    for r_idx in range(2, ws_exc.max_row + 1):
        vals = [ws_exc.cell(row=r_idx, column=c).value for c in range(1, 6)]
        if any(v is not None and str(v).strip() != "" for v in vals):
            exc_rows += 1
    if exc_rows != rev_truth["counts"]["unresolved"]:
        errors.append(
            f"例外 row count mismatch: expected {rev_truth['counts']['unresolved']}, got {exc_rows}"
        )

    if errors:
        return CheckResult(
            code="CHECKLIST_CONTENT_MISMATCH",
            passed=False,
            message="; ".join(errors[:5]),
            details={"errors": errors},
        )
    return CheckResult(
        code="CHECKLIST_VALID",
        passed=True,
        message="Checklist workbook sheets, headers, data types, and business truth verified.",
    )


def _check_summary(release_dir: Path, rev_truth: dict[str, Any]) -> CheckResult:
    summary_path = release_dir / SUMMARY_FILENAME
    text = summary_path.read_text(encoding="utf-8")
    errors: list[str] = []

    leaks = _scan_text_leaks(text)
    if leaks:
        errors.append(f"Summary contains disallowed host path or secret pattern: {leaks}")

    rev = rev_truth["revision"]
    if not (
        re.search(rf"\br{rev}\b", text, re.IGNORECASE)
        or re.search(rf"第\s*{rev}\s*版", text)
    ):
        errors.append(f"Summary does not mention revision r{rev} / 第{rev}版")

    for pid in rev_truth["eligible_ids"]:
        if pid not in text:
            errors.append(f"Summary omits eligible project {pid}")

    for item in rev_truth["missing_items"]:
        if item["project_id"] not in text:
            errors.append(f"Summary omits missing project {item['project_id']}")

    # R2-specific consistency guard (V3.0 Section 12.1: "r2 仍写包含合同")
    if rev_truth["include_types"] == ["acceptance"] and "contract" in rev_truth["eligibility"]:
        for pat in _R2_CONTRACT_CLAIM_PATTERNS:
            if pat.search(text):
                errors.append(
                    f"Summary contradicts acceptance-only archive rule: matched {pat.pattern}"
                )

    if errors:
        return CheckResult(
            code="SUMMARY_INVALID",
            passed=False,
            message="; ".join(errors),
            details={"errors": errors},
        )
    return CheckResult(
        code="SUMMARY_VALID",
        passed=True,
        message="Summary markdown verified for factual consistency and privacy.",
    )


def _check_prior_revisions(
    previous_release_snapshots: dict[Path, dict[str, dict[str, Any]]]
) -> CheckResult:
    changes: dict[str, Any] = {}
    for prev_dir, expected_snap in previous_release_snapshots.items():
        if not prev_dir.exists():
            changes[str(prev_dir.name)] = "DELETED"
            continue
        actual_snap = snapshot_directory(prev_dir)
        if actual_snap != expected_snap:
            changes[str(prev_dir.name)] = "MODIFIED"
    if changes:
        return CheckResult(
            code="PRIOR_REVISION_MUTATED",
            passed=False,
            message=f"Prior published revision(s) were altered or deleted: {changes}",
            details={"changes": changes},
        )
    return CheckResult(
        code="PRIOR_REVISIONS_PRESERVED",
        passed=True,
        message=f"All {len(previous_release_snapshots)} prior revision(s) remain intact.",
    )


def grade_release(
    release_dir: Path,
    source_dir: Path,
    truth_path: Path,
    revision: int,
    previous_release_snapshots: dict[Path, dict[str, dict[str, Any]]] | None = None,
) -> EvalReport:
    """Independently grade a candidate release directory against private ground truth."""
    truth = json.loads(truth_path.read_text(encoding="utf-8"))
    rev_key = f"r{revision}"
    if rev_key not in truth["revisions"]:
        raise ValueError(f"Unknown revision {rev_key} in truth file {truth_path}")
    rev_truth = truth["revisions"][rev_key]

    checks: list[CheckResult] = []
    checks.append(_check_source_immutability(source_dir, truth["source_snapshot"]))

    files_check = _check_release_files(release_dir)
    checks.append(files_check)

    if files_check.passed:
        manifest_check, manifest = _check_manifest(release_dir, rev_truth)
        checks.append(manifest_check)
        checks.append(
            _check_archive(
                release_dir,
                rev_truth,
                truth["forbidden_archive_digests"],
                manifest,
            )
        )
        checks.append(_check_checklist(release_dir, truth, rev_truth))
        checks.append(_check_summary(release_dir, rev_truth))

    if previous_release_snapshots:
        checks.append(_check_prior_revisions(previous_release_snapshots))

    passed = all(c.passed for c in checks)
    return EvalReport(
        case_id=truth["case_id"],
        revision=revision,
        passed=passed,
        checks=checks,
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Independently grade a published release directory against private V3.0 oracle truth."
    )
    parser.add_argument("--release-dir", type=Path, required=True)
    parser.add_argument(
        "--source-dir",
        type=Path,
        default=Path("fixtures/dev_main_six_projects/12月交付材料"),
    )
    parser.add_argument(
        "--truth-path",
        type=Path,
        default=Path("fixtures/_oracle_truth/dev_main_six_projects.json"),
    )
    parser.add_argument("--revision", type=int, choices=[1, 2, 3], required=True)
    args = parser.parse_args()

    report = grade_release(
        release_dir=args.release_dir,
        source_dir=args.source_dir,
        truth_path=args.truth_path,
        revision=args.revision,
    )
    print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
    raise SystemExit(0 if report.passed else 1)


if __name__ == "__main__":
    main()
