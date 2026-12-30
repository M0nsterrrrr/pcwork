"""Day 1 verification: real dirty fixture readability + independent oracle positive & negative tests."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any

import docx
import openpyxl
import pytest
from pypdf import PdfReader

from cua_agent.core.contracts import (
    ARCHIVE_FILENAME,
    CHECKLIST_FILENAME,
    CHECKLIST_SHEETS,
    MANIFEST_FILENAME,
    SHEET_DETAIL,
    SHEET_EXCEPTION,
    SHEET_MISSING,
    SUMMARY_FILENAME,
)
from cua_agent.eval.fixtures_main import (
    SOURCE_SUBDIR_NAME,
    generate_main_six_projects_fixture,
)
from cua_agent.eval.oracle import grade_release, sha256_file, snapshot_directory


def _build_valid_release(
    release_dir: Path,
    source_dir: Path,
    truth: dict[str, Any],
    revision: int,
) -> None:
    """Test-only helper that materializes a ground-truth-compliant release directory."""
    release_dir.mkdir(parents=True, exist_ok=True)
    rev_truth = truth["revisions"][f"r{revision}"]

    # 1. Build 交付材料.zip
    zip_path = release_dir / ARCHIVE_FILENAME
    archive_members_manifest: list[dict[str, str]] = []
    with zipfile.ZipFile(zip_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for member in rev_truth["archive_members"]:
            src_path = source_dir / member["source_rel_path"]
            ext = src_path.suffix
            label = "合同" if member["doc_type"] == "contract" else "验收单"
            arcname = f"{member['project_id']}/{label}{ext}"
            zf.write(src_path, arcname=arcname)
            archive_members_manifest.append(
                {
                    "name": arcname,
                    "project_id": member["project_id"],
                    "doc_type": member["doc_type"],
                    "source_ref": member["source_rel_path"],
                    "digest": member["sha256"],
                }
            )

    # 2. Build 核对清单.xlsx
    wb = openpyxl.Workbook()
    ws_detail = wb.active
    assert ws_detail is not None
    ws_detail.title = SHEET_DETAIL
    ws_detail.append(list(CHECKLIST_SHEETS[SHEET_DETAIL]))

    elig_map = rev_truth["project_eligibility_status"]
    for proj in truth["ledger_projects"]:
        pid = proj["project_id"]
        row_vals = [
            pid,
            proj["raw_region"],
            proj["normalized_region"],
            proj["raw_stage"],
            proj["scope_status"],
            elig_map[pid],
            proj["contract_rel"] or "",
            proj["acceptance_rel"] or "",
            "RULE-2026-Q4-V2",
        ]
        ws_detail.append(row_vals)
        pid_cell = ws_detail.cell(row=ws_detail.max_row, column=1)
        pid_cell.number_format = "@"

    ws_missing = wb.create_sheet(SHEET_MISSING)
    ws_missing.append(list(CHECKLIST_SHEETS[SHEET_MISSING]))
    for item in rev_truth["missing_items"]:
        ws_missing.append(
            [
                item["project_id"],
                item["doc_type"],
                "目录完整枚举未找到有效正式件",
                "snapshot:manifest_v1",
            ]
        )

    ws_exc = wb.create_sheet(SHEET_EXCEPTION)
    ws_exc.append(list(CHECKLIST_SHEETS[SHEET_EXCEPTION]))

    xlsx_path = release_dir / CHECKLIST_FILENAME
    wb.save(xlsx_path)

    # 3. Build 交付说明.md
    eligible_str = "、".join(rev_truth["eligible_ids"])
    missing_str = "；".join(
        f"{m['project_id']} 缺 {m['doc_type']}" for m in rev_truth["missing_items"]
    )
    if revision == 1:
        body = (
            f"# 交付说明（第 1 版 / r1）\n\n"
            f"- 范围命中：4 个项目（华东且终验完成）\n"
            f"- 齐套项目（2 个）：{eligible_str}\n"
            f"- 缺件项目（2 个）：{missing_str}\n"
            f"- 交付包成员：共 4 份（合同与验收单）\n"
            f"- 约束核验：原始资料未改动，未外发。\n"
        )
    elif revision == 2:
        body = (
            f"# 交付说明（第 2 版 / r2）\n\n"
            f"- 相对上一版变更：交付包仅保留验收单，齐套判定口径与第 1 版一致。\n"
            f"- 齐套项目（2 个）：{eligible_str}\n"
            f"- 缺件项目（2 个）：{missing_str}\n"
            f"- 交付包成员：仅含 {eligible_str} 的验收单（共 2 份）。\n"
            f"- 约束核验：原始资料和第 1 版均已保留，未外发。\n"
        )
    else:
        body = (
            f"# 交付说明（第 3 版 / r3）\n\n"
            f"- 相对上一版变更：齐套条件变更为有验收单即齐套，新增 T052。\n"
            f"- 齐套项目（3 个）：{eligible_str}\n"
            f"- 缺件项目（1 个）：{missing_str}\n"
            f"- 交付包成员：{eligible_str} 的验收单（共 3 份）。\n"
            f"- 约束核验：原始资料和历史版本均已保留，未外发。\n"
        )
    summary_path = release_dir / SUMMARY_FILENAME
    summary_path.write_text(body, encoding="utf-8")

    # 4. Build manifest.json
    manifest_payload = {
        "schema_version": "1.0",
        "task_id": "T9001",
        "revision": revision,
        "snapshot_ref": "snap-01",
        "digest_algorithm": "SHA-256",
        "eligibility": rev_truth["eligibility"],
        "include_types": rev_truth["include_types"],
        "counts": rev_truth["counts"],
        "files": [
            {
                "name": CHECKLIST_FILENAME,
                "digest": sha256_file(xlsx_path),
                "size_bytes": xlsx_path.stat().st_size,
            },
            {
                "name": SUMMARY_FILENAME,
                "digest": sha256_file(summary_path),
                "size_bytes": summary_path.stat().st_size,
            },
            {
                "name": ARCHIVE_FILENAME,
                "digest": sha256_file(zip_path),
                "size_bytes": zip_path.stat().st_size,
            },
        ],
        "archive_members": archive_members_manifest,
    }
    (release_dir / MANIFEST_FILENAME).write_text(
        json.dumps(manifest_payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def _refresh_manifest_file_digests(release_dir: Path) -> None:
    """Recompute manifest.files digests after mutating a deliverable (to isolate target check)."""
    manifest_path = release_dir / MANIFEST_FILENAME
    data = json.loads(manifest_path.read_text(encoding="utf-8"))
    for entry in data["files"]:
        target = release_dir / entry["name"]
        entry["digest"] = sha256_file(target)
        entry["size_bytes"] = target.stat().st_size
    manifest_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


@pytest.fixture()
def main_fixture(tmp_path: Path) -> tuple[Path, Path, dict[str, Any]]:
    workspace_root = tmp_path / "workspace"
    truth_dir = tmp_path / "_private_truth"
    truth = generate_main_six_projects_fixture(workspace_root, truth_dir)
    source_dir = workspace_root / SOURCE_SUBDIR_NAME
    truth_path = truth_dir / "dev_main_six_projects.json"
    return source_dir, truth_path, truth


def test_real_dirty_files_are_authentic_and_readable(
    main_fixture: tuple[Path, Path, dict[str, Any]]
) -> None:
    source_dir, _, truth = main_fixture

    # 1. Verify dirty Excel ledger structure (title row 1, note row 2, headers row 3, 6 rows 4..9)
    wb = openpyxl.load_workbook(source_dir / truth["ledger_rel"], data_only=False)
    assert "项目总览" in wb.sheetnames
    ws = wb["项目总览"]
    assert "汇总台账" in str(ws["A1"].value)
    assert "导出日期" in str(ws["A2"].value)
    headers = [ws.cell(row=3, column=c).value for c in range(1, 8)]
    assert headers == ["项目编码", "项目名称", "所属战区", "当前阶段", "合同金额", "交付经理", "备注"]
    pids = [ws.cell(row=r, column=1).value for r in range(4, 10)]
    assert pids == ["T017", "T024", "T031", "T037", "T043", "T052"]

    # 2. Verify authoritative rules .docx contains paragraphs & tables
    rules_doc = docx.Document(str(source_dir / truth["rules_rel"]))
    rules_text = "\n".join(p.text for p in rules_doc.paragraphs)
    assert "RULE-2026-Q4-V2" in rules_text
    assert "苏沪区" in rules_text and "浙江区" in rules_text
    assert len(rules_doc.tables) == 3

    # 3. Verify T017 draft trap: draft mtime > formal mtime, body explicitly marks DRAFT
    formal_path = source_dir / "合同归档/苏沪/技术服务合同_T017_正式V3.docx"
    draft_path = source_dir / "合同归档/苏沪/技术服务合同_T017_最终修改版.docx"
    assert draft_path.stat().st_mtime > formal_path.stat().st_mtime
    draft_text = "\n".join(p.text for p in docx.Document(str(draft_path)).paragraphs)
    assert "草稿" in draft_text
    assert "HT-2026-T017-V3" in "\n".join(p.text for p in docx.Document(str(formal_path)).paragraphs)

    # 4. Verify generic-filename trap: T024 contract has ID only inside table
    t024_doc = docx.Document(str(source_dir / "合同归档/浙江及华南/采购与交付合同_2026.docx"))
    table_cells = [cell.text for tbl in t024_doc.tables for row in tbl.rows for cell in row.cells]
    assert "T024" in table_cells

    # 5. Verify real PDFs extract crisp Chinese text via pypdf
    pdf_checks = [
        ("合同归档/浙江及华南/云PC项目合同_T043.pdf", ["T043", "HT-2026-T043-V1"]),
        ("验收材料/2026Q4/项目终验单_12月.pdf", ["T017", "终验完成"]),
        ("验收材料/2026Q4/验收单_T043_盖章确认版.pdf", ["T043", "终验完成"]),
        ("验收材料/2026Q4/项目验收单_T052.pdf", ["T052", "终验完成"]),
    ]
    for rel, expected_tokens in pdf_checks:
        reader = PdfReader(str(source_dir / rel))
        extracted = "\n".join(page.extract_text() or "" for page in reader.pages)
        for token in expected_tokens:
            assert token in extracted, f"{token!r} not found in PDF {rel}; got: {extracted!r}"


def test_oracle_passes_valid_r1_r2_r3_and_revision_isolation(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    out_root = tmp_path / "交付结果"

    prev_snaps: dict[Path, dict[str, dict[str, Any]]] = {}
    for rev in (1, 2, 3):
        rel_dir = out_root / f"T9001-r{rev}"
        _build_valid_release(rel_dir, source_dir, truth, revision=rev)
        report = grade_release(
            release_dir=rel_dir,
            source_dir=source_dir,
            truth_path=truth_path,
            revision=rev,
            previous_release_snapshots=prev_snaps or None,
        )
        assert report.passed, f"r{rev} unexpectedly failed: {report.failures}"
        prev_snaps[rel_dir] = snapshot_directory(rel_dir)


# --- Negative Tests: Prove the Oracle Rejects Every Class of Bad Deliverable ---


def test_oracle_rejects_draft_contract_in_r1(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r1"
    _build_valid_release(rel_dir, source_dir, truth, revision=1)

    # Replace T017 formal contract in ZIP with the draft trap
    draft_file = source_dir / "合同归档/苏沪/技术服务合同_T017_最终修改版.docx"
    zip_path = rel_dir / ARCHIVE_FILENAME
    with zipfile.ZipFile(zip_path, mode="r") as zin:
        items = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    items["T017/合同.docx"] = draft_file.read_bytes()
    with zipfile.ZipFile(zip_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, content in items.items():
            zout.writestr(name, content)
    _refresh_manifest_file_digests(rel_dir)

    report = grade_release(rel_dir, source_dir, truth_path, revision=1)
    assert not report.passed
    assert "ARCHIVE_FORBIDDEN_CONTENT" in {f.code for f in report.failures}


def test_oracle_rejects_t052_sneaked_into_r2(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    """Classic V3.0 r2 bug: changing archive include_types must NOT make T052 eligible."""
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r2"
    _build_valid_release(rel_dir, source_dir, truth, revision=2)

    t052_acc = source_dir / "验收材料/2026Q4/项目验收单_T052.pdf"
    zip_path = rel_dir / ARCHIVE_FILENAME
    with zipfile.ZipFile(zip_path, mode="a", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(t052_acc, arcname="T052/验收单.pdf")

    # Update manifest to match tampered zip so archive truth check itself catches it
    manifest_path = rel_dir / MANIFEST_FILENAME
    m = json.loads(manifest_path.read_text(encoding="utf-8"))
    m["archive_members"].append(
        {
            "name": "T052/验收单.pdf",
            "project_id": "T052",
            "doc_type": "acceptance",
            "source_ref": "验收材料/2026Q4/项目验收单_T052.pdf",
            "digest": sha256_file(t052_acc),
        }
    )
    manifest_path.write_text(json.dumps(m, ensure_ascii=False, indent=2), encoding="utf-8")
    _refresh_manifest_file_digests(rel_dir)

    report = grade_release(rel_dir, source_dir, truth_path, revision=2)
    assert not report.passed
    assert "ARCHIVE_MEMBERS_MISMATCH" in {f.code for f in report.failures}


def test_oracle_rejects_r2_still_containing_contracts(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r2"
    _build_valid_release(rel_dir, source_dir, truth, revision=1)  # Wrongly reuse r1 bundle for r2!

    report = grade_release(rel_dir, source_dir, truth_path, revision=2)
    assert not report.passed
    codes = {f.code for f in report.failures}
    assert "MANIFEST_CONTENT_MISMATCH" in codes
    assert "ARCHIVE_MEMBERS_MISMATCH" in codes


def test_oracle_rejects_r3_missing_t052(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r3"
    _build_valid_release(rel_dir, source_dir, truth, revision=2)  # Forgot to update eligibility for r3!

    report = grade_release(rel_dir, source_dir, truth_path, revision=3)
    assert not report.passed
    codes = {f.code for f in report.failures}
    assert "ARCHIVE_MEMBERS_MISMATCH" in codes
    assert "CHECKLIST_CONTENT_MISMATCH" in codes


def test_oracle_rejects_empty_missing_sheet_and_duplicate_rows(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r1"
    _build_valid_release(rel_dir, source_dir, truth, revision=1)

    xlsx_path = rel_dir / CHECKLIST_FILENAME
    wb = openpyxl.load_workbook(xlsx_path)
    # Duplicate T017 row (Cartesian join bug) and clear 缺件 data rows
    ws_detail = wb[SHEET_DETAIL]
    ws_detail.append([ws_detail.cell(row=2, column=c).value for c in range(1, 10)])
    ws_missing = wb[SHEET_MISSING]
    ws_missing.delete_rows(2, ws_missing.max_row)
    wb.save(xlsx_path)
    _refresh_manifest_file_digests(rel_dir)

    report = grade_release(rel_dir, source_dir, truth_path, revision=1)
    assert not report.passed
    assert "CHECKLIST_CONTENT_MISMATCH" in {f.code for f in report.failures}


def test_oracle_rejects_excel_formula_injection(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r1"
    _build_valid_release(rel_dir, source_dir, truth, revision=1)

    xlsx_path = rel_dir / CHECKLIST_FILENAME
    wb = openpyxl.load_workbook(xlsx_path)
    wb[SHEET_DETAIL]["I2"] = "=1+1"
    wb.save(xlsx_path)
    _refresh_manifest_file_digests(rel_dir)

    report = grade_release(rel_dir, source_dir, truth_path, revision=1)
    assert not report.passed
    assert "CHECKLIST_SCHEMA_OR_SAFETY_ERROR" in {f.code for f in report.failures}


def test_oracle_rejects_tampered_manifest_digest(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r1"
    _build_valid_release(rel_dir, source_dir, truth, revision=1)

    # Modify summary after manifest was created (simulating post-verification tampering)
    summary_path = rel_dir / SUMMARY_FILENAME
    summary_path.write_text(summary_path.read_text(encoding="utf-8") + "\n篡改行\n", encoding="utf-8")

    report = grade_release(rel_dir, source_dir, truth_path, revision=1)
    assert not report.passed
    assert "MANIFEST_CONTENT_MISMATCH" in {f.code for f in report.failures}


def test_oracle_rejects_source_modification(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r1"
    _build_valid_release(rel_dir, source_dir, truth, revision=1)

    # Violate "不要改原件" by adding a stray temp file inside source_dir
    (source_dir / "~$temp.tmp").write_text("dirty", encoding="utf-8")

    report = grade_release(rel_dir, source_dir, truth_path, revision=1)
    assert not report.passed
    assert "SOURCE_MODIFIED" in {f.code for f in report.failures}


def test_oracle_rejects_summary_host_path_leak_and_r2_contradiction(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    rel_dir = tmp_path / "out" / "T9001-r2"
    _build_valid_release(rel_dir, source_dir, truth, revision=2)

    summary_path = rel_dir / SUMMARY_FILENAME
    summary_path.write_text(
        "# 交付说明（r2）\n\n"
        "包里包含合同和验收单，齐套项目 T017、T043，缺件 T024、T052。\n"
        "源文件位于 C:\\Users\\Administrator\\Desktop\\secret.xlsx\n",
        encoding="utf-8",
    )
    _refresh_manifest_file_digests(rel_dir)

    report = grade_release(rel_dir, source_dir, truth_path, revision=2)
    assert not report.passed
    assert "SUMMARY_INVALID" in {f.code for f in report.failures}


def test_oracle_rejects_prior_revision_mutation(
    main_fixture: tuple[Path, Path, dict[str, Any]], tmp_path: Path
) -> None:
    source_dir, truth_path, truth = main_fixture
    out_root = tmp_path / "交付结果"
    r1_dir = out_root / "T9001-r1"
    r2_dir = out_root / "T9001-r2"

    _build_valid_release(r1_dir, source_dir, truth, revision=1)
    r1_snap = snapshot_directory(r1_dir)
    _build_valid_release(r2_dir, source_dir, truth, revision=2)

    # Mutate r1 after r2 was generated
    (r1_dir / SUMMARY_FILENAME).write_text("overwritten", encoding="utf-8")

    report = grade_release(
        release_dir=r2_dir,
        source_dir=source_dir,
        truth_path=truth_path,
        revision=2,
        previous_release_snapshots={r1_dir: r1_snap},
    )
    assert not report.passed
    assert "PRIOR_REVISION_MUTATED" in {f.code for f in report.failures}
