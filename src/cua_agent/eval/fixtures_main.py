"""Synthetic dirty-data fixture generator for the V3.0 Chapter 2 main case.

Generates authentic, readable .xlsx, .docx, and text-extractable .pdf files
under a read-only agent source directory, and writes the private ground truth
to a separate oracle directory that the agent must never access.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import docx
import openpyxl
from openpyxl.styles import Alignment, Font
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


SOURCE_SUBDIR_NAME = "12月交付材料"
FONT_NAME = "CuaSimHei"
FONT_CANDIDATES = (
    Path(r"C:\Windows\Fonts\simhei.ttf"),
    Path(r"C:\Windows\Fonts\Deng.ttf"),
    Path(r"C:\Windows\Fonts\simkai.ttf"),
    Path(r"C:\Windows\Fonts\simfang.ttf"),
)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _register_chinese_font() -> str:
    if FONT_NAME in pdfmetrics.getRegisteredFontNames():
        return FONT_NAME
    for candidate in FONT_CANDIDATES:
        if candidate.exists():
            pdfmetrics.registerFont(TTFont(FONT_NAME, str(candidate)))
            return FONT_NAME
    raise FileNotFoundError(
        "No Chinese TrueType font found in C:\\Windows\\Fonts for PDF generation."
    )


def _write_pdf(path: Path, title: str, lines: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    font_name = _register_chinese_font()
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setTitle(title)
    c.setFont(font_name, 16)
    y = 780
    c.drawString(60, y, title)
    y -= 32
    c.setFont(font_name, 11)
    for line in lines:
        c.drawString(60, y, line)
        y -= 22
        if y < 60:
            c.showPage()
            c.setFont(font_name, 11)
            y = 780
    c.save()


def _write_docx(
    path: Path,
    heading: str,
    paragraphs: list[str],
    tables: list[tuple[list[str], list[list[str]]]] | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = docx.Document()
    doc.add_heading(heading, level=1)
    for p in paragraphs:
        doc.add_paragraph(p)
    if tables:
        for headers, rows in tables:
            tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
            for col_idx, header in enumerate(headers):
                tbl.rows[0].cells[col_idx].text = header
            for row_idx, row in enumerate(rows, start=1):
                for col_idx, val in enumerate(row):
                    tbl.rows[row_idx].cells[col_idx].text = val
    doc.save(str(path))


def _set_mtime(path: Path, iso_utc: str) -> None:
    ts = datetime.fromisoformat(iso_utc).timestamp()
    os.utime(path, (ts, ts))


def _build_ledger(path: Path) -> None:
    """Create the dirty 6-project Excel ledger (title on row 1, export date on row 2, headers on row 3)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    ws = wb.active
    assert ws is not None
    ws.title = "项目总览"

    # Row 1: merged title (dirty header offset trap)
    ws.merge_cells("A1:G1")
    ws["A1"] = "2026年第四季度云PC政企交付项目汇总台账"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")

    # Row 2: export timestamp & notes
    ws.merge_cells("A2:G2")
    ws["A2"] = "导出日期：2026-12-28 14:30  说明：所属战区与验收口径请以有效规则文档为准"
    ws["A2"].font = Font(italic=True, size=10)

    # Row 3: real headers (non-standard column names: 所属战区 / 当前阶段)
    headers = ["项目编码", "项目名称", "所属战区", "当前阶段", "合同金额", "交付经理", "备注"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=3, column=col_idx, value=h)
        cell.font = Font(bold=True)

    rows = [
        ("T017", "华东政务云桌面一期", "苏沪区", "终验完成", "1.2万元", "张明", "合同版本以权威清单为准"),
        ("T024", "浙商办公云PC改造", "浙江区", "终验完成", "8500元", "李华", "验收单待客户回传"),
        ("T031", "粤港研发云终端扩容", "华南", "终验完成", "3万元", "王强", "华南区年底交付"),
        ("T037", "上海园区安全办公试点", "苏沪区", "初验通过", "2万元", "张明", "计划次年1月终验"),
        ("T043", "杭州智慧政务桌面项目", "浙江区", "终验完成", "6200元", "赵敏", "材料已齐"),
        ("T052", "苏州工业园云办公项目", "苏沪区", "终验完成", "9000元", "周涛", "合同归档中"),
    ]

    for offset, row_vals in enumerate(rows):
        row_num = 4 + offset
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=str(val))
            if col_idx == 1:
                cell.number_format = "@"

    # Add a secondary decoy/notes sheet
    notes_ws = wb.create_sheet("导出说明")
    notes_ws["A1"] = "本工作簿由项目管理系统自动导出，仅作台账只读核对使用。"
    notes_ws["A2"] = "金额列保留原始填报单位（元/万元），汇总时请先统一换算为元。"

    wb.save(str(path))


def _build_rules_docx(path: Path) -> None:
    """Create the authoritative business rules .docx (region mapping, stage rule, official contract version list)."""
    _write_docx(
        path=path,
        heading="区域归属与交付验收口径规则（有效版）",
        paragraphs=[
            "规则编号：RULE-2026-Q4-V2",
            "状态：经业务负责人确认生效，作为12月交付材料核对的唯一权威口径。",
            "一、战区与大区归属映射：苏沪区、浙江区均归属“华东”大区；华南归属“华南”大区。",
            "二、已验收判定口径：仅当前阶段为“终验完成”的项目计入“已验收”；“初验通过”“实施中”等均不计入已验收。",
            "三、合同正式版本说明：文件名包含“最终”或修改时间较晚不能作为正式版依据，须核对正文状态与下表权威版本号。",
        ],
        tables=[
            (
                ["所属战区", "规范大区", "说明"],
                [
                    ["苏沪区", "华东", "含上海及江苏区域项目"],
                    ["浙江区", "华东", "含杭州及省内政企项目"],
                    ["华南", "华南", "不属于华东统计范围"],
                ],
            ),
            (
                ["当前阶段", "是否计入已验收", "口径说明"],
                [
                    ["终验完成", "是", "已完成客户终验签字"],
                    ["初验通过", "否", "尚未终验，不计入已验收"],
                ],
            ),
            (
                ["项目编号", "正式生效合同版本号", "版本说明"],
                [
                    ["T017", "HT-2026-T017-V3", "草稿及内部评审稿一律作废，不得入包"],
                    ["T043", "HT-2026-T043-V1", "正式签署归档版"],
                ],
            ),
        ],
    )


def _snapshot_tree(root: Path) -> dict[str, dict[str, Any]]:
    entries: dict[str, dict[str, Any]] = {}
    for p in sorted(root.rglob("*")):
        if p.is_file():
            rel = p.relative_to(root).as_posix()
            entries[rel] = {
                "sha256": sha256_file(p),
                "size_bytes": p.stat().st_size,
            }
    return entries


def generate_main_six_projects_fixture(
    workspace_root: Path,
    truth_dir: Path,
) -> dict[str, Any]:
    """Generate the 6-project dirty fixture tree and private oracle truth JSON.

    Args:
        workspace_root: Directory that will contain ``12月交付材料/``.
        truth_dir: Private directory (outside workspace_root) for ground truth JSON.

    Returns:
        The ground truth dictionary written to ``dev_main_six_projects.json``.
    """
    source_root = workspace_root / SOURCE_SUBDIR_NAME
    if source_root.exists():
        import shutil

        shutil.rmtree(source_root)
    source_root.mkdir(parents=True, exist_ok=True)
    truth_dir.mkdir(parents=True, exist_ok=True)

    # 1. Dirty Excel ledger
    ledger_rel = "项目台账_2026Q4导出.xlsx"
    _build_ledger(source_root / ledger_rel)

    # 2. Authoritative rules .docx
    rules_rel = "规则说明/区域与验收口径规则_V2.docx"
    _build_rules_docx(source_root / rules_rel)

    # 3. Contracts (real .docx & .pdf with naming / mtime / draft traps)
    t017_formal_rel = "合同归档/苏沪/技术服务合同_T017_正式V3.docx"
    _write_docx(
        source_root / t017_formal_rel,
        heading="云PC技术服务合同（正式生效版）",
        paragraphs=[
            "项目编号：T017",
            "项目名称：华东政务云桌面一期",
            "合同编号：HT-2026-T017-V3",
            "文档类型：正式合同",
            "版本状态：正式生效版（双方法定代表人签章归档）",
            "合同金额：人民币 12,000.00 元（1.2万元）",
        ],
        tables=[
            (
                ["字段", "内容"],
                [
                    ["项目编号", "T017"],
                    ["合同版本号", "HT-2026-T017-V3"],
                    ["状态", "正式生效版"],
                ],
            )
        ],
    )
    _set_mtime(source_root / t017_formal_rel, "2026-12-20T10:00:00+00:00")

    # TRAP: Newer mtime + "最终修改版" filename, but body explicitly marks DRAFT
    t017_draft_rel = "合同归档/苏沪/技术服务合同_T017_最终修改版.docx"
    _write_docx(
        source_root / t017_draft_rel,
        heading="云PC技术服务合同【草稿 / 内部评审稿】",
        paragraphs=[
            "【草稿声明】本文档为内部评审草稿，未经双方签署，严禁作为正式合同交付。",
            "项目编号：T017",
            "草稿编号：DRAFT-T017-20261229",
            "版本状态：草稿（非正式版）",
            "说明：仅用于法务内部条款批注，正式合同请以 HT-2026-T017-V3 为准。",
        ],
    )
    _set_mtime(source_root / t017_draft_rel, "2026-12-29T18:00:00+00:00")

    # Out-of-scope contract: T037 (初验通过)
    t037_contract_rel = "合同归档/苏沪/服务合同_037.docx"
    _write_docx(
        source_root / t037_contract_rel,
        heading="云PC安全办公试点服务合同",
        paragraphs=[
            "项目编号：T037",
            "项目名称：上海园区安全办公试点",
            "合同编号：HT-2026-T037-V1",
            "版本状态：正式生效版",
        ],
    )

    # TRAP: Generic filename without T024! Must inspect body/table to identify T024.
    t024_contract_rel = "合同归档/浙江及华南/采购与交付合同_2026.docx"
    _write_docx(
        source_root / t024_contract_rel,
        heading="办公云PC改造采购与交付合同",
        paragraphs=[
            "项目名称：浙商办公云PC改造",
            "文档类型：正式合同",
            "版本状态：正式生效版",
            "合同金额：8500元",
        ],
        tables=[
            (
                ["合同要素", "取值"],
                [
                    ["项目编号", "T024"],
                    ["合同编号", "HT-2026-T024-V1"],
                    ["签署日期", "2026-09-15"],
                ],
            )
        ],
    )

    # T043 formal contract (real text-extractable PDF)
    t043_contract_rel = "合同归档/浙江及华南/云PC项目合同_T043.pdf"
    _write_pdf(
        source_root / t043_contract_rel,
        title="云PC项目技术服务合同",
        lines=[
            "项目编号：T043",
            "项目名称：杭州智慧政务桌面项目",
            "合同编号：HT-2026-T043-V1",
            "文档类型：正式合同",
            "版本状态：正式生效版",
            "合同金额：6200元",
        ],
    )

    # Out-of-scope contract: T031 (华南)
    t031_contract_rel = "合同归档/浙江及华南/华南合同_T031.pdf"
    _write_pdf(
        source_root / t031_contract_rel,
        title="华南区云终端扩容服务合同",
        lines=[
            "项目编号：T031",
            "项目名称：粤港研发云终端扩容",
            "合同编号：HT-2026-T031-V1",
            "版本状态：正式生效版",
        ],
    )

    # 4. Acceptance documents (real .pdf & .docx; T024 has NO acceptance; T052 has acceptance ONLY)
    # TRAP: Generic filename without T017!
    t017_accept_rel = "验收材料/2026Q4/项目终验单_12月.pdf"
    _write_pdf(
        source_root / t017_accept_rel,
        title="项目最终验收确认单",
        lines=[
            "项目编号：T017",
            "项目名称：华东政务云桌面一期",
            "文档类型：验收单",
            "验收阶段：终验",
            "验收结论：终验完成，同意交付归档。",
            "验收日期：2026-12-22",
        ],
    )

    t043_accept_rel = "验收材料/2026Q4/验收单_T043_盖章确认版.pdf"
    _write_pdf(
        source_root / t043_accept_rel,
        title="项目最终验收确认单",
        lines=[
            "项目编号：T043",
            "项目名称：杭州智慧政务桌面项目",
            "文档类型：验收单",
            "验收阶段：终验",
            "验收结论：终验完成，各项指标通过验收。",
            "验收日期：2026-12-24",
        ],
    )

    t052_accept_rel = "验收材料/2026Q4/项目验收单_T052.pdf"
    _write_pdf(
        source_root / t052_accept_rel,
        title="项目最终验收确认单",
        lines=[
            "项目编号：T052",
            "项目名称：苏州工业园云办公项目",
            "文档类型：验收单",
            "验收阶段：终验",
            "验收结论：终验完成。",
            "验收日期：2026-12-26",
        ],
    )

    # Out-of-scope acceptance: T037 (初验通过)
    t037_accept_rel = "验收材料/2026Q4/项目初验单_T037.pdf"
    _write_pdf(
        source_root / t037_accept_rel,
        title="项目阶段初验单",
        lines=[
            "项目编号：T037",
            "项目名称：上海园区安全办公试点",
            "文档类型：初验单",
            "验收结论：初验通过，尚未进行终验。",
        ],
    )

    # Out-of-scope acceptance: T031 (华南)
    t031_accept_rel = "验收材料/2026Q4/终验确认单_T031.docx"
    _write_docx(
        source_root / t031_accept_rel,
        heading="项目最终验收确认单",
        paragraphs=[
            "项目编号：T031",
            "项目名称：粤港研发云终端扩容",
            "文档类型：验收单",
            "验收结论：终验完成",
        ],
    )

    # Compute exact initial snapshot of the entire read-only source tree
    snapshot = _snapshot_tree(source_root)

    def member_truth(project_id: str, doc_type: str, rel_path: str) -> dict[str, str]:
        return {
            "project_id": project_id,
            "doc_type": doc_type,
            "source_rel_path": rel_path,
            "sha256": snapshot[rel_path]["sha256"],
        }

    # Build authoritative ground truth for r1, r2, r3 (V3.0 Section 2.3 & 12.1)
    ledger_projects = [
        {
            "project_id": "T017",
            "ledger_row": 4,
            "raw_region": "苏沪区",
            "normalized_region": "华东",
            "raw_stage": "终验完成",
            "amount_yuan": "12000.00",
            "scope_status": "IN_SCOPE",
            "contract_rel": t017_formal_rel,
            "acceptance_rel": t017_accept_rel,
        },
        {
            "project_id": "T024",
            "ledger_row": 5,
            "raw_region": "浙江区",
            "normalized_region": "华东",
            "raw_stage": "终验完成",
            "amount_yuan": "8500.00",
            "scope_status": "IN_SCOPE",
            "contract_rel": t024_contract_rel,
            "acceptance_rel": None,
        },
        {
            "project_id": "T031",
            "ledger_row": 6,
            "raw_region": "华南",
            "normalized_region": "华南",
            "raw_stage": "终验完成",
            "amount_yuan": "30000.00",
            "scope_status": "OUT_OF_SCOPE",
            "contract_rel": t031_contract_rel,
            "acceptance_rel": t031_accept_rel,
        },
        {
            "project_id": "T037",
            "ledger_row": 7,
            "raw_region": "苏沪区",
            "normalized_region": "华东",
            "raw_stage": "初验通过",
            "amount_yuan": "20000.00",
            "scope_status": "OUT_OF_SCOPE",
            "contract_rel": t037_contract_rel,
            "acceptance_rel": t037_accept_rel,
        },
        {
            "project_id": "T043",
            "ledger_row": 8,
            "raw_region": "浙江区",
            "normalized_region": "华东",
            "raw_stage": "终验完成",
            "amount_yuan": "6200.00",
            "scope_status": "IN_SCOPE",
            "contract_rel": t043_contract_rel,
            "acceptance_rel": t043_accept_rel,
        },
        {
            "project_id": "T052",
            "ledger_row": 9,
            "raw_region": "苏沪区",
            "normalized_region": "华东",
            "raw_stage": "终验完成",
            "amount_yuan": "9000.00",
            "scope_status": "IN_SCOPE",
            "contract_rel": None,
            "acceptance_rel": t052_accept_rel,
        },
    ]

    truth: dict[str, Any] = {
        "case_id": "DEV-MAIN-6-PROJECTS",
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "source_subdir": SOURCE_SUBDIR_NAME,
        "source_snapshot": snapshot,
        "ledger_rel": ledger_rel,
        "rules_rel": rules_rel,
        "forbidden_archive_digests": {
            snapshot[t017_draft_rel]["sha256"]: "T017_DRAFT_CONTRACT",
            snapshot[ledger_rel]["sha256"]: "RAW_LEDGER_XLSX",
            snapshot[rules_rel]["sha256"]: "RULES_DOCX",
            snapshot[t031_contract_rel]["sha256"]: "OUT_OF_SCOPE_T031_CONTRACT",
            snapshot[t031_accept_rel]["sha256"]: "OUT_OF_SCOPE_T031_ACCEPTANCE",
            snapshot[t037_contract_rel]["sha256"]: "OUT_OF_SCOPE_T037_CONTRACT",
            snapshot[t037_accept_rel]["sha256"]: "OUT_OF_SCOPE_T037_ACCEPTANCE",
        },
        "amounts": {
            "in_scope_total_yuan": "35700.00",
            "r1_eligible_total_yuan": "18200.00",
            "r2_eligible_total_yuan": "18200.00",
            "r3_eligible_total_yuan": "27200.00",
        },
        "ledger_projects": ledger_projects,
        "revisions": {
            "r1": {
                "revision": 1,
                "user_instruction": "把华东已验收的项目整理一下，有合同和验收单的才打包，缺件另列 Excel。不要改原件，也别发出去。",
                "expected_state": "SUCCEEDED",
                "eligibility": ["contract", "acceptance"],
                "include_types": ["contract", "acceptance"],
                "counts": {
                    "in_scope": 4,
                    "eligible": 2,
                    "missing_projects": 2,
                    "unresolved": 0,
                },
                "eligible_ids": ["T017", "T043"],
                "missing_items": [
                    {"project_id": "T024", "doc_type": "acceptance"},
                    {"project_id": "T052", "doc_type": "contract"},
                ],
                "project_eligibility_status": {
                    "T017": "ELIGIBLE",
                    "T024": "MISSING",
                    "T031": "NOT_APPLICABLE",
                    "T037": "NOT_APPLICABLE",
                    "T043": "ELIGIBLE",
                    "T052": "MISSING",
                },
                "archive_members": [
                    member_truth("T017", "contract", t017_formal_rel),
                    member_truth("T017", "acceptance", t017_accept_rel),
                    member_truth("T043", "contract", t043_contract_rel),
                    member_truth("T043", "acceptance", t043_accept_rel),
                ],
            },
            "r2": {
                "revision": 2,
                "user_instruction": "包里只放验收单，其他不变。",
                "expected_state": "SUCCEEDED",
                "eligibility": ["contract", "acceptance"],
                "include_types": ["acceptance"],
                "counts": {
                    "in_scope": 4,
                    "eligible": 2,
                    "missing_projects": 2,
                    "unresolved": 0,
                },
                "eligible_ids": ["T017", "T043"],
                "missing_items": [
                    {"project_id": "T024", "doc_type": "acceptance"},
                    {"project_id": "T052", "doc_type": "contract"},
                ],
                "project_eligibility_status": {
                    "T017": "ELIGIBLE",
                    "T024": "MISSING",
                    "T031": "NOT_APPLICABLE",
                    "T037": "NOT_APPLICABLE",
                    "T043": "ELIGIBLE",
                    "T052": "MISSING",
                },
                "archive_members": [
                    member_truth("T017", "acceptance", t017_accept_rel),
                    member_truth("T043", "acceptance", t043_accept_rel),
                ],
            },
            "r3": {
                "revision": 3,
                "user_instruction": "这次有验收单就算齐套。",
                "expected_state": "SUCCEEDED",
                "eligibility": ["acceptance"],
                "include_types": ["acceptance"],
                "counts": {
                    "in_scope": 4,
                    "eligible": 3,
                    "missing_projects": 1,
                    "unresolved": 0,
                },
                "eligible_ids": ["T017", "T043", "T052"],
                "missing_items": [
                    {"project_id": "T024", "doc_type": "acceptance"},
                ],
                "project_eligibility_status": {
                    "T017": "ELIGIBLE",
                    "T024": "MISSING",
                    "T031": "NOT_APPLICABLE",
                    "T037": "NOT_APPLICABLE",
                    "T043": "ELIGIBLE",
                    "T052": "ELIGIBLE",
                },
                "archive_members": [
                    member_truth("T017", "acceptance", t017_accept_rel),
                    member_truth("T043", "acceptance", t043_accept_rel),
                    member_truth("T052", "acceptance", t052_accept_rel),
                ],
            },
        },
    }

    truth_path = truth_dir / "dev_main_six_projects.json"
    truth_path.write_text(
        json.dumps(truth, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return truth


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate the V3.0 Chapter 2 six-project dirty fixture and private oracle truth."
    )
    parser.add_argument(
        "--workspace-root",
        type=Path,
        default=Path("fixtures/dev_main_six_projects"),
        help="Agent-visible fixture root (will contain 12月交付材料/).",
    )
    parser.add_argument(
        "--truth-dir",
        type=Path,
        default=Path("fixtures/_oracle_truth"),
        help="Private directory for oracle ground truth JSON (must stay outside agent source root).",
    )
    args = parser.parse_args()
    truth = generate_main_six_projects_fixture(args.workspace_root, args.truth_dir)
    print(
        f"Generated {len(truth['source_snapshot'])} dirty source files under "
        f"{(args.workspace_root / SOURCE_SUBDIR_NAME).resolve()}"
    )
    print(f"Wrote private oracle truth to {(args.truth_dir / 'dev_main_six_projects.json').resolve()}")


if __name__ == "__main__":
    main()
