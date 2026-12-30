"""Day 3 verification: dirty Excel/Word/PDF parsers, batch docs.match, and hardened DuckDB/sqlglot engine."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import docx
import openpyxl
import pytest
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

from cua_agent.core.contracts import ErrorCode
from cua_agent.eval.fixtures_main import (
    SOURCE_SUBDIR_NAME,
    generate_main_six_projects_fixture,
)
from cua_agent.tools.files import AuthorizedRoot, SnapshotManager
from cua_agent.tools.office import (
    extract_rules_from_docx,
    inspect_workbook,
    match_documents,
    normalize_amount_yuan,
    read_document,
)
from cua_agent.tools.query import ControlledQueryEngine, QueryRejectedError


def _create_blank_scanned_pdf(path: Path) -> None:
    """Create a valid PDF page with zero extractable text (simulating a scanned image PDF)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    c = canvas.Canvas(str(path), pagesize=A4)
    c.rect(100, 500, 200, 100, stroke=1, fill=0)
    c.save()


def test_dirty_excel_and_rules_docx_and_batch_match_on_main_fixture(tmp_path: Path) -> None:
    workspace = tmp_path / "ws"
    truth_dir = tmp_path / "truth"
    truth = generate_main_six_projects_fixture(workspace, truth_dir)
    source_dir = workspace / SOURCE_SUBDIR_NAME

    snap = SnapshotManager().create_snapshot(
        AuthorizedRoot(source_dir), tmp_path / "snap-1", "snap-1", fail_on_file_error=True
    )

    # 1. Inspect dirty Excel ledger -> auto-detects row 3 as header, preserves rows 4..9
    ledger = inspect_workbook(snap, truth["ledger_rel"])
    assert ledger["header_row"] == 3
    assert ledger["columns"] == ["项目编码", "项目名称", "所属战区", "当前阶段", "合同金额", "交付经理", "备注"]
    assert ledger["row_count"] == 6
    assert [r["_orig_row"] for r in ledger["records"]] == [4, 5, 6, 7, 8, 9]
    assert [r["项目编码"] for r in ledger["records"]] == ["T017", "T024", "T031", "T037", "T043", "T052"]

    # Mixed-unit deterministic amount normalization
    in_scope_sum = sum(
        normalize_amount_yuan(r["合同金额"]) or Decimal("0")
        for r in ledger["records"]
        if r["所属战区"] in ("苏沪区", "浙江区") and r["当前阶段"] == "终验完成"
    )
    assert in_scope_sum == Decimal("35700.00")

    # 2. Extract authoritative rules from .docx
    rules = extract_rules_from_docx(snap, truth["rules_rel"])
    assert rules["rule_id"] == "RULE-2026-Q4-V2"
    assert rules["region_map"]["苏沪区"] == "华东"
    assert rules["region_map"]["浙江区"] == "华东"
    assert rules["accepted_stages"] == ["终验完成"]
    assert rules["official_contract_versions"]["T017"] == "HT-2026-T017-V3"

    # 3. Batch docs.match for in-scope projects
    matched = match_documents(
        snap,
        project_ids=["T017", "T024", "T043", "T052"],
        doc_types=["contract", "acceptance"],
        exclude_rels={truth["rules_rel"]},
        official_version_map=rules["official_contract_versions"],
    )
    assert matched["result_complete"] is True
    assert matched["conflicts"] == []
    assert matched["unresolved_slots"] == []

    # T017 picks formal V3 and excludes newer draft '最终修改版'
    t017_c = matched["resolved"]["T017"]["contract"]
    assert t017_c["status"] == "MATCHED"
    assert t017_c["selected"]["rel_path"] == "合同归档/苏沪/技术服务合同_T017_正式V3.docx"
    assert "合同归档/苏沪/技术服务合同_T017_最终修改版.docx" in t017_c["excluded_drafts"]

    # T024 contract found via body table despite generic filename; acceptance missing
    assert matched["resolved"]["T024"]["contract"]["selected"]["rel_path"] == "合同归档/浙江及华南/采购与交付合同_2026.docx"
    assert matched["resolved"]["T024"]["acceptance"]["status"] == "MISSING"

    # T052 has acceptance only; contract missing
    assert matched["resolved"]["T052"]["contract"]["status"] == "MISSING"
    assert matched["resolved"]["T052"]["acceptance"]["selected"]["rel_path"] == "验收材料/2026Q4/项目验收单_T052.pdf"


def test_leading_zeros_formula_warning_ambiguous_version_and_scanned_pdf(tmp_path: Path) -> None:
    src = tmp_path / "src"
    src.mkdir()

    # Leading zeros & formula warning in Excel
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["项目编号", "金额"])
    ws.append(["0017", "=100+200"])
    ws["A2"].number_format = "@"
    wb.save(src / "test_ledger.xlsx")

    # Two formal contracts for T017 WITHOUT authoritative rule -> MUST return AMBIGUOUS_VERSION
    for ver in ("V2", "V3"):
        d = docx.Document()
        d.add_paragraph("项目编号：T017")
        d.add_paragraph(f"合同编号：HT-2026-T017-{ver}")
        d.add_paragraph("版本状态：正式生效版")
        d.save(str(src / f"合同_T017_{ver}.docx"))

    # Scanned/blank PDF for T024 acceptance -> MUST return UNRESOLVED (UNSUPPORTED_FORMAT), NEVER MISSING
    _create_blank_scanned_pdf(src / "验收单_T024_扫描件.pdf")

    snap = SnapshotManager().create_snapshot(AuthorizedRoot(src), tmp_path / "snap", "snap-edge")

    parsed_wb = inspect_workbook(snap, "test_ledger.xlsx")
    assert parsed_wb["records"][0]["项目编号"] == "0017"
    assert len(parsed_wb["formula_warnings"]) == 1

    scanned = read_document(snap, "验收单_T024_扫描件.pdf")
    assert scanned["status"] == ErrorCode.UNSUPPORTED_FORMAT.value
    assert scanned["needs_manual_review"] is True

    # Without official version map -> T017 contract is AMBIGUOUS_VERSION, T024 acceptance is UNRESOLVED
    matched = match_documents(snap, project_ids=["T017", "T024"], doc_types=["contract", "acceptance"])
    assert matched["resolved"]["T017"]["contract"]["status"] == ErrorCode.AMBIGUOUS_VERSION.value
    assert len(matched["conflicts"]) == 1
    assert matched["resolved"]["T024"]["acceptance"]["status"] == "UNRESOLVED"
    assert matched["resolved"]["T024"]["acceptance"]["reason"] == ErrorCode.UNSUPPORTED_FORMAT.value
    assert all(
        not (m["project_id"] == "T024" and m["doc_type"] == "acceptance")
        for m in matched["missing"]
    )


def test_hardened_duckdb_and_sqlglot_whitelist_blocks_attacks_and_runs_c06_g02_g04() -> None:
    engine = ControlledQueryEngine(memory_limit_mib=256, max_output_rows=1000)
    try:
        sc = engine.self_check()
        assert sc["ok"] is True
        assert sc["enable_external_access"] == "false"
        assert sc["lock_configuration"] == "true"
        assert sc["unlock_blocked"] is True

        # Register C06 table (projects)
        engine.register_table(
            "projects",
            [
                {"project_id": "T017", "region": "华东", "stage": "终验完成", "amount_yuan": Decimal("12000.00"), "eligible": True},
                {"project_id": "T024", "region": "华东", "stage": "终验完成", "amount_yuan": Decimal("8500.00"), "eligible": False},
                {"project_id": "T043", "region": "华东", "stage": "终验完成", "amount_yuan": Decimal("6200.00"), "eligible": True},
                {"project_id": "T052", "region": "华东", "stage": "终验完成", "amount_yuan": Decimal("9000.00"), "eligible": False},
            ],
        )

        # C06 query: granular sum without attachment join fanout
        c06 = engine.execute_readonly(
            "SELECT region, COUNT(*) AS cnt, SUM(amount_yuan) AS total_yuan, "
            "SUM(CASE WHEN eligible THEN amount_yuan ELSE 0 END) AS eligible_yuan "
            "FROM projects GROUP BY region"
        )
        assert c06.row_count == 1
        assert c06.rows[0]["total_yuan"] == "35700.00"
        assert c06.rows[0]["eligible_yuan"] == "18200.00"

        # G02 query: FULL OUTER JOIN comparing two procurement versions (added / deleted / delta)
        engine.register_table(
            "po_v1",
            [
                {"sku": "SKU-01", "qty": 10, "unit_price": Decimal("100.00")},
                {"sku": "SKU-02", "qty": 5, "unit_price": Decimal("200.00")},
            ],
        )
        engine.register_table(
            "po_v2",
            [
                {"sku": "SKU-01", "qty": 14, "unit_price": Decimal("100.00")},
                {"sku": "SKU-03", "qty": 3, "unit_price": Decimal("300.00")},
            ],
        )
        g02 = engine.execute_readonly(
            """
            SELECT
                COALESCE(v1.sku, v2.sku) AS sku,
                CASE
                    WHEN v1.sku IS NULL THEN 'ADDED'
                    WHEN v2.sku IS NULL THEN 'DELETED'
                    WHEN v1.qty <> v2.qty THEN 'CHANGED'
                    ELSE 'UNCHANGED'
                END AS diff_type,
                COALESCE(v2.qty, 0) - COALESCE(v1.qty, 0) AS qty_delta
            FROM po_v1 v1
            FULL OUTER JOIN po_v2 v2 ON v1.sku = v2.sku
            ORDER BY sku
            """
        )
        diff_map = {r["sku"]: (r["diff_type"], r["qty_delta"]) for r in g02.rows}
        assert diff_map == {
            "SKU-01": ("CHANGED", 4),
            "SKU-02": ("DELETED", -5),
            "SKU-03": ("ADDED", 3),
        }

        # G04 query: contract expiry date comparison against reference date
        engine.register_table(
            "contracts",
            [
                {"contract_id": "C1", "expiry_date": "2027-01-15"},
                {"contract_id": "C2", "expiry_date": "2027-06-30"},
            ],
        )
        g04 = engine.execute_readonly(
            "SELECT contract_id FROM contracts "
            "WHERE CAST(expiry_date AS DATE) <= DATE '2027-01-31' ORDER BY contract_id"
        )
        assert [r["contract_id"] for r in g04.rows] == ["C1"]

        # Security attacks MUST ALL BE REJECTED by sqlglot AST whitelist
        malicious_queries = [
            "DROP TABLE projects",
            "INSERT INTO projects VALUES ('X','华东','终验完成',1,true)",
            "COPY projects TO 'C:/tmp/leak.csv'",
            "SET enable_external_access = true",
            "PRAGMA database_list",
            "SELECT * FROM read_csv_auto('C:/Windows/win.ini')",
            "SELECT * FROM 'secret.parquet'",
            "SELECT * FROM duckdb_settings()",
            "SELECT * FROM projects; DROP TABLE projects",
            "SELECT * FROM unregistered_secret_table",
            "SELECT * FROM main.projects",
        ]
        for bad_sql in malicious_queries:
            with pytest.raises(QueryRejectedError):
                engine.execute_readonly(bad_sql)
    finally:
        engine.close()
