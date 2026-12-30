"""P1 tests: OfficeCLI element-level DOCX/XLSX/PPTX suite, read-only parallel subagent_inspect, and rich previews."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import docx
from docx.shared import Pt, RGBColor
import openpyxl

from cua_agent.adapters.model import ModelAdapter, ModelResponse, ModelUsage
from cua_agent.core.autonomous import AutonomousToolbox
from cua_agent.tools.files import AuthorizedRoot
from cua_agent.tools.office_edit import (
    docx_inspect_elements,
    docx_patch_elements,
    pptx_create,
    pptx_read,
    xlsx_write_sheet,
)
from cua_agent.web.server import _read_published_artifacts


def test_docx_element_level_inspect_and_style_preserving_patch(tmp_path: Path) -> None:
    src = tmp_path / "resume.docx"
    d = docx.Document()
    p0 = d.add_paragraph()
    r0 = p0.add_run("张三 - 算法工程师")
    r0.bold = True
    r0.font.size = Pt(16)
    r0.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)
    d.add_paragraph("负责模型部署与推理优化，QPS 提升 30%。")
    tbl = d.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "项目"
    tbl.cell(0, 1).text = "指标"
    tbl.cell(1, 0).text = "云PC智能体"
    tbl.cell(1, 1).text = "准确率 85%"
    d.save(str(src))

    inspected = docx_inspect_elements(src)
    assert inspected["status"] == "OK"
    assert inspected["paragraphs"][0]["path"] == "paragraph[0]"
    assert inspected["tables"][0]["rows"] == 2

    out = tmp_path / "resume_patched.docx"
    res = docx_patch_elements(
        source_path=src,
        output_path=out,
        patches=[
            {"op": "replace_paragraph", "path": "paragraph[0]", "text": "张三 - 大模型 Agent 架构师"},
            {"op": "replace_table_cell", "path": "table[0].cell[1,1]", "text": "准确率 100%"},
            {"op": "replace_text", "old_text": "30%", "new_text": "55%"},
            {"op": "insert_after_paragraph", "path": "paragraph[0]", "text": "邮箱：zhangsan@example.com"},
        ],
    )
    assert res["status"] == "OK"
    assert res["applied_count"] == 4

    reopened = docx.Document(str(out))
    # Original formatting on paragraph[0] MUST be preserved!
    assert reopened.paragraphs[0].text == "张三 - 大模型 Agent 架构师"
    assert reopened.paragraphs[0].runs[0].bold is True
    assert reopened.paragraphs[0].runs[0].font.size == Pt(16)
    assert reopened.paragraphs[0].runs[0].font.color.rgb == RGBColor(0x1E, 0x3A, 0x8A)
    # Inserted paragraph MUST sit immediately after paragraph[0] (index 1)
    assert reopened.paragraphs[1].text == "邮箱：zhangsan@example.com"
    assert "55%" in reopened.paragraphs[2].text
    assert reopened.tables[0].cell(1, 1).text.strip() == "准确率 100%"


def test_xlsx_write_sheet_formulas_injection_guard_and_incremental_patch(tmp_path: Path) -> None:
    out1 = tmp_path / "report.xlsx"
    r1 = xlsx_write_sheet(
        output_path=out1,
        sheets=[
            {
                "name": "费用汇总",
                "headers": ["项目", "金额", "备注"],
                "rows": [
                    ["项目A", 12000, "=HYPERLINK('http://evil')"],
                    ["项目B", 18000, "正常"],
                ],
                "formulas": {"B4": "=SUM(B2:B3)"},
            }
        ],
    )
    assert r1["status"] == "OK"
    wb = openpyxl.load_workbook(str(out1))
    ws = wb["费用汇总"]
    # Plain cell starting with '=' must be neutralized against formula injection
    assert str(ws["C2"].value).startswith("'=HYPERLINK")
    # Explicit trusted formula must be preserved
    assert ws["B4"].value == "=SUM(B2:B3)"
    wb.close()

    # Incremental update preserves existing sheet and adds a second sheet
    out2 = tmp_path / "report_v2.xlsx"
    r2 = xlsx_write_sheet(
        output_path=out2,
        source_path=out1,
        sheets=[{"name": "风险项", "headers": ["编号", "说明"], "rows": [["R1", "缺盖章页"]]}],
    )
    assert set(r2["workbook_sheets"]) == {"费用汇总", "风险项"}


def test_pptx_create_and_read_roundtrip(tmp_path: Path) -> None:
    out = tmp_path / "nuwawork_deck.pptx"
    created = pptx_create(
        output_path=out,
        title="NuwaWork 云 PC 智能体汇报",
        subtitle="V3.0 架构与评测成果",
        slides=[
            {
                "heading": "核心架构亮点",
                "bullets": ["NOCA 证据门禁与 Diff 审批", "Deep Agents 渐进式 SKILL.md"],
                "table": {"headers": ["组别", "正确率"], "rows": [["A 组", "48%"], ["B 组", "100%"]]},
                "notes": "重点强调 B vs B-full 86% Token 节省",
            }
        ],
    )
    assert created["status"] == "OK"
    assert created["slide_count"] == 2

    read_back = pptx_read(out)
    assert read_back["status"] == "OK"
    assert read_back["slide_count"] == 2
    assert "NuwaWork" in "\n".join(read_back["slides"][0]["texts"])
    assert "核心架构亮点" in "\n".join(read_back["slides"][1]["texts"])
    assert read_back["slides"][1]["tables"][0][0] == ["组别", "正确率"]
    assert "86%" in read_back["slides"][1]["notes"]


class _StubSubagentModel(ModelAdapter):
    @property
    def mode(self) -> str:
        return "mock"

    @property
    def model_name(self) -> str:
        return "stub-sub-extractor"

    @property
    def max_context_tokens(self) -> int:
        return 64000

    def chat(
        self,
        messages: list[dict[str, Any]],
        *,
        tools: list[dict[str, Any]] | None = None,
        temperature: float = 0.0,
        max_tokens: int = 2048,
    ) -> ModelResponse:
        assert tools is None  # Subagent MUST run strictly read-only without tools
        return ModelResponse(
            text="- 提取要点：该文档包含核心指标 99.5% 与目标路径配置。",
            reasoning="",
            tool_calls=[],
            usage=ModelUsage(prompt_tokens=150, completion_tokens=30, total_tokens=180),
        )


def test_subagent_inspect_parallel_fanout_compression_and_ssrf_guard(tmp_path: Path) -> None:
    ws = tmp_path / "ws"
    ws.mkdir()
    (ws / "doc1.md").write_text("# Doc 1\n" + ("详细背景说明数据 99.5%。\n" * 120), encoding="utf-8")
    (ws / "doc2.txt").write_text("配置日志：\n" + ("sv_cheats 1; mp_warmup_end\n" * 120), encoding="utf-8")
    pptx_create(
        output_path=ws / "deck.pptx",
        title="演示文稿",
        slides=[{"heading": "架构", "bullets": ["亮点一 " * 40, "亮点二 " * 40]}],
    )

    events: list[tuple[str, dict[str, Any]]] = []
    tb = AutonomousToolbox(
        source_root=AuthorizedRoot(ws, root_id="ws-sub"),
        stage_dir=tmp_path / "stage",
        snapshot_dir=tmp_path / "snap",
        subagent_model=_StubSubagentModel(),
        task_id="TSUB",
        revision=1,
        emit=lambda et, d: events.append((et, d)),
        access_mode="workspace_strict",
    )
    try:
        res = tb.execute(
            "s1",
            "subagent_inspect",
            {
                "goal": "提取所有文档的核心指标与配置要点",
                "targets": ["doc1.md", "doc2.txt", "deck.pptx", "http://127.0.0.1:8765/api/health"],
            },
        )
        assert res["status"] == "OK"
        assert res["succeeded_count"] == 3
        assert res["failed_count"] == 1  # SSRF localhost URL cleanly blocked!
        assert res["compression_pct"] > 50.0
        assert tb.subagent_tokens > 0
        assert any(et == "SUBAGENT_START" for et, _ in events)
        assert any(et == "SUBAGENT_DONE" for et, _ in events)
    finally:
        tb.close()


def test_published_artifacts_rich_inline_previews(tmp_path: Path) -> None:
    rel = tmp_path / "T1-r1"
    rel.mkdir()
    (rel / "summary.md").write_text("# 总结\nOK", encoding="utf-8")
    (rel / "autoexec.cfg").write_text("sv_cheats 1\n", encoding="utf-8")
    pptx_create(output_path=rel / "demo.pptx", title="汇报", slides=[{"heading": "第一页", "bullets": ["要点A"]}])
    xlsx_write_sheet(output_path=rel / "data.xlsx", sheets=[{"name": "明细", "headers": ["项", "值"], "rows": [["A", 1]]}])
    (rel / "manifest.json").write_text(
        '{"files": [{"name": "autoexec.cfg"}, {"name": "demo.pptx"}, {"name": "data.xlsx"}, {"name": "summary.md"}]}',
        encoding="utf-8",
    )

    art = _read_published_artifacts(rel)
    assert art["exists"] is True
    assert "autoexec.cfg" in art["rich_previews"]
    assert "demo.pptx" in art["rich_previews"]
    assert "data:明细" in art["checklist_sheets"]
