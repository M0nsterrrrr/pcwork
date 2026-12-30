"""OOXML Word (.docx) layout & style transfer engine.

Clones the visual blueprint (page size, margins, named styles, colors, borders, shading,
header banner table, and 2x2 project info cards) from a reference template .docx onto the
100% preserved factual content of a source .docx without ever modifying either original file.
"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import docx
from docx.oxml.ns import qn

_W_P = qn("w:p")
_W_TBL = qn("w:tbl")
_W_SECTPR = qn("w:sectPr")
_W_R = qn("w:r")
_W_T = qn("w:t")
_W_TAB = qn("w:tab")
_W_PPR = qn("w:pPr")
_W_RPR = qn("w:rPr")
_W_SHD = qn("w:shd")
_W_PBDR = qn("w:pBdr")
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


@dataclass
class FormatTransferReport:
    source_rel: str
    template_rel: str
    output_filename: str
    output_path: Path
    source_paragraph_count: int
    output_paragraph_count: int
    output_table_count: int
    sections_mapped: list[str] = field(default_factory=list)
    project_cards_created: int = 0
    header_table_created: bool = False
    style_summary: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_rel": self.source_rel,
            "template_rel": self.template_rel,
            "output_filename": self.output_filename,
            "source_paragraph_count": self.source_paragraph_count,
            "output_paragraph_count": self.output_paragraph_count,
            "output_table_count": self.output_table_count,
            "sections_mapped": self.sections_mapped,
            "project_cards_created": self.project_cards_created,
            "header_table_created": self.header_table_created,
            "style_summary": self.style_summary,
        }


def _set_paragraph_runs_from_proto(
    p_elem: Any,
    segments: list[tuple[str, Any | None]],
) -> None:
    """Replace all runs in a cloned <w:p> XML element using (text, rPr_proto) segments."""
    for child in list(p_elem):
        if child.tag != _W_PPR:
            p_elem.remove(child)

    for text, rpr_proto in segments:
        if not text:
            continue
        # Support literal tab characters by emitting real <w:tab/> elements
        parts = text.split("\t")
        for idx, part in enumerate(parts):
            if idx > 0:
                r_tab = docx.oxml.OxmlElement("w:r")
                if rpr_proto is not None:
                    r_tab.append(copy.deepcopy(rpr_proto))
                r_tab.append(docx.oxml.OxmlElement("w:tab"))
                p_elem.append(r_tab)
            if part:
                r_el = docx.oxml.OxmlElement("w:r")
                if rpr_proto is not None:
                    r_el.append(copy.deepcopy(rpr_proto))
                t_el = docx.oxml.OxmlElement("w:t")
                t_el.set(_XML_SPACE, "preserve")
                t_el.text = part
                r_el.append(t_el)
                p_elem.append(r_el)


def _get_run_rpr(p_elem: Any, run_index: int = 0) -> Any | None:
    runs = p_elem.findall(_W_R)
    if not runs:
        return None
    idx = min(run_index, len(runs) - 1)
    rpr = runs[idx].find(_W_RPR)
    return copy.deepcopy(rpr) if rpr is not None else None


def _get_distinct_lead_and_body_rprs(p_elem: Any) -> tuple[Any | None, Any | None]:
    """Extract (bold_lead_rPr, regular_body_rPr) from a template paragraph like Duty or Competency."""
    runs = p_elem.findall(_W_R)
    if not runs:
        return None, None
    lead_rpr = _get_run_rpr(p_elem, 0)
    body_rpr = None
    for r in runs[1:]:
        rpr = r.find(_W_RPR)
        txt = "".join(t.text or "" for t in r.findall(_W_T))
        if txt.strip():
            body_rpr = copy.deepcopy(rpr) if rpr is not None else None
            break
    if body_rpr is None:
        body_rpr = copy.deepcopy(lead_rpr)
        if body_rpr is not None:
            for b_tag in (qn("w:b"), qn("w:bCs")):
                b_el = body_rpr.find(b_tag)
                if b_el is not None:
                    body_rpr.remove(b_el)
    return lead_rpr, body_rpr


def _split_lead_and_body(text: str) -> tuple[str | None, str]:
    """Split '短标题：正文' or '短标题　正文' into (lead_in, body) if a clean lead-in exists."""
    # Case 1: Full-width space separator (already formatted like '大模型后训练　SFT...')
    if "\u3000" in text:
        head, rest = text.split("\u3000", 1)
        if 1 <= len(head.strip()) <= 20 and rest.strip():
            return head.strip(), rest.strip()
    # Case 2: Chinese or ASCII colon lead-in (e.g. '效果：...', 'ASR 领域适配：...', '任务执行闭环：...')
    m = re.match(r"^([^：:，,。]{2,18})[：:]\s*(.+)$", text)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return None, text.strip()


def _extract_template_prototypes(template_doc: docx.Document) -> dict[str, Any]:
    """Harvest exact OOXML prototypes from the reference template .docx."""
    protos: dict[str, Any] = {
        "header_tbl": None,
        "project_card_tbl": None,
        "h1": None,
        "h2_company": None,
        "h2_project": None,
        "education": None,
        "subhead": None,
        "duty": None,
        "duty_sub": None,
        "competency": None,
        "body": None,
    }

    for tbl in template_doc.tables:
        n_rows = len(tbl.rows)
        n_cols = len(tbl.columns)
        if protos["header_tbl"] is None and n_rows == 1 and n_cols == 2:
            protos["header_tbl"] = copy.deepcopy(tbl._tbl)
        elif protos["project_card_tbl"] is None and n_rows == 2 and n_cols == 2:
            c00 = tbl.rows[0].cells[0].text.strip()
            c10 = tbl.rows[1].cells[0].text.strip()
            if "简介" in c00 or "技术" in c10:
                protos["project_card_tbl"] = copy.deepcopy(tbl._tbl)

    for p in template_doc.paragraphs:
        if not p.text.strip():
            continue
        sn = p.style.name if p.style else ""
        has_shd = p._p.find(f".//{_W_SHD}") is not None
        if sn == "Heading 1" and protos["h1"] is None:
            protos["h1"] = copy.deepcopy(p._p)
        elif sn == "Heading 2":
            if has_shd and protos["h2_project"] is None:
                protos["h2_project"] = copy.deepcopy(p._p)
            elif not has_shd and protos["h2_company"] is None:
                protos["h2_company"] = copy.deepcopy(p._p)
        elif sn == "Education" and protos["education"] is None:
            protos["education"] = copy.deepcopy(p._p)
        elif sn == "Subhead" and protos["subhead"] is None:
            protos["subhead"] = copy.deepcopy(p._p)
        elif sn == "Duty" and protos["duty"] is None:
            protos["duty"] = copy.deepcopy(p._p)
        elif sn == "Duty sub" and protos["duty_sub"] is None:
            protos["duty_sub"] = copy.deepcopy(p._p)
        elif sn == "Competency" and protos["competency"] is None:
            protos["competency"] = copy.deepcopy(p._p)
        elif protos["body"] is None and sn not in ("Heading 1", "Heading 2", "Subhead"):
            protos["body"] = copy.deepcopy(p._p)

    # Graceful fallbacks if a different template .docx uses slightly different style names
    protos["h2_project"] = protos["h2_project"] if protos["h2_project"] is not None else protos["h2_company"]
    protos["h2_company"] = protos["h2_company"] if protos["h2_company"] is not None else protos["h2_project"]
    protos["duty"] = protos["duty"] if protos["duty"] is not None else protos["body"]
    protos["competency"] = protos["competency"] if protos["competency"] is not None else protos["duty"]
    protos["education"] = protos["education"] if protos["education"] is not None else protos["h2_company"]
    return protos


def _parse_source_resume_blocks(source_doc: docx.Document) -> dict[str, Any]:
    """Parse source .docx into structured blocks while preserving 100% of text content."""
    raw_paras: list[tuple[str, str]] = []
    for p in source_doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        sn = p.style.name if p.style else ""
        raw_paras.append((sn, txt))

    # Extract header lines before the first Heading 1 (or first section keyword)
    section_keywords = ("教育背景", "教育经历", "工作经历", "工作经验", "项目经历", "项目经验", "技能特长", "核心能力", "个人优势", "专业技能")
    first_h1_idx = len(raw_paras)
    for i, (sn, txt) in enumerate(raw_paras):
        if sn == "Heading 1" or txt in section_keywords:
            first_h1_idx = i
            break

    header_lines = [txt for _, txt in raw_paras[:first_h1_idx]]
    body_paras = raw_paras[first_h1_idx:]

    blocks: list[dict[str, Any]] = []
    current_section = ""
    i = 0
    while i < len(body_paras):
        sn, txt = body_paras[i]

        # Section Heading 1
        if sn == "Heading 1" or txt in section_keywords:
            current_section = txt
            blocks.append({"kind": "h1", "text": txt})
            i += 1
            continue

        # Education line
        if sn == "Education" or ("教育" in current_section and ("本科" in txt or "硕士" in txt or "博士" in txt or "大学" in txt)):
            blocks.append({"kind": "education", "text": txt})
            i += 1
            continue

        # Heading 2 (Company vs Project)
        if sn == "Heading 2":
            if "项目" in current_section or txt.startswith("项目"):
                blocks.append({"kind": "h2_project", "text": txt})
            else:
                blocks.append({"kind": "h2_company", "text": txt})
            i += 1
            continue

        # Project intro + tech stack pair -> convert into 2x2 Project Info Card Table!
        if (sn == "Subhead" or txt == "项目简介") and txt == "项目简介":
            intro_parts: list[str] = []
            stack_parts: list[str] = []
            j = i + 1
            while j < len(body_paras):
                s_next, t_next = body_paras[j]
                if s_next in ("Heading 1", "Heading 2") or t_next in ("主要职责", "工作内容", "核心职责") or t_next in section_keywords:
                    break
                if t_next == "技术栈":
                    j += 1
                    while j < len(body_paras):
                        s_st, t_st = body_paras[j]
                        if s_st in ("Heading 1", "Heading 2", "Subhead") or t_st in ("主要职责", "工作内容", "核心职责") or t_st in section_keywords:
                            break
                        stack_parts.append(t_st)
                        j += 1
                    break
                intro_parts.append(t_next)
                j += 1

            blocks.append(
                {
                    "kind": "project_card",
                    "intro": " ".join(intro_parts).strip(),
                    "stack": " ".join(stack_parts).strip(),
                }
            )
            i = j
            continue

        # Standalone Subhead (e.g. 主要职责)
        if sn == "Subhead" or txt in ("主要职责", "核心职责", "工作内容"):
            blocks.append({"kind": "subhead", "text": txt})
            i += 1
            continue

        # Competency / Skills section items
        if sn == "Competency" or any(k in current_section for k in ("技能", "能力", "特长")):
            blocks.append({"kind": "competency", "text": txt})
            i += 1
            continue

        # Default: Duty bullet item
        blocks.append({"kind": "duty", "text": txt})
        i += 1

    return {
        "header_lines": header_lines,
        "blocks": blocks,
        "source_paragraph_count": len(raw_paras),
    }


def _populate_header_table(tbl_proto: Any, header_lines: list[str]) -> Any:
    tbl = copy.deepcopy(tbl_proto)
    tr = tbl.find(qn("w:tr"))
    if tr is None:
        return tbl
    tcs = tr.findall(qn("w:tc"))
    if len(tcs) < 2:
        return tbl

    name_text = header_lines[0] if header_lines else ""
    role_text = header_lines[1] if len(header_lines) > 1 else ""
    contact_text = "  |  ".join(header_lines[2:]) if len(header_lines) > 2 else ""

    # Left cell: Candidate Name
    left_ps = tcs[0].findall(_W_P)
    if left_ps:
        name_rpr = _get_run_rpr(left_ps[0], 0)
        _set_paragraph_runs_from_proto(left_ps[0], [(name_text, name_rpr)])
        for extra in left_ps[1:]:
            tcs[0].remove(extra)

    # Right cell: Line 1 = Target Role (bold dark navy), Line 2 = Contact info (slate)
    right_ps = tcs[1].findall(_W_P)
    if right_ps:
        # Harvest bold role rPr (last run of line 1 in template) & subtle contact rPr (line 2)
        line1_runs = right_ps[0].findall(_W_R)
        role_rpr = _get_run_rpr(right_ps[0], len(line1_runs) - 1) if line1_runs else None
        contact_rpr = _get_run_rpr(right_ps[1], 0) if len(right_ps) > 1 else _get_run_rpr(right_ps[0], 0)

        _set_paragraph_runs_from_proto(right_ps[0], [(role_text, role_rpr)])
        if len(right_ps) > 1:
            if contact_text:
                _set_paragraph_runs_from_proto(right_ps[1], [(contact_text, contact_rpr)])
            else:
                tcs[1].remove(right_ps[1])
            for extra in right_ps[2:]:
                tcs[1].remove(extra)
        elif contact_text:
            p2 = copy.deepcopy(right_ps[0])
            _set_paragraph_runs_from_proto(p2, [(contact_text, contact_rpr)])
            tcs[1].append(p2)

    return tbl


def _populate_project_card_table(tbl_proto: Any, intro: str, stack: str) -> Any:
    tbl = copy.deepcopy(tbl_proto)
    trs = tbl.findall(qn("w:tr"))
    row_values = [("项目简介", intro), ("技术栈", stack)]
    for idx, (label, val) in enumerate(row_values):
        if idx >= len(trs):
            break
        tcs = trs[idx].findall(qn("w:tc"))
        if len(tcs) >= 2:
            # Keep label cell styling exact
            lp = tcs[0].findall(_W_P)
            if lp:
                lrpr = _get_run_rpr(lp[0], 0)
                _set_paragraph_runs_from_proto(lp[0], [(label, lrpr)])
            # Populate value cell with template's exact value run style
            vp = tcs[1].findall(_W_P)
            if vp:
                vrpr = _get_run_rpr(vp[0], 0)
                _set_paragraph_runs_from_proto(vp[0], [(val, vrpr)])
                for extra in vp[1:]:
                    tcs[1].remove(extra)
    return tbl


def transfer_docx_format(
    *,
    source_path: Path,
    template_path: Path,
    output_path: Path,
    source_rel: str,
    template_rel: str,
) -> FormatTransferReport:
    """Apply template_path's OOXML layout/styles onto source_path's content and save to output_path."""
    source_doc = docx.Document(str(source_path))
    template_doc = docx.Document(str(template_path))

    protos = _extract_template_prototypes(template_doc)
    parsed = _parse_source_resume_blocks(source_doc)

    # Record template page geometry for the report
    sec = template_doc.sections[0]
    style_summary = {
        "page_size_cm": f"{sec.page_width.cm:.2f} × {sec.page_height.cm:.2f}",
        "margins_cm": {
            "top": round(sec.top_margin.cm, 2),
            "bottom": round(sec.bottom_margin.cm, 2),
            "left": round(sec.left_margin.cm, 2),
            "right": round(sec.right_margin.cm, 2),
        },
        "cloned_tables": {
            "header_banner": protos["header_tbl"] is not None,
            "project_info_card": protos["project_card_tbl"] is not None,
        },
        "cloned_styles": [k for k in ("h1", "h2_company", "h2_project", "education", "subhead", "duty", "competency") if protos[k] is not None],
    }

    # Clear template body elements while preserving <w:sectPr> and the entire styles.xml / theme package
    body = template_doc.element.body
    sect_pr = body.find(_W_SECTPR)
    for child in list(body):
        if child.tag != _W_SECTPR:
            body.remove(child)

    def _append(el: Any) -> None:
        if sect_pr is not None:
            sect_pr.addprevious(el)
        else:
            body.append(el)

    header_table_created = False
    project_cards_created = 0
    sections_mapped: list[str] = []

    # 1. Header Banner Table (T0)
    if parsed["header_lines"]:
        if protos["header_tbl"] is not None:
            _append(_populate_header_table(protos["header_tbl"], parsed["header_lines"]))
            header_table_created = True
        else:
            for line in parsed["header_lines"]:
                p_el = copy.deepcopy(protos["h1"] if protos["h1"] is not None else protos["body"])
                _set_paragraph_runs_from_proto(p_el, [(line, _get_run_rpr(p_el, 0))])
                _append(p_el)

    # 2. Body Blocks
    duty_lead_rpr, duty_body_rpr = (
        _get_distinct_lead_and_body_rprs(protos["duty"])
        if protos["duty"] is not None
        else (None, None)
    )
    comp_lead_rpr, comp_body_rpr = (
        _get_distinct_lead_and_body_rprs(protos["competency"])
        if protos["competency"] is not None
        else (duty_lead_rpr, duty_body_rpr)
    )

    for blk in parsed["blocks"]:
        kind = blk["kind"]
        if kind == "h1":
            sections_mapped.append(blk["text"])
            p_el = copy.deepcopy(protos["h1"])
            _set_paragraph_runs_from_proto(p_el, [(blk["text"], _get_run_rpr(p_el, 0))])
            _append(p_el)
        elif kind == "education":
            p_el = copy.deepcopy(protos["education"])
            _set_paragraph_runs_from_proto(p_el, [(blk["text"], _get_run_rpr(p_el, 0))])
            _append(p_el)
        elif kind == "h2_company":
            p_el = copy.deepcopy(protos["h2_company"])
            _set_paragraph_runs_from_proto(p_el, [(blk["text"], _get_run_rpr(p_el, 0))])
            _append(p_el)
        elif kind == "h2_project":
            p_el = copy.deepcopy(protos["h2_project"])
            _set_paragraph_runs_from_proto(p_el, [(blk["text"], _get_run_rpr(p_el, 0))])
            _append(p_el)
        elif kind == "project_card":
            if protos["project_card_tbl"] is not None:
                _append(_populate_project_card_table(protos["project_card_tbl"], blk["intro"], blk["stack"]))
                project_cards_created += 1
            else:
                for label, val in (("项目简介", blk["intro"]), ("技术栈", blk["stack"])):
                    p_el = copy.deepcopy(protos["duty"])
                    _set_paragraph_runs_from_proto(
                        p_el, [(label, duty_lead_rpr), (f"\u3000{val}", duty_body_rpr)]
                    )
                    _append(p_el)
        elif kind == "subhead":
            p_el = copy.deepcopy(protos["subhead"] if protos["subhead"] is not None else protos["duty"])
            _set_paragraph_runs_from_proto(p_el, [(blk["text"], _get_run_rpr(p_el, 0))])
            _append(p_el)
        elif kind == "competency":
            p_el = copy.deepcopy(protos["competency"])
            lead, rest = _split_lead_and_body(blk["text"])
            if lead:
                _set_paragraph_runs_from_proto(
                    p_el, [(lead, comp_lead_rpr), (f"\u3000{rest}", comp_body_rpr)]
                )
            else:
                _set_paragraph_runs_from_proto(p_el, [(rest, comp_body_rpr)])
            _append(p_el)
        elif kind == "duty":
            p_el = copy.deepcopy(protos["duty"])
            lead, rest = _split_lead_and_body(blk["text"])
            if lead:
                _set_paragraph_runs_from_proto(
                    p_el, [(lead, duty_lead_rpr), (f"\u3000{rest}", duty_body_rpr)]
                )
            else:
                _set_paragraph_runs_from_proto(p_el, [(rest, duty_body_rpr)])
            _append(p_el)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    template_doc.save(str(output_path))

    # Independent readback verification on saved .docx
    reopened = docx.Document(str(output_path))
    non_empty_out = [p.text.strip() for p in reopened.paragraphs if p.text.strip()]
    return FormatTransferReport(
        source_rel=source_rel,
        template_rel=template_rel,
        output_filename=output_path.name,
        output_path=output_path,
        source_paragraph_count=parsed["source_paragraph_count"],
        output_paragraph_count=len(non_empty_out),
        output_table_count=len(reopened.tables),
        sections_mapped=sections_mapped,
        project_cards_created=project_cards_created,
        header_table_created=header_table_created,
        style_summary=style_summary,
    )


def detect_docx_format_transfer_files(
    user_text: str, available_rel_paths: list[str]
) -> tuple[str, str] | None:
    """Detect (source_content_rel, template_style_rel) from natural language instruction & workspace files."""
    format_keywords = ("修改格式", "改格式", "格式修改", "套用", "版式", "排版", "改成", "改为", "格式一样")
    if not any(k in user_text for k in format_keywords):
        return None

    docx_files = [p for p in available_rel_paths if p.lower().endswith(".docx")]
    if len(docx_files) < 2:
        return None

    # Find which docx filenames (or stems) appear in user_text along with their char positions
    mentioned: list[tuple[int, str]] = []
    for rel in docx_files:
        name = Path(rel).name
        stem = Path(rel).stem
        pos = user_text.find(name)
        if pos == -1:
            pos = user_text.find(stem)
        if pos != -1:
            mentioned.append((pos, rel))

    if len(mentioned) < 2:
        return None

    mentioned.sort(key=lambda x: x[0])
    first_rel = mentioned[0][1]
    second_rel = mentioned[1][1]

    # Determine which is source vs template from Chinese phrasing ("把 A 改为 B 的格式" vs "按 B 的格式修改 A")
    if re.search(r"(?:按|参照|参考|用).{0,30}" + re.escape(Path(first_rel).stem), user_text):
        return second_rel, first_rel
    return first_rel, second_rel
