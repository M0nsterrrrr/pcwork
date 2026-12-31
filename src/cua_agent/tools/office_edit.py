"""Element-level path-addressed Office editing & creation suite (inspired by iOfficeAI/OfficeCLI).

Provides deterministic, structure-preserving OOXML primitives for:
- Word (.docx): `docx_inspect_elements` & `docx_patch_elements` (surgical paragraph/table edits
  preserving 100% of original fonts, margins, colors, headers, footers, and styles)
- Excel (.xlsx): `xlsx_write_sheet` (create or patch workbooks with styled headers, auto-fit
  columns, explicit formula cells, and formula-injection protection)
- PowerPoint (.pptx): `pptx_read` & `pptx_create` (widescreen 16:9 styled decks with bullets,
  tables, and speaker notes)
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

import docx
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

_PARA_PATH_RE = re.compile(r"^paragraph\[(\d+)\]$", re.IGNORECASE)
_CELL_PATH_RE = re.compile(r"^table\[(\d+)\]\.cell\[(\d+)\s*,\s*(\d+)\]$", re.IGNORECASE)
_FORMULA_PREFIXES = ("=", "+", "-", "@")
_EXCEL_COORD_RE = re.compile(r"^[A-Z]{1,3}[1-9]\d{0,6}$")
_DANGEROUS_EXCEL_FN_RE = re.compile(
    r"\b(WEBSERVICE|HYPERLINK|RTD|FILTERXML|CALL|REGISTER\.ID|EXEC|CMD)\s*\(",
    re.IGNORECASE,
)
_INVALID_SHEET_CHARS_RE = re.compile(r"[\\/?*\[\]:]")


def detect_external_office_clis() -> list[str]:
    """Detect optional Agent-Native Office CLIs installed in PATH (e.g., officecli)."""
    found: list[str] = []
    for name in ("officecli", "cli-anything-libreoffice", "soffice"):
        if shutil.which(name):
            found.append(name)
    return found


def _set_paragraph_text_preserve_style(para: Paragraph, new_text: str) -> None:
    """Replace paragraph text while preserving the first run's font/size/bold/italic/color."""
    if para.runs:
        para.runs[0].text = new_text
        for extra in para.runs[1:]:
            extra.text = ""
    else:
        para.text = new_text


def _insert_paragraph_after(para: Paragraph, text: str, style_name: str | None = None) -> Paragraph:
    """Insert a new OOXML <w:p> immediately after `para` (true in-place insertion)."""
    new_p = OxmlElement("w:p")
    para._p.addnext(new_p)
    inserted = Paragraph(new_p, para._parent)
    if style_name:
        try:
            inserted.style = style_name
        except Exception:
            pass
    elif para.style is not None:
        try:
            inserted.style = para.style
        except Exception:
            pass
    run = inserted.add_run(text)
    if para.runs:
        src_r = para.runs[0]
        if src_r.font.name:
            run.font.name = src_r.font.name
        if src_r.font.size:
            run.font.size = src_r.font.size
        if src_r.font.color and src_r.font.color.rgb:
            run.font.color.rgb = src_r.font.color.rgb
    return inserted


def docx_inspect_elements(
    path: Path,
    *,
    max_paragraphs: int = 120,
    max_tables: int = 12,
) -> dict[str, Any]:
    """Return path-addressed paragraphs (`paragraph[i]`) and table cells (`table[t].cell[r,c]`)."""
    doc = docx.Document(str(path))
    paragraphs: list[dict[str, Any]] = []
    for idx, p in enumerate(doc.paragraphs):
        txt = p.text.strip()
        if not txt:
            continue
        paragraphs.append(
            {
                "path": f"paragraph[{idx}]",
                "index": idx,
                "style": p.style.name if p.style else "Normal",
                "text": txt[:240],
            }
        )
        if len(paragraphs) >= max_paragraphs:
            break

    tables: list[dict[str, Any]] = []
    for ti, tbl in enumerate(doc.tables[:max_tables]):
        cells_info: list[dict[str, Any]] = []
        for ri, row in enumerate(tbl.rows[:40]):
            for ci, cell in enumerate(row.cells):
                ctxt = cell.text.strip().replace("\n", " | ")
                if ctxt:
                    cells_info.append(
                        {
                            "path": f"table[{ti}].cell[{ri},{ci}]",
                            "row": ri,
                            "col": ci,
                            "text": ctxt[:160],
                        }
                    )
        tables.append(
            {
                "path": f"table[{ti}]",
                "index": ti,
                "rows": len(tbl.rows),
                "cols": len(tbl.columns),
                "cells": cells_info[:120],
            }
        )

    return {
        "status": "OK",
        "file": str(path),
        "total_paragraphs": len(doc.paragraphs),
        "listed_paragraphs": len(paragraphs),
        "total_tables": len(doc.tables),
        "paragraphs": paragraphs,
        "tables": tables,
        "untrusted_data": True,
    }


def docx_patch_elements(
    *,
    source_path: Path,
    output_path: Path,
    patches: list[dict[str, Any]],
) -> dict[str, Any]:
    """Surgically patch paragraphs/table cells on a cloned .docx preserving 100% of OOXML formatting."""
    if not patches:
        raise ValueError("patches 不能为空。")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc = docx.Document(str(source_path))
    # Snapshot original paragraph references BEFORE mutations so insert_after_paragraph
    # does not shift indices for subsequent patches in the same batch.
    orig_paragraphs = list(doc.paragraphs)

    applied: list[dict[str, Any]] = []
    errors: list[str] = []

    for i, patch in enumerate(patches):
        op = str(patch.get("op") or "").strip().lower()
        elem_path = str(patch.get("path") or "").strip()

        if op == "replace_paragraph":
            idx = patch.get("index")
            if idx is None and elem_path:
                m = _PARA_PATH_RE.match(elem_path)
                if m:
                    idx = int(m.group(1))
            if idx is None or not (0 <= int(idx) < len(orig_paragraphs)):
                errors.append(f"patch[{i}]: 无效段落索引 {idx!r} (path={elem_path!r})")
                continue
            p = orig_paragraphs[int(idx)]
            old_t = p.text
            new_t = str(patch.get("text") or "")
            _set_paragraph_text_preserve_style(p, new_t)
            applied.append({"op": op, "target": f"paragraph[{idx}]", "before": old_t[:80], "after": new_t[:80]})

        elif op == "replace_table_cell":
            ti = patch.get("table_index")
            ri = patch.get("row")
            ci = patch.get("col")
            if elem_path:
                m = _CELL_PATH_RE.match(elem_path)
                if m:
                    ti, ri, ci = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if ti is None or ri is None or ci is None:
                errors.append(f"patch[{i}]: 缺少表格单元格坐标 (path={elem_path!r})")
                continue
            ti, ri, ci = int(ti), int(ri), int(ci)
            if not (0 <= ti < len(doc.tables)) or not (0 <= ri < len(doc.tables[ti].rows)) or not (0 <= ci < len(doc.tables[ti].rows[ri].cells)):
                errors.append(f"patch[{i}]: 单元格越界 table[{ti}].cell[{ri},{ci}]")
                continue
            cell = doc.tables[ti].rows[ri].cells[ci]
            old_t = cell.text.strip()
            new_t = str(patch.get("text") or "")
            if cell.paragraphs:
                _set_paragraph_text_preserve_style(cell.paragraphs[0], new_t)
                for extra_p in cell.paragraphs[1:]:
                    _set_paragraph_text_preserve_style(extra_p, "")
            else:
                cell.text = new_t
            applied.append({"op": op, "target": f"table[{ti}].cell[{ri},{ci}]", "before": old_t[:80], "after": new_t[:80]})

        elif op == "replace_text":
            old_sub = str(patch.get("old_text") or "")
            new_sub = str(patch.get("new_text") or "")
            if not old_sub:
                errors.append(f"patch[{i}]: replace_text 缺少 old_text")
                continue
            hits = 0
            target_idx = patch.get("index")
            if target_idx is not None:
                if 0 <= int(target_idx) < len(orig_paragraphs):
                    p = orig_paragraphs[int(target_idx)]
                    if old_sub in p.text:
                        _set_paragraph_text_preserve_style(p, p.text.replace(old_sub, new_sub))
                        hits += 1
                else:
                    errors.append(f"patch[{i}]: replace_text 段落索引越界 {target_idx!r}")
                    continue
            else:
                for p in doc.paragraphs:
                    if old_sub in p.text:
                        _set_paragraph_text_preserve_style(p, p.text.replace(old_sub, new_sub))
                        hits += 1
                for tbl in doc.tables:
                    for row in tbl.rows:
                        for cell in row.cells:
                            for p in cell.paragraphs:
                                if old_sub in p.text:
                                    _set_paragraph_text_preserve_style(p, p.text.replace(old_sub, new_sub))
                                    hits += 1
            if hits == 0:
                errors.append(f"patch[{i}]: 未找到匹配文本 old_text={old_sub[:60]!r}")
            else:
                applied.append({"op": op, "old_text": old_sub[:60], "new_text": new_sub[:60], "occurrences": hits})

        elif op == "insert_after_paragraph":
            idx = patch.get("index")
            if idx is None and elem_path:
                m = _PARA_PATH_RE.match(elem_path)
                if m:
                    idx = int(m.group(1))
            if idx is None or not (0 <= int(idx) < len(orig_paragraphs)):
                errors.append(f"patch[{i}]: 无效插入位置 {idx!r}")
                continue
            new_t = str(patch.get("text") or "")
            _insert_paragraph_after(orig_paragraphs[int(idx)], new_t, style_name=patch.get("style"))
            applied.append({"op": op, "after": f"paragraph[{idx}]", "inserted": new_t[:80]})

        else:
            errors.append(f"patch[{i}]: 不支持的操作 op={op!r}")

    if not applied:
        return {
            "status": "ERROR",
            "filename": output_path.name,
            "applied_count": 0,
            "applied": [],
            "errors": errors or ["未应用任何修改。"],
            "paragraph_count": len([p for p in doc.paragraphs if p.text.strip()]),
            "table_count": len(doc.tables),
            "size_bytes": 0,
        }

    doc.save(str(output_path))
    reopened = docx.Document(str(output_path))
    return {
        "status": "OK",
        "filename": output_path.name,
        "applied_count": len(applied),
        "applied": applied,
        "errors": errors,
        "paragraph_count": len([p for p in reopened.paragraphs if p.text.strip()]),
        "table_count": len(reopened.tables),
        "size_bytes": output_path.stat().st_size,
    }


def _safe_excel_cell(val: Any, *, allow_formula: bool = False) -> Any:
    if isinstance(val, str) and not allow_formula:
        stripped = val.lstrip(" \t\r\n")
        if stripped and stripped[0] in _FORMULA_PREFIXES:
            return "'" + val
    return val


def _sanitize_sheet_name(raw_name: Any) -> str:
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", str(raw_name or "Sheet1")).strip().strip("'")
    return (cleaned or "Sheet1")[:31]


def _validate_excel_formula(coord: str, formula_str: str) -> tuple[str, str]:
    c_up = str(coord or "").strip().upper()
    if not _EXCEL_COORD_RE.match(c_up):
        raise ValueError(f"非法 Excel 单元格坐标：{coord!r}")
    fstr = str(formula_str or "").strip()
    if not fstr.startswith("="):
        fstr = "=" + fstr
    if _DANGEROUS_EXCEL_FN_RE.search(fstr) or "|" in fstr:
        raise ValueError(f"安全拦截：Excel 公式包含高危外部函数或 DDE 语法：{fstr[:60]!r}")
    return c_up, fstr


def xlsx_write_sheet(
    *,
    output_path: Path,
    sheets: list[dict[str, Any]],
    source_path: Path | None = None,
) -> dict[str, Any]:
    """Create or patch an .xlsx workbook with styled headers, auto-fit widths, and explicit formulas."""
    if not sheets:
        raise ValueError("sheets 不能为空。")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    if source_path is not None:
        if source_path.resolve() != output_path.resolve():
            shutil.copy2(source_path, output_path)
        wb = openpyxl.load_workbook(str(output_path))
    else:
        wb = openpyxl.Workbook()
        # Remove default sheet if we will add custom named sheets
        default_ws = wb.active
        wb.remove(default_ws)

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Microsoft YaHei", size=10.5, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=10, color="111827")
    thin_side = Side(style="thin", color="CBD5E1")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    written_sheets: list[dict[str, Any]] = []
    for spec in sheets:
        sname = _sanitize_sheet_name(spec.get("name") or "Sheet1")
        if sname in wb.sheetnames:
            idx = wb.sheetnames.index(sname)
            del wb[sname]
            ws = wb.create_sheet(title=sname, index=idx)
        else:
            ws = wb.create_sheet(title=sname)

        headers = list(spec.get("headers") or [])
        rows = list(spec.get("rows") or [])
        formulas = dict(spec.get("formulas") or {})
        col_widths: dict[int, int] = {}

        row_cursor = 1
        if headers:
            for ci, h in enumerate(headers, start=1):
                safe_h = _safe_excel_cell(str(h), allow_formula=False)
                cell = ws.cell(row=row_cursor, column=ci, value=safe_h)
                cell.fill = header_fill
                cell.font = header_font
                cell.border = grid_border
                cell.alignment = Alignment(horizontal="center", vertical="center")
                col_widths[ci] = max(col_widths.get(ci, 10), min(42, len(str(h)) * 2 + 4))
            ws.row_dimensions[row_cursor].height = 24
            if spec.get("freeze_header", True):
                ws.freeze_panes = "A2"
            row_cursor += 1

        for rdata in rows:
            if not isinstance(rdata, (list, tuple)):
                rdata = [rdata]
            for ci, val in enumerate(rdata, start=1):
                safe_v = _safe_excel_cell(val, allow_formula=False)
                cell = ws.cell(row=row_cursor, column=ci, value=safe_v)
                cell.font = body_font
                cell.border = grid_border
                cell.alignment = Alignment(vertical="center")
                col_widths[ci] = max(col_widths.get(ci, 10), min(48, len(str(val or "")) + 4))
            row_cursor += 1

        # Apply explicit trusted formulas (e.g. {"C10": "=SUM(C2:C9)"})
        for coord, formula_str in formulas.items():
            c_up, fstr = _validate_excel_formula(str(coord), str(formula_str))
            cell = ws[c_up]
            cell.value = fstr
            cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="0F172A")
            cell.border = grid_border

        for ci, width in col_widths.items():
            ws.column_dimensions[get_column_letter(ci)].width = width

        written_sheets.append({"name": sname, "rows": len(rows), "columns": len(headers), "formulas": len(formulas)})

    wb.save(str(output_path))
    reopened = openpyxl.load_workbook(str(output_path), read_only=True)
    sheet_names = list(reopened.sheetnames)
    reopened.close()
    return {
        "status": "OK",
        "filename": output_path.name,
        "sheets": written_sheets,
        "workbook_sheets": sheet_names,
        "size_bytes": output_path.stat().st_size,
    }


def pptx_read(path: Path, *, max_slides: int = 60) -> dict[str, Any]:
    """Read slides, titles, text blocks, tables, and speaker notes from a .pptx deck."""
    prs = Presentation(str(path))
    slides_out: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        if idx > max_slides:
            break
        title_text = ""
        texts: list[str] = []
        tables: list[list[list[str]]] = []

        def _visit_shapes(shapes_iter: Any) -> None:
            nonlocal title_text
            for shape in shapes_iter:
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    _visit_shapes(shape.shapes)
                elif shape.has_text_frame:
                    txt = "\n".join(p.text.strip() for p in shape.text_frame.paragraphs if p.text.strip())
                    if not txt:
                        continue
                    if slide.shapes.title is not None and shape == slide.shapes.title:
                        title_text = txt
                    else:
                        texts.append(txt)
                elif shape.has_table:
                    tbl_rows = [
                        [c.text.strip().replace("\n", " ") for c in row.cells]
                        for row in shape.table.rows
                    ]
                    tables.append(tbl_rows)

        _visit_shapes(slide.shapes)
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
        slides_out.append(
            {
                "slide_number": idx,
                "title": title_text,
                "texts": texts,
                "tables": tables,
                "notes": notes[:500],
            }
        )
    return {
        "status": "OK",
        "file": str(path),
        "slide_count": len(prs.slides),
        "slides": slides_out,
        "untrusted_data": True,
    }


def pptx_create(
    *,
    output_path: Path,
    title: str,
    subtitle: str = "",
    slides: list[dict[str, Any]],
) -> dict[str, Any]:
    """Create a polished widescreen 16:9 PowerPoint presentation (.pptx) with bullets, tables, and notes."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    bg_dark = RGBColor(0x0F, 0x17, 0x2A)
    accent = RGBColor(0x63, 0x66, 0xF1)
    text_dark = RGBColor(0x0F, 0x17, 0x2A)
    text_muted = RGBColor(0x47, 0x55, 0x69)
    white = RGBColor(0xFF, 0xFF, 0xFF)

    # 1. Cover Slide
    cover = prs.slides.add_slide(blank_layout)
    bg = cover.background.fill
    bg.solid()
    bg.fore_color.rgb = bg_dark

    # Accent bar
    bar = cover.shapes.add_shape(1, Inches(0.9), Inches(2.15), Inches(1.2), Inches(0.08))  # MSO_SHAPE.RECTANGLE=1
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent
    bar.line.fill.background()

    tb_title = cover.shapes.add_textbox(Inches(0.9), Inches(2.4), Inches(11.4), Inches(1.8))
    tf = tb_title.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = str(title)
    p0.font.name = "Microsoft YaHei"
    p0.font.size = Pt(40)
    p0.font.bold = True
    p0.font.color.rgb = white

    if subtitle:
        tb_sub = cover.shapes.add_textbox(Inches(0.9), Inches(4.3), Inches(11.0), Inches(1.1))
        tf_s = tb_sub.text_frame
        tf_s.word_wrap = True
        ps = tf_s.paragraphs[0]
        ps.text = str(subtitle)
        ps.font.name = "Microsoft YaHei"
        ps.font.size = Pt(18)
        ps.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # 2. Content Slides
    for idx, spec in enumerate(slides, start=1):
        sl = prs.slides.add_slide(blank_layout)
        # Top header bar
        hbar = sl.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        hbar.fill.solid()
        hbar.fill.fore_color.rgb = accent
        hbar.line.fill.background()

        heading = str(spec.get("heading") or f"第 {idx} 页")
        tb_h = sl.shapes.add_textbox(Inches(0.8), Inches(0.45), Inches(11.6), Inches(0.85))
        tf_h = tb_h.text_frame
        tf_h.word_wrap = True
        ph = tf_h.paragraphs[0]
        ph.text = heading
        ph.font.name = "Microsoft YaHei"
        ph.font.size = Pt(26)
        ph.font.bold = True
        ph.font.color.rgb = text_dark

        bullets = [str(b).strip() for b in (spec.get("bullets") or []) if str(b).strip()]
        table_spec = spec.get("table")
        top_cursor = 1.45

        if bullets:
            h_box = Inches(2.6 if table_spec else 5.2)
            tb_b = sl.shapes.add_textbox(Inches(0.85), Inches(top_cursor), Inches(11.5), h_box)
            tf_b = tb_b.text_frame
            tf_b.word_wrap = True
            for bi, btxt in enumerate(bullets):
                pb = tf_b.paragraphs[0] if bi == 0 else tf_b.add_paragraph()
                pb.text = f"•  {btxt}"
                pb.font.name = "Microsoft YaHei"
                pb.font.size = Pt(17 if not table_spec else 14.5)
                pb.font.color.rgb = text_muted
                pb.space_after = Pt(10)
            top_cursor += 2.75

        if isinstance(table_spec, dict):
            t_headers = [str(h) for h in (table_spec.get("headers") or [])]
            raw_rows = list(table_spec.get("rows") or [])
            t_rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in raw_rows]
            ncols = max(len(t_headers), max((len(r) for r in t_rows), default=0))
            nrows = (1 if t_headers else 0) + len(t_rows)
            if ncols > 0 and nrows > 0:
                tbl_shape = sl.shapes.add_table(
                    nrows, ncols, Inches(0.85), Inches(top_cursor), Inches(11.5), Inches(min(3.0, 0.48 * nrows))
                )
                tbl = tbl_shape.table
                r_off = 0
                if t_headers:
                    for ci, h in enumerate(t_headers):
                        cell = tbl.cell(0, ci)
                        cell.text = h
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = bg_dark
                        for p in cell.text_frame.paragraphs:
                            p.font.name = "Microsoft YaHei"
                            p.font.size = Pt(12.5)
                            p.font.bold = True
                            p.font.color.rgb = white
                    r_off = 1
                for ri, rvals in enumerate(t_rows):
                    for ci, val in enumerate(rvals[:ncols]):
                        cell = tbl.cell(ri + r_off, ci)
                        cell.text = str(val)
                        for p in cell.text_frame.paragraphs:
                            p.font.name = "Microsoft YaHei"
                            p.font.size = Pt(12)
                            p.font.color.rgb = text_dark

        notes = str(spec.get("notes") or "").strip()
        if notes:
            sl.notes_slide.notes_text_frame.text = notes

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    reopened = Presentation(str(output_path))
    return {
        "status": "OK",
        "filename": output_path.name,
        "slide_count": len(reopened.slides),
        "size_bytes": output_path.stat().st_size,
    }
