# -*- coding: utf-8 -*-
"""文档生成：内置版式 + 用户自定义 .docx 模板，两者都遵守同样的排版规则。"""
import re
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from .config import next_index, set_index

FIELDS = ["学科", "授课人", "听课班级", "课题", "听课时间", "教学过程", "评析", "反思与总结"]

_SUB_GENERIC_RE = re.compile(r"^([^：:。！？；，,]{2,25})[：:]")


def split_subheading(line):
    m = _SUB_GENERIC_RE.match(line)
    if not m:
        return None, line
    return m.group(0), line[m.end():]


def _set_font(run, name="宋体", size=10.5, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)


def _write_paragraph(p, text, bold=False, size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT,
                     first_line_indent=False, subheading=False):
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.25
    if first_line_indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    if not text:
        return p
    if subheading:
        title, rest = split_subheading(text)
        if title:
            _set_font(p.add_run(title), size=size, bold=True)
            _set_font(p.add_run(rest), size=size, bold=False)
            return p
    _set_font(p.add_run(text), size=size, bold=bold)
    return p


def _fill_cell(cell, first_text, more_lines=(), bold_first=False, align=WD_ALIGN_PARAGRAPH.LEFT,
               first_line_indent=False, subheadings=False):
    cell.text = ""
    _write_paragraph(cell.paragraphs[0], first_text, bold=bold_first, align=align)
    for line in more_lines:
        _write_paragraph(cell.add_paragraph(), line, align=align,
                         first_line_indent=first_line_indent, subheading=subheadings)


def _set_cell_width(cell, width_pt):
    cell.width = Pt(width_pt)
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = tc_pr.makeelement(qn("w:tcW"), {})
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(int(width_pt * 20)))
    tc_w.set(qn("w:type"), "dxa")


def _build_builtin(data: dict, index: int) -> Document:
    """内置版式：与原表一致的六列表格 + 三大模块。"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    sec.left_margin = sec.right_margin = Cm(2.4)

    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(10.5)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(8)
    _set_font(title.add_run(f"听课记录（{index}）"), name="黑体", size=16, bold=True)

    table = doc.add_table(rows=5, cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for row in table.rows:
        for cell in row.cells:
            _set_cell_width(cell, 71)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    center = WD_ALIGN_PARAGRAPH.CENTER
    row = table.rows[0]
    for idx, label in [(0, "学科"), (2, "授课人"), (4, "听课班级")]:
        _fill_cell(row.cells[idx], label, bold_first=True, align=center)
        _fill_cell(row.cells[idx + 1], data.get(label, "") or "", align=center)

    row = table.rows[1]
    c_subject = row.cells[1].merge(row.cells[2])
    c_time = row.cells[4].merge(row.cells[5])
    _fill_cell(row.cells[0], "课题", bold_first=True, align=center)
    _fill_cell(c_subject, data.get("课题", "") or "", align=center)
    _fill_cell(row.cells[3], "听课时间", bold_first=True, align=center)
    _fill_cell(c_time, data.get("听课时间", "") or "", align=center)

    big_rows = [
        (2, "教学过程", False, True),
        (3, "评析", False, True),
        (4, "反思与总结", True, False),
    ]
    for row_idx, label, indent, subhead in big_rows:
        row = table.rows[row_idx]
        cell = row.cells[0]
        for i in range(1, 6):
            cell = cell.merge(row.cells[i])
        lines = (data.get(label, "") or "").split("\n") or [""]
        _fill_cell(cell, label, more_lines=lines, bold_first=True,
                   first_line_indent=indent, subheadings=subhead,
                   align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        # 行高随内容自适应，不设固定最小高度（避免文字下方出现大片空白）
        row.height_rule = WD_ROW_HEIGHT_RULE.AUTO
    return doc


def _cell_text_contains(cell, keyword):
    return keyword in cell.text


def _build_from_template(template_path: str | Path, data: dict, index: int) -> Document:
    """用户自定义模板：识别表头文字，填入相邻单元格；无法识别时回退内置版式。"""
    doc = Document(str(template_path))
    target = None
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                if _cell_text_contains(c, "学科") and _cell_text_contains(c, "授课人"):
                    target = t
                    break
            if target:
                break
        if target:
            break
    if target is None:
        return _build_builtin(data, index)

    # 标题里的序号同步
    for p in doc.paragraphs:
        if "听课记录" in p.text:
            for run in p.runs:
                run.text = re.sub(r"（\d+）", f"（{index}）", run.text)

    single = ["学科", "授课人", "听课班级", "课题", "听课时间"]
    for row in target.rows:
        cells = row.cells
        for i, cell in enumerate(cells):
            txt = cell.text.strip()
            for key in single:
                if txt == key:
                    for j in range(i + 1, len(cells)):
                        if cells[j].text.strip() in FIELDS:
                            break
                        val = data.get(key, "") or ""
                        cells[j].text = val
                        for p in cells[j].paragraphs:
                            for run in p.runs:
                                _set_font(run)
                        break

    # 大模块：找包含模块名且带说明文字的单元格，整体替换
    for row in target.rows:
        for cell in row.cells:
            txt = cell.text.strip()
            for key in ["教学过程", "评析", "反思与总结"]:
                if txt.startswith(key) and len(txt) > len(key) and ("填写" in txt or "记录" in txt or len(txt) < 120):
                    lines = (data.get(key, "") or "").split("\n") or [""]
                    indent = key == "反思与总结"
                    subhead = key in ("教学过程", "评析")
                    _fill_cell(cell, key, more_lines=lines, bold_first=True,
                               first_line_indent=indent, subheadings=subhead,
                               align=WD_ALIGN_PARAGRAPH.JUSTIFY)
                    break
    return doc


def generate(data: dict, output_dir: str | Path, index: int | None = None,
             template_path: str | Path | None = None) -> dict:
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    idx = index if index is not None else next_index(output_dir)

    if template_path and Path(template_path).exists():
        doc = _build_from_template(template_path, data, idx)
    else:
        doc = _build_builtin(data, idx)

    out_path = output_dir / f"听课记录_{idx}.docx"
    doc.save(str(out_path))
    current = next_index(output_dir)
    set_index(output_dir, max(current, idx + 1))
    return {
        "path": str(out_path),
        "index": idx,
        "next_index": max(current, idx + 1),
        "blank_fields": [f for f in FIELDS if not str(data.get(f, "")).strip()],
    }
