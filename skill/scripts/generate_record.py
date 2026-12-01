#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按听课记录原表版式生成 Word 文档，并维护跨会话序号。

用法：
    python generate_record.py --data <json路径> [--index N] [--output-dir DIR]
    python generate_record.py --peek [--output-dir DIR]

JSON 字段：学科、授课人、听课班级、课题、听课时间、教学过程、评析、反思与总结
"""
import argparse
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

DEFAULT_OUTPUT_DIR = Path.cwd()  # 默认当前目录；推荐始终用 --output-dir 显式指定
COUNTER_FILENAME = ".听课记录序号.txt"

FIELDS = ["学科", "授课人", "听课班级", "课题", "听课时间", "教学过程", "评析", "反思与总结"]

# 小标题识别：行首「标题：」结构即加粗，不限于固定词表，兼容任意环节叫法。
# 条件：冒号前为 2~25 字、且不含句末标点/逗号（避免把正文误判为标题）。
_SUB_GENERIC_RE = re.compile(r"^([^：:。！？；，,]{2,25})[：:]")


def split_subheading(line):
    """识别行首小标题（到第一个冒号为止），返回(标题含冒号, 剩余)；否则返回(None, 整行)。"""
    m = _SUB_GENERIC_RE.match(line)
    if not m:
        return None, line
    return m.group(0), line[m.end():]


def counter_path(output_dir: Path) -> Path:
    return output_dir / COUNTER_FILENAME


def read_counter(output_dir: Path) -> int:
    p = counter_path(output_dir)
    if not p.exists():
        return 1
    try:
        value = int(p.read_text(encoding="utf-8").strip())
        return value if value >= 1 else 1
    except (ValueError, OSError):
        return 1


def write_counter(output_dir: Path, value: int) -> None:
    counter_path(output_dir).write_text(str(value), encoding="utf-8")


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
        p.paragraph_format.first_line_indent = Cm(0.74)  # 首行缩进2字符（五号字约0.74cm）
    if not text:
        return p
    if subheading:
        title, rest = split_subheading(line=text)
        if title:
            _set_font(p.add_run(title), size=size, bold=True)
            _set_font(p.add_run(rest), size=size, bold=False)
            return p
    _set_font(p.add_run(text), size=size, bold=bold)
    return p


def _fill_cell(cell, first_text, more_lines=(), bold_first=False, align=WD_ALIGN_PARAGRAPH.LEFT,
               first_line_indent=False, subheadings=False):
    """清空单元格后写入：首行 + 若干后续行。"""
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


def build_document(data: dict, index: int, output_dir: Path) -> Path:
    doc = Document()

    sec = doc.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.2)
    sec.bottom_margin = Cm(2.2)
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.4)

    # 正文默认字体
    normal = doc.styles["Normal"]
    normal.font.name = "宋体"
    normal.font.size = Pt(10.5)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(8)
    _set_font(title.add_run(f"听课记录（{index}）"), name="黑体", size=16, bold=True)

    # 表格：6 列，与原表每列 71pt 的宽度一致
    table = doc.add_table(rows=5, cols=6)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for row in table.rows:
        for cell in row.cells:
            _set_cell_width(cell, 71)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    center = WD_ALIGN_PARAGRAPH.CENTER

    # 第一行：学科 / 授课人 / 听课班级
    row = table.rows[0]
    for idx, label in [(0, "学科"), (2, "授课人"), (4, "听课班级")]:
        _fill_cell(row.cells[idx], label, bold_first=True, align=center)
        _fill_cell(row.cells[idx + 1], data.get(label, "") or "", align=center)

    # 第二行：课题 / 听课时间（各跨 2 列）
    row = table.rows[1]
    c_subject = row.cells[1].merge(row.cells[2])
    c_time = row.cells[4].merge(row.cells[5])
    _fill_cell(row.cells[0], "课题", bold_first=True, align=center)
    _fill_cell(c_subject, data.get("课题", "") or "", align=center)
    _fill_cell(row.cells[3], "听课时间", bold_first=True, align=center)
    _fill_cell(c_time, data.get("听课时间", "") or "", align=center)

    # 第三至五行：教学过程 / 评析 / 反思与总结（整行合并）
    # 教学过程、评析：行首小标题加粗；反思与总结：正文首行缩进2字符
    big_rows = [
        (2, "教学过程", data.get("教学过程", "") or "", False, True),
        (3, "评析", data.get("评析", "") or "", False, True),
        (4, "反思与总结", data.get("反思与总结", "") or "", True, False),
    ]
    for row_idx, label, body, indent, subhead in big_rows:
        row = table.rows[row_idx]
        cell = row.cells[0]
        for i in range(1, 6):
            cell = cell.merge(row.cells[i])
        lines = [line for line in body.split("\n")] or [""]
        _fill_cell(cell, label, more_lines=lines, bold_first=True,
                   first_line_indent=indent, subheadings=subhead,
                   align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        # 行高随内容自适应，不设固定最小高度（避免文字下方出现大片空白）
        row.height_rule = WD_ROW_HEIGHT_RULE.AUTO

    output_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_dir / f"听课记录_{index}.docx"
    doc.save(out_path)
    return out_path


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="生成电子听课记录 Word 文档")
    ap.add_argument("--data", help="包含八个字段文本的 JSON 文件路径")
    ap.add_argument("--output-dir", default=str(DEFAULT_OUTPUT_DIR), help="输出目录")
    ap.add_argument("--index", type=int, default=None, help="手动指定序号，覆盖自动计数")
    ap.add_argument("--peek", action="store_true", help="只查看下一次将使用的序号")
    args = ap.parse_args()

    output_dir = Path(args.output_dir)
    current = read_counter(output_dir)

    if args.peek:
        print(json.dumps({"next_index": current, "output_dir": str(output_dir)}, ensure_ascii=False))
        return 0

    if not args.data:
        ap.error("需要 --data 指定 JSON 文件，或使用 --peek 查看序号")

    data_path = Path(args.data)
    if not data_path.exists():
        ap.error(f"JSON 文件不存在：{data_path}")
    data = json.loads(data_path.read_text(encoding="utf-8"))

    missing = [f for f in FIELDS if f not in data]
    if missing:
        print(f"警告：JSON 缺少字段 {missing}，将按空值处理", file=sys.stderr)

    index = args.index if args.index is not None else current
    if index < 1:
        ap.error("序号必须为正整数")

    out_path = output_dir / f"听课记录_{index}.docx"
    overwritten = out_path.exists()
    build_document(data, index, output_dir)

    # 计数器只前进不后退
    next_index = max(current, index + 1)
    write_counter(output_dir, next_index)

    print(json.dumps({
        "path": str(out_path),
        "index": index,
        "next_index": next_index,
        "overwritten": overwritten,
        "blank_fields": [f for f in FIELDS if not str(data.get(f, "")).strip()],
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
