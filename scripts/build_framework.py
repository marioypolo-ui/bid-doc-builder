#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按归并表建投标文件骨架：一册一文件，套统一版式，方案册生成章节骨架。

用法：
    python build_framework.py <归并表.tsv> <输出目录> [--source 招标文件.docx] [--cover]

归并表格式（制表符分隔，一行一册）：
    序号    册名    类型    章节或段号
    01      投标报价承诺和服务时限承诺    format   127-140
    12      采购工作方案    plan      一、对医院采购工作的认识与理解
    16      其他材料    blank

类型：
    plan    方案册：生成册名 + 章节骨架（章节用 | 分隔，"一、"级与"（一）"级自动识别）
    format  格式类：从 --source 指定段号范围整块 deepcopy，一字不改
    blank   只生成册名

版式：A4 / 页边距 2.5cm / 仿宋_GB2312 / 标题 16pt 加粗居中 / 正文 14pt /
      表格内 12pt（小四）/ 1.5 倍行距 / 段前段后 0 / 首行缩进 2 字符
      字号与行距的唯一出处见 references/08-既定口径与红线.md 第 61 条
"""
import sys
import os
import re
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from copy import deepcopy

FONT = "仿宋_GB2312"
BODY_PT = 14
TITLE_PT = 16
INDENT_PT = 28
H1 = re.compile(r"^[一二三四五六七八九十]+、")
H2 = re.compile(r"^（[一二三四五六七八九十]+）")
CN = "〇一二三四五六七八九"


def cn_num(n):
    if n < 10:
        return CN[n]
    if n < 20:
        return "十" + (CN[n % 10] if n % 10 else "")
    return CN[n // 10] + "十" + (CN[n % 10] if n % 10 else "")


def set_run_font(run, size=BODY_PT, bold=None):
    run.font.name = FONT
    run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), FONT)
    rFonts.set(qn("w:ascii"), FONT)
    rFonts.set(qn("w:hAnsi"), FONT)


def base_para(p, indent=True):
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(INDENT_PT) if indent else Pt(0)


def set_outline(p, level):
    pPr = p._p.get_or_add_pPr()
    el = OxmlElement("w:outlineLvl")
    el.set(qn("w:val"), str(level))
    pPr.append(el)


def setup_doc():
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width = Cm(21)
    sec.page_height = Cm(29.7)
    for attr in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(sec, attr, Cm(2.5))

    normal = d.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(BODY_PT)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    return d


def add_title(d, text, first=False):
    p = d.add_paragraph()
    base_para(p, indent=False)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if not first:
        p.paragraph_format.page_break_before = True
    r = p.add_run(text)
    set_run_font(r, TITLE_PT, True)
    return p


def add_outline_item(d, text, level):
    p = d.add_paragraph()
    base_para(p)
    r = p.add_run(text)
    set_run_font(r, BODY_PT, True)
    set_outline(p, level)
    return p


def build_volume(row, out_dir, src_doc):
    no, name, kind, extra = row
    d = setup_doc()
    try:
        title = f"{cn_num(int(no))}、{name}"
    except ValueError:
        title = f"{no}、{name}"
    add_title(d, title, first=True)

    if kind == "plan":
        for item in [x.strip() for x in extra.split("|") if x.strip()]:
            level = 0 if H1.match(item) else (1 if H2.match(item) else 1)
            add_outline_item(d, item, level)
    elif kind == "format":
        if src_doc is None or not extra:
            raise SystemExit(f"{no} 为格式类，须给 --source 与段号范围")
        a, b = [int(x) for x in extra.split("-")]
        for p in src_doc.paragraphs[a:b + 1]:
            d.element.body.append(deepcopy(p._p))

    path = os.path.join(out_dir, f"{no}：{name}.docx")
    d.save(path)
    return path


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("-")]
    if len(args) < 2:
        print(__doc__)
        return 2
    cfg, out_dir = args[0], args[1]
    os.makedirs(out_dir, exist_ok=True)

    src_doc = None
    if "--source" in argv:
        src_doc = docx.Document(argv[argv.index("--source") + 1])

    rows = []
    with open(cfg, encoding="utf-8") as fh:
        for line in fh:
            line = line.rstrip("\n")
            if not line.strip() or line.startswith("#"):
                continue
            parts = line.split("\t")
            while len(parts) < 4:
                parts.append("")
            rows.append(parts[:4])

    for row in rows:
        path = build_volume(row, out_dir, src_doc)
        print("生成", os.path.basename(path))
    print(f"共 {len(rows)} 册 → {out_dir}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
