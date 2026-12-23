#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按归并表建投标文件骨架：一册一文件，套统一版式，方案册生成章节骨架。

用法：
    python build_framework.py <归并表.tsv> <输出目录> [--source 招标文件.docx] [--force]

归并表格式（制表符分隔，一行一册）：
    序号    册名    类型    章节或段号
    01      投标报价承诺和服务时限承诺    format   127-140
    12      采购工作方案    plan      一、对医院采购工作的认识与理解
    16      其他材料    blank

类型：
    plan    方案册：生成册名 + 章节骨架（章节用 | 分隔，"一、"级与"（一）"级自动识别）
    format  格式类：从 --source 按 body 子元素序号（含 w:p 与 w:tbl）整块 deepcopy，一字不改
    blank   只生成册名

版式：A4 / 页边距 2.5cm / 仿宋_GB2312 / 标题 16pt 加粗居中 / 正文 14pt /
      表格内 12pt（小四）/ 1.5 倍行距 / 段前段后 0 / 首行缩进 2 字符

大纲层级（与 02-拆册与骨架、build_toc 统一）：
    册名/编标题 outlineLvl=0；章标题（一、二、）=1；（一）及以下=9（退出大纲，不进导航）

写入：经 guard.protect() 检查同目录 ~$ 锁文件与外部改动（--force 可强制覆盖，仍先备份）。
"""
import sys
import os
import re
import argparse
from copy import deepcopy

import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

import guard  # noqa: E402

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
    """写 outlineLvl（0=一级 1=二级 9=退出大纲），已存在则覆盖。"""
    pPr = p._p.get_or_add_pPr()
    el = pPr.find(qn("w:outlineLvl"))
    if el is None:
        el = OxmlElement("w:outlineLvl")
        rPr = pPr.find(qn("w:rPr"))
        if rPr is not None:
            rPr.addprevious(el)
        else:
            pPr.append(el)
    el.set(qn("w:val"), str(level))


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
    grid = sec._sectPr.find(qn("w:docGrid"))
    if grid is not None:
        sec._sectPr.remove(grid)
    return d


def add_title(d, text, first=False):
    p = d.add_paragraph()
    base_para(p, indent=False)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if not first:
        p.paragraph_format.page_break_before = True
    r = p.add_run(text)
    set_run_font(r, TITLE_PT, True)
    set_outline(p, 0)  # 册名/编标题 = 一级大纲
    return p


def add_outline_item(d, text, level):
    p = d.add_paragraph()
    base_para(p)
    r = p.add_run(text)
    set_run_font(r, BODY_PT, True)
    set_outline(p, level)
    return p


def body_children(doc):
    return [c for c in doc.element.body.iterchildren()
            if c.tag in (qn("w:p"), qn("w:tbl"))]


def copy_format_range(src_doc, dst_doc, a, b):
    """按 body 子元素序号（w:p 与 w:tbl 都算）整块搬，插在 sectPr 之前。"""
    children = body_children(src_doc)
    body = dst_doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    for c in children[a:b + 1]:
        el = deepcopy(c)
        if sectPr is not None:
            sectPr.addprevious(el)
        else:
            body.append(el)


def build_volume(row, out_dir, src_doc, force=False):
    no, name, kind, extra = row
    d = setup_doc()
    try:
        title = f"{cn_num(int(no))}、{name}"
    except ValueError:
        title = f"{no}、{name}"
    add_title(d, title, first=True)

    if kind == "plan":
        for item in [x.strip() for x in extra.split("|") if x.strip()]:
            level = 1 if H1.match(item) else 9
            add_outline_item(d, item, level)
    elif kind == "format":
        if src_doc is None or not extra:
            raise SystemExit(f"{no} 为格式类，须给 --source 与段号范围")
        a, b = [int(x) for x in extra.split("-")]
        copy_format_range(src_doc, d, a, b)

    path = os.path.join(out_dir, f"{no}：{name}.docx")
    try:
        guard.protect(path, force=force, verbose=False)
    except guard.ProtectedFileError as e:
        print(f"  [拒写] {e}")
        return None
    d.save(path)
    guard.record(path)
    return path


def main(argv):
    ap = argparse.ArgumentParser(description="按归并表建投标文件骨架")
    ap.add_argument("config", help="归并表.tsv")
    ap.add_argument("out_dir", help="输出目录")
    ap.add_argument("--source", default=None, help="招标文件.docx（format 类取块用）")
    ap.add_argument("--force", action="store_true", help="覆盖被外部改过的文件（仍先备份）")
    args = ap.parse_args(argv[1:])

    os.makedirs(args.out_dir, exist_ok=True)

    src_doc = docx.Document(args.source) if args.source else None

    rows = []
    with open(args.config, encoding="utf-8") as fh:
        for line in fh:
            line = line.rstrip("\n")
            if not line.strip() or line.startswith("#"):
                continue
            parts = line.split("\t")
            while len(parts) < 4:
                parts.append("")
            rows.append(parts[:4])

    for row in rows:
        path = build_volume(row, args.out_dir, src_doc, args.force)
        if path:
            print("生成", os.path.basename(path))
    print(f"共 {len(rows)} 册 → {args.out_dir}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
