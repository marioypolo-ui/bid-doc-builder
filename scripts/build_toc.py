#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成投标文件目录：册名 + 页码，可选展开方案册的一级标题（附录不列）。

用法：
    python build_toc.py <投标文件目录> --pagemap 页码表.md -o 目录.docx \
        [--expand 12,13,14,15] [--note "页码说明"]

页码来自 paginate.py 生成的页码表；展开项页码由该册 PDF 逐页定位后叠加册起始页得到。
目录不写"方案"这类自指词，条目文字直接取各册首段的册名。

版式：A4／边距 2.5cm／仿宋_GB2312／标题 16pt 加粗居中／条目 14pt／1.5 倍行距／
      右制表位 8844 twips 点线引导；子条目左缩进 2 字符（28pt）。
"""
import sys
import os
import re
import glob
import docx
import fitz
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn

FONT = "仿宋_GB2312"
TAB_POS = 8844  # twips，与既有目录一致
OUTLINE = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}outlineLvl"


def set_font(run, size=14, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        from docx.oxml import OxmlElement
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), FONT)
    rFonts.set(qn("w:ascii"), FONT)
    rFonts.set(qn("w:hAnsi"), FONT)


def parse_pagemap(path):
    rows = []
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            m = re.match(r"\|\s*(\d+)\s*\|\s*(.+?)\s*\|\s*(\d+)\s*\|\s*(\d+|—)\s*\|", line)
            if m:
                rows.append({"no": int(m.group(1)), "file": m.group(2),
                             "pages": int(m.group(3)),
                             "start": None if m.group(4) == "—" else int(m.group(4))})
    return rows


def outline_titles(path, drop=None):
    """取方案册一级标题展开目录。

    现行大纲口径：册名 outlineLvl=0，章标题（一、二、）outlineLvl=1。
    旧稿可能仍把章标题写成 0：当全文没有 1 级时回退读 0 级（册名首段已按 drop 排除）。
    """
    d = docx.Document(path)
    lv1, lv0 = [], []
    for p in d.paragraphs:
        pPr = p._p.pPr
        if pPr is None:
            continue
        el = pPr.find(OUTLINE)
        if el is None:
            continue
        val = el.get(qn("w:val"))
        t = p.text.strip()
        if not t:
            continue
        if t.startswith("附录"):
            continue
        if drop and t == drop:
            continue
        if val == "1":
            lv1.append(t)
        elif val == "0":
            lv0.append(t)
    return lv1 if lv1 else lv0


def heading_pages(pdf_path, titles):
    """返回 {标题: 页序号}，页序号从 1 开始。"""
    doc = fitz.open(pdf_path)
    result = {}
    pages = [re.sub(r"\s+", "", page.get_text()) for page in doc]
    for t in titles:
        key = re.sub(r"\s+", "", t)[:12]
        for i, text in enumerate(pages, 1):
            if key and key in text:
                result[t] = i
                break
    doc.close()
    return result


def add_entry(d, text, page, indent=False):
    p = d.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.left_indent = Pt(28) if indent else Pt(0)
    pf.tab_stops.add_tab_stop(Pt(TAB_POS / 20), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    r = p.add_run(text)
    set_font(r, 14)
    r.add_tab()
    r2 = p.add_run(str(page))
    set_font(r2, 14)
    return p


def main(argv):
    import argparse
    ap = argparse.ArgumentParser(description="生成投标文件目录：册名 + 页码，可选展开方案册一级标题")
    ap.add_argument("root", help="投标文件目录")
    ap.add_argument("--pagemap", required=True, help="页码表.md（paginate.py 生成）")
    ap.add_argument("-o", "--output", default=None, help="输出目录 docx")
    ap.add_argument("--expand", default="", help="要展开一级标题的册序号，逗号分隔，如 12,13,14")
    ap.add_argument("--note", default="", help="页码说明")
    args = ap.parse_args(argv[1:])

    root, pg = args.root, args.pagemap
    out = args.output if args.output else os.path.join(root, "00：目录.docx")
    expand = args.expand
    note = args.note
    expand_set = {int(x) for x in expand.split(",") if x.strip().isdigit()}

    rows = [r for r in parse_pagemap(pg) if r["start"] is not None]
    if not rows:
        print("页码表里没有可用行")
        return 2

    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for a in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(sec, a, Cm(2.5))
    normal = d.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(14)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    t = d.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_before = Pt(0)
    t.paragraph_format.space_after = Pt(0)
    set_font(t.add_run("目\u3000\u3000录"), 16, True)
    d.add_paragraph()

    for r in rows:
        path = os.path.join(root, r["file"])
        title = ""
        if os.path.exists(path):
            for p in docx.Document(path).paragraphs:
                if p.text.strip():
                    title = p.text.strip()
                    break
        title = title or os.path.splitext(r["file"])[0]
        title = re.sub(r"^\d+[：:]\s*", "", title)
        add_entry(d, title, r["start"])

        if r["no"] in expand_set and os.path.exists(path):
            pdf = os.path.join(os.path.dirname(pg), f"toc_{r['no']:02d}.pdf")
            heads = outline_titles(path, drop=title)
            if heads:
                from office_com import export_pdf
                export_pdf(path, pdf)
                pages = heading_pages(pdf, heads)
                for h in heads:
                    if h in pages:
                        add_entry(d, h, r["start"] + pages[h] - 1, indent=True)

    if note:
        d.add_paragraph()
        p = d.add_paragraph()
        p.paragraph_format.line_spacing = 1.5
        set_font(p.add_run(note), 12)

    d.save(out)
    print(f"写入 {out}，条目 {len(d.paragraphs)} 段")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
