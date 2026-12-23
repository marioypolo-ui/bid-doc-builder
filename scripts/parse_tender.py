#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""招标文件解析助手：抽出四张表的候选内容，供人工确认后定稿。

用法：
    python parse_tender.py <招标文件.docx|.pdf> [-o 输出.md]

产出：
    文档概览 / 候选·投标文件构成 / 候选·评分表 / 候选·资格条件 / 候选·废标条款
每条带段号（P123）或表坐标（T2），便于回查原文。

支持 .docx 与 .pdf（PDF 用 pymupdf 抽文本，无表格解析）。
注意：本脚本只做候选抽取，不判断完整性。四张表必须人工核对后写入 01_解析.md。
"""
import sys
import os
import re
import argparse
import docx

CHAPTER = re.compile(r"^第[一二三四五六七八九十百]+章")
NUMBERED = re.compile(r"^[（(]?\d+(\.\d+)*[）).、]?\s*\S")
SCORE_HEADER = re.compile(r"分值|评分|得分|标准|档次")
QUALIFY = re.compile(r"资格")
DISQUALIFY = re.compile(r"无效投标|否决|废标|按无效|不予受理|视为无效")
COMPOSE = re.compile(r"(?:投标|响应|参选|申请)文件的?(?:构成|组成|应包括|由)")

MAX_BLOCK = 60


def load(path):
    """返回 (docx_doc 或 None, paras=[(i, text)])。PDF 时 docx_doc 为 None。"""
    if path.lower().endswith(".pdf"):
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz
        doc = fitz.open(path)
        paras = []
        i = 0
        for page in doc:
            for line in page.get_text().split("\n"):
                line = line.strip()
                if line:
                    paras.append((i, line))
                    i += 1
        doc.close()
        return None, paras
    d = docx.Document(path)
    paras = [(i, p.text.strip()) for i, p in enumerate(d.paragraphs) if p.text.strip()]
    return d, paras


def block_after(paras, start, limit=MAX_BLOCK):
    """从 start 之后收集编号条目，遇到下一章标题即停。"""
    out = []
    for i, t in paras:
        if i <= start:
            continue
        if CHAPTER.match(t):
            break
        if NUMBERED.match(t) or len(out) < 3:
            out.append((i, t))
        elif out:
            break
        if len(out) >= limit:
            break
    return out


def find_blocks(paras, pattern):
    hits = []
    for i, t in paras:
        if pattern.search(t) and len(t) < 120:
            hits.append((i, t))
    return hits


def uniq_cells(row):
    out, seen = [], set()
    for c in row.cells:
        if id(c._tc) in seen:
            out.append(out[-1] if out else c)
        else:
            seen.add(id(c._tc))
            out.append(c)
    return out


def table_to_md(table, ti, max_rows=80):
    rows = []
    for row in table.rows[:max_rows]:
        cells = [c.text.strip().replace("\n", " ") for c in uniq_cells(row)]
        rows.append(cells)
    if not rows:
        return ""
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    out = [f"**表 T{ti}**（{len(table.rows)} 行）", ""]
    out.append("| " + " | ".join(rows[0]) + " |")
    out.append("|" + "---|" * width)
    for r in rows[1:]:
        out.append("| " + " | ".join(r) + " |")
    return "\n".join(out)


def main(argv):
    ap = argparse.ArgumentParser(description="招标文件解析助手（候选抽取）")
    ap.add_argument("src", help="招标文件 .docx 或 .pdf")
    ap.add_argument("-o", "--output", default=None)
    args = ap.parse_args(argv[1:])

    src = args.src
    out_path = args.output

    d, paras = load(src)
    lines = []
    add = lines.append

    add(f"# 招标文件解析草稿: {os.path.basename(src)}")
    add("")
    add(f"- 段落数（非空）：{len(paras)}")
    if d is not None:
        add(f"- 表格数：{len(d.tables)}")
    else:
        add("- 表格数：PDF 不解析表格（请人工核对评分表）")
    add("")
    add("> 本文件为脚本草稿，四张表须人工核对后定稿。")
    add("")

    add("## 章节标题")
    add("")
    chap = [(i, t) for i, t in paras if CHAPTER.match(t)]
    if not chap and d is not None:
        chap = [(i, t) for i, t in paras
                if d.paragraphs[i].style.name.startswith(("Heading", "标题"))]
    for i, t in chap[:60]:
        add(f"- P{i} {t}")
    if not chap:
        add("_未识别到章节标题（本文档可能用阿拉伯数字编号），请查看下方候选条款_")
    add("")

    add("## 候选·投标文件构成")
    add("")
    hits = find_blocks(paras, COMPOSE)
    if not hits:
        add("_未命中，请人工定位「投标文件的构成」条款_")
    for i, t in hits[:3]:
        add(f"### 命中 P{i}: {t}")
        add("")
        for j, u in block_after(paras, i, limit=40):
            add(f"- P{j} {u}")
        add("")

    add("## 候选·评分表")
    add("")
    found = False
    if d is not None:
        for ti, table in enumerate(d.tables):
            head = " ".join(c.text for r in table.rows[:2] for c in r.cells)
            if SCORE_HEADER.search(head):
                found = True
                add(table_to_md(table, ti))
                add("")
                add("_含分值的列须核对合计是否等于招标文件标明的总分_")
                add("")
    if not found:
        add("_未识别到评分表，请人工定位评标办法章节_")
        add("")

    add("## 候选·资格条件")
    add("")
    hits = find_blocks(paras, QUALIFY)
    if not hits:
        add("_未命中_")
    for i, t in hits[:5]:
        add(f"### 命中 P{i}: {t}")
        add("")
        for j, u in block_after(paras, i, limit=20):
            add(f"- P{j} {u}")
        add("")

    add("## 候选·废标条款")
    add("")
    hits = [(i, t) for i, t in paras if DISQUALIFY.search(t)]
    if not hits:
        add("_未命中，务必人工核查「无效投标」「废标」章节_")
    for i, t in hits[:40]:
        add(f"- P{i} {t}")
    add("")

    text = "\n".join(lines)
    if out_path:
        with open(out_path, "w", encoding="utf-8") as fh:
            fh.write(text)
        print(f"写入 {out_path}（{len(text)} 字）")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
