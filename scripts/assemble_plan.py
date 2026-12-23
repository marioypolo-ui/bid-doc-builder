#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""方案 .md 章节统一装配器（固定大纲 0/1/2/9 + 表题注强校验 + 写后门禁）。

用法：
    python assemble_plan.py --chapters-dir <章节md目录> --out <目标docx>
        [--book-title "十六、服务方案"] [--no-post-check]

约束（回写自多轮方案返工）：
    - 大纲固定：# 篇 0、## 章 1、###（一）2、#### 1. 及以下 9（严禁设 3—8）。
    - 每张表正上方须紧邻独立题注行 "表 X-Y　表名"，缺题注即中止，不带病入 docx。
    - 写入走 guard.atomic_save（指纹检查 + SMB 兼容），不整篇重建覆盖已有文件。
    - 默认装配后自动串联 check_docx.py 与 check_plan_quality.py。
"""
import os
import re
import sys
import glob
import argparse
import subprocess

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import new_doc, fmt_para, fmt_cell_para, set_tbl_fixed, set_outline, style_run
from docx.enum.text import WD_ALIGN_PARAGRAPH

CAP_RE = re.compile(r"^表\s*[0-9０-９]+(?:\s*[-－—.．]\s*[0-9０-９]+)?")
SEP_RE = re.compile(r"^:?-+:?$")


def add_para(doc, text, kind="body"):
    p = doc.add_paragraph()
    sizes = {
        "book": (16, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 0),
        "part": (16, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 0),
        "chapter": (14, True, None, 2, 1),
        "sec2": (14, True, None, 2, 2),
        "sec3": (14, True, None, 2, 9),
        "caption": (12, True, WD_ALIGN_PARAGRAPH.CENTER, 0, None),
        "body": (14, False, None, 2, None),
    }
    size, bold, align, indent, level = sizes[kind]
    r = p.add_run(text)
    style_run(r, size=size, bold=bold)
    fmt_para(p, size=size, bold=bold, align=align, indent=indent)
    if level is not None:
        set_outline(p, level)
    if kind in ("book", "part"):
        p.paragraph_format.page_break_before = True
    return p


def add_table(doc, rows):
    if not rows:
        return
    ncol = max(len(r) for r in rows)
    t = doc.add_table(rows=len(rows), cols=ncol)
    t.style = "Table Grid"
    for ri, row in enumerate(rows):
        for ci in range(ncol):
            cell = t.cell(ri, ci)
            cell.text = ""
            p = cell.paragraphs[0]
            r = p.add_run(row[ci] if ci < len(row) else "")
            style_run(r, size=12, bold=(ri == 0))
            fmt_cell_para(p, size=12, bold=(ri == 0))
    set_tbl_fixed(t)
    return t


def parse_md(doc, path, require_captions=True):
    with open(path, encoding="utf-8") as f:
        lines = f.read().split("\n")
    tbl_buf = []
    last_line = ""
    problems = []

    def flush():
        nonlocal tbl_buf
        if tbl_buf:
            if require_captions and not CAP_RE.match(last_line.strip()):
                problems.append(f"{os.path.basename(path)}: 表（{len(tbl_buf)}行）上方缺 表 X-X 题注")
            add_table(doc, tbl_buf)
            tbl_buf = []

    for raw in lines:
        s = raw.strip()
        if not s:
            flush()
            last_line = ""
            continue
        if s.startswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            if all(SEP_RE.match(c) for c in cells):
                continue
            tbl_buf.append(cells)
            continue
        flush()
        if s.startswith("# "):
            add_para(doc, s[2:].strip(), "part")
        elif s.startswith("## "):
            add_para(doc, s[3:].strip(), "chapter")
        elif s.startswith("### "):
            add_para(doc, s[4:].strip(), "sec2")
        elif s.startswith("#### "):
            add_para(doc, s[5:].strip(), "sec3")
        elif CAP_RE.match(s):
            add_para(doc, s, "caption")
        else:
            add_para(doc, s, "body")
        last_line = s
    flush()
    return problems


def post_check(out):
    for script in ("check_docx.py", "check_plan_quality.py"):
        cmd = [sys.executable, os.path.join(_HERE, script), out]
        print("[post-check]", " ".join(cmd))
        rc = subprocess.call(cmd)
        if rc != 0:
            raise RuntimeError(f"{script} 未通过（exit {rc}）")


def main(argv):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--chapters-dir", required=True, help="章节 .md 目录，按文件名排序")
    ap.add_argument("--out", required=True, help="目标 .docx 路径")
    ap.add_argument("--book-title", default="", help="册名总标题（生成 P0 大纲级别）")
    ap.add_argument("--no-post-check", action="store_true", help="跳过装配后门禁（不推荐）")
    args = ap.parse_args(argv[1:])

    files = sorted(glob.glob(os.path.join(args.chapters_dir, "*.md")))
    if not files:
        print("没有找到章节 .md")
        return 2

    doc = new_doc()
    if args.book_title:
        add_para(doc, args.book_title, "book")
    problems = []
    for f in files:
        print("装配:", os.path.basename(f))
        problems.extend(parse_md(doc, f))
    if problems:
        print("[中止] 表题注校验未通过：")
        for p in problems:
            print("  -", p)
        return 1

    from guard import atomic_save
    atomic_save(doc, args.out)
    print("已保存:", args.out, "段落", len(doc.paragraphs), "表格", len(doc.tables))
    if not args.no_post_check:
        post_check(args.out)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
