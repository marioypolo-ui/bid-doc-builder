#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统计各册页数，生成页码表与目录反填依据。

用法：
    python paginate.py <投标文件目录> [-o 页码表.md] [--only 01,02,12] [--pdf]

规则（默认口径）：
    封面（00：封面）与目录（00：目录）不编页码；
    正文第一册首页为第 1 页，连续编码。

页数取自 WPS/Word 的 ComputeStatistics(2)，不用 docx 内部 app.xml 的 Pages
（该值常严重失真，曾出现 259 页的册记为 1 页）。

目录递归（支持分册/分部成文）：子目录内的 docx 一并纳入，页码表按相对路径记录。
--pdf 额外导出 PDF 到 <目录>/../tmp/verify_pdf 供版面复核。
"""
import sys
import os
import re
import argparse

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402

SKIP = re.compile(r"^00[：:]")


def sort_key(f, root):
    name = os.path.basename(f)
    m = re.match(r"^(\d+)", name)
    rel = os.path.relpath(f, root).replace("\\", "/")
    return (int(m.group(1)) if m else 999, rel)


def collect(root, only=None):
    files, _ = collect_docx([root])
    files = sorted(files, key=lambda f: sort_key(f, root))
    if only:
        keep = {x.strip() for x in only.split(",") if x.strip()}
        files = [f for f in files if str(sort_key(f, root)[0]) in keep]
    return files


def main(argv):
    ap = argparse.ArgumentParser(description="统计各册页数，生成页码表")
    ap.add_argument("root", help="投标文件目录")
    ap.add_argument("-o", "--output", default=None, help="页码表.md 输出路径")
    ap.add_argument("--only", default=None, help="只统计指定序号册，逗号分隔")
    ap.add_argument("--pdf", action="store_true", help="额外导出 PDF 供版面复核")
    args = ap.parse_args(argv[1:])

    files = collect(args.root, args.only)
    if not files:
        print("没有找到 docx")
        return 2

    from office_com import page_counts, export_pdf
    pages_map, prog = page_counts(files)
    print(f"使用 {prog} 统计页数")

    rows = []
    for f in files:
        rel = os.path.relpath(f, args.root).replace("\\", "/")
        pages = pages_map[f]
        body = not SKIP.match(os.path.basename(f))
        rows.append({"name": rel, "pages": pages, "body": body,
                     "no": sort_key(f, args.root)[0]})
        print(f"{rel}\t{pages} 页")

    start = 1
    for r in rows:
        if r["body"]:
            r["start"] = start
            start += r["pages"]
        else:
            r["start"] = None
    total = start - 1

    lines = ["# 页码表", "",
             f"- 册数：{len(rows)}",
             f"- 正文合计：{total} 页（封面与目录不计）",
             "",
             "| 序 | 册 | 页数 | 起始页 |",
             "|---|---|---|---|"]
    for r in rows:
        s = "—" if r["start"] is None else str(r["start"])
        lines.append(f"| {r['no']:02d} | {r['name']} | {r['pages']} | {s} |")
    text = "\n".join(lines)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as fh:
            fh.write(text)
        print(f"写入 {args.output}；正文合计 {total} 页")
    else:
        print(text)

    if args.pdf:
        outdir = os.path.join(os.path.dirname(os.path.abspath(args.root)), "tmp", "verify_pdf")
        os.makedirs(outdir, exist_ok=True)
        for f in files:
            stem = os.path.splitext(os.path.basename(f))[0]
            dst = os.path.join(outdir, stem + ".pdf")
            try:
                export_pdf(f, dst)
                print(f"PDF: {dst}")
            except Exception as e:
                print(f"PDF 导出失败 {os.path.basename(f)}: {e}")

    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
