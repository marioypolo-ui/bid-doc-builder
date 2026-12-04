#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统计各册页数，生成页码表与目录反填依据。

用法：
    python paginate.py <投标文件目录> [-o 页码表.md] [--only 01,02,12] [--pdf]

规则（默认口径，可用 --number-from-body 关闭）：
    封面（00：封面）与目录（00：目录）不编页码；
    正文第一册首页为第 1 页，连续编码。

页数取自 WPS/Word 的 ComputeStatistics(2)，不用 docx 内部 app.xml 的 Pages
（该值常严重失真，曾出现 259 页的册记为 1 页）。

--pdf 额外导出 PDF 到 <目录>/../tmp/verify_pdf 供版面复核。
"""
import sys
import os
import re
import glob

SKIP = re.compile(r"^00[：:]")


def sort_key(name):
    m = re.match(r"^(\d+)", os.path.basename(name))
    return (int(m.group(1)) if m else 999, name)


def collect(root, only=None):
    files = [f for f in glob.glob(os.path.join(root, "*.docx"))
             if not os.path.basename(f).startswith("~$")]
    files.sort(key=sort_key)
    if only:
        keep = {x.strip() for x in only.split(",") if x.strip()}
        files = [f for f in files if sort_key(f)[0] in {int(k) for k in keep}]
    return files


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("--")]
    if not args:
        print(__doc__)
        return 2
    root = args[0]
    out = argv[argv.index("-o") + 1] if "-o" in argv else None
    only = argv[argv.index("--only") + 1] if "--only" in argv else None
    files = collect(root, only)
    if not files:
        print("没有找到 docx")
        return 2

    from office_com import page_counts
    pages_map, prog = page_counts(files)
    print(f"使用 {prog} 统计页数")
    rows = []
    for f in files:
        name = os.path.basename(f)
        pages = pages_map[f]
        body = not SKIP.match(name)
        rows.append({"name": name, "pages": pages, "body": body})
        print(f"{name}\t{pages} 页")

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
        lines.append(f"| {sort_key(r['name'])[0]:02d} | {r['name']} | {r['pages']} | {s} |")
    text = "\n".join(lines)
    if out:
        with open(out, "w", encoding="utf-8") as fh:
            fh.write(text)
        print(f"写入 {out}；正文合计 {total} 页")
    else:
        print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
