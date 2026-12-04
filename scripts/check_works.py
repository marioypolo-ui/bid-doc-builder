#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""业绩证明材料点数：检查每行业绩后面是否都跟了证明材料图。

用法：
    python check_works.py <文件或目录...> [--caption-key 业绩证明材料]

判定：
    1. 找说明行（含 --caption-key 的短段落，默认"业绩证明材料"）
    2. 每个说明行之后、下一个说明行之前的图片数，即为该组证明材料张数
    3. 有说明行但 0 张图 → 致命（漏插材料）
    4. 有图但前面没有说明行 → 严重（无法对应到业绩）
    5. 若文件内有"项目名称"表，比对表数据行数与说明行数

输出：逐组张数清单 + 汇总。退出码 1 表示有问题。
"""
import sys
import os
import glob
import re
import docx
from docx.oxml.ns import qn

CAPTION_MAX = 90
SUMMARY = re.compile(r"^(合计|总计)")


def img_count(p):
    return len(p._p.findall(".//" + qn("w:drawing"))) + len(p._p.findall(".//" + qn("w:pict")))


def rows_of(table):
    """数据行数：跳过表头；跳过合计行。"""
    n = 0
    for row in table.rows[1:]:
        cells = [c.text.strip() for c in row.cells]
        if not any(cells):
            continue
        if SUMMARY.match(cells[0] or ""):
            continue
        n += 1
    return n


def is_caption(text, key):
    """说明行：以关键词结尾的项目名行；排除章节标题与解释性句子。"""
    if not text.endswith(key) or len(text) > CAPTION_MAX:
        return False
    if len(text) <= len(key) + 2:
        return False
    if re.match(r"^[一二三四五六七八九十]+、", text):
        return False
    return True


def scan(path, key):
    d = docx.Document(path)
    captions = []
    stray = 0
    for i, p in enumerate(d.paragraphs):
        text = p.text.strip()
        n = img_count(p)
        if text and n == 0 and is_caption(text, key):
            captions.append({"loc": i, "text": text, "imgs": 0})
        elif n:
            if captions:
                captions[-1]["imgs"] += n
            else:
                stray += n

    table_rows = 0
    for t in d.tables:
        head = " ".join(c.text for c in t.rows[0].cells)
        if "项目名称" in head or "业绩" in head:
            table_rows += rows_of(t)

    return {"captions": captions, "stray": stray, "table_rows": table_rows}


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("--")]
    if not args:
        print(__doc__)
        return 2
    key = argv[argv.index("--caption-key") + 1] if "--caption-key" in argv else "业绩证明材料"

    files = []
    for p in args:
        if os.path.isdir(p):
            for pat in ("*.docx", os.path.join("*", "*.docx")):
                files.extend(glob.glob(os.path.join(p, pat)))
        else:
            files.append(p)
    files = sorted(f for f in set(files) if not os.path.basename(f).startswith("~$"))

    bad = 0
    for f in files:
        try:
            r = scan(f, key)
        except Exception as e:
            print(f"跳过 {os.path.basename(f)}: {e}")
            continue
        caps = r["captions"]
        if not caps and not r["stray"]:
            continue
        empty = [c for c in caps if c["imgs"] == 0]
        total = sum(c["imgs"] for c in caps) + r["stray"]
        print(f"■ {os.path.basename(f)}：说明行 {len(caps)}，图片 {total}")
        for idx, c in enumerate(caps, 1):
            flag = "  ← 缺证明材料" if c["imgs"] == 0 else ""
            print(f"    {idx:02d}  {c['text'][:44]}  [{c['imgs']} 张]{flag}")
        if r["stray"]:
            print(f"    ! 有 {r['stray']} 张图在所有说明行之前，无法对应业绩")
        if r["table_rows"]:
            mark = "一致" if r["table_rows"] == len(caps) else "不一致"
            print(f"    · 业绩表数据行 {r['table_rows']} vs 说明行 {len(caps)}：{mark}")
            if r["table_rows"] != len(caps):
                bad += 1
        if empty or r["stray"]:
            bad += 1
        print()

    print("结论：发现问题" if bad else "结论：未发现缺图或无法对应的情况")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
