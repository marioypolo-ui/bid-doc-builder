#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""业绩证明材料点数：检查每行业绩后面是否都跟了证明材料图。

用法：
    python check_works.py <文件或目录...> [--caption-key 业绩证明材料]

判定：
    1. 找说明行（含 --caption-key 的短段落，默认"业绩证明材料"，前缀/后缀写法都认）
    2. 每个说明行之后、下一个说明行之前的图片数，即为该组证明材料张数
    3. 有说明行但 0 张图 → 致命（漏插材料）
    4. 有图但前面没有说明行 → 严重（无法对应到业绩）
    5. 若文件内有"项目名称"表，比对表数据行数与说明行数
    6. 支持「表格 + 扫描件」双文件配对：同目录下配对 *-表格*.docx 与 *-扫描件*.docx，
       跨文件校验"业绩表有效数据行数 == 扫描件说明行分组数"，并检查序号列是否大面积留空
    7. 默认只扫描文件名含"业绩"的文件或显式传入的单文件，不再对营业执照/身份证/
       人员表/场所等非业绩册误报

输出：逐组张数清单 + 汇总。退出码 1 表示有问题。
"""
import sys
import os
import re
import argparse
import docx
from docx.oxml.ns import qn

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402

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
    """说明行：含关键词的短段落；排除章节标题与解释性长句。"""
    if len(text) > CAPTION_MAX or key not in text:
        return False
    if len(text) <= len(key) + 2:
        return False
    if re.match(r"^[一二三四五六七八九十]+、", text):
        return False
    if "。" in text:
        return False
    return True


def table_info(table):
    """业绩表：返回 {rows, total, blank_seq}；非业绩表返回 None。"""
    try:
        head = " ".join(c.text for c in table.rows[0].cells)
    except Exception:
        return None
    if "项目名称" not in head and "业绩" not in head:
        return None
    total = blank = 0
    for row in table.rows[1:]:
        cells = [c.text.strip() for c in row.cells]
        if not any(cells):
            continue
        if SUMMARY.match(cells[0] or ""):
            continue
        total += 1
        if not cells[0]:
            blank += 1
    return {"rows": rows_of(table), "total": total, "blank_seq": blank}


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

    tabs = []
    for t in d.tables:
        ti = table_info(t)
        if ti:
            tabs.append(ti)
    table_rows = sum(x["rows"] for x in tabs)
    return {"captions": captions, "stray": stray, "table_rows": table_rows, "tables": tabs}


def pair_key(name):
    """双文件配对键：去掉序号前缀与“表格/扫描件”后缀后比对其余名称。"""
    stem = os.path.splitext(name)[0]
    s = re.sub(r"^\d+(?:[-–—.]\d+)?[：:\s]+", "", stem)
    s = re.sub(r"[-_\s]*(表格|扫描件).*$", "", s)
    return s


def collect_targets(paths):
    out = []
    for p in paths:
        if os.path.isdir(p):
            fs, _ = collect_docx(p)
            out += [f for f in fs if "业绩" in os.path.basename(f)]
        elif os.path.isfile(p):
            out.append(os.path.abspath(p))
    return sorted(dict.fromkeys(out))


def seq_warn(tables):
    """返回 (是否警告, 说明文字列表)。"""
    msgs = []
    for ti in tables:
        if ti["total"] and ti["blank_seq"] > 0 and ti["blank_seq"] / ti["total"] > 0.3:
            msgs.append(f"序号列大面积留空（{ti['blank_seq']}/{ti['total']} 行）")
    return msgs


def report_single(f, r):
    """单文件扫描的输出与问题计数，返回 bad 计数。"""
    bad = 0
    caps = r["captions"]
    total = sum(c["imgs"] for c in caps) + r["stray"]
    if caps or r["stray"]:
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
        if any(c["imgs"] == 0 for c in caps) or r["stray"]:
            bad += 1
        print()
    elif r["table_rows"]:
        print(f"■ {os.path.basename(f)}：业绩表数据行 {r['table_rows']}（未见说明行/图片）")
        print()
    for m in seq_warn(r["tables"]):
        print(f"    ! {os.path.basename(f)} {m}")
        bad += 1
    return bad


def main(argv):
    ap = argparse.ArgumentParser(description="业绩证明材料点数检查")
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--caption-key", default="业绩证明材料")
    args = ap.parse_args(argv[1:])

    targets = collect_targets(args.paths)
    if not targets:
        print("没有找到 .docx（仅扫描文件名含“业绩”的文件，或显式传入单文件）")
        return 2

    by_dir = {}
    for f in targets:
        by_dir.setdefault(os.path.dirname(f), []).append(f)

    bad = 0
    for d, fs in by_dir.items():
        table_map, scan_map = {}, {}
        for f in fs:
            b = os.path.basename(f)
            if "表格" in b:
                table_map.setdefault(pair_key(b), f)
            elif "扫描件" in b:
                scan_map.setdefault(pair_key(b), f)

        handled = set()
        for k, tf in table_map.items():
            sf = scan_map.get(k)
            if not sf:
                continue
            handled.add(tf)
            handled.add(sf)
            rt = scan(tf, args.caption_key)
            rs = scan(sf, args.caption_key)
            nrows = rt["table_rows"]
            ngroups = len(rs["captions"])
            print(f"■ 配对：{os.path.basename(tf)} ↔ {os.path.basename(sf)}")
            print(f"    业绩表数据行 {nrows} vs 扫描件说明行组数 {ngroups}")
            if nrows != ngroups:
                print("    ← 不一致（表行数与扫描件组数对不上）")
                bad += 1
            for m in seq_warn(rt["tables"]):
                print(f"    ← {m}")
                bad += 1
            empties = [c for c in rs["captions"] if c["imgs"] == 0]
            if empties:
                print(f"    ← {len(empties)} 组说明行缺证明材料图")
                bad += 1
            print()

        for f in fs:
            if f in handled:
                continue
            try:
                r = scan(f, args.caption_key)
            except Exception as e:
                print(f"跳过 {os.path.basename(f)}: {e}")
                continue
            bad += report_single(f, r)

    print("结论：发现问题" if bad else "结论：未发现缺图或无法对应的情况")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
