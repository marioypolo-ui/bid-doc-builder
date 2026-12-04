#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""受限自动修复：只改字号与短段破折号，改前必备份。

用法：
    python fix_docx.py <目录或文件...> [--dry-run] [--backup-dir 目录]

只修两类（改动不涉及文字含义）：
    1. 同一段落内字号不一致 → 统一为该段占比最大的字号；无法判断时正文 14pt（四号）、
       表格内 12pt（小四，见 08 第 61 条），表格内的归一下限为 12pt，不得压到更小
    2. 短段（≤40 字）里的 "——" → 改为 "："（说明行、标签行属此类）

不修（只应由人决定）：数字、金额、日期、人名、证书编号、承诺档次、
表格列增减、正文句子改写、图片替换、括号全半角。

输出：每个文件修了几处，以及备份位置。修完请重跑 check_docx.py 复核。
"""
import sys
import os
import shutil
import glob
import datetime
import docx
from docx.shared import Pt


def eff_size(run, p, default_pt):
    if run.font.size is not None:
        return round(run.font.size.pt, 1)
    if p.style is not None and p.style.font.size is not None:
        return round(p.style.font.size.pt, 1)
    return default_pt


def majority_size(paras, default_pt):
    """按字符数统计该段占比最大的字号。"""
    weight = {}
    for p in paras:
        for r in p.runs:
            t = r.text.strip()
            if not t:
                continue
            s = eff_size(r, p, default_pt)
            if s is None:
                continue
            weight[s] = weight.get(s, 0) + len(t)
    if not weight:
        return None
    return max(weight.items(), key=lambda kv: kv[1])[0]


def fix_paragraph(paras, default_pt, dry_run, floor_pt=None):
    """返回 (字号修复段数, 破折号替换处数)。"""
    size_fixed = 0
    dash_fixed = 0
    sizes = {eff_size(r, p, default_pt) for p in paras for r in p.runs if r.text.strip()}
    sizes.discard(None)
    if len(sizes) > 1:
        target = majority_size(paras, default_pt) or 14.0
        if floor_pt:
            target = max(target, floor_pt)
        if not dry_run:
            for p in paras:
                for r in p.runs:
                    if r.text.strip():
                        r.font.size = Pt(target)
        size_fixed += 1
    for p in paras:
        if len(p.text.strip()) <= 40 and "——" in p.text:
            if not dry_run:
                for r in p.runs:
                    if "——" in r.text:
                        r.text = r.text.replace("——", "：")
            dash_fixed += p.text.count("——")
    return size_fixed, dash_fixed


def collect(paths):
    files = []
    for p in paths:
        if os.path.isdir(p):
            for pat in ("*.docx", os.path.join("*", "*.docx")):
                files.extend(glob.glob(os.path.join(p, pat)))
        elif os.path.isfile(p):
            files.append(p)
    return sorted(f for f in set(files) if not os.path.basename(f).startswith("~$"))


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("--")]
    if not args:
        print(__doc__)
        return 2
    dry = "--dry-run" in argv
    files = collect(args)
    if not files:
        print("没有找到 .docx")
        return 2

    if "--backup-dir" in argv:
        bak = argv[argv.index("--backup-dir") + 1]
    else:
        bak = os.path.join(os.getcwd(), "tmp", "audit",
                           "backup_fix_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
    if not dry:
        os.makedirs(bak, exist_ok=True)

    total_size = total_dash = 0
    for f in files:
        d = docx.Document(f)
        default = d.styles["Normal"].font.size
        default_pt = round(default.pt, 1) if default else None

        s1, d1 = fix_paragraph(d.paragraphs, default_pt, dry)
        s2 = d2 = 0
        for table in d.tables:
            for row in table.rows:
                for cell in row.cells:
                    a, b = fix_paragraph(cell.paragraphs, default_pt, dry, floor_pt=12.0)
                    s2 += a
                    d2 += b

        s, dd = s1 + s2, d1 + d2
        if s or dd:
            if not dry:
                shutil.copy2(f, os.path.join(bak, os.path.basename(f)))
                d.save(f)
            print(f"{os.path.basename(f)}: 字号 {s} 段，破折号 {dd} 处")
        total_size += s
        total_dash += dd

    mode = "试运行（未写盘）" if dry else f"已备份到 {bak}"
    print(f"合计：字号 {total_size} 段，破折号 {total_dash} 处；{mode}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
