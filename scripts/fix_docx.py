#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""受限自动修复：只改字号与短段破折号，改前必备份。

用法：
    python fix_docx.py <目录或文件...> [--dry-run] [--all] [--backup-dir 目录]

只修两类（改动不涉及文字含义）：
    1. 同一段落内字号不一致 → 统一为该段占比最大的字号；无法判断时正文 14pt（四号）、
       表格内 12pt（小四），表格内的归一下限为 12pt，不得压到更小。
       按“逐段独立”判断：仅当某一段内部混排字号时才修那一段，绝不跨段拉平
       16pt 标题或 12pt 表注。
    2. 短段（≤40 字）里的 "——" → 改为 "："（说明行、标签行属此类）。
       仅对方案册（文件名符合 PLAN_LIKE 或 --all）执行，跳过格式类（FORMAT_LIKE）
       与专名破折号（整段无句号、含工程/项目等的名称自带分隔号）。

不修（只应由人决定）：数字、金额、日期、人名、证书编号、承诺档次、
表格列增减、正文句子改写、图片替换、括号全半角。

写入前经 guard.protect() 检查：同目录有 Word 锁文件（~$ 开头）或文件被外部
改动过则拒绝写入。备份保留相对路径（分册/多分标下同名文件不会互覆）。
输出：每个文件修了几处，以及备份位置。修完请重跑 check_docx.py 复核。
"""
import sys
import os
import re
import argparse
import datetime
import docx
from docx.shared import Pt

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402
import guard  # noqa: E402

# 方案类册（与 check_docx.py 口径一致）：破折号等文风修复只对它们生效
PLAN_LIKE = re.compile(r"方案|措施|机制|要点|制度|办法|流程|计划|预案|大纲|认识|理解|分析")
FORMAT_LIKE = re.compile(
    r"申请书|承诺书|承诺函|授权委托书|委托书|报价|投标函|响应函|磋商书|磋商函"
    r"|声明|身份证|营业执照|一览表|信息表"
    r"|资格证明|偏离表|响应表|中小企业|信用承诺|无串标|无围标")


def eff_size(run, p, default_pt):
    if run.font.size is not None:
        return round(run.font.size.pt, 1)
    if p.style is not None and p.style.font.size is not None:
        return round(p.style.font.size.pt, 1)
    return default_pt


def fix_one_para(p, default_pt, dry_run, floor_pt=None):
    """单段落独立判断：段内字号混排才修这一段。返回 (字号修复段数, 破折号替换处数)。"""
    weight = {}
    for r in p.runs:
        t = r.text.strip()
        if not t:
            continue
        s = eff_size(r, p, default_pt)
        if s is None:
            continue
        weight[s] = weight.get(s, 0) + len(t)

    size_fixed = 0
    if len(weight) > 1:
        target = max(weight.items(), key=lambda kv: kv[1])[0] or 14.0
        if floor_pt:
            target = max(target, floor_pt)
        if not dry_run:
            for r in p.runs:
                if r.text.strip():
                    r.font.size = Pt(target)
        size_fixed = 1
    return size_fixed, 0


def dash_fix_para(p, dry_run):
    """短段破折号替换（调用方决定是否对本文档执行）。返回替换处数（替换前统计）。"""
    text = p.text.strip()
    if len(text) > 40 or "——" not in text:
        return 0
    # 专名破折号：整段无句号、含工程/项目等，属名称自带分隔号，不动
    if "。" not in text and len(text) < 80 and re.search(
            r"工程|项目|中心|学校|中学|小学|医院|基地|标段|合同", text):
        return 0
    cnt = p.text.count("——")
    if cnt == 0:
        return 0
    if not dry_run:
        if any("——" in r.text for r in p.runs):
            for r in p.runs:
                if "——" in r.text:
                    r.text = r.text.replace("——", "：")
        else:
            # "——" 被拆在多个 run 里：整段并入第一个 run
            if p.runs:
                first = p.runs[0]
                first.text = p.text.replace("——", "：")
                for r in p.runs[1:]:
                    r._element.getparent().remove(r._element)
    return cnt


def rel_to_roots(f, roots):
    for r in roots:
        try:
            rel = os.path.relpath(f, r)
            if not rel.startswith(".."):
                return rel
        except ValueError:
            continue
    return os.path.basename(f)


def process_file(f, args, bak_dir, roots):
    d = docx.Document(f)
    default = d.styles["Normal"].font.size
    default_pt = round(default.pt, 1) if default else None

    base = os.path.basename(f)
    is_format = bool(FORMAT_LIKE.search(base))
    dash_allowed = (args.all or bool(PLAN_LIKE.search(base))) and not is_format

    size_fixed = 0
    dash_fixed = 0

    # 正文段落：逐段独立判断
    for p in d.paragraphs:
        s, _ = fix_one_para(p, default_pt, args.dry_run)
        size_fixed += s
        if dash_allowed:
            dash_fixed += dash_fix_para(p, args.dry_run)

    # 表格段落：逐段独立判断，归一下限 12pt
    for table in d.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    s, _ = fix_one_para(p, default_pt, args.dry_run, floor_pt=12.0)
                    size_fixed += s
                    if dash_allowed:
                        dash_fixed += dash_fix_para(p, args.dry_run)

    if not (size_fixed or dash_fixed):
        return 0, 0

    if not args.dry_run:
        # 备份（保留相对路径）
        rel = rel_to_roots(f, roots)
        dst = os.path.join(bak_dir, rel)
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        import shutil
        shutil.copy2(f, dst)

        # guard 检查（锁文件 / 外部改动），通过后原子写入
        try:
            guard.atomic_save(d, f, force=args.force, verbose=False)
        except guard.ProtectedFileError as e:
            print(f"  [拒写] {e}")
            return size_fixed, dash_fixed

    print(f"{os.path.basename(f)}: 字号 {size_fixed} 段，破折号 {dash_fixed} 处")
    return size_fixed, dash_fixed


def main(argv):
    ap = argparse.ArgumentParser(description="受限自动修复：只改字号与短段破折号")
    ap.add_argument("paths", nargs="+", help="目录或文件")
    ap.add_argument("--dry-run", action="store_true", help="试运行，不写盘")
    ap.add_argument("--all", action="store_true", help="对所有文件套用破折号修复（仍跳过格式类）")
    ap.add_argument("--force", action="store_true", help="覆盖被外部改过的文件（仍会备份）")
    ap.add_argument("--backup-dir", default=None)
    args = ap.parse_args(argv[1:])

    files, locks = collect_docx(args.paths)
    if locks:
        for lk in locks:
            print(f"[警告·锁文件] {lk}")
    if not files:
        print("没有找到 .docx")
        return 2

    if args.backup_dir:
        bak_dir = args.backup_dir
    else:
        bak_dir = os.path.join(os.getcwd(), "tmp", "audit",
                               "backup_fix_" + datetime.datetime.now().strftime("%Y%m%d_%H%M%S"))
    if not args.dry_run:
        os.makedirs(bak_dir, exist_ok=True)

    roots = [os.path.abspath(p) for p in args.paths if os.path.isdir(p)]

    total_size = total_dash = 0
    for f in files:
        try:
            s, dd = process_file(f, args, bak_dir, roots)
        except Exception as e:
            print(f"跳过 {os.path.basename(f)}: {e}")
            continue
        total_size += s
        total_dash += dd

    mode = "试运行（未写盘）" if args.dry_run else f"已备份到 {bak_dir}"
    print(f"合计：字号 {total_size} 段，破折号 {total_dash} 处；{mode}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
