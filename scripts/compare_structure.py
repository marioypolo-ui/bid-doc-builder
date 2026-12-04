#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""结构回放比对：从招标文件抽「投标文件构成」，与现有册文件逐条比对。

用途：验证框架阶段的拆册逻辑能否复现客观章节（册名与顺序），不看页数、不看内容。

用法：
    python compare_structure.py <招标文件.docx> <投标文件目录> [-o 报告.md]

比对规则：
    1. 从招标文件定位「投标文件的构成」条款，抽出编号条目作为期望清单
    2. 从目录读取 NN：册名.docx，跳过 00 封面／目录
    3. 名称归一化（去序号、去空格、去标点）后逐条匹配：完全相同 → 包含 → 相似度 ≥0.6
    4. 输出一对一匹配表，以及两侧未匹配项

退出码：0 全匹配；1 有未匹配；2 参数错误。
"""
import sys
import os
import re
import glob
import difflib
import docx

COMPOSE = re.compile(r"投标文件的?构成|投标文件组成|投标文件应包括|投标文件由")
ITEM = re.compile(r"^[（(](\d+)[）)]\s*(.+)$|^(\d+)[.、]\s*(.+)$")
CHAP = re.compile(r"^第[一二三四五六七八九十百]+章")
NEXTSEC = re.compile(r"^\d+[.、]\s*[\u4e00-\u9fa5]{2,15}$")
STRIP = re.compile(r"[\s：:、，,。.（）()【】\[\]“”\"'；;]")
PREFIX = re.compile(r"^\d+[：:]")


def norm(s):
    s = s.replace("其它", "其他")
    s = re.sub(r"^有改-+", "", s)
    s = re.sub(r"（格式[^）]*）|\(格式[^)]*\)", "", s)
    return STRIP.sub("", s)


def expected_items(src):
    d = docx.Document(src)
    paras = [(i, p.text.strip()) for i, p in enumerate(d.paragraphs) if p.text.strip()]
    start = None
    for i, t in paras:
        if COMPOSE.search(t) and len(t) < 200:
            start = i
            break
    if start is None:
        raise SystemExit("未找到「投标文件的构成」条款")
    items = []
    for i, t in paras:
        if i <= start:
            continue
        if CHAP.match(t) or (items and NEXTSEC.match(t)):
            break
        m = ITEM.match(t)
        if m and not re.match(r"^\d+\.\d", t):
            text = m.group(2) or m.group(4)
            text = re.sub(r"（格式[^）]*）|\(格式[^)]*\)", "", text).strip()
            items.append((int(m.group(1) or m.group(3)), text))
        elif items and len(items) > 3:
            break
    return items


def actual_items(root):
    out = []
    for f in sorted(glob.glob(os.path.join(root, "*.docx"))):
        name = os.path.basename(f)
        if name.startswith("~$") or re.match(r"^00[：:]", name):
            continue
        stem = os.path.splitext(name)[0]
        stem = PREFIX.sub("", stem)
        m = re.match(r"^(\d+)", os.path.basename(f))
        out.append((int(m.group(1)) if m else 999, stem))
    out.sort()
    return out


def best_match(text, pool):
    n = norm(text)
    if not n:
        return None, 0.0
    for idx, cand in pool:
        if norm(cand) == n:
            return idx, 1.0
    for idx, cand in pool:
        c = norm(cand)
        if c and (c in n or n in c):
            return idx, 0.9
    for idx, cand in pool:
        c = norm(cand)
        if len(c) >= 4 and c[:6] and c[:6] in n:
            return idx, 0.8
    best, score = None, 0.0
    for idx, cand in pool:
        r = difflib.SequenceMatcher(None, n, norm(cand)).ratio()
        if r > score:
            best, score = idx, r
    return (best, score) if score >= 0.6 else (None, score)


def corpus(src):
    d = docx.Document(src)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return norm("\n".join(parts))


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("-")]
    if len(args) < 2:
        print(__doc__)
        return 2
    src, root = args[0], args[1]
    out = argv[argv.index("-o") + 1] if "-o" in argv else None

    exp = expected_items(src)
    act = actual_items(root)
    pool = list(act)
    rows = []
    for idx, text in exp:
        hit, score = best_match(text, pool)
        if hit is not None:
            pool = [(i, c) for i, c in pool if i != hit]
        rows.append({"expect": text, "hit": hit, "score": score})

    matched = sum(1 for r in rows if r["hit"] is not None)
    actual_of = {i: c for i, c in act}
    lines = ["# 结构回放比对", "",
             f"- 招标文件构成条目：{len(exp)}",
             f"- 实际册文件：{len(act)}（不含 00 封面／目录）",
             f"- 匹配：{matched}／{len(exp)}",
             "",
             "| 期望条目 | 对应册 | 相似度 |",
             "|---|---|---|"]
    for r in rows:
        if r["hit"] is None:
            lines.append(f"| {r['expect']} | **未匹配** | {r['score']:.2f} |")
        else:
            lines.append(f"| {r['expect']} | {actual_of.get(r['hit'], '')} | {r['score']:.2f} |")
    used = {r["hit"] for r in rows if r["hit"] is not None}
    extra = [(i, c) for i, c in act if i not in used]
    body = corpus(src) if extra else ""
    if extra:
        lines += ["", "## 多出的册（招标文件构成清单里没有）", "",
                  "| 册 | 招标文件正文或评分表是否提及 | 判定 |",
                  "|---|---|---|"]
        for i, c in extra:
            key = norm(c)[:6]
            hit = bool(key) and key in body
            verdict = "属合理单列（评分表有对应分项）" if hit else "**无依据，需核实**"
            lines.append(f"| {i:02d}：{c.replace('有改--', '')} | {'是' if hit else '否'} | {verdict} |")
    text = "\n".join(lines)
    if out:
        with open(out, "w", encoding="utf-8") as fh:
            fh.write(text)
        print(f"写入 {out}")
    print(f"匹配 {matched}/{len(exp)}，多出 {len(extra)} 册")
    return 0 if matched == len(exp) and not extra else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
