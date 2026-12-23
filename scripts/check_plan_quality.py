#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""方案质量门禁（只读）：反注水重复率、空表、跨册撞车与硬内容覆盖。

用法：
    python check_plan_quality.py <方案文件或目录...>
        [--must-have 词1,词2] [--ban-words 词1,词2]
        [--cap-words "24小时:2,180项:1"] [--json]

检测 5 项（全部只读，不改文件）：
    1. 反注水重复率（两档门禁），并输出 Top-5 高频 12 字句首诊断
       - 完全重复句字符占比 dup_ratio
       - ≥15 字单句最高重复次数 max_rep
       - 12 字句首出现 ≥3 次的句子占比 pref12_ratio
       提示档（exit 0）：dup_ratio > 5% 或 max_rep > 10 或 pref12_ratio > 8%
       错误拦截档（exit 1）：dup_ratio > 12% 或 max_rep >= 15 或 pref12_ratio > 15%
    2. 空表与无题注表：仅表头空表（错误级）、数据区空单元格 >50%（提示）、
       无 "表 X-X" 题注的表（提示；方案册逐章前置门禁须清零）
    3. 跨册重复（传入 ≥2 个方案文件时）：两两完全相同 ≥20 字长句数，
       >10 句提示、>30 句错误
    4. 硬内容覆盖与黑名单残留（指定 --must-have / --ban-words 时）：
       必含词 0 命中报错误；黑名单词 >0 命中报错误
    5. 承诺句/总量词配额（指定 --cap-words 时）：全文命中超过上限报错误

退出码：0 无错误；1 有错误级命中；2 参数或依赖错误。
"""
import sys
import os
import re
import json
import argparse
from collections import Counter

try:
    import docx
except ImportError:
    sys.exit("需要 python-docx：pip install python-docx")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402

# 反注水阈值
WARN_DUP = 0.05
WARN_MAX_REP = 10
WARN_PREF12 = 0.08
ERR_DUP = 0.12
ERR_MAX_REP = 15
ERR_PREF12 = 0.15

CAPTION_RE = re.compile(r"^表\s*[0-9０-９]+(?:\s*[-－—.．]\s*[0-9０-９]+)?")
SENT_SPLIT = re.compile(r"[。！？；\n]")


def extract_sentences(doc):
    """正文段落的句子（≥8 字，去空白）。"""
    sents = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        for seg in SENT_SPLIT.split(t):
            seg = re.sub(r"\s+", "", seg)
            if len(seg) >= 8:
                sents.append(seg)
    return sents


def dup_metrics(sents):
    total_chars = sum(len(s) for s in sents)
    cnt = Counter(sents)
    dup_chars = sum(len(s) for s in sents if cnt[s] > 1)
    dup_ratio = dup_chars / total_chars if total_chars else 0.0
    long_counts = [n for s, n in cnt.items() if len(s) >= 15]
    max_rep = max(long_counts) if long_counts else 0
    pc = Counter(s[:12] for s in sents)
    pref_hits = sum(1 for s in sents if pc[s[:12]] >= 3)
    pref12_ratio = pref_hits / len(sents) if sents else 0.0
    return {
        "sentences": len(sents),
        "chars": total_chars,
        "dup_ratio": dup_ratio,
        "max_rep": max_rep,
        "pref12_ratio": pref12_ratio,
        "top_pref12": [[k, v] for k, v in pc.most_common(5)],
    }


def table_issues(doc):
    """返回 (errors, warnings) 列表。"""
    errs, warns = [], []
    for ti, t in enumerate(doc.tables):
        nrows = len(t.rows)
        if nrows == 0:
            errs.append(f"表{ti}: 空表（0 行）")
            continue
        if nrows == 1:
            errs.append(f"表{ti}: 仅表头空表")
            continue
        total = blank = 0
        for row in t.rows[1:]:
            seen = set()
            for c in row.cells:
                if id(c._tc) in seen:
                    continue
                seen.add(id(c._tc))
                total += 1
                if not c.text.strip():
                    blank += 1
        if total and blank == total:
            errs.append(f"表{ti}: 仅表头空表")
        elif total and blank / total > 0.5:
            warns.append(f"表{ti}: 数据区空单元格 {blank}/{total}（{blank / total:.0%}）")
    if doc.tables:
        caps = sum(1 for p in doc.paragraphs if CAPTION_RE.match(p.text.strip()))
        if caps < len(doc.tables):
            warns.append(f"题注数量 {caps} < 表数量 {len(doc.tables)}（部分表无 表 X-X 题注）")
    return errs, warns


def full_text(doc):
    parts = [p.text for p in doc.paragraphs]
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    return "\n".join(parts)


def split_words(s):
    return [w.strip() for w in re.split(r"[,，]", s or "") if w.strip()]


def parse_cap_words(s):
    """解析 "词:上限,词2:上限" → [(词, 上限)]。"""
    caps = []
    for item in split_words(s):
        m = re.match(r"^(.+?)\s*[:：]\s*(\d+)$", item)
        if not m:
            raise ValueError(f"--cap-words 格式错误：{item}（应如 24小时:2）")
        caps.append((m.group(1).strip(), int(m.group(2))))
    return caps


def main(argv):
    ap = argparse.ArgumentParser(description="方案质量门禁（只读）")
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--must-have", default="", help="逗号分隔：必须出现的内容词（仅硬业务词）")
    ap.add_argument("--ban-words", default="", help="逗号分隔：必须为 0 的黑名单词")
    ap.add_argument("--cap-words", default="",
                    help='逗号分隔"词:上限"，如 "24小时:2,180项:1"，超限报错误')
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv[1:])

    try:
        cap_words = parse_cap_words(args.cap_words)
    except ValueError as e:
        print(e)
        return 2

    files, locks = collect_docx(args.paths)
    if locks:
        for lk in locks:
            print(f"[警告·锁文件] {lk}")
    if not files:
        print("没有找到 .docx")
        return 2

    must_have = split_words(args.must_have)
    ban_words = split_words(args.ban_words)

    results = []
    any_error = False
    sent_sets = []

    for f in files:
        try:
            d = docx.Document(f)
        except Exception as e:
            print(f"跳过 {os.path.basename(f)}: {e}")
            continue
        sents = extract_sentences(d)
        sent_sets.append((f, set(s for s in sents if len(s) >= 20)))
        m = dup_metrics(sents)
        errs, warns = table_issues(d)

        # 反注水分级
        if (m["dup_ratio"] > ERR_DUP or m["max_rep"] >= ERR_MAX_REP
                or m["pref12_ratio"] > ERR_PREF12):
            errs.append(
                "反注水硬拦截：重复句占比 %.1f%%（阈值>%d%%）/ 单句最高 %d 次（阈值≥%d）"
                " / 12字句首占比 %.1f%%（阈值>%d%%）"
                % (m["dup_ratio"] * 100, int(ERR_DUP * 100), m["max_rep"], ERR_MAX_REP,
                   m["pref12_ratio"] * 100, int(ERR_PREF12 * 100)))
        elif (m["dup_ratio"] > WARN_DUP or m["max_rep"] > WARN_MAX_REP
              or m["pref12_ratio"] > WARN_PREF12):
            warns.append(
                "反注水提示：重复句占比 %.1f%% / 单句最高 %d 次 / 12字句首占比 %.1f%%"
                % (m["dup_ratio"] * 100, m["max_rep"], m["pref12_ratio"] * 100))

        text = full_text(d)
        if must_have:
            missing = [w for w in must_have if w not in text]
            if missing:
                errs.append("必含词未命中：" + "、".join(missing))
        if ban_words:
            hitw = [w for w in ban_words if w in text]
            if hitw:
                errs.append("黑名单词命中：" + "、".join(hitw))
        if cap_words:
            for w, lim in cap_words:
                n = text.count(w)
                if n > lim:
                    errs.append(f"配额超限：「{w}」{n} 次（上限 {lim}）")

        if errs:
            any_error = True
        results.append({"file": os.path.basename(f), "metrics": m,
                        "errors": errs, "warnings": warns})

    # 跨册重复
    cross = []
    for i in range(len(sent_sets)):
        for j in range(i + 1, len(sent_sets)):
            fi, si = sent_sets[i]
            fj, sj = sent_sets[j]
            n = len(si & sj)
            cross.append({"a": os.path.basename(fi), "b": os.path.basename(fj), "count": n})
            if n > 30:
                any_error = True

    if args.json:
        print(json.dumps({"results": results, "cross": cross}, ensure_ascii=False, indent=1))
    else:
        for r in results:
            m = r["metrics"]
            print(f"■ {r['file']}")
            print(f"  正文句 {m['sentences']} 条 / {m['chars']} 字；"
                  f"重复句占比 {m['dup_ratio'] * 100:.1f}%，单句最高 {m['max_rep']} 次，"
                  f"12字句首占比 {m['pref12_ratio'] * 100:.1f}%")
            if m["top_pref12"] and m["top_pref12"][0][1] >= 3:
                print("  Top-5 高频句首：" + " | ".join(f"{k}×{v}" for k, v in m["top_pref12"]))
            for e in r["errors"]:
                print(f"  [错误] {e}")
            for w in r["warnings"]:
                print(f"  [提示] {w}")
            print()
        for c in cross:
            lvl = "错误" if c["count"] > 30 else ("提示" if c["count"] > 10 else None)
            if lvl:
                print(f"[{lvl}] 跨册重复 {c['a']} ↔ {c['b']}：{c['count']} 句（≥20字）")
        total_err = sum(len(r["errors"]) for r in results)
        total_warn = sum(len(r["warnings"]) for r in results)
        print(f"合计：错误 {total_err}，提示 {total_warn}；"
              f"{'存在错误级问题（exit 1）' if any_error else '未发现错误级问题'}")

    return 1 if any_error else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
