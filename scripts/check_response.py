#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""响应表专项检查（只读）：响应列是否先引用原文、起手用语是否与表头一致。

用法：
    python check_response.py <目录或文件> [更多路径...] [--min-chars N] [--json] [--all]

判据（references/02 响应表口径）：
    1. 响应列须有起手用语——"我公司（完全）响应／承诺／应答"三种动词都认，
       具体用哪个由招标文件的表头决定（表头写"承诺"就用承诺），不是一刀切；
       起手只认"我公司"：起手写"我方"报错（报价/响应表引号外自称"我公司"）
    2. 要求列的开头一段原文，须原样出现在响应列里——证明引的是原文，不是转述
    3. 要求列 ≥40 字时，还须校验末段切片与覆盖率（≥85%），防止只抄前半段被截断
    4. 起手动词与表头不一致的，作提示（可能逐行改了动词，应全表统一）
    5. 默认只检查文件名含 响应|偏离 或表头含"偏离"列的文件（跳过方案册，--all 强制全扫）

退出码：0 未发现问题；1 有命中；2 参数或依赖错误。目录扫描为全递归。
"""
import sys
import os
import re
import json
import argparse
import unicodedata
from collections import Counter

try:
    import docx
except ImportError:
    sys.exit("需要 python-docx：pip install python-docx")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402

REQ_HINT = ("要求", "需求", "采购需求", "磋商文件要求", "招标文件要求")
VERB = re.compile(r"(我公司|我方)[^。；;\n]{0,8}?(响应|承诺|应答|答复)")
VERB_ORDER = ("响应", "承诺", "应答", "答复")
RESP_HINT = ("响应内容", "具体响应", "响应文件响应", "响应及承诺", "承诺事项",
             "承诺内容", "响应承诺", "响应", "应答", "答复")
SKIP_ROW_HINT = ("商务部分", "服务部分", "技术部分", "资格部分", "价格部分")
PLAN_LIKE = re.compile(r"方案|措施|机制|要点|制度|办法|流程|计划|预案|大纲|认识|理解|分析")


def norm(s):
    """全角转半角、去所有空白，便于比对。"""
    s = unicodedata.normalize("NFKC", s or "")
    return re.sub(r"\s+", "", s)


def find_cols(header_cells):
    req = resp = None
    for i, t in enumerate(header_cells):
        tt = norm(t)
        if req is None and any(h in tt for h in REQ_HINT):
            req = i
        elif resp is None and any(h in tt for h in RESP_HINT):
            resp = i
    # 「响应/偏离」这种合并列名不作为响应列
    if resp is not None and "偏离" in norm(header_cells[resp]):
        resp = None
        for i, t in enumerate(header_cells):
            tt = norm(t)
            if i != req and ("响应内容" in tt or "具体响应" in tt):
                resp = i
                break
    return req, resp


def uniq_cells(row):
    out, seen = [], set()
    for c in row.cells:
        if id(c._tc) in seen:
            out.append(out[-1] if out else c)
        else:
            seen.add(id(c._tc))
            out.append(c)
    return out


def check_table(t, tidx, path, min_chars):
    hits = []
    if len(t.rows) < 2:
        return hits
    header = [c.text.strip() for c in uniq_cells(t.rows[0])]
    req_i, resp_i = find_cols(header)
    if req_i is None or resp_i is None:
        return hits

    for ri, row in enumerate(t.rows[1:], start=1):
        cells = [c.text for c in uniq_cells(row)]
        if len(cells) <= max(req_i, resp_i):
            continue
        req_raw, resp_raw = cells[req_i], cells[resp_i]
        req, resp = norm(req_raw), norm(resp_raw)
        if not req.strip():
            continue
        # 分组行／表头重复行：整行文字相同
        uniq = {norm(c) for c in cells if norm(c)}
        if len(uniq) <= 1:
            continue
        if any(h in req for h in SKIP_ROW_HINT) and len(req) < 20:
            continue

        loc = "T%dR%dC%d" % (tidx, ri, resp_i)
        vm = VERB.search(resp)
        if not vm:
            hits.append({
                "level": "错误", "category": "响应表",
                "rule": "响应列未见起手用语（响应／承诺／应答）",
                "loc": loc,
                "match": resp_raw.strip()[:40].replace("\n", " "),
                "hint": "响应列应先写“我公司完全响应／完全承诺／完全应答：<要求列原文>”，"
                        "用哪个动词由表头定，再另起段说实际值",
            })
            continue

        # 起手只认“我公司”：引号外“我方”报错（引号内原文豁免由调用方按需处理）
        if vm.group(1) == "我方":
            hits.append({
                "level": "错误", "category": "响应表",
                "rule": "响应列起手用语用了「我方」",
                "loc": loc,
                "match": vm.group(0),
                "hint": "响应表引号外一律自称「我公司」（招标文件原文引用除外）",
            })

        # 起手动词与表头是否一致（表头写"承诺"却通篇用"响应"）
        present = [v for v in VERB_ORDER if v in norm(header[resp_i])]
        want = present[0] if len(present) == 1 else None
        if want and vm.group(2) != want:
            hits.append({
                "level": "提示", "category": "响应表",
                "rule": "起手动词与表头不一致",
                "loc": loc,
                "match": vm.group(0),
                "hint": "表头是「%s」，本行用了「%s」；全表统一用表头的词，不要逐行换"
                        % (header[resp_i].replace("\n", ""), vm.group(2)),
            })

        # 取要求列的候选原文片段：整段、去掉条款号前缀后的正文
        cands = [req]
        for seg in re.split(r"[。；;]", req):
            if len(seg) < 8:
                continue
            cands.append(seg)
            cuts = [m.start() for m in re.finditer(r"[:：]", seg)]
            for cut in cuts:
                if cut <= 40:
                    cands.append(seg[cut + 1:])
            if len(cuts) > 1:
                cands.append(seg[cuts[-1] + 1:])

        hit = False
        for c in cands:
            c = c.strip("：: ")
            if len(c) < 8:
                continue
            n = min(min_chars, len(c))
            if c[:n] in resp:
                hit = True
                break
        if not hit:
            hits.append({
                "level": "错误", "category": "响应表",
                "rule": "响应列未引用要求列原文（疑似改写或概括）",
                "loc": loc,
                "match": req_raw.strip()[:40].replace("\n", " "),
                "hint": "要求列开头「%s…」未出现在响应列，核对是否整段照抄"
                        % max(cands, key=len).strip("：: ")[:24],
            })
            continue

        # 截断检测：长要求列须首段 + 末段都出现，且覆盖率 ≥85%
        if len(req) >= 40:
            tail = req[-20:]
            cnt_req = Counter(req)
            cnt_resp = Counter(resp)
            covered = sum(min(n, cnt_resp[ch]) for ch, n in cnt_req.items())
            ratio = covered / len(req) if req else 0
            if tail not in resp or ratio < 0.85:
                hits.append({
                    "level": "错误", "category": "响应表",
                    "rule": "响应列疑似截断或漏抄原文",
                    "loc": loc,
                    "match": "末段命中=%s，覆盖率=%.0f%%" % ("是" if tail in resp else "否", ratio * 100),
                    "hint": "要求列较长时须整段照抄：首段与末段都应出现在响应列，"
                            "要求列字符在响应列中的覆盖率须≥85%",
                })
    return hits


def check_file(path, min_chars=20):
    hits = []
    try:
        d = docx.Document(path)
    except Exception as e:
        return [{"level": "错误", "category": "响应表", "rule": "文件打不开",
                 "loc": "-", "match": str(e)[:60], "hint": ""}]
    for tidx, t in enumerate(d.tables):
        hits.extend(check_table(t, tidx, path, min_chars))
    for h in hits:
        h["file"] = os.path.basename(path)
    return hits


def has_deviation_header(path):
    try:
        d = docx.Document(path)
    except Exception:
        return False
    for t in d.tables:
        if not len(t.rows):
            continue
        head = " ".join(c.text for c in t.rows[0].cells)
        if "偏离" in head:
            return True
    return False


def main(argv):
    ap = argparse.ArgumentParser(description="响应表专项检查（只读）")
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--min-chars", type=int, default=20)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--all", action="store_true", help="全扫所有文件（默认只查响应/偏离相关）")
    args = ap.parse_args(argv[1:])

    files, locks = collect_docx(args.paths)
    if locks:
        for lk in locks:
            print(f"[警告·锁文件] {lk}")
    if not files:
        print("没有找到 .docx")
        return 2

    all_hits, scanned, with_table = [], 0, 0
    for f in files:
        base = os.path.basename(f)
        is_plan = bool(PLAN_LIKE.search(base))
        name_hit = bool(re.search(r"响应|偏离", base))
        if not args.all:
            if is_plan:
                continue
            if not name_hit and not has_deviation_header(f):
                continue
        scanned += 1
        hs = check_file(f, args.min_chars)
        if hs:
            with_table += 1
        all_hits.extend(hs)

    if args.json:
        print(json.dumps({"scanned": scanned, "hits": all_hits},
                         ensure_ascii=False, indent=1))
    else:
        print("检查 %d 个文件（含响应表且命中的 %d 个）" % (scanned, with_table))
        for h in all_hits:
            print("■ %s  %s  %s" % (h["file"], h["loc"], h["rule"]))
            print("    现状：%s" % h["match"])
            if h.get("hint"):
                print("    改法：%s" % h["hint"])
        errs = sum(1 for h in all_hits if h["level"] == "错误")
        print("合计 %d 处（错误 %d，提示 %d）" % (len(all_hits), errs, len(all_hits) - errs))
    return 0 if not any(h["level"] == "错误" for h in all_hits) else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
