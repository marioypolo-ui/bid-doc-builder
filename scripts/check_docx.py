#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""投标文件通稿检查（只读，不改任何文件）。

用法：
    python check_docx.py <目录或文件> [更多路径...] [--json] [--strict] [--all]

检查项：
    占位符   【待编写】、〔…〕、XXX、连续下划线     ← 全册都查
    称谓     我方／院方／贵方／评委                 ← 全册都查（格式类降为提示）
    文风     破折号、提示性路标、模型路标、黑话     ← **只查方案册**（见 PLAN_LIKE）
    引用     内部文件名与文号（应改为泛称）         ← 全册都查

文风规则的适用范围（references/08 第五节）：只管自撰的方案正文。格式类、材料类、
表格与索引里的字是招标文件原文、证书原文、合同原名，按"一字不改"办，不受文风规则管。
方案册文件名不含 方案／措施／机制 这类词时，用 --all 强制对所有文件套用文风规则。

退出码：0 未发现问题；1 有命中（--strict 时任何命中即 1）；2 参数或依赖错误。
"""
import sys
import os
import re
import json
import glob

try:
    import docx
except ImportError:
    sys.exit("需要 python-docx：pip install python-docx")

RULES = [
    ("错误", "占位符", "【待编写】", re.compile(r"【待编写】")),
    ("错误", "占位符", "方括号占位", re.compile(r"〔[^〕\n]{0,40}〕")),
    ("错误", "占位符", "XXX 占位", re.compile(r"[Xx]{3,}")),
    ("错误", "占位符", "下划线填空", re.compile(r"_{4,}|＿{2,}")),
    ("错误", "称谓", "我方", re.compile(r"我方")),
    ("错误", "称谓", "院方", re.compile(r"院方")),
    ("提示", "称谓", "贵方（答复函中可合法使用）", re.compile(r"贵方")),
    ("提示", "称谓", "评委（引用考核表原文时可保留）", re.compile(r"评委")),
    ("错误", "文风", "破折号", re.compile(r"——|—{2,}")),
    ("错误", "文风", "提示性路标", re.compile(r"需要说明的是|需要注意的是|需要强调的是")),
    ("错误", "文风", "模型路标", re.compile(r"真正|核心是|这意味着|关键在于")),
    ("错误", "文风", "黑话（硬禁）", re.compile(r"能力建设|抓手|赋能|组合拳|打法")),
    ("提示", "文风", "黑话（提示级，结合语境判断）", re.compile(r"闭环|生态|颗粒度|拉通|对齐|落地")),
    ("错误", "文风", "翻案句（变体）", re.compile(
        r"不仅仅是[^。；\n]{0,25}而是|并非[^。；\n]{0,25}而是|不在于[^。；\n]{0,25}而在于"
        r"|与其说[^。；\n]{0,25}不如说|答案恰恰相反")),
    ("提示", "文风", "对照式表述（判断是否翻案）", re.compile(
        r"表面[^。；\n]{0,8}实际|看似[^。；\n]{0,8}实则|你以为[^。；\n]{0,8}其实")),
    ("错误", "文风", "口语化路标", re.compile(r"说白了|说穿了|先说结论")),
    ("错误", "文风", "洞察路标", re.compile(r"值得注意的是")),
    ("提示", "文风", "口语化/书面语路标（结合语境判断）", re.compile(
        r"说到底|还有一层|更微妙的是|只说对了一半|从某种意义上说|总而言之|综上所述")),
    ("错误", "文风", "开篇套话", re.compile(r"众所周知|在当今[^。\n]{0,10}时代|让我们[^。\n]{0,8}吧")),
    ("错误", "引用", "内部文件名", re.compile(
        # 公开版只放通用词；各人按自己项目把内部文件名/文号补进这条正则（见 README.md）
        r"内部文件|内部制度|内部资料|内部管理规定")),
]

FATAL_CATEGORIES = {"占位符"}

# 方案类册：只有这些文件的正文是我们自己写的，文风规则只对它们生效
PLAN_LIKE = re.compile(r"方案|措施|机制|要点|制度|办法|流程|计划|预案|大纲|认识|理解|分析")

# 格式类册的正文来自招标文件原文，称谓规则对它豁免，只作提示
# 2026-12-01 补「承诺函／响应函／磋商书／声明书／一览表」：无串标承诺函、响应函里的
# 「我方」是招标文件原文，按一字不改保留，不应判为错误
FORMAT_LIKE = re.compile(
    r"申请书|承诺书|承诺函|授权委托书|委托书|报价|投标函|响应函|磋商书|磋商函"
    r"|声明|身份证|营业执照|一览表|信息表")


def keep_hit(name, match, text):
    """过滤结构性误报。"""
    if name == "方括号占位":
        inner = match.group(0)[1:-1]
        # 文号里的〔2018〕〔2021〕：纯数字或年月日
        if re.fullmatch(r"[\d\s年月日\-—/.．:：]+", inner):
            return False
        # 紧跟"号"的是文号
        if text[match.end():match.end() + 1] == "号":
            return False
        # 括号内必须含中文，否则不是填空项
        if not re.search(r"[\u4e00-\u9fa5]", inner):
            return False
    if name.startswith("黑话（提示级"):
        frag = match.group(0)
        ctx = text[max(0, match.start() - 8):match.end() + 8]
        # 技术／业务语境下的正常用法，不报。举例：12 册「写到可考核的颗粒度」是正常表述
        if frag == "颗粒度" and re.search(r"可考核|考核|精确到|细到|量化到", ctx):
            return False
        if frag == "生态" and text[match.end():match.end() + 2] == "环境":
            return False
        if frag == "对齐" and re.search(r"格式|编号|页码|缩进|排版|表格", ctx):
            return False
        if frag == "闭环" and re.search(r"闭环管理|形成闭环|闭环运行", ctx):
            return True
    return True


def iter_text(path):
    """按段落顺序产出 (位置, 文本)。"""
    doc = docx.Document(path)
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip():
            yield f"P{i}", p.text
    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                for p in cell.paragraphs:
                    if p.text.strip():
                        yield f"T{ti}R{ri}C{ci}", p.text
    for si, section in enumerate(doc.sections):
        for name in ("header", "footer"):
            part = getattr(section, name)
            for p in part.paragraphs:
                if p.text.strip():
                    yield f"{name[0].upper()}{si}", p.text


def font_size_hits(path):
    """同一段落内混用字号 → 报错。

    字号需按"有效字号"比较：run 未显式设置时，继承段落样式或 Normal 样式，
    否则会出现"部分 run 设 10.5pt、部分 run 留空继承"这种混排被漏判。
    """
    doc = docx.Document(path)
    default_size = doc.styles["Normal"].font.size
    default_pt = round(default_size.pt, 1) if default_size else None
    hits = []

    def eff_size(run, p):
        if run.font.size is not None:
            return round(run.font.size.pt, 1)
        if p.style is not None and p.style.font.size is not None:
            return round(p.style.font.size.pt, 1)
        return default_pt

    def scan(paras, loc_prefix):
        for i, p in enumerate(paras):
            sizes = []
            for r in p.runs:
                if r.text.strip():
                    s = eff_size(r, p)
                    if s is not None:
                        sizes.append(s)
            if len(set(sizes)) > 1:
                hits.append({
                    "level": "错误",
                    "category": "版式",
                    "rule": "同段字号不一致",
                    "loc": f"{loc_prefix}{i}",
                    "match": "/".join(str(s) for s in sorted(set(sizes))),
                    "context": p.text.strip()[:40],
                })

    scan(doc.paragraphs, "P")
    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                scan(cell.paragraphs, f"T{ti}R{ri}C{ci}P")
    return hits


def table_style_hits(path):
    """表格内字号与行距 → 不合格即报（口径见 08 第 61 条）。

    表格内文字一律 12pt（小四）、行距 1.5。低于 12pt 或行距不是 1.5，
    评委翻页时视觉上就能看出比正文单薄，主观分吃亏。
    """
    doc = docx.Document(path)
    default_size = doc.styles["Normal"].font.size
    default_pt = round(default_size.pt, 1) if default_size else None
    hits = []

    def eff_size(run, p):
        if run.font.size is not None:
            return round(run.font.size.pt, 1)
        if p.style is not None and p.style.font.size is not None:
            return round(p.style.font.size.pt, 1)
        return default_pt

    def eff_line(p):
        ls = p.paragraph_format.line_spacing
        if ls is None and p.style is not None:
            ls = p.style.paragraph_format.line_spacing
        return ls

    for ti, table in enumerate(doc.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                for pi, p in enumerate(cell.paragraphs):
                    if not p.text.strip():
                        continue
                    loc = f"T{ti}R{ri}C{ci}P{pi}"
                    sizes = [eff_size(r, p) for r in p.runs if r.text.strip()]
                    sizes = [s for s in sizes if s is not None]
                    if sizes:
                        small = [s for s in sizes if s < 12.0]
                        if small:
                            hits.append({
                                "level": "错误",
                                "category": "版式",
                                "rule": "表格字号小于小四",
                                "loc": loc,
                                "match": "/".join(str(s) for s in sorted(set(small))),
                                "context": p.text.strip()[:40],
                            })
                    ls = eff_line(p)
                    if ls is None or abs(float(ls) - 1.5) > 0.01:
                        hits.append({
                            "level": "错误",
                            "category": "版式",
                            "rule": "表格行距非 1.5",
                            "loc": loc,
                            "match": "继承" if ls is None else str(ls),
                            "context": p.text.strip()[:40],
                        })
    return hits


def check_file(path, all_plan=False):
    hits = font_size_hits(path)
    hits.extend(table_style_hits(path))
    base = os.path.basename(path)
    is_format = bool(FORMAT_LIKE.search(base))
    is_plan = all_plan or bool(PLAN_LIKE.search(base))
    for loc, text in iter_text(path):
        for level, category, name, pattern in RULES:
            # 文风只管方案册：别的文件里那些字是抄来的，不动
            if category == "文风" and not is_plan:
                continue
            for m in pattern.finditer(text):
                if not keep_hit(name, m, text):
                    continue
                if is_format and category == "称谓":
                    level = "提示"
                # 破折号出现在专名里（整段无句号、含工程／项目等，如业绩项目名
                # "××工程——××中学"），是名称自带的分隔号，降为提示
                if (name == "破折号" and level == "错误" and "。" not in text
                        and len(text) < 80
                        and re.search(r"工程|项目|中心|学校|中学|小学|医院|基地|标段|合同", text)):
                    level = "提示"
                start = max(0, m.start() - 12)
                end = min(len(text), m.end() + 12)
                hits.append({
                    "level": level,
                    "category": category,
                    "rule": name,
                    "loc": loc,
                    "match": m.group(0),
                    "context": text[start:end].replace("\n", " "),
                })
    return hits


def collect(paths):
    files = []
    for p in paths:
        if os.path.isdir(p):
            for ext in ("*.docx",):
                files.extend(glob.glob(os.path.join(p, ext)))
                files.extend(glob.glob(os.path.join(p, "*", ext)))
        elif os.path.isfile(p):
            files.append(p)
    return sorted(f for f in files if not os.path.basename(f).startswith("~$"))


def main(argv):
    args = [a for a in argv[1:] if not a.startswith("--")]
    flags = {a for a in argv[1:] if a.startswith("--")}
    if not args:
        print(__doc__)
        return 2

    files = collect(args)
    if not files:
        print("没有找到 .docx 文件")
        return 2

    report = []
    total = 0
    fatal = 0
    errors = 0
    all_plan = "--all" in flags      # 强制对所有文件套用文风规则（方案册命名不含关键词时用）
    for f in files:
        hits = check_file(f, all_plan)
        total += len(hits)
        fatal += sum(1 for h in hits if h["category"] in FATAL_CATEGORIES)
        errors += sum(1 for h in hits if h["level"] == "错误")
        report.append({"file": os.path.basename(f), "hits": hits})

    if "--json" in flags:
        print(json.dumps({"files": report, "total": total, "fatal": fatal,
                          "errors": errors}, ensure_ascii=False, indent=2))
    else:
        print(f"检查 {len(files)} 个文件\n")
        for item in report:
            if not item["hits"]:
                continue
            by_rule = {}
            for h in item["hits"]:
                by_rule.setdefault((h["level"], h["category"], h["rule"]), []).append(h)
            print(f"■ {item['file']}")
            for (level, category, rule), hs in sorted(by_rule.items()):
                print(f"    [{level}·{category}] {rule} × {len(hs)}")
                for h in hs[:2]:
                    print(f"        {h['loc']}  …{h['context']}…")
            print()
        empty = [i["file"] for i in report if not i["hits"]]
        if empty:
            print(f"无命中：{len(empty)} 个文件")
        print(f"\n合计 {total} 处：错误 {errors}（其中占位符 {fatal}），提示 {total - errors}")

    if fatal:
        return 1
    if "--strict" in flags and errors:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
