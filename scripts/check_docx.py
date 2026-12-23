#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""投标文件通稿检查（只读，不改任何文件）。

用法：
    python check_docx.py <目录或文件> [更多路径...]
        [--json] [--strict] [--all] [--warn-only]
        [--ban-words 词1,词2] [--ban-file 文件] [--guangxi-cost] [--gov-agency]

检查项：
    占位符   【待编写】、〔…〕、XXX、连续下划线     ← 全册都查
    称谓     我方／院方／贵方／评委                 ← 全册都查（格式类降为提示）
    文风     破折号、提示性路标、模型路标、黑话、翻案基本式、高频名词化 ← **只查方案册**（见 PLAN_LIKE）
    引用     自定义禁词（--ban-words / --ban-file）  ← 全册都查
    术语     广西造价旧术语（--guangxi-cost）、政府采购代理越权/旧令（--gov-agency） ← 只查方案册
    方案册   方案自指、编制元语言/自述互指/评阅视角、大纲层级（0/1/2/9）、废止国标、
             脚本标记、翻案基本式、高频名词化（错误级）；非纯黑字色、Title 底边框（提示级）

文风规则的适用范围（references/04 第五节）：只管自撰的方案正文。格式类、材料类、
表格与索引里的字是招标文件原文、证书原文、合同原名，按"一字不改"办，不受文风规则管。
方案册文件名不含 方案／措施／机制 这类词时，用 --all 强制对所有文件套用文风规则。

退出码：0 无错误；1 有错误（默认 errors>0 即 1；--warn-only 时降为 0；
        --strict 时任何命中都算 1）；2 参数或依赖错误。目录扫描为全递归。
"""
import sys
import os
import re
import json
import argparse

try:
    import docx
except ImportError:
    sys.exit("需要 python-docx：pip install python-docx")

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402
from docx.shared import Length  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

RULES = [
    ("错误", "占位符", "【待编写】", re.compile(r"【待编写】")),
    ("错误", "占位符", "方括号占位", re.compile(r"〔[^〕\n]{0,40}〕")),
    ("错误", "占位符", "XXX 占位", re.compile(r"[Xx]{3,}")),
    ("错误", "占位符", "下划线填空", re.compile(r"_{4,}|＿{2,}")),
    ("错误", "称谓", "我方", re.compile(r"我方")),
    ("错误", "称谓", "院方", re.compile(r"院方")),
    ("提示", "称谓", "贵方（答复函中可合法使用）", re.compile(r"贵方")),
    ("错误", "称谓", "评委", re.compile(r"评委")),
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
    # 方案册专项（仅 is_plan 生效）：方案自指、废止国标、脚本标记
    ("错误", "方案自指", "方案自指/元视角", re.compile(
        r"本方案|方案中要体现|本册|本章讲什么|本章重点|本节将|评委在看")),
    # 方案册元语言（编制框架泄漏进正文/标题）
    ("错误", "方案元语言", "编制框架元词", re.compile(
        r"对象基线|标尺口径|核验与纠偏标准|动作表单留痕|承诺落点|评分要件|评分点|对应表|整体衔接|后续篇")),
    ("错误", "方案元语言", "写作自述与跨章互指", re.compile(
        r"以下[分从按][^。；\n]{1,25}说明|此处[仅只]|不在本节重复|本节只说明|我公司在本章"
        r"|在(?:第[一二三]|后续)篇展开|在[^。；\n]{1,12}章节(?:中)?(?:进一步)?展开")),
    ("错误", "方案元语言", "评阅视角词（服务方案正文）", re.compile(r"评审专家|评标委员会")),
    ("错误", "引用", "废止国标/旧规", re.compile(
        r"GB\s*50500-2013|GB\s*5085[4-8]-2013|GB\s*5086[0-2]-2013|桂建标〔2013〕")),
    ("错误", "占位符", "脚本标记残留", re.compile(r"#__MARKER__")),
    # 方案册专项（仅 is_plan 生效）
    ("错误", "文风", "翻案基本式", re.compile(r"不是[^。；\n]{1,20}而是")),
    ("错误", "文风", "高频名词化", re.compile(r"进行分析|进行调整|予以确认")),
]

FATAL_CATEGORIES = {"占位符"}

# 方案类册：只有这些文件的正文是我们自己写的，文风规则只对它们生效
PLAN_LIKE = re.compile(r"方案|措施|机制|要点|制度|办法|流程|计划|预案|大纲|认识|理解|分析")

# 格式类册的正文来自招标文件原文，称谓规则对它豁免，只作提示
FORMAT_LIKE = re.compile(
    r"申请书|承诺书|承诺函|授权委托书|委托书|报价|投标函|响应函|磋商书|磋商函"
    r"|声明|身份证|营业执照|一览表|信息表"
    r"|资格证明|偏离表|响应表|中小企业|信用承诺|无串标|无围标")

# 响应表/偏离表：引号内"我方"是招标文件原文（豁免），引号外仍报错
RESPONSE_TABLE = re.compile(r"响应表|偏离表")


def in_quotes(text, pos):
    """判断 pos 是否落在成对的中英文引号内。"""
    seg = text[:pos]
    if seg.count("“") > seg.count("”"):
        return True
    if seg.count('"') % 2 == 1:
        return True
    if seg.count("‘") > seg.count("’"):
        return True
    return False


def keep_hit(name, match, text):
    """过滤结构性误报。"""
    if name == "方括号占位":
        inner = match.group(0)[1:-1]
        if re.fullmatch(r"[\d\s年月日\-—/.．:：]+", inner):
            return False
        if text[match.end():match.end() + 1] == "号":
            return False
        if not re.search(r"[\u4e00-\u9fa5]", inner):
            return False
    if name.startswith("黑话（提示级"):
        frag = match.group(0)
        ctx = text[max(0, match.start() - 8):match.end() + 8]
        if frag == "颗粒度" and re.search(r"可考核|考核|精确到|细到|量化到", ctx):
            return False
        if frag == "生态" and text[match.end():match.end() + 2] == "环境":
            return False
        if frag == "对齐":
            if re.search(r"格式|编号|页码|缩进|排版|表格", ctx):
                return False
            # “核对齐全/核对齐备性”里的“对齐”不是黑话
            if match.start() > 0 and text[match.start() - 1] == "核":
                return False
            if "核对齐" in ctx:
                return False
        if frag == "闭环":
            # 工程质量管理常用词，移出噪音，不再刷屏
            if re.search(r"闭环管理|形成闭环|问题闭环|闭环率|闭环运行", ctx):
                return False
    return True


def iter_text(path):
    """按段落顺序产出 (位置, 文本)。"""
    doc = docx.Document(path)
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip():
            yield f"P{i}", p.text
    for ti, table in enumerate(doc.tables):
        seen = set()
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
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
    """同一段落内混用字号 → 报错。"""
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
        seen = set()
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                scan(cell.paragraphs, f"T{ti}R{ri}C{ci}P")
    return hits


def _line_label(ls):
    if ls is None:
        return "继承"
    if isinstance(ls, Length):
        return "固定值%.1fpt" % ls.pt
    try:
        return str(round(float(ls), 2))
    except (TypeError, ValueError):
        return str(ls)


def table_style_hits(path):
    """表格内字号与行距 → 不合格即报（口径见 03 版式规范）。"""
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
        if ls is not None:
            return ls
        st = p.style
        seen_style = set()
        while st is not None and id(st) not in seen_style:
            seen_style.add(id(st))
            ls = st.paragraph_format.line_spacing
            if ls is not None:
                return ls
            st = getattr(st, "base_style", None)
        return None

    for ti, table in enumerate(doc.tables):
        seen = set()
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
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
                    ok_line = (ls is not None and not isinstance(ls, Length)
                               and abs(float(ls) - 1.5) <= 0.01)
                    if not ok_line:
                        hits.append({
                            "level": "错误",
                            "category": "版式",
                            "rule": "表格行距非 1.5",
                            "loc": loc,
                            "match": _line_label(ls),
                            "context": p.text.strip()[:40],
                        })
    return hits


def plan_format_hits(path):
    """方案册提示级：非纯黑文字颜色、Title 段落底边框。"""
    doc = docx.Document(path)
    hits = []

    def scan(paras, prefix):
        for i, p in enumerate(paras):
            pPr = p._p.pPr
            if pPr is not None and pPr.find(qn("w:pBdr")) is not None:
                sname = ""
                try:
                    sname = p.style.name or ""
                except Exception:
                    pass
                if "Title" in sname or "标题" in sname:
                    hits.append({
                        "level": "提示", "category": "版式",
                        "rule": "Title 段落底边框",
                        "loc": f"{prefix}{i}",
                        "match": sname or "pBdr",
                        "context": p.text.strip()[:40],
                    })
            for r in p.runs:
                if not r.text.strip():
                    continue
                try:
                    rgb = r.font.color.rgb if r.font.color is not None else None
                except Exception:
                    rgb = None
                if rgb is not None and str(rgb).upper() != "000000":
                    hits.append({
                        "level": "提示", "category": "版式",
                        "rule": "非纯黑文字颜色",
                        "loc": f"{prefix}{i}",
                        "match": str(rgb),
                        "context": p.text.strip()[:40],
                    })
                    break

    scan(doc.paragraphs, "P")
    for ti, table in enumerate(doc.tables):
        seen = set()
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                if id(cell._tc) in seen:
                    continue
                seen.add(id(cell._tc))
                scan(cell.paragraphs, f"T{ti}R{ri}C{ci}P")
    return hits


def plan_outline_hits(path):
    """方案册大纲门禁：1. 及以下必须退出大纲（9），（一）级须列入大纲（2）。"""
    doc = docx.Document(path)
    hits = []
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        pPr = p._p.pPr
        el = pPr.find(qn("w:outlineLvl")) if pPr is not None else None
        lvl = int(el.get(qn("w:val"))) if el is not None else None
        rule = None
        if lvl is not None and 3 <= lvl <= 8:
            rule = "大纲层级超限（3—8；1. 及以下应设 9 退出大纲）"
        elif re.match(r"^（[一二三四五六七八九十]+）", t) and len(t) <= 45 and lvl == 9:
            rule = "（一）级标题未列入大纲（应设 2）"
        if rule:
            hits.append({
                "level": "错误", "category": "大纲", "rule": rule,
                "loc": f"P{i}", "match": str(lvl), "context": t[:40],
            })
    return hits


def check_file(path, all_plan=False, extra_rules=None):
    hits = font_size_hits(path)
    hits.extend(table_style_hits(path))
    base = os.path.basename(path)
    is_format = bool(FORMAT_LIKE.search(base))
    is_plan = all_plan or bool(PLAN_LIKE.search(base))
    is_resp_table = bool(RESPONSE_TABLE.search(base))

    if is_plan:
        hits.extend(plan_format_hits(path))
        hits.extend(plan_outline_hits(path))

    rules = list(RULES) + list(extra_rules or [])
    for loc, text in iter_text(path):
        for level, category, name, pattern in rules:
            if category in ("文风", "术语", "方案自指", "方案元语言") and not is_plan:
                continue
            for m in pattern.finditer(text):
                if not keep_hit(name, m, text):
                    continue
                lv = level

                if category == "称谓":
                    if name == "我方":
                        if is_resp_table:
                            if in_quotes(text, m.start()):
                                continue  # 引号内原文豁免
                        elif is_format:
                            lv = "提示"
                    elif is_format:
                        lv = "提示"

                # 破折号出现在专名里，降为提示
                if (name == "破折号" and lv == "错误" and "。" not in text
                        and len(text) < 80
                        and re.search(r"工程|项目|中心|学校|中学|小学|医院|基地|标段|合同", text)):
                    lv = "提示"

                start = max(0, m.start() - 12)
                end = min(len(text), m.end() + 12)
                hits.append({
                    "level": lv,
                    "category": category,
                    "rule": name,
                    "loc": loc,
                    "match": m.group(0),
                    "context": text[start:end].replace("\n", " "),
                })
    return hits


def build_extra_rules(args):
    """根据 CLI 参数生成自定义规则。"""
    extra = []
    words = []
    if args.ban_words:
        words += [w.strip() for w in re.split(r"[,，]", args.ban_words) if w.strip()]
    if args.ban_file:
        try:
            with open(args.ban_file, encoding="utf-8") as fh:
                for line in fh:
                    w = line.strip()
                    if w and not w.startswith("#"):
                        words.append(w)
        except OSError as e:
            print(f"[warn] 读不了 --ban-file: {e}")
    for w in words:
        extra.append(("错误", "引用", f"自定义禁词「{w}」", re.compile(re.escape(w))))
    if args.guangxi_cost:
        extra.append(("错误", "术语", "广西造价旧术语（应改现行术语）",
                      re.compile(r"招标控制价|计日工|单价措施|总价措施|广西壮族自治区实施细则")))
    if args.gov_agency:
        extra.append(("错误", "术语", "政府采购代理越权表述/已废止旧令",
                      re.compile(r"编制技术需求|设定技术参数|设定参数|做三家验证|开展市场调研"
                                 r"|代采购人决定|财政部令第\s*18\s*号|18号令"
                                 r"|财政部令第\s*20\s*号|20号令")))
    return extra


def main(argv):
    ap = argparse.ArgumentParser(description="投标文件通稿检查（只读）")
    ap.add_argument("paths", nargs="+", help="目录或文件")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--strict", action="store_true")
    ap.add_argument("--all", action="store_true", help="对所有文件套用文风规则")
    ap.add_argument("--warn-only", action="store_true", help="即使有错误也返回 0")
    ap.add_argument("--ban-words", default="", help="逗号分隔的禁词（如他项目名/内部文号）")
    ap.add_argument("--ban-file", default="", help="禁词清单文件（每行一个）")
    ap.add_argument("--guangxi-cost", action="store_true", help="检查广西造价旧术语")
    ap.add_argument("--gov-agency", action="store_true", help="检查政府采购代理越权表述与已废止旧令")
    args = ap.parse_args(argv[1:])

    files, locks = collect_docx(args.paths)
    if locks:
        for lk in locks:
            print(f"[警告·锁文件] {lk}")
    if not files:
        print("没有找到 .docx 文件")
        return 2

    extra_rules = build_extra_rules(args)
    report = []
    total = 0
    fatal = 0
    errors = 0
    for f in files:
        hits = check_file(f, args.all, extra_rules)
        total += len(hits)
        fatal += sum(1 for h in hits if h["category"] in FATAL_CATEGORIES)
        errors += sum(1 for h in hits if h["level"] == "错误")
        report.append({"file": os.path.basename(f), "hits": hits})

    if args.json:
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

    if errors > 0 and not args.warn_only:
        return 1
    if args.strict and total > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
