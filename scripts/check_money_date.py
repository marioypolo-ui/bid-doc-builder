#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""金额大小写与日期逻辑核验（只读）。

用法：
    python check_money_date.py <文件或目录...> [--deadline YYYY-MM-DD] [--selftest]

核验两类：
    金额：同一段落内同时出现大写与小写时，换算比对；支持“万元”，同段多对逐一比对
    日期：授权期限"起…止…"顺序颠倒；落款日期晚于投标截止日
          （落款日期检查覆盖独立日期行、以及紧跟公司/盖章/签字段之后的日期行）

大写换算支持 壹贰叁…拾佰仟万亿元角分整，例：
    壹佰贰拾叁万肆仟伍佰陆拾柒元整 → 1234567
"""
import sys
import os
import re
import argparse
import datetime
import docx

_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)

from docx_utils import collect_docx  # noqa: E402

DIGITS = {"零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6,
          "柒": 7, "捌": 8, "玖": 9, "两": 2}
UNITS = {"拾": 10, "佰": 100, "仟": 1000}

CAP = re.compile(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿两]{2,}(?:元|圆)(?:[零壹贰叁肆伍陆柒捌玖]角)?"
                 r"(?:[零壹贰叁肆伍陆柒捌玖]分)?整?")
# 小写金额：¥前缀 或 元/万元后缀
LOW = re.compile(
    r"[¥￥]\s*([0-9][0-9,]*(?:\.[0-9]+)?)\s*(万元|元)?"
    r"|([0-9][0-9,]*(?:\.[0-9]+)?)\s*(万元|元)"
)
DATE = re.compile(r"(20\d{2})\s*[年\-\.]\s*(\d{1,2})\s*[月\-\.]\s*(\d{1,2})\s*日?")
HEADING = re.compile(r"^[一二三四五六七八九十]+、")

# 有效期词：出现这些词的行不按落款日期检查
VALID_HINT = re.compile(r"有效期|期限|起至|至\s*20\d{2}")
SIGN_HINT = re.compile(r"日期|落款|盖章|公司|签字")
DATE_LINE = re.compile(r"^(日期[：:])?\s*20\d{2}\s*[年\-./]\s*\d{1,2}\s*[月\-./]\s*\d{1,2}\s*日?$")
PREV_HINT = re.compile(r"公司|盖章|签字|投标人|供应商|法定代表人")


def cn2num(s):
    s = s.replace("人民币", "").replace("整", "").strip()
    total = section = number = 0
    decimal = 0.0
    for ch in s:
        if ch in DIGITS:
            number = DIGITS[ch]
        elif ch in UNITS:
            section += (number or 1) * UNITS[ch]
            number = 0
        elif ch == "万":
            section = (section + number) * 10000
            total += section
            section = number = 0
        elif ch == "亿":
            total = (total + section + number) * 100000000
            section = number = 0
        elif ch in "元圆":
            total += section + number
            section = number = 0
        elif ch == "角":
            decimal += number * 0.1
            number = 0
        elif ch == "分":
            decimal += number * 0.01
            number = 0
    return round(total + section + number + decimal, 2)


def money_issues(text):
    """同段多对金额逐一比对；支持万元。"""
    out = []
    caps = [(m.start(), cn2num(m.group(0))) for m in CAP.finditer(text)]
    lows = []
    for m in LOW.finditer(text):
        if m.group(1) is not None:  # ¥前缀分支
            num = float(m.group(1).replace(",", ""))
            unit = m.group(2) or ""
        else:  # 数字+元/万元分支
            num = float(m.group(3).replace(",", ""))
            unit = m.group(4) or ""
        if unit == "万元":
            num *= 10000
        lows.append((m.start(), num))

    if caps and lows:
        for i in range(min(len(caps), len(lows))):
            c, l = caps[i][1], lows[i][1]
            if abs(c - l) > 0.01:
                out.append(f"大写 {c:,.2f} ≠ 小写 {l:,.2f}")
    return out


def parse_dates(text):
    """返回 (dates, bad_raw_list)。非法日期不抛异常。"""
    ds, bad = [], []
    for y, m, d in DATE.findall(text):
        try:
            ds.append(datetime.date(int(y), int(m), int(d)))
        except ValueError:
            bad.append(f"{y}-{m}-{d}")
    return ds, bad


def date_issues(text, deadline, prev_texts=None):
    """prev_texts: 紧邻前 1–2 段的文本（用于判断独立日期行归属）。"""
    out = []
    ds, bad = parse_dates(text)
    for b in bad:
        out.append(f"非法日期：{b}")

    if len(ds) >= 2 and ("起至" in text or ("期限" in text and "起" in text)):
        if ds[0] > ds[1]:
            out.append(f"授权期限起止颠倒：{ds[0]} 起、{ds[1]} 止")

    if deadline and ds:
        t = text.strip()
        has_valid = bool(VALID_HINT.search(t))
        if not has_valid and len(t) <= 40:
            cond = bool(SIGN_HINT.search(t)) or bool(DATE_LINE.match(t))
            if not cond and prev_texts:
                for pt in prev_texts[-2:]:
                    if pt and PREV_HINT.search(pt):
                        cond = True
                        break
            if cond and ds[-1] > deadline:
                out.append(f"落款/签署日期 {ds[-1]} 晚于投标截止日 {deadline}")
    return out


def scan_file(path, deadline):
    d = docx.Document(path)
    hits = []

    def scan(paras, prefix):
        texts = [p.text.strip() for p in paras]
        for i, t in enumerate(texts):
            if not t:
                continue
            for msg in money_issues(t):
                hits.append(("金额", f"{prefix}{i}", t[:36], msg))
            prev = [x for x in texts[max(0, i - 2):i] if x]
            for msg in date_issues(t, deadline, prev):
                hits.append(("日期", f"{prefix}{i}", t[:36], msg))

    scan(d.paragraphs, "P")
    for ti, table in enumerate(d.tables):
        for ri, row in enumerate(table.rows):
            for ci, cell in enumerate(row.cells):
                scan(cell.paragraphs, f"T{ti}R{ri}C{ci}P")
    return hits


def selftest():
    cases = [
        ("壹佰贰拾叁万肆仟伍佰陆拾柒元整", 1234567),
        ("玖仟捌佰柒拾陆元伍角肆分", 9876.54),
        ("叁万元整", 30000),
        ("壹亿零壹万元整", 100010000),
        ("拾万元整", 100000),
    ]
    ok = True
    for text, expect in cases:
        got = cn2num(text)
        flag = "OK" if abs(got - expect) < 0.01 else "FAIL"
        if flag == "FAIL":
            ok = False
        print(f"{flag}  {text} → {got}（期望 {expect}）")
    bad = money_issues("报价为人民币壹佰贰拾叁万肆仟伍佰陆拾柒元整（¥1,234,568.00）")
    print("不一致应被检出：", bad if bad else "未检出（FAIL）")
    # 万元与多对
    m2 = money_issues("合同价 12.5 万元（大写：壹拾贰万伍仟元整），补充 3 万元（大写：叁万元整）")
    print("万元/多对应无异常：", "OK" if not m2 else m2)
    return 0 if ok and bad else 1


def main(argv):
    if "--selftest" in argv[1:]:
        return selftest()

    ap = argparse.ArgumentParser(description="金额大小写与日期逻辑核验（只读）")
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--deadline", default=None, help="投标截止日，如 YYYY-MM-DD")
    args = ap.parse_args(argv[1:])

    deadline = datetime.date.fromisoformat(args.deadline) if args.deadline else None

    files, locks = collect_docx(args.paths)
    if locks:
        for lk in locks:
            print(f"[警告·锁文件] {lk}")

    total = 0
    for f in files:
        try:
            hits = scan_file(f, deadline)
        except Exception as e:
            print(f"跳过 {os.path.basename(f)}: {e}")
            continue
        if not hits:
            continue
        print(f"■ {os.path.basename(f)}")
        for kind, loc, text, msg in hits:
            print(f"    [{kind}] {loc} {text} → {msg}")
        total += len(hits)
        print()

    print(f"合计 {total} 处" if total else "未发现金额大小写不一致或日期逻辑问题")
    return 1 if total else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
