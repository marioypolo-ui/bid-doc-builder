#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""金额大小写与日期逻辑核验（只读）。

用法：
    python check_money_date.py <文件或目录...> [--deadline YYYY-MM-DD] [--selftest]

核验两类：
    金额：同一段落内同时出现大写与小写时，换算比对；不一致即报
    日期：授权期限"起…止…"顺序颠倒；落款日期晚于投标截止日

大写换算支持 壹贰叁…拾佰仟万亿元角分整，例：
    壹佰贰拾叁万肆仟伍佰陆拾柒元整 → 1234567
"""
import sys
import os
import re
import glob
import datetime
import docx

DIGITS = {"零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6,
          "柒": 7, "捌": 8, "玖": 9, "两": 2}
UNITS = {"拾": 10, "佰": 100, "仟": 1000}

CAP = re.compile(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿两]{2,}(?:元|圆)(?:[零壹贰叁肆伍陆柒捌玖]角)?"
                 r"(?:[零壹贰叁肆伍陆柒捌玖]分)?整?")
LOW = re.compile(r"[¥￥]\s*([0-9][0-9,]*(?:\.[0-9]+)?)|([0-9][0-9,]*(?:\.[0-9]+)?)\s*元")
DATE = re.compile(r"(20\d{2})\s*[年\-\.]\s*(\d{1,2})\s*[月\-\.]\s*(\d{1,2})\s*日?")
HEADING = re.compile(r"^[一二三四五六七八九十]+、")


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
    out = []
    caps = [cn2num(m.group(0)) for m in CAP.finditer(text)]
    lows = []
    for m in LOW.finditer(text):
        raw = m.group(1) or m.group(2)
        lows.append(float(raw.replace(",", "")))
    if caps and lows and caps[0] != lows[0]:
        out.append(f"大写 {caps[0]:,.2f} ≠ 小写 {lows[0]:,.2f}")
    return out


def date_issues(text, deadline):
    out = []
    ds = [datetime.date(int(y), int(m), int(d)) for y, m, d in DATE.findall(text)]
    if len(ds) >= 2 and ("起至" in text or ("期限" in text and "起" in text)):
        if ds[0] > ds[1]:
            out.append(f"授权期限起止颠倒：{ds[0]} 起、{ds[1]} 止")
    if deadline and ds and len(text) <= 40 and ("公司" in text or "盖章" in text):
        if ds[-1] > deadline:
            out.append(f"落款/签署日期 {ds[-1]} 晚于投标截止日 {deadline}")
    return out


def scan_file(path, deadline):
    d = docx.Document(path)
    hits = []

    def scan(paras, prefix):
        for i, p in enumerate(paras):
            t = p.text.strip()
            if not t:
                continue
            for msg in money_issues(t):
                hits.append(("金额", f"{prefix}{i}", t[:36], msg))
            for msg in date_issues(t, deadline):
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
    return 0 if ok and bad else 1


def main(argv):
    if "--selftest" in argv:
        return selftest()
    paths = list(argv[1:])
    deadline = None
    if "--deadline" in argv:
        i = argv.index("--deadline")
        deadline = datetime.date.fromisoformat(argv[i + 1])
        del paths[i - 1:i + 1]
    args = [a for a in paths if not a.startswith("--")]
    if not args:
        print(__doc__)
        return 2

    files = []
    for p in args:
        if os.path.isdir(p):
            for pat in ("*.docx", os.path.join("*", "*.docx")):
                files.extend(glob.glob(os.path.join(p, pat)))
        else:
            files.append(p)
    files = sorted(f for f in set(files) if not os.path.basename(f).startswith("~$"))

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
