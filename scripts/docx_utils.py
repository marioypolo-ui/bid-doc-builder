# -*- coding: utf-8 -*-
"""投标文件构建公共工具：版式、段落、表格、大纲、EXIF、目录收集。

源自历史项目 common.py，精简通用化后沉淀为脚本库共用底座。
"""

import os
import struct

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = '仿宋_GB2312'
SZ_TITLE = 16
SZ_BODY = 14
SZ_TABLE = 12
LINE = 1.5


def _rfonts(run, font=FONT):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), font)
    rFonts.set(qn('w:hAnsi'), font)
    rFonts.set(qn('w:eastAsia'), font)
    rFonts.set(qn('w:cs'), font)


def style_run(run, size=SZ_BODY, bold=False, font=FONT, underline=False):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.underline = underline
    _rfonts(run, font)


def new_doc():
    """新建 A4 文档：2.5cm 边距、仿宋_GB2312 四号、1.5 倍行距、删掉文档网格。"""
    d = Document()
    sec = d.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.header_distance = Cm(1.5)
    sec.footer_distance = Cm(1.5)
    st = d.styles['Normal']
    st.font.name = FONT
    st.font.size = Pt(SZ_BODY)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), FONT)
    st.paragraph_format.line_spacing = LINE
    st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.space_after = Pt(0)
    # 关闭文档网格：留着 docGrid 会把每行吸到格线上，行距失控、单元格文字看着偏上
    grid = sec._sectPr.find(qn('w:docGrid'))
    if grid is not None:
        sec._sectPr.remove(grid)
    return d


def fmt_para(p, size=SZ_BODY, bold=False, align=None, indent=2,
             line=LINE, space_before=0, space_after=0):
    """段落格式：行距、缩进、关闭对齐网格（snapToGrid）、纯黑字色、清段落底边框。"""
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if align is not None:
        pf.alignment = align

    pPr = p._p.get_or_add_pPr()
    # 清除段落底边框（样式自带底边框时显式摘掉）
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is not None:
        pPr.remove(pBdr)

    # 显式关闭"对齐到网格"，插在 w:spacing 之前（schema 顺序）
    snap = pPr.find(qn('w:snapToGrid'))
    if snap is None:
        snap = OxmlElement('w:snapToGrid')
        ref = pPr.find(qn('w:spacing'))
        if ref is not None:
            ref.addprevious(snap)
        else:
            pPr.insert(0, snap)
    snap.set(qn('w:val'), '0')

    # 首行缩进（按字符）
    ind = pPr.get_or_add_ind()
    if indent:
        ind.set(qn('w:firstLineChars'), str(int(indent * 100)))
        ind.set(qn('w:firstLine'), str(int(size * indent * 20)))
    else:
        for a in ('w:firstLineChars', 'w:firstLine'):
            if ind.get(qn(a)) is not None:
                ind.attrib.pop(qn(a))

    for r in p.runs:
        if r.font.size is None:
            r.font.size = Pt(size)
        if r.font.bold is None:
            r.font.bold = bold
        r.font.color.rgb = RGBColor(0, 0, 0)
        _rfonts(r)
    return p


def fmt_cell_para(p, size=SZ_TABLE, align=None, bold=False):
    """表格单元格段落：1.5 倍行距 + 段前 0.667×字号 补偿垂直居中。"""
    fmt_para(p, size=size, bold=bold, indent=0, align=align, line=LINE)
    p.paragraph_format.space_before = Pt(round(size * 0.667, 1))
    p.paragraph_format.space_after = Pt(0)
    return p


def set_tbl_fixed(table, col_widths_cm=None):
    """锁定表格列宽（tblLayout=fixed）、表头跨页重复（tblHeader）、去掉行内 cantSplit。"""
    tbl = table._tbl
    tblPr = tbl.tblPr

    layout = tblPr.find(qn('w:tblLayout'))
    if layout is None:
        layout = OxmlElement('w:tblLayout')
        tblPr.append(layout)
    layout.set(qn('w:type'), 'fixed')
    table.autofit = False

    # 去掉行内 cantSplit（允许跨页断行）
    for row in table.rows:
        tr = row._tr
        trPr = tr.find(qn('w:trPr'))
        if trPr is not None:
            cs = trPr.find(qn('w:cantSplit'))
            if cs is not None:
                trPr.remove(cs)

    # 表头行跨页重复
    if table.rows:
        trPr = table.rows[0]._tr.get_or_add_trPr()
        if trPr.find(qn('w:tblHeader')) is None:
            trPr.append(OxmlElement('w:tblHeader'))

    # 列宽
    if col_widths_cm:
        grid_cols = tbl.tblGrid.gridCol_lst
        for gc, w in zip(grid_cols, col_widths_cm):
            gc.set(qn('w:w'), str(int(Cm(w).twips)))
        for row in table.rows:
            for cell, w in zip(row.cells, col_widths_cm):
                cell.width = Cm(w)
    return table


def set_outline(p, level):
    """设置段落大纲级别：0=册名/篇、1=章、2=（一）、9=退出大纲（1. 及以下一律 9，不进导航）。"""
    pPr = p._p.get_or_add_pPr()
    el = pPr.find(qn('w:outlineLvl'))
    if el is None:
        el = OxmlElement('w:outlineLvl')
        rPr = pPr.find(qn('w:rPr'))
        if rPr is not None:
            rPr.addprevious(el)
        else:
            pPr.append(el)
    el.set(qn('w:val'), str(int(level)))
    return p


def fix_exif_jpeg(raw):
    """无损清理 JPEG 元数据：剔除 APP0/APP1/APP13/APP14/COM，补 18 字节标准 JFIF 头。

    像素数据（SOS 之后）原样保留，不重新编码、不改像素。
    """
    if not isinstance(raw, (bytes, bytearray)):
        raw = bytes(raw)
    raw = bytes(raw)
    if not raw.startswith(b'\xff\xd8'):
        return raw

    out = bytearray(b'\xff\xd8')
    # 18 字节标准 JFIF APP0 头
    out += (b'\xff\xe0' + struct.pack('>H', 16) + b'JFIF\x00'
            + b'\x01\x01' + b'\x00' + b'\x00\x01' + b'\x00\x01' + b'\x00\x00')

    i = 2
    n = len(raw)
    while i < n:
        if raw[i] != 0xFF:
            # 非常规字节，剩余按原样拼回，保证不丢像素数据
            out += raw[i:]
            break
        j = i
        while j < n and raw[j] == 0xFF:
            j += 1
        if j >= n:
            break
        marker = raw[j]

        if marker == 0xDA:  # SOS：其后是压缩图像数据，原样到文件尾
            out += raw[i:]
            break
        if marker == 0xD9:  # EOI
            out += b'\xff\xd9'
            break
        if marker in (0xD0, 0xD1, 0xD2, 0xD3, 0xD4, 0xD5, 0xD6, 0xD7, 0x01, 0xD8):
            out += raw[i:j + 1]
            i = j + 1
            continue

        if j + 2 >= n:
            break
        seg_len = (raw[j + 1] << 8) | raw[j + 2]
        seg_end = j + 1 + seg_len
        if seg_end > n:
            seg_end = n

        if marker not in (0xE0, 0xE1, 0xED, 0xEE, 0xFE):
            out += raw[i:seg_end]
        i = seg_end
    return bytes(out)


def collect_docx(paths, exclude_dirs=('tmp', '电子版', '.workbuddy')):
    """全递归收集 .docx 文件，返回 (docx_paths, lock_files)。

    - paths：文件或目录（str / Path / 列表混合均可）
    - exclude_dirs：遍历时跳过的目录名
    - lock_files：目录内残留的 Word 锁文件（~$ 开头）
    """
    if isinstance(paths, (str, os.PathLike)):
        paths = [paths]
    files = []
    locks = []
    excl = {str(d).lower() for d in exclude_dirs}
    for given in paths:
        p = os.path.abspath(str(given))
        if os.path.isfile(p):
            if p.lower().endswith('.docx') and not os.path.basename(p).startswith('~$'):
                if p not in files:
                    files.append(p)
            continue
        if not os.path.isdir(p):
            continue
        for root, dirs, names in os.walk(p):
            dirs[:] = [d for d in dirs if d.lower() not in excl]
            for name in names:
                full = os.path.join(root, name)
                if name.startswith('~$'):
                    if full not in locks:
                        locks.append(full)
                elif name.lower().endswith('.docx'):
                    if full not in files:
                        files.append(full)
    return sorted(files), sorted(locks)
